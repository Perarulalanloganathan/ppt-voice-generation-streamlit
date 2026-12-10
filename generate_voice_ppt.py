#!/usr/bin/env python3
"""
PPT Voice Generation Tool

Flow:
  1. Extract text from each slide (python-pptx)
  2. Generate a spoken voiceover script per slide (Gemini)
  3. Convert each script to MP3 (gTTS)
  4. Embed each MP3 into its slide with auto-play (OOXML / ZIP manipulation)

Usage:
  python generate_voice_ppt.py                          # auto-detects .pptx in CWD
  python generate_voice_ppt.py input.pptx               # specific input
  python generate_voice_ppt.py input.pptx output.pptx   # specify both

Requirements:
    Set GEMINI_API_KEY (or GOOGLE_API_KEY), for example in a .env file.
    Optional overrides:
        GEMINI_MODEL (default: gemini-3.5-flash-lite)
        GEMINI_INPUT_PRICE_PER_MILLION (default: 0.10)
        GEMINI_OUTPUT_PRICE_PER_MILLION (default: 0.40)
        PPT_AUDIO_EMBED_METHOD (default: auto; values: auto|com|python-pptx|ooxml)
        PPT_LANGUAGE (default: en; narration + speech language, e.g. hi, ta, es, fr, de, ja)
        PPT_AUDIO_SPEED (default: 1.2; allowed 0.5-2.0)
    Install: pip install -r requirements.txt
    Optional on Windows (recommended for stable audio embedding): pip install pywin32
    Note: audio speed adjustment requires FFmpeg. This script auto-uses imageio-ffmpeg if system FFmpeg is missing.
"""

import io
import math
import os
import re
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
import shutil
import subprocess
from importlib import import_module
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu
from gtts import gTTS
from dotenv import load_dotenv

# ── OOXML Namespaces ──────────────────────────────────────────────────────────
P_NS   = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS   = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R_NS   = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS  = 'http://schemas.openxmlformats.org/package/2006/content-types'
P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

AUDIO_REL_TYPE = f'{R_NS}/audio'
MEDIA_REL_TYPE = 'http://schemas.microsoft.com/office/2007/relationships/media'


# ── Step 1: Extract slide content ─────────────────────────────────────────────
# Slide statuses used throughout the pipeline.
STATUS_GENERATED = 'generated'
STATUS_EMPTY = 'skipped_empty'
STATUS_VISUAL_ONLY = 'skipped_visual_only'
STATUS_FAILED = 'failed'

MAX_CHART_POINTS = 30
MAX_IMAGES_PER_SLIDE = 3
MIN_IMAGE_BYTES = 3000          # skip icons, bullets and logos
MAX_IMAGE_SIDE = 1600
MAX_WORKERS = 4


def _prepare_image(shape):
    """Return (mime, bytes) for a picture shape, re-encoded to PNG/JPEG, or None."""
    try:
        image = shape.image
        if len(image.blob) < MIN_IMAGE_BYTES:
            return None
        from PIL import Image
        with Image.open(io.BytesIO(image.blob)) as im:
            im.load()
            if max(im.size) > MAX_IMAGE_SIDE:
                im.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))
            fmt = 'JPEG' if im.mode in ('RGB', 'L') and image.content_type == 'image/jpeg' else 'PNG'
            if fmt == 'PNG' and im.mode not in ('RGB', 'RGBA', 'L', 'P'):
                im = im.convert('RGB')
            buf = io.BytesIO()
            im.save(buf, format=fmt)
        return ('image/jpeg' if fmt == 'JPEG' else 'image/png', buf.getvalue())
    except Exception:
        return None  # EMF/WMF and other formats Pillow cannot read


def _iter_shapes(shapes):
    """Yield every shape, descending into (nested) groups."""
    for shape in shapes:
        yield shape
        if getattr(shape, 'shape_type', None) == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)


def _table_lines(shape) -> list[str]:
    lines = []
    for row in shape.table.rows:
        cells = [c.text.strip().replace('\n', ' ') for c in row.cells]
        if any(cells):
            lines.append(' | '.join(cells))
    return lines


def _fmt_value(v) -> str:
    """100.0 -> 100, so the narration does not read out a spurious decimal."""
    try:
        return str(int(v)) if float(v).is_integer() else str(v)
    except (TypeError, ValueError):
        return str(v)


def _chart_lines(shape) -> list[str]:
    """Title, categories and series values of a native chart (best effort)."""
    lines = []
    try:
        chart = shape.chart
        if chart.has_title and chart.chart_title.has_text_frame:
            title = chart.chart_title.text_frame.text.strip()
            if title:
                lines.append(f"Chart: {title}")
        for plot in chart.plots:
            cats = [str(c) for c in plot.categories][:MAX_CHART_POINTS]
            for series in plot.series:
                vals = list(series.values)[:MAX_CHART_POINTS]
                pairs = ', '.join(f"{c}: {_fmt_value(v)}" for c, v in zip(cats, vals))
                lines.append(f"Chart data, {series.name}: {pairs}" if pairs else f"Chart data, {series.name}")
    except Exception:
        # Unreadable chart data must never break the whole run.
        pass
    return lines


def analyze_slide(slide) -> dict:
    """Return the text, speaker notes and visual-content counts of one slide."""
    parts: list[str] = []
    pictures = charts = tables = 0
    images: list[tuple[str, bytes]] = []
    for shape in _iter_shapes(slide.shapes):
        if getattr(shape, 'has_text_frame', False) and shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                t = para.text.strip()
                if t:
                    parts.append(t)
        if getattr(shape, 'has_table', False) and shape.has_table:
            tables += 1
            parts.extend(_table_lines(shape))
        if getattr(shape, 'has_chart', False) and shape.has_chart:
            charts += 1
            parts.extend(_chart_lines(shape))
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            pictures += 1
            if len(images) < MAX_IMAGES_PER_SLIDE:
                prepared = _prepare_image(shape)
                if prepared:
                    images.append(prepared)

    notes = ''
    if getattr(slide, 'has_notes_slide', False) and slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text.strip()

    text = '\n'.join(parts)
    if notes:
        text = (text + '\n' if text else '') + f"Speaker notes: {notes}"

    if text.strip():
        status = 'ready'
    elif pictures or charts:
        status = STATUS_VISUAL_ONLY
    else:
        status = STATUS_EMPTY
    return {'text': text, 'notes': notes, 'pictures': pictures, 'images': images,
            'charts': charts, 'tables': tables, 'status': status}


def analyze_slides(pptx_path: str) -> list[dict]:
    prs = Presentation(pptx_path)
    return [analyze_slide(slide) for slide in prs.slides]


def extract_slide_texts(pptx_path: str) -> list[str]:
    print("Step 1: Extracting slide content...")
    analyses = analyze_slides(pptx_path)
    for i, a in enumerate(analyses):
        extra = f", {a['tables']} table(s)" if a['tables'] else ''
        extra += f", {a['charts']} chart(s)" if a['charts'] else ''
        extra += f", {a['pictures']} picture(s)" if a['pictures'] else ''
        print(f"  Slide {i + 1}: {len(a['text'])} chars{extra} [{a['status']}]")
    print(f"  -> {len(analyses)} slides found\n")
    return [a['text'] for a in analyses]


# ── Step 2: Generate voiceover scripts with Gemini ────────────────────────────
LANGUAGES = {
    'en': 'English', 'hi': 'Hindi', 'ta': 'Tamil', 'te': 'Telugu', 'es': 'Spanish',
    'fr': 'French', 'de': 'German', 'pt': 'Portuguese', 'ja': 'Japanese',
    'ko': 'Korean', 'zh-CN': 'Chinese (Simplified)', 'ar': 'Arabic',
}


def _get_language(language: str | None = None) -> str:
    code = (language or os.environ.get('PPT_LANGUAGE', 'en')).strip() or 'en'
    if code not in LANGUAGES:
        raise ValueError(f"Unsupported language {code!r}. Choose one of: {', '.join(LANGUAGES)}")
    return code


def _clean_slide_text(text: str, max_chars: int = 7000) -> str:
    """Drop page counters and cap very long slides."""
    lines = [ln.strip() for ln in text.replace('\r', '\n').split('\n') if ln.strip()]
    lines = [ln for ln in lines if not re.fullmatch(r'\d{1,3}', ln)]
    out = re.sub(r'[ \t]+', ' ', '\n'.join(lines)).strip()
    if len(out) > max_chars:
        out = out[:max_chars].rstrip() + '\n[truncated]'
    return out


def _build_prompt(slide_number: int, slide_text: str, language: str = 'en', has_images: bool = False) -> str:
    rules = [
        "Use only information present in the slide" + (" text and images." if has_images else " text."),
        "Preserve important numbers, percentages, dates, and named entities exactly.",
        "Keep to 2-4 concise sentences.",
        "Sound natural and spoken, but do not add external facts.",
        "Do not start with 'This slide' or 'In this slide'.",
        "If a detail is unclear, skip it instead of guessing.",
        "Table rows are given as 'cell | cell'; read them as a table, not as symbols.",
        "State values as given; do not add forecasts, trends, causes or comparisons that the slide does not state.",
        f"Write the narration in {LANGUAGES[language]}.",
    ]
    if has_images:
        rules.append("The attached images are part of the slide: describe what they show, read any visible "
                     "text or numbers exactly, and never invent details that are not visible.")
    numbered = '\n'.join(f"{n}) {r}" for n, r in enumerate(rules, start=1))
    body = slide_text if slide_text.strip() else "(no text on this slide; use the attached images)"
    return (
        "You are a presentation narrator for business slides.\n"
        "Write narration that stays strictly grounded in the provided slide content.\n"
        f"Rules:\n{numbered}\n\n"
        f"Slide number: {slide_number}\n"
        f"Slide text:\n{body}\n\n"
        "Narration:"
    )


def _call_gemini(client, model, contents, config, attempts: int = 3) -> Any:
    """Call Gemini, retrying transient failures and empty replies."""
    last_exc: Exception | None = None
    for attempt in range(attempts):
        try:
            resp = client.models.generate_content(model=model, contents=contents, config=config)
            if (getattr(resp, 'text', '') or '').strip():
                return resp
            last_exc = RuntimeError("Gemini returned an empty reply")
        except Exception as exc:  # network, quota, 5xx
            last_exc = exc
        if attempt < attempts - 1:
            time.sleep(2 ** attempt)
    raise RuntimeError(str(last_exc))


_NUM_RE = re.compile(r'\d[\d,]*(?:\.\d+)?')


def _numbers(text: str) -> set[str]:
    out = set()
    for m in _NUM_RE.findall(text):
        n = m.replace(',', '').rstrip('.')
        out.add(n.lstrip('0') or '0')
        if '.' in n:
            out.add(n.rstrip('0').rstrip('.').lstrip('0') or '0')
    return out


def ungrounded_numbers(script: str, source_text: str) -> list[str]:
    """Numbers spoken in the script that do not appear in the slide text."""
    allowed = _numbers(source_text)
    bad = []
    for m in _NUM_RE.findall(script):
        n = m.replace(',', '').rstrip('.')
        if not (_numbers(m) & allowed) and n not in bad:
            bad.append(n)
    return bad


def generate_voiceovers(slide_texts: list[str], model: str, api_key: str | None = None,
                        language: str | None = None,
                        slide_images: list[list[tuple[str, bytes]]] | None = None,
                        slide_numbers: list[int] | None = None) -> tuple[list[str], dict[str, float]]:
    """Return one script per slide ('' when a slide has no script) plus token usage.

    Slides with neither text nor images are left empty and slides whose request still
    fails after retries are left empty too; nothing is replaced by a fake 'Slide N.'
    script. If every slide that needed a script fails, the run stops with an error.
    Slides are generated in parallel (MAX_WORKERS) and returned in order.
    """
    print("Step 2: Generating voiceover scripts (Gemini)...")
    language = _get_language(language)
    api_key = (api_key or os.environ.get('GEMINI_API_KEY') or os.environ.get('GOOGLE_API_KEY') or '').strip()
    if not api_key:
        raise RuntimeError("Missing Gemini API key. Set GEMINI_API_KEY (or GOOGLE_API_KEY).")

    try:
        genai = import_module('google.genai')
        genai_types = import_module('google.genai.types')
    except ImportError as exc:
        raise RuntimeError("google-genai is not installed. Run: pip install google-genai") from exc

    client = genai.Client(api_key=api_key)
    config = genai_types.GenerateContentConfig(temperature=0.2, top_p=0.9, max_output_tokens=400)
    slide_images = slide_images or [[] for _ in slide_texts]
    numbers = slide_numbers or list(range(1, len(slide_texts) + 1))

    input_price_per_million = float(os.environ.get('GEMINI_INPUT_PRICE_PER_MILLION', '0.10'))
    output_price_per_million = float(os.environ.get('GEMINI_OUTPUT_PRICE_PER_MILLION', '0.40'))

    def work(i: int):
        text, images, number = slide_texts[i], slide_images[i], numbers[i]
        if not text.strip() and not images:
            return i, '', None, None
        prompt = _build_prompt(number, _clean_slide_text(text), language, has_images=bool(images))
        if images:
            parts = [genai_types.Part.from_bytes(data=data, mime_type=mime) for mime, data in images]
            contents = parts + [prompt]
        else:
            contents = prompt
        try:
            resp = _call_gemini(client, model, contents, config)
        except RuntimeError as exc:
            return i, '', None, str(exc)
        return i, resp.text.strip(), resp, None

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        results = list(pool.map(work, range(len(slide_texts))))

    voiceovers: list[str] = [''] * len(slide_texts)
    errors: list[str] = []
    attempted = 0
    total_input_tokens = total_output_tokens = total_tokens = 0
    for i, vo, resp, err in results:
        label = f"Slide {numbers[i]}"
        if resp is None and err is None:
            print(f"  {label}: nothing to narrate, skipped")
            continue
        attempted += 1
        if err:
            errors.append(f"{label}: {err}")
            print(f"  {label}: FAILED ({err})")
            continue
        usage = getattr(resp, 'usage_metadata', None)
        in_t = int(getattr(usage, 'prompt_token_count', 0) or 0)
        out_t = int(getattr(usage, 'candidates_token_count', 0) or 0)
        tot_t = int(getattr(usage, 'total_token_count', 0) or 0) or (in_t + out_t)
        total_input_tokens += in_t
        total_output_tokens += out_t
        total_tokens += tot_t
        voiceovers[i] = vo
        preview = vo[:75] + ('...' if len(vo) > 75 else '')
        print(f'  {label}: "{preview}" (tokens: in={in_t}, out={out_t}, total={tot_t})')

    if attempted and len(errors) == attempted:
        raise RuntimeError("Gemini failed for every slide. First error: " + errors[0])

    print()
    input_cost = input_price_per_million * (total_input_tokens / 1_000_000)
    output_cost = output_price_per_million * (total_output_tokens / 1_000_000)
    token_summary = {
        'input_tokens': float(total_input_tokens),
        'output_tokens': float(total_output_tokens),
        'total_tokens': float(total_tokens),
        'input_cost': input_cost,
        'output_cost': output_cost,
        'total_cost': input_cost + output_cost,
        'input_price_per_million': input_price_per_million,
        'output_price_per_million': output_price_per_million,
    }
    return voiceovers, token_summary


# Scripts expected for each language; Latin letters are always tolerated (names, acronyms).
_SCRIPTS = {
    'en': {'LATIN'}, 'es': {'LATIN'}, 'fr': {'LATIN'}, 'de': {'LATIN'}, 'pt': {'LATIN'},
    'hi': {'DEVANAGARI'}, 'ta': {'TAMIL'}, 'te': {'TELUGU'}, 'ar': {'ARABIC'},
    'ja': {'CJK', 'HIRAGANA', 'KATAKANA'}, 'ko': {'HANGUL', 'CJK'}, 'zh-CN': {'CJK'},
}


def wrong_script_letters(script: str, language: str) -> list[str]:
    """Letters from a writing system that does not belong in the chosen language.

    Small models sometimes drift into another script mid-sentence (for example a
    Bengali word inside a Tamil script); the text-to-speech would then mispronounce it.
    """
    allowed = _SCRIPTS.get(language, {'LATIN'}) | {'LATIN'}
    bad: list[str] = []
    for ch in script:
        if not ch.isalpha():
            continue
        script_name = unicodedata.name(ch, '').split(' ')[0]
        if script_name not in allowed and ch not in bad:
            bad.append(ch)
    return bad


def build_slide_report(analyses: list[dict], voiceovers: list[str], language: str | None = None) -> list[dict]:
    """Per-slide outcome: generated, skipped_empty, skipped_visual_only or failed.

    ``warnings`` lists numbers in a script that are not in the slide text (only checked
    for slides without images, because numbers on an image are legitimate) and, when a
    language is given, letters from a writing system that does not belong in it.
    """
    report = []
    for i, (a, vo) in enumerate(zip(analyses, voiceovers), start=1):
        warnings = []
        if vo.strip():
            status = STATUS_GENERATED
            if not a.get('images'):
                bad = ungrounded_numbers(vo, a['text'])
                if bad:
                    warnings.append("Numbers not found on the slide: " + ', '.join(bad))
        elif a['status'] in (STATUS_EMPTY, STATUS_VISUAL_ONLY):
            status = a['status']
        else:
            status = STATUS_FAILED
        if vo.strip() and language:
            odd = wrong_script_letters(vo, language)
            if odd:
                warnings.append(f"Letters that do not belong in {LANGUAGES[language]}: {' '.join(odd)}")
        report.append({'slide': i, 'status': status, 'script': vo, 'warnings': warnings})
    return report


# ── Step 3: Text → MP3 via gTTS ───────────────────────────────────────────────
def _normalize_tts_text(text: str) -> str:
    """
    Normalize narration text to reduce unnatural pauses in TTS playback.
    This helps produce a more natural 1x listening experience.
    """
    cleaned = text.replace('\r\n', '\n').replace('\r', '\n')
    cleaned = re.sub(r'\n+', '. ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()

    if cleaned and cleaned[-1] not in '.!?':
        cleaned += '.'

    return cleaned


MIN_SPEED, MAX_SPEED = 0.5, 2.0


def _get_audio_speed() -> float:
    """Get playback speed for generated narration audio."""
    raw = os.environ.get('PPT_AUDIO_SPEED', '1.2').strip()
    try:
        speed = float(raw)
    except ValueError as exc:
        raise ValueError(f"Invalid PPT_AUDIO_SPEED value: {raw!r}") from exc

    if not math.isfinite(speed) or not MIN_SPEED <= speed <= MAX_SPEED:
        raise ValueError(f"Audio speed must be between {MIN_SPEED} and {MAX_SPEED}, got {raw!r}")

    return speed


def _apply_audio_speed(path: str, speed: float) -> None:
    """Apply playback speed to an MP3 file in place."""
    if abs(speed - 1.0) < 1e-9:
        return

    ffmpeg_exe = shutil.which('ffmpeg')
    if ffmpeg_exe is None:
        try:
            imageio_ffmpeg = import_module('imageio_ffmpeg')
        except ImportError as exc:
            raise RuntimeError(
                "FFmpeg is required for MP3 speed changes. Install system ffmpeg or: "
                "pip install imageio-ffmpeg"
            ) from exc
        ffmpeg_exe = imageio_ffmpeg.get_ffmpeg_exe()

    # ffmpeg's atempo accepts 0.5..2.0, so split into chained filters if needed.
    factors: list[float] = []
    remaining = speed
    while remaining > 2.0:
        factors.append(2.0)
        remaining /= 2.0
    while remaining < 0.5:
        factors.append(0.5)
        remaining /= 0.5
    factors.append(remaining)
    atempo = ','.join(f'atempo={factor:.6f}' for factor in factors)

    tmp_path = f"{path}.speedtmp.mp3"
    cmd = [
        ffmpeg_exe,
        '-y',
        '-i', path,
        '-filter:a', atempo,
        '-vn',
        tmp_path,
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        stderr_tail = (proc.stderr or '').strip().splitlines()
        details = '\n'.join(stderr_tail[-8:]) if stderr_tail else 'Unknown ffmpeg error.'
        raise RuntimeError(f"Failed to apply audio speed with ffmpeg:\n{details}")

    os.replace(tmp_path, path)


def generate_audio_files(voiceovers: list[str], out_dir: str, language: str | None = None) -> list[str]:
    audio_speed = _get_audio_speed()
    language = _get_language(language)
    print(f"Step 3: Converting voiceovers to audio (gTTS, {LANGUAGES[language]}, {audio_speed:.2f}x)...")
    paths = []
    for i, text in enumerate(voiceovers):
        path = os.path.join(out_dir, f"slide_{i + 1:02d}.mp3")
        if not text.strip():
            print(f"  Slide {i + 1}: no script, no audio")
            paths.append(path)  # file is never written; embedding skips it
            continue
        print(f"  Slide {i + 1}...")
        tts_text = _normalize_tts_text(text)
        gTTS(text=tts_text, lang=language, slow=False).save(path)
        _apply_audio_speed(path, audio_speed)
        paths.append(path)
    print()
    return paths


# ── Step 4: Embed audio into PPTX ─────────────────────────────────────────────
def _get_next_rel_id(rels_root) -> str:
    """Find the next unused rId number."""
    used = set()
    for rel in rels_root.findall(f'{{{REL_NS}}}Relationship'):
        rid = rel.get('Id', '')
        if rid.startswith('rId'):
            try:
                used.add(int(rid[3:]))
            except ValueError:
                pass
    return f'rId{max(used, default=0) + 1}'


def _get_next_shape_id(slide_root) -> int:
    """Find the highest existing shape id and return id+1."""
    used = set()
    for el in slide_root.iter():
        v = el.get('id')
        if v:
            try:
                used.add(int(v))
            except ValueError:
                pass
    return max(used, default=0) + 1


def _make_audio_shape(shape_id: int, audio_link_r_id: str, media_embed_r_id: str):
    """
    Build a hidden audio shape (positioned off-screen at -1in, -1in).
    The shape references the audio file via <a:audioFile r:link="rId">.
    """
    sp = etree.Element(f'{{{P_NS}}}sp')

    nvSpPr = etree.SubElement(sp, f'{{{P_NS}}}nvSpPr')
    etree.SubElement(nvSpPr, f'{{{P_NS}}}cNvPr',
                     id=str(shape_id), name=f'AudioShape_{shape_id}')
    etree.SubElement(nvSpPr, f'{{{P_NS}}}cNvSpPr')
    nvPr = etree.SubElement(nvSpPr, f'{{{P_NS}}}nvPr')
    af = etree.SubElement(nvPr, f'{{{A_NS}}}audioFile')
    af.set(f'{{{R_NS}}}link', audio_link_r_id)

    # PowerPoint expects an Office 2010 media extension that embeds the media rel.
    ext_lst = etree.SubElement(nvPr, f'{{{P_NS}}}extLst')
    ext = etree.SubElement(ext_lst, f'{{{P_NS}}}ext')
    ext.set('uri', '{DAA4B4D4-2A88-4E4E-A5AB-9C7D1A2902A8}')
    media = etree.SubElement(ext, f'{{{P14_NS}}}media')
    media.set(f'{{{R_NS}}}embed', media_embed_r_id)

    spPr = etree.SubElement(sp, f'{{{P_NS}}}spPr')
    xfrm = etree.SubElement(spPr, f'{{{A_NS}}}xfrm')
    etree.SubElement(xfrm, f'{{{A_NS}}}off', x='-914400', y='-914400')   # off-screen
    etree.SubElement(xfrm, f'{{{A_NS}}}ext', cx='914400', cy='914400')
    prstGeom = etree.SubElement(spPr, f'{{{A_NS}}}prstGeom', prst='rect')
    etree.SubElement(prstGeom, f'{{{A_NS}}}avLst')

    return sp


def _make_timing(shape_id: int):
    """
    Build a <p:timing> element that auto-plays the audio when the slide opens.
    delay="0" on the outer stCondLst means "start immediately" (not on click).
    """
    timing = etree.Element(f'{{{P_NS}}}timing')
    tnLst  = etree.SubElement(timing, f'{{{P_NS}}}tnLst')
    par0   = etree.SubElement(tnLst, f'{{{P_NS}}}par')

    cTn1 = etree.SubElement(par0, f'{{{P_NS}}}cTn',
                             id='1', dur='indefinite', restart='never', nodeType='tmRoot')
    cl1  = etree.SubElement(cTn1, f'{{{P_NS}}}childTnLst')

    seq  = etree.SubElement(cl1, f'{{{P_NS}}}seq', concurrent='1', nextAc='seek')
    cTn2 = etree.SubElement(seq, f'{{{P_NS}}}cTn',
                             id='2', dur='indefinite', nodeType='mainSeq')
    cl2  = etree.SubElement(cTn2, f'{{{P_NS}}}childTnLst')

    # Outer animation group — delay="0" = auto-play on slide open
    par3 = etree.SubElement(cl2, f'{{{P_NS}}}par')
    cTn3 = etree.SubElement(par3, f'{{{P_NS}}}cTn', id='3', fill='hold')
    sc3  = etree.SubElement(cTn3, f'{{{P_NS}}}stCondLst')
    etree.SubElement(sc3, f'{{{P_NS}}}cond', delay='0')
    cl3  = etree.SubElement(cTn3, f'{{{P_NS}}}childTnLst')

    # Inner animation group
    par4 = etree.SubElement(cl3, f'{{{P_NS}}}par')
    cTn4 = etree.SubElement(par4, f'{{{P_NS}}}cTn', id='4', fill='hold')
    sc4  = etree.SubElement(cTn4, f'{{{P_NS}}}stCondLst')
    etree.SubElement(sc4, f'{{{P_NS}}}cond', delay='0')
    cl4  = etree.SubElement(cTn4, f'{{{P_NS}}}childTnLst')

    # Audio playback node targeting our shape
    audio_el = etree.SubElement(cl4, f'{{{P_NS}}}audio')
    cMedia   = etree.SubElement(audio_el, f'{{{P_NS}}}cMediaNode',
                                vol='80000', mute='0', numSld='0', showWhenStopped='1')
    etree.SubElement(cMedia, f'{{{P_NS}}}cTn', id='5', fill='hold')
    tgtEl = etree.SubElement(cMedia, f'{{{P_NS}}}tgtEl')
    etree.SubElement(tgtEl, f'{{{P_NS}}}spTgt', spid=str(shape_id))

    # prev / next navigation conditions
    prevCL = etree.SubElement(seq, f'{{{P_NS}}}prevCondLst')
    prevC  = etree.SubElement(prevCL, f'{{{P_NS}}}cond', evt='onPrev', delay='0')
    etree.SubElement(prevC, f'{{{P_NS}}}tn')

    nextCL = etree.SubElement(seq, f'{{{P_NS}}}nextCondLst')
    nextC  = etree.SubElement(nextCL, f'{{{P_NS}}}cond', evt='onNext', delay='0')
    etree.SubElement(nextC, f'{{{P_NS}}}tn')

    etree.SubElement(timing, f'{{{P_NS}}}bldLst')
    return timing


def _ensure_mp3_content_type(tmp_dir: str):
    """Add MP3 content type to [Content_Types].xml if not already present."""
    ct_path = os.path.join(tmp_dir, '[Content_Types].xml')
    tree = etree.parse(ct_path)
    root = tree.getroot()
    for d in root.findall(f'{{{CT_NS}}}Default'):
        if d.get('Extension', '').lower() == 'mp3':
            return
    d = etree.SubElement(root, f'{{{CT_NS}}}Default')
    d.set('Extension', 'mp3')
    d.set('ContentType', 'audio/mpeg')
    with open(ct_path, 'wb') as f:
        f.write(etree.tostring(root, xml_declaration=True,
                               encoding='UTF-8', standalone=True))


def embed_audio_into_pptx(pptx_path: str, audio_paths: list[str], output_path: str):
    print("Step 4: Embedding audio into PPTX...")
    tmp = tempfile.mkdtemp()
    try:
        # Unpack the PPTX (it's a ZIP)
        with zipfile.ZipFile(pptx_path, 'r') as z:
            z.extractall(tmp)

        slides_dir = os.path.join(tmp, 'ppt', 'slides')
        rels_dir   = os.path.join(slides_dir, '_rels')
        media_dir  = os.path.join(tmp, 'ppt', 'media')
        os.makedirs(media_dir, exist_ok=True)
        os.makedirs(rels_dir, exist_ok=True)

        # Sorted slide XML files (slide1.xml, slide2.xml, ...)
        slide_files = sorted(
            [f for f in os.listdir(slides_dir)
             if f.startswith('slide') and f.endswith('.xml')],
            key=lambda x: int(''.join(filter(str.isdigit, x)) or '0')
        )

        for i, (slide_file, audio_path) in enumerate(zip(slide_files, audio_paths)):
            if not os.path.isfile(audio_path):
                print(f"  Slide {i + 1}: audio file missing — skipped")
                continue

            print(f"  Slide {i + 1} ({slide_file})")

            # 1. Copy MP3 into ppt/media/
            audio_fname = f'audio_{i + 1:02d}.mp3'
            shutil.copy2(audio_path, os.path.join(media_dir, audio_fname))

            # 2. Add audio/media relationships to slide .rels file
            rels_path = os.path.join(rels_dir, f'{slide_file}.rels')
            if os.path.exists(rels_path):
                rels_root = etree.parse(rels_path).getroot()
            else:
                rels_root = etree.Element(f'{{{REL_NS}}}Relationships')

            audio_r_id = _get_next_rel_id(rels_root)
            audio_rel = etree.SubElement(rels_root, f'{{{REL_NS}}}Relationship')
            audio_rel.set('Id', audio_r_id)
            audio_rel.set('Type', AUDIO_REL_TYPE)
            audio_rel.set('Target', f'../media/{audio_fname}')

            media_r_id = _get_next_rel_id(rels_root)
            media_rel = etree.SubElement(rels_root, f'{{{REL_NS}}}Relationship')
            media_rel.set('Id', media_r_id)
            media_rel.set('Type', MEDIA_REL_TYPE)
            media_rel.set('Target', f'../media/{audio_fname}')

            with open(rels_path, 'wb') as f:
                f.write(etree.tostring(rels_root, xml_declaration=True,
                                       encoding='UTF-8', standalone=True))

            # 3. Add hidden audio shape to the slide's spTree
            slide_path = os.path.join(slides_dir, slide_file)
            slide_root = etree.parse(slide_path).getroot()

            sp_tree = slide_root.find(f'.//{{{P_NS}}}spTree')
            if sp_tree is None:
                print(f"    WARNING: no spTree found — skipped")
                continue

            shape_id = _get_next_shape_id(slide_root)
            sp_tree.append(_make_audio_shape(shape_id, audio_r_id, media_r_id))

            # 4. Replace slide timing with auto-play timing
            for old_timing in slide_root.findall(f'{{{P_NS}}}timing'):
                slide_root.remove(old_timing)
            slide_root.append(_make_timing(shape_id))

            with open(slide_path, 'wb') as f:
                f.write(etree.tostring(slide_root, xml_declaration=True,
                                       encoding='UTF-8', standalone=True))

        # 5. Register MP3 content type
        _ensure_mp3_content_type(tmp)

        # 6. Re-pack as PPTX
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as z:
            for dirpath, _, filenames in os.walk(tmp):
                for fname in filenames:
                    fpath   = os.path.join(dirpath, fname)
                    arcname = os.path.relpath(fpath, tmp)
                    z.write(fpath, arcname)

        print(f"\n  Saved -> {output_path}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def embed_audio_with_powerpoint(pptx_path: str, audio_paths: list[str], output_path: str):
    """Embed audio using native PowerPoint automation on Windows."""
    print("Step 4: Embedding audio into PPTX (PowerPoint COM)...")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "pywin32 is required for PowerPoint COM embedding on Windows. "
            "Install it with: pip install pywin32"
        ) from exc

    abs_input = str(Path(pptx_path).resolve())
    abs_output = str(Path(output_path).resolve())
    abs_audio_paths = [str(Path(p).resolve()) for p in audio_paths]

    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        app = win32com.client.DispatchEx('PowerPoint.Application')
        presentation = app.Presentations.Open(abs_input, WithWindow=False)

        slide_count = presentation.Slides.Count
        for i, audio_path in enumerate(abs_audio_paths):
            if i + 1 > slide_count:
                break
            if not os.path.isfile(audio_path):
                print(f"  Slide {i + 1}: audio file missing — skipped")
                continue

            print(f"  Slide {i + 1}...")
            slide = presentation.Slides(i + 1)

            try:
                media_shape = slide.Shapes.AddMediaObject2(
                    FileName=audio_path,
                    LinkToFile=False,
                    SaveWithDocument=True,
                    Left=-100.0,
                    Top=-100.0,
                    Width=1.0,
                    Height=1.0,
                )
            except Exception:
                media_shape = slide.Shapes.AddMediaObject(
                    FileName=audio_path,
                    LinkToFile=False,
                    SaveWithDocument=True,
                    Left=-100.0,
                    Top=-100.0,
                    Width=1.0,
                    Height=1.0,
                )

            play_settings = media_shape.AnimationSettings.PlaySettings
            play_settings.PlayOnEntry = True
            play_settings.HideWhileNotPlaying = True
            play_settings.StopAfterSlides = 1

        presentation.SaveCopyAs(abs_output)
        print(f"\n  Saved -> {output_path}")
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


def _add_autoplay_timing(slide, shape_id: int):
    """
    Make the media shape start automatically when the slide appears.
    python-pptx only adds a click-to-play media object, so this inserts the same
    "play automatically" timing node that PowerPoint writes itself. Animations the
    slide already has are left untouched: their ids and references are not renumbered,
    only the new nodes receive fresh unique ids.
    """
    sld = slide._element
    spid = str(shape_id)

    timing = sld.find(f'{{{P_NS}}}timing')
    if timing is None:
        timing = etree.Element(f'{{{P_NS}}}timing')
        ext = sld.find(f'{{{P_NS}}}extLst')  # schema order: ... transition, timing, extLst
        if ext is not None:
            ext.addprevious(timing)
        else:
            sld.append(timing)
        tn_lst = etree.SubElement(timing, f'{{{P_NS}}}tnLst')
        root_par = etree.SubElement(tn_lst, f'{{{P_NS}}}par')
        root_ctn = etree.SubElement(root_par, f'{{{P_NS}}}cTn',
                                    id='0', dur='indefinite', restart='never', nodeType='tmRoot')
        etree.SubElement(root_ctn, f'{{{P_NS}}}childTnLst')

    def used_ids():
        return {int(c.get('id')) for c in timing.iter(f'{{{P_NS}}}cTn') if (c.get('id') or '0').isdigit() and c.get('id') != '0'}

    def fresh_id():
        ids = used_ids()
        return str(max(ids, default=0) + 1)

    root_ctn = timing.find(f'.//{{{P_NS}}}cTn[@nodeType="tmRoot"]')
    root_children = root_ctn.find(f'{{{P_NS}}}childTnLst')
    if root_ctn.get('id') in (None, '0'):
        root_ctn.set('id', fresh_id())

    main_ctn = timing.find(f'.//{{{P_NS}}}cTn[@nodeType="mainSeq"]')
    if main_ctn is None:
        seq = etree.Element(f'{{{P_NS}}}seq', concurrent='1', nextAc='seek')
        main_ctn = etree.SubElement(seq, f'{{{P_NS}}}cTn', id=fresh_id(), dur='indefinite', nodeType='mainSeq')
        etree.SubElement(main_ctn, f'{{{P_NS}}}childTnLst')
        prev = etree.SubElement(seq, f'{{{P_NS}}}prevCondLst')
        prev_c = etree.SubElement(prev, f'{{{P_NS}}}cond', evt='onPrev', delay='0')
        etree.SubElement(prev_c, f'{{{P_NS}}}tgtEl').append(etree.Element(f'{{{P_NS}}}sldTgt'))
        nxt = etree.SubElement(seq, f'{{{P_NS}}}nextCondLst')
        nxt_c = etree.SubElement(nxt, f'{{{P_NS}}}cond', evt='onNext', delay='0')
        etree.SubElement(nxt_c, f'{{{P_NS}}}tgtEl').append(etree.Element(f'{{{P_NS}}}sldTgt'))
        root_children.insert(0, seq)
    main_seq_children = main_ctn.find(f'{{{P_NS}}}childTnLst')
    main_id = main_ctn.get('id')

    xml = (
        f'<p:par xmlns:p="{P_NS}"><p:cTn id="0" fill="hold">'
        f'<p:stCondLst><p:cond delay="indefinite"/>'
        f'<p:cond evt="onBegin" delay="0"><p:tn val="{main_id}"/></p:cond></p:stCondLst>'
        '<p:childTnLst><p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        '<p:childTnLst><p:par><p:cTn id="0" presetID="1" presetClass="mediacall" presetSubtype="0" '
        'fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        '<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>'
        f'<p:cTn id="0" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        '</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        '</p:childTnLst></p:cTn></p:par>'
    )
    auto_par = etree.fromstring(xml)
    main_seq_children.insert(0, auto_par)

    # The media node must exist for the target shape.
    for node in timing.iter(f'{{{P_NS}}}video', f'{{{P_NS}}}audio'):
        tgt = node.find(f'.//{{{P_NS}}}spTgt')
        if tgt is not None and tgt.get('spid') == spid:
            break
    else:
        media = etree.SubElement(root_children, f'{{{P_NS}}}video')
        cmedia = etree.SubElement(media, f'{{{P_NS}}}cMediaNode', vol='80000')
        mctn = etree.SubElement(cmedia, f'{{{P_NS}}}cTn', id='0', fill='hold', display='0')
        sc = etree.SubElement(mctn, f'{{{P_NS}}}stCondLst')
        etree.SubElement(sc, f'{{{P_NS}}}cond', delay='indefinite')
        tgt_el = etree.SubElement(cmedia, f'{{{P_NS}}}tgtEl')
        etree.SubElement(tgt_el, f'{{{P_NS}}}spTgt', spid=spid)

    # Give every new node (id="0") a unique id; existing ids stay as they were.
    for ctn in timing.iter(f'{{{P_NS}}}cTn'):
        if ctn.get('id') == '0':
            ctn.set('id', fresh_id())


def embed_audio_with_python_pptx(pptx_path: str, audio_paths: list[str], output_path: str):
    """
    Embed audio via python-pptx media shapes, then add PowerPoint's own
    "play automatically" timing so each slide narrates itself when it opens.
    """
    print("Step 4: Embedding audio into PPTX (python-pptx)...")
    prs = Presentation(pptx_path)

    for i, audio_path in enumerate(audio_paths):
        if i >= len(prs.slides):
            break
        if not os.path.isfile(audio_path):
            print(f"  Slide {i + 1}: audio file missing — skipped")
            continue

        print(f"  Slide {i + 1}...")
        slide = prs.slides[i]
        # Tiny media shape parked just off the slide, started automatically.
        movie = slide.shapes.add_movie(
            movie_file=audio_path,
            left=Emu(-182880),
            top=Emu(-182880),
            width=Emu(91440),
            height=Emu(91440),
            mime_type='audio/mpeg',
        )
        _add_autoplay_timing(slide, movie.shape_id)

    prs.save(output_path)
    print(f"\n  Saved -> {output_path}")


def embed_audio(pptx_path: str, audio_paths: list[str], output_path: str):
    """
    Embed audio with a robust strategy:
    - On Windows, prefer native PowerPoint COM embedding for maximum compatibility.
    - On non-Windows, prefer python-pptx media embedding.
    - Fall back to OOXML if other methods fail.
    """
    method = os.environ.get('PPT_AUDIO_EMBED_METHOD', 'auto').strip().lower()

    if method in ('auto', 'com') and sys.platform.startswith('win'):
        try:
            embed_audio_with_powerpoint(pptx_path, audio_paths, output_path)
            return
        except Exception as exc:
            if method == 'com':
                raise
            print(
                f"WARNING: PowerPoint COM embedding failed ({exc}). "
                "Falling back to python-pptx/OOXML."
            )

    if method in ('auto', 'python-pptx'):
        try:
            embed_audio_with_python_pptx(pptx_path, audio_paths, output_path)
            return
        except Exception as exc:
            if method == 'python-pptx':
                raise
            print(f"WARNING: python-pptx embedding failed ({exc}). Falling back to OOXML.")

    embed_audio_into_pptx(pptx_path, audio_paths, output_path)


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    # Load environment variables from .env so credentials are available.
    load_dotenv()

    # Resolve input path
    if len(sys.argv) >= 2:
        input_path = sys.argv[1]
    else:
        pptx_files = sorted(Path('.').glob('*.pptx'))
        if not pptx_files:
            print("No .pptx file found in current directory.")
            print("Usage: python generate_voice_ppt.py input.pptx [output.pptx]")
            sys.exit(1)
        input_path = str(pptx_files[0])
        print(f"Auto-detected: {input_path}")

    # Resolve output path
    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        stem = Path(input_path).stem
        output_path = str(Path(input_path).parent / f"{stem}_with_audio.pptx")

    print(f"\n{'=' * 60}")
    print(f"  PPT Voice Generation")
    print(f"  Input : {Path(input_path).name}")
    print(f"  Output: {Path(output_path).name}")
    print(f"{'=' * 60}\n")

    llm_model = os.environ.get('GEMINI_MODEL', 'gemini-3.5-flash-lite')
    print(f"Using Gemini model: {llm_model}")

    tmp_audio = tempfile.mkdtemp()
    try:
        analyses    = analyze_slides(input_path)
        texts       = extract_slide_texts(input_path)
        voiceovers, token_summary = generate_voiceovers(
            texts, llm_model, slide_images=[a['images'] for a in analyses])
        report      = build_slide_report(analyses, voiceovers)

        print(f"{'=' * 60}")
        print("  LLM Token & Cost Summary")
        print(f"  Input Tokens : {int(token_summary['input_tokens']):,}")
        print(f"  Output Tokens: {int(token_summary['output_tokens']):,}")
        print(f"  Total Tokens : {int(token_summary['total_tokens']):,}")
        print(
            f"  Input Cost   : ${token_summary['input_cost']:.6f} "
            f"(@ ${token_summary['input_price_per_million']:.2f}/1M)"
        )
        print(
            f"  Output Cost  : ${token_summary['output_cost']:.6f} "
            f"(@ ${token_summary['output_price_per_million']:.2f}/1M)"
        )
        print(f"  Total Cost   : ${token_summary['total_cost']:.6f}")
        print(f"{'=' * 60}\n")

        audio_paths = generate_audio_files(voiceovers, tmp_audio)
        embed_audio(input_path, audio_paths, output_path)

        skipped = [r for r in report if r['status'] != STATUS_GENERATED]
        if skipped:
            print("\n  Slides without narration:")
            for r in skipped:
                print(f"    Slide {r['slide']}: {r['status']}")

        print(f"\n{'=' * 60}")
        print(f"  Done!  ->  {Path(output_path).name}")
        print(f"{'=' * 60}")
    finally:
        shutil.rmtree(tmp_audio, ignore_errors=True)


if __name__ == '__main__':
    main()
