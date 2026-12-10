"""Drive the Streamlit app headlessly with a fake Gemini and fake speech."""
import shutil
import subprocess
import sys
import types
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches
from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import generate_voice_ppt as g  # noqa: E402
import streamlit_app as app  # noqa: E402


@pytest.fixture()
def deck_bytes(tmp_path):
    prs = Presentation()
    for text in ("Revenue grew 12% in Q3", "Costs fell 4%"):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = text
    prs.slides.add_slide(prs.slide_layouts[6])  # empty third slide
    p = tmp_path / "d.pptx"
    prs.save(p)
    return p.read_bytes()


@pytest.fixture()
def fakes(monkeypatch):
    calls = {"gen": []}

    def fake_generate(texts, model, api_key=None, language=None, slide_images=None, slide_numbers=None):
        calls["gen"].append((list(texts), slide_numbers))
        out = [f"Script for {t.split()[0]}." if t.strip() else "" for t in texts]
        return out, {k: 1.0 for k in ("input_tokens", "output_tokens", "total_tokens",
                                       "input_cost", "output_cost", "total_cost")}

    def fake_audio(voiceovers, out_dir, language=None):
        ff = shutil.which("ffmpeg")
        paths = []
        for i, v in enumerate(voiceovers):
            path = str(Path(out_dir) / f"s{i}.mp3")
            if v.strip():
                subprocess.run([ff, "-y", "-f", "lavfi", "-i", "anullsrc=r=22050:cl=mono", "-t", "1",
                                "-q:a", "9", path], capture_output=True, check=True)
            paths.append(path)
        return paths

    monkeypatch.setattr(g, "generate_voiceovers", fake_generate)
    monkeypatch.setattr(g, "generate_audio_files", fake_audio)
    return calls


def test_generate_then_build(deck_bytes, fakes):
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    assert job["scripts"] == ["Script for Revenue.", "Script for Costs.", ""]
    out, name = app.build_ppt(job, ["Edited one.", "Script for Costs.", ""], 1.2, "python-pptx")
    assert name == "d_with_audio.pptx"
    prs = Presentation(__import__("io").BytesIO(out))
    media = [sum(1 for sh in s.shapes if sh.shape_type is not None and "MEDIA" in str(sh.shape_type)) for s in prs.slides]
    assert media == [1, 1, 0]  # empty slide stays silent


def test_user_can_fill_a_skipped_slide(deck_bytes, fakes):
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    out, _ = app.build_ppt(job, ["a.", "b.", "My own words for slide three."], 1.2, "python-pptx")
    prs = Presentation(__import__("io").BytesIO(out))
    assert len(prs.slides) == 3
    assert any("MEDIA" in str(sh.shape_type) for sh in prs.slides[2].shapes)


def test_env_is_restored(deck_bytes, fakes, monkeypatch):
    monkeypatch.delenv("PPT_AUDIO_SPEED", raising=False)
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    app.build_ppt(job, ["a.", "b.", ""], 1.5, "python-pptx")
    import os
    assert "PPT_AUDIO_SPEED" not in os.environ


def test_regenerate_one_slide(deck_bytes, fakes):
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    new = app.regenerate_slide(job, 1, "m", "k")
    assert new == "Script for Costs."
    assert fakes["gen"][-1] == (["Costs fell 4%"], [2])  # keeps the real slide number


def test_review_screen_renders_and_flags(deck_bytes, fakes):
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    job["scripts"][0] = "Revenue grew 12% and 99 stores opened."
    job["id"] = "t"
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=30)
    at.session_state["job"] = job
    at.run()
    assert not at.exception
    labels = [e.label for e in at.expander]
    assert any(l.startswith("Slide 1") and "CHECK" in l for l in labels)
    assert any(l.startswith("Slide 2") and "[OK]" in l for l in labels)
    assert any(l.startswith("Slide 3") and "nothing to narrate" in l for l in labels)
    assert any("99" in w.value for w in at.warning)
    assert [b.label for b in at.button if b.label == "Build narrated PPT"]


def test_editing_a_script_is_used(deck_bytes, fakes):
    job = app.generate_scripts("d.pptx", deck_bytes, "m", "k", "en")
    job["id"] = "t"
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=60)
    at.session_state["job"] = job
    at.run()
    at.text_area[2].set_value("Typed for the empty slide.").run()
    assert not at.exception
    label = [e.label for e in at.expander if e.label.startswith("Slide 3")][0]
    assert "narrated" in label and "nothing to narrate" not in label
    next(b for b in at.button if b.label == "Build narrated PPT").click().run()
    assert not at.exception
    assert at.session_state["result"]["narrated"] == 3


def test_first_screen_has_no_review_section():
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=30)
    at.run()
    assert not at.exception
    assert [b.label for b in at.button] == ["Generate scripts"]
