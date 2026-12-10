from __future__ import annotations

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path

import streamlit as st
from dotenv import load_dotenv

import generate_voice_ppt as g

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


def _default_model() -> str:
    return os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite")


def _load_secret_env_vars() -> None:
    """Populate process env from Streamlit secrets for hosted deployments.

    Running locally without a secrets file is fine: the key can be pasted in the app.
    """
    direct_keys = [
        "GEMINI_API_KEY",
        "GOOGLE_API_KEY",
        "GEMINI_MODEL",
        "GEMINI_INPUT_PRICE_PER_MILLION",
        "GEMINI_OUTPUT_PRICE_PER_MILLION",
        "PPT_LANGUAGE",
    ]
    try:
        for key in direct_keys:
            if key in st.secrets and key not in os.environ:
                os.environ[key] = str(st.secrets[key])

        if "env" in st.secrets:
            for key, value in st.secrets["env"].items():
                if key not in os.environ:
                    os.environ[key] = str(value)
    except FileNotFoundError:
        pass
    except Exception as exc:  # StreamlitSecretNotFoundError subclasses Exception
        if type(exc).__name__ != "StreamlitSecretNotFoundError":
            raise


@contextmanager
def _temp_env(**values: str):
    """Set environment variables for the duration of a block, then restore them."""
    previous = {k: os.environ.get(k) for k in values}
    try:
        os.environ.update(values)
        yield
    finally:
        for key, old in previous.items():
            if old is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = old


def generate_scripts(uploaded_name: str, uploaded_bytes: bytes, model: str,
                     api_key: str | None, language: str) -> dict:
    """Step 1: read the deck and write a script for every slide that has something to narrate."""
    with tempfile.TemporaryDirectory() as tmp_dir:
        path = Path(tmp_dir) / (Path(uploaded_name).name or "input.pptx")
        path.write_bytes(uploaded_bytes)
        analyses = g.analyze_slides(str(path))
    scripts, token_summary = g.generate_voiceovers(
        [a["text"] for a in analyses],
        model,
        api_key=api_key,
        language=language,
        slide_images=[a["images"] for a in analyses],
    )
    return {
        "name": Path(uploaded_name).name or "input.pptx",
        "bytes": uploaded_bytes,
        "analyses": analyses,
        "scripts": scripts,
        "token_summary": token_summary,
        "language": language,
    }


def regenerate_slide(job: dict, index: int, model: str, api_key: str | None) -> str:
    """Write a new script for one slide. Returns '' if Gemini could not produce one."""
    a = job["analyses"][index]
    try:
        scripts, summary = g.generate_voiceovers(
            [a["text"]], model, api_key=api_key, language=job["language"],
            slide_images=[a["images"]], slide_numbers=[index + 1],
        )
    except RuntimeError:
        return ""
    for key in ("input_tokens", "output_tokens", "total_tokens", "input_cost", "output_cost", "total_cost"):
        job["token_summary"][key] += summary[key]
    return scripts[0]


def build_ppt(job: dict, scripts: list[str], audio_speed: float, embed_method: str) -> tuple[bytes, str]:
    """Step 2: turn the reviewed scripts into audio and embed it with autoplay."""
    with _temp_env(PPT_AUDIO_SPEED=f"{audio_speed:.2f}", PPT_AUDIO_EMBED_METHOD=embed_method):
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            input_path = tmp / job["name"]
            input_path.write_bytes(job["bytes"])
            output_path = tmp / f"{input_path.stem}_with_audio.pptx"
            audio_dir = tmp / "audio"
            audio_dir.mkdir()
            audio_paths = g.generate_audio_files(scripts, str(audio_dir), language=job["language"])
            g.embed_audio(str(input_path), audio_paths, str(output_path))
            return output_path.read_bytes(), output_path.name


STATUS_LABELS = {
    g.STATUS_GENERATED: "narrated",
    g.STATUS_EMPTY: "nothing to narrate (no text or images)",
    g.STATUS_VISUAL_ONLY: "pictures could not be read; type a script or skip",
    g.STATUS_FAILED: "Gemini did not return a script; regenerate or type one",
}


def _render_review(job: dict, model: str, api_key: str | None) -> list[str]:
    """Editable script per slide. Returns the current text of every script."""
    rev = job.setdefault("rev", [0] * len(job["scripts"]))
    keys = [f"script_{job['id']}_{i}_{rev[i]}" for i in range(len(job["scripts"]))]
    current = [st.session_state.get(k, job["scripts"][i]) for i, k in enumerate(keys)]
    report = g.build_slide_report(job["analyses"], current, job["language"])

    for i, r in enumerate(report):
        a = job["analyses"][i]
        mark = "OK" if r["status"] == g.STATUS_GENERATED and not r["warnings"] else "CHECK"
        with st.expander(f"Slide {i + 1}: {STATUS_LABELS[r['status']]} [{mark}]",
                         expanded=r["status"] != g.STATUS_GENERATED or bool(r["warnings"])):
            st.text_area("Script", value=job["scripts"][i], key=keys[i], height=140,
                         label_visibility="collapsed")
            for w in r["warnings"]:
                st.warning(w + ". Edit the script if this is wrong.")
            if a["images"]:
                st.caption(f"{len(a['images'])} picture(s) on this slide were read by Gemini.")
            if st.button("Write this slide again", key=f"regen_{job['id']}_{i}_{rev[i]}"):
                with st.spinner(f"Rewriting slide {i + 1}..."):
                    job["scripts"][i] = regenerate_slide(job, i, model, api_key)
                rev[i] += 1
                st.rerun()
    return [st.session_state.get(k, job["scripts"][i]) for i, k in enumerate(keys)]


def main() -> None:
    load_dotenv()
    _load_secret_env_vars()

    st.set_page_config(page_title="PPT Voice Generator", page_icon="🔊", layout="centered")
    st.title("PPT Voice Generator")
    st.write(
        "Upload a .pptx file, review the voiceover Gemini writes for each slide, "
        "and download a new PPT with embedded autoplay audio."
    )

    with st.expander("Settings", expanded=True):
        model = st.text_input("LLM model", value=_default_model())
        gemini_api_key = st.text_input(
            "Gemini API key",
            type="password",
            placeholder="Paste your Gemini key (AIza...)",
            help="Used only for this run. Leave empty to use app secrets.",
        )
        audio_speed = st.slider("Audio speed", min_value=0.75, max_value=2.00, value=1.20, step=0.05)
        language = st.selectbox(
            "Narration language",
            options=list(g.LANGUAGES),
            format_func=lambda code: g.LANGUAGES[code],
            index=0,
        )
        embed_method = st.selectbox("Embed method", options=["auto", "com", "python-pptx", "ooxml"], index=0)

    has_key = bool(gemini_api_key.strip()) or bool(os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY"))
    if not has_key:
        st.warning("Paste a Gemini API key above or set GEMINI_API_KEY in secrets before running generation.")
    api_key = gemini_api_key.strip() or None

    uploaded_file = st.file_uploader("Upload PowerPoint", type=["pptx"])
    if st.button("Generate scripts", type="primary", use_container_width=True):
        if uploaded_file is None:
            st.error("Upload a .pptx file to continue.")
        else:
            with st.spinner("Reading the deck and writing scripts. This can take a minute..."):
                try:
                    job = generate_scripts(uploaded_file.name, uploaded_file.getvalue(), model, api_key, language)
                except Exception as exc:
                    st.error(f"Generation failed: {exc}")
                    st.stop()
            job["id"] = os.urandom(4).hex()
            st.session_state["job"] = job
            st.session_state.pop("result", None)

    job = st.session_state.get("job")
    if not job:
        return

    st.divider()
    st.subheader("Review scripts")
    st.caption(
        f"{job['name']} - scripts written in {g.LANGUAGES[job['language']]}. "
        "Edit any script, fill in a skipped slide, or rewrite one; nothing is final until you build."
    )
    scripts = _render_review(job, model, api_key)
    report = g.build_slide_report(job["analyses"], scripts, job["language"])
    narrated = sum(1 for r in report if r["status"] == g.STATUS_GENERATED)

    if st.button("Build narrated PPT", type="primary", use_container_width=True):
        if narrated == 0:
            st.error("No slide has a script yet.")
        else:
            with st.spinner("Creating audio and embedding it. This can take a few minutes..."):
                try:
                    out_bytes, out_name = build_ppt(job, scripts, audio_speed, embed_method)
                except Exception as exc:
                    st.error(f"Build failed: {exc}")
                    st.stop()
            st.session_state["result"] = {
                "bytes": out_bytes, "name": out_name, "narrated": narrated, "total": len(report),
            }

    result = st.session_state.get("result")
    if result:
        if result["narrated"] < result["total"]:
            st.warning(f"{result['narrated']} of {result['total']} slides narrated; the others have no audio.")
        else:
            st.success("Done. Every slide is narrated.")
        st.download_button(
            label="Download Output PPT",
            data=result["bytes"],
            file_name=result["name"],
            mime=PPTX_MIME,
            use_container_width=True,
        )

    ts = job["token_summary"]
    st.subheader("Run Summary")
    st.write(f"Slides: {len(report)} ({narrated} with a script)")
    st.write(f"Input tokens: {int(ts.get('input_tokens', 0)):,}")
    st.write(f"Output tokens: {int(ts.get('output_tokens', 0)):,}")
    st.write(f"Total tokens: {int(ts.get('total_tokens', 0)):,}")
    st.write(f"Estimated total LLM cost: ${ts.get('total_cost', 0.0):.6f}")


if __name__ == "__main__":
    main()
