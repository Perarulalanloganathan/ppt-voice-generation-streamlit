from __future__ import annotations

import os
import tempfile
from pathlib import Path

import streamlit as st
from dotenv import load_dotenv

import generate_voice_ppt as g

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


def _default_model() -> str:
    return os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite")


def _load_secret_env_vars() -> None:
    """Populate process env from Streamlit secrets for hosted deployments."""
    direct_keys = [
        "GEMINI_API_KEY",
        "GOOGLE_API_KEY",
        "GEMINI_MODEL",
        "GEMINI_INPUT_PRICE_PER_MILLION",
        "GEMINI_OUTPUT_PRICE_PER_MILLION",
        "PPT_LANGUAGE",
    ]

    for key in direct_keys:
        if key in st.secrets and key not in os.environ:
            os.environ[key] = str(st.secrets[key])

    if "env" in st.secrets:
        env_block = st.secrets["env"]
        for key, value in env_block.items():
            if key not in os.environ:
                os.environ[key] = str(value)


def _run_pipeline(
    uploaded_name: str,
    uploaded_bytes: bytes,
    model: str,
    audio_speed: float,
    embed_method: str,
    gemini_api_key: str | None = None,
    language: str = "en",
) -> tuple[bytes, str, dict[str, float], list[dict]]:
    previous_speed = os.environ.get("PPT_AUDIO_SPEED")
    previous_embed = os.environ.get("PPT_AUDIO_EMBED_METHOD")

    try:
        os.environ["PPT_AUDIO_SPEED"] = f"{audio_speed:.2f}"
        os.environ["PPT_AUDIO_EMBED_METHOD"] = embed_method

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            input_name = Path(uploaded_name).name or "input.pptx"
            input_path = tmp_path / input_name
            input_path.write_bytes(uploaded_bytes)

            output_path = tmp_path / f"{input_path.stem}_with_audio.pptx"
            audio_dir = tmp_path / "audio"
            audio_dir.mkdir(parents=True, exist_ok=True)

            analyses = g.analyze_slides(str(input_path))
            slide_texts = [a["text"] for a in analyses]
            voiceovers, token_summary = g.generate_voiceovers(
                slide_texts,
                model,
                api_key=gemini_api_key,
                language=language,
            )
            report = g.build_slide_report(analyses, voiceovers)
            audio_paths = g.generate_audio_files(voiceovers, str(audio_dir), language=language)
            g.embed_audio(str(input_path), audio_paths, str(output_path))

            return output_path.read_bytes(), output_path.name, token_summary, report
    finally:
        if previous_speed is None:
            os.environ.pop("PPT_AUDIO_SPEED", None)
        else:
            os.environ["PPT_AUDIO_SPEED"] = previous_speed

        if previous_embed is None:
            os.environ.pop("PPT_AUDIO_EMBED_METHOD", None)
        else:
            os.environ["PPT_AUDIO_EMBED_METHOD"] = previous_embed


def main() -> None:
    load_dotenv()
    _load_secret_env_vars()

    st.set_page_config(page_title="PPT Voice Generator", page_icon="🔊", layout="centered")
    st.title("PPT Voice Generator")
    st.write(
        "Upload a .pptx file, generate slide voiceovers, and download a new PPT with embedded autoplay audio."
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

    uploaded_file = st.file_uploader("Upload PowerPoint", type=["pptx"])
    run_clicked = st.button("Generate Output PPT", type="primary", use_container_width=True)

    if run_clicked:
        if uploaded_file is None:
            st.error("Upload a .pptx file to continue.")
            return

        with st.spinner("Generating voiceover PPT. This can take a few minutes..."):
            try:
                output_bytes, output_name, token_summary, report = _run_pipeline(
                    uploaded_name=uploaded_file.name,
                    uploaded_bytes=uploaded_file.getvalue(),
                    model=model,
                    audio_speed=audio_speed,
                    embed_method=embed_method,
                    gemini_api_key=gemini_api_key,
                    language=language,
                )
            except Exception as exc:
                st.error(f"Generation failed: {exc}")
                st.stop()

        narrated = sum(1 for r in report if r["status"] == g.STATUS_GENERATED)
        skipped = [r for r in report if r["status"] != g.STATUS_GENERATED]
        if skipped:
            st.warning(f"{narrated} of {len(report)} slides narrated. {len(skipped)} slide(s) have no audio.")
        else:
            st.success("Done. Every slide is narrated. Download your output file below.")
        st.download_button(
            label="Download Output PPT",
            data=output_bytes,
            file_name=output_name,
            mime=PPTX_MIME,
            use_container_width=True,
        )

        st.subheader("Run Summary")
        labels = {
            g.STATUS_GENERATED: "narrated",
            g.STATUS_EMPTY: "skipped: no text on slide",
            g.STATUS_VISUAL_ONLY: "skipped: only images or charts, no readable text",
            g.STATUS_FAILED: "failed: Gemini did not return a script",
        }
        st.write(f"Slides processed: {len(report)} ({narrated} narrated)")
        for r in skipped:
            st.write(f"- Slide {r['slide']}: {labels[r['status']]}")
        with st.expander("Narration scripts"):
            for r in report:
                if r["script"]:
                    st.markdown(f"**Slide {r['slide']}**  \n{r['script']}")
        st.write(f"Input tokens: {int(token_summary.get('input_tokens', 0)):,}")
        st.write(f"Output tokens: {int(token_summary.get('output_tokens', 0)):,}")
        st.write(f"Total tokens: {int(token_summary.get('total_tokens', 0)):,}")
        st.write(f"Estimated total LLM cost: ${token_summary.get('total_cost', 0.0):.6f}")


if __name__ == "__main__":
    main()
