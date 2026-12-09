# PPT Voice Generator

A Streamlit app that turns a PowerPoint deck into a self-narrating one. Upload a `.pptx`, and it writes a spoken script for every slide with Gemini, converts each script to speech, embeds the audio into its slide with autoplay, and returns the new `.pptx` for download.

## How it works

```
upload .pptx -> extract slide text -> Gemini writes a voiceover per slide
             -> gTTS renders MP3 -> ffmpeg adjusts speed
             -> audio embedded in each slide (autoplay) -> download .pptx
```

| Step | What happens | Library |
|---|---|---|
| Extract | Reads text boxes, table cells, grouped shapes, chart titles and values, and speaker notes of every slide | `python-pptx` |
| Script | One short spoken script per slide, token usage and estimated cost shown | `google-genai` (Gemini) |
| Speech | Text normalised for speech, rendered to MP3 in the chosen language (English, Hindi, Tamil, Spanish, French, German and more) | `gTTS` |
| Speed | Tempo changed without altering pitch (default 1.2x, adjustable in the UI) | `ffmpeg` / `imageio-ffmpeg` |
| Embed | Audio attached to each slide with an autoplay timing node | `python-pptx`, with an OOXML fallback (`lxml`) |

Audio embedding tries `python-pptx` first for portability on Linux and Streamlit Cloud, then falls back to editing the OOXML package directly. On Windows with PowerPoint installed, COM automation (`pywin32`) can be used instead. Choose a method with `PPT_AUDIO_EMBED_METHOD` (`auto`, `com`, `python-pptx`, `ooxml`).

## Run locally

```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # add your Gemini API key
streamlit run streamlit_app.py
```

You can also paste a Gemini API key into the app's settings panel instead of using a secrets file. `ffmpeg` is needed for speed adjustment; if it is missing, `imageio-ffmpeg` supplies a binary.

## Deploy on Streamlit Community Cloud

1. Push the repository to GitHub.
2. On [share.streamlit.io](https://share.streamlit.io) choose **New app**, pick this repository and branch, and set the main file to `streamlit_app.py`.
3. Under **Advanced settings, Secrets**, paste the keys from `.streamlit/secrets.toml.example`.
4. Deploy. `packages.txt` installs `ffmpeg` on the server.

## Configuration

| Key | Default | Purpose |
|---|---|---|
| `GEMINI_API_KEY` (or `GOOGLE_API_KEY`) | none | Required |
| `GEMINI_MODEL` | `gemini-3.5-flash-lite` | Model used to write scripts. Model availability changes over time, so set a currently available Gemini model if this one is retired |
| `GEMINI_INPUT_PRICE_PER_MILLION` / `GEMINI_OUTPUT_PRICE_PER_MILLION` | `0.10` / `0.40` | Used only for the on-screen cost estimate |
| `PPT_AUDIO_EMBED_METHOD` | `auto` | Embedding strategy, see above |
| `PPT_LANGUAGE` | `en` | Narration and speech language (`en`, `hi`, `ta`, `te`, `es`, `fr`, `de`, `pt`, `ja`, `ko`, `zh-CN`, `ar`) |
| `PPT_AUDIO_SPEED` | `1.2` | Playback speed, 0.5 to 2.0 (anything else is rejected) |

## Files

| File | Role |
|---|---|
| `streamlit_app.py` | Web interface, secrets handling, Gemini calls, progress and cost display |
| `generate_voice_ppt.py` | Slide extraction, text-to-speech, speed adjustment and audio embedding |
| `packages.txt` | System packages for Streamlit Cloud (`ffmpeg`) |

## Limitations

- Narration comes from slide text, table cells, chart data and speaker notes. Pictures are not described, so a slide that holds only an image is skipped and listed in the run summary instead of receiving filler narration.
- A slide that Gemini cannot narrate after retries is also left silent and reported; if every slide fails the run stops with an error.
- `gTTS` uses a free online text-to-speech service, so an internet connection is required and the voice cannot be changed.
- Narration starts automatically through PowerPoint’s own play-on-slide-open timing; it is checked in slideshow mode, so test the downloaded file there.

## Tests

```bash
pip install pytest
pytest
```

The tests run offline (no API key or ffmpeg): they build small decks with tables, groups, charts, pictures and notes, and check extraction, slide statuses, speed and language validation, and the Gemini retry and failure handling.
