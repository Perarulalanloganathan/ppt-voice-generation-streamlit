# PPT Voice Generator

A Streamlit app that turns a PowerPoint deck into a self-narrating one. Upload a `.pptx`, and it writes a spoken script for every slide with Gemini. You review and edit the scripts, then it converts them to speech, embeds the audio into each slide with autoplay, and returns the new `.pptx` for download.

## How it works

```
upload .pptx -> extract text, tables, charts, notes, pictures
             -> Gemini writes a voiceover per slide (in parallel)
             -> you review, edit or rewrite any script
             -> gTTS renders MP3 -> ffmpeg adjusts speed
             -> audio embedded in each slide (autoplay) -> download .pptx
```

| Step | What happens | Library |
|---|---|---|
| Extract | Reads text boxes, table cells, grouped shapes, chart titles and values, and speaker notes of every slide | `python-pptx` |
| Script | One short spoken script per slide; slides with pictures are sent to Gemini with their images; token usage and estimated cost shown | `google-genai` (Gemini) |
| Review | Every script is editable, a slide can be rewritten, and a skipped slide can be filled by hand. Numbers in a script that are not on the slide are flagged | Streamlit |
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
| `streamlit_app.py` | Web interface: script review step, secrets handling, progress and cost display |
| `tests/` | Offline tests for extraction, timing, validation and the app screens |
| `generate_voice_ppt.py` | Slide extraction, Gemini narration, text-to-speech, speed adjustment and audio embedding |
| `packages.txt` | System packages for Streamlit Cloud (`ffmpeg`) |

## Limitations

- Narration comes from slide text, table cells, chart data, speaker notes and pictures (up to three per slide, icons skipped). Picture descriptions are written by a language model, so review them: that is what the review step is for.
- Non-English narration depends on the Gemini model. Smaller models can drift into another writing system or mix English words into a sentence; the review step flags letters that do not belong to the chosen language, but read the script (or use a stronger model) before relying on it.
- The number check only flags digits that are not in the slide text. It cannot judge whether a sentence is right, and it is not applied to slides with pictures.
- A slide with nothing to narrate, or one that Gemini cannot narrate after retries, is left silent and listed for you to fill in. If every slide fails the run stops with an error.
- Charts that are pasted as pictures are read as pictures; native charts are read from their data.
- Slides are narrated independently, so scripts do not refer to earlier slides.
- `gTTS` uses a free online text-to-speech service, so an internet connection is required and the voice cannot be changed.
- Narration starts automatically through PowerPoint’s own play-on-slide-open timing; it is checked in slideshow mode, so test the downloaded file there.

## Tests

```bash
pip install pytest
pytest
```

The tests run offline with a fake Gemini and fake speech (`ffmpeg` is used by the embedding tests). They build small decks with tables, groups, charts, pictures and notes and check extraction, slide statuses, number flags, speed and language validation, retry and failure handling, that autoplay timing leaves existing animations untouched, and the review screen itself.
