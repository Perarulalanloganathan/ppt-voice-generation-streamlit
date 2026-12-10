"""Offline tests: no Gemini key, network or ffmpeg needed."""
import os
import struct
import sys
import types
import zlib
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import generate_voice_ppt as g  # noqa: E402


def _png(path):
    import random
    from PIL import Image
    rnd = random.Random(1)
    im = Image.new("RGB", (120, 120))
    im.putdata([(rnd.randrange(256), rnd.randrange(256), rnd.randrange(256)) for _ in range(120 * 120)])
    im.save(path)  # noisy on purpose so it is larger than the icon threshold


@pytest.fixture()
def deck(tmp_path):
    prs = Presentation()
    blank = prs.slide_layouts[6]

    # 1 plain text + speaker notes
    s = prs.slides.add_slide(blank)
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "Q3 revenue grew 12%"
    s.notes_slide.notes_text_frame.text = "Mention the new region"

    # 2 table only
    s = prs.slides.add_slide(blank)
    t = s.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(1)).table
    t.cell(0, 0).text, t.cell(0, 1).text = "Region", "Sales"
    t.cell(1, 0).text, t.cell(1, 1).text = "India", "420"

    # 3 text inside a group (and a nested group)
    s = prs.slides.add_slide(blank)
    grp = s.shapes.add_group_shape()
    grp.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1)).text_frame.text = "Grouped CEO"
    inner = grp.shapes.add_group_shape()
    inner.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1)).text_frame.text = "Nested CFO"

    # 4 chart only
    s = prs.slides.add_slide(blank)
    cd = CategoryChartData()
    cd.categories = ["FY24", "FY25"]
    cd.add_series("Revenue", (100, 120))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(3), cd)

    # 5 picture only
    s = prs.slides.add_slide(blank)
    _png(tmp_path / "p.png")
    s.shapes.add_picture(str(tmp_path / "p.png"), Inches(1), Inches(1))

    # 6 empty
    prs.slides.add_slide(blank)

    path = tmp_path / "deck.pptx"
    prs.save(path)
    return str(path)


def test_text_notes_tables_groups_charts_are_extracted(deck):
    a = g.analyze_slides(deck)
    assert "Q3 revenue grew 12%" in a[0]["text"] and "Speaker notes: Mention the new region" in a[0]["text"]
    assert "Region | Sales" in a[1]["text"] and "India | 420" in a[1]["text"]
    assert "Grouped CEO" in a[2]["text"] and "Nested CFO" in a[2]["text"]
    assert "Chart data, Revenue: FY24: 100, FY25: 120" in a[3]["text"]  # 100.0 is shown as 100


def test_statuses(deck):
    a = g.analyze_slides(deck)
    assert [x["status"] for x in a] == ["ready", "ready", "ready", "ready", g.STATUS_VISUAL_ONLY, g.STATUS_EMPTY]


def test_report_never_fakes_a_script(deck):
    a = g.analyze_slides(deck)
    vos = ["x", "x", "", "x", "", ""]  # slide 3 failed, 5 visual-only, 6 empty
    r = g.build_slide_report(a, vos)
    assert [x["status"] for x in r] == [g.STATUS_GENERATED] * 2 + [g.STATUS_FAILED, g.STATUS_GENERATED,
                                                                     g.STATUS_VISUAL_ONLY, g.STATUS_EMPTY]


@pytest.mark.parametrize("bad", ["inf", "-inf", "nan", "0", "-1", "0.1", "9", "abc"])
def test_bad_speeds_rejected(monkeypatch, bad):
    monkeypatch.setenv("PPT_AUDIO_SPEED", bad)
    with pytest.raises(ValueError):
        g._get_audio_speed()


def test_good_speed(monkeypatch):
    monkeypatch.setenv("PPT_AUDIO_SPEED", "1.2")
    assert g._get_audio_speed() == 1.2


def test_language_validation():
    assert g._get_language("ta") == "ta"
    with pytest.raises(ValueError):
        g._get_language("xx")


class _Resp:
    def __init__(self, text):
        self.text = text
        self.usage_metadata = types.SimpleNamespace(prompt_token_count=5, candidates_token_count=3, total_token_count=8)


def _fake_genai(monkeypatch, replies):
    calls = []

    class Models:
        def generate_content(self, model, contents, config):
            calls.append(contents)
            r = replies(len(calls))
            if isinstance(r, Exception):
                raise r
            return _Resp(r)

    class Client:
        def __init__(self, api_key):
            self.models = Models()

    genai = types.SimpleNamespace(Client=Client)
    gtypes = types.SimpleNamespace(
        GenerateContentConfig=lambda **k: k,
        Part=types.SimpleNamespace(from_bytes=lambda data, mime_type: ("IMG", mime_type, len(data))),
    )
    monkeypatch.setattr(g, "import_module", lambda n: genai if n == "google.genai" else gtypes)
    monkeypatch.setattr(g.time, "sleep", lambda s: None)
    return calls


def test_empty_slide_gets_no_script_and_no_api_call(monkeypatch):
    calls = _fake_genai(monkeypatch, lambda n: "Narration")
    vos, _ = g.generate_voiceovers(["Hello", "  "], "m", api_key="k")
    assert vos == ["Narration", ""] and len(calls) == 1


def test_empty_model_reply_is_retried_then_marked_failed(monkeypatch):
    _fake_genai(monkeypatch, lambda n: "Fine" if n == 1 else "")
    vos, _ = g.generate_voiceovers(["A", "B"], "m", api_key="k")
    assert vos == ["Fine", ""]  # never "Slide 2."


def test_total_failure_raises(monkeypatch):
    _fake_genai(monkeypatch, lambda n: RuntimeError("404 model retired"))
    with pytest.raises(RuntimeError, match="every slide"):
        g.generate_voiceovers(["A", "B"], "m", api_key="k")


def test_language_in_prompt(monkeypatch):
    calls = _fake_genai(monkeypatch, lambda n: "x")
    g.generate_voiceovers(["Hello"], "m", api_key="k", language="ta")
    assert "Tamil" in calls[0]


def test_picture_slide_is_extracted_and_sent_as_image(deck, monkeypatch):
    a = g.analyze_slides(deck)
    assert len(a[4]["images"]) == 1 and a[4]["images"][0][0] in ("image/png", "image/jpeg")
    calls = _fake_genai(monkeypatch, lambda n: "A noisy square.")
    vos, _ = g.generate_voiceovers([x["text"] for x in a], "m", api_key="k",
                                   slide_images=[x["images"] for x in a])
    assert vos[4] == "A noisy square."  # picture-only slide is narrated now
    assert vos[5] == ""                 # truly empty slide still gets nothing
    img_calls = [c for c in calls if isinstance(c, list)]
    assert len(img_calls) == 1 and img_calls[0][0][0] == "IMG" and "attached images" in img_calls[0][-1]


def test_order_is_kept_with_parallel_calls(monkeypatch):
    _fake_genai(monkeypatch, lambda n: "x")
    texts = [f"Slide text {i}" for i in range(9)]
    vos, _ = g.generate_voiceovers(texts, "m", api_key="k")
    assert vos == ["x"] * 9


def test_number_grounding():
    assert g.ungrounded_numbers("Revenue grew 12% to 1,200 units.", "Revenue 12% 1200 units") == []
    assert g.ungrounded_numbers("Profit was 15 and sales 99.", "Profit 15") == ["99"]
    assert g.ungrounded_numbers("Rate is 5.50 percent", "rate 5.5 %") == []


def test_report_warns_on_invented_numbers(deck):
    a = g.analyze_slides(deck)
    vos = ["Revenue grew 12% to 77.", "x", "x", "x", "Image text 42", ""]
    r = g.build_slide_report(a, vos)
    assert r[0]["warnings"] and "77" in r[0]["warnings"][0]
    assert r[4]["warnings"] == []  # slide with an image is not checked


def test_wrong_script_detected():
    assert g.wrong_script_letters("மூன்றாவது காலாண்டு CEO", "ta") == []        # Tamil + Latin acronym is fine
    assert g.wrong_script_letters("தலைமை দায়িত্ব வகிக்கிறார்", "ta")            # Bengali inside Tamil
    assert g.wrong_script_letters("Revenue grew", "en") == []
    assert g.wrong_script_letters("Revenue வளர்ந்தது", "en")                  # Tamil inside English
    assert g.wrong_script_letters("売上は増加しました", "ja") == []


def test_report_flags_script_drift(deck):
    a = g.analyze_slides(deck)
    vos = ["தலைமை দায়িত্ব", "x", "x", "x", "x", ""]
    r = g.build_slide_report(a, vos, "ta")
    assert any("Letters that do not belong" in w for w in r[0]["warnings"])
    assert not any("Letters" in w for w in r[1]["warnings"])  # Latin letters are tolerated
