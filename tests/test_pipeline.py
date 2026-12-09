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
    raw = b"\x00\xff\x00\x00"
    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d))
    data = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    Path(path).write_bytes(data)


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
    assert "Revenue" in a[3]["text"] and "FY25: 120" in a[3]["text"]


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
    gtypes = types.SimpleNamespace(GenerateContentConfig=lambda **k: k)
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
