"""Autoplay timing must not disturb animations that a slide already has."""
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import generate_voice_ppt as g  # noqa: E402

P = g.P_NS


def X(el, path):
    return etree.XPath(path, namespaces={'p': P})(el)

ANIM = (
    f'<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
    '<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
    '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
    '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
    '<p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">'
    '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>'
    '<p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
    '<p:tgtEl><p:spTgt spid="SPID"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
    '</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>'
    '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
    '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
    '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
    '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="SPID" grpId="0"/></p:bldLst></p:timing>'
)


def _mp3(tmp_path):
    ff = shutil.which("ffmpeg")
    if not ff:
        pytest.skip("ffmpeg not available")
    out = tmp_path / "a.mp3"
    subprocess.run([ff, "-y", "-f", "lavfi", "-i", "anullsrc=r=22050:cl=mono", "-t", "1", "-q:a", "9", str(out)],
                   capture_output=True, check=True)
    return str(out)


def _deck(tmp_path, animated):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    box.text_frame.text = "Animated title"
    if animated:
        s._element.append(etree.fromstring(ANIM.replace("SPID", str(box.shape_id))))
    path = tmp_path / "in.pptx"
    prs.save(path)
    return str(path), box.shape_id


def _embed(tmp_path, animated):
    src, box_id = _deck(tmp_path, animated)
    out = str(tmp_path / "out.pptx")
    g.embed_audio_with_python_pptx(src, [_mp3(tmp_path)], out)
    slide = Presentation(out).slides[0]
    return slide, box_id


def test_existing_animation_is_preserved(tmp_path):
    slide, box_id = _embed(tmp_path, animated=True)
    timing = slide._element.find(f"{{{P}}}timing")
    ids = [c.get("id") for c in timing.iter(f"{{{P}}}cTn")]
    assert len(ids) == len(set(ids)) and "0" not in ids
    # the original click effect keeps its ids and still targets the text box
    effect = X(timing, ".//p:cTn[@presetClass='entr']")[0]
    assert effect.get("id") == "5"
    assert X(timing, f".//p:cBhvr[p:cTn[@id='6']]/p:tgtEl/p:spTgt[@spid='{box_id}']")
    assert X(timing, f".//p:bldP[@spid='{box_id}']")
    # the new media call exists, and the audio trigger points at the real mainSeq id
    assert X(timing, ".//p:cmd[@cmd='playFrom(0.0)']")
    main_id = X(timing, ".//p:cTn[@nodeType='mainSeq']")[0].get("id")
    assert X(timing, ".//p:cond[@evt='onBegin']/p:tn")[0].get("val") == main_id
    # audio group comes first so it starts with the slide; the click effect still follows
    first = X(timing, ".//p:cTn[@nodeType='mainSeq']/p:childTnLst/p:par")
    assert len(first) == 2 and X(first[0], ".//p:cmd") and X(first[1], ".//p:cTn[@id='5']")


def test_slide_without_animation_gets_autoplay(tmp_path):
    slide, _ = _embed(tmp_path, animated=False)
    timing = slide._element.find(f"{{{P}}}timing")
    assert X(timing, ".//p:cmd[@cmd='playFrom(0.0)']")
    ids = [c.get("id") for c in timing.iter(f"{{{P}}}cTn")]
    assert len(ids) == len(set(ids)) and "0" not in ids


def test_original_text_survives_embedding(tmp_path):
    slide, _ = _embed(tmp_path, animated=True)
    assert any("Animated title" in sh.text_frame.text for sh in slide.shapes if sh.has_text_frame)


def test_timing_stays_before_extlst(tmp_path):
    src, _ = _deck(tmp_path, animated=False)
    prs = Presentation(src)
    sld = prs.slides[0]._element
    etree.SubElement(sld, f"{{{P}}}extLst")
    prs.save(src)
    out = str(tmp_path / "o.pptx")
    g.embed_audio_with_python_pptx(src, [_mp3(tmp_path)], out)
    tags = [etree.QName(c).localname for c in Presentation(out).slides[0]._element]
    assert tags.index("timing") < tags.index("extLst")
