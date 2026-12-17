from __future__ import annotations

import json

from build_deck import _contain_rect, build_deck
from font_tools import FontMeasurer
from plan_slides import plan_from_thread
import make_fixture


def test_contain_rect_preserves_aspect_and_centers():
    rect = _contain_rect({"left": 0, "top": 0, "width": 100, "height": 100}, (200, 100))  # wide image
    assert abs(rect["width"] / rect["height"] - 2.0) < 1e-6
    assert rect["width"] <= 100 and rect["height"] <= 100
    assert abs(rect["left"] + rect["width"] / 2 - 50) < 1e-6
    assert abs(rect["top"] + rect["height"] / 2 - 50) < 1e-6
    rect2 = _contain_rect({"left": 0, "top": 0, "width": 100, "height": 100}, (100, 200))  # tall image
    assert abs(rect2["width"] / rect2["height"] - 0.5) < 1e-6


def test_font_measurer_wraps_text_and_returns_positive_height():
    fm = FontMeasurer()
    width, _fallback = fm.width_pt("Adaptive Contrastive Attention", "Calibri", 24)
    assert width > 100
    lines, _fallback = fm.wrap_lines(
        "Adaptive Contrastive Attention for Robust Medical Image Classification", "Calibri", 24, 300)
    assert len(lines) >= 2


def test_plan_from_thread_generates_core_roles_and_limitations():
    thread = {
        "paper_title": "A Synthetic Study",
        "background": [{"text": "Background claim one.", "evidence_ids": ["E1"]}],
        "problem": [{"text": "Problem statement here.", "evidence_ids": ["E1"]}],
        "methods": [{"text": "We propose Method X.", "evidence_ids": ["E1"]}],
        "key_results": [{"text": "Method X reaches 91.3% accuracy on Dataset A.", "evidence_ids": ["E1"]}],
        "limitations": [{"text": "The study covers one dataset only.", "evidence_ids": ["E1"]}],
        "conclusions": [{"text": "Method X is effective under the tested setting.", "evidence_ids": ["E1"]}],
    }
    ev = {"evidence": [{"evidence_id": "E1", "content": "x", "evidence_text": "x",
                        "source": {"page": 1}, "interpretation": "direct", "confidence": "high"}]}
    cfg = {"language": "en", "duration_minutes": 6, "slide_count_range": {"min": 6, "max": 12}}
    plan = plan_from_thread(thread, ev, cfg, None, {"figures": []})
    roles = [s["role"] for s in plan["slides"]]
    assert roles[0] == "title"
    assert "methods" in roles and "results" in roles
    assert "limitations" in roles and "conclusions" in roles
    # every content item keeps its evidence id
    for s in plan["slides"]:
        for it in s["content"]:
            assert it.get("evidence_ids") is not None
        assert s.get("speaker_notes", {}).get("script")


def test_title_only_layout_keeps_body_with_recorded_fallback(tmp_path):
    """A layout with a title but no body placeholder must not drop the planned content."""
    from pptx import Presentation

    tpl = tmp_path / "template.pptx"
    make_fixture.make_template(tpl)
    plan = {
        "meta": {"paper_title": "Fallback Repro"},
        "slides": [{
            "slide_id": "s1", "role": "content", "title": "Title Only Layout",
            "layout_requirements": {"preferred_layout": "Title Only"},
            "content": [{"text": "UNIQUE_BODY_SENTENCE must stay on the slide", "evidence_ids": ["E001"]}],
            "visuals": [],
            "speaker_notes": {"script": "notes"},
        }],
    }
    plan_path = tmp_path / "plan.json"
    plan_path.write_text(json.dumps(plan), encoding="utf-8")
    res = build_deck(tpl, plan_path, None, tmp_path / "out.pptx", None, None, None,
                     tmp_path / "out.build.json")
    rec = res["manifest"]["slides"][0]
    assert rec["layout_name"] == "Title Only"
    assert any("no body placeholder" in a for a in rec["layout_adaptations"])
    prs = Presentation(str(tmp_path / "out.pptx"))
    texts = [shp.text_frame.text for shp in prs.slides[0].shapes if shp.has_text_frame]
    assert any("UNIQUE_BODY_SENTENCE" in t for t in texts)


def test_plan_without_limitations_adds_explicit_meta_statement():
    thread = {
        "paper_title": "No Limitations Paper",
        "methods": [{"text": "We propose Method X.", "evidence_ids": ["E1"]}],
        "key_results": [{"text": "Method X reaches 91.3% accuracy.", "evidence_ids": ["E1"]}],
    }
    ev = {"evidence": [{"evidence_id": "E1", "content": "x", "evidence_text": "x",
                        "source": {"page": 1}, "interpretation": "direct", "confidence": "high"}]}
    cfg = {"language": "en", "duration_minutes": 5, "slide_count_range": {"min": 5, "max": 10}}
    plan = plan_from_thread(thread, ev, cfg, None, {"figures": []})
    lim = [s for s in plan["slides"] if s["role"] == "limitations"]
    assert lim, "limitations slide must never be dropped"
    assert "does not explicitly state" in lim[0]["content"][0]["text"]
    assert lim[0]["content"][0].get("meta_claim") is True
