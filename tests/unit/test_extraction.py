from __future__ import annotations

import json
from pathlib import Path

import pytest

from common import find_pdf_tool, read_json
from extract_paper import extract_paper
from build_evidence import build_evidence
from parse_template import profile_template
from pptx import Presentation


def test_extract_paper_structure_captions_and_crops(fixture_paths, tmp_path):
    out = tmp_path / "analysis"
    extract_paper(fixture_paths["paper"], out)
    paper = read_json(out / "paper_text.json")
    figs = read_json(out / "figure_index.json")

    assert paper["title_guess"].startswith("Adaptive Contrastive Attention")
    headings = [s["heading"] for s in paper["sections"]]
    assert any("Limitations" in h for h in headings)
    assert any("Conclusion" in h for h in headings)
    # a sentence fragment must not be promoted to a heading
    assert not any(h.lower().startswith("evaluation metrics") for h in headings)

    by_id = {f["id"]: f for f in figs["figures"]}
    assert "Figure 1" in by_id and "Table 1" in by_id
    fig = by_id["Figure 1"]
    assert fig["caption"].startswith("Accuracy comparison of our method")
    assert "The experimental setup" not in fig["caption"]
    tab = by_id["Table 1"]
    assert tab["caption"].startswith("Accuracy (%) on two benchmarks")
    assert "An ablation study" not in tab["caption"]

    if find_pdf_tool("pdftotext") and find_pdf_tool("pdftoppm"):
        assert fig["image_type"] == "page_region_crop"
        assert (out / fig["image"]).exists()
        assert tab["image_type"] == "page_region_crop"
        assert (out / tab["image"]).exists()
        assert fig["bbox"][1] < fig["bbox"][3]
        assert tab["bbox"][1] < tab["bbox"][3]


def test_build_evidence_deterministic_and_traceable(fixture_paths, tmp_path):
    out = tmp_path / "analysis"
    extract_paper(fixture_paths["paper"], out)
    build_evidence(out)
    ev = read_json(out / "evidence_database.json")
    thread = read_json(out / "research_thread.json")
    assert ev["evidence"] and all(e.get("evidence_id") for e in ev["evidence"])
    ids = {e["evidence_id"] for e in ev["evidence"]}
    # every thread reference resolves
    for key, items in thread.items():
        if not isinstance(items, list):
            continue
        for it in items:
            for eid in it.get("evidence_ids", []) if isinstance(it, dict) else []:
                assert eid in ids
    # limitations are explicit and evidence-backed for the fixture
    assert thread.get("limitations")
    assert all(e.get("source", {}).get("page") for e in ev["evidence"])
    assert any(e.get("interpretation") in ("direct", "paraphrase") for e in ev["evidence"])


def test_template_profile_records_inheritance_and_sample_slides(fixture_paths):
    prs = Presentation(str(fixture_paths["template"]))
    profile = profile_template(prs, str(fixture_paths["template"]))
    assert len(profile["masters"]) >= 1
    assert len(profile["layouts"]) >= 9
    assert profile["capabilities"]["picture_layouts"]
    assert profile["theme"]["fonts"].get("major")
    assert profile["theme"]["fonts"].get("minor")
    assert profile["theme"].get("sha256")
    assert "safe_area" in profile
    # sample slides exist in the template but must be reported for removal
    assert len(profile.get("existing_slides", [])) == 2
    assert profile["existing_slides"][0]["title"].startswith("Sample Cover Slide")
