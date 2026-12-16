from __future__ import annotations

import json
import shutil
from pathlib import Path

from lxml import etree
from pptx import Presentation

from common import read_json, write_json
from audit_content import audit_content
from audit_template import audit_template


def test_regression_template_clone_footer_and_geometry(pipeline_output):
    out = pipeline_output
    prs = Presentation(str(out / "presentation" / "final.pptx"))
    profile = read_json(out / "template" / "template_profile.json")
    template_layouts = {l["name"] for l in profile["layouts"]}

    for i, slide in enumerate(prs.slides, 1):
        assert slide.slide_layout.name in template_layouts, f"slide {i} uses non-template layout"
        titles = [sh.text_frame.text for sh in slide.shapes if getattr(sh, "has_text_frame", False)
                  and sh == slide.shapes.title]
        assert not any(t.startswith("Sample ") for t in titles), "template sample slide leaked"

        xml = etree.tostring(slide._element, encoding="unicode")
        assert 'type="slidenum"' in xml, f"slide {i} lost slide-number field"
        assert 'type="ftr"' in xml, f"slide {i} lost footer placeholder"
        assert 'cy="0"' not in xml and 'cx="0"' not in xml, f"slide {i} has zero-size geometry"

    t = read_json(out / "audit" / "template_check.json")
    by_id = {c["id"]: c for c in t["checks"]}
    assert by_id["T8"]["status"] == "pass"
    assert by_id["T1a"]["status"] == "pass"


def test_regression_plan_titles_figures_and_captions(pipeline_output):
    out = pipeline_output
    plan = read_json(out / "analysis" / "slide_plan.json")
    figs = read_json(out / "analysis" / "figure_index.json")
    for s in plan["slides"]:
        assert "…" not in s["title"] and "..." not in s["title"], s["title"]
    by_id = {f["id"]: f for f in figs["figures"]}
    assert "The experimental setup" not in by_id["Figure 1"]["caption"]
    assert "An ablation study" not in by_id["Table 1"]["caption"]
    assert (out / "analysis" / by_id["Figure 1"]["image"]).exists()
    assert (out / "analysis" / by_id["Table 1"]["image"]).exists()
    # no bullet may be the paper title/authors from Front Matter
    for s in plan["slides"]:
        for it in s["content"]:
            assert not it["text"].startswith("Adaptive Contrastive Attention for Robust Medical Image Classification Alice")


def test_regression_numeric_tampering_is_detected(pipeline_output, tmp_path):
    out = pipeline_output
    tampered = tmp_path / "tampered.pptx"
    shutil.copyfile(out / "presentation" / "final.pptx", tampered)
    prs = Presentation(str(tampered))
    replaced = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if "91.3%" in run.text:
                        run.text = run.text.replace("91.3%", "99.9%")
                        replaced += 1
    assert replaced >= 1
    prs.save(str(tampered))

    a = audit_content(tampered, out / "analysis" / "slide_plan.json", out / "analysis" / "research_thread.json",
                      out / "analysis" / "evidence_database.json", out / "analysis" / "paper_text.json",
                      out / "config" / "task_config.json")
    c5 = [c for c in a["checks"] if c["id"] == "C5"][0]
    assert c5["status"] == "fail", "tampered number must fail the content audit"


def test_regression_theme_tampering_is_detected(pipeline_output, tmp_path):
    out = pipeline_output
    profile = read_json(out / "template" / "template_profile.json")
    bad = json.loads(json.dumps(profile))
    bad["theme"]["sha256"] = "0" * 64
    bad_path = tmp_path / "bad_profile.json"
    write_json(bad_path, bad)
    a = audit_template(out / "presentation" / "final.pptx", bad_path,
                       out / "analysis" / "slide_plan.json",
                       out / "presentation" / "final.build.json")
    t2 = [c for c in a["checks"] if c["id"] == "T2"][0]
    assert t2["status"] == "fail"
