from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

import pytest
from pptx import Presentation

from common import find_soffice, read_json, sha256_file, write_json


def test_pipeline_artifacts_and_audits(pipeline_output):
    out = pipeline_output
    run = read_json(out / "logs" / "run.json")
    report = read_json(out / "audit" / "audit_report.json")
    plan = read_json(out / "analysis" / "slide_plan.json")
    template = read_json(out / "audit" / "template_check.json")
    content = read_json(out / "audit" / "evidence_check.json")
    layout = read_json(out / "audit" / "layout_check.json")
    export = read_json(out / "audit" / "export_check.json")

    # export backend was disabled -> everything else passes, export honestly not verified
    assert report["overall_status"] == "warn"
    assert content["summary"]["status"] == "pass"
    assert template["summary"]["status"] == "pass"
    assert layout["summary"]["status"] == "pass"
    assert export["summary"]["skipped"] > 0
    gate = {g["gate"]: g for g in report["hard_gates"]}
    assert gate["Required export present and consistent"]["status"] == "not_verified"
    assert gate["Template master/layout inheritance verified on every slide"]["status"] == "pass"
    assert gate["No key numeric error"]["status"] == "pass"

    # artifacts exist and are non-empty
    required = [
        "presentation/final.pptx", "presentation/deck_v0.pptx", "presentation/speaker_script.md",
        "analysis/research_thread.json", "analysis/evidence_database.json", "analysis/slide_plan.json",
        "analysis/paper_text.json", "analysis/figure_index.json", "template/template_profile.json",
        "audit/audit_report.md", "audit/audit_report.json", "audit/evidence_check.json",
        "audit/template_check.json", "audit/layout_check.json", "audit/export_check.json",
        "logs/manifest.json", "logs/run.json", "logs/repair_history.json", "review_sheet.md",
    ]
    for rel in required:
        p = out / rel
        assert p.exists() and p.stat().st_size > 0, rel
    assert list((out / "analysis" / "figures").glob("*.png"))
    assert list((out / "logs" / "stages").glob("*.json"))

    # deck page count matches plan
    prs = Presentation(str(out / "presentation" / "final.pptx"))
    assert len(prs.slides) == len(plan["slides"]) == 10
    # run.json records input hashes for reproducibility
    assert run["inputs"]["paper"]["sha256"] == sha256_file(Path(run["inputs"]["paper"]["path"]))
    assert run["inputs"]["template"]["sha256"] == sha256_file(Path(run["inputs"]["template"]["path"]))


def test_result_json_and_content_dedupe(pipeline_output):
    out = pipeline_output
    r = read_json(out / "result.json")
    assert r["schema"] == "academic-ppt-result/1.0"
    assert r["status"] == "warn" and r["primary_result"]["slide_count"] == 10
    assert len(r["evidence_mapping"]) == 10
    assert r["artifacts"]["pptx"]["exists"] and r["artifacts"]["pptx"]["sha256"] == sha256_file(
        out / "presentation" / "final.pptx")
    assert any(it["sources"] for s in r["evidence_mapping"] for it in s["items"])
    assert isinstance(r["uncertainty"], list) and isinstance(r["changes"], dict)
    assert all(isinstance(rp, dict) for rp in r["changes"]["repairs"])
    assert all(rp.get("round") is not None and (rp.get("action") or rp.get("strategy"))
               for rp in r["changes"]["repairs"])
    plan = read_json(out / "analysis" / "slide_plan.json")
    by_role = {}
    for s in plan["slides"]:
        by_role.setdefault(s["role"], []).append(s)
    # experiment title should be the setup/evaluation sentence, not a numeric result sentence
    exp_title = by_role["experiments"][0]["title"]
    assert "evaluate" in exp_title.lower() and "%" not in exp_title
    # near-duplicate method bullets collapsed to one, and title text not duplicated as a bullet
    method_texts = [c["text"] for s in by_role["methods"] for c in s["content"]]
    assert sum("We propose Adaptive Contrastive Attention" in t for t in method_texts) == 1
    problem_texts = [c["text"] for s in by_role["problem"] for c in s["content"]]
    assert not any("main limitation" in t.lower() for t in problem_texts)


def test_run_case_adapter_contract(fixture_paths, tmp_path):
    from run_case import main as run_case_main

    inp = tmp_path / "input"
    inp.mkdir()
    shutil.copyfile(fixture_paths["paper"], inp / "paper.pdf")
    shutil.copyfile(fixture_paths["template"], inp / "template.pptx")
    write_json(inp / "case.json", {
        "case_id": "fixture-adapter-001",
        "inputs": {"paper": "paper.pdf", "template": "template.pptx"},
        "duration_minutes": 8,
        "language": "en",
        "max_slides": 12,
        "output_contract": {"required": ["case_id", "status", "primary_result", "artifacts",
                                          "evidence_mapping", "uncertainty", "change_log",
                                          "speaker_notes", "pptx", "pdf"]},
    })
    (inp / "task.md").write_text("Build an 8-minute academic talk with evidence mapping.", encoding="utf-8")
    out = tmp_path / "output"
    work = tmp_path / "work"
    rc = run_case_main(["--input-dir", str(inp), "--output", str(out), "--work-dir", str(work),
                        "--render-backend", "none", "--dpi", "96", "--force"])
    assert rc == 0
    r = read_json(out / "result.json")
    assert r["case_id"] == "fixture-adapter-001"
    assert r["status"] in ("pass", "warn")
    assert r["output_contract"]["required"][0] == "case_id"
    for key in ("primary_result", "artifacts", "evidence_mapping", "uncertainty", "change_log",
                "speaker_notes", "pptx", "pdf"):
        assert key in r, key
    assert r["pptx"]["exists"] and r["change_log"] == r["changes"]
    assert (out / "result.pptx").exists() and (out / "presentation" / "final.pptx").exists()
    # export backend is disabled in this test, so no PNG previews are expected; the adapter still
    # preserves the audit trail and the editable result.
    assert (out / "audit" / "audit_report.json").exists()


def test_run_case_missing_inputs_writes_failed_result(tmp_path):
    from run_case import main as run_case_main

    out = tmp_path / "out"
    rc = run_case_main(["--input-dir", str(tmp_path / "empty"), "--output", str(out),
                        "--work-dir", str(tmp_path / "work"), "--render-backend", "none"])
    assert rc == 1
    r = read_json(out / "result.json")
    assert r["status"] == "failed" and "Missing required input" in r["error"]
    assert r["uncertainty"] and r["uncertainty"][0]["type"] == "run_error"


def test_run_case_pipeline_crash_is_failed_not_stale_pass(fixture_paths, tmp_path, monkeypatch):
    import run_case as run_case_mod
    from run_case import main as run_case_main

    inp = tmp_path / "input"
    inp.mkdir()
    shutil.copyfile(fixture_paths["paper"], inp / "paper.pdf")
    shutil.copyfile(fixture_paths["template"], inp / "template.pptx")
    write_json(inp / "case.json", {"case_id": "crash-case-001",
                                   "inputs": {"paper": "paper.pdf", "template": "template.pptx"}})
    out = tmp_path / "output"
    # Simulate stale outputs from an earlier successful run in the same directory.
    write_json(out / "audit" / "audit_report.json", {"overall_status": "pass"})
    write_json(out / "result.json", {"status": "pass", "case_id": "old-case"})

    monkeypatch.setattr(run_case_mod.run_mod, "main", lambda argv: 2)
    rc = run_case_main(["--input-dir", str(inp), "--output", str(out),
                        "--work-dir", str(tmp_path / "work"), "--render-backend", "none"])
    assert rc == 1
    r = read_json(out / "result.json")
    assert r["case_id"] == "crash-case-001"
    assert r["status"] == "failed"
    assert "exit code 2" in (r.get("error") or "")
    assert not (out / "audit" / "audit_report.json").exists()


def test_copy_outputs_clears_stale_files_and_workdirs_are_case_scoped(tmp_path):
    from run_case import _case_workdir_name, _copy_outputs

    src = tmp_path / "pipeline"
    (src / "audit").mkdir(parents=True)
    (src / "presentation").mkdir(parents=True)
    write_json(src / "audit" / "audit_report.json", {"overall_status": "pass"})
    (src / "presentation" / "final.pptx").write_bytes(b"fresh")
    out = tmp_path / "out"
    write_json(out / "audit" / "audit_report.json", {"overall_status": "fail"})
    (out / "old_note.txt").write_text("stale", encoding="utf-8")
    _copy_outputs(src, out)
    assert read_json(out / "audit" / "audit_report.json")["overall_status"] == "pass"
    assert not (out / "old_note.txt").exists()
    assert (out / "result.pptx").read_bytes() == b"fresh"
    assert _case_workdir_name("case-a") != _case_workdir_name("case-b")


def test_pipeline_resume_reuses_unchanged_stages(pipeline_output):
    from run import main as run_main

    out = pipeline_output
    cache_paths = [out / "logs" / "stages" / f"{name}.json" for name in
                   ("extract_paper", "build_evidence", "plan_slides")]
    before = {p.name: (p.stat().st_mtime_ns, p.read_text(encoding="utf-8")) for p in cache_paths}
    rc = run_main([
        "--paper", str(read_json(out / "logs" / "run.json")["inputs"]["paper"]["path"]),
        "--template", str(read_json(out / "logs" / "run.json")["inputs"]["template"]["path"]),
        "--output", str(out),
        "--mode", "autonomous",
        "--duration", "8",
        "--render-backend", "none",
        "--dpi", "96",
    ])
    assert rc == 0
    # A reused stage does not rewrite its cache file; unchanged inputs => untouched stage records.
    for p in cache_paths:
        after = (p.stat().st_mtime_ns, p.read_text(encoding="utf-8"))
        assert after == before[p.name], f"{p.stem} should have been reused without re-running"


def _backend_available() -> bool:
    return bool(find_soffice()) or sys.platform == "win32"


@pytest.mark.skipif(not _backend_available(), reason="no LibreOffice/PowerPoint export backend")
def test_export_backend_parity_when_available(pipeline_output, tmp_path):
    from render_slides import render_deck
    from audit_export import audit_export

    out = pipeline_output
    pdf = tmp_path / "final.pdf"
    png_dir = tmp_path / "png"
    manifest = tmp_path / "render_manifest.json"
    m = render_deck(out / "presentation" / "final.pptx", pdf, png_dir, dpi=96, backend="auto",
                    timeout=300, report_path=manifest)
    assert m["status"] == "success", m.get("errors")
    assert pdf.exists() and m["pdf_page_count"] == 10
    assert len(list(png_dir.glob("slide_*.png"))) == 10

    a = audit_export(out / "presentation" / "final.pptx", pdf, manifest,
                     out / "template" / "template_profile.json",
                     out / "analysis" / "slide_plan.json",
                     out / "presentation" / "final.build.json",
                     out / "config" / "task_config.json")
    checks = {c["id"]: c for c in a["checks"]}
    assert checks["X0"]["status"] == "pass"
    assert checks["X1"]["status"] == "pass"
    assert checks["X4"]["status"] == "pass"
    assert a["summary"]["status"] in ("pass", "warn")
    assert a["summary"]["failed"] == 0, [c for c in a["checks"] if c["status"] == "fail"]
