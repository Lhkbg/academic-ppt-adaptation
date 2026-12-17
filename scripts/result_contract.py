#!/usr/bin/env python3
"""Build the structured per-case result (result.json) required by the challenge output contract."""
from __future__ import annotations

import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import clip, normalize_ws, now_iso, read_json, sha256_file, write_json


def _artifact(output_dir: Path, rel: str | None):
    if not rel:
        return None
    p = output_dir / rel
    if not p.exists() or not p.is_file():
        return {"path": rel, "exists": False}
    return {"path": rel, "exists": True, "size": p.stat().st_size, "sha256": sha256_file(p)}


def _source_record(ev: dict) -> dict:
    src = ev.get("source") or {}
    return {
        "evidence_id": ev.get("evidence_id"),
        "page": src.get("page"),
        "section": src.get("section"),
        "paragraph": src.get("paragraph"),
        "figure": src.get("figure"),
        "table": src.get("table"),
        "locator": src.get("locator"),
        "interpretation": ev.get("interpretation"),
        "confidence": ev.get("confidence"),
        "verification": (ev.get("verification") or {}).get("status"),
        "evidence_text": clip(normalize_ws(ev.get("evidence_text", "")), 280),
    }


def collect_result(output_dir, case_meta: dict | None = None, status_override: str | None = None,
                   error: str | None = None) -> dict:
    """Read pipeline outputs and assemble the challenge's structured result record."""
    output_dir = Path(output_dir)
    report = read_json(output_dir / "audit" / "audit_report.json", {}) or {}
    plan = read_json(output_dir / "analysis" / "slide_plan.json", {}) or {}
    evidence = read_json(output_dir / "analysis" / "evidence_database.json", {}) or {}
    config = read_json(output_dir / "config" / "task_config.json", {}) or {}
    run = read_json(output_dir / "logs" / "run.json", {}) or {}
    run_manifest = read_json(output_dir / "logs" / "manifest.json", {}) or {}
    repair_history = read_json(output_dir / "logs" / "repair_history.json", {}) or {}
    build_manifest = read_json(output_dir / "presentation" / "final.build.json", {}) or {}

    case_meta = case_meta or {}
    case_id = case_meta.get("case_id") or run.get("run_id") or run_manifest.get("run_id") or "unknown"
    status = status_override or report.get("overall_status")
    if status is None:
        status = "failed" if error else "incomplete"

    ev_by_id = {e.get("evidence_id"): e for e in (evidence.get("evidence") or []) if e.get("evidence_id")}
    slides = []
    note_lines = []
    for i, spec in enumerate(plan.get("slides", []), 1):
        items = []
        for c in spec.get("content") or []:
            eids = [x for x in (c.get("evidence_ids") or []) if x in ev_by_id]
            items.append({
                "text": c.get("text", ""),
                "evidence_ids": eids,
                "sources": [_source_record(ev_by_id[x]) for x in eids],
            })
        visuals = []
        for v in spec.get("visuals") or []:
            eids = [x for x in (v.get("evidence_ids") or []) if x in ev_by_id]
            visuals.append({
                "reference": v.get("reference") or v.get("figure_id"),
                "image": v.get("image"),
                "caption": v.get("caption"),
                "mode": v.get("mode") or v.get("fit") or "contain",
                "evidence_ids": eids,
                "sources": [_source_record(ev_by_id[x]) for x in eids],
            })
        script = (spec.get("speaker_notes") or {}).get("script", "") if isinstance(spec.get("speaker_notes"), dict) else ""
        note_lines.append({"slide": i, "title": spec.get("title", ""), "notes": script})
        slides.append({
            "slide": i,
            "slide_id": spec.get("slide_id"),
            "role": spec.get("role"),
            "title": spec.get("title", ""),
            "key_message": spec.get("key_message", ""),
            "items": items,
            "visuals": visuals,
            "speaker_notes": script,
            "uncertainty": spec.get("uncertainty") or [],
        })

    artifacts = {
        "pptx": _artifact(output_dir, "presentation/final.pptx"),
        "pdf": _artifact(output_dir, "presentation/final.pdf"),
        "result_pptx": _artifact(output_dir, "result.pptx"),
        "result_pdf": _artifact(output_dir, "result.pdf"),
        "speaker_script": _artifact(output_dir, "presentation/speaker_script.md"),
        "audit_report_md": _artifact(output_dir, "audit/audit_report.md"),
        "audit_report_json": _artifact(output_dir, "audit/audit_report.json"),
        "audit_checks": {
            "content": _artifact(output_dir, "audit/evidence_check.json"),
            "template": _artifact(output_dir, "audit/template_check.json"),
            "layout": _artifact(output_dir, "audit/layout_check.json"),
            "export": _artifact(output_dir, "audit/export_check.json"),
        },
        "analysis": {
            "slide_plan": _artifact(output_dir, "analysis/slide_plan.json"),
            "evidence_database": _artifact(output_dir, "analysis/evidence_database.json"),
            "research_thread": _artifact(output_dir, "analysis/research_thread.json"),
            "figure_index": _artifact(output_dir, "analysis/figure_index.json"),
            "paper_text": _artifact(output_dir, "analysis/paper_text.json"),
        },
        "template_profile": _artifact(output_dir, "template/template_profile.json"),
        "build_manifest": _artifact(output_dir, "presentation/final.build.json"),
        "review_sheet": _artifact(output_dir, "review_sheet.md"),
        "renders": [_artifact(output_dir, str(p.relative_to(output_dir)).replace("\\", "/"))
                    for p in sorted((output_dir / "render").glob("slide_*.png"))] if (output_dir / "render").exists() else [],
    }

    def _u_detail(v):
        return clip(normalize_ws(str(v)), 500)

    uncertainties = []
    if error:
        uncertainties.append({"type": "run_error", "detail": _u_detail(error)})
    for u in (plan.get("meta", {}).get("uncertainty") or []):
        uncertainties.append({"type": "plan", "detail": _u_detail(u)})
    for s in slides:
        for u in s.get("uncertainty") or []:
            uncertainties.append({"type": "slide", "slide": s["slide"], "detail": _u_detail(u)})
    for r in report.get("residual_issues") or []:
        uncertainties.append({"type": "residual_issue", "detail": _u_detail(r)})
    for w in (evidence.get("warnings") or [])[:10]:
        uncertainties.append({"type": "evidence_warning", "detail": _u_detail(w)})
    for a in (config.get("assumptions") or [])[:10]:
        uncertainties.append({"type": "assumption", "detail": _u_detail(a)})
    if artifacts["pdf"] and not artifacts["pdf"].get("exists"):
        uncertainties.append({"type": "export", "detail": "PDF export was not produced; export parity is unverified."})
    # dedupe
    seen = set()
    uniq_unc = []
    for u in uncertainties:
        key = str(u)
        if key not in seen:
            seen.add(key)
            uniq_unc.append(u)

    repair_rounds = report.get("repair_rounds")
    if repair_rounds is None:
        repair_rounds = repair_history.get("rounds", [])
    repair_items = repair_history.get("repairs")
    if not isinstance(repair_items, list):
        repair_items = []
    changes = {
        "template_sample_slides_removed": len(build_manifest.get("removed_template_slides") or []),
        "repair_rounds": len(repair_rounds or []),
        "repairs": [
            {"round": r.get("round"), "issue": r.get("issue"), "strategy": r.get("strategy"),
             "action": r.get("action"), "slide": r.get("slide"), "status": r.get("status"),
             "detail": r.get("detail")}
            for r in repair_items if isinstance(r, dict)
        ],
        "build_fallbacks": build_manifest.get("fallbacks") or [],
        "build_warnings": build_manifest.get("warnings") or [],
    }

    primary = {
        "title": plan.get("meta", {}).get("paper_title") or config.get("title") or "",
        "slide_count": len(plan.get("slides", [])),
        "status": status,
        "key_messages": [{"slide": s["slide"], "title": s["title"], "key_message": s["key_message"]} for s in slides],
        "deliverable": "result.pptx" if artifacts["result_pptx"] and artifacts["result_pptx"].get("exists")
                       else ("presentation/final.pptx" if artifacts["pptx"].get("exists") else None),
    }
    verification = {
        "overall_status": report.get("overall_status"),
        "hard_gates": report.get("hard_gates") or [],
        "audit_dimensions": {
            k: {"status": (v or {}).get("status"), "passed": (v or {}).get("passed"),
                "failed": (v or {}).get("failed"), "warnings": (v or {}).get("warnings"),
                "skipped": (v or {}).get("skipped")}
            for k, v in (report.get("dimensions") or {}).items()
        },
        "audit_metrics": {
            k: (v or {}).get("metrics") for k, v in (report.get("dimensions") or {}).items()
            if (v or {}).get("metrics")
        },
        "run_id": run.get("run_id") or run_manifest.get("run_id"),
        "generated_at": now_iso(),
    }
    inputs = {
        "paper": (run.get("inputs") or run_manifest.get("inputs") or {}).get("paper"),
        "template": (run.get("inputs") or run_manifest.get("inputs") or {}).get("template"),
        "case_file": case_meta.get("case_file"),
        "task_file": case_meta.get("task_file"),
        "case_id": case_id,
    }
    record = {
        "schema": "academic-ppt-result/1.0",
        "case_id": case_id,
        "run_id": run.get("run_id") or run_manifest.get("run_id"),
        "status": status,
        "generated_at": now_iso(),
        "primary_result": primary,
        "slides": slides,
        "speaker_notes": note_lines,
        "evidence_mapping": slides,
        "artifacts": artifacts,
        "verification": verification,
        "uncertainty": uniq_unc,
        "changes": changes,
        "input": inputs,
    }
    if error:
        record["error"] = error
    if case_meta.get("output_contract") is not None:
        apply_output_contract(record, case_meta["output_contract"])
    return record


def apply_output_contract(record: dict, contract) -> dict:
    """Keep the original output_contract and mirror its fields at the top level when possible."""
    if contract is None:
        return record
    record["output_contract"] = contract
    fields = []
    if isinstance(contract, dict):
        if isinstance(contract.get("required"), list):
            fields = contract["required"]
        elif isinstance(contract.get("fields"), list):
            fields = contract["fields"]
        else:
            fields = list(contract.keys())
    elif isinstance(contract, list):
        fields = contract
    alias = {
        "case_id": "case_id", "run_id": "run_id", "status": "status",
        "summary": "primary_result", "main_result": "primary_result", "primary_result": "primary_result",
        "result": "primary_result", "output": "primary_result", "outputs": "artifacts",
        "artifacts": "artifacts", "files": "artifacts", "deliverables": "artifacts",
        "evidence": "evidence_mapping", "evidence_map": "evidence_mapping",
        "evidence_mapping": "evidence_mapping", "page_evidence": "evidence_mapping",
        "sources": "evidence_mapping", "slides": "slides", "slide_plan": "slides",
        "page_structure": "slides", "speaker_notes": "speaker_notes", "notes": "speaker_notes",
        "uncertainty": "uncertainty", "uncertainties": "uncertainty", "limitations": "uncertainty",
        "changes": "changes", "change_log": "changes", "revisions": "changes",
        "verification": "verification", "checks": "verification", "audit": "verification",
        "audit_report": "audit_report", "quality_report": "audit_report",
        "input": "input", "inputs": "input", "source": "input", "renders": "renders",
        "pptx": "result_pptx", "deck": "result_pptx", "presentation": "result_pptx",
        "pdf": "result_pdf", "preview": "renders", "previews": "renders",
    }
    # extra aliases resolved from artifacts rather than top-level record
    artifact_aliases = {"audit_report": "audit_report_md", "result_pptx": "result_pptx", "result_pdf": "result_pdf"}
    unfilled = []
    meta = record.setdefault("metadata", {})
    for f in fields:
        if not isinstance(f, str) or f in record:
            continue
        tgt = alias.get(f.lower())
        if tgt == "renders":
            record[f] = (record.get("artifacts") or {}).get("renders")
        elif tgt in artifact_aliases:
            record[f] = (record.get("artifacts") or {}).get(artifact_aliases[tgt])
        elif tgt and tgt in record:
            record[f] = record[tgt]
        else:
            record[f] = None
            unfilled.append(f)
    if unfilled:
        meta["contract_fields_unfilled"] = sorted(set(meta.get("contract_fields_unfilled", []) + unfilled))
    return record


def write_result_file(output_dir, case_meta: dict | None = None, status_override: str | None = None,
                      error: str | None = None) -> dict:
    record = collect_result(output_dir, case_meta=case_meta, status_override=status_override, error=error)
    write_json(Path(output_dir) / "result.json", record)
    return record
