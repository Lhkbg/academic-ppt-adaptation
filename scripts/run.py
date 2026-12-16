#!/usr/bin/env python3
"""One-command pipeline for the academic-ppt-adaptation skill.

    python run.py --paper input/paper.pdf --template input/template.pptx --output output --mode autonomous

Stages: intake -> template profile -> paper extraction -> evidence -> slide plan ->
build -> bounded layout repair -> final audits -> export/render -> report.
Every stage records input/output hashes and can be reused on resume when hashes match.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import time
import traceback
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (STAGE_VERSION, ensure_dir, file_record, now_iso, read_json, require_pptx,
                    sha256_file, sha256_obj, tool_versions, validate_instance, write_json, write_text)

import intake as intake_mod
import extract_paper as extract_mod
import build_evidence as evidence_mod
import plan_slides as plan_mod
import parse_template as template_mod
import build_deck as build_mod
import audit_content as audit_content_mod
import audit_template as audit_template_mod
import audit_layout as audit_layout_mod
import audit_export as audit_export_mod
import render_slides as render_mod
import repair as repair_mod
import report as report_mod
import result_contract
from font_tools import FontResolver


def _rel(path, base: Path) -> str:
    try:
        return str(Path(path).resolve().relative_to(base.resolve()))
    except Exception:
        return str(path)


def _artifact(path, base: Path) -> dict:
    p = Path(path)
    if not p.exists():
        return {"path": _rel(p, base), "exists": False}
    return {"path": _rel(p, base), "exists": True, "size": p.stat().st_size, "sha256": sha256_file(p)}


class Runner:
    def __init__(self, output: Path, force: bool = False, resume: bool = True):
        self.output = ensure_dir(output)
        self.stage_dir = ensure_dir(self.output / "logs" / "stages")
        self.force = force
        self.resume = resume
        self.records: list[dict] = []
        self._load_previous_resume_state()

    def _load_previous_resume_state(self):
        # stage cache is read per-stage from logs/stages; previous run records are not reused as records
        pass

    def run(self, name: str, key_inputs: dict, func, outputs, params=None, summary=None):
        params = params or {}
        key = sha256_obj({"stage": name, "version": STAGE_VERSION, "inputs": key_inputs, "params": params})
        cache_path = self.stage_dir / f"{name}.json"
        if self.resume and not self.force and cache_path.exists():
            cache = read_json(cache_path)
            if cache and cache.get("key") == key and cache.get("status") == "completed":
                outs = cache.get("outputs") or []
                ok = True
                for o in outs:
                    p = self.output / o["path"]
                    if not p.exists() or (o.get("sha256") and sha256_file(p) != o["sha256"]):
                        ok = False
                        break
                if ok:
                    rec = {"stage": name, "key": key, "status": "reused", "reused": True,
                           "started": now_iso(), "finished": now_iso(), "elapsed_sec": 0.0,
                           "outputs": outs, "result_summary": cache.get("result_summary", {})}
                    self.records.append(rec)
                    return cache.get("result", {}), rec, True
        started = time.time()
        try:
            result = func()
        except Exception as exc:
            rec = {"stage": name, "key": key, "status": "failed", "reused": False,
                   "started": now_iso(), "finished": now_iso(), "elapsed_sec": round(time.time() - started, 3),
                   "error": f"{type(exc).__name__}: {exc}", "traceback": traceback.format_exc()[-3000:],
                   "outputs": []}
            self.records.append(rec)
            write_json(cache_path, rec)
            raise
        outs = []
        if callable(outputs):
            outputs = outputs(result)
        for p in outputs or []:
            p = Path(p)
            if p.exists() and p.is_file():
                outs.append(_artifact(p, self.output))
            elif p.exists() and p.is_dir():
                continue
        rec = {"stage": name, "key": key, "status": "completed", "reused": False,
               "started": now_iso(), "finished": now_iso(), "elapsed_sec": round(time.time() - started, 3),
               "outputs": outs, "result_summary": summary or {}}
        cache = dict(rec)
        cache["result"] = result
        write_json(cache_path, cache)
        self.records.append(rec)
        return result, rec, False


def _write_speaker_script(plan: dict, path: Path):
    lines = [f"# Speaker script — {plan.get('meta', {}).get('paper_title', '')}", "",
             "> Notes are taken from the slide plan. Verify every number against the evidence database before presenting.", ""]
    for i, spec in enumerate(plan.get("slides", []), 1):
        script = (spec.get("speaker_notes") or {}).get("script", "") or "(no notes)"
        lines += [f"## Slide {i}: {spec.get('title', '')}", "", script, ""]
    write_text(path, "\n".join(lines))


def _history_rounds(repair_history: dict):
    return repair_history.get("rounds", [])


def run_pipeline(args) -> int:
    require_pptx()
    output = ensure_dir(Path(args.output).resolve())
    runner = Runner(output, force=bool(args.force), resume=not bool(args.no_resume))
    run_started = now_iso()
    entry_cmd = [sys.executable, str(Path(__file__).resolve())] + sys.argv[1:]

    # ---------------- 1. intake --------------------------------------------
    def do_intake():
        res = intake_mod.run_intake(
            paper=args.paper, template=args.template, output=output, mode=args.mode,
            config_path=args.config, duration=args.duration, audience=args.audience,
            language=args.language, citation_style=args.citation_style, title=args.title,
            author=args.author, task_brief=args.task_brief, max_slides=args.max_slides,
            min_slides=args.min_slides)
        if not res["ok"]:
            raise RuntimeError("intake validation failed: " + "; ".join(res["errors"]))
        return res

    # For resume, avoid recreating the workspace if inputs and output already match.
    intake_key_inputs = {"paper_sha256": sha256_file(args.paper) if Path(args.paper).exists() else None,
                         "template_sha256": sha256_file(args.template) if Path(args.template).exists() else None}
    if not args.force and Path(args.output).exists():
        prev_cfg = read_json(output / "config" / "task_config.json")
        prev_man = read_json(output / "manifest.json")
        same_inputs = bool(prev_cfg and prev_man and
                           prev_cfg.get("paper", {}).get("sha256") == intake_key_inputs["paper_sha256"] and
                           prev_cfg.get("template", {}).get("sha256") == intake_key_inputs["template_sha256"] and
                           prev_cfg.get("mode") == args.mode)
        if same_inputs:
            # keep existing run_id / config if explicit args do not conflict
            def do_reuse_intake():
                return {"ok": True, "manifest": prev_man, "task_config": prev_cfg,
                        "paper_copy": str(output / "input" / ("paper" + Path(args.paper).suffix.lower())),
                        "template_copy": str(output / "input" / "template.pptx"), "warnings": [], "reused_existing": True}
            res, rec, reused = runner.run("intake", intake_key_inputs, do_reuse_intake, ["manifest.json"], params={"mode": args.mode}, summary={"reused_existing": True})
        else:
            res, rec, reused = runner.run("intake", intake_key_inputs, do_intake,
                                          ["manifest.json", "logs/manifest.json", "config/task_config.json", "assumptions.md"],
                                          params={"mode": args.mode, "duration": args.duration, "language": args.language})
    else:
        res, rec, reused = runner.run("intake", intake_key_inputs, do_intake,
                                      ["manifest.json", "logs/manifest.json", "config/task_config.json", "assumptions.md"],
                                      params={"mode": args.mode, "duration": args.duration, "language": args.language})

    manifest = res["manifest"]
    task_config = res["task_config"]
    run_id = task_config.get("run_id") or manifest.get("run_id")
    paper_copy = Path(res["paper_copy"])
    template_copy = Path(res["template_copy"])
    config_path = output / "config" / "task_config.json"
    analysis_dir = ensure_dir(output / "analysis")
    template_dir = ensure_dir(output / "template")
    audit_dir = ensure_dir(output / "audit")
    pres_dir = ensure_dir(output / "presentation")
    render_dir = ensure_dir(output / "render")
    rounds_dir = ensure_dir(audit_dir / "rounds")

    # ---------------- 2. template profile ----------------------------------
    profile_path = template_dir / "template_profile.json"

    def do_profile():
        from pptx import Presentation
        prs = Presentation(str(template_copy))
        prof = template_mod.profile_template(prs, template_copy)
        write_json(profile_path, prof)
        return {"layouts": len(prof["layouts"]), "masters": len(prof["masters"])}

    _, rec, _ = runner.run("template_profile", {"template_sha256": sha256_file(template_copy)}, do_profile,
                           [profile_path], summary={"stage": "template_profile"})
    profile = read_json(profile_path)

    # ---------------- 3. paper extraction ----------------------------------
    analysis_summary = {}

    def do_extract():
        res2 = extract_mod.extract_paper(paper_copy, analysis_dir)
        return res2["summary"]

    _, rec, _ = runner.run("extract_paper", {"paper_sha256": sha256_file(paper_copy)},
                           do_extract, [analysis_dir / "paper_text.json", analysis_dir / "figure_index.json",
                                        analysis_dir / "paper_text.txt"],
                           summary={"stage": "extract_paper"})

    # ---------------- 4. evidence ------------------------------------------
    evidence_path = analysis_dir / "evidence_database.json"
    thread_path = analysis_dir / "research_thread.json"

    def do_evidence():
        res3 = evidence_mod.build_evidence(analysis_dir, args.thread, args.evidence_db)
        return {"evidence_count": res3["evidence"]["count"],
                "missing_sections": res3["thread"].get("missing_sections", []),
                "warnings": res3["warnings"][:20]}

    ev_key = {"paper_text": sha256_file(analysis_dir / "paper_text.json"),
              "figure_index": sha256_file(analysis_dir / "figure_index.json"),
              "thread_input": sha256_file(args.thread) if args.thread and Path(args.thread).exists() else None,
              "evidence_input": sha256_file(args.evidence_db) if args.evidence_db and Path(args.evidence_db).exists() else None}
    ev_result, rec, _ = runner.run("build_evidence", ev_key, do_evidence, [thread_path, evidence_path],
                                   summary={"stage": "build_evidence"})
    evidence_db = read_json(evidence_path)
    thread = read_json(thread_path)

    # ---------------- 5. slide plan ----------------------------------------
    plan_path = analysis_dir / "slide_plan.json"
    plan_v0_path = analysis_dir / "slide_plan.v0.json"

    def do_plan():
        if args.plan:
            raw = read_json(args.plan)
            plan, warns = plan_mod.normalize_plan(raw, evidence_db, task_config, profile)
            # deterministic normalization only; agent plan already includes notes
            plan.setdefault("meta", {})["generator"] = plan.get("meta", {}).get("generator") or "agent_supplied"
            plan["meta"]["source_plan"] = str(Path(args.plan).resolve())
            errs = validate_instance(plan, "slide_plan.schema.json")
            plan["meta"]["schema_errors"] = errs
            if errs and args.mode == "strict":
                raise RuntimeError("slide plan schema validation failed: " + "; ".join(errs[:6]))
        else:
            plan = plan_mod.plan_from_thread(thread, evidence_db, task_config, profile, read_json(analysis_dir / "figure_index.json"))
            warns = []
        write_json(plan_path, plan)
        write_json(plan_v0_path, plan)
        return {"slides": len(plan["slides"]), "generator": plan.get("meta", {}).get("generator"), "warnings": warns[:20]}

    plan_key = {"thread": sha256_file(thread_path), "evidence": sha256_file(evidence_path),
                "profile": sha256_file(profile_path), "config": sha256_file(config_path),
                "plan_input": sha256_file(args.plan) if args.plan and Path(args.plan).exists() else None}
    plan_result, rec, _ = runner.run("plan_slides", plan_key, do_plan, [plan_path, plan_v0_path],
                                     summary={"stage": "plan_slides"})
    plan = read_json(plan_path)

    # ---------------- 6. build v0 ------------------------------------------
    deck_v0 = pres_dir / "deck_v0.pptx"
    deck_v0_build = pres_dir / "deck_v0.build.json"

    def do_build_v0():
        res5 = build_mod.build_deck(template_copy, plan_path, profile_path, deck_v0, evidence_path,
                                    analysis_dir, config_path, deck_v0_build,
                                    pres_dir / "speaker_script.md", extra_image_dirs=[analysis_dir, analysis_dir / "figures"])
        m = res5["manifest"]
        return {"slides": m["slide_count"], "overrides": len(m["overrides"]),
                "warnings": [w for s in m["slides"] for w in s.get("warnings", [])][:30]}

    build_key = {"template": sha256_file(template_copy), "plan": sha256_file(plan_path),
                 "profile": sha256_file(profile_path), "evidence": sha256_file(evidence_path),
                 "config": sha256_file(config_path)}
    build_result, rec, _ = runner.run("build_deck_v0", build_key, do_build_v0,
                                      [deck_v0, deck_v0_build, pres_dir / "speaker_script.md"],
                                      summary={"stage": "build_deck_v0"})

    # ---------------- 7. bounded repair loop -------------------------------
    def do_initial_layout_audit():
        audit = audit_layout_mod.audit_layout(deck_v0, profile_path, config_path, deck_v0_build)
        write_json(rounds_dir / "round0_layout.json", audit)
        return {"status": audit["summary"]["status"], "overflow": len(audit["issues"]["text_overflow"]),
                "overlaps": len(audit["issues"]["overlaps"]), "aspect": len(audit["issues"]["aspect"])}

    layout_key = {"deck": sha256_file(deck_v0), "profile": sha256_file(profile_path),
                  "config": sha256_file(config_path), "build": sha256_file(deck_v0_build)}
    _, rec, _ = runner.run("audit_layout_round0", layout_key, do_initial_layout_audit,
                           [rounds_dir / "round0_layout.json"], summary={"stage": "audit_layout_round0"})
    current_layout_audit = read_json(rounds_dir / "round0_layout.json")

    repair_history = {"started_at": now_iso(), "max_rounds": int(task_config.get("limits", {}).get("max_repairs", 3)),
                      "rounds": [], "repairs": []}
    current_plan_path = plan_path
    current_plan = plan
    current_deck = deck_v0
    current_build_manifest = deck_v0_build
    current_version = 0

    max_repairs = min(3, int(task_config.get("limits", {}).get("max_repairs", 3)))
    if args.no_repair:
        max_repairs = 0

    for r in range(1, max_repairs + 1):
        new_plan, repairs, changed = repair_mod.plan_repairs(current_plan, current_layout_audit, task_config, r)
        applied = sum(1 for x in repairs if x["status"] == "applied")
        residual = sum(1 for x in repairs if x["status"] == "residual")
        repair_history["repairs"].extend(repairs)
        repair_history["rounds"].append({"round": r, "changed": changed, "applied": applied, "residual": residual,
                                         "recorded_at": now_iso()})
        if not changed:
            break
        next_plan_path = analysis_dir / f"slide_plan.r{r}.json"
        write_json(next_plan_path, new_plan)
        next_deck = pres_dir / f"deck_v{r}.pptx"
        next_build = pres_dir / f"deck_v{r}.build.json"
        r_round = r

        def do_rebuild(r=r, next_plan_path=next_plan_path, next_deck=next_deck, next_build=next_build):
            res6 = build_mod.build_deck(template_copy, next_plan_path, profile_path, next_deck, evidence_path,
                                        analysis_dir, config_path, next_build, pres_dir / "speaker_script.md",
                                        extra_image_dirs=[analysis_dir, analysis_dir / "figures"])
            m = res6["manifest"]
            return {"slides": m["slide_count"], "overrides": len(m["overrides"])}

        rb_key = {"template": sha256_file(template_copy), "plan": sha256_file(next_plan_path),
                  "profile": sha256_file(profile_path), "evidence": sha256_file(evidence_path),
                  "config": sha256_file(config_path)}
        _, _, _ = runner.run(f"build_deck_repair_round{r}", rb_key, do_rebuild, [next_deck, next_build],
                             summary={"stage": f"build_deck_repair_round{r}"})

        def do_round_layout(r=r, next_deck=next_deck, next_build=next_build):
            audit = audit_layout_mod.audit_layout(next_deck, profile_path, config_path, next_build)
            write_json(rounds_dir / f"round{r}_layout.json", audit)
            return {"status": audit["summary"]["status"],
                    "overflow": len(audit["issues"]["text_overflow"]),
                    "overlaps": len(audit["issues"]["overlaps"]),
                    "aspect": len(audit["issues"]["aspect"])}

        la_key = {"deck": sha256_file(next_deck), "profile": sha256_file(profile_path),
                  "config": sha256_file(config_path), "build": sha256_file(next_build)}
        _, _, _ = runner.run(f"audit_layout_round{r}", la_key, do_round_layout,
                             [rounds_dir / f"round{r}_layout.json"],
                             summary={"stage": f"audit_layout_round{r}"})
        current_plan = new_plan
        current_plan_path = next_plan_path
        current_deck = next_deck
        current_build_manifest = next_build
        current_version = r
        current_layout_audit = read_json(rounds_dir / f"round{r}_layout.json")
        # if the deck now has no fixable failures, stop (remaining repairs would be residual only)
        fixable = (current_layout_audit.get("issues", {}).get("text_overflow") or
                   current_layout_audit.get("issues", {}).get("aspect") or
                   current_layout_audit.get("issues", {}).get("out_of_bounds"))
        if not fixable:
            break

    repair_history["finished_at"] = now_iso()
    repair_history["final_version"] = current_version
    write_json(output / "logs" / "repair_history.json", repair_history)

    # final deck & final plan copy
    final_deck = pres_dir / "final.pptx"
    final_build = pres_dir / "final.build.json"
    shutil.copyfile(current_deck, final_deck)
    shutil.copyfile(current_build_manifest, final_build)
    if current_plan_path != plan_path:
        write_json(plan_path, current_plan)
    _write_speaker_script(current_plan, pres_dir / "speaker_script.md")

    # ---------------- 8. final audits ---------------------------------------
    final_audit_records = {}

    def do_audit_content():
        a = audit_content_mod.audit_content(final_deck, plan_path, thread_path, evidence_path,
                                            analysis_dir / "paper_text.json", config_path)
        write_json(audit_dir / "evidence_check.json", a)
        return {"status": a["summary"]["status"], "failed": a["summary"]["failed"], "warnings": a["summary"]["warnings"]}

    def do_audit_template():
        a = audit_template_mod.audit_template(final_deck, profile_path, plan_path, final_build)
        write_json(audit_dir / "template_check.json", a)
        return {"status": a["summary"]["status"], "failed": a["summary"]["failed"], "warnings": a["summary"]["warnings"]}

    def do_audit_layout():
        a = audit_layout_mod.audit_layout(final_deck, profile_path, config_path, final_build)
        write_json(audit_dir / "layout_check.json", a)
        return {"status": a["summary"]["status"], "failed": a["summary"]["failed"], "warnings": a["summary"]["warnings"]}

    common_key = {"deck": sha256_file(final_deck), "profile": sha256_file(profile_path),
                  "config": sha256_file(config_path), "plan": sha256_file(plan_path),
                  "thread": sha256_file(thread_path), "evidence": sha256_file(evidence_path),
                  "build": sha256_file(final_build)}
    _, _, _ = runner.run("audit_content", dict(common_key), do_audit_content, [audit_dir / "evidence_check.json"],
                         summary={"stage": "audit_content"})
    _, _, _ = runner.run("audit_template", dict(common_key), do_audit_template, [audit_dir / "template_check.json"],
                         summary={"stage": "audit_template"})
    _, _, _ = runner.run("audit_layout", dict(common_key), do_audit_layout, [audit_dir / "layout_check.json"],
                         summary={"stage": "audit_layout"})

    # render / export
    final_pdf = pres_dir / "final.pdf"
    render_manifest_path = audit_dir / "render_manifest.json"

    def do_render():
        m = render_mod.render_deck(final_deck, final_pdf, render_dir, dpi=args.dpi,
                                   backend=args.render_backend, timeout=args.render_timeout,
                                   report_path=render_manifest_path)
        return {"status": m["status"], "pdf_pages": m.get("pdf_page_count"),
                "pngs": len(m.get("pngs", [])), "errors": m.get("errors")}

    render_key = {"deck": sha256_file(final_deck), "dpi": args.dpi, "backend": args.render_backend}
    _, _, _ = runner.run("render_slides", render_key, do_render,
                         lambda r: [final_pdf, render_manifest_path] + ([render_dir / f"slide_{i:03d}.png" for i in range(1, int(r.get("pdf_pages") or 0) + 1)] if r.get("status") == "success" else []),
                         summary={"stage": "render_slides"})

    def do_audit_export():
        a = audit_export_mod.audit_export(final_deck, final_pdf, render_manifest_path, profile_path,
                                          plan_path, final_build, config_path)
        write_json(audit_dir / "export_check.json", a)
        return {"status": a["summary"]["status"], "failed": a["summary"]["failed"], "warnings": a["summary"]["warnings"]}

    exp_key = {"deck": sha256_file(final_deck), "pdf": sha256_file(final_pdf) if final_pdf.exists() else None,
               "render_manifest": sha256_file(render_manifest_path) if render_manifest_path.exists() else None,
               "profile": sha256_file(profile_path), "plan": sha256_file(plan_path)}
    _, _, _ = runner.run("audit_export", exp_key, do_audit_export, [audit_dir / "export_check.json"],
                         summary={"stage": "audit_export"})

    # ---------------- 9. report ---------------------------------------------
    audits = {}
    for name, fn in (("content", "evidence_check.json"), ("template", "template_check.json"),
                     ("layout", "layout_check.json"), ("export", "export_check.json")):
        audits[name] = read_json(audit_dir / fn, {})

    extra_residuals = []
    for w in (evidence_db.get("warnings") or [])[:10]:
        extra_residuals.append(f"evidence: {w}")
    for w in (build_result.get("warnings") or [])[:10]:
        extra_residuals.append(f"build: {w}")

    repro = (f"python scripts/run.py --paper input/paper.{task_config.get('paper', {}).get('format', 'pdf')} "
             f"--template input/template.pptx --output {output} --mode {args.mode}"
             + (f" --thread {args.thread}" if args.thread else "")
             + (f" --plan {args.plan}" if args.plan else ""))
    report_json = report_mod.generate_report(
        output, run_id=run_id, mode=args.mode, config=task_config, plan=current_plan,
        evidence_db=evidence_db, thread=thread, profile=profile, audits=audits,
        repair_history=repair_history, extra_residuals=extra_residuals, repro_command=repro)

    # ---------------- 10. run record ----------------------------------------
    final_summary = {
        "status": report_json["overall_status"],
        "final_pptx": _artifact(final_deck, output),
        "final_pdf": _artifact(final_pdf, output),
        "audit_report_md": _artifact(audit_dir / "audit_report.md", output),
        "audit_report_json": _artifact(audit_dir / "audit_report.json", output),
        "repair_rounds": len(repair_history.get("rounds", [])),
        "final_deck_version": current_version,
        "audit_summary": {k: (v.get("summary") or {}).get("status") for k, v in audits.items()},
        "slide_count": len(current_plan.get("slides", [])),
    }
    run_record = {
        "run_id": run_id, "mode": args.mode, "started_at": run_started, "finished_at": now_iso(),
        "output_dir": str(output), "entry_command": entry_cmd,
        "inputs": manifest.get("inputs"),
        "task_config": _artifact(config_path, output),
        "tool_versions": manifest.get("tool_versions") or tool_versions(),
        "font_environment": manifest.get("font_environment") or FontResolver().summary(),
        "stages": runner.records,
        "repair_rounds": repair_history.get("rounds", []),
        "final": final_summary,
        "generated_files": [a for rec in runner.records for a in (rec.get("outputs") or [])],
    }
    write_json(output / "logs" / "run.json", run_record)
    try:
        result_contract.write_result_file(output)
    except Exception as exc:
        print(f"WARNING: failed to write result.json: {type(exc).__name__}: {exc}")
    print(f"PIPELINE {final_summary['status'].upper()}: {final_summary['slide_count']} slides, "
          f"audits={final_summary['audit_summary']}, repairs={final_summary['repair_rounds']}")
    print(f"  final deck: {final_deck}")
    print(f"  report:     {audit_dir / 'audit_report.md'}")
    return 0 if final_summary["status"] in ("pass", "warn") else 1


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Academic PPT Intelligence & Template Adaptation pipeline.")
    ap.add_argument("--paper", required=True, help="input paper (.pdf/.docx)")
    ap.add_argument("--template", required=True, help="input PowerPoint template (.pptx)")
    ap.add_argument("--output", required=True, help="output directory")
    ap.add_argument("--mode", default="autonomous", choices=["interactive", "autonomous", "strict"])
    ap.add_argument("--config", help="optional task_config.json to merge")
    ap.add_argument("--duration", type=float, help="talk duration in minutes")
    ap.add_argument("--language", choices=["en", "zh"])
    ap.add_argument("--audience")
    ap.add_argument("--citation-style")
    ap.add_argument("--title")
    ap.add_argument("--author")
    ap.add_argument("--task-brief", help="task brief file or literal text")
    ap.add_argument("--max-slides", type=int)
    ap.add_argument("--min-slides", type=int)
    ap.add_argument("--thread", help="agent-authored research_thread.json (optional)")
    ap.add_argument("--evidence-db", help="agent-authored evidence_database.json (optional)")
    ap.add_argument("--plan", help="agent-authored slide_plan.json (optional)")
    ap.add_argument("--no-repair", action="store_true", help="disable the bounded repair loop")
    ap.add_argument("--render-backend", default="auto", choices=["auto", "libreoffice", "powerpoint", "none"])
    ap.add_argument("--dpi", type=int, default=144)
    ap.add_argument("--render-timeout", type=int, default=300)
    ap.add_argument("--force", action="store_true", help="ignore stage caches and rerun everything")
    ap.add_argument("--no-resume", action="store_true", help="do not reuse cached stages")
    ap.add_argument("--debug", action="store_true", help="print full traceback on failure")
    args = ap.parse_args(argv)
    if args.mode == "interactive" and not sys.stdin.isatty():
        # non-interactive execution cannot ask questions; behave like autonomous and record it
        args.mode = "autonomous"
    try:
        return run_pipeline(args)
    except Exception as exc:
        print(f"PIPELINE FAILED: {type(exc).__name__}: {exc}", file=sys.stderr)
        if args.debug:
            traceback.print_exc()
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
