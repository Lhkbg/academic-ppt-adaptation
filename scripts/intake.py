#!/usr/bin/env python3
"""Stage 1 - Intake: validate inputs, fix constraints, hash files, write manifest."""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (ensure_dir, file_record, new_run_id, now_iso, read_json, require_pptx,
                    sha256_file, tool_versions, validate_instance, write_json, write_text)
from font_tools import FontResolver

SUPPORTED_PAPER = {".pdf", ".docx", ".doc"}
SUPPORTED_TEMPLATE = {".pptx", ".potx"}


def _magic_ok(path: Path, kind: str) -> bool:
    try:
        head = path.open("rb").read(8)
    except Exception:
        return False
    if kind == "pdf":
        return head.startswith(b"%PDF")
    return head.startswith(b"PK")


def _detect_language(paper: Path) -> str:
    try:
        from pdf_tools import extract_document
        doc = extract_document(paper)
        sample = " ".join(p.get("text", "") for p in doc.get("pages", [])[:3])
        if not sample.strip():
            return "en"
        cjk = len(re.findall(r"[\u4e00-\u9fff]", sample))
        letters = len(re.findall(r"[A-Za-z]", sample))
        return "zh" if cjk > 0 and cjk / max(1, cjk + letters) > 0.12 else "en"
    except Exception:
        return "en"


def _extract_constraints(brief: str) -> dict:
    out = {}
    if not brief:
        return out
    m = re.search(r"(\d+)\s*(?:[-–~至]\s*(\d+))?\s*(?:slides?|pages?|页)", brief, flags=re.I)
    if m:
        if m.group(2):
            out["slide_count_range"] = [int(m.group(1)), int(m.group(2))]
        else:
            out["slide_count_mentioned"] = int(m.group(1))
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|分钟)", brief, flags=re.I)
    if m:
        out["duration_minutes"] = float(m.group(1))
    if re.search(r"no more than|at most|不超过|至多", brief, flags=re.I) and "slide_count_range" not in out:
        m2 = re.search(r"(?:no more than|at most|不超过|至多)\D{0,8}(\d+)\D{0,8}(?:slides?|页)", brief, flags=re.I)
        if m2:
            out["max_slides"] = int(m2.group(1))
    if re.search(r"(?:do not|don't|不要).{0,20}(?:change|modify|修改|改动).{0,10}template", brief, flags=re.I):
        out["preserve_template"] = True
    return out


def run_intake(*, paper, template, output, mode="autonomous", config_path=None, duration=None,
               audience=None, language=None, citation_style=None, title=None, author=None,
               task_brief=None, task_constraints=None, max_slides=None, min_slides=None) -> dict:
    require_pptx()
    output = ensure_dir(Path(output).resolve())
    errors, warnings = [], []

    # --- validate inputs ----------------------------------------------------
    paper = Path(paper).resolve() if paper else None
    template = Path(template).resolve() if template else None
    if not paper or not paper.exists():
        errors.append(f"paper not found: {paper}")
    elif paper.suffix.lower() not in SUPPORTED_PAPER:
        errors.append(f"unsupported paper format: {paper.suffix}")
    elif paper.stat().st_size == 0 or not _magic_ok(paper, "pdf" if paper.suffix.lower() == ".pdf" else "zip"):
        errors.append(f"paper file is empty or not a valid format: {paper}")
    if not template or not template.exists():
        errors.append(f"template not found: {template}")
    elif template.suffix.lower() not in SUPPORTED_TEMPLATE:
        errors.append(f"unsupported template format: {template.suffix}")
    elif template.stat().st_size == 0 or not _magic_ok(template, "zip"):
        errors.append(f"template file is empty or not a valid PPTX: {template}")
    if mode not in ("interactive", "autonomous", "strict"):
        errors.append(f"invalid mode: {mode}")

    # template must open
    template_check = None
    if not errors:
        try:
            from pptx import Presentation
            prs = Presentation(str(template))
            template_check = {"slide_layouts": [l.name for l in prs.slide_layouts],
                              "sample_slides": len(prs.slides),
                              "slide_size_emu": [int(prs.slide_width), int(prs.slide_height)]}
            if not prs.slide_layouts:
                errors.append("template contains no slide layouts")
        except Exception as exc:
            errors.append(f"template cannot be opened by python-pptx: {exc}")

    if errors:
        return {"ok": False, "errors": errors, "warnings": warnings}

    # --- copy inputs --------------------------------------------------------
    input_dir = ensure_dir(output / "input")
    paper_copy = input_dir / ("paper" + paper.suffix.lower())
    template_copy = input_dir / "template.pptx"
    shutil.copyfile(paper, paper_copy)
    shutil.copyfile(template, template_copy)
    src_records = {"paper": file_record(paper), "template": file_record(template)}

    # --- config -------------------------------------------------------------
    config = read_json(config_path) if config_path and Path(config_path).exists() else {}
    if config_path and Path(config_path).exists():
        errs = validate_instance(config, "task.schema.json")
        if errs:
            warnings.append("task config failed schema validation: " + "; ".join(errs[:5]))
    brief_text = ""
    if task_brief:
        bp = Path(task_brief)
        brief_text = bp.read_text(encoding="utf-8", errors="replace") if bp.exists() else str(task_brief)
    brief_constraints = _extract_constraints(brief_text)

    assumptions = list(config.get("assumptions") or [])

    def assumed(item, value, reason):
        assumptions.append({"item": item, "value": value, "reason": reason, "stage": "intake"})
        return value

    duration_v = duration if duration is not None else config.get("duration_minutes")
    if duration_v is None:
        duration_v = brief_constraints.get("duration_minutes", config.get("duration_minutes"))
    if duration_v is None:
        duration_v = assumed("duration_minutes", 10, "No explicit duration; default 10-minute academic talk.")
    duration_v = float(duration_v)

    lang_v = language or config.get("language")
    if not lang_v:
        lang_v = brief_constraints.get("language") or _detect_language(paper)
        assumed("language", lang_v, "Detected from the paper text (CJK ratio) because no language was specified.")
    audience_v = audience or config.get("audience") or assumed("audience", "academic peers", "No audience specified.")
    citation_v = citation_style or config.get("citation_style") or assumed("citation_style", "numeric", "No citation style specified.")

    slide_range = config.get("slide_count_range") or task_constraints or {}
    sc_min = min_slides if min_slides is not None else slide_range.get("min") or slide_range.get("slide_count_range", [None, None])[0]
    sc_max = max_slides if max_slides is not None else slide_range.get("max") or slide_range.get("slide_count_range", [None, None])[1]
    if sc_min is None and brief_constraints.get("slide_count_range"):
        sc_min, sc_max = brief_constraints["slide_count_range"]
    if sc_max is None and brief_constraints.get("max_slides"):
        sc_max = brief_constraints["max_slides"]

    run_id = new_run_id()
    task_config = {
        "run_id": run_id,
        "mode": mode,
        "paper": {"path": str(paper_copy), "original_name": paper.name, "format": paper.suffix.lower().lstrip("."),
                  "sha256": src_records["paper"]["sha256"], "size": src_records["paper"]["size"]},
        "template": {"path": str(template_copy), "original_name": template.name, "format": template.suffix.lower().lstrip("."),
                     "sha256": src_records["template"]["sha256"], "size": src_records["template"]["size"]},
        "task_brief": brief_text.strip() or None,
        "duration_minutes": duration_v,
        "language": lang_v,
        "audience": audience_v,
        "citation_style": citation_v,
        "title": title or config.get("title"),
        "author": author or config.get("author"),
        "slide_count_range": {"min": sc_min, "max": sc_max},
        "constraints": brief_constraints,
        "limits": {
            "max_repairs": int(config.get("max_repairs", 3)),
            "min_body_pt": float(config.get("min_body_pt", 16.0)),
            "min_title_pt": float(config.get("min_title_pt", 24.0)),
            "min_figure_width_in": float(config.get("min_figure_width_in", 3.5)),
            "min_figure_dpi": float(config.get("min_figure_dpi", 96.0)),
            "overlap_area_ratio": float(config.get("overlap_area_ratio", 0.15)),
            "require_render": bool(config.get("require_render", mode != "autonomous")),
        },
        "assumptions": assumptions,
        "created_at": now_iso(),
    }
    errs = validate_instance(task_config, "task.schema.json")
    if errs:
        warnings.append("task_config schema issues: " + "; ".join(errs[:5]))
    write_json(output / "config" / "task_config.json", task_config)

    # --- manifest -----------------------------------------------------------
    manifest = {
        "run_id": run_id,
        "mode": mode,
        "created_at": now_iso(),
        "workspace": str(output),
        "inputs": src_records,
        "input_copies": {"paper": file_record(paper_copy), "template": file_record(template_copy)},
        "task_config": "config/task_config.json",
        "template_check": template_check,
        "tool_versions": tool_versions(),
        "font_environment": FontResolver().summary(),
        "python_executable": sys.executable,
    }
    write_json(output / "manifest.json", manifest)
    write_json(output / "logs" / "manifest.json", manifest)

    # assumptions.md
    lines = ["# Run assumptions and extracted constraints", "", f"- Run ID: `{run_id}`", f"- Mode: `{mode}`"]
    if brief_text.strip():
        lines += ["", "## Task brief (verbatim)", "", brief_text.strip()]
    lines += ["", "## Extracted constraints", "", "```json",
              json.dumps(brief_constraints, ensure_ascii=False, indent=2), "```", "",
              "## Recorded assumptions", ""]
    if assumptions:
        for a in assumptions:
            lines.append(f"- **{a['item']}** = `{a['value']}` — {a['reason']}")
    else:
        lines.append("- None: all task parameters were explicit.")
    write_text(output / "assumptions.md", "\n".join(lines) + "\n")

    return {"ok": True, "errors": errors, "warnings": warnings, "manifest": manifest,
            "task_config": task_config, "paper_copy": str(paper_copy), "template_copy": str(template_copy)}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Intake: validate paper/template, fix constraints, write manifest.")
    ap.add_argument("--paper", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--mode", default="autonomous", choices=["interactive", "autonomous", "strict"])
    ap.add_argument("--config", help="optional task_config json to merge")
    ap.add_argument("--duration", type=float, help="talk duration in minutes")
    ap.add_argument("--language", choices=["en", "zh"])
    ap.add_argument("--audience")
    ap.add_argument("--citation-style")
    ap.add_argument("--title")
    ap.add_argument("--author")
    ap.add_argument("--task-brief", help="path to task brief or literal text")
    ap.add_argument("--max-slides", type=int)
    ap.add_argument("--min-slides", type=int)
    args = ap.parse_args(argv)
    res = run_intake(paper=args.paper, template=args.template, output=args.output, mode=args.mode,
                     config_path=args.config, duration=args.duration, audience=args.audience,
                     language=args.language, citation_style=args.citation_style, title=args.title,
                     author=args.author, task_brief=args.task_brief, max_slides=args.max_slides,
                     min_slides=args.min_slides)
    if not res["ok"]:
        print("INTAKE FAILED:\n- " + "\n- ".join(res["errors"]), file=sys.stderr)
        return 2
    print(f"intake ok: run_id={res['manifest']['run_id']} output={Path(args.output).resolve()}")
    for w in res["warnings"]:
        print("warning:", w)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
