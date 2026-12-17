#!/usr/bin/env python3
"""Challenge runtime adapter: /input/case.json + task.md -> /app/output/result.json + editable deck/PDF/preview.

Usage:
    python scripts/run_case.py --input-dir /input --output /app/output --work-dir /app/work/academic_ppt

It discovers the paper (PDF/DOCX) and PowerPoint template (PPTX) from case.json, task.md or input files,
calls the normal pipeline with the case constraints, copies deliverables to the output directory and writes
a structured result.json with case_id, page-level evidence mapping, verification, uncertainty and change log.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import sys
import traceback
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import read_json, sha256_file, write_json, write_text
import result_contract
import run as run_mod

PAPER_EXT = {".pdf", ".docx"}
TEMPLATE_EXT = {".pptx"}


def _read_text(path: Path) -> str:
    try:
        return Path(path).read_text(encoding="utf-8-sig", errors="replace")
    except Exception:
        return ""


def _candidate_path(value, bases):
    if not isinstance(value, str):
        return None
    s = value.strip().strip("\"'")
    if not s or len(s) > 500 or s.startswith(("http://", "https://", "data:")):
        return None
    p = Path(s)
    candidates = []
    if p.is_absolute():
        candidates.append(p)
    else:
        for b in bases:
            if b:
                candidates.append(Path(b) / p)
                candidates.append(Path(b) / p.name)
    for c in candidates:
        try:
            if c.is_file():
                return c.resolve()
        except OSError:
            pass
    return None


def _walk_strings(obj, path=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _walk_strings(v, f"{path}.{k}" if path else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from _walk_strings(v, f"{path}[{i}]")
    elif isinstance(obj, str):
        yield path, obj


def discover_inputs(case: dict, case_path: Path, input_dir: Path, task_text: str) -> tuple[Path | None, Path | None, list[dict]]:
    """Find paper/template files without assuming a fixed field layout."""
    bases = [input_dir, case_path.parent if case_path else input_dir, Path.cwd()]
    candidates = []  # (priority, kind, path, source)

    def add(kind, path, priority, source):
        if path:
            candidates.append({"priority": priority, "kind": kind, "path": path, "source": source})

    def classify_by_name(name_hint: str, ext: str):
        low = name_hint.lower()
        tpl_hint = any(w in low for w in ("template", "模板", "ppt模板", "pptx_template"))
        paper_hint = any(w in low for w in ("paper", "论文", "manuscript", "source", "研究材料", "materials", "论文原文"))
        if ext in TEMPLATE_EXT:
            return "template", 0 if tpl_hint else 2
        if ext in PAPER_EXT:
            return "paper", 0 if paper_hint else 1
        return None, None

    # 1) values inside case.json
    if isinstance(case, dict):
        for keypath, val in _walk_strings(case):
            ext = Path(val.split("?")[0]).suffix.lower()
            if ext not in PAPER_EXT and ext not in TEMPLATE_EXT:
                continue
            p = _candidate_path(val, bases)
            if not p:
                continue
            kind, prio = classify_by_name(keypath + " " + p.name, ext)
            add(kind, p, prio, f"case.json:{keypath}")

    # 2) paths mentioned in task.md
    for match in re.finditer(r"[^\s\"'`<>|]+?\.(?:pdf|docx|pptx)\b", task_text or "", re.I):
        raw = match.group(0).strip("()[]{}.,;，。；：")
        p = _candidate_path(raw, bases)
        if not p:
            continue
        kind, prio = classify_by_name(raw, p.suffix.lower())
        add(kind, p, prio + 1, "task.md")

    # 3) fallback: scan input directory (shallow) for files
    if input_dir.exists():
        try:
            for p in sorted(input_dir.rglob("*")):
                if not p.is_file():
                    continue
                if len(p.relative_to(input_dir).parts) > 4:
                    continue
                ext = p.suffix.lower()
                if ext in TEMPLATE_EXT:
                    add("template", p.resolve(), 4 if "template" not in p.name.lower() else 3, "input_scan")
                elif ext in PAPER_EXT:
                    if any(w in p.name.lower() for w in ("template", "模板", "task", "brief", "评分", "rubric")):
                        continue
                    add("paper", p.resolve(), 5, "input_scan")
        except Exception:
            pass

    def choose(kind):
        cand = [c for c in candidates if c["kind"] == kind]
        if not cand:
            return None
        # priority first, then prefer paper PDF over DOCX, then larger file (main manuscript over supplements)
        cand.sort(key=lambda c: (c["priority"], 0 if c["path"].suffix.lower() == ".pdf" else 1, -c["path"].stat().st_size))
        return cand[0]["path"]

    paper = choose("paper")
    template = choose("template")
    return paper, template, candidates


def _first_value(sources: list[dict], keys: tuple):
    for src in sources:
        if not isinstance(src, dict):
            continue
        for k in keys:
            if k in src and src[k] not in (None, "", [], {}):
                return src[k]
    return None


def _number(value):
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        m = re.search(r"\d+(?:\.\d+)?", value)
        if m:
            return float(m.group())
    return None


def extract_constraints(case: dict, task_text: str):
    sources = []
    if isinstance(case, dict):
        sources.append(case)
        for k in ("constraints", "config", "task", "inputs", "input"):
            if isinstance(case.get(k), dict):
                sources.append(case[k])
    duration = _number(_first_value(sources, ("duration_minutes", "duration_min", "duration", "talk_duration", "minutes")))
    if duration is None:
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:分钟|min(?:ute)?s?)\b", task_text or "", re.I)
        if m:
            duration = float(m.group(1))
    lang_raw = _first_value(sources, ("language", "lang", "locale", "report_language"))
    language = None
    if lang_raw:
        low = str(lang_raw).lower()
        if low.startswith("zh") or "chinese" in low or "中文" in low.lower():
            language = "zh"
        elif low.startswith("en") or "english" in low or "英文" in low.lower():
            language = "en"
    if language is None and task_text:
        if re.search(r"(用中文|中文汇报|中文演讲|Chinese\s+(?:slides|presentation))", task_text, re.I):
            language = "zh"
        elif re.search(r"(用英文|英文汇报|English\s+(?:slides|presentation))", task_text, re.I):
            language = "en"
    audience = _first_value(sources, ("audience", "target_audience", "audience_level"))
    citation = _first_value(sources, ("citation_style", "citation", "references_style"))
    title = _first_value(sources, ("title", "paper_title", "presentation_title"))
    author = _first_value(sources, ("author", "presenter", "speaker"))
    max_slides = _number(_first_value(sources, ("max_slides", "maximum_slides", "slide_limit", "max_slide_count", "slide_count", "slides")))
    min_slides = _number(_first_value(sources, ("min_slides", "minimum_slides", "min_slide_count")))
    if max_slides is None and task_text:
        m_max = re.search(r"(?:最多|不超过|至多|max(?:imum)?(?:\s+of)?|no more than)\s*(\d+)\s*(?:页|张|slides?|pages?)", task_text, re.I)
        if m_max:
            max_slides = float(m_max.group(1))
        m_min = re.search(r"(?:至少|不少于|min(?:imum)?(?:\s+of)?|at least)\s*(\d+)\s*(?:页|张|slides?|pages?)", task_text, re.I)
        if m_min:
            min_slides = float(m_min.group(1))
    return {
        "duration": duration, "language": language, "audience": str(audience) if audience else None,
        "citation_style": str(citation) if citation else None, "title": str(title) if title else None,
        "author": str(author) if author else None,
        "max_slides": int(max_slides) if max_slides is not None else None,
        "min_slides": int(min_slides) if min_slides is not None else None,
    }


def _case_id(case: dict, case_path: Path, input_dir: Path):
    if isinstance(case, dict):
        for k in ("case_id", "caseId", "id", "name", "case_name"):
            v = case.get(k)
            if isinstance(v, (str, int)) and str(v).strip():
                return str(v).strip()
    if case_path and case_path.exists():
        return case_path.parent.name or "case"
    return input_dir.name or "case"


def _case_workdir_name(case_id: str) -> str:
    """Per-case pipeline work directory so several cases can share one container safely."""
    raw = str(case_id or "case")
    slug = re.sub(r"[^A-Za-z0-9._-]+", "_", raw)[:48].strip("_") or "case"
    digest = hashlib.sha256(raw.encode("utf-8")).hexdigest()[:8]
    return f"pipeline_run_{slug}_{digest}"


def _copy_outputs(pipeline_dir: Path, output_dir: Path):
    output_dir.mkdir(parents=True, exist_ok=True)
    # Start from a clean output directory. A repeat run in the same container must not leave
    # stale audit reports or previews from an earlier run/case for result.json to read.
    for child in list(output_dir.iterdir()):
        try:
            if child.is_dir() and not child.is_symlink():
                shutil.rmtree(child, ignore_errors=True)
            else:
                child.unlink()
        except OSError:
            pass
    if pipeline_dir.exists():
        shutil.copytree(pipeline_dir, output_dir, dirs_exist_ok=True,
                        ignore=shutil.ignore_patterns(".render_tmp*", "*.tmp"))
    final_pptx = pipeline_dir / "presentation" / "final.pptx"
    final_pdf = pipeline_dir / "presentation" / "final.pdf"
    if final_pptx.exists():
        shutil.copyfile(final_pptx, output_dir / "result.pptx")
    if final_pdf.exists():
        shutil.copyfile(final_pdf, output_dir / "result.pdf")
    if (pipeline_dir / "render").exists():
        shutil.copytree(pipeline_dir / "render", output_dir / "preview", dirs_exist_ok=True)


def _write_case_result(output_dir: Path, case_meta: dict, status_override=None, error=None):
    record = result_contract.collect_result(output_dir, case_meta=case_meta,
                                            status_override=status_override, error=error)
    write_json(output_dir / "result.json", record)
    return record


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Challenge runtime adapter: case.json + task.md -> result.json + deliverables.")
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--task", default="/input/task.md")
    ap.add_argument("--input-dir", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--work-dir", default="/app/work/academic_ppt")
    ap.add_argument("--mode", default="autonomous", choices=["interactive", "autonomous", "strict"])
    ap.add_argument("--render-backend", default="auto", choices=["auto", "libreoffice", "powerpoint", "none"])
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--debug", action="store_true")
    args = ap.parse_args(argv)

    input_dir = Path(args.input_dir)
    output_dir = Path(args.output)
    work_dir = Path(args.work_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    case_path = Path(args.case)
    task_path = Path(args.task)
    if not case_path.exists() and (input_dir / "case.json").is_file():
        case_path = input_dir / "case.json"
    if not task_path.exists() and (input_dir / "task.md").is_file():
        task_path = input_dir / "task.md"
    case_id = ""
    case_meta = {"case_file": str(case_path), "task_file": str(task_path)}
    error = None
    rc = 2
    try:
        case = read_json(case_path, {}) if case_path.exists() else {}
        task_text = _read_text(task_path) if task_path.exists() else ""
        if isinstance(case, dict):
            extras = []
            for k in ("task", "task_description", "description", "brief", "instructions"):
                v = case.get(k)
                if isinstance(v, str) and v.strip():
                    extras.append(v.strip())
            if extras:
                task_text = (task_text + "\n" + "\n".join(extras)).strip()
        case_id = _case_id(case, case_path, input_dir)
        case_meta.update({"case_id": case_id, "case_file": str(case_path) if case_path.exists() else None,
                          "task_file": str(task_path) if task_path.exists() else None})
        contract = None
        if isinstance(case, dict):
            contract = case.get("output_contract") or case.get("outputContract") or case.get("required_output")
        if contract is not None:
            case_meta["output_contract"] = contract
        paper, template, candidates = discover_inputs(case, case_path, input_dir, task_text)
        case_meta["discovered_inputs"] = [
            {"kind": c["kind"], "path": str(c["path"]), "source": c["source"]} for c in candidates[:15]
        ]
        if not paper or not template:
            missing = []
            if not paper:
                missing.append("paper (.pdf/.docx)")
            if not template:
                missing.append("template (.pptx)")
            error = f"Missing required input file(s): {', '.join(missing)}; searched case.json, task.md and {input_dir}"
            record = _write_case_result(output_dir, case_meta, status_override="failed", error=error)
            print(f"RUN_CASE FAILED: {error}")
            return 1

        constraints = extract_constraints(case, task_text)
        pipeline_dir = work_dir / _case_workdir_name(case_id)
        if args.force and pipeline_dir.exists():
            shutil.rmtree(pipeline_dir, ignore_errors=True)
        argv_run = [
            "--paper", str(paper), "--template", str(template), "--output", str(pipeline_dir),
            "--mode", args.mode, "--render-backend", args.render_backend, "--dpi", str(args.dpi),
        ]
        if task_path.exists():
            argv_run += ["--task-brief", str(task_path)]
        elif task_text:
            argv_run += ["--task-brief", task_text]
        for flag, key in (("--duration", "duration"), ("--language", "language"), ("--audience", "audience"),
                          ("--citation-style", "citation_style"), ("--title", "title"), ("--author", "author"),
                          ("--max-slides", "max_slides"), ("--min-slides", "min_slides")):
            val = constraints.get(key)
            if val not in (None, ""):
                argv_run += [flag, str(val)]
        if args.debug:
            argv_run += ["--debug"]
        case_meta["pipeline_argv"] = argv_run
        rc = 2
        try:
            rc = run_mod.main(argv_run)
        except SystemExit as exc:  # argparse errors or explicit exits from the pipeline entry
            code = exc.code if isinstance(exc.code, int) else 2
            rc = code
            if code not in (0, 1):
                error = f"pipeline exited via SystemExit({exc.code!r})"
        except Exception as exc:
            error = f"pipeline exception: {type(exc).__name__}: {exc}"
            if args.debug:
                error += "\n" + traceback.format_exc()[-2000:]
        if error is None and rc not in (0, 1):
            # run.py returns 1 for a completed run whose structured audit is fail (the report
            # exists); any other non-zero code means the pipeline stopped before finishing.
            error = f"pipeline stopped with exit code {rc} before completing an audit report"

        _copy_outputs(pipeline_dir, output_dir)
        status_override = None
        if error:
            status_override = "failed"
        record = _write_case_result(output_dir, case_meta, status_override=status_override, error=error)
        if error:
            print(f"RUN_CASE PARTIAL/FAILED: {error}")
            return 1
        # A completed pipeline run (pass/warn/fail) is reported through result.json; do not turn a
        # structured audit failure into a harness crash.
        print(f"RUN_CASE {str(record.get('status', 'unknown')).upper()}: case_id={case_id} "
              f"slides={record.get('primary_result', {}).get('slide_count')} output={output_dir}")
        return 0
    except Exception as exc:
        error = f"{type(exc).__name__}: {exc}"
        if args.debug:
            error += "\n" + traceback.format_exc()[-3000:]
        try:
            case_meta.setdefault("case_id", case_id or "unknown")
            record = _write_case_result(output_dir, case_meta, status_override="failed", error=error)
        except Exception:
            write_json(output_dir / "result.json", {
                "schema": "academic-ppt-result/1.0", "case_id": case_id or "unknown", "status": "failed",
                "error": error, "uncertainty": [{"type": "run_error", "detail": error}],
                "evidence_mapping": [], "artifacts": {}, "verification": {},
            })
        print(f"RUN_CASE FAILED: {error}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
