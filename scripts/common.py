#!/usr/bin/env python3
"""Shared deterministic helpers for the academic-ppt-adaptation skill."""
from __future__ import annotations

import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import uuid
from datetime import datetime, timezone
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
SCHEMA_DIR = SKILL_DIR / "schemas"
STAGE_VERSION = "1.0.0"

# ---------------------------------------------------------------------------
# basic IO / time
# ---------------------------------------------------------------------------


def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def new_run_id() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]


def read_json(path, default=None):
    p = Path(path)
    if not p.exists():
        return default
    with p.open("r", encoding="utf-8-sig") as f:
        return json.load(f)


def write_json(path, data) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        f.write("\n")
    return p


def write_text(path, text: str) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")
    return p


def ensure_dir(path) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_obj(obj) -> str:
    payload = json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return sha256_bytes(payload)


def file_record(path) -> dict:
    p = Path(path)
    return {"path": str(p), "name": p.name, "size": p.stat().st_size if p.exists() else None,
            "sha256": sha256_file(p) if p.exists() else None}


def hash_files(paths) -> str:
    recs = []
    for p in paths:
        if p is None:
            continue
        p = Path(p)
        recs.append({"name": p.name, "sha256": sha256_file(p) if p.exists() else None})
    return sha256_obj(recs)


def safe_slug(text: str, max_len: int = 60) -> str:
    s = re.sub(r"[^A-Za-z0-9._-]+", "-", str(text)).strip("-")
    return (s or "x")[:max_len]


# ---------------------------------------------------------------------------
# commands / environment
# ---------------------------------------------------------------------------


def run_cmd(cmd, cwd=None, timeout=180, check=False, max_output: int = 8000) -> dict:
    """Run a command without a shell and return a JSON-ready record.

    stdout/stderr are clipped to the last ``max_output`` characters to keep
    logs bounded; pass a large value when the caller needs full output.
    """
    started = now_iso()
    try:
        proc = subprocess.run(
            [str(c) for c in cmd], cwd=str(cwd) if cwd else None, capture_output=True,
            text=True, encoding="utf-8", errors="replace", timeout=timeout,
        )
        rec = {
            "cmd": [str(c) for c in cmd], "returncode": proc.returncode,
            "stdout": proc.stdout[-max_output:] if max_output else proc.stdout,
            "stderr": proc.stderr[-4000:],
            "started": started, "finished": now_iso(),
        }
    except FileNotFoundError as exc:
        rec = {"cmd": [str(c) for c in cmd], "returncode": 127, "stdout": "", "stderr": str(exc),
               "started": started, "finished": now_iso(), "error": "command_not_found"}
    except subprocess.TimeoutExpired as exc:
        rec = {"cmd": [str(c) for c in cmd], "returncode": 124,
               "stdout": (exc.stdout or "") if isinstance(exc.stdout, str) else "",
               "stderr": f"timeout after {timeout}s", "started": started,
               "finished": now_iso(), "error": "timeout"}
    if check and rec["returncode"] != 0:
        raise RuntimeError(f"command failed ({rec['returncode']}): {rec['cmd']}\n{rec['stderr']}")
    return rec


def find_tool(name: str, extra_paths=()):
    """Locate an executable via PATH or explicit candidate paths."""
    found = shutil.which(name)
    if found:
        return found
    for cand in extra_paths:
        if cand and Path(cand).exists():
            return str(cand)
    return None


def find_soffice():
    env = os.environ.get("SOFFICE_PATH")
    cands = [env] if env else []
    cands += [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice", "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    return find_tool("soffice", cands)


def find_pdf_tool(name: str):
    env_p = os.environ.get(name.upper() + "_PATH")
    return find_tool(name, [env_p] if env_p else [])


def python_version_info() -> dict:
    return {"python": platform.python_version(), "platform": platform.platform(),
            "machine": platform.machine(), "executable": sys.executable}


def tool_versions() -> dict:
    versions = python_version_info()
    for mod, key in (("pptx", "python_pptx"), ("docx", "python_docx"), ("lxml", "lxml"),
                     ("PIL", "pillow"), ("jsonschema", "jsonschema")):
        try:
            m = __import__(mod)
            try:
                from importlib import metadata as importlib_metadata
                dist = {"PIL": "Pillow", "pptx": "python-pptx", "docx": "python-docx"}.get(mod, mod)
                versions[key] = importlib_metadata.version(dist)
            except Exception:
                versions[key] = getattr(m, "__version__", "unknown")
        except Exception:
            versions[key] = None
    versions["libreoffice"] = find_soffice()
    versions["pdftotext"] = find_pdf_tool("pdftotext")
    versions["pdftoppm"] = find_pdf_tool("pdftoppm")
    try:
        import fitz  # type: ignore
        versions["pymupdf"] = getattr(fitz, "__doc__", "present").splitlines()[0] if getattr(fitz, "__doc__", None) else "present"
    except Exception:
        versions["pymupdf"] = None
    return versions


def require_pptx():
    try:
        import pptx  # noqa: F401
        return True
    except Exception as exc:
        raise SystemExit(
            "python-pptx is required. Install dependencies with:\n"
            "  python -m pip install -r requirements.txt\n"
            f"(import error: {exc})"
        )


# ---------------------------------------------------------------------------
# schema validation
# ---------------------------------------------------------------------------


def load_schema(name: str) -> dict:
    path = SCHEMA_DIR / name
    if not path.exists():
        raise FileNotFoundError(f"schema not found: {path}")
    return read_json(path)


def validate_instance(instance, schema_name: str) -> list[str]:
    """Return a list of validation error strings (empty means valid)."""
    schema = load_schema(schema_name)
    try:
        import jsonschema
    except Exception:
        # Minimal fallback: only required keys on objects.
        errors = []
        for req in schema.get("required", []):
            if isinstance(instance, dict) and req not in instance:
                errors.append(f"missing required property '{req}'")
        return errors
    validator = jsonschema.Draft202012Validator(schema)
    out = []
    for err in sorted(validator.iter_errors(instance), key=lambda e: list(e.absolute_path)):
        loc = "/".join(str(x) for x in err.absolute_path) or "<root>"
        out.append(f"{loc}: {err.message}")
    return out


# ---------------------------------------------------------------------------
# text / numbers
# ---------------------------------------------------------------------------

_WS_RE = re.compile(r"\s+")
_ABBREV = ["e.g.", "i.e.", "etc.", "vs.", "cf.", "et al.", "fig.", "figs.", "no.", "vol.", "pp.", "eq.", "dr.", "mr.", "ms."]


_CJK_GAP_RE = re.compile(r"(?<=[\u3400-\u4dbf\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]) "
                         r"(?=[\u3400-\u4dbf\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af])")


def normalize_ws(text: str) -> str:
    s = _WS_RE.sub(" ", str(text or "")).strip()
    # PDF line wraps inside Chinese words appear as "研 究"; join adjacent CJK characters.
    return _CJK_GAP_RE.sub("", s)


def normalize_match_text(text: str) -> str:
    return normalize_ws(text).lower()


_TOKEN_RE = re.compile(r"[a-z0-9]+|[\u3400-\u4dbf\u4e00-\u9fff]")


def near_duplicate(a: str, b: str, threshold: float = 0.75) -> bool:
    """Conservative near-duplicate test for extractive academic sentences.

    Catches exact repeats, shared long prefixes (e.g. "We propose X, a module that ..."
    rewritten with one extra clause), and high token Jaccard overlap across paraphrases.
    Returns False for short strings where overlap is not informative.
    """
    na, nb = normalize_match_text(a).strip(" .;"), normalize_match_text(b).strip(" .;")
    if not na or not nb:
        return False
    if na == nb:
        return True
    if len(na) >= 60 and len(nb) >= 60 and na[:60] == nb[:60] and abs(len(na) - len(nb)) <= 120:
        return True
    ta, tb = set(_TOKEN_RE.findall(na)), set(_TOKEN_RE.findall(nb))
    if len(ta) < 6 or len(tb) < 6:
        return False
    return len(ta & tb) / max(1, len(ta | tb)) >= threshold


def split_sentences(text: str) -> list[str]:
    """Sentence splitter tolerant of common academic abbreviations and decimals."""
    text = normalize_ws(text)
    if not text:
        return []
    protected = text
    for i, ab in enumerate(_ABBREV):
        protected = re.sub(re.escape(ab), f"__AB{i}__", protected, flags=re.I)
    # protect decimals and initials
    protected = re.sub(r"(\d)\.(\d)", r"\1__DOT__\2", protected)
    parts = re.split(r"(?<=[。！？])\s*|(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff\"'(\[])", protected)
    out = []
    for part in parts:
        s = part.strip()
        for i, ab in enumerate(_ABBREV):
            s = s.replace(f"__AB{i}__", ab)
        s = s.replace("__DOT__", ".")
        if s:
            out.append(s)
    return out


_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]")
_NUM_RE = re.compile(r"(?<![A-Za-z0-9_])[-+\u2212]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%?(?![A-Za-z0-9_])")
_UNIT_OK = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ%\u00b0\u2030/μµ")


def has_cjk(text: str) -> bool:
    return bool(_CJK_RE.search(str(text or "")))


def extract_numeric_tokens(text: str) -> list[str]:
    """Extract numeric surface forms for evidence checks (incl. signed/percent)."""
    s = str(text or "")
    # strip citation/figure markers so 'Fig. 3' still yields 3 but '(2024)' yields 2024
    return [m.group(0).replace("\u2212", "-").replace("+", "") for m in _NUM_RE.finditer(s)]


def canonical_number(token: str) -> dict:
    raw = token.strip().replace("\u2212", "-").replace("+", "")
    pct = raw.endswith("%")
    core = raw.rstrip("%").replace(",", "")
    try:
        val = float(core)
    except ValueError:
        return {"raw": token, "canonical": raw, "value": None, "percent": pct}
    if val == int(val):
        canon = str(int(val))
    else:
        canon = ("%.10f" % val).rstrip("0").rstrip(".")
    return {"raw": token, "canonical": canon + ("%" if pct else ""), "value": val, "percent": pct}


def _number_present(canon: str, value, pct: bool, source: str) -> str:
    """Return 'exact', 'converted' (percent<->ratio), or 'missing'."""
    src_tokens = extract_numeric_tokens(source)
    src_canon = [canonical_number(t) for t in src_tokens]
    for sc in src_canon:
        if sc["canonical"] == canon and sc["percent"] == pct:
            return "exact"
    if value is not None:
        for sc in src_canon:
            if sc["value"] is None:
                continue
            if pct and not sc["percent"] and abs(sc["value"] - value / 100.0) <= 1e-6:
                return "converted"
            if (not pct) and sc["percent"] and abs(sc["value"] / 100.0 - value) <= 1e-6:
                return "converted"
    return "missing"


def check_numbers(slide_text: str, source_text: str, ignore_years: bool = False) -> dict:
    tokens = extract_numeric_tokens(slide_text)
    out = {"tokens": [], "exact": 0, "converted": 0, "missing": []}
    seen = set()
    for tok in tokens:
        c = canonical_number(tok)
        key = c["canonical"]
        if key in seen:
            continue
        seen.add(key)
        status = _number_present(c["canonical"], c["value"], c["percent"], source_text)
        if ignore_years and c["value"] is not None and not c["percent"] and c["value"] in range(1900, 2101) and status == "missing":
            status = "ignored_year"
        out["tokens"].append({"raw": tok, "canonical": key, "status": status})
        if status == "exact":
            out["exact"] += 1
        elif status == "converted":
            out["converted"] += 1
        elif status == "missing":
            out["missing"].append(key)
    return out


def clip(text: str, n: int = 240) -> str:
    s = normalize_ws(text)
    return s if len(s) <= n else s[: n - 1].rstrip() + "…"


def parse_bool(v, default=False) -> bool:
    if isinstance(v, bool):
        return v
    if v is None:
        return default
    return str(v).strip().lower() in ("1", "true", "yes", "y", "on")
