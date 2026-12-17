from __future__ import annotations

import os
import shutil
import sys
import tempfile
import uuid
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
FIXTURES = ROOT / "tests" / "fixtures"
for p in (str(SCRIPTS), str(FIXTURES)):
    if p not in sys.path:
        sys.path.insert(0, p)

import make_fixture  # noqa: E402

# Scratch area for fixtures. Prefer the OS temp directory; pytest's built-in tmp_path depends
# on it too, but under restricted sandboxes it can be read-only, in which case fall back to a
# writable folder next to the tests. Both fixture names shadow pytest's built-ins deliberately.
def _pick_work_base() -> Path:
    override = os.environ.get("ACADEMIC_PPT_TEST_WORK")
    if override:
        return Path(override)
    candidate = Path(tempfile.gettempdir()) / "academic-ppt-adaptation-tests"
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        probe = candidate / f".probe_{uuid.uuid4().hex[:6]}"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return candidate
    except OSError:
        return ROOT / ".test_work"


WORK_BASE = _pick_work_base()


def _new_work_dir(prefix: str) -> Path:
    WORK_BASE.mkdir(parents=True, exist_ok=True)
    d = WORK_BASE / f"{prefix}_{uuid.uuid4().hex[:10]}"
    d.mkdir(parents=True, exist_ok=True)
    return d


@pytest.fixture
def tmp_path():
    d = _new_work_dir("test")
    yield d
    shutil.rmtree(d, ignore_errors=True)


@pytest.fixture(scope="session")
def tmp_path_factory():
    class _Factory:
        def mktemp(self, prefix: str = "tmp"):
            return _new_work_dir(prefix)

    return _Factory()


@pytest.fixture(scope="session")
def fixture_paths(tmp_path_factory):
    """Synthetic paper + template, generated once per test session."""
    out = tmp_path_factory.mktemp("fixture")
    paper = Path(make_fixture.make_paper(out / "paper.pdf"))
    template = Path(make_fixture.make_template(out / "template.pptx"))
    return {"paper": paper, "template": template, "dir": out}


@pytest.fixture(scope="session")
def pipeline_output(tmp_path_factory, fixture_paths):
    """Full deterministic pipeline with export disabled (honest not_verified report)."""
    from run import main as run_main

    out = tmp_path_factory.mktemp("pipeline")
    rc = run_main([
        "--paper", str(fixture_paths["paper"]),
        "--template", str(fixture_paths["template"]),
        "--output", str(out),
        "--mode", "autonomous",
        "--duration", "8",
        "--render-backend", "none",
        "--dpi", "96",
    ])
    assert rc == 0, f"run.py exited with {rc}"
    return out
