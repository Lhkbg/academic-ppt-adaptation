from __future__ import annotations

import shutil
import sys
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

# Workspace-local scratch area. pytest's built-in tmp_path relies on the OS temp directory,
# which may be read-only under sandboxed execution; these fixtures use a writable folder
# next to the tests instead. Both fixture names shadow pytest's built-ins deliberately.
WORK_BASE = ROOT / ".test_work"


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
