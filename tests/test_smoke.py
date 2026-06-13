"""End-to-end smoke test for the solidworks_mcp build123d engine.

Covers the full build123d code-CAD loop:
  generate_part (code -> part + PNG + metrics) -> render_views -> run_drc ->
  export STEP + STL -> files exist -> metrics correct.

Plus the sandbox security gate (forbidden imports/builtins are rejected).

These tests need build123d/OCP installed. If they cannot import, that is the
honest signal that the heavy CAD stack is not present in this environment.
"""

from __future__ import annotations

from pathlib import Path

import pytest

# Skip the whole module cleanly if the CAD stack is unavailable, so a missing
# heavy dependency reads as "skipped (not installed)" rather than a hard error.
build123d = pytest.importorskip("build123d", reason="build123d/OCP not installed")

from solidworks_mcp import tools  # noqa: E402
from solidworks_mcp.sandbox import SandboxViolation, validate  # noqa: E402

# A small parametric part: a 40x30x10 box with a single through hole.
DEMO_CODE = """
with BuildPart() as p:
    Box(40, 30, 10)
    with Locations((0, 0)):
        Hole(radius=4)
result = p.part
"""

PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def test_generate_part_returns_metrics_and_png():
    r = tools.generate_part(DEMO_CODE)

    assert r.part_id.startswith("part_")
    assert r.png.startswith(PNG_MAGIC), "preview must be a real PNG"

    size = r.metrics["size"]
    assert size["x"] == pytest.approx(40.0, abs=1e-6)
    assert size["y"] == pytest.approx(30.0, abs=1e-6)
    assert size["z"] == pytest.approx(10.0, abs=1e-6)

    # Box volume minus the through-hole cylinder (r=4, h=10).
    import math

    expected = 40 * 30 * 10 - math.pi * 4**2 * 10
    assert r.metrics["volume"] == pytest.approx(expected, rel=1e-3)
    assert r.warnings == []


def test_render_views_png():
    r = tools.generate_part(DEMO_CODE)
    png = tools.render_part_views(r.part_id)
    assert png.startswith(PNG_MAGIC)


def test_run_drc_passes_for_solid():
    r = tools.generate_part(DEMO_CODE)
    report = tools.run_drc(r.part_id, min_wall=1.0, max_bbox=1000.0)
    assert report["passed"] is True
    assert {c["name"] for c in report["checks"]} == {
        "positive_volume",
        "within_max_bbox",
        "min_dimension",
    }


def test_export_step_and_stl(tmp_path: Path):
    r = tools.generate_part(DEMO_CODE)

    step = tmp_path / "demo.step"
    stl = tmp_path / "demo.stl"
    tools.export_model(r.part_id, "step", str(step))
    tools.export_model(r.part_id, "stl", str(stl))

    assert step.exists() and step.stat().st_size > 0
    assert stl.exists() and stl.stat().st_size > 0


def test_batch_generate_isolates_failures():
    bad = "result = Box(1, 1, 1"  # syntax error
    results = tools.batch_generate([DEMO_CODE, bad])
    assert results[0].ok is True
    assert results[1].ok is False
    assert results[1].error  # an actionable message


# --- sandbox gate (does not require geometry to run) -----------------------


@pytest.mark.parametrize(
    "snippet",
    [
        "import os",
        "import subprocess",
        "from os import system",
        "open('/etc/passwd')",
        "eval('1+1')",
        "exec('x=1')",
        "().__class__.__bases__",  # dunder escape
    ],
)
def test_sandbox_rejects_dangerous_code(snippet):
    with pytest.raises(SandboxViolation):
        validate(snippet)


def test_sandbox_allows_build123d_and_math():
    # Must not raise.
    validate("import math\nfrom build123d import Box\nresult = Box(1, 1, 1)")
