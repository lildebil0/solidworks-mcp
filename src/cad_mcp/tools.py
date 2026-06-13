"""Tool implementations: build/execute, metrics, DRC, export, batch.

Kept free of FastMCP so it stays unit-testable without a server. server.py is a
thin adapter that wraps these and converts PNG bytes into MCP image content.

A part lives in an in-process registry keyed by a short id (``part_1``, ...).
The id lets follow-up tools (render_views, export_model, run_drc) act on a part
produced earlier by generate_part without re-sending its source. The registry is
deliberately a plain dict: single-process stdio server, no persistence needed for
the MVP. Restarting the server clears it -- a documented, acceptable limitation.
"""

from __future__ import annotations

import itertools
from dataclasses import dataclass, field

from . import render
from .sandbox import execute

# ---------------------------------------------------------------------------
# Part registry
# ---------------------------------------------------------------------------

_parts: dict[str, object] = {}
_id_counter = itertools.count(1)


def _store(part: object) -> str:
    part_id = f"part_{next(_id_counter)}"
    _parts[part_id] = part
    return part_id


def _get(part_id: str) -> object:
    if part_id not in _parts:
        raise KeyError(
            f"Unknown part_id '{part_id}'. Known ids: {sorted(_parts) or 'none'}. "
            "Call generate_part first (ids reset when the server restarts)."
        )
    return _parts[part_id]


# ---------------------------------------------------------------------------
# Metrics
# ---------------------------------------------------------------------------


def compute_metrics(part: object) -> dict:
    """Bounding box, overall size, and volume for a build123d part.

    Uses only confirmed-public build123d API: ``part.bounding_box()`` (a BoundBox
    with .min/.max/.size Vectors) and ``part.volume`` (mm^3 in build123d's
    millimetre default unit). Center of mass is included when available; if a
    given build123d version lacks ``.center()`` we skip it rather than fail the
    whole metrics call.
    """
    bb = part.bounding_box()
    metrics = {
        "bounding_box": {
            "min": list(tuple(bb.min)),
            "max": list(tuple(bb.max)),
        },
        "size": {
            "x": bb.size.X,
            "y": bb.size.Y,
            "z": bb.size.Z,
        },
        "volume": part.volume,
    }
    # center of mass: nice-to-have, not worth failing metrics over if absent.
    try:
        com = part.center()
        metrics["center_of_mass"] = list(tuple(com))
    except Exception:  # noqa: BLE001 - optional metric; real errors still surface elsewhere
        pass
    return metrics


# ---------------------------------------------------------------------------
# Tools
# ---------------------------------------------------------------------------


@dataclass
class GenerateResult:
    """Outcome of generate_part: an id, metrics, a PNG, and warnings."""

    part_id: str
    metrics: dict
    png: bytes
    warnings: list[str] = field(default_factory=list)


def generate_part(code: str) -> GenerateResult:
    """Execute build123d ``code`` in the sandbox, store the part, render preview.

    The generated code must bind the final solid to ``result`` (see sandbox).
    Raises on sandbox violation, syntax error, geometry error, or empty result --
    fail loud so the LLM gets the real reason and can self-correct.
    """
    part = execute(code)
    if part is None:
        raise ValueError("Generated code bound `result` to None.")

    metrics = compute_metrics(part)
    warnings: list[str] = []
    if metrics["volume"] <= 0:
        warnings.append(
            "volume <= 0: the result has no solid body (a sketch or shell?). "
            "Export to STEP and boolean ops may be invalid."
        )

    png = render.render_isometric(part)
    part_id = _store(part)
    return GenerateResult(part_id=part_id, metrics=metrics, png=png, warnings=warnings)


def render_part_views(part_id: str) -> bytes:
    """Return a 2x2 PNG (iso + front + top + right) for a stored part."""
    return render.render_views(_get(part_id))


def export_model(part_id: str, fmt: str, path: str) -> dict:
    """Export a stored part to STEP or STL at ``path``. Returns a status dict.

    Import locally so build123d's exporters are resolved at call time and a
    missing dependency surfaces here with a clear message rather than at import.
    """
    part = _get(part_id)
    fmt_norm = fmt.lower()
    if fmt_norm == "step":
        from build123d import export_step

        export_step(part, path)
    elif fmt_norm == "stl":
        from build123d import export_stl

        export_stl(part, path)
    else:
        raise ValueError(f"Unsupported format '{fmt}'. Use 'step' or 'stl'.")

    return {"part_id": part_id, "format": fmt_norm, "path": path, "status": "written"}


def run_drc(part_id: str, min_wall: float = 1.0, max_bbox: float = 1000.0) -> dict:
    """Minimal DFM / design-rule check on a stored part.

    MVP scope (deliberately small, deterministic -- not an LLM judgement call):
      * volume > 0           -- the part is a real solid, not a shell/sketch.
      * bbox within max_bbox  -- catches runaway/units mistakes.
      * smallest bbox dimension >= min_wall -- a cheap, conservative proxy for a
        too-thin part. NOTE: this is NOT a true minimum-wall-thickness analysis
        (that needs medial-axis / ray sampling on the B-rep). See TODO below.

    Returns {"passed": bool, "checks": [{name, passed, value, limit, detail}]}.
    """
    part = _get(part_id)
    m = compute_metrics(part)
    size = m["size"]
    min_dim = min(size["x"], size["y"], size["z"])
    max_dim = max(size["x"], size["y"], size["z"])

    checks = [
        {
            "name": "positive_volume",
            "passed": m["volume"] > 0,
            "value": m["volume"],
            "limit": "> 0",
            "detail": "Part must be a closed solid (volume > 0).",
        },
        {
            "name": "within_max_bbox",
            "passed": max_dim <= max_bbox,
            "value": max_dim,
            "limit": f"<= {max_bbox}",
            "detail": "Largest bounding-box dimension; guards unit/scale errors.",
        },
        {
            "name": "min_dimension",
            "passed": min_dim >= min_wall,
            "value": min_dim,
            "limit": f">= {min_wall}",
            "detail": "Smallest bbox dimension as a coarse min-thickness proxy.",
        },
    ]
    # TODO(drc): true min wall thickness (medial axis / ray casting), printability
    # overhang angle, clearance/interference between solids in an assembly,
    # hole-diameter vs tooling. The brainstorm references cad-khana's analyzers as
    # the reference implementation to port here.
    return {"part_id": part_id, "passed": all(c["passed"] for c in checks), "checks": checks}


@dataclass
class BatchItem:
    """One result row from batch_generate."""

    index: int
    ok: bool
    part_id: str | None = None
    metrics: dict | None = None
    error: str | None = None


def batch_generate(specs: list[str]) -> list[BatchItem]:
    """Run generate_part for each code string in ``specs``.

    Per-item errors are captured so one bad spec does not abort the batch -- the
    caller gets a row marked ok=False with the message and keeps the good parts.
    PNGs are intentionally omitted from batch output (N images would flood the
    LLM context); call render_views on a returned part_id to inspect one.
    """
    results: list[BatchItem] = []
    for index, code in enumerate(specs):
        try:
            r = generate_part(code)
            results.append(
                BatchItem(index=index, ok=True, part_id=r.part_id, metrics=r.metrics)
            )
        except Exception as exc:  # noqa: BLE001 - batch isolates per-item failure by design
            results.append(BatchItem(index=index, ok=False, error=f"{type(exc).__name__}: {exc}"))
    return results


def list_catalog(query: str = "") -> dict:
    """Standard-parts catalog (bd_warehouse) -- STUB for the MVP.

    bd_warehouse (threads, fasteners, flanges, bearings, gears) is the planned
    source per the brainstorm, but it is an optional/heavy dependency that may
    not be installed. Rather than fake results, return an explicit stub so the
    LLM knows the capability is not wired yet.
    """
    # TODO(catalog): when bd_warehouse is a hard dependency, enumerate its part
    # generators (e.g. SpurGear, Flange, bearings) and filter by `query`.
    return {
        "status": "stub",
        "query": query,
        "items": [],
        "note": "bd_warehouse catalog not wired in the MVP. Install bd_warehouse "
        "and import it inside generate_part code to use standard parts.",
    }
