"""Render a build123d part to PNG previews for visual LLM feedback.

The brainstorm's central insight: an LLM authoring geometry is *blind* without a
picture, so every build returns a PNG. We render line previews via HLR (hidden
line removal) using build123d's public ``Compound.project_to_viewport`` -- the
same projection build123d's own SVG exporter uses. This avoids depending on
private tessellation internals and works fully headless (matplotlib 'Agg'), so
it runs on a server/CI with no display.

We draw visible edges solid and hidden edges dashed, one matplotlib axis per
view. ``render_isometric`` returns a single iso view; ``render_views`` returns a
2x2 grid: iso + front + top + right.
"""

from __future__ import annotations

import io

import matplotlib

# Select the non-interactive Agg backend BEFORE importing pyplot so rendering
# never needs a display server. Must precede the pyplot import.
matplotlib.use("Agg")

import matplotlib.pyplot as plt  # noqa: E402  (intentionally after backend select)
from build123d import Compound  # noqa: E402
from matplotlib.collections import LineCollection  # noqa: E402

# Viewport origin direction for each named view (camera looks from this point
# toward the origin). Distances are normalized by project_to_viewport, so only
# direction matters.
_VIEW_DIRECTIONS: dict[str, tuple[float, float, float]] = {
    "iso": (1, -1, 1),
    "front": (0, -1, 0),  # looking along +Y -> XZ plane
    "top": (0, 0, 1),     # looking down -Z -> XY plane
    "right": (1, 0, 0),   # looking along -X -> YZ plane
}


def _edges_to_segments(edges, axis_a: int, axis_b: int) -> list[list[tuple[float, float]]]:
    """Flatten projected 3D edges to 2D polylines on a chosen coordinate pair.

    project_to_viewport returns edges already projected onto the viewing plane,
    but their vertices keep 3D coordinates. We pick the two in-plane axes for the
    given view to get screen-space 2D segments.
    """
    segments: list[list[tuple[float, float]]] = []
    for edge in edges:
        # Sample each edge into a short polyline so arcs/circles render smoothly.
        pts = [tuple(edge @ t) for t in _linspace(0.0, 1.0, 24)]
        segments.append([(p[axis_a], p[axis_b]) for p in pts])
    return segments


def _linspace(start: float, stop: float, num: int) -> list[float]:
    if num < 2:
        return [start]
    step = (stop - start) / (num - 1)
    return [start + i * step for i in range(num)]


def _draw_view(ax, part, view: str) -> None:
    """Draw one named HLR view of ``part`` onto matplotlib axis ``ax``."""
    # project_to_viewport lives on Compound; wrap any part in one.
    compound = part if isinstance(part, Compound) else Compound(children=[part])
    origin = _VIEW_DIRECTIONS[view]
    visible, hidden = compound.project_to_viewport(origin)

    # Choose which world axes map to screen X/Y for each view so the drawing is
    # oriented the way an engineer expects.
    axis_pair = {
        "iso": (0, 2),    # rough X/Z read-out; iso is a 3D-ish glance, not metric
        "front": (0, 2),  # X horizontal, Z vertical
        "top": (0, 1),    # X horizontal, Y vertical
        "right": (1, 2),  # Y horizontal, Z vertical
    }[view]

    vis_segs = _edges_to_segments(visible, *axis_pair)
    hid_segs = _edges_to_segments(hidden, *axis_pair)

    if vis_segs:
        ax.add_collection(LineCollection(vis_segs, colors="black", linewidths=1.0))
    if hid_segs:
        ax.add_collection(
            LineCollection(hid_segs, colors="0.6", linewidths=0.6, linestyles="dashed")
        )

    ax.set_title(view, fontsize=9)
    ax.set_aspect("equal", adjustable="datalim")
    ax.autoscale_view()
    ax.axis("off")


def _figure_to_png(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    plt.close(fig)  # release the figure; we are headless and long-lived
    return buf.getvalue()


def render_isometric(part) -> bytes:
    """Return a single isometric PNG preview of ``part`` as bytes."""
    fig, ax = plt.subplots(figsize=(4, 4))
    _draw_view(ax, part, "iso")
    return _figure_to_png(fig)


def render_views(part) -> bytes:
    """Return a 2x2 PNG (iso + front + top + right) of ``part`` as bytes."""
    fig, axes = plt.subplots(2, 2, figsize=(8, 8))
    for ax, view in zip(axes.flat, ("iso", "front", "top", "right")):
        _draw_view(ax, part, view)
    fig.tight_layout()
    return _figure_to_png(fig)
