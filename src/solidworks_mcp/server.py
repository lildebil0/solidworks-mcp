"""FastMCP server: exposes the solidworks_mcp tools over MCP (stdio).

Thin adapter. The SolidWorks ``sw_*`` tools (the primary surface) live in
sw_tools.py / solidworks_bridge.py and are registered below. The secondary
build123d code-CAD tools are declared here; their geometry logic is in tools.py,
and here we only convert PNG bytes to MCP image content and bundle image +
metrics into a single response.

Why ToolResult for generate_part / render_views: a model authoring geometry needs
visual feedback -- it must SEE the part. We return the PNG as image content AND
the metrics as structured content in one result, which FastMCP's ToolResult
supports directly (confirmed against current FastMCP docs).

Run:  python -m solidworks_mcp.server     (stdio transport, for MCP clients)
"""

from __future__ import annotations

from fastmcp import FastMCP
from fastmcp.tools.tool import ToolResult
from fastmcp.utilities.types import Image

from . import tools
from .sw_tools import register_solidworks_tools

mcp = FastMCP("solidworks-mcp")


def _image_content(png: bytes):
    """Convert raw PNG bytes to an MCP image content block."""
    return Image(data=png, format="png").to_image_content()


@mcp.tool
def generate_part(code: str) -> ToolResult:
    """Execute build123d Python code and return a PNG preview plus metrics.

    The core tool. ``code`` must build a part and bind the final solid to a
    variable named ``result``. Only build123d / bd_warehouse / math-family
    imports are permitted (AST sandbox); os/sys/subprocess/eval/open are blocked.

    Returns an isometric PNG (so you can SEE the geometry) and structured metrics:
    bounding box, overall size (x/y/z), volume, and center of mass. Inspect the
    image and numbers, then iterate. Use the returned part_id with render_views,
    run_drc, and export_model.

    Example code:
        with BuildPart() as p:
            Box(40, 30, 10)
            with Locations((0, 0)):
                Hole(radius=3)
        result = p.part
    """
    r = tools.generate_part(code)
    return ToolResult(
        content=[_image_content(r.png)],
        structured_content={
            "part_id": r.part_id,
            "metrics": r.metrics,
            "warnings": r.warnings,
        },
    )


@mcp.tool
def render_views(part_id: str) -> ToolResult:
    """Render four views (isometric, front, top, right) of a stored part as one PNG.

    Use after generate_part to see orthographic views for shape verification.
    """
    png = tools.render_part_views(part_id)
    return ToolResult(
        content=[_image_content(png)],
        structured_content={"part_id": part_id, "views": ["iso", "front", "top", "right"]},
    )


@mcp.tool
def export_model(part_id: str, format: str, path: str) -> dict:
    """Export a stored part to a file. ``format`` is 'step' or 'stl'.

    STEP carries exact B-rep geometry (use for CAD interop / SolidWorks). STL is
    a mesh (use for 3D printing). ``path`` is an absolute filesystem path.
    """
    return tools.export_model(part_id, format, path)


@mcp.tool
def run_drc(part_id: str, min_wall: float = 1.0, max_bbox: float = 1000.0) -> dict:
    """Run a minimal design-rule / DFM check on a stored part.

    Checks: volume > 0, largest dimension <= max_bbox, smallest dimension >=
    min_wall (a coarse min-thickness proxy). Returns pass/fail per check. This is
    an MVP subset; richer DFM (true wall thickness, overhangs, clearances) is TODO.
    """
    return tools.run_drc(part_id, min_wall=min_wall, max_bbox=max_bbox)


@mcp.tool
def batch_generate(specs: list[str]) -> dict:
    """Generate many parts in one call: a list of build123d code strings.

    Each string follows the same contract as generate_part (bind to ``result``).
    Returns one row per spec with part_id + metrics on success, or an error
    message on failure (a bad spec does not abort the batch). PNGs are omitted;
    call render_views on a returned part_id to inspect one.
    """
    items = tools.batch_generate(specs)
    return {
        "count": len(items),
        "results": [
            {
                "index": it.index,
                "ok": it.ok,
                "part_id": it.part_id,
                "metrics": it.metrics,
                "error": it.error,
            }
            for it in items
        ],
    }


@mcp.tool
def list_catalog(query: str = "") -> dict:
    """Search the standard-parts catalog (bd_warehouse). STUB in the MVP.

    Returns an explicit stub: bd_warehouse is not wired yet. Import bd_warehouse
    inside generate_part code to use standard parts in the meantime.
    """
    return tools.list_catalog(query)


# SolidWorks interop -- the primary surface. Registers the sw_* tools whenever
# pywin32 is importable (set SOLIDWORKS_MCP_DISABLE=1 to opt out). On a machine
# without pywin32/Windows it is a no-op, so the build123d core still starts. See
# sw_tools.py for the fail-soft (registration) / fail-loud (call) split.
register_solidworks_tools(mcp)


def main() -> None:
    """Console-script / module entry point. Runs stdio transport."""
    mcp.run()


if __name__ == "__main__":
    main()
