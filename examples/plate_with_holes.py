"""Demo part: a parametric mounting plate with a grid of holes.

This is the kind of build123d code the LLM sends to generate_part: it builds a
solid and binds it to ``result``. Run standalone to sanity-check build123d
outside the MCP server:

    python examples/plate_with_holes.py        # exports STEP + STL next to this file

The same source (the part between the BuildPart block and `result = ...`) can be
pasted into the generate_part tool.
"""

from build123d import *  # noqa: F403 - build123d's public API is meant to be star-imported

# --- Parameters (edit these; everything below is derived) -------------------
LENGTH = 80.0      # mm, plate X
WIDTH = 60.0       # mm, plate Y
THICKNESS = 6.0    # mm, plate Z
HOLE_DIAMETER = 6.5  # mm, clearance for M6
MARGIN = 12.0      # mm, hole-center inset from each edge
FILLET_RADIUS = 5.0  # mm, rounded plate corners

# --- Model ------------------------------------------------------------------
with BuildPart() as plate:  # noqa: F405
    with BuildSketch() as outline:  # noqa: F405
        RectangleRounded(LENGTH, WIDTH, FILLET_RADIUS)  # noqa: F405
    extrude(amount=THICKNESS)  # noqa: F405

    # Four corner holes inset by MARGIN, drilled fully through the top face.
    hole_x = LENGTH / 2 - MARGIN
    hole_y = WIDTH / 2 - MARGIN
    with Locations(  # noqa: F405
        (hole_x, hole_y), (-hole_x, hole_y), (hole_x, -hole_y), (-hole_x, -hole_y)
    ):
        Hole(radius=HOLE_DIAMETER / 2)  # noqa: F405

# The MCP sandbox expects the finished solid in a variable named ``result``.
result = plate.part


if __name__ == "__main__":
    from pathlib import Path

    here = Path(__file__).parent
    export_step(result, str(here / "plate_with_holes.step"))  # noqa: F405
    export_stl(result, str(here / "plate_with_holes.stl"))  # noqa: F405
    bb = result.bounding_box()
    print(f"volume = {result.volume:.1f} mm^3")
    print(f"size   = {bb.size.X:.1f} x {bb.size.Y:.1f} x {bb.size.Z:.1f} mm")
    print("exported plate_with_holes.step / .stl")
