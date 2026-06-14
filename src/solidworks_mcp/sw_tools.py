"""SolidWorks interop: thin FastMCP wrappers over solidworks_bridge.

SolidWorks automation is the primary purpose of solidworks-mcp, so this module's
``sw_*`` tools register by default whenever the environment can host them. It
mirrors the split used for the build123d engine: server.py / sw_tools.py is the
thin ``@mcp.tool`` adapter, solidworks_bridge.py holds the COM logic and stays
importable + unit-testable without FastMCP and without SolidWorks.

Registration policy (two-layer, on purpose):
  * FAIL-SOFT at registration. ``register_solidworks_tools`` registers the tools
    whenever pywin32 imports. It is a no-op (returns False) if pywin32 is missing
    (e.g. non-Windows) or if the operator opts out with ``SOLIDWORKS_MCP_DISABLE=1``.
    Either way the server still starts a healthy session with the build123d tools
    -- we never crash the server because pywin32/SolidWorks is absent.
  * FAIL-LOUD inside the tools. Once registered, a real call with no running
    SolidWorks raises SolidWorksNotAvailable / SolidWorksError with context
    (handled by the bridge), surfaced by FastMCP as a normal tool error rather
    than a silent fallback. Registering a tool does NOT start SolidWorks; the
    desktop app is only touched on an actual sw_* call (sw_connect first).

Why opt-OUT rather than opt-IN: SolidWorks is the point of this server, so the
tools should be present out of the box wherever pywin32 exists. ``SOLIDWORKS_MCP_DISABLE=1``
remains for the rare case an operator wants the build123d-only surface.

The tools are prefixed ``sw_`` to keep SolidWorks interop visually separate from
the build123d engine and to avoid name clashes (e.g. export_step exists on both
sides). Units at this boundary are millimetres (the bridge converts to/from
SolidWorks' native metres).
"""

from __future__ import annotations

import logging
import os

log = logging.getLogger(__name__)


def register_solidworks_tools(mcp) -> bool:
    """Register the ``sw_*`` tools on ``mcp`` when the environment can host them.

    Registers by default. Returns True if the tools were registered, False
    otherwise -- either the operator opted out with ``SOLIDWORKS_MCP_DISABLE=1``,
    or pywin32 is not importable (e.g. non-Windows). Fail-soft by design at this
    layer -- see module docstring. Call this once from server.py; it self-gates,
    so the caller does not repeat the check.
    """
    if os.getenv("SOLIDWORKS_MCP_DISABLE") == "1":
        log.info("SolidWorks tools disabled via SOLIDWORKS_MCP_DISABLE=1.")
        return False

    try:
        import win32com.client  # noqa: F401 - presence probe for pywin32
    except ImportError:
        log.info(
            "pywin32 not installed; SolidWorks sw_* tools skipped (build123d tools "
            "remain available). On Windows, install with: pip install -e '.[solidworks]'."
        )
        return False

    from . import solidworks_bridge as sw

    @mcp.tool
    def sw_connect(launch_if_needed: bool = False) -> str:
        """Connect to SolidWorks over COM and return its revision string.

        Attaches to an already-running SolidWorks first. If none is running and
        ``launch_if_needed`` is True, starts one (may take up to a minute). Call
        this once before the other sw_* tools. Requires Windows + a licensed,
        running SolidWorks (this bridge is not headless).
        """
        return sw.connect(launch_if_needed=launch_if_needed)

    @mcp.tool
    def sw_open(filepath: str) -> str:
        """Open a native .sldprt / .sldasm / .slddrw and return its title.

        ``filepath`` is an absolute path. Opens silently (no SolidWorks dialogs)
        and fails loud if the file is missing or SolidWorks reports an error.
        """
        return sw.open_document(filepath)

    @mcp.tool
    def sw_save(filepath: str | None = None) -> str:
        """Save the active document; return the path written.

        ``filepath`` None saves in place (the document must already have a path).
        A path triggers Save As (by extension). Fails loud on a non-zero
        SolidWorks error code.
        """
        return sw.save(filepath)

    @mcp.tool
    def sw_close(save_first: bool = False) -> str:
        """Close the active document and return its title.

        If ``save_first`` is True, saves in place before closing.
        """
        return sw.close_document(save_first=save_first)

    @mcp.tool
    def sw_export_step(output_path: str) -> str:
        """Export the active SolidWorks model to STEP; return the file path.

        The bridge for build123d <-> SolidWorks interop. Forces a .step extension
        if missing, clears any selection first (so the whole model is exported,
        not a stray selected face), and verifies the file was created.
        """
        return sw.export_step(output_path)

    @mcp.tool
    def sw_rebuild(force: bool = False) -> bool:
        """Rebuild the active model after editing dimensions/equations.

        ``force`` False uses EditRebuild3 (rebuild what changed; faster); True
        uses ForceRebuild3 (rebuild the whole top-level tree). Returns True;
        fails loud if SolidWorks reports a rebuild error.
        """
        return sw.rebuild(force=force)

    @mcp.tool
    def sw_get_dimension(name: str) -> float:
        """Read a named driving dimension in millimetres.

        ``name`` is a full SolidWorks dimension name, e.g. 'D1@Sketch1' or
        'Length@Boss-Extrude1'. SolidWorks stores metres; this returns mm. Fails
        loud if no dimension by that name exists.
        """
        return sw.get_dimension(name)

    @mcp.tool
    def sw_set_dimension(name: str, value_mm: float, do_rebuild: bool = True) -> float:
        """Set a named dimension (input in millimetres); return the value after write.

        ``name`` is a full dimension name (e.g. 'D1@Sketch1'). ``value_mm`` is
        converted to metres and written; ``do_rebuild`` True rebuilds so geometry
        updates. Returns the resulting value in mm.
        """
        return sw.set_dimension(name, value_mm, do_rebuild=do_rebuild)

    @mcp.tool
    def sw_list_configurations() -> list[str]:
        """List the configuration names of the active document."""
        return sw.list_configurations()

    @mcp.tool
    def sw_activate_configuration(name: str) -> str:
        """Activate a configuration by name; return the name.

        Fails loud (listing the available names) if no such configuration exists.
        """
        return sw.activate_configuration(name)

    @mcp.tool
    def sw_run_macro(
        macro_path: str, module_name: str = "Module1", procedure_name: str = "main"
    ) -> int:
        """Run a prebuilt SolidWorks VBA macro (.swp/.swb/.dll) via RunMacro2.

        An escape hatch for operations easier to drive with an existing macro than
        with raw COM. Runs the user-supplied file as-is (it does not generate
        macros). Fails loud if the file is missing or the macro returns an error.
        """
        return sw.run_macro(macro_path, module_name, procedure_name)

    # Full SolidWorks API coverage: the Tier-0 generic core + Tier-1 ergonomic
    # wrappers + Tier-2 VBA. Registered here (not separately) so they inherit the
    # same gating this function already applied (opt-out flag + pywin32 present),
    # and so the bridge module is imported exactly once and shared. Additive: the
    # 11 tools above are untouched.
    from .sw_advanced_tools import register_advanced_solidworks_tools

    n_advanced = register_advanced_solidworks_tools(mcp, sw)

    log.info("SolidWorks tools registered (11 base + %d advanced sw_* tools).", n_advanced)
    return True
