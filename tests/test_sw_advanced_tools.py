"""Smoke tests for the Tier-1/2 SolidWorks wrapper tools and their registration.

Like ``test_sw_core``, these run with NO real SolidWorks (COM is STA / not
headless). They verify two things that do not need a live SW:

  1. Registration: the advanced tools attach to a FastMCP server, the count is
     what we claim, the names are unique, and the pre-existing tools survive
     (additive contract).
  2. Wrapper wiring: a representative wrapper resolves the right COM object and
     calls the right API method with millimetre->metre / degree->radian
     conversion applied — checked against a fake document/SketchManager.

Actually building a part/drawing is LIVE acceptance (see docs/SW_API.md).
"""

from __future__ import annotations

import asyncio

import pytest

from solidworks_mcp import sw_core as core


class _Recorder:
    """Records the COM method calls a wrapper makes, returning fakes on demand."""

    def __init__(self):
        self.calls = []

    def __getattr__(self, name):
        def method(*args):
            self.calls.append((name, args))
            # Return a COM-like object so wrappers that register a result succeed.
            from tests.test_sw_core import FakeCom

            return FakeCom(name)

        return method


@pytest.fixture(autouse=True)
def _clean_registry():
    core.clear_handles()
    yield
    core.clear_handles()


# --- registration -----------------------------------------------------------


def test_advanced_tools_register_count_and_uniqueness():
    """register_advanced_solidworks_tools adds exactly N uniquely-named tools."""
    from fastmcp import FastMCP

    from solidworks_mcp import solidworks_bridge
    from solidworks_mcp.sw_advanced_tools import register_advanced_solidworks_tools

    mcp = FastMCP("test")
    n = register_advanced_solidworks_tools(mcp, solidworks_bridge)
    assert n == 40

    names = sorted(t.name for t in asyncio.run(mcp.list_tools()))
    assert len(names) == n
    assert len(names) == len(set(names)), "duplicate advanced tool names"
    # A spot-check across the three tiers.
    for expected in ("sw_call", "sw_enum", "sw_capture", "sw_sketch_line",
                     "sw_extrude", "sw_new_drawing", "sw_select_by_id", "sw_run_vba"):
        assert expected in names


def test_full_server_is_additive_and_totals_57():
    """The whole server still exposes the 6 build123d tools + 11 base + 40 advanced."""
    from solidworks_mcp.server import mcp

    names = sorted(t.name for t in asyncio.run(mcp.list_tools()))
    assert len(names) == len(set(names))
    build123d_tools = {"generate_part", "render_views", "export_model", "run_drc",
                       "batch_generate", "list_catalog"}
    assert build123d_tools.issubset(set(names)), "build123d tools must survive (additive)"
    base_sw = {"sw_connect", "sw_open", "sw_save", "sw_close", "sw_export_step",
               "sw_rebuild", "sw_get_dimension", "sw_set_dimension",
               "sw_list_configurations", "sw_activate_configuration", "sw_run_macro"}
    assert base_sw.issubset(set(names)), "original 11 sw_* tools must survive"
    assert len(names) == 57


# --- wrapper wiring (mm->m conversion, right method, right COM object) -------


def _register_only_advanced(monkeypatch):
    """Register advanced tools on a fresh server and return {name: fn} for calling.

    FastMCP wraps the python callables; we reach the underlying function via the
    Tool object's ``fn`` so we can invoke a wrapper directly in-process.
    """
    from fastmcp import FastMCP

    from solidworks_mcp import solidworks_bridge
    from solidworks_mcp.sw_advanced_tools import register_advanced_solidworks_tools

    mcp = FastMCP("test")
    register_advanced_solidworks_tools(mcp, solidworks_bridge)
    tools = asyncio.run(mcp.list_tools())
    return {t.name: t.fn for t in tools}


def test_sketch_line_converts_mm_to_metres_and_calls_createline(monkeypatch):
    from solidworks_mcp import solidworks_bridge

    rec = _Recorder()

    class FakeDoc:
        SketchManager = rec

    monkeypatch.setattr(solidworks_bridge, "_active_doc", lambda: FakeDoc())

    fns = _register_only_advanced(monkeypatch)
    out = fns["sw_sketch_line"](0.0, 0.0, 100.0, 50.0)
    assert out["ok"] is True

    # CreateLine called once, with mm converted to metres (100mm -> 0.1m).
    name, args = rec.calls[-1]
    assert name == "CreateLine"
    assert args == pytest.approx((0.0, 0.0, 0.0, 0.1, 0.05, 0.0))


def test_clear_selection_calls_clearselection2(monkeypatch):
    from solidworks_mcp import solidworks_bridge

    rec = _Recorder()
    monkeypatch.setattr(solidworks_bridge, "_active_doc", lambda: rec)

    fns = _register_only_advanced(monkeypatch)
    out = fns["sw_clear_selection"]()
    assert out == {"ok": True, "cleared": True}
    assert rec.calls[-1][0] == "ClearSelection2"
    assert rec.calls[-1][1] == (True,)


def test_select_by_id_passes_type_and_mm_coords(monkeypatch):
    from solidworks_mcp import solidworks_bridge

    class FakeExt:
        def __init__(self):
            self.calls = []

        def SelectByID2(self, name, typ, x, y, z, append, mark, callout, opt):
            self.calls.append((name, typ, x, y, z, append, mark))
            return True

    ext = FakeExt()

    class FakeDoc:
        Extension = ext

    monkeypatch.setattr(solidworks_bridge, "_active_doc", lambda: FakeDoc())

    fns = _register_only_advanced(monkeypatch)
    out = fns["sw_select_by_id"]("Front Plane", "PLANE", x=10.0, append=True, mark=1)
    assert out["selected"] is True
    name, typ, x, y, z, append, mark = ext.calls[-1]
    assert (name, typ) == ("Front Plane", "PLANE")
    assert x == pytest.approx(0.01)  # 10 mm -> 0.01 m
    assert append is True and mark == 1


def test_enum_tool_resolves_value(monkeypatch):
    import types as _types

    from solidworks_mcp import solidworks_bridge

    monkeypatch.setattr(solidworks_bridge, "_load_com", lambda: None)
    monkeypatch.setattr(solidworks_bridge, "_win32com",
                        _types.SimpleNamespace(constants=_types.SimpleNamespace()), raising=False)

    fns = _register_only_advanced(monkeypatch)
    out = fns["sw_enum"]("swDocDRAWING")
    assert out == {"ok": True, "name": "swDocDRAWING", "value": 3}
