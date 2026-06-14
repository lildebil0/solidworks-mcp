"""Mock-COM smoke tests for the Tier-0 SolidWorks core (``sw_core``).

COM is STA and not headless: every LIVE SolidWorks call needs a running, licensed
SolidWorks on Windows. These tests therefore exercise the pure logic of the core
— the object-handle registry, argument marshaling (including nested handles),
reflective dispatch routing, property get/set, enum resolution, and error mapping
— against ``unittest.mock`` doubles, with NO real SolidWorks. They run on any OS.

What these tests deliberately do NOT cover (must be run by a human on a SolidWorks
machine): that a real part/assembly/drawing is actually created. The end-to-end
LIVE acceptance steps are in docs/SW_API.md and the project README.

A note on the COM-object check: ``sw_core`` decides "is this a COM object I should
register as a handle?" by the presence of a ``_oleobj_`` attribute (win32com sets
it on both late- and early-bound dispatch objects). Our fake COM objects expose a
``_oleobj_`` so the core treats them exactly as it would real ones; plain
scalars/lists/strings do not, so they are returned by value.
"""

from __future__ import annotations

import sys
import types

import pytest

from solidworks_mcp import sw_core as core
from solidworks_mcp.solidworks_bridge import SolidWorksError


class FakeCom:
    """A stand-in for a win32com dispatch object.

    Carries ``_oleobj_`` so ``sw_core._is_com_object`` recognises it as a COM
    object (and thus registers it as a handle). ``_username_`` feeds the handle's
    type label. Arbitrary methods/properties are attached by the tests.
    """

    def __init__(self, label: str = "IFake"):
        self._oleobj_ = object()  # marker the core keys off of
        self._username_ = label


@pytest.fixture(autouse=True)
def _clean_registry():
    """Each test starts and ends with an empty handle registry (isolation)."""
    core.clear_handles()
    yield
    core.clear_handles()


# --- registry: add / list / resolve / release -----------------------------


def test_register_returns_unique_ids_and_dedups_by_identity():
    a = FakeCom("IModelDoc2")
    b = FakeCom("IFeature")
    ha = core.register_object(a)
    hb = core.register_object(b)
    assert ha != hb
    # Re-registering the SAME object returns the SAME id (no duplicate handle).
    assert core.register_object(a) == ha
    handles = core.list_handles()
    assert set(handles) == {ha, hb}
    # The auto-detected kind prefixes come from the interface label.
    assert ha.startswith("doc:")
    assert hb.startswith("feat:")


def test_resolve_unknown_handle_fails_loud():
    with pytest.raises(SolidWorksError) as exc:
        core.resolve_handle("nope:1")
    assert "Unknown SolidWorks handle 'nope:1'" in str(exc.value)


def test_release_drops_handle_and_refuses_app():
    h = core.register_object(FakeCom())
    assert core.release_handle(h) is True
    assert h not in core.list_handles()
    # Releasing an unknown id fails loud.
    with pytest.raises(SolidWorksError):
        core.release_handle(h)
    # The root 'app' handle is protected.
    core._HANDLES["app"] = FakeCom("ISldWorks")
    with pytest.raises(SolidWorksError) as exc:
        core.release_handle("app")
    assert "Refusing to release the root 'app'" in str(exc.value)


def test_list_handles_labels_fall_back_to_type_name():
    class NoLabel:
        _oleobj_ = object()  # COM-like but no _username_

    h = core.register_object(NoLabel())
    assert core.list_handles()[h] == "NoLabel"


# --- argument marshaling ----------------------------------------------------


def test_marshal_resolves_bare_handle_id_to_com_object():
    obj = FakeCom()
    h = core.register_object(obj)
    assert core._marshal_arg(h) is obj  # the id string resolves to the live object


def test_marshal_resolves_explicit_handle_wrapper():
    obj = FakeCom()
    h = core.register_object(obj)
    assert core._marshal_arg({"$handle": h}) is obj


def test_marshal_passes_scalars_through_and_recurses_lists():
    obj = FakeCom()
    h = core.register_object(obj)
    # Scalars unchanged; a nested handle inside a list is resolved in place.
    assert core._marshal_args([1, 2.5, "plain", True, None]) == [1, 2.5, "plain", True, None]
    marshaled = core._marshal_args([[h, 7]])
    assert marshaled[0][0] is obj and marshaled[0][1] == 7


def test_marshal_args_rejects_non_list():
    with pytest.raises(SolidWorksError) as exc:
        core._marshal_args("not-a-list")
    assert "args must be a list" in str(exc.value)


# --- reflective dispatch: call ---------------------------------------------


def test_call_routes_to_method_and_passes_marshaled_args():
    received = {}

    def fake_method(a, b, c):
        received["args"] = (a, b, c)
        return 42

    obj = FakeCom()
    obj.DoThing = fake_method
    nested = FakeCom()
    hn = core.register_object(nested)
    h = core.register_object(obj)

    # Pass a scalar, a list, and a handle id — the handle must arrive as the object.
    res = core.call(h, "DoThing", [1, [2, 3], hn])
    assert res == {"ok": True, "value": 42, "type": "int"}
    assert received["args"][0] == 1
    assert received["args"][1] == [2, 3]
    assert received["args"][2] is nested  # handle id resolved to the live COM object


def test_call_registers_returned_com_object_as_new_handle():
    returned = FakeCom("IFeature")

    obj = FakeCom()
    obj.MakeFeature = lambda: returned
    h = core.register_object(obj)

    res = core.call(h, "MakeFeature")
    assert res["ok"] is True
    assert "handle" in res and res["handle"].startswith("feat:")
    # The new handle resolves back to the returned object.
    assert core.resolve_handle(res["handle"]) is returned


def test_call_jsonifies_tuple_returns_and_nests_handles():
    inner = FakeCom("IFace")

    obj = FakeCom()
    # COM frequently returns arrays as tuples; a COM object nested inside must be
    # turned into a {"$handle": id} so the result stays JSON-serializable.
    obj.GetStuff = lambda: (1, "x", inner)
    h = core.register_object(obj)

    res = core.call(h, "GetStuff")
    assert res["ok"] is True
    value = res["value"]
    assert value[0] == 1 and value[1] == "x"
    assert isinstance(value[2], dict) and "$handle" in value[2]
    assert core.resolve_handle(value[2]["$handle"]) is inner


def test_call_missing_method_fails_loud():
    h = core.register_object(FakeCom())
    with pytest.raises(SolidWorksError) as exc:
        core.call(h, "NoSuchMethod")
    assert "has no member 'NoSuchMethod'" in str(exc.value)


def test_call_on_property_fails_loud_with_hint():
    obj = FakeCom()
    obj.Visible = True  # a non-callable attribute == a property
    h = core.register_object(obj)
    with pytest.raises(SolidWorksError) as exc:
        core.call(h, "Visible")
    assert "is a property, not a method" in str(exc.value)


def test_call_wraps_com_exception_with_context():
    def boom():
        raise RuntimeError("COM said no")

    obj = FakeCom()
    obj.Explode = boom
    h = core.register_object(obj)
    with pytest.raises(SolidWorksError) as exc:
        core.call(h, "Explode")
    msg = str(exc.value)
    assert "Calling Explode" in msg and "COM said no" in msg


# --- property get / set -----------------------------------------------------


def test_get_prop_reads_value_and_registers_com_objects():
    sub = FakeCom("ISketchManager")

    obj = FakeCom()
    obj.Name = "Part1"
    obj.SketchManager = sub  # a COM-object property
    h = core.register_object(obj)

    assert core.get_prop(h, "Name") == {"ok": True, "value": "Part1", "type": "str"}
    res = core.get_prop(h, "SketchManager")
    assert res["handle"].startswith("sketch:")
    assert core.resolve_handle(res["handle"]) is sub


def test_get_prop_calls_zero_arg_getter():
    obj = FakeCom()
    obj.GetTitle = lambda: "T"  # win32com may expose a getter as a callable
    h = core.register_object(obj)
    assert core.get_prop(h, "GetTitle")["value"] == "T"


def test_get_prop_missing_fails_loud():
    h = core.register_object(FakeCom())
    with pytest.raises(SolidWorksError) as exc:
        core.get_prop(h, "Nope")
    assert "has no property 'Nope'" in str(exc.value)


def test_set_prop_writes_and_resolves_handle_value():
    target = FakeCom()
    obj = FakeCom()
    h = core.register_object(obj)
    ht = core.register_object(target)

    assert core.set_prop(h, "Scale", 2.0) == {"ok": True, "handle": h, "prop": "Scale"}
    assert obj.Scale == 2.0
    # A handle id as the value is resolved to the live object before assignment.
    core.set_prop(h, "Ref", ht)
    assert obj.Ref is target


# --- enum resolution --------------------------------------------------------


def test_resolve_enum_uses_curated_fallback(monkeypatch):
    # Force the "no makepy gencache" path: a constants object with no such name.
    fake_win32 = types.SimpleNamespace(constants=types.SimpleNamespace())
    monkeypatch.setattr(core._bridge, "_win32com", fake_win32, raising=False)
    monkeypatch.setattr(core._bridge, "_load_com", lambda: None)

    assert core.resolve_enum("swDocPART") == 1
    assert core.resolve_enum("swEndCondBlind") == 0
    assert core.resolve_enum("swEndCondMidPlane") == 7


def test_resolve_enum_prefers_live_constants(monkeypatch):
    # When makepy IS present, the generated constants win over the fallback.
    fake_constants = types.SimpleNamespace(swDocPART=999)
    fake_win32 = types.SimpleNamespace(constants=fake_constants)
    monkeypatch.setattr(core._bridge, "_win32com", fake_win32, raising=False)
    monkeypatch.setattr(core._bridge, "_load_com", lambda: None)
    assert core.resolve_enum("swDocPART") == 999  # not the fallback's 1


def test_resolve_enum_unknown_fails_loud(monkeypatch):
    fake_win32 = types.SimpleNamespace(constants=types.SimpleNamespace())
    monkeypatch.setattr(core._bridge, "_win32com", fake_win32, raising=False)
    monkeypatch.setattr(core._bridge, "_load_com", lambda: None)
    with pytest.raises(SolidWorksError) as exc:
        core.resolve_enum("swNotARealConstant")
    assert "Unknown SolidWorks constant" in str(exc.value)


# --- app / active-doc handle helpers ---------------------------------------


def test_app_handle_reuses_bridge_connection(monkeypatch):
    fake_app = FakeCom("ISldWorks")
    monkeypatch.setattr(core._bridge, "_require_app", lambda: fake_app)
    h = core.app_handle()
    assert h == "app"
    assert core.resolve_handle("app") is fake_app


def test_active_doc_handle_registers_active_doc(monkeypatch):
    fake_doc = FakeCom("IModelDoc2")
    monkeypatch.setattr(core._bridge, "_active_doc", lambda: fake_doc)
    h = core.active_doc_handle()
    assert h.startswith("doc:")
    assert core.resolve_handle(h) is fake_doc


# --- run_vba: writes a temp .swb and calls RunMacro2 ------------------------


def test_run_vba_writes_temp_macro_and_invokes_runmacro2(monkeypatch, tmp_path):
    calls = {}

    class FakeApp:
        def RunMacro2(self, path, module, proc, option, error):
            calls["path"] = path
            calls["module"] = module
            calls["proc"] = proc
            # The temp .swb must exist at call time (core writes it before calling).
            import os

            calls["existed_during_call"] = os.path.exists(path)
            error.value = 0  # success
            return True

    fake_app = FakeApp()
    monkeypatch.setattr(core._bridge, "_require_app", lambda: fake_app)

    class FakeVariant:
        def __init__(self):
            self.value = 123

    monkeypatch.setattr(core._bridge, "_variant_byref_int", lambda: FakeVariant())

    rc = core.run_vba("Sub main()\nEnd Sub", module="Module1", proc="main")
    assert rc == 0
    assert calls["module"] == "Module1" and calls["proc"] == "main"
    assert calls["path"].endswith(".swb")
    assert calls["existed_during_call"] is True
    # And the temp file is cleaned up afterward.
    import os

    assert not os.path.exists(calls["path"])


def test_run_vba_nonzero_error_fails_loud(monkeypatch):
    class FakeApp:
        def RunMacro2(self, path, module, proc, option, error):
            error.value = 5  # a non-zero macro error
            return False

    monkeypatch.setattr(core._bridge, "_require_app", lambda: FakeApp())

    class FakeVariant:
        value = 0

    monkeypatch.setattr(core._bridge, "_variant_byref_int", lambda: FakeVariant())
    with pytest.raises(SolidWorksError) as exc:
        core.run_vba("Sub main()\nEnd Sub")
    assert "RunMacro2 failed" in str(exc.value)


def test_run_vba_empty_code_fails_loud(monkeypatch):
    monkeypatch.setattr(core._bridge, "_require_app", lambda: FakeCom())
    with pytest.raises(SolidWorksError) as exc:
        core.run_vba("   ")
    assert "empty VBA code" in str(exc.value)


# --- capture: SaveBMP -> PNG bytes -----------------------------------------


def test_capture_converts_savebmp_output_to_png(monkeypatch, tmp_path):
    # A real 2x2 BMP written by the fake SaveBMP; the core must return PNG bytes.
    pytest.importorskip("PIL", reason="Pillow needed for capture()")
    from PIL import Image as PILImage

    class FakeDoc:
        def SaveBMP(self, path, w, h):
            PILImage.new("RGB", (max(w, 1), max(h, 1)), (10, 20, 30)).save(path, format="BMP")
            return True

    monkeypatch.setattr(core._bridge, "_active_doc", lambda: FakeDoc())
    png = core.capture(width=2, height=2)
    assert png.startswith(b"\x89PNG\r\n\x1a\n")  # PNG magic


def test_capture_no_bmp_fails_loud(monkeypatch):
    class FakeDoc:
        def SaveBMP(self, path, w, h):
            return False  # produced nothing

    monkeypatch.setattr(core._bridge, "_active_doc", lambda: FakeDoc())
    with pytest.raises(SolidWorksError) as exc:
        core.capture()
    assert "SaveBMP did not produce" in str(exc.value)


# --- early-binding detection -----------------------------------------------


def test_binding_info_reports_late_binding_for_dynamic_dispatch(monkeypatch):
    # A dynamic-dispatch object carries '_lazydata_'; that means late binding.
    late_app = FakeCom("ISldWorks")
    late_app._lazydata_ = object()
    monkeypatch.setattr(core._bridge, "_load_com", lambda: None)
    monkeypatch.setattr(core._bridge, "_win32com", types.SimpleNamespace(constants=types.SimpleNamespace()), raising=False)
    monkeypatch.setattr(core._bridge, "_app", late_app, raising=False)
    info = core.early_binding_active()
    assert info["early_binding"] is False


def test_binding_info_reports_early_binding_without_lazydata(monkeypatch):
    early_app = FakeCom("ISldWorks")  # no _lazydata_ -> generated/early-bound
    monkeypatch.setattr(core._bridge, "_load_com", lambda: None)
    monkeypatch.setattr(core._bridge, "_win32com", types.SimpleNamespace(constants=types.SimpleNamespace()), raising=False)
    monkeypatch.setattr(core._bridge, "_app", early_app, raising=False)
    info = core.early_binding_active()
    assert info["early_binding"] is True
