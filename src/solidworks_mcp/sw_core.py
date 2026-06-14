"""sw_core.py — TIER-0 generic COM core for full SolidWorks API coverage.

This is the layer that exposes the ENTIRE SolidWorks COM API through a tiny,
uniform surface. Everything else (the Tier-1 sketch/feature/drawing wrappers in
``sw_advanced_tools.py``) is a thin convenience shim on top of the four primitives
defined here: an object-handle registry, a reflective method ``call``, COM
property get/set, and ``swconst`` enum resolution. Plus two GUI-parity helpers:
``capture`` (screenshot the active view) and ``run_vba`` (run arbitrary VBA).

Why a handle registry + reflective call (the core idea)
-------------------------------------------------------
The SolidWorks API is thousands of methods across hundreds of interfaces, and
almost every interesting method *returns another COM object* (``ISldWorks`` ->
``IModelDoc2`` -> ``IFeatureManager`` -> ``IFeature`` ...). Rather than wrap each
of the thousands of methods, we:

  1. Keep live COM ``IDispatch`` objects in a process-global dict keyed by short
     string ids (``"app"``, ``"doc:1"``, ``"feat:2"`` ...). The LLM never sees a
     raw COM pointer; it sees an id it can pass back.
  2. Offer ``call(handle, method, args)`` that invokes ANY method by name via
     win32com late binding, marshals the args (resolving nested handle-ids back to
     their live COM objects), and — if the call returns a COM object — registers
     it as a new handle and hands back its id.

That pair alone drives the whole API. The Tier-1 wrappers exist only so the
common 80% reads naturally; they call straight into ``call`` underneath.

Late binding by design (no makepy required)
-------------------------------------------
``call`` uses win32com **dynamic dispatch** (``win32com.client.Dispatch`` returns a
``CDispatch`` whose attributes resolve at runtime via ``IDispatch::Invoke``). This
means the core runs on ANY machine with a running SolidWorks WITHOUT first running
makepy — you do not need a pre-generated type-library wrapper. If makepy *has*
been run (gencache present), win32com transparently uses the faster early-bound
path and, importantly, marshals ByRef out-parameters correctly (the SW API uses
those heavily). ``early_binding_active`` reports which mode is live; ``docs/SW_API.md``
documents the makepy bootstrap and exactly which call shapes need it.

Single connection per process
-----------------------------
The root ``"app"`` handle is the SAME ``ISldWorks`` instance ``solidworks_bridge``
connects to — we reuse ``solidworks_bridge._app`` rather than opening a second
connection (SolidWorks is a heavy desktop app; one instance per process).

Fail loud
---------
Unknown/stale handle ids, missing methods/properties, and unresolved enum names
all raise with context. No silent ``except: pass``; no fallback that hides the
real cause (wrong SW version, wrong document type, an open sketch, ...).
"""

from __future__ import annotations

import os
import tempfile
from typing import Any

from . import solidworks_bridge as _bridge
from .solidworks_bridge import SolidWorksError, SolidWorksNotAvailable

# ---------------------------------------------------------------------------
# Object-handle registry
# ---------------------------------------------------------------------------
# Maps short string ids -> live COM IDispatch objects. The root id "app" is the
# ISldWorks application. Other ids are namespaced by a short kind prefix and a
# monotonically increasing counter, e.g. "doc:1", "feat:2", "sketch:3".
#
# A plain module-level dict, mirroring the build123d part registry in tools.py:
# a single-process stdio server needs no persistence, and the dict resets on
# restart (documented). We never reuse ids within a process run.

_HANDLES: dict[str, Any] = {}
_HANDLE_COUNTER: int = 0

# COM exposes IDispatch as PyIDispatch and the dynamic wrapper as CDispatch. We
# treat "is this a COM object worth registering as a handle?" structurally so we
# do not hard-depend on win32com types at import time (keeps the module importable
# without pywin32 for unit tests / non-Windows).
_APP_HANDLE = "app"


def _is_com_object(value: Any) -> bool:
    """True if ``value`` is a live COM dispatch object we should hand back as a handle.

    win32com late binding returns ``win32com.client.CDispatch`` for COM objects;
    early binding returns generated subclasses of ``DispatchBaseClass``. Both
    expose the underlying ``_oleobj_`` (a ``PyIDispatch``). We key off that
    attribute so the check works for both binding modes and never misclassifies a
    plain scalar/string/sequence as a COM object.
    """
    return hasattr(value, "_oleobj_")


def _kind_of(com_obj: Any) -> str:
    """Best-effort short kind prefix for a handle id (cosmetic, not load-bearing).

    The id only has to be unique and stable; the prefix is a human hint. We read
    the COM class name when win32com exposes it and map a few common SolidWorks
    interfaces to friendly prefixes, else fall back to ``obj``.
    """
    name = ""
    try:
        # CDispatch stores the coclass/interface name here when known.
        name = getattr(com_obj, "_username_", "") or ""
    except Exception:  # noqa: BLE001 - cosmetic only; never fail handle creation over a label
        name = ""
    lowered = name.lower()
    for needle, prefix in (
        ("modeldoc", "doc"),
        ("drawingdoc", "doc"),
        ("partdoc", "doc"),
        ("assemblydoc", "doc"),
        ("feature", "feat"),
        ("sketch", "sketch"),
        ("view", "view"),
        ("sheet", "sheet"),
        ("component", "comp"),
        ("dimension", "dim"),
        ("selectionmgr", "selmgr"),
        ("modelview", "view"),
    ):
        if needle in lowered:
            return prefix
    return "obj"


def register_object(com_obj: Any, kind: str | None = None) -> str:
    """Register a live COM object and return its new handle id.

    ``kind`` overrides the auto-detected prefix (used by callers that already know
    the interface, e.g. the bridge registering the app as ``"app"``). Returns the
    existing id if this exact object is already registered, so repeated calls that
    fetch e.g. the same FeatureManager do not leak duplicate handles.
    """
    global _HANDLE_COUNTER
    # De-duplicate by identity so wrapper helpers can re-register freely.
    for hid, existing in _HANDLES.items():
        if existing is com_obj:
            return hid
    _HANDLE_COUNTER += 1
    prefix = kind or _kind_of(com_obj)
    handle = f"{prefix}:{_HANDLE_COUNTER}"
    _HANDLES[handle] = com_obj
    return handle


def resolve_handle(handle: str) -> Any:
    """Return the live COM object for ``handle`` or fail loud on unknown/stale id."""
    if handle not in _HANDLES:
        known = ", ".join(sorted(_HANDLES)) or "none"
        raise SolidWorksError(
            f"Unknown SolidWorks handle '{handle}'. Known handles: {known}. "
            "Handles reset when the server restarts; call sw_connect / sw_handles."
        )
    return _HANDLES[handle]


def release_handle(handle: str) -> bool:
    """Drop ``handle`` from the registry. Fail loud if it is unknown.

    Refuses to drop the root ``"app"`` handle — releasing the application object
    would orphan every other handle and the connection. Returns True on success.
    """
    if handle == _APP_HANDLE:
        raise SolidWorksError(
            "Refusing to release the root 'app' handle (it backs the SolidWorks "
            "connection). Use sw_release on document/feature handles instead."
        )
    if handle not in _HANDLES:
        known = ", ".join(sorted(_HANDLES)) or "none"
        raise SolidWorksError(f"Unknown SolidWorks handle '{handle}'. Known handles: {known}.")
    del _HANDLES[handle]
    return True


def list_handles() -> dict[str, str]:
    """Return ``{handle_id: type_label}`` for every registered handle.

    The label is the COM ``_username_`` when win32com knows it, else the Python
    type name — enough for the LLM to tell a doc handle from a feature handle.
    """
    out: dict[str, str] = {}
    for hid, obj in _HANDLES.items():
        label = ""
        try:
            label = getattr(obj, "_username_", "") or ""
        except Exception:  # noqa: BLE001 - labelling must not fail the listing
            label = ""
        out[hid] = label or type(obj).__name__
    return out


def clear_handles() -> None:
    """Drop ALL handles (including ``app``). Used by tests and on disconnect."""
    _HANDLES.clear()


def _ensure_app_handle() -> str:
    """Make sure the live ``ISldWorks`` is registered as the root ``"app"`` handle.

    Reuses the SAME application object ``solidworks_bridge`` is connected to. Fails
    loud (via the bridge) if SolidWorks is not connected yet — the caller must run
    sw_connect first, exactly like the existing sw_* tools.
    """
    app = _bridge._require_app()  # raises SolidWorksError if not connected
    # _HANDLES["app"] may be stale across a reconnect; always point it at _app.
    if _HANDLES.get(_APP_HANDLE) is not app:
        _HANDLES[_APP_HANDLE] = app
    return _APP_HANDLE


# ---------------------------------------------------------------------------
# Argument marshaling
# ---------------------------------------------------------------------------


def _marshal_arg(arg: Any) -> Any:
    """Convert one tool-supplied argument into something win32com can pass.

    Resolution rules, in order:
      * A string that is a registered handle id  -> the live COM object it names.
        (So callers thread COM objects through JSON by passing the handle id.)
      * A ``{"$handle": "<id>"}`` wrapper          -> the live COM object. This is
        the explicit, unambiguous form for when a *literal string* could collide
        with a handle id; prefer it when in doubt.
      * A list/tuple                               -> a marshaled list (recursing),
        which win32com passes as a VARIANT SAFEARRAY.
      * Any other scalar (int/float/bool/str/None) -> passed through unchanged;
        win32com maps it to the matching VARIANT.
    """
    if isinstance(arg, dict) and set(arg.keys()) == {"$handle"}:
        return resolve_handle(str(arg["$handle"]))
    if isinstance(arg, str) and arg in _HANDLES:
        return _HANDLES[arg]
    if isinstance(arg, (list, tuple)):
        return [_marshal_arg(a) for a in arg]
    return arg


def _marshal_args(args: list[Any] | None) -> list[Any]:
    """Marshal a positional-args list (None -> empty)."""
    if args is None:
        return []
    if not isinstance(args, (list, tuple)):
        raise SolidWorksError(
            f"args must be a list of positional arguments, got {type(args).__name__}."
        )
    return [_marshal_arg(a) for a in args]


def _describe(value: Any) -> dict[str, Any]:
    """Build the uniform JSON result for a value returned by a COM call/prop.

    A COM object is registered and reported as ``{"handle": id, "type": label}``;
    any other value is reported as ``{"value": value, "type": python_type}``.
    Tuples (a common COM return for arrays) become lists so the result is JSON.
    """
    if _is_com_object(value):
        handle = register_object(value)
        return {"ok": True, "handle": handle, "type": list_handles().get(handle, "COMObject")}
    if isinstance(value, tuple):
        value = [_jsonify(v) for v in value]
    return {"ok": True, "value": value, "type": type(value).__name__}


def _jsonify(value: Any) -> Any:
    """Recursively make a COM return value JSON-safe.

    COM objects nested inside a returned array are registered as handles (so the
    caller can still act on them); scalars pass through; nested tuples/lists
    recurse. This keeps ``sw_call`` total: it never returns a non-serializable
    COM pointer.
    """
    if _is_com_object(value):
        return {"$handle": register_object(value)}
    if isinstance(value, (list, tuple)):
        return [_jsonify(v) for v in value]
    return value


# ---------------------------------------------------------------------------
# Reflective invocation + property access (the Tier-0 primitives)
# ---------------------------------------------------------------------------


def call(handle: str, method: str, args: list[Any] | None = None) -> dict[str, Any]:
    """Invoke ``method`` on the COM object behind ``handle`` with ``args``.

    The universal entry point to the SolidWorks API. ``args`` is a list of
    positional arguments; any element that is a handle id (or ``{"$handle": id}``)
    is resolved to its live COM object before the call, so you can thread COM
    objects through. Lists become VARIANT arrays; scalars pass through.

    Returns the uniform dict from ``_describe``: on a COM-object return,
    ``{"ok": True, "handle": "<new id>", "type": ...}``; otherwise
    ``{"ok": True, "value": <json>, "type": ...}``. Fails loud (SolidWorksError)
    if the handle is unknown or the object has no such callable method.
    """
    obj = resolve_handle(handle)
    member = getattr(obj, method, None)
    if member is None:
        raise SolidWorksError(
            f"COM object for handle '{handle}' has no member '{method}'. "
            "Check the SolidWorks API name/casing (it is case-sensitive in late "
            "binding) and that the handle is the expected interface."
        )
    if not callable(member):
        raise SolidWorksError(
            f"'{method}' on handle '{handle}' is a property, not a method. "
            "Use sw_get_prop / sw_set_prop for properties."
        )
    marshaled = _marshal_args(args)
    try:
        result = member(*marshaled)
    except SolidWorksNotAvailable:
        raise
    except Exception as exc:  # noqa: BLE001 - surface the real COM error with context
        raise SolidWorksError(
            f"Calling {method}({len(marshaled)} args) on handle '{handle}' failed: {exc}"
        ) from exc
    return _describe(result)


def get_prop(handle: str, prop: str) -> dict[str, Any]:
    """Read COM property ``prop`` from ``handle``. Returns the uniform result dict.

    Some SolidWorks members are properties, not methods (e.g. ``Visible``,
    ``SketchManager``, ``ActiveDoc``). win32com may expose a given member as a
    bound method OR a value depending on binding mode; if reading the attribute
    yields a callable, we call it with no args (the COM property getter), which is
    the correct behaviour for parameterless SW property getters.
    """
    obj = resolve_handle(handle)
    if not hasattr(obj, prop):
        raise SolidWorksError(
            f"COM object for handle '{handle}' has no property '{prop}'. "
            "Check the SolidWorks API name/casing."
        )
    try:
        value = getattr(obj, prop)
        if callable(value):
            value = value()
    except SolidWorksNotAvailable:
        raise
    except Exception as exc:  # noqa: BLE001 - surface the real COM error with context
        raise SolidWorksError(
            f"Reading property '{prop}' on handle '{handle}' failed: {exc}"
        ) from exc
    return _describe(value)


def set_prop(handle: str, prop: str, value: Any) -> dict[str, Any]:
    """Write COM property ``prop`` on ``handle`` to ``value``.

    ``value`` is marshaled with the same rules as call args (a handle id resolves
    to its COM object), so you can assign one COM object to another's property.
    Returns ``{"ok": True, "handle": handle, "prop": prop}`` on success and fails
    loud on a COM error.
    """
    obj = resolve_handle(handle)
    marshaled = _marshal_arg(value)
    try:
        setattr(obj, prop, marshaled)
    except SolidWorksNotAvailable:
        raise
    except Exception as exc:  # noqa: BLE001 - surface the real COM error with context
        raise SolidWorksError(
            f"Setting property '{prop}' on handle '{handle}' failed: {exc}"
        ) from exc
    return {"ok": True, "handle": handle, "prop": prop}


# ---------------------------------------------------------------------------
# swconst enum resolution
# ---------------------------------------------------------------------------
# Curated fallback for the most-used SolidWorks enum constants, so sw_enum works
# WITHOUT a makepy gencache. When gencache IS present, win32com.client.constants
# exposes the full swconst set and we use that first (authoritative, complete).
#
# Source of the numbers: the public swconst enumerations in the SolidWorks API
# Help (help.solidworks.com, swconst type library) — e.g. swDocumentTypes_e,
# swEndConditions_e, swStartConditions_e, swSelectType_e, swSaveAsOptions_e,
# swRebuildOptions, swCreateFeatureBodyOpts_e, swSketchRelationType_e. These are
# stable across SolidWorks 2021–2026. Keep this curated, not exhaustive: it is a
# fallback for the names the Tier-1 wrappers and common workflows touch; for the
# long tail, run makepy (then the constants module covers everything).

_SWCONST_FALLBACK: dict[str, int] = {
    # swDocumentTypes_e
    "swDocNONE": 0,
    "swDocPART": 1,
    "swDocASSEMBLY": 2,
    "swDocDRAWING": 3,
    "swDocSDM": 4,
    "swDocLAYOUT": 5,
    # swOpenDocOptions_e
    "swOpenDocOptions_Silent": 1,
    "swOpenDocOptions_ReadOnly": 2,
    "swOpenDocOptions_ViewOnly": 4,
    "swOpenDocOptions_LoadModel": 16,
    "swOpenDocOptions_LoadLightweight": 128,
    # swSaveAsOptions_e
    "swSaveAsOptions_Silent": 1,
    "swSaveAsOptions_Copy": 2,
    "swSaveAsOptions_SaveReferenced": 4,
    "swSaveAsOptions_AvoidRebuildOnSave": 8,
    "swSaveAsOptions_UpdateInactiveViews": 16,
    # swSaveAsVersion_e
    "swSaveAsCurrentVersion": 0,
    # swStartConditions_e (extrude start)
    "swStartSketchPlane": 0,
    "swStartSurface": 1,
    "swStartVertex": 2,
    "swStartOffset": 3,
    # swEndConditions_e (extrude / cut end)
    "swEndCondBlind": 0,
    "swEndCondThroughAll": 1,
    "swEndCondThroughNext": 2,
    "swEndCondUpToVertex": 3,
    "swEndCondUpToSurface": 4,
    "swEndCondOffsetFromSurface": 5,
    "swEndCondUpToBody": 6,
    "swEndCondMidPlane": 7,
    # swCreateFeatureBodyOpts_e (FeatureExtrusion3 flags)
    "swCreateFeatureBodyAuto": 0,
    "swCreateFeatureBodySimple": 1,
    "swCreateFeatureBodyMerge": 2,
    "swCreateFeatureBodyUseFeatScope": 4,
    "swCreateFeatureBodyAllowDisjoint": 8,
    # swSelectType_e (SelectByID2 entity types + mark types used by patterns)
    "swSelEDGES": 1,
    "swSelFACES": 2,
    "swSelVERTICES": 3,
    "swSelDATUMPLANES": 4,
    "swSelSKETCHES": 9,
    "swSelSKETCHSEGS": 10,
    "swSelSKETCHPOINTS": 11,
    "swSelBODYFEATURES": 12,
    "swSelDIMENSIONS": 14,
    "swSelCOMPONENTS": 20,
    "swSelBREPEDGES": 30,
    "swSelSOLIDBODIES": 76,
    "swSelSURFACEBODIES": 77,
    # swSketchRelationType_e (a high-use subset for AddRelation)
    "swRelationHORIZONTAL2D": 1,
    "swRelationVERTICAL2D": 2,
    "swRelationCOLINEAR": 5,
    "swRelationPERPENDICULAR": 7,
    "swRelationPARALLEL": 8,
    "swRelationTANGENT": 9,
    "swRelationCONCENTRIC": 10,
    "swRelationCOINCIDENT": 11,
    "swRelationEQUAL": 19,
    "swRelationSYMMETRIC": 23,
    "swRelationFIXED": 24,
    # swRebuildOptions_e
    "swRebuildAll": 1,
    "swForceRebuildAll": 2,
    # swStandardViews_e (drawing model view orientation)
    "swFrontView": 1,
    "swBackView": 2,
    "swLeftView": 3,
    "swRightView": 4,
    "swTopView": 5,
    "swBottomView": 6,
    "swIsometricView": 7,
    "swTrimetricView": 8,
    "swDimetricView": 9,
    # swViewDisplayMode_e (drawing view display)
    "swViewDISPLAYMODE_Wireframe": 1,
    "swViewDISPLAYMODE_HiddenLinesRemoved": 2,
    "swViewDISPLAYMODE_HiddenLinesVisible": 3,
    "swViewDISPLAYMODE_Shaded": 4,
    # swBodyType_e
    "swSolidBody": 0,
    "swSheetBody": 1,
    # swImportError_e style ok value used widely
    "swFileLoadError_None": 0,
}


def resolve_enum(name: str) -> int:
    """Resolve a SolidWorks ``swconst`` constant by name to its integer value.

    Tries the live ``win32com.client.constants`` first (populated when a makepy
    gencache exists — authoritative and complete for the installed SW version),
    then the curated fallback above (so this works with no makepy). Fails loud,
    listing how to get the full set, if the name is unknown in both.
    """
    _bridge._load_com()  # ensures win32com is importable; fail loud if not
    # 1) Authoritative: the generated constants module, if makepy was run. A name
    # the gencache does not know raises AttributeError -> fall through to (2).
    try:
        return int(getattr(_bridge._win32com.constants, name))
    except AttributeError:
        pass
    # 2) Curated fallback (no gencache needed).
    if name in _SWCONST_FALLBACK:
        return _SWCONST_FALLBACK[name]
    raise SolidWorksError(
        f"Unknown SolidWorks constant '{name}'. It is not in the curated fallback "
        "set and no makepy gencache is loaded. Run makepy for the full swconst set "
        "(see docs/SW_API.md), or pass the integer value directly."
    )


# ---------------------------------------------------------------------------
# Early-binding (makepy / gencache) detection
# ---------------------------------------------------------------------------


def early_binding_active() -> dict[str, Any]:
    """Report whether win32com is using early binding (makepy gencache) for SW.

    Returns ``{"early_binding": bool, "constants_loaded": bool, "detail": str}``.
    ``early_binding`` is True when a generated gencache wrapper is present so
    win32com marshals ByRef out-params correctly without manual VARIANT plumbing;
    ``constants_loaded`` is True when ``win32com.client.constants`` is populated
    (i.e. ``sw_enum`` can resolve the full swconst set, not just the fallback).
    See docs/SW_API.md for the makepy bootstrap and which call shapes need it.
    """
    _bridge._load_com()
    # win32com's Constants object stores each loaded TLB's enum dict in __dicts__;
    # a non-empty list means makepy gencache enums are registered (so sw_enum can
    # resolve the full swconst set, not just the curated fallback).
    constants_loaded = bool(getattr(_bridge._win32com.constants, "__dicts__", None))

    early = False
    detail = "Late binding (dynamic dispatch). Fine for most calls; ByRef out-arrays may need makepy."
    app = _bridge._app
    if app is not None:
        # A makepy-generated dispatch is NOT a plain CDispatch; dynamic dispatch
        # objects carry a truthy '_lazydata_'. If that attribute is absent the
        # object came from a generated (early-bound) class.
        early = not hasattr(app, "_lazydata_")
        if early:
            detail = "Early binding (makepy gencache present). ByRef out-params marshal correctly."
    return {"early_binding": early, "constants_loaded": constants_loaded, "detail": detail}


# ---------------------------------------------------------------------------
# Screenshot (sw_capture)
# ---------------------------------------------------------------------------


def capture(width: int = 1600, height: int = 1200) -> bytes:
    """Screenshot the active SolidWorks view/sheet and return PNG bytes.

    Uses ``IModelDoc2.SaveBMP(path, width, height)`` (the documented, version-
    stable screenshot entry point; for a drawing it captures the active sheet) to
    a temp BMP, converts it to PNG with Pillow, and deletes the temp file. Returns
    raw PNG bytes; the FastMCP tool wraps them as image content so the model can
    SEE the model/drawing instead of editing blind.

    Fails loud if there is no active document or SaveBMP does not produce a file.
    """
    doc = _bridge._active_doc()  # fail loud if no active doc
    tmp_bmp = os.path.join(tempfile.gettempdir(), f"sw_capture_{os.getpid()}.bmp")
    try:
        # SaveBMP(FileName, Width, Height): 0/0 would use the current view size;
        # explicit dims give a predictable, decently sized capture.
        ok = doc.SaveBMP(tmp_bmp, int(width), int(height))
        if not ok or not os.path.exists(tmp_bmp):
            raise SolidWorksError(
                "IModelDoc2.SaveBMP did not produce a screenshot. Ensure a "
                "document is open and a graphics view is active."
            )
        return _bmp_file_to_png_bytes(tmp_bmp)
    finally:
        if os.path.exists(tmp_bmp):
            try:
                os.remove(tmp_bmp)
            except OSError:
                # Leaving a stray temp BMP is not worth masking the real result;
                # the OS temp dir is reclaimed eventually. Do not raise here.
                pass


def _bmp_file_to_png_bytes(bmp_path: str) -> bytes:
    """Convert a BMP file to PNG bytes via Pillow (already a transitive dep)."""
    try:
        from PIL import Image as _PILImage
    except ImportError as exc:  # noqa: BLE001 - explicit, actionable
        raise SolidWorksError(
            "Pillow is required to convert the SolidWorks screenshot to PNG. "
            "Install it (it ships with the build123d engine deps): pip install pillow."
        ) from exc
    import io

    with _PILImage.open(bmp_path) as im:
        buf = io.BytesIO()
        im.convert("RGB").save(buf, format="PNG")
        return buf.getvalue()


# ---------------------------------------------------------------------------
# Arbitrary VBA execution (sw_run_vba) — GUI-parity tail
# ---------------------------------------------------------------------------


def run_vba(code: str, module: str = "Module1", proc: str = "main") -> int:
    """Write ``code`` to a temp SWBasic macro and run it via ``RunMacro2``.

    This is full macro-recorder parity: anything the SolidWorks VBA editor can do,
    ``code`` can do. We write the VBA *source* to a temporary ``.swb`` (SWBasic;
    the SolidWorks-runnable plain-text macro format) and invoke
    ``ISldWorks.RunMacro2(path, module, proc, option, ByRef error)``.

    SAFETY: this is arbitrary local code execution inside the running SolidWorks
    process. That is acceptable here — it is local, user-invoked desktop
    automation (the same trust level as the user running a macro by hand) — but it
    is documented as such in docs/SW_API.md. Do not expose this server to
    untrusted callers.

    NOTE (SWBasic limitation): ``.swb`` SWBasic macros are late-bound and cannot
    carry external library references; for code that needs early-bound typed
    references, record a ``.swp`` in the VBA editor and run it with ``sw_run_macro``.
    The temp file is deleted after the run. Returns the ByRef error code (0 on
    success); fails loud on a non-zero code.
    """
    app = _bridge._require_app()
    if not code or not code.strip():
        raise SolidWorksError("run_vba: empty VBA code.")

    tmp_swb = os.path.join(tempfile.gettempdir(), f"sw_run_vba_{os.getpid()}.swb")
    with open(tmp_swb, "w", encoding="utf-8") as fh:
        fh.write(code)
    try:
        error = _bridge._variant_byref_int()
        # RunMacro2(PathName, ModuleName, ProcedureName, Options, ByRef Error).
        # Options=1 -> swRunMacroOption_e.swRunMacroUnloadAfterRun.
        ok = app.RunMacro2(tmp_swb, module, proc, 1, error)
        if not ok or int(error.value) != 0:
            raise SolidWorksError(
                f"RunMacro2 failed for {proc}@{module} (error code={error.value}). "
                "Check the VBA compiles as SWBasic and that the module/proc names "
                "match the code."
            )
        return int(error.value)
    finally:
        if os.path.exists(tmp_swb):
            try:
                os.remove(tmp_swb)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Convenience used by the Tier-1 wrappers
# ---------------------------------------------------------------------------


def app_handle() -> str:
    """Ensure and return the root ``"app"`` handle (fail loud if not connected)."""
    return _ensure_app_handle()


def active_doc_handle() -> str:
    """Register (or reuse) and return a handle to the active document.

    Fail loud if there is no active document. Tier-1 wrappers use this as their
    default target when the caller does not pass an explicit document handle.
    """
    doc = _bridge._active_doc()
    return register_object(doc, kind="doc")
