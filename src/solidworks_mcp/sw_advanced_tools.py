"""sw_advanced_tools.py — full SolidWorks API coverage as FastMCP tools.

Thin ``@mcp.tool`` adapters over the Tier-0 core in ``sw_core.py``. Layering
mirrors the existing split (server.py / sw_tools.py are thin; the COM logic lives
deeper): every tool here is a few lines that marshal arguments and delegate to
``sw_core`` (which talks COM) — so the file stays a registration surface, not a
second implementation.

Three tiers, registered together by ``register_advanced_solidworks_tools``:

  * TIER-0 — the generic core that alone exposes the WHOLE API: ``sw_call``
    (invoke any COM method), ``sw_get_prop`` / ``sw_set_prop``, ``sw_enum``
    (resolve a swconst), ``sw_handles`` / ``sw_release`` (the object registry),
    ``sw_binding_info`` (early vs late binding), ``sw_capture`` (screenshot).
  * TIER-1 — ergonomic wrappers for the common 80% (sketch, feature, drawing,
    selection, new-document). Each is implemented ON TOP of the core: it resolves
    the right COM object (SketchManager, FeatureManager, ModelDocExtension, ...)
    and calls a single SW API method through it. When a signature does not fit a
    given SolidWorks version, fall back to ``sw_call`` with the exact method.
  * TIER-2 — ``sw_run_vba``: run arbitrary VBA (full macro-recorder parity).

Units at this boundary are millimetres and degrees (converted to SolidWorks'
native metres/radians inside each wrapper), matching the existing sw_* tools.

Registration is fail-soft at the caller (``register_solidworks_tools`` already
checked the opt-out flag and that pywin32 imports) and fail-loud inside each tool
(a real call with no running SolidWorks raises with context via the bridge/core).
"""

from __future__ import annotations

import logging
import math
from typing import Any

log = logging.getLogger(__name__)

# Millimetre/degree <-> metre/radian conversions (SolidWorks COM is metres/radians).
_MM_PER_M = 1000.0


def _mm(value_mm: float) -> float:
    """Millimetres -> metres (SolidWorks' native length unit)."""
    return float(value_mm) / _MM_PER_M


def _deg(value_deg: float) -> float:
    """Degrees -> radians (SolidWorks' native angle unit)."""
    return math.radians(float(value_deg))


def register_advanced_solidworks_tools(mcp, sw_bridge) -> int:
    """Register the Tier-0/1/2 ``sw_*`` tools on ``mcp``; return how many were added.

    Called by ``register_solidworks_tools`` AFTER it has confirmed pywin32 is
    importable and the operator did not opt out — so this function does not repeat
    the gating. ``sw_bridge`` is the already-imported ``solidworks_bridge`` module
    (passed in to avoid a second import and keep one connection per process). The
    Tier-0 core is imported here (it depends only on the bridge, no FastMCP).
    """
    from . import sw_core as core
    from .solidworks_bridge import SolidWorksError

    # =====================================================================
    # TIER-0 — generic core (exposes the entire SolidWorks API)
    # =====================================================================

    @mcp.tool
    def sw_call(handle: str, method: str, args: list | None = None) -> dict:
        """Invoke ANY method on the COM object behind ``handle`` (the universal tool).

        ``handle`` is an id from ``sw_handles`` (root ``"app"`` is ISldWorks).
        ``method`` is the SolidWorks API method name (case-sensitive). ``args`` is a
        list of positional arguments; an element that is itself a handle id — or a
        ``{"$handle": "<id>"}`` wrapper — is resolved to its live COM object before
        the call, so you can thread COM objects through. Lists become VARIANT
        arrays; scalars pass through.

        Returns ``{"ok": true, "handle": "<new id>", "type": ...}`` when the call
        returns a COM object (auto-registered so you can act on it next), else
        ``{"ok": true, "value": <json>, "type": ...}``. This one tool drives the
        whole API; the wrappers below are conveniences over it. Works late-bound
        (no makepy needed). Fails loud on unknown handle or missing method.
        """
        return core.call(handle, method, args)

    @mcp.tool
    def sw_get_prop(handle: str, prop: str) -> dict:
        """Read a COM property from ``handle`` (e.g. ActiveDoc, SketchManager, Visible).

        Many SolidWorks members are properties, not methods — use this for those.
        Returns the same uniform result shape as ``sw_call`` (a handle for a COM
        object, or a value). Fails loud if the property does not exist.
        """
        return core.get_prop(handle, prop)

    @mcp.tool
    def sw_set_prop(handle: str, prop: str, value: Any) -> dict:
        """Write a COM property on ``handle`` to ``value``.

        ``value`` is marshaled like a call arg (a handle id resolves to its COM
        object), so you can assign one COM object to another's property. Returns
        ``{"ok": true, "handle": ..., "prop": ...}``. Fails loud on a COM error.
        """
        return core.set_prop(handle, prop, value)

    @mcp.tool
    def sw_enum(name: str) -> dict:
        """Resolve a SolidWorks ``swconst`` constant by name to its integer value.

        E.g. ``swDocPART`` -> 1, ``swEndCondBlind`` -> 0. Uses the makepy-generated
        constants when present (full set) and falls back to a curated map of the
        most-used values otherwise (so it works without makepy). Pass the returned
        integer to ``sw_call`` where the API expects an enum. Fails loud (with a
        hint to run makepy) on an unknown name.
        """
        return {"ok": True, "name": name, "value": core.resolve_enum(name)}

    @mcp.tool
    def sw_handles() -> dict:
        """List every live object handle as ``{handle_id: type_label}``.

        Handles map short ids (``"app"``, ``"doc:1"``, ``"feat:2"`` ...) to live COM
        objects returned by earlier calls. Use the ids with ``sw_call`` /
        ``sw_get_prop`` / ``sw_set_prop``. The registry resets when the server
        restarts.
        """
        return {"ok": True, "handles": core.list_handles()}

    @mcp.tool
    def sw_release(handle: str) -> dict:
        """Drop ``handle`` from the registry (frees the Python reference to the COM object).

        Use to tidy up handles you no longer need. Refuses to drop the root
        ``"app"`` handle. Fails loud on an unknown id.
        """
        return {"ok": True, "released": handle, "success": core.release_handle(handle)}

    @mcp.tool
    def sw_binding_info() -> dict:
        """Report whether win32com is using early binding (makepy) or late binding.

        ``early_binding`` true means a makepy gencache is present, so ByRef
        out-parameters (which the SW API uses heavily) marshal correctly without
        manual VARIANT plumbing; ``constants_loaded`` true means ``sw_enum`` can
        resolve the full swconst set. See docs/SW_API.md for the makepy bootstrap.
        """
        return {"ok": True, **core.early_binding_active()}

    @mcp.tool
    def sw_capture(width: int = 1600, height: int = 1200):
        """Screenshot the active SolidWorks view/sheet and return it as an image.

        Captures the active document's graphics view (for a drawing, the active
        sheet) via IModelDoc2.SaveBMP, converts to PNG, and returns it as image
        content so you can SEE the model/drawing instead of editing blind. Call it
        after building geometry or a drawing view to verify. Fails loud if no
        document is open.
        """
        from fastmcp.utilities.types import Image

        png = core.capture(width=width, height=height)
        return Image(data=png, format="png").to_image_content()

    # =====================================================================
    # TIER-1 — ergonomic wrappers (sketch / feature / drawing / select)
    # Each resolves the right COM object via the core and makes ONE API call.
    # =====================================================================

    # ---- New documents ---------------------------------------------------
    # sw_open (in sw_tools.py) opens existing files; these create new ones so a
    # part/drawing can be built from scratch entirely through MCP. They resolve
    # the user's DEFAULT template via GetUserPreferenceStringValue, so no
    # machine-specific template path has to be hardcoded.

    @mcp.tool
    def sw_new_part(template: str | None = None) -> dict:
        """Create a new part document and return a handle to it.

        ``template`` is an optional .prtdot path; if omitted, the user's default
        part template is used (resolved via swUserPreferenceStringValue
        swDefaultTemplatePart=8). Returns ``{"ok": true, "handle": "doc:N", ...}``;
        use that handle (or it becomes the ActiveDoc) for subsequent sketch/feature
        tools. Fails loud if SolidWorks cannot create the document.
        """
        app = sw_bridge._require_app()
        tmpl = template or app.GetUserPreferenceStringValue(8)  # swDefaultTemplatePart
        if not tmpl:
            raise SolidWorksError(
                "No part template available. Pass an explicit .prtdot path "
                "(no default part template is configured in this SolidWorks)."
            )
        doc = app.NewDocument(tmpl, 0, 0.0, 0.0)
        if doc is None:
            raise SolidWorksError(f"NewDocument failed for template '{tmpl}'.")
        return {"ok": True, "handle": core.register_object(doc, kind="doc"), "template": tmpl}

    @mcp.tool
    def sw_new_drawing(template: str | None = None, paper_size: int = 12) -> dict:
        """Create a new drawing document and return a handle to it.

        ``template`` is an optional .drwdot path; if omitted, the user's default
        drawing template is used (swDefaultTemplateDrawing=9). ``paper_size`` is a
        swDwgPaperSizes_e value (12 = swDwgPaperUserDefined; A-/B-size constants
        also accepted) used only when SolidWorks needs an explicit sheet size.
        Returns a ``doc:N`` handle. Add views with ``sw_add_view``. Fails loud on
        failure.
        """
        app = sw_bridge._require_app()
        tmpl = template or app.GetUserPreferenceStringValue(9)  # swDefaultTemplateDrawing
        if not tmpl:
            raise SolidWorksError(
                "No drawing template available. Pass an explicit .drwdot path "
                "(no default drawing template is configured in this SolidWorks)."
            )
        # NewDocument(template, paperSize, width, height). Width/height 0 -> from template.
        doc = app.NewDocument(tmpl, int(paper_size), 0.0, 0.0)
        if doc is None:
            raise SolidWorksError(f"NewDocument failed for drawing template '{tmpl}'.")
        return {"ok": True, "handle": core.register_object(doc, kind="doc"), "template": tmpl}

    # ---- Sketch ----------------------------------------------------------

    @mcp.tool
    def sw_sketch_start(plane: str = "Front") -> dict:
        """Open a new sketch on a named standard plane (or a pre-selected face/plane).

        ``plane`` is "Front", "Top", or "Right" to sketch on a standard plane; the
        wrapper selects that plane then calls SketchManager.InsertSketch(True). Pass
        ``plane="selected"`` to sketch on whatever face/plane you already selected
        with ``sw_select_by_id`` (e.g. a model face). Returns a handle to the active
        sketch. Pair with ``sw_sketch_exit`` when done.
        """
        doc = sw_bridge._active_doc()
        if plane.lower() != "selected":
            name_map = {"front": "Front Plane", "top": "Top Plane", "right": "Right Plane"}
            plane_name = name_map.get(plane.lower())
            if plane_name is None:
                raise SolidWorksError(
                    f"Unknown plane '{plane}'. Use Front/Top/Right, or select a "
                    "face/plane and pass plane='selected'."
                )
            # SelectByID2(name, type, x, y, z, append, mark, callout, selOption).
            # type 'PLANE' selects a reference plane by name.
            if not doc.Extension.SelectByID2(plane_name, "PLANE", 0, 0, 0, False, 0, None, 0):
                raise SolidWorksError(
                    f"Could not select '{plane_name}'. In a non-English SolidWorks "
                    "the plane name differs; select the plane with sw_select_by_id "
                    "then call sw_sketch_start(plane='selected')."
                )
        sm = doc.SketchManager
        sm.InsertSketch(True)
        sketch = sm.GetActiveSketch  # property
        sketch = sketch() if callable(sketch) else sketch
        if sketch is None:
            raise SolidWorksError("InsertSketch did not produce an active sketch.")
        return {"ok": True, "handle": core.register_object(sketch, kind="sketch")}

    @mcp.tool
    def sw_sketch_line(x1: float, y1: float, x2: float, y2: float) -> dict:
        """Draw a line in the active sketch from (x1,y1) to (x2,y2), millimetres.

        2D sketch coordinates (z=0). Returns a handle to the created sketch segment.
        Requires an open sketch (see ``sw_sketch_start``).
        """
        sm = sw_bridge._active_doc().SketchManager
        seg = sm.CreateLine(_mm(x1), _mm(y1), 0.0, _mm(x2), _mm(y2), 0.0)
        return {"ok": True, "handle": core.register_object(seg, kind="seg")}

    @mcp.tool
    def sw_sketch_circle(xc: float, yc: float, radius: float) -> dict:
        """Draw a circle centred at (xc,yc) with ``radius`` in the active sketch, mm.

        Uses SketchManager.CreateCircleByRadius. Returns a handle to the sketch
        segment. Requires an open sketch.
        """
        sm = sw_bridge._active_doc().SketchManager
        seg = sm.CreateCircleByRadius(_mm(xc), _mm(yc), 0.0, _mm(radius))
        return {"ok": True, "handle": core.register_object(seg, kind="seg")}

    @mcp.tool
    def sw_sketch_rect(x1: float, y1: float, x2: float, y2: float) -> dict:
        """Draw a corner rectangle between (x1,y1) and (x2,y2) in the active sketch, mm.

        Uses SketchManager.CreateCornerRectangle (four lines + relations). Returns
        the count of segments created. Requires an open sketch.
        """
        sm = sw_bridge._active_doc().SketchManager
        segs = sm.CreateCornerRectangle(_mm(x1), _mm(y1), 0.0, _mm(x2), _mm(y2), 0.0)
        n = len(segs) if segs is not None else 0
        return {"ok": True, "segments": n}

    @mcp.tool
    def sw_sketch_arc(
        xc: float, yc: float, x1: float, y1: float, x2: float, y2: float, direction: int = 1
    ) -> dict:
        """Draw a centre-point arc in the active sketch (all coordinates mm).

        Centre (xc,yc), start (x1,y1), end (x2,y2). ``direction`` is +1 CCW or -1
        CW. Uses SketchManager.CreateArc. Returns a handle to the sketch segment.
        Requires an open sketch.
        """
        sm = sw_bridge._active_doc().SketchManager
        seg = sm.CreateArc(
            _mm(xc), _mm(yc), 0.0, _mm(x1), _mm(y1), 0.0, _mm(x2), _mm(y2), 0.0, int(direction)
        )
        return {"ok": True, "handle": core.register_object(seg, kind="seg")}

    @mcp.tool
    def sw_sketch_add_relation(relation: str) -> dict:
        """Add a geometric relation to the currently selected sketch entities.

        Select the entities first with ``sw_select_by_id`` (append=True for the
        2nd+), then call this. ``relation`` is a swConstraintType name like
        "HORIZONTAL", "VERTICAL", "COINCIDENT", "TANGENT", "CONCENTRIC", "EQUAL",
        "PARALLEL", "PERPENDICULAR". Returns ok. Fails loud on an unknown relation
        name.
        """
        doc = sw_bridge._active_doc()
        rel_map = {
            "HORIZONTAL": "sgHORIZONTAL2D",
            "VERTICAL": "sgVERTICAL2D",
            "COINCIDENT": "sgCOINCIDENT",
            "TANGENT": "sgTANGENT",
            "CONCENTRIC": "sgCONCENTRIC",
            "EQUAL": "sgEQUAL",
            "PARALLEL": "sgPARALLEL",
            "PERPENDICULAR": "sgPERPENDICULAR",
            "COLINEAR": "sgCOLINEAR",
            "SYMMETRIC": "sgSYMMETRIC",
            "FIX": "sgFIXED",
        }
        token = rel_map.get(relation.upper())
        if token is None:
            raise SolidWorksError(
                f"Unknown relation '{relation}'. Known: {sorted(rel_map)}."
            )
        # SketchAddConstraints takes the constraint token string.
        doc.SketchAddConstraints(token)
        return {"ok": True, "relation": relation}

    @mcp.tool
    def sw_sketch_add_dimension(name: str, value_mm: float) -> dict:
        """Dimension the currently selected sketch entity/entities and set its value.

        Select the entity(ies) with ``sw_select_by_id`` first. Adds a dimension via
        ModelDocExtension.AddDimension at the selection, then writes ``value_mm``
        through the named parameter. ``name`` is the dimension name you want it
        reachable by (e.g. "width"). Returns the value set, in mm. For full control
        of placement, use ``sw_call`` on AddDimension directly.
        """
        doc = sw_bridge._active_doc()
        # AddDimension2(x, y, z) places a dimension on the current selection at the
        # given annotation location (metres). Use the selection centroid ~ origin.
        disp = doc.AddDimension2(0.0, 0.0, 0.0)
        if disp is None:
            raise SolidWorksError(
                "AddDimension2 returned nothing — is a dimensionable entity selected?"
            )
        # Set the value through the driving parameter, in metres.
        param = doc.Parameter(name) if name else None
        if param is not None:
            param.SystemValue = _mm(value_mm)
            doc.EditRebuild3()
            return {"ok": True, "name": name, "value_mm": float(param.SystemValue) * _MM_PER_M}
        # If the caller did not pre-name it, just report the dimension was added.
        return {"ok": True, "name": name, "note": "dimension added; value set by name failed (rename it or use sw_set_dimension)."}

    @mcp.tool
    def sw_sketch_exit(rebuild: bool = True) -> dict:
        """Close the active sketch (SketchManager.InsertSketch toggles it closed).

        ``rebuild`` True rebuilds afterwards so the sketch is consumed/usable by the
        next feature. Returns ok. Call before creating a feature from the sketch.
        """
        sm = sw_bridge._active_doc().SketchManager
        sm.InsertSketch(True)  # toggling InsertSketch with an open sketch closes it
        if rebuild:
            sw_bridge._active_doc().EditRebuild3()
        return {"ok": True}

    # ---- Features --------------------------------------------------------

    @mcp.tool
    def sw_extrude(depth: float, cut: bool = False, both: bool = False, draft_deg: float = 0.0) -> dict:
        """Extrude the active/selected sketch as a boss (default) or a cut.

        ``depth`` in mm (end condition Blind). ``cut`` True makes it a cut instead
        of a boss. ``both`` True extrudes symmetrically both directions. ``draft_deg``
        adds draft. Wraps FeatureManager.FeatureExtrusion3 with sensible defaults;
        for the full ~25-argument control use ``sw_call`` on FeatureExtrusion3.
        Returns a handle to the created feature. The sketch must be selected/active.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        d = _mm(depth)
        draft = _deg(draft_deg)
        # End condition: Blind (0) one direction, or MidPlane (7) when symmetric.
        t1 = 7 if both else 0
        # FeatureExtrusion3 / FeatureCut3 share the same positional signature:
        #   (Sd, Flip, Dir, T1, T2, D1, D2, Dchk1, Dchk2, Ddir1, Ddir2, Dang1, Dang2,
        #    OffsetReverse1, OffsetReverse2, TranslateSurface1, TranslateSurface2,
        #    Merge, UseFeatScope, UseAutoSelect, T0, StartCondition, FlipStartOffset).
        # cut=True routes to the dedicated cut entry point so the flag does real work.
        method = "FeatureCut3" if cut else "FeatureExtrusion3"
        fn = getattr(fm, method, None)
        if fn is None:
            raise SolidWorksError(
                f"{method} not found on this SolidWorks. Use sw_call with the "
                "extrude/cut method your version exposes."
            )
        feat = fn(
            True, False, False, t1, 0, d, d, False, False, False, False,
            draft, draft, False, False, False, False, True, True, True, 0, 0.0, False,
        )
        if feat is None:
            raise SolidWorksError(
                f"{method} returned nothing. Ensure a closed, selected sketch is the "
                "profile (and, for a cut, that it cuts existing material)."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_revolve(angle_deg: float = 360.0, cut: bool = False) -> dict:
        """Revolve the active/selected sketch about a selected axis as a boss or cut.

        Select the profile sketch AND the axis of revolution first. ``angle_deg`` is
        the revolve angle. ``cut`` True makes a revolve-cut. Wraps
        FeatureManager.FeatureRevolve2. Returns a handle to the feature. For full
        control use ``sw_call`` on FeatureRevolve2.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        a = _deg(angle_deg)
        # FeatureRevolve2(SingleDir, IsSolid, IsThin, IsCut, ReverseDir, BothDirUpToSame,
        #   Dir1Type, Dir2Type, Dir1Angle, Dir2Angle, OffsetReverse1, OffsetReverse2,
        #   OffsetDistance1, OffsetDistance2, ThinType, ThinThickness1, ThinThickness2,
        #   Merge, UseFeatScope, UseAutoSelect). Dir1Type 0 -> blind angle.
        feat = fm.FeatureRevolve2(
            True, True, False, bool(cut), False, False, 0, 0, a, 0.0,
            False, False, 0.0, 0.0, 0, 0.0, 0.0, True, True, True,
        )
        if feat is None:
            raise SolidWorksError(
                "FeatureRevolve2 returned nothing. Select the profile sketch and a "
                "revolution axis first."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_loft(cut: bool = False) -> dict:
        """Loft through the currently selected profiles (boss by default).

        Select two or more profile sketches/contours in order first. ``cut`` True
        lofts as a cut. Wraps FeatureManager.InsertProtrusionBlend2 (boss) /
        InsertCutBlend (cut) with defaults. Returns a feature handle. For guide
        curves and options use ``sw_call``.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        if cut:
            feat = fm.InsertCutBlend(False, False, False, 1, 0, 0.0, 0.0, 0.0, 0.0,
                                     True, True, True, 0.0, 0.0, 0.0, True, True, True)
        else:
            # InsertProtrusionBlend2(Closed, KeepTangency, ForceNonRational, TessTol,
            #   StartMatchingType, EndMatchingType, StartTangentLength, EndTangentLength,
            #   StartTangentDir, EndTangentDir, ... ) — defaults give a simple loft.
            feat = fm.InsertProtrusionBlend2(
                False, True, False, 1, 0, 0, 0.0, 0.0, 0.0, 0.0,
                True, True, True, 0.0, 0.0, 0.0, True, True, True,
            )
        if feat is None:
            raise SolidWorksError(
                "Loft returned nothing. Select 2+ profiles (in order) first; for "
                "advanced options use sw_call on InsertProtrusionBlend2."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_sweep(cut: bool = False) -> dict:
        """Sweep the selected profile along the selected path (boss by default).

        Select the profile sketch and the path sketch first. ``cut`` True sweeps as
        a cut. Wraps FeatureManager.InsertProtrusionSwept4 / InsertCutSwept4 with
        defaults. Returns a feature handle. For twist/guide options use ``sw_call``.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        # (Propagate, Cut, KeepTangency, ForceNonRational, Frame, TwistCtrlOption,
        #  KeepNormalConstant, UseAutoSelect, Merge, UseFeatScope, ...).
        method = "InsertCutSwept4" if cut else "InsertProtrusionSwept4"
        fn = getattr(fm, method, None)
        if fn is None:
            raise SolidWorksError(
                f"{method} not found on this SolidWorks. Use sw_call with the sweep "
                "method your version exposes (InsertProtrusionSwept3/4)."
            )
        feat = fn(False, False, True, False, 0, 0, False, True, 0, True, True, False, False, False, 0, 0.0)
        if feat is None:
            raise SolidWorksError("Sweep returned nothing. Select a profile and a path sketch first.")
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_fillet(radius: float) -> dict:
        """Add a constant-radius fillet to the currently selected edges/faces.

        Select the edges or faces first (``sw_select_by_id`` with type 'EDGE' /
        'FACE', append=True for more). ``radius`` in mm. Wraps
        FeatureManager.FeatureFillet3 (constant size). Returns a feature handle.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        r = _mm(radius)
        # FeatureFillet3(Options, R, Rho?, ..., radii arrays). The simple constant
        # form: FeatureFillet(Options, R1) historically; FeatureFillet3 needs arrays.
        # Use the widely-supported FeatureFillet for a single constant radius.
        feat = fm.FeatureFillet(195, r, 0, 0, None, None, None)  # 195 = default fillet options bitmask
        if feat is None:
            raise SolidWorksError(
                "FeatureFillet returned nothing. Select edges/faces first; for "
                "variable/face fillets use sw_call on FeatureFillet3."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_chamfer(distance: float, angle_deg: float = 45.0) -> dict:
        """Add a distance-angle chamfer to the currently selected edges.

        Select the edges first. ``distance`` in mm, ``angle_deg`` the chamfer angle.
        Wraps FeatureManager.InsertFeatureChamfer (distance-angle type). Returns a
        feature handle.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        # InsertFeatureChamfer(Width, Angle, Flip, OtherWidth, VertexChamfer,
        #   Type, ...). Type 0 -> angle-distance.
        feat = fm.InsertFeatureChamfer(
            4, 0, _mm(distance), _deg(angle_deg), 0.0, 0.0, 0.0, 0.0
        )
        if feat is None:
            raise SolidWorksError(
                "InsertFeatureChamfer returned nothing. Select edges first; for the "
                "full chamfer API use sw_call."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_hole(diameter: float, depth: float) -> dict:
        """Create a simple cylindrical hole on the currently selected face/point.

        Select the target planar face (or a sketch point on it) first; SimpleHole2
        places the hole at that selection. ``diameter`` and ``depth`` in mm. For a
        precise centre, pre-select a sketch point with ``sw_select_by_id``. For
        counterbores/countersinks/threads use the Hole Wizard via ``sw_call`` on
        HoleWizard5. Returns a feature handle.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        # SimpleHole2(Depth, Diameter, NamedView, Reverse, BothDir) acts on the
        # current selection (face or sketch point).
        feat = fm.SimpleHole2(_mm(depth), _mm(diameter), 0, "", False, False)
        if feat is None:
            raise SolidWorksError(
                "SimpleHole2 returned nothing. Select a planar face (or a sketch "
                "point on it) first; for positioned/threaded holes use sw_call on "
                "HoleWizard5."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_linear_pattern(
        count1: int, spacing1: float, count2: int = 1, spacing2: float = 0.0
    ) -> dict:
        """Linear-pattern the currently selected feature(s) along one or two directions.

        Select the seed feature(s) AND a direction edge/axis first (and a 2nd edge
        for the 2nd direction). ``count1``/``spacing1`` (mm) define direction 1;
        ``count2``/``spacing2`` direction 2 (count2=1 -> single direction). Wraps
        FeatureManager.FeatureLinearPattern4. Returns a feature handle.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        two_dir = count2 > 1
        # FeatureLinearPattern4(Num1, Spacing1, Num2, Spacing2, FlipDir1, FlipDir2,
        #   Dir1Name, Dir2Name, GeometryPattern, VaryInstance?, ...). Use defaults.
        feat = fm.FeatureLinearPattern4(
            int(count1), _mm(spacing1), int(count2), _mm(spacing2),
            False, False, "NULL", "NULL", False, two_dir, False, False, False, False, 0,
        )
        if feat is None:
            raise SolidWorksError(
                "FeatureLinearPattern4 returned nothing. Select the seed feature and "
                "a direction reference first."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    @mcp.tool
    def sw_circular_pattern(count: int, angle_deg: float = 360.0, equal_spacing: bool = True) -> dict:
        """Circular-pattern the currently selected feature(s) about a selected axis.

        Select the seed feature(s) AND the axis first. ``count`` instances over
        ``angle_deg`` (use 360 with ``equal_spacing`` for a full ring). Wraps
        FeatureManager.FeatureCircularPattern5. Returns a feature handle.
        """
        doc = sw_bridge._active_doc()
        fm = doc.FeatureManager
        # FeatureCircularPattern5(Num, Spacing, FlipDir, AxisName?, GeometryPattern,
        #   EqualSpacing, VaryInstance, ...). Spacing is total angle when EqualSpacing.
        feat = fm.FeatureCircularPattern5(
            int(count), _deg(angle_deg), False, "NULL", False, bool(equal_spacing),
            False, False, False, False, 0, 0, 0,
        )
        if feat is None:
            raise SolidWorksError(
                "FeatureCircularPattern5 returned nothing. Select the seed feature "
                "and an axis first."
            )
        return {"ok": True, "handle": core.register_object(feat, kind="feat")}

    # ---- Drawing ---------------------------------------------------------

    @mcp.tool
    def sw_add_sheet(name: str = "", paper_size: int = 12, scale1: float = 1.0, scale2: float = 1.0) -> dict:
        """Add a new sheet to the active drawing (DrawingDoc.NewSheet4).

        ``name`` optional sheet name; ``paper_size`` a swDwgPaperSizes_e value;
        ``scale1``:``scale2`` the sheet scale ratio. Returns ok. The active document
        must be a drawing.
        """
        doc = sw_bridge._active_doc()
        ok = doc.NewSheet4(
            name, int(paper_size), 0.0, 0.0, float(scale1), float(scale2),
            False, None, 0.0, 0.0, "", 0.0, 0.0,
        )
        if not ok:
            raise SolidWorksError("NewSheet4 failed. Is the active document a drawing?")
        return {"ok": True, "sheet": name or "(unnamed)"}

    @mcp.tool
    def sw_add_view(model_path: str, view: str = "Front", x: float = 100.0, y: float = 100.0) -> dict:
        """Place a named model view of ``model_path`` on the active drawing sheet.

        ``model_path`` is the .sldprt/.sldasm to detail. ``view`` is a named
        orientation: Front/Top/Right/Left/Bottom/Back/Isometric. (x,y) is the view
        centre on the sheet in mm. Wraps DrawingDoc.CreateDrawViewFromModelView3.
        Returns a handle to the drawing view. Use ``sw_add_projected_view`` to
        derive more views from it.
        """
        doc = sw_bridge._active_doc()
        orient_map = {
            "front": "*Front", "top": "*Top", "right": "*Right", "left": "*Left",
            "bottom": "*Bottom", "back": "*Back", "isometric": "*Isometric", "iso": "*Isometric",
        }
        orient = orient_map.get(view.lower())
        if orient is None:
            raise SolidWorksError(f"Unknown view '{view}'. Known: {sorted(orient_map)}.")
        view_obj = doc.CreateDrawViewFromModelView3(model_path, orient, _mm(x), _mm(y), 0.0)
        if view_obj is None:
            raise SolidWorksError(
                f"CreateDrawViewFromModelView3 failed for '{model_path}'. Check the "
                "path and that the active doc is a drawing."
            )
        return {"ok": True, "handle": core.register_object(view_obj, kind="view")}

    @mcp.tool
    def sw_add_projected_view(x: float, y: float) -> dict:
        """Project a new view from the currently selected drawing view at (x,y) mm.

        Select a parent drawing view first (``sw_select_by_id`` type 'DRAWINGVIEW',
        or it uses the active view). The projection direction is inferred from the
        placement offset (right/left/up/down). Wraps
        DrawingDoc.CreateUnfoldedViewAt3. Returns a handle to the new view.
        """
        doc = sw_bridge._active_doc()
        view_obj = doc.CreateUnfoldedViewAt3(_mm(x), _mm(y), 0.0, False)
        if view_obj is None:
            raise SolidWorksError(
                "CreateUnfoldedViewAt3 failed. Select/activate a parent drawing view first."
            )
        return {"ok": True, "handle": core.register_object(view_obj, kind="view")}

    @mcp.tool
    def sw_add_section_view(x: float, y: float, label: str = "A") -> dict:
        """Create a section view from a section line on the selected parent view.

        Draw the section line as a sketch line on the parent view and select it
        first, then call this; (x,y) mm is where the section view is placed.
        ``label`` is the section letter. Wraps DrawingDoc.CreateSectionViewAt5.
        Returns a handle to the section view. For cut options use ``sw_call``.
        """
        doc = sw_bridge._active_doc()
        view_obj = doc.CreateSectionViewAt5(
            _mm(x), _mm(y), 0.0, label, 0, None, 0.0, False
        )
        if view_obj is None:
            raise SolidWorksError(
                "CreateSectionViewAt5 failed. Select a section line (sketch segment "
                "on the parent view) first."
            )
        return {"ok": True, "handle": core.register_object(view_obj, kind="view")}

    @mcp.tool
    def sw_add_detail_view(
        cx: float, cy: float, radius: float, px: float, py: float, label: str = "B", scale: float = 2.0
    ) -> dict:
        """Create a detail view from a detail circle on the selected parent view.

        (cx,cy) is the detail-circle centre and ``radius`` its size, on the parent
        view; (px,py) is where the detail view is placed; all mm. ``label`` is the
        detail letter and ``scale`` its magnification. The wrapper sketches the
        detail circle, selects it, and calls DrawingDoc.CreateDetailViewAt4. Returns
        a handle to the detail view.
        """
        doc = sw_bridge._active_doc()
        # Sketch the detail circle on the active (parent) view and select it.
        doc.SketchManager.CreateCircleByRadius(_mm(cx), _mm(cy), 0.0, _mm(radius))
        # CreateDetailViewAt4(x, y, z, style, label, scale1, scale2, labelText,
        #   nameView, fullOutline, jagged, hidden, ...).
        view_obj = doc.CreateDetailViewAt4(
            _mm(px), _mm(py), 0.0, 1, float(scale), 1.0, label, 2, False, False, False, 0.0, 0.0,
        )
        if view_obj is None:
            raise SolidWorksError(
                "CreateDetailViewAt4 failed. Ensure a parent view is active and the "
                "detail circle was created on it."
            )
        return {"ok": True, "handle": core.register_object(view_obj, kind="view")}

    @mcp.tool
    def sw_insert_model_dimensions() -> dict:
        """Import the model's dimensions into the selected drawing view.

        Select (or activate) the target drawing view first. Wraps
        ModelDocExtension.InsertModelAnnotations3 to pull marked-for-drawing
        dimensions. Returns the count inserted (when SolidWorks reports it).
        """
        doc = sw_bridge._active_doc()
        # InsertModelAnnotations3(Option, Types, AllViews, DuplicateDims,
        #   HiddenAnnotations, UseDisplayInstance). Types bit 1 -> dimensions.
        res = doc.Extension.InsertModelAnnotations3(0, 1, True, False, False, False)
        count = len(res) if isinstance(res, (list, tuple)) else (res or 0)
        return {"ok": True, "inserted": count}

    @mcp.tool
    def sw_add_note(text: str, x: float, y: float) -> dict:
        """Add a free text note to the active drawing sheet at (x,y) mm.

        Wraps IModelDoc2.InsertNote + Note.SetText / position. Returns a handle to
        the note annotation. (x,y) is the note anchor on the sheet.
        """
        doc = sw_bridge._active_doc()
        note = doc.InsertNote(text)
        if note is None:
            raise SolidWorksError("InsertNote returned nothing.")
        ann = note.GetAnnotation()
        if ann is not None:
            ann.SetPosition(_mm(x), _mm(y), 0.0)
        return {"ok": True, "handle": core.register_object(note, kind="note")}

    @mcp.tool
    def sw_add_balloon() -> dict:
        """Attach a BOM balloon to the currently selected edge/face of a drawing view.

        Select the component edge/face in the view first. Wraps
        IModelDocExtension/Note balloon creation via Note.SetBomBalloonText through
        InsertBOMBalloon2. Returns a handle to the balloon note. For style/stacking
        use ``sw_call``.
        """
        doc = sw_bridge._active_doc()
        note = doc.InsertBOMBalloon2(
            0, 0, 1, 0, 0, 0, 0, "", 0.0, 0.0, 0.0
        )
        if note is None:
            raise SolidWorksError(
                "InsertBOMBalloon2 returned nothing. Select a component edge/face in "
                "a drawing view first."
            )
        return {"ok": True, "handle": core.register_object(note, kind="balloon")}

    @mcp.tool
    def sw_set_titleblock(field: str, value: str) -> dict:
        """Set a title-block / custom property field on the active document.

        ``field`` is a custom-property name the title block references (e.g.
        "Title", "DrawnBy", "Number"); ``value`` is the text. Wraps
        CustomPropertyManager.Add3/Set so the title block (which is usually linked
        to custom properties) updates on rebuild. Returns ok.
        """
        doc = sw_bridge._active_doc()
        cpm = doc.Extension.CustomPropertyManager("")
        # Add3(Name, Type, Value, Option). Type 30 -> swCustomInfoText.
        cpm.Add3(field, 30, value, 1)  # 1 -> swCustomPropertyReplaceValue
        return {"ok": True, "field": field, "value": value}

    @mcp.tool
    def sw_insert_bom(x: float = 250.0, y: float = 200.0, template: str = "") -> dict:
        """Insert a Bill of Materials table on the active drawing at (x,y) mm.

        Select (or activate) a drawing view of the assembly first. ``template`` is
        an optional .sldbomtbt path (empty -> default). Wraps
        DrawingDoc.InsertBomTable4 / ModelDocExtension.InsertBomTable3. Returns a
        handle to the BOM table.
        """
        doc = sw_bridge._active_doc()
        # InsertBomTable3(TemplateName, X, Y, BomType, Configuration, ...). BomType
        # 2 -> swBomType_PartsOnly; 1 -> TopLevelOnly; 0 -> Indented.
        bom = doc.Extension.InsertBomTable3(template, _mm(x), _mm(y), 1, "", False, 2, "")
        if bom is None:
            raise SolidWorksError(
                "InsertBomTable3 returned nothing. Select an assembly drawing view "
                "first, or pass a valid BOM template."
            )
        return {"ok": True, "handle": core.register_object(bom, kind="bom")}

    @mcp.tool
    def sw_export_drawing(output_path: str) -> dict:
        """Export the active drawing to PDF / DXF / DWG / PNG by file extension.

        ``output_path`` extension selects the format (.pdf/.dxf/.dwg/.png). Reuses
        the bridge's fail-loud export (ClearSelection2 then SaveAs3; verifies the
        file appears). Returns the path written. The active document must be a
        drawing for PDF.
        """
        return {"ok": True, "path": sw_bridge.export(output_path)}

    # ---- Selection -------------------------------------------------------

    @mcp.tool
    def sw_select_by_id(
        name: str, sel_type: str, x: float = 0.0, y: float = 0.0, z: float = 0.0, append: bool = False, mark: int = 0
    ) -> dict:
        """Select an entity by name/type (and optional coordinates) — ModelDocExtension.SelectByID2.

        ``name`` is the entity name (e.g. "Front Plane", "Sketch1") — may be "" when
        selecting purely by coordinates. ``sel_type`` is a SolidWorks selection-type
        string like 'PLANE', 'FACE', 'EDGE', 'VERTEX', 'SKETCH', 'SKETCHSEGMENT',
        'DRAWINGVIEW', 'AXIS', 'COMPONENT'. (x,y,z) in mm pick the entity at a point
        when name is ambiguous. ``append`` True adds to the current selection (for
        multi-select); ``mark`` tags the selection for features that need ordered
        inputs (e.g. sweep profile vs path). Returns whether anything was selected.
        """
        doc = sw_bridge._active_doc()
        ok = doc.Extension.SelectByID2(
            name, sel_type, _mm(x), _mm(y), _mm(z), bool(append), int(mark), None, 0
        )
        if not ok:
            raise SolidWorksError(
                f"SelectByID2 selected nothing for name='{name}', type='{sel_type}'. "
                "Check the name/type and that the entity is visible/loaded."
            )
        return {"ok": True, "selected": True, "name": name, "type": sel_type}

    @mcp.tool
    def sw_clear_selection() -> dict:
        """Clear the current selection set (IModelDoc2.ClearSelection2(True))."""
        sw_bridge._active_doc().ClearSelection2(True)
        return {"ok": True, "cleared": True}

    # =====================================================================
    # TIER-2 — GUI-parity tail
    # =====================================================================

    @mcp.tool
    def sw_run_vba(code: str, module: str = "Module1", proc: str = "main") -> dict:
        """Run arbitrary VBA in the running SolidWorks (full macro-recorder parity).

        ``code`` is SWBasic/VBA source; it is written to a temporary .swb macro and
        executed via ISldWorks.RunMacro2(path, ``module``, ``proc``, ...). The
        procedure ``proc`` in ``module`` is the entry point. Returns the macro's
        ByRef error code (0 on success).

        SAFETY: this executes arbitrary local code inside SolidWorks — the same
        trust level as a user running a macro by hand. Acceptable for local,
        user-invoked automation; do NOT expose this server to untrusted callers.
        SWBasic .swb cannot carry early-bound library references; for that, record a
        .swp in the VBA editor and run it with ``sw_run_macro``.
        """
        return {"ok": True, "error_code": core.run_vba(code, module=module, proc=proc)}

    # Count = every @mcp.tool defined above. Keep in sync if tools are added/removed.
    n_tools = 41
    log.info("SolidWorks advanced tools registered (%d new sw_* tools).", n_tools)
    return n_tools
