# Full SolidWorks API coverage through MCP

This document describes the `sw_*` tool architecture that gives an MCP client
(an LLM, or any caller) access to the **entire SolidWorks COM API**, plus the two
GUI-parity escape hatches (`sw_capture`, `sw_run_vba`). It covers the design, the
makepy bootstrap for early binding, the safety model, and a worked end-to-end
example that builds a part **and** its drawing entirely through MCP tools.

> **Live requirement.** SolidWorks COM is STA and **not headless**. Every `sw_*`
> call that reaches COM needs a **running, licensed SolidWorks on Windows**.
> Registering the tools does not launch SolidWorks; call `sw_connect` first. The
> Python logic (handle registry, marshaling, enum resolution, error mapping) is
> unit-tested with mocked COM and runs anywhere, but *actually* creating geometry
> is a live operation you run on your SolidWorks machine.

---

## Architecture

Three tiers. Everything ultimately funnels through the **Tier-0 generic core**,
so the whole API is reachable even for methods no wrapper covers.

```
            ┌─────────────────────────────────────────────────────────┐
  TIER-2    │  sw_run_vba         (arbitrary VBA via RunMacro2)        │
            ├─────────────────────────────────────────────────────────┤
  TIER-1    │  sketch / feature / drawing / select / new-doc wrappers │
            │  (thin: each resolves a COM object + calls ONE method)   │
            ├─────────────────────────────────────────────────────────┤
  TIER-0    │  sw_call  sw_get_prop  sw_set_prop  sw_enum              │
  (core)    │  sw_handles  sw_release  sw_binding_info  sw_capture     │
            │  ── object-handle registry + reflective COM dispatch ──  │
            └─────────────────────────────────────────────────────────┘
                              │ win32com (pywin32)
                              ▼
                     running SolidWorks (COM, STA)
```

Code map:

| File | Role |
|------|------|
| `src/solidworks_mcp/sw_core.py` | Tier-0 COM core: handle registry, `call`/`get_prop`/`set_prop`, `resolve_enum`, `capture`, `run_vba`, binding detection. No FastMCP. |
| `src/solidworks_mcp/sw_advanced_tools.py` | The `@mcp.tool` adapters for Tier-0/1/2. Thin — each delegates to `sw_core` / the bridge. |
| `src/solidworks_mcp/solidworks_bridge.py` | Pre-existing COM bridge (connect, open/save, dimensions, export, rebuild, configs, macros). The core reuses its single `_app` connection. |
| `src/solidworks_mcp/sw_tools.py` | Registers the original 11 `sw_*` tools, then calls `register_advanced_solidworks_tools`. |

### Object-handle registry (the key idea)

The SolidWorks API is thousands of methods, and almost every interesting one
*returns another COM object* (`ISldWorks` → `IModelDoc2` → `IFeatureManager` →
`IFeature` …). Rather than wrap each method, the core keeps live COM objects in a
process-global dict keyed by short string ids:

- Root handle **`"app"`** = `ISldWorks` (the same instance the bridge connected to).
- Other ids are namespaced by kind + counter: `"doc:1"`, `"feat:2"`, `"sketch:3"`,
  `"view:4"`, …
- **Any** method that returns a COM object auto-registers it and hands back its id.
- `sw_handles()` lists `{id: type_label}`; `sw_release(id)` drops one. Unknown or
  stale ids fail loud. The registry resets when the server restarts.

### Reflective invocation — `sw_call`

`sw_call(handle, method, args=[])` invokes **any** method by name:

1. Resolve `handle` to its live COM object (fail loud if unknown).
2. Marshal `args`: an element that is a registered handle id — or the explicit
   `{"$handle": "<id>"}` wrapper — is resolved to its live COM object; lists
   become VARIANT arrays; scalars pass through.
3. Invoke via win32com.
4. If the return is a COM object, register it and return `{"ok": true, "handle":
   "<new id>", "type": …}`; otherwise return `{"ok": true, "value": <json>,
   "type": …}` (tuples are JSON-ified; nested COM objects become `{"$handle": …}`).

`sw_get_prop` / `sw_set_prop` do the same for COM **properties** (many SW members
are properties, e.g. `ActiveDoc`, `SketchManager`, `Visible`). `sw_enum(name)`
resolves a `swconst` constant (e.g. `swDocPART` → 1) to pass where the API wants
an enum.

**This pair alone exposes the entire API.** The Tier-1 wrappers exist only so the
common 80% reads naturally; each one resolves the right COM object and makes a
single `sw_call`-style invocation underneath. When a wrapper's fixed signature
does not fit your SolidWorks version, drop to `sw_call` with the exact method and
arguments from the [API Help](https://help.solidworks.com/).

### Late binding by default; early binding when available

`sw_call` uses win32com **dynamic dispatch** (`win32com.client.Dispatch` returns a
`CDispatch` resolving members at runtime through `IDispatch::Invoke`). So the core
runs on **any** machine with a running SolidWorks **without** first running makepy.

If makepy *has* been run (a gencache wrapper exists), win32com transparently uses
the faster early-bound path **and marshals ByRef out-parameters correctly** — which
matters because the SW API uses ByRef out-params heavily. `sw_binding_info()`
reports which mode is live and whether the full `swconst` set is loaded.

---

## makepy bootstrap (early binding for ByRef accuracy)

Late binding is enough for the vast majority of calls. Generate a typed wrapper
when you hit a method whose **ByRef out-array** parameters do not marshal under
late binding.

From your project venv, generate the wrapper for your installed SolidWorks:

```powershell
# Interactive picker (choose "SOLIDWORKS <year> Type Library"):
python -m win32com.client.makepy -i

# Or directly by library name:
python -m win32com.client.makepy "SOLIDWORKS 2025 Type Library"
```

Or at runtime (no shell step):

```python
import win32com.client as w
# EnsureModule(TypeLibGUID, lcid, major, minor) — the SW TLB GUID + version.
w.gencache.EnsureModule("{83A33D31-27C5-11CE-BFD4-00400513BB57}", 0, 23, 0)
```

After makepy runs, `win32com.client.constants` is populated (so `sw_enum` resolves
the **full** `swconst` set, not just the curated fallback), and `sw_binding_info()`
reports `early_binding: true`.

**Which call shapes really need makepy?** Methods that return data through ByRef
out-parameters / out-arrays — e.g. selection and mass-property queries, some
`Get...` calls that fill an array argument, and the `errors`/`warnings` out-params
on `OpenDoc6` / `SaveAs3`. (The bridge already handles the latter two under late
binding via an explicit `VARIANT(VT_BYREF|VT_I4)`; for arbitrary ByRef out-arrays
reached through `sw_call`, early binding is the reliable route.) Pure in-params and
COM-object returns — the bulk of sketch/feature/drawing creation — work fine
late-bound.

Sources for signatures (legal and sufficient): the **SolidWorks Type Library**
(ships with SolidWorks) and the official **[API Help](https://help.solidworks.com/)**.
Reverse-engineering the SolidWorks binaries is neither used nor needed.

---

## `sw_capture` — see the model/drawing

`sw_capture(width=1600, height=1200)` screenshots the **active** document's
graphics view (for a drawing, the active sheet) via `IModelDoc2.SaveBMP`, converts
it to PNG, and returns it as MCP **image content** (`Image(...).to_image_content()`).
Without it the model edits blind; call it after building geometry or placing a
drawing view to verify visually. The temp BMP is deleted after conversion.

---

## `sw_run_vba` — full macro-recorder parity (Tier-2)

`sw_run_vba(code, module="Module1", proc="main")` writes the provided VBA source
to a temporary **`.swb`** (SWBasic — the SolidWorks-runnable plain-text macro
format) and runs it via `ISldWorks.RunMacro2(path, module, proc, …)`. The named
`proc` in `module` is the entry point; the temp file is deleted after the run; the
ByRef error code is returned (0 = success).

This is the GUI-parity tail: anything you can record in the SolidWorks VBA editor,
you can run here.

> **SWBasic limitation.** `.swb` macros are late-bound and **cannot carry
> early-bound library references**. For code that needs typed references, record a
> `.swp` in the VBA editor and run it with the existing `sw_run_macro` tool.

---

## Safety note

- **`sw_run_vba` is arbitrary local code execution** inside the running SolidWorks
  process — the same trust level as a user running a macro by hand. That is the
  intended capability for **local, user-invoked desktop automation**. Do **not**
  expose this MCP server to untrusted or remote callers. There is no sandbox here
  (unlike the build123d `generate_part` AST gate); it is full COM/VBA access to
  your machine and your open documents.
- `sw_call` / `sw_set_prop` likewise can invoke **any** SolidWorks operation,
  including destructive ones (delete bodies, overwrite files via `SaveAs`). Treat
  the server as you would the SolidWorks GUI itself.
- All `sw_*` tools register by default wherever pywin32 imports; set
  `SOLIDWORKS_MCP_DISABLE=1` to expose only the build123d surface.

---

## Worked example — build a part **and** its drawing through MCP

A bracket-style plate: a 100×60×10 mm block, a 20 mm hole, then a drawing with a
front view, imported dimensions, a note, and a PDF export. Each step is one tool
call; `value_mm` everywhere is millimetres (the wrappers convert to metres).

> This is the **LIVE acceptance** sequence — run it against a running SolidWorks.
> Tool arguments are shown as JSON (what an MCP client sends).

```jsonc
// 0. Attach to SolidWorks (launch it if not already open).
sw_connect            { "launch_if_needed": true }          // -> "33.x.0"

// --- PART -------------------------------------------------------------------
// 1. New part from the user's default template -> a doc handle.
sw_new_part           {}                                     // -> { handle: "doc:1" }

// 2. Sketch the outer rectangle on the Front plane.
sw_sketch_start       { "plane": "Front" }                   // -> { handle: "sketch:1" }
sw_sketch_rect        { "x1": 0, "y1": 0, "x2": 100, "y2": 60 }
sw_sketch_exit        {}

// 3. Extrude the rectangle 10 mm as a boss.
//    (The just-exited sketch is the active selection.)
sw_extrude            { "depth": 10 }                         // -> { handle: "feat:1" }

// 4. A 20 mm through-hole: sketch a circle on the top face, then cut-extrude it.
//    Select the top face by a point on it (mm), then sketch on it.
sw_select_by_id       { "name": "", "sel_type": "FACE", "x": 50, "y": 30, "z": 10 }
sw_sketch_start       { "plane": "selected" }                // sketch on the selected face
sw_sketch_circle      { "xc": 50, "yc": 30, "radius": 10 }
sw_sketch_exit        {}
sw_extrude            { "depth": 10, "cut": true }            // through-cut -> { handle: "feat:2" }

// 5. See it. Then save the part.
sw_capture            {}                                      // -> PNG image of the part
sw_save               { "filepath": "C:\\work\\bracket.sldprt" }

// --- DRAWING ----------------------------------------------------------------
// 6. New drawing from the default template.
sw_new_drawing        {}                                     // -> { handle: "doc:2" }

// 7. Place a front view of the part on the sheet at (120,150) mm.
sw_add_view           { "model_path": "C:\\work\\bracket.sldprt",
                        "view": "Front", "x": 120, "y": 150 } // -> { handle: "view:1" }

// 8. Project a top view from it, and add an isometric for context.
sw_add_projected_view { "x": 120, "y": 90 }                   // top, projected downward
sw_add_view           { "model_path": "C:\\work\\bracket.sldprt",
                        "view": "Isometric", "x": 230, "y": 150 }

// 9. Import the model dimensions into the selected view, add a title note.
sw_insert_model_dimensions {}
sw_add_note           { "text": "Bracket — material: AL 6061", "x": 60, "y": 30 }
sw_set_titleblock     { "field": "Title", "value": "BRACKET" }

// 10. See the sheet, then export PDF + DXF.
sw_capture            {}                                      // -> PNG image of the drawing sheet
sw_export_drawing     { "output_path": "C:\\work\\bracket.pdf" }
sw_export_drawing     { "output_path": "C:\\work\\bracket.dxf" }
sw_save               { "filepath": "C:\\work\\bracket.slddrw" }
```

### When a wrapper signature does not fit your version

Method signatures (e.g. `FeatureExtrusion3` vs `FeatureExtrusion2`, the exact arg
count of `FeatureCut3`) vary slightly across SolidWorks releases. If a Tier-1
wrapper raises, reach for Tier-0 — look the method up in the API Help and call it
directly. Example: a fully-specified blind boss extrude via `sw_call`:

```jsonc
// Get the part doc's FeatureManager, then call FeatureExtrusion3 with explicit args.
sw_get_prop  { "handle": "doc:1", "prop": "FeatureManager" }   // -> { handle: "obj:9" }
sw_enum      { "name": "swEndCondBlind" }                       // -> { value: 0 }
sw_call      { "handle": "obj:9", "method": "FeatureExtrusion3",
               "args": [true, false, false, 0, 0, 0.01, 0.01,
                        false, false, false, false, 0, 0,
                        false, false, false, false, true, true, true, 0, 0, false] }
// (lengths in metres here, because you are calling the raw API: 0.01 m = 10 mm)
```

> Note the **unit boundary**: Tier-1 wrappers take **millimetres/degrees** and
> convert for you; raw `sw_call` talks to the API directly, so pass **metres/radians**.

---

## Running the (mock-COM) tests

The Python logic is covered by `tests/test_sw_core.py` and
`tests/test_sw_advanced_tools.py` with mocked COM — no SolidWorks needed:

```powershell
uv venv --python 3.12
uv pip install -e ".[solidworks,dev]"
python -m pytest -q
```

These verify the registry, marshaling (including nested handles), dispatch
routing, enum resolution, error mapping, screenshot→PNG, VBA temp-file handling,
and that all tools register additively. They explicitly do **not** assert that a
real part/drawing is produced — that is the live sequence above.
