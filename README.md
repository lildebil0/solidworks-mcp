# cad-mcp

MCP server for **LLM-driven CAD automation** on [build123d](https://build123d.readthedocs.io/)
(Python code-CAD, OpenCascade/OCCT **B-rep**), with the critical piece a generative
CAD agent needs: **visual feedback** — every build returns a PNG preview so the
model can *see* the geometry instead of generating blind.

MVP scope (from the project brainstorm): parametric part generation, PNG previews
(isometric + orthographic), STEP/STL export, a minimal DFM/design-rule check, and
batch generation. Standard-parts catalog (bd_warehouse) is stubbed with a TODO.

> Status: MVP skeleton with a working core. See **Verification status** at the
> bottom for exactly what has been run vs. what still needs `build123d` installed.

---

## Tools

| Tool | What it does | Returns |
|------|--------------|---------|
| `generate_part(code)` | Run build123d code in the sandbox; the core tool | **PNG preview (image)** + metrics (bbox, size, volume, CoM) + `part_id` |
| `render_views(part_id)` | Isometric + front + top + right views | **PNG image** |
| `export_model(part_id, format, path)` | Write `step` or `stl` to disk | status JSON |
| `run_drc(part_id, min_wall, max_bbox)` | Minimal DFM: volume>0, max size, min-dimension proxy | pass/fail per check |
| `batch_generate(specs)` | Many parts in one call (list of code strings) | per-spec part_id/metrics or error |
| `list_catalog(query)` | bd_warehouse standard parts — **STUB / TODO** | stub note |

**Contract for `generate_part` code:** build your part and bind the final solid to
a variable named **`result`**. Allowed imports: `build123d`, `bd_warehouse`,
`math`/`cmath`/`statistics`/`random`/`itertools`/`functools`. Blocked (loudly):
`os`, `sys`, `subprocess`, `eval`, `exec`, `open`, dunder-attribute escapes, etc.

```python
with BuildPart() as p:
    Box(40, 30, 10)
    with Locations((0, 0)):
        Hole(radius=4)
result = p.part
```

---

## Install

Requires **Python 3.12–3.14** (3.12 recommended). The heavy dependency is
`cadquery-ocp` (the OCCT binding pulled in by build123d); prebuilt Windows/macOS/Linux
wheels exist for CPython 3.10–3.14.

### With uv (recommended)

```powershell
cd C:\Users\<you>\Desktop\cad-mcp
uv venv --python 3.12              # create venv with a known-good interpreter
uv pip install -e .                # install cad-mcp + deps (build123d, fastmcp, matplotlib)
# optional standard-parts library and test deps:
uv pip install -e ".[warehouse,dev]"
```

### With pip / venv

```powershell
cd C:\Users\<you>\Desktop\cad-mcp
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -U pip
python -m pip install -e .
```

> If `cadquery-ocp` has no wheel for your exact Python, use Python 3.12 (widest
> wheel coverage). build123d cannot run without it.

---

## Run the server

```powershell
# from the project venv:
python -m cad_mcp.server      # stdio transport (what MCP clients spawn)
# or via the console script:
cad-mcp
```

It speaks MCP over **stdio** — there is no port; the MCP client launches the
process and talks over stdin/stdout.

### Quick standalone check (no MCP client)

```powershell
python examples\plate_with_holes.py   # builds the demo part, writes STEP + STL, prints metrics
```

---

## Register in Claude Code / an MCP client

Use the venv's Python so build123d/OCP resolve. Replace the path with your venv.

### Claude Code (CLI)

```powershell
claude mcp add cad-mcp -- C:\Users\<you>\Desktop\cad-mcp\.venv\Scripts\python.exe -m cad_mcp.server
```

### Or edit the MCP config JSON directly

Claude Code project config (`.mcp.json`) or a client's `mcpServers` block:

```json
{
  "mcpServers": {
    "cad-mcp": {
      "command": "C:\\Users\\<you>\\Desktop\\cad-mcp\\.venv\\Scripts\\python.exe",
      "args": ["-m", "cad_mcp.server"]
    }
  }
}
```

On macOS/Linux the command is `.venv/bin/python` instead of
`.venv\Scripts\python.exe`. After adding it, restart the client and confirm the
`cad-mcp` tools appear.

---

## Example calls (what the agent sends)

Generate a plate, see it, check it, export it:

```jsonc
// generate_part
{ "code": "with BuildPart() as p:\n    Box(40, 30, 10)\n    with Locations((0,0)):\n        Hole(radius=4)\nresult = p.part" }
// -> image (PNG) + { part_id: "part_1", metrics: { size:{x:40,y:30,z:10}, volume: ... } }

// render_views  -> 4-up PNG
{ "part_id": "part_1" }

// run_drc
{ "part_id": "part_1", "min_wall": 1.0, "max_bbox": 500 }

// export_model
{ "part_id": "part_1", "format": "step", "path": "C:\\tmp\\plate.step" }
```

Batch:

```jsonc
{ "specs": [
    "result = Box(10,10,10)",
    "result = Cylinder(radius=5, height=20)"
] }
```

---

## SolidWorks interop (optional)

An **optional** COM bridge exposes a running SolidWorks as `sw_*` tools, for the
jobs that need SolidWorks itself rather than build123d: open/save native
`.sldprt/.sldasm/.slddrw`, export STEP, rebuild, read/write a named driving
dimension, list/activate configurations, and run a prebuilt VBA macro. The
build123d core stays the default; SolidWorks is off unless you turn it on.

**Requirements:** Windows + an installed, **licensed, running** SolidWorks
(2021–2025+). It is **not headless** — like every SolidWorks COM integration it
drives the desktop GUI, so a SolidWorks instance must be open (or let
`sw_connect(launch_if_needed=True)` start one). The base `pip install -e .` does
**not** pull in `pywin32`; the core remains light and cross-platform.

**Enable it (two steps):**

```powershell
# 1) install the optional extra (adds pywin32 on Windows only):
pip install -e ".[solidworks]"
# 2) opt in via env flag, then run the server:
$env:CAD_MCP_ENABLE_SOLIDWORKS = "1"
python -m cad_mcp.server
```

Without the flag (or without `pywin32`), the server starts normally and the
`sw_*` tools are simply not registered — no crash. With the flag set but no
SolidWorks running, the tools **are** registered and a real call fails loud with
a clear `SolidWorks not available` error (by design — no silent fallback).

| Tool | What it does |
|------|--------------|
| `sw_connect(launch_if_needed=False)` | Attach to (or optionally launch) SolidWorks; returns its revision |
| `sw_open(filepath)` | Open a native part/assembly/drawing |
| `sw_save(filepath=None)` | Save in place, or Save As to a path |
| `sw_close(save_first=False)` | Close the active document |
| `sw_export_step(output_path)` | Export the active model to STEP (build123d ↔ SolidWorks) |
| `sw_rebuild(force=False)` | EditRebuild3 / ForceRebuild3 |
| `sw_get_dimension(name)` | Read a named dimension in mm (e.g. `D1@Sketch1`) |
| `sw_set_dimension(name, value_mm, do_rebuild=True)` | Set a named dimension and rebuild |
| `sw_list_configurations()` | List configuration names |
| `sw_activate_configuration(name)` | Activate a configuration |
| `sw_run_macro(macro_path, module_name, procedure_name)` | Run a prebuilt VBA macro |

> **COM signature accuracy (note).** The bridge uses late binding
> (`win32com.client.Dispatch`), which is enough for these methods. For exact
> early-bound signatures (complex ByRef structs / overloads), generate a typed
> wrapper from the official **SolidWorks Type Library** with pywin32 makepy —
> `python -m win32com.client.makepy "SOLIDWORKS <ver> Type Library"` (or
> `win32com.client.gencache.EnsureModule(...)`). The TLB plus
> [help.solidworks.com](https://help.solidworks.com/) (API Help) are the legal,
> sufficient sources. **Reverse-engineering** the SolidWorks binaries (Ghidra,
> etc.) is **not** used and is **not** needed — Dassault Systèmes' EULA forbids
> it, and the TLB + API Help fully cover the signatures.

See `NOTICE` for third-party attribution (the bridge is original code; API
signatures and patterns were informed by two MIT-licensed reference projects).

---

## Project layout

```
cad-mcp/
├── pyproject.toml            # deps, entry-point (cad-mcp = cad_mcp.server:main)
├── README.md
├── src/cad_mcp/
│   ├── server.py             # FastMCP server: declares tools, wraps PNG -> image content
│   ├── tools.py              # tool logic + in-process part registry + metrics + DRC
│   ├── render.py             # HLR PNG previews (iso + 3 ortho), headless matplotlib
│   ├── sandbox.py            # AST whitelist: blocks os/sys/subprocess/eval/open/dunder
│   ├── sw_tools.py           # OPTIONAL: sw_* FastMCP wrappers (gated by env + pywin32)
│   └── solidworks_bridge.py  # OPTIONAL: SolidWorks COM bridge (lazy pywin32, fail-loud)
├── examples/
│   └── plate_with_holes.py   # parametric demo part (also runnable standalone)
└── tests/
    └── test_smoke.py         # end-to-end: generate -> render -> drc -> export; sandbox gate
```

---

## Security note

`generate_part` executes model-authored Python. The AST whitelist
(`sandbox.py`) rejects dangerous imports/builtins/dunder access *before*
execution and runs with a restricted builtins namespace. This is a deny-by-default
static gate, **not** a full security boundary on its own. For multi-user or
untrusted deployment, add OS-level isolation (separate worker process, execution
timeout, no network) — see the TODOs.

## TODO before production

- **OS-level sandbox isolation**: run generated code in a separate process with a
  hard timeout and no network (the AST gate is in-process today).
- **Real DFM**: true minimum wall thickness (medial axis / ray casting), overhang
  angle for FDM, clearance/interference between solids — port from `cad-khana`.
- **bd_warehouse catalog**: wire `list_catalog` to real part generators (gears,
  flanges, bearings, fasteners).
- **Session persistence / limits**: the part registry is in-memory and resets on
  restart; add eviction/limits if sessions grow.
- **SolidWorks interop**: the optional COM bridge ships now (see *SolidWorks
  interop (optional)* above); it needs a Windows machine with a running,
  licensed SolidWorks to exercise the `sw_*` tools against live geometry.
```
