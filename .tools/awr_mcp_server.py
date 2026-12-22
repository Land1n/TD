"""awr-mcp server source (upstream MIT project efedemirerr/awr-mcp).

Fetched from https://github.com/efedemirerr/awr-mcp as it was at integration
time and kept here inside the workspace so the DSH bundle can launch it without
network access and without writing to the user profile.
"""

# ---8<--- BEGIN src/awr_mcp/server.py (upstream, unmodified) ---8<---
# The server drives a running AWR instance through its COM automation interface
# (ProgID ``AWR.MWOffice``). COM objects are apartment-bound, so every AWR call is
# executed on one dedicated single-threaded-apartment worker thread.
#
# Run:  awr-mcp            (after ``pip install .``)
#   or  python -m awr_mcp

from __future__ import annotations

import asyncio
import contextlib
import io
import json
import math
import os
import time
import traceback
import winreg
from concurrent.futures import ThreadPoolExecutor
from typing import Any

import pythoncom
import win32com.client
import win32process
from mcp.server.mcpserver import MCPServer

# --------------------------------------------------------------------------- #
# COM worker thread and connection
# --------------------------------------------------------------------------- #

_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize)
_state: dict[str, Any] = {"app": None, "py_globals": None}

GRAPH_TYPES = {
    "rectangular": 3,
    "rectangular_complex": 0,
    "polar": 1,
    "smith": 2,
    "tabular": 4,
    "antenna": 5,
    "histogram": 6,
    "3d": 7,
    "constellation": 8,
}

UNIT_MULTIPLIERS = {"hz": 1.0, "khz": 1e3, "mhz": 1e6, "ghz": 1e9}

# Vertical spacing (schematic database units) used when stacking equations.
EQUATION_PITCH = 400
EQUATION_COLUMN_X = -4000


def _unavailable_hint():
    """Explain a refused AWR COM connection (access denied / operation unavailable).

    Returned as text instead of raising, so awr_status still answers and the agent
    can report the exact condition.
    """
    notes = []
    with contextlib.suppress(Exception):
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"AWR.MWOffice\CLSID") as k:
            clsid = winreg.QueryValueEx(k, "")[0]
        notes.append(f"AWR.MWOffice CLSID = {clsid}")
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                            rf"CLSID\{clsid}\LocalServer32") as k:
            exe = winreg.QueryValueEx(k, "")[0]
        notes.append(f"LocalServer32 = {exe}")
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                            rf"CLSID\{clsid}") as k:
            try:
                appid = winreg.QueryValueEx(k, "AppID")[0]
                notes.append(f"AppID = {appid}")
            except OSError:
                pass
    with contextlib.suppress(Exception):
        import subprocess

        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq MWOffice.exe", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, errors="replace", timeout=15,
        ).stdout.strip()
        notes.append(f"MWOffice processes: {out or 'none'}")
    return {
        "connected": False,
        "reason": "COM refused the connection to the running AWR instance: "
                  "GetActiveObject returns 'operation unavailable' and Dispatch "
                  "returns 'access denied (0x80070005)'.",
        "registry_notes": notes,
        "how_to_fix": "Keep AWR running without modal dialogs and let the agent "
                      "process attach to the same Windows session as AWR (same "
                      "privilege level; elevation mismatch or a protected desktop "
                      "blocks COM here).",
    }


def _app():
    """Attach to the running AWR instance (or start one through COM)."""
    app = _state["app"]
    if app is not None:
        try:
            _ = app.Version
            return app
        except Exception:
            _state["app"] = None
    try:
        app = win32com.client.GetActiveObject("AWR.MWOffice")
    except Exception:
        try:
            app = win32com.client.Dispatch("AWR.MWOffice")
        except Exception as e:
            raise RuntimeError(
                "Could not connect to AWR. Start AWR Design Environment, close any "
                "start-up dialog (e.g. 'Check For Update' or license prompts) and try "
                f"again. (COM error: {e})"
            ) from e
    _state["app"] = app
    return app


async def _run(fn, *args, **kwargs):
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_executor, lambda: fn(*args, **kwargs))


def _items(coll):
    """Return a COM collection (1-based) as a Python list."""
    return [coll.Item(i) for i in range(1, coll.Count + 1)]


def _schematic(name: str):
    proj = _app().Project
    if not proj.Schematics.Exists(name):
        names = [s.Name for s in _items(proj.Schematics)]
        raise ValueError(f"Schematic not found: '{name}'. Available: {names}")
    return proj.Schematics.Item(name)


def _graph(name: str):
    proj = _app().Project
    if not proj.Graphs.Exists(name):
        names = [g.Name for g in _items(proj.Graphs)]
        raise ValueError(f"Graph not found: '{name}'. Available: {names}")
    return proj.Graphs.Item(name)


def _element(sch, ref: str):
    """Find an element by full name ('RES.R1'), by ID ('R1') or by index ('#3')."""
    if ref.startswith("#") and ref[1:].isdigit():
        return sch.Elements.Item(int(ref[1:]))
    if sch.Elements.Exists(ref):
        return sch.Elements.Item(ref)
    for el in _items(sch.Elements):
        name = el.Name
        if name.split(".", 1)[-1] == ref or name == ref:
            return el
    names = [e.Name for e in _items(sch.Elements)]
    raise ValueError(f"Element not found: '{ref}'. Elements in schematic: {names}")


def _pin_xy(el, pin: int):
    """Coordinates of a pin. ``pin`` is the 1-based pin order of the element.

    Note: AWR's ``Node.NodeNumber`` is the *net* number, not the pin number.
    """
    nodes = _items(el.Nodes)
    if not 1 <= pin <= len(nodes):
        raise ValueError(f"{el.Name} has {len(nodes)} pins; pin={pin} is invalid")
    n = nodes[pin - 1]
    return n.x, n.y


def _set_params(el, params: dict[str, Any] | None):
    """Numbers are written in SI base units; strings are written as AWR text
    (interpreted in project display units, or as a variable/expression)."""
    if not params:
        return
    for k, v in params.items():
        if not el.Parameters.Exists(k):
            names = [p.Name for p in _items(el.Parameters)]
            raise ValueError(f"{el.Name} has no parameter '{k}'. Parameters: {names}")
        p = el.Parameters.Item(k)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            p.ValueAsDouble = float(v)
        else:
            p.ValueAsString = str(v)


def _describe_element(el, index: int | None = None) -> dict:
    params = {}
    for p in _items(el.Parameters):
        try:
            s = p.ValueAsString
            try:
                d = p.ValueAsDouble
                try:
                    is_number_like = float(s) is not None
                except ValueError:
                    is_number_like = False
                if str(d) == s or (d == 0 and not is_number_like):
                    params[p.Name] = s  # plain text such as an ID, or already SI
                else:
                    params[p.Name] = f"{s}  (SI: {d:g})"
            except Exception:
                params[p.Name] = s  # e.g. frequency-dependent expression
        except Exception:
            params[p.Name] = "?"
    pins = [{"pin": i + 1, "x": n.x, "y": n.y, "net": n.NodeNumber}
            for i, n in enumerate(_items(el.Nodes))]
    info = {"name": el.Name, "x": el.x, "y": el.y, "pins": pins, "parameters": params}
    if index is not None:
        info["ref"] = f"#{index}"
    with contextlib.suppress(Exception):
        info["rotation"] = el.RotationAngle
    with contextlib.suppress(Exception):
        info["enabled"] = bool(el.Enabled)
    return info


def _to_list(v):
    if v is None:
        return []
    if isinstance(v, (list, tuple)):
        return [_to_list(x) if isinstance(x, (list, tuple)) else x for x in v]
    return [v]


def _downsample(xs, ys, max_points):
    n = len(xs)
    if max_points <= 0 or n <= max_points:
        return xs, ys
    step = n / max_points
    idx = sorted({int(i * step) for i in range(max_points)} | {n - 1})
    return [xs[i] for i in idx], [ys[i] for i in idx]


def _frequency_target(schematic: str | None):
    if schematic:
        sch = _schematic(schematic)
        sch.UseProjectFrequencies = False
        return sch.Frequencies
    return _app().Project.Frequencies


def _graph_window(g):
    """Graph-to-drawing coordinate conversion only works while a window is open."""
    caps = []
    for w in _items(_app().Windows):
        with contextlib.suppress(Exception):
            caps.append(w.Caption)
    if not any(c == g.Name or c.startswith(g.Name + ":") for c in caps):
        g.NewWindow()
        time.sleep(0.5)


def _ascii(text: str) -> str:
    """AWR drawing text does not render most non-ASCII characters."""
    repl = {"ε": "e", "λ": "lambda", "Ω": "Ohm", "µ": "u", "μ": "u", "√": "sqrt",
            "·": "*", "→": "->", "≤": "<=", "≥": ">=", "°": " deg", "π": "pi"}
    for k, v in repl.items():
        text = text.replace(k, v)
    return text.encode("ascii", "replace").decode("ascii")


# --------------------------------------------------------------------------- #
# Synchronous implementations (run on the COM thread)
# --------------------------------------------------------------------------- #

def _status():
    app = _app()
    proj = app.Project
    freqs = [f.Value for f in _items(proj.Frequencies)]
    out = {
        "awr_version": app.Version,
        "project_name": proj.Name,
        "project_path": proj.Path,
        "schematics": [s.Name for s in _items(proj.Schematics)],
        "graphs": [g.Name for g in _items(proj.Graphs)],
        "project_frequencies_Hz": {
            "count": len(freqs),
            "first": freqs[0] if freqs else None,
            "last": freqs[-1] if freqs else None,
        },
    }
    with contextlib.suppress(Exception):
        out["dependent_parameters_in_base_units"] = bool(
            proj.Options.Item("DependentParametersInBaseUnits").Value)
    return out


def _new_project(discard_unsaved: bool, si_units_for_variables: bool):
    app = _app()
    proj = app.Project
    has_content = proj.Schematics.Count or proj.Graphs.Count
    if has_content and not proj.Saved and not discard_unsaved:
        raise RuntimeError(
            "The open project has unsaved changes. Save it with awr_save_project "
            "first, or pass discard_unsaved=true to throw them away."
        )
    with contextlib.suppress(Exception):
        proj.Saved = True  # avoid a modal 'save changes?' prompt blocking COM
    app.New("")
    if si_units_for_variables:
        with contextlib.suppress(Exception):
            app.Project.Options.Item("DependentParametersInBaseUnits").Value = True
    return _status()


def _open_project(path: str):
    app = _app()
    with contextlib.suppress(Exception):
        if not app.Project.Saved and (app.Project.Schematics.Count or app.Project.Graphs.Count):
            raise RuntimeError("The open project has unsaved changes. Save it first.")
    if not app.Open(path):
        raise RuntimeError(f"Could not open project: {path}")
    return _status()


def _save_project(path: str | None, older_version: float | None):
    proj = _app().Project
    if path and not path.lower().endswith(".emp"):
        path += ".emp"
    if older_version:
        if not path:
            raise ValueError("A path is required when saving as an older version.")
        proj.SaveAsVersion(path, 3, float(older_version))
        return {"saved": True, "path": path, "file_version": older_version,
                "note": "The active project now points to this copy."}
    if path:
        proj.SaveAs(path)
    else:
        proj.Save()
    return {"saved": True, "path": proj.Path, "name": proj.Name}


def _set_frequencies(start, stop, points, unit, values, schematic):
    mult = UNIT_MULTIPLIERS[unit.lower()]
    if values:
        freqs = [float(v) * mult for v in values]
    elif points <= 1:
        freqs = [start * mult]
    else:
        freqs = [(start + (stop - start) * i / (points - 1)) * mult for i in range(points)]
    target = _frequency_target(schematic)
    target.Clear()
    target.AddMultiple(sorted(set(freqs)))
    return {"target": schematic or "project", "count": len(set(freqs)),
            "first_Hz": min(freqs), "last_Hz": max(freqs)}


def _set_log_frequencies(start, stop, points_per_decade, unit, schematic, include):
    mult = UNIT_MULTIPLIERS[unit.lower()]
    a, b = math.log10(start * mult), math.log10(stop * mult)
    n = max(2, int(round((b - a) * points_per_decade)) + 1)
    freqs = {10 ** (a + (b - a) * i / (n - 1)) for i in range(n)}
    freqs |= {float(f) * mult for f in (include or [])}
    freqs = sorted(freqs)
    target = _frequency_target(schematic)
    target.Clear()
    target.AddMultiple(freqs)
    return {"target": schematic or "project", "count": len(freqs),
            "first_Hz": freqs[0], "last_Hz": freqs[-1]}


def _add_schematic(name):
    proj = _app().Project
    if proj.Schematics.Exists(name):
        return {"name": name, "created": False, "note": "Already existed"}
    s = proj.Schematics.Add(name)
    return {"name": s.Name, "created": True}


def _describe_schematic(name):
    sch = _schematic(name)
    elements = [_describe_element(e, i + 1) for i, e in enumerate(_items(sch.Elements))]
    wires = []
    for w in _items(sch.Wires):
        with contextlib.suppress(Exception):
            wires.append({"x1": w.x1, "y1": w.y1, "x2": w.x2, "y2": w.y2})
    eqs = []
    with contextlib.suppress(Exception):
        eqs = [{"expression": e.Expression, "x": e.x, "y": e.y}
               for e in sorted(_items(sch.Equations), key=lambda q: (q.y, q.x))]
    out = {"schematic": name, "elements": elements, "wires": wires,
           "equations_in_evaluation_order": eqs}
    with contextlib.suppress(Exception):
        out["uses_project_frequencies"] = bool(sch.UseProjectFrequencies)
    return out


def _element_info(element):
    """Place an element in a scratch schematic, report defaults and pins, remove it."""
    proj = _app().Project
    tmp = "__awr_mcp_probe__"
    sch = proj.Schematics.Item(tmp) if proj.Schematics.Exists(tmp) else proj.Schematics.Add(tmp)
    try:
        el = sch.Elements.Add(element, 0, 0, 0, False, "")
        info = _describe_element(el)
        info["note"] = "Pin coordinates are relative to an element placed at (0, 0), rotation 0."
        return info
    finally:
        with contextlib.suppress(Exception):
            proj.Schematics.Remove(tmp)


def _add_element(schematic, element, x, y, rotation, flipped, params):
    sch = _schematic(schematic)
    el = sch.Elements.Add(element, int(x), int(y), int(rotation), bool(flipped), "")
    _set_params(el, params)
    return _describe_element(el)


def _set_element_params(schematic, element, params):
    sch = _schematic(schematic)
    el = _element(sch, element)
    _set_params(el, params)
    return _describe_element(el)


def _remove_element(schematic, element):
    sch = _schematic(schematic)
    el = _element(sch, element)
    name = el.Name
    sch.Elements.Remove(name)
    return {"removed": name}


def _add_wire(schematic, x1, y1, x2, y2):
    sch = _schematic(schematic)
    segs = []
    if x1 == x2 or y1 == y2:
        sch.Wires.Add(int(x1), int(y1), int(x2), int(y2))
        segs.append((x1, y1, x2, y2))
    else:  # orthogonal L-shaped route: horizontal first, then vertical
        sch.Wires.Add(int(x1), int(y1), int(x2), int(y1))
        sch.Wires.Add(int(x2), int(y1), int(x2), int(y2))
        segs += [(x1, y1, x2, y1), (x2, y1, x2, y2)]
    return {"segments": segs}


def _connect(schematic, from_element, from_pin, to_element, to_pin):
    sch = _schematic(schematic)
    a = _element(sch, from_element)
    b = _element(sch, to_element)
    x1, y1 = _pin_xy(a, from_pin)
    x2, y2 = _pin_xy(b, to_pin)
    if (x1, y1) == (x2, y2):
        return {"note": "Pins already coincide; no wire needed"}
    res = _add_wire(schematic, x1, y1, x2, y2)
    res["from"] = f"{a.Name}:{from_pin} ({x1},{y1})"
    res["to"] = f"{b.Name}:{to_pin} ({x2},{y2})"
    return res


def _add_equations(expressions, schematic, x, y):
    """Add equations stacked in one column so AWR evaluates them in the given order."""
    if schematic:
        eqs = _schematic(schematic).Equations
        where = schematic
    else:
        docs = _app().Project.GlobalDefinitionDocuments
        doc = docs.Item(1) if docs.Count else docs.Add("Global Definitions")
        eqs, where = doc.Equations, doc.Name
    existing = _items(eqs)
    if x is None:
        x = EQUATION_COLUMN_X
    if y is None:
        y = (max(q.y for q in existing) + EQUATION_PITCH) if existing else -6000
    added = []
    for i, expr in enumerate(expressions):
        eq = eqs.Add(expr, int(x), int(y) + i * EQUATION_PITCH)
        added.append(eq.Expression)
    return {"where": where, "added_in_order": added, "column_x": x, "first_y": y}


def _add_graph(name, graph_type, measurements, x_log, y_log):
    proj = _app().Project
    t = GRAPH_TYPES.get(graph_type.lower())
    if t is None:
        raise ValueError(f"Unknown graph type '{graph_type}'. Options: {list(GRAPH_TYPES)}")
    if any(ch in name for ch in ".:"):
        raise ValueError("Graph names may only contain letters, digits, '_' and spaces.")
    g = proj.Graphs.Item(name) if proj.Graphs.Exists(name) else proj.Graphs.Add(name, t)
    added = []
    for m in measurements or []:
        meas = g.Measurements.Add(m["source"], m["measurement"])
        added.append(meas.Name)
    if t in (0, 3):
        _set_axes(g, x_log, y_log)
    return {"graph": g.Name, "measurements": [m.Name for m in _items(g.Measurements)],
            "added": added}


def _set_axes(g, x_log, y_log, x_min=None, x_max=None, y_min=None, y_max=None):
    info = []
    for ax in _items(g.Axes):
        is_x = ax.Name.upper().startswith("X")
        log = x_log if is_x else y_log
        if log is not None:
            ax.ScaleType = 2 if log else 1
        lo, hi = (x_min, x_max) if is_x else (y_min, y_max)
        if lo is not None or hi is not None:
            ax.AutoScale = False
            if lo is not None:
                ax.AutoMin = False
                ax.MinimumScale = float(lo)
            if hi is not None:
                ax.AutoMax = False
                ax.MaximumScale = float(hi)
        entry = {"axis": ax.Name, "scale": "log" if ax.ScaleType == 2 else "linear"}
        with contextlib.suppress(Exception):
            entry.update(min=ax.MinimumScale, max=ax.MaximumScale, auto=bool(ax.AutoScale))
        info.append(entry)
    return info


def _graph_axes(graph, x_log, y_log, x_min, x_max, y_min, y_max, x_label, y_label):
    g = _graph(graph)
    axes = _set_axes(g, x_log, y_log, x_min, x_max, y_min, y_max)
    for ax in _items(g.Axes):
        label = x_label if ax.Name.upper().startswith("X") else (
            y_label if ax.Name.upper().startswith("LEFT") else None)
        if label:
            ax.LabelText = label
            ax.LabelVisible = True
    return {"graph": graph, "axes": axes}


def _add_measurement(graph, source, measurement):
    g = _graph(graph)
    m = g.Measurements.Add(source, measurement)
    return {"graph": graph, "measurement": m.Name,
            "all": [x.Name for x in _items(g.Measurements)]}


def _simulate():
    app = _app()
    app.Project.Simulator.Analyze()
    messages = []
    with contextlib.suppress(Exception):
        for e in _items(app.ErrorMessages):
            messages.append(str(e.Message if hasattr(e, "Message") else e))
    return {"simulated": True, "messages": messages[:50]}


def _get_data(graph, measurement_index, max_points, at_x):
    g = _graph(graph)
    ms = _items(g.Measurements)
    if not ms:
        raise ValueError(f"Graph '{graph}' has no measurements")
    targets = ms if measurement_index is None else [g.Measurements.Item(measurement_index)]
    out = []
    for m in targets:
        rec = {"measurement": m.Name}
        try:
            xs = list(_to_list(m.XValues))
            dims = m.YDataDim
            ys = [list(_to_list(m.YValues(d))) for d in range(1, dims + 1)]
            rec["y_dimensions"] = dims
            if dims == 2:
                rec["note"] = "Complex data: y1 = real part, y2 = imaginary part"
            rec["points_total"] = len(xs)
            if at_x is not None and xs:
                i = min(range(len(xs)), key=lambda k: abs(xs[k] - at_x))
                rec["at_x"] = {"x": xs[i], "y": [col[i] for col in ys]}
            xs_d, y1 = _downsample(xs, ys[0] if ys else [], max_points)
            rec["x"], rec["y1"] = xs_d, y1
            if dims >= 2:
                rec["y2"] = _downsample(xs, ys[1], max_points)[1]
            if ys and ys[0]:
                y = ys[0]
                imax = max(range(len(y)), key=lambda i: y[i])
                imin = min(range(len(y)), key=lambda i: y[i])
                rec["max"] = {"x": xs[imax], "y": y[imax]}
                rec["min"] = {"x": xs[imin], "y": y[imin]}
        except Exception as e:
            rec["error"] = f"Could not read data (has the project been simulated?): {e}"
        out.append(rec)
    return out


def _add_marker(graph, measurement_index, x_value, trace_index):
    g = _graph(graph)
    if trace_index:
        mk = g.Markers.AddEx(measurement_index, 1, float(x_value), int(trace_index))
    else:
        mk = g.Markers.Add(measurement_index, 1, float(x_value))
    info = {"graph": graph, "marker": mk.Name}
    with contextlib.suppress(Exception):
        info["measurement"] = mk.Measurement
    with contextlib.suppress(Exception):
        info["text"] = mk.DataValueText
    return info


def _marker_at_extremum(graph, measurement_index, kind):
    data = _get_data(graph, measurement_index, 0, None)[0]
    if "error" in data:
        raise RuntimeError(data["error"])
    pt = data["max"] if kind == "max" else data["min"]
    res = _add_marker(graph, measurement_index, pt["x"], 0)
    res.update(x=pt["x"], y=pt["y"])
    return res


def _list_markers(graph):
    g = _graph(graph)
    out = []
    for i in range(1, g.Markers.Count + 1):
        mk = g.Markers.Item(i)
        rec = {"name": mk.Name}
        with contextlib.suppress(Exception):
            rec["measurement"] = mk.Measurement
        with contextlib.suppress(Exception):
            rec["text"] = mk.DataValueText
        out.append(rec)
    return sorted(out, key=lambda r: r["name"])


def _axis_range(g, prefix):
    for ax in _items(g.Axes):
        if ax.Name.upper().startswith(prefix):
            return float(ax.MinimumScale), float(ax.MaximumScale), ax.ScaleType == 2
    raise ValueError(f"Graph '{g.Name}' has no '{prefix}' axis")


def _from_fraction(frac, lo, hi, log):
    if log and lo > 0 and hi > 0:
        return 10 ** (math.log10(lo) + frac * (math.log10(hi) - math.log10(lo)))
    return lo + frac * (hi - lo)


def _add_graph_text(graph, lines, x, y, line_height, line_spacing, relative):
    g = _graph(graph)
    _graph_window(g)
    x_lo, x_hi, x_log = _axis_range(g, "X")
    y_lo, y_hi, y_log = _axis_range(g, "LEFT")
    if relative:
        xv = _from_fraction(float(x), x_lo, x_hi, x_log)
        y_values = [_from_fraction(float(y) - i * float(line_spacing), y_lo, y_hi, y_log)
                    for i in range(len(lines))]
        h_top, h_bottom = _from_fraction(float(line_height), y_lo, y_hi, y_log), y_lo
    else:
        xv = float(x)
        y_values = [float(y) - i * float(line_spacing) for i in range(len(lines))]
        h_top, h_bottom = float(line_height), 0.0
    h = abs(g.GridToLogicalCoordinateY(h_bottom) - g.GridToLogicalCoordinateY(h_top))
    lx = g.GridToLogicalCoordinateX(xv)
    added = []
    for line, yv in zip(lines, y_values):
        g.DrawingShapes.AddText(lx, g.GridToLogicalCoordinateY(yv), max(int(h), 20),
                                _ascii(line), "Arial", False, False)
        added.append(_ascii(line))
    return {"graph": graph, "lines": added, "text_items_on_graph": g.DrawingShapes.Count,
            "x_axis": [x_lo, x_hi], "y_axis": [y_lo, y_hi]}


def _add_schematic_text(schematic, lines, x, y, height):
    sch = _schematic(schematic)
    added = []
    for i, line in enumerate(lines):
        sch.DrawingShapes.AddText(int(x), int(y) + i * int(height * 2), int(height),
                                  _ascii(line), "Arial", False, False)
        added.append(_ascii(line))
    return {"schematic": schematic, "lines": added}


def _run_python(code):
    app = _app()
    if _state["py_globals"] is None:
        g0: dict[str, Any] = {"__name__": "__awr__", "math": math}
        with contextlib.suppress(Exception):
            import pyawr.mwoffice as mwo
            g0["mwo"] = mwo
        _state["py_globals"] = g0
    g = _state["py_globals"]
    g["app"] = app
    g["project"] = app.Project
    g["items"] = _items
    g["result"] = None
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            exec(compile(code, "<awr_run_python>", "exec"), g)
    except Exception:
        return {"ok": False, "stdout": buf.getvalue()[-8000:],
                "error": traceback.format_exc()[-4000:]}
    res = g.get("result")
    try:
        json.dumps(res)
    except Exception:
        res = repr(res)
    return {"ok": True, "stdout": buf.getvalue()[-8000:], "result": res}


# --------------------------------------------------------------------------- #
# MCP tools
# --------------------------------------------------------------------------- #

mcp = MCPServer(
    name="awr",
    instructions=(
        "Controls Cadence AWR Design Environment (Microwave Office) through COM. AWR must "
        "be running with no modal dialog open. Typical flow: awr_status -> "
        "awr_new_project -> awr_set_frequencies -> awr_add_schematic -> awr_add_element "
        "(read the returned pin coordinates) -> awr_connect -> awr_add_graph (with "
        "measurements) -> awr_simulate -> awr_get_data / awr_add_marker -> awr_save_project. "
        "Common elements: RES (R), CAP (C), IND (L), PORT (P, Z), GND, TLIN (Z0, EL, F0), "
        "TLINP (Z0, L, Eeff, Loss), COAX (Di, Do, L, Er, Tand, Rho), SWPVAR (VarName, "
        "Values, UnitType). Use awr_element_info to discover parameter names and pins. "
        "Measurement examples: 'DB(|S(1,1)|)', '|S(2,1)|', 'Ang(S(2,1))', 'VSWR(1)', "
        "'|Z(1,1)|', 'Re(Z(1,1))', 'Im(Z(1,1))'; the source is the schematic name. With a "
        "SWPVAR, use '[1,X]' to put the swept variable on the x-axis at frequency index 1, "
        "e.g. '|S(2,1)|[1,X]'. Output equations are plotted as 'Eqn(name)'. "
        "UNITS: numeric parameter values are written in SI base units (F, H, Ohm, m, rad); "
        "string values are interpreted in project display units or as variable names. "
        "awr_describe_schematic shows the SI value of every parameter - verify with it. "
        "EQUATIONS: AWR evaluates schematic equations by position (top to bottom, then left "
        "to right); awr_add_equations stacks them in order. Natural log is 'log', base-10 "
        "is 'log10' ('ln' does not exist); the frequency variable is '_FREQ' (Hz). Some "
        "short names (e.g. 'lw') are reserved - rename a variable if it fails to evaluate. "
        "awr_new_project enables 'DependentParametersInBaseUnits' so variables are SI. "
        "Markers are reported in reverse order by AWR; use awr_list_markers to see which "
        "measurement each marker belongs to. Use awr_run_python for anything else."
    ),
)


@mcp.tool()
async def awr_status() -> dict:
    """Connect to AWR and return version, open project, schematics, graphs and project frequencies."""
    try:
        return await _run(_status)
    except RuntimeError as e:
        return {**_unavailable_hint(), "server_message": str(e)}


@mcp.tool()
async def awr_new_project(discard_unsaved: bool = False, si_units_for_variables: bool = True) -> dict:
    """Create a new empty project. Fails if the open project has unsaved work unless
    discard_unsaved=true. si_units_for_variables enables the project option
    'DependentParametersInBaseUnits' so parameters set from variables use SI units."""
    return await _run(_new_project, discard_unsaved, si_units_for_variables)


@mcp.tool()
async def awr_open_project(path: str) -> dict:
    """Open an existing .emp project (full path)."""
    return await _run(_open_project, path)


@mcp.tool()
async def awr_save_project(path: str | None = None, older_version: float | None = None) -> dict:
    """Save the project. With path: Save As (.emp added if missing). With older_version
    (e.g. 18 or 17): save a copy readable by that older AWR major version."""
    return await _run(_save_project, path, older_version)


@mcp.tool()
async def awr_set_frequencies(
    start: float = 0,
    stop: float = 0,
    points: int = 101,
    unit: str = "GHz",
    values: list[float] | None = None,
    schematic: str | None = None,
) -> dict:
    """Set a linear frequency sweep (unit: Hz/kHz/MHz/GHz), or explicit values. Applies to
    the project, or only to the given schematic."""
    return await _run(_set_frequencies, start, stop, points, unit, values, schematic)


@mcp.tool()
async def awr_set_log_frequencies(
    start: float,
    stop: float,
    points_per_decade: int = 50,
    unit: str = "MHz",
    schematic: str | None = None,
    include: list[float] | None = None,
) -> dict:
    """Set a logarithmic frequency sweep. 'include' adds exact points (same unit), e.g. a
    marker frequency that must be hit exactly."""
    return await _run(_set_log_frequencies, start, stop, points_per_decade, unit, schematic, include)


@mcp.tool()
async def awr_add_schematic(name: str) -> dict:
    """Add a schematic to the project."""
    return await _run(_add_schematic, name)


@mcp.tool()
async def awr_describe_schematic(name: str) -> dict:
    """List elements (parameters with SI values, pin coordinates), wires and equations."""
    return await _run(_describe_schematic, name)


@mcp.tool()
async def awr_element_info(element: str) -> dict:
    """Show an element type's parameter names, default values and pin layout (e.g. 'COAX')."""
    return await _run(_element_info, element)


@mcp.tool()
async def awr_add_element(
    schematic: str,
    element: str,
    x: int,
    y: int,
    rotation: int = 0,
    flipped: bool = False,
    params: dict[str, Any] | None = None,
) -> dict:
    """Place an element, e.g. element='RES', params={'R': 150}. Numbers are SI; strings are
    project units or variable names. rotation in degrees (0/90/180/270). The returned
    'pins' coordinates are used for wiring."""
    return await _run(_add_element, schematic, element, x, y, rotation, flipped, params)


@mcp.tool()
async def awr_set_element_params(schematic: str, element: str, params: dict[str, Any]) -> dict:
    """Change element parameters. element: 'RES.R1', 'R1' or '#3'."""
    return await _run(_set_element_params, schematic, element, params)


@mcp.tool()
async def awr_remove_element(schematic: str, element: str) -> dict:
    """Remove an element from a schematic."""
    return await _run(_remove_element, schematic, element)


@mcp.tool()
async def awr_connect(
    schematic: str, from_element: str, from_pin: int, to_element: str, to_pin: int
) -> dict:
    """Wire two element pins together (orthogonal L-route when needed). Pins are 1-based."""
    return await _run(_connect, schematic, from_element, from_pin, to_element, to_pin)


@mcp.tool()
async def awr_add_wire(schematic: str, x1: int, y1: int, x2: int, y2: int) -> dict:
    """Draw a wire between two coordinates (L-route if not horizontal/vertical)."""
    return await _run(_add_wire, schematic, x1, y1, x2, y2)


@mcp.tool()
async def awr_add_equations(
    expressions: list[str],
    schematic: str | None = None,
    x: int | None = None,
    y: int | None = None,
) -> dict:
    """Add equations (e.g. ['er=2.25', 'Z0=60/sqrt(er)*log(rb/ra)']) stacked in one column in
    the given order, below existing ones. Without a schematic they go to Global Definitions."""
    return await _run(_add_equations, expressions, schematic, x, y)


@mcp.tool()
async def awr_add_graph(
    name: str,
    graph_type: str = "rectangular",
    measurements: list[dict[str, str]] | None = None,
    x_log: bool | None = None,
    y_log: bool | None = None,
) -> dict:
    """Create a graph and add measurements: [{'source': 'Schematic name', 'measurement':
    '|Z(1,1)|'}]. graph_type: rectangular, smith, polar, tabular, ... Names: letters,
    digits, '_' and spaces only."""
    return await _run(_add_graph, name, graph_type, measurements, x_log, y_log)


@mcp.tool()
async def awr_set_graph_axes(
    graph: str,
    x_log: bool | None = None,
    y_log: bool | None = None,
    x_min: float | None = None,
    x_max: float | None = None,
    y_min: float | None = None,
    y_max: float | None = None,
    x_label: str | None = None,
    y_label: str | None = None,
) -> dict:
    """Set axis scale (log/linear), fixed limits and labels of a rectangular graph."""
    return await _run(_graph_axes, graph, x_log, y_log, x_min, x_max, y_min, y_max, x_label, y_label)


@mcp.tool()
async def awr_add_measurement(graph: str, source: str, measurement: str) -> dict:
    """Add a measurement to an existing graph (source: schematic or output-equation document)."""
    return await _run(_add_measurement, graph, source, measurement)


@mcp.tool()
async def awr_simulate() -> dict:
    """Simulate the project (Simulate > Analyze)."""
    return await _run(_simulate)


@mcp.tool()
async def awr_get_data(
    graph: str,
    measurement_index: int | None = None,
    max_points: int = 60,
    at_x: float | None = None,
) -> list:
    """Return x/y data, min and max of a graph's measurements (index is 1-based; all if
    omitted). max_points=0 returns every point. at_x returns the value nearest to that x."""
    return await _run(_get_data, graph, measurement_index, max_points, at_x)


@mcp.tool()
async def awr_add_marker(
    graph: str, measurement_index: int, x_value: float, trace_index: int = 0
) -> dict:
    """Add a marker at x_value (e.g. frequency in Hz) on the given measurement."""
    return await _run(_add_marker, graph, measurement_index, x_value, trace_index)


@mcp.tool()
async def awr_add_marker_at_extremum(graph: str, measurement_index: int, kind: str = "min") -> dict:
    """Add a marker at the minimum ('min') or maximum ('max') of a measurement, e.g. a
    resonance."""
    return await _run(_marker_at_extremum, graph, measurement_index, kind)


@mcp.tool()
async def awr_list_markers(graph: str) -> list:
    """List a graph's markers with the measurement each one belongs to and its readout."""
    return await _run(_list_markers, graph)


@mcp.tool()
async def awr_add_graph_text(
    graph: str,
    lines: list[str],
    x: float = 0.05,
    y: float = 0.95,
    line_height: float = 0.045,
    line_spacing: float = 0.065,
    relative: bool = True,
) -> dict:
    """Write text lines on a rectangular graph (first line at the top).
    relative=true (default): x, y, line_height and line_spacing are fractions (0-1) of the
    plot area, e.g. x=0.05, y=0.95 is the top-left corner. relative=false: values are in
    the axes' display units (frequency axes are usually shown in MHz or GHz, not Hz).
    Non-ASCII symbols are replaced ('Ohm', 'lambda', ...) because AWR cannot render them."""
    return await _run(_add_graph_text, graph, lines, x, y, line_height, line_spacing, relative)


@mcp.tool()
async def awr_add_schematic_text(
    schematic: str, lines: list[str], x: int = 0, y: int = 2000, height: int = 120
) -> dict:
    """Write text lines on a schematic (schematic database units)."""
    return await _run(_add_schematic_text, schematic, lines, x, y, height)


@mcp.tool()
async def awr_run_python(code: str) -> dict:
    """Run Python against the AWR COM API. Available names: app (MWOffice), project,
    items(collection) -> list, mwo (pyawr.mwoffice, if installed), math. Assign the value to
    return to 'result'; printed output is returned too. Runs with full local privileges."""
    return await _run(_run_python, code)


def main() -> None:
    mcp.run("stdio")


if __name__ == "__main__":
    main()
