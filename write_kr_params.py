"""Write the task-6 (variant 6, Ландарев Иван, Wilkinson divider) parameters into
the existing Microwave Office project MWO_KR\\KR.emp.

Data source: "Курсовая Список заданий_4104.doc", table row 6:
    ДУ (Wilkinson divider), f0 = 5.5 GHz, eps = 6, tan(delta) = 5e-3,
    |S21|,|S31|,|S41|,|S51|,|S61| = -9,-9,-9,-9,-3 dB;
    Z0 = 50 Ohm - from the task text of the same file.
Substrate thickness is NOT given in the task ("толщина подложки оптимизируется"),
so h is written as a starting value of 1 mm and is meant to be changed.

Run in your own console:
    "C:\\Users\\Ivan\\Desktop\\LETI\\тэд\\.tools\\uv-tools\\office-word-mcp-server\\Scripts\\python.exe" write_kr_params.py

The script opens the running AWR, writes the variables on one schematic
(default KR_substrate), sets a frequency grid around f0 and saves the project.
It does not build the topology or simulate.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
_TEMP = os.path.join(HERE, ".tools", "temp")
os.makedirs(_TEMP, exist_ok=True)
os.environ["TEMP"] = _TEMP
os.environ["TMP"] = _TEMP

import win32com  # noqa: E402

win32com.__gen_path__ = os.path.join(HERE, ".tools", "gen_py")
os.makedirs(win32com.__gen_path__, exist_ok=True)
import win32com.client  # noqa: E402

PROJECT = os.path.join(HERE, "MWO_KR", "KR.emp")
SCHEMATIC = "KR_substrate"

Z0 = 50.0      # Ohm  (task text: Z0 = 50 Ом)
F0 = 5.5e9     # Hz   (task table, row 6)
EPS = 6.0      # -    (task table, row 6)
TAND = 5e-3    # -    (task table, row 6)
H_M = 1e-3     # m    (NOT from the task: starting value, to be optimised)
F_START, F_STOP, F_STEP = 4.5e9, 6.5e9, 1e8   # grid around f0 only


def main():
    try:
        app = win32com.client.GetActiveObject("AWR.MWOffice")
        print("attached to the running AWR", app.Version)
    except Exception as e:
        print("AWR is not reachable over COM:", e)
        return 1

    proj = app.Project
    print("open project:", proj.Name, "|", proj.Path)
    if not os.path.exists(PROJECT):
        print("project file not found:", PROJECT)
        return 1

    if proj.Path.lower() != PROJECT.lower():
        if not app.Open(PROJECT):
            print("could not open", PROJECT)
            return 1
        proj = app.Project
        print("opened:", proj.Path)

    if proj.Schematics.Exists(SCHEMATIC):
        sch = proj.Schematics.Item(SCHEMATIC)
        print("using existing schematic:", SCHEMATIC)
    else:
        sch = proj.Schematics.Add(SCHEMATIC)
        print("created schematic:", SCHEMATIC)

    existing = [sch.Equations.Item(i).Expression
                for i in range(1, sch.Equations.Count + 1)]
    print("equations already on the schematic:", existing or "none")

    values = [("Z0", Z0), ("f0", F0), ("er", EPS), ("tand", TAND), ("h", H_M)]
    written = []
    y = 2000
    for name, val in values:
        expr = f"{name}={val:g}"
        done = False
        # update in place if a line with this variable already exists
        for i in range(1, sch.Equations.Count + 1):
            eq = sch.Equations.Item(i)
            if eq.Expression.split("=")[0].strip() == name:
                eq.Expression = expr
                done = True
                break
        if not done:
            sch.Equations.Add(expr, -4000, y + 400 * len(written))
        written.append(expr)
    print("variables written:", ", ".join(written))

    proj.Frequencies.Clear()
    n = int(round((F_STOP - F_START) / F_STEP)) + 1
    proj.Frequencies.AddMultiple([F_START + i * F_STEP for i in range(n)])
    print(f"frequency grid: {F_START/1e9:.2f}-{F_STOP/1e9:.2f} GHz, {n} points")

    proj.Save()
    print("saved:", proj.Path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
