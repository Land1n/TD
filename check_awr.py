"""Check that AWR (Microwave Office) is reachable over COM from this interpreter,
then report version, open project, schematics and graphs.

Run in your own console (not through the agent):
    "C:\\Users\\Ivan\\Desktop\\LETI\\тэд\\.tools\\uv-tools\\office-word-mcp-server\\Scripts\\python.exe" check_awr.py

Exit codes: 0 = connected, 1 = COM refused, 2 = no pywin32 in this interpreter.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
# pywin32 keeps its COM cache under %TEMP%; point it inside the project so the
# script also works where the profile temp folder is read-only.
_TEMP = os.path.join(HERE, ".tools", "temp")
os.makedirs(_TEMP, exist_ok=True)
os.environ["TEMP"] = _TEMP
os.environ["TMP"] = _TEMP

try:
    import win32com
    import win32com.client
except ImportError:
    print("NO_PYWIN32: this interpreter has no pywin32.")
    sys.exit(2)

win32com.__gen_path__ = os.path.join(HERE, ".tools", "gen_py")
os.makedirs(win32com.__gen_path__, exist_ok=True)

try:
    app = win32com.client.GetActiveObject("AWR.MWOffice")
    how = "GetActiveObject (attached to the running AWR)"
except Exception as e1:
    print(f"GetActiveObject failed: {e1}")
    try:
        app = win32com.client.Dispatch("AWR.MWOffice")
        how = "Dispatch (started a new AWR instance)"
    except Exception as e2:
        print(f"Dispatch failed: {e2}")
        sys.exit(1)

print("OK", how)
print("AWR version:", app.Version)
proj = app.Project
print("project:", proj.Name)
print("project path:", proj.Path)
print("schematics:", [proj.Schematics.Item(i).Name
                      for i in range(1, proj.Schematics.Count + 1)])
print("graphs:", [proj.Graphs.Item(i).Name for i in range(1, proj.Graphs.Count + 1)])
freqs = proj.Frequencies
print("frequencies:", freqs.Count,
      (freqs.Item(1).Value, freqs.Item(freqs.Count).Value) if freqs.Count else "")
