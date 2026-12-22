"""Check whether this Python process can attach to the running AWR (COM).

Goes through the bundle launcher first (TEMP and gen_py redirection), so exactly
the same environment as the awr-mcp server is tested.
"""
import os
import sys
import traceback

_here = os.path.dirname(os.path.abspath(__file__))
_TEMP = os.path.join(_here, "temp")
os.makedirs(_TEMP, exist_ok=True)
os.environ["TEMP"] = _TEMP
os.environ["TMP"] = _TEMP

sys.path.insert(0, _here)

import awr_mcp_launch  # noqa: E402,F401 - applies redirections only
import win32com.client  # noqa: E402

print("TEMP =", os.environ["TEMP"])
try:
    import win32com

    print("gen_path =", win32com.__gen_path__)
except Exception:
    pass

for label, fn in (
    ("GetActiveObject", lambda: win32com.client.GetActiveObject("AWR.MWOffice")),
    ("Dispatch", lambda: win32com.client.Dispatch("AWR.MWOffice")),
):
    try:
        app = fn()
        print(f"{label}: OK, Version = {app.Version}")
        break
    except Exception as e:
        print(f"{label}: FAIL {type(e).__name__}: {e}")
else:
    traceback.print_exc()
