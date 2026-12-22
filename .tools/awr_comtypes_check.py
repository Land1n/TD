"""Try attaching to the running AWR with comtypes instead of pywin32."""
import os
import sys

_here = os.path.dirname(os.path.abspath(__file__))
_TEMP = os.path.join(_here, "temp")
os.makedirs(_TEMP, exist_ok=True)
os.environ["TEMP"] = _TEMP
os.environ["TMP"] = _TEMP
os.environ["COMTYPES_GEN_DIR"] = os.path.join(_here, "comtypes_gen")
os.makedirs(os.environ["COMTYPES_GEN_DIR"], exist_ok=True)

import comtypes.client  # noqa: E402
import comtypes.gen  # noqa: E402

CLSID = "{7C8F18AD-77AD-49F5-98D1-183734AE64A7}"

try:
    import comtypes

    print("comtypes", comtypes.__version__, "gen dir", comtypes.client.gen_dir)
except Exception as e:
    print("import issue:", e)

app = None
for label, fn in (
    ("GetActiveObject(CLSID)", lambda: comtypes.client.GetActiveObject(CLSID)),
    ("CreateObject(CLSID)", lambda: comtypes.client.CreateObject(CLSID)),
):
    try:
        app = fn()
        print(f"{label}: OK ->", type(app))
        break
    except Exception as e:
        print(f"{label}: FAIL {type(e).__name__}: {e}")

if app is not None:
    for prop in ("Version", "FullName"):
        try:
            print(f"app.{prop} =", getattr(app, prop))
        except Exception as e:
            print(f"app.{prop} FAIL: {e}")
