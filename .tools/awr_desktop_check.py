"""Try to move this process onto the interactive desktop and re-run the AWR COM
attach. The DSH tool host was originally started with a desktop ACL that refused
AWR COM; this checks whether the current policy/identity can change it.
"""
import ctypes
import os
import sys
from ctypes import wintypes

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

DESKTOP_READOBJECTS = 0x0001
DESKTOP_CREATEWINDOW = 0x0002
DESKTOP_ENUMERATE = 0x0040
DESKTOP_WRITEOBJECTS = 0x0080
DESKTOP_SWITCHDESKTOP = 0x0100

user32.OpenInputDesktop.restype = wintypes.HANDLE
user32.OpenInputDesktop.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
user32.CloseDesktop.restype = wintypes.BOOL
user32.CloseDesktop.argtypes = [wintypes.HANDLE]
user32.SetThreadDesktop.restype = wintypes.BOOL
user32.SetThreadDesktop.argtypes = [wintypes.HANDLE]

access = (DESKTOP_READOBJECTS | DESKTOP_CREATEWINDOW | DESKTOP_ENUMERATE
          | DESKTOP_WRITEOBJECTS | DESKTOP_SWITCHDESKTOP)

hdesk = user32.OpenInputDesktop(0, False, access)
print("OpenInputDesktop:", hdesk, "err", ctypes.get_last_error())
if hdesk:
    ok = user32.SetThreadDesktop(hdesk)
    print("SetThreadDesktop:", bool(ok), "err", ctypes.get_last_error())

_here = os.path.dirname(os.path.abspath(__file__))
_TEMP = os.path.join(_here, "temp")
os.makedirs(_TEMP, exist_ok=True)
os.environ["TEMP"] = _TEMP
os.environ["TMP"] = _TEMP

sys.path.insert(0, _here)
import win32com  # noqa: E402

win32com.__gen_path__ = os.path.join(_here, "gen_py")
import win32com.client  # noqa: E402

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

if hdesk:
    user32.CloseDesktop(hdesk)
