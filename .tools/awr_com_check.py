"""Minimal COM connectivity test for the running Microwave Office.

Steps: registry CLSID, GetActiveObject, Dispatch, app.Version, project name.
Run with the AWR window open and no modal dialog.
"""
import os
import sys
import winreg

import win32com
import win32com.client

_here = os.path.dirname(os.path.abspath(__file__))
_gen = os.path.join(_here, "gen_py")
os.makedirs(_gen, exist_ok=True)
win32com.__gen_path__ = _gen


def reg(progid):
    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID") as k:
        return winreg.QueryValueEx(k, "")[0]


def step(name, fn):
    try:
        value = fn()
        print(f"OK   {name}: {value}")
        return value
    except Exception as e:
        print(f"FAIL {name}: {type(e).__name__}: {e}")
        return None


step("registry CLSID", lambda: reg("AWR.MWOffice"))

app = step("GetActiveObject", lambda: win32com.client.GetActiveObject("AWR.MWOffice"))
if app is None:
    app = step("Dispatch", lambda: win32com.client.Dispatch("AWR.MWOffice"))
if app is not None:
    step("app.Version", lambda: app.Version)
    step("app.Project.Name", lambda: app.Project.Name)
