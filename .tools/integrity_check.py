"""Read AWR process integrity/report path without pywin32 (pure ctypes).

Uses GetTokenInformation and Process Explorer-style handles only to report; it
cannot raise privileges.
"""
import ctypes
from ctypes import wintypes

PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
TokenIntegrityLevel = 25

kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)

kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
advapi32.OpenProcessToken.restype = wintypes.BOOL
advapi32.OpenProcessToken.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.POINTER(wintypes.HANDLE)]


class SID_AND_ATTRIBUTES(ctypes.Structure):
    _fields_ = [("Sid", ctypes.c_void_p), ("Attributes", wintypes.DWORD)]


class TOKEN_MANDATORY_LABEL(ctypes.Structure):
    _fields_ = [("Label", SID_AND_ATTRIBUTES)]


advapi32.GetSidSubAuthorityCount.restype = ctypes.POINTER(ctypes.c_ubyte)
advapi32.GetSidSubAuthorityCount.argtypes = [ctypes.c_void_p]
advapi32.GetSidSubAuthority.restype = ctypes.POINTER(wintypes.DWORD)
advapi32.GetSidSubAuthority.argtypes = [ctypes.c_void_p, wintypes.DWORD]


def level(pid):
    h = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return f"OpenProcess failed: {ctypes.get_last_error()}"
    tok = wintypes.HANDLE()
    try:
        if not advapi32.OpenProcessToken(h, 0x0008, ctypes.byref(tok)):
            return f"OpenProcessToken failed: {ctypes.get_last_error()}"
        size = wintypes.DWORD(0)
        advapi32.GetTokenInformation(tok, TokenIntegrityLevel, None, 0, ctypes.byref(size))
        buf = ctypes.create_string_buffer(size.value)
        if not advapi32.GetTokenInformation(tok, TokenIntegrityLevel, buf, size,
                                            ctypes.byref(size)):
            return f"GetTokenInformation failed: {ctypes.get_last_error()}"
        tml = ctypes.cast(buf, ctypes.POINTER(TOKEN_MANDATORY_LABEL)).contents
        advapi32.GetSidSubAuthorityCount.restype = ctypes.POINTER(ctypes.c_ubyte)
        cnt = advapi32.GetSidSubAuthorityCount(tml.Label.Sid).contents.value
        advapi32.GetSidSubAuthority.restype = ctypes.POINTER(wintypes.DWORD)
        rid = advapi32.GetSidSubAuthority(tml.Label.Sid, cnt - 1).contents.value
        names = {0x1000: "low", 0x2000: "medium", 0x2100: "medium+", 0x3000: "high",
                 0x4000: "system"}
        return f"integrity RID 0x{rid:04x} ({names.get(rid, 'unknown')})"
    finally:
        kernel32.CloseHandle(h)


import os  # noqa: E402

print("this process:", level(os.getpid()))
import subprocess  # noqa: E402

out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq MWOffice.exe", "/FO", "CSV",
                      "/NH"], capture_output=True, text=True, errors="replace").stdout
print("tasklist:", out.strip())
try:
    pid = int(out.split(",")[1].strip('"')) if out.strip() else 0
except Exception:
    pid = 0
if pid:
    print("MWOffice.exe:", level(pid))
