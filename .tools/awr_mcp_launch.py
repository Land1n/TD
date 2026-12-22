"""Launcher for the awr-mcp MCP server (Cadence AWR / Microwave Office COM).

stdio transport: stdout belongs to the MCP protocol, so every print() goes to
stderr. AWR must be running with no modal dialog open before the first tool call.
"""

import builtins
import os
import sys

_real_print = builtins.print


def _stderr_print(*args, **kwargs):
    kwargs["file"] = sys.stderr
    _real_print(*args, **kwargs)


builtins.print = _stderr_print

_here = os.path.dirname(os.path.abspath(__file__))

# pywin32 generates COM wrappers under %TEMP% and stores them in
# win32com.__gen_path__; this machine denies writes to the default temp profile
# location, so both are redirected into the project before win32com is imported.
_temp = os.path.join(_here, "temp")
os.makedirs(_temp, exist_ok=True)
os.environ["TEMP"] = _temp
os.environ["TMP"] = _temp

import win32com  # noqa: E402

_gen = os.path.join(_here, "gen_py")
os.makedirs(_gen, exist_ok=True)
win32com.__gen_path__ = _gen

sys.path.insert(0, _here)

from awr_mcp_server import main  # noqa: E402

if __name__ == "__main__":
    main()
