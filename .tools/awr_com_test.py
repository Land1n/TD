"""Call awr_status outside the MCP transport to see the full COM error.

The server module is imported through the same launcher path the bundle uses, so
pywin32's gen_py redirect is applied exactly as in production.
"""
import os
import runpy
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
LAUNCH = os.path.join(HERE, "awr_mcp_launch.py")

src = open(LAUNCH, encoding="utf-8").read().replace('if __name__ == "__main__":', 'if False:')
g = {"__file__": LAUNCH, "__name__": "__awr_launch__"}
exec(compile(src, LAUNCH, "exec"), g)

import traceback  # noqa: E402

sys.path.insert(0, HERE)
import awr_mcp_server as srv  # noqa: E402

try:
    print("AWR_STATUS:", srv._status())
except Exception:
    traceback.print_exc()
    raise SystemExit(1)
