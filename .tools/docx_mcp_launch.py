"""stdio launcher for office-word-mcp-server.

The upstream server prints diagnostics to stdout, which corrupts the JSON-RPC
stream used by MCP stdio transport. Route every print() to stderr, keep stdout
clean for protocol frames, then start the server.
"""

import builtins
import os
import sys

# Keep fastmcp's cache/state inside the project: the DSH sandbox forbids writes
# to %LOCALAPPDATA%, and the startup version check crashes the server there.
_home = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fastmcp-home")
os.makedirs(_home, exist_ok=True)
os.environ.setdefault("FASTMCP_HOME", _home)
os.environ.setdefault("FASTMCP_CHECK_FOR_UPDATES", "off")
os.environ.setdefault("FASTMCP_SHOW_SERVER_BANNER", "false")
os.environ.setdefault("FASTMCP_LOG_LEVEL", "ERROR")

_real_print = builtins.print


def _stderr_print(*args, **kwargs):
    kwargs["file"] = sys.stderr
    _real_print(*args, **kwargs)


builtins.print = _stderr_print

try:
    from word_document_server.main import run_server  # noqa: E402

    run_server()
except BaseException:
    import traceback

    traceback.print_exc()
    raise
