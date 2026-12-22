"""Deadline-bounded stdio MCP probe with optional tool calls.

Usage: probe_mcp2.py <command> [args...]
Sends initialize, the initialized notification, tools/list, then awr_status.
"""
import json
import queue
import subprocess
import sys
import threading
import time

cmd = sys.argv[1:]

msgs = [
    {"jsonrpc": "2.0", "id": 1, "method": "initialize",
     "params": {"protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "dsh-probe", "version": "0.0.0"}}},
    {"jsonrpc": "2.0", "method": "notifications/initialized"},
    {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
    {"jsonrpc": "2.0", "id": 3, "method": "tools/call",
     "params": {"name": "awr_status", "arguments": {}}},
]

proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE, text=True, encoding="utf-8",
                        errors="replace", bufsize=1)
lines = queue.Queue()


def pump(stream, tag):
    try:
        for line in stream:
            lines.put((tag, line))
    finally:
        lines.put((tag, None))


threading.Thread(target=pump, args=(proc.stdout, "out"), daemon=True).start()
threading.Thread(target=pump, args=(proc.stderr, "err"), daemon=True).start()

proc.stdin.write("\n".join(json.dumps(m) for m in msgs) + "\n")
proc.stdin.flush()

got = {}
errs, raw = [], []
deadline = time.time() + 90
while time.time() < deadline and len(got) < 3:
    try:
        tag, line = lines.get(timeout=1)
    except queue.Empty:
        continue
    if line is None:
        break
    line = line.rstrip()
    if tag == "err":
        errs.append(line)
        continue
    raw.append(line)
    s = line.strip()
    if s.startswith("{"):
        try:
            msg = json.loads(s)
        except json.JSONDecodeError:
            continue
        if "id" in msg:
            got[msg["id"]] = msg

proc.kill()
try:
    proc.wait(timeout=10)
except subprocess.TimeoutExpired:
    pass

print("STDOUT non-JSON:", sum(1 for l in raw if not l.lstrip().startswith("{")))
print("STDERR tail:")
for line in errs[-15:]:
    print("  !", line[:250])

init = got.get(1)
if init and "result" in init:
    print("INIT OK:", json.dumps(init["result"].get("serverInfo"), ensure_ascii=False))
else:
    print("INIT FAIL:", json.dumps(init, ensure_ascii=False)[:600] if init else "no response")

tl = got.get(2)
if tl and "result" in tl:
    tools = tl["result"].get("tools", [])
    print("TOOLS:", len(tools))
    print(", ".join(t["name"] for t in tools)[:1500])
else:
    print("TOOLS FAIL:", json.dumps(tl, ensure_ascii=False)[:600] if tl else "no response")

st = got.get(3)
print("AWR_STATUS:", json.dumps(st, ensure_ascii=False)[:1500] if st else "no response")
sys.exit(0 if init else 1)
