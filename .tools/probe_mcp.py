"""Deadline-bounded stdio MCP probe. Usage: probe_mcp.py <command> [args...]"""
import json
import queue
import subprocess
import sys
import threading
import time

cmd = sys.argv[1:]
if not cmd:
    print("usage: probe_mcp.py <command> [args...]")
    sys.exit(2)

msgs = [
    {"jsonrpc": "2.0", "id": 1, "method": "initialize",
     "params": {"protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "dsh-probe", "version": "0.0.0"}}},
    {"jsonrpc": "2.0", "method": "notifications/initialized"},
    {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
]

proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE, text=True, encoding="utf-8",
                        errors="replace", bufsize=1)

lines = queue.Queue()


def pump(stream, tag):
    for line in stream:
        lines.put((tag, line))
    lines.put((tag, None))


threading.Thread(target=pump, args=(proc.stdout, "out"), daemon=True).start()
threading.Thread(target=pump, args=(proc.stderr, "err"), daemon=True).start()

proc.stdin.write("\n".join(json.dumps(m) for m in msgs) + "\n")
proc.stdin.flush()

got = {}
stdout_lines, stderr_lines = [], []
deadline = time.time() + 90
while time.time() < deadline and len(got) < 2:
    try:
        tag, line = lines.get(timeout=1)
    except queue.Empty:
        continue
    if line is None:
        continue
    if tag == "err":
        stderr_lines.append(line.rstrip())
        continue
    stdout_lines.append(line.rstrip())
    s = line.strip()
    if s.startswith("{"):
        try:
            msg = json.loads(s)
        except json.JSONDecodeError:
            continue
        if "id" in msg and ("result" in msg or "error" in msg):
            got[msg["id"]] = msg

proc.kill()
try:
    proc.wait(timeout=10)
except subprocess.TimeoutExpired:
    pass

print("STDOUT non-JSON lines:", sum(1 for l in stdout_lines if not l.startswith("{")))
for line in stdout_lines[:6]:
    print("  >", line[:160])
print("STDERR first lines:", len(stderr_lines))
for line in stderr_lines[:6]:
    print("  !", line[:160])

init = got.get(1)
tools_msg = got.get(2)
if init and "result" in init:
    print("INIT OK:", json.dumps(init["result"].get("serverInfo"), ensure_ascii=False),
          "protocol:", init["result"].get("protocolVersion"))
else:
    print("INIT FAIL:", json.dumps(init, ensure_ascii=False)[:400] if init else "no response")

if tools_msg and "result" in tools_msg:
    tools = tools_msg["result"].get("tools", [])
    print("TOOLS:", len(tools))
    print(", ".join(t["name"] for t in tools))
else:
    print("TOOLS FAIL:", json.dumps(tools_msg, ensure_ascii=False)[:400] if tools_msg else "no response")

sys.exit(0 if (init and tools_msg) else 1)
