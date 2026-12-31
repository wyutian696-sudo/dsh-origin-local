"""Smoke test for the origin_local MCP server (no Origin window required).

Usage:
    python examples/test_mcp.py [python-exe] [path-to-origin_mcp.py]

Spawns the server over stdio and checks that it answers `initialize` and
`tools/list`. It does NOT call any plotting tool, so Origin is not started.
"""
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.argv[1] if len(sys.argv) > 1 else sys.executable
SERVER = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "..", "origin_mcp.py")

msgs = [
    {"jsonrpc": "2.0", "id": 1, "method": "initialize",
     "params": {"protocolVersion": "2025-06-18", "capabilities": {},
                "clientInfo": {"name": "smoke", "version": "0"}}},
    {"jsonrpc": "2.0", "method": "notifications/initialized"},
    {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
]
payload = "".join(json.dumps(m) + "\n" for m in msgs)

proc = subprocess.Popen([PY, "-u", "-X", "utf8", SERVER],
                        stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE, text=True, encoding="utf-8",
                        errors="replace")
try:
    out, err = proc.communicate(payload, timeout=60)
except subprocess.TimeoutExpired:
    proc.kill()
    out, err = proc.communicate()

ok = True
for line in out.splitlines():
    line = line.strip()
    if not line:
        continue
    data = json.loads(line)
    if data.get("id") == 1:
        info = data.get("result", {}).get("serverInfo", {})
        print("initialize OK:", info)
    elif data.get("id") == 2:
        names = [t["name"] for t in data.get("result", {}).get("tools", [])]
        print("tools (%d): %s" % (len(names), ", ".join(names)))
        if len(names) < 10:
            ok = False
if not ok:
    print("FAILED")
    sys.exit(1)
print("smoke test passed")
