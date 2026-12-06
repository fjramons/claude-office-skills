"""mcpclient - minimal MCP stdio client for the ArtCraft apps, started through scripts/mcp-launch.

    with App("gridcraft", stage) as g:
        g.tool("open_workbook", path=...)
        g.cmd("view.freezePanes", cell="A2")

The app is confined to `stage` (its read and write root), which must be a folder the Flatpak
sandbox can see (not /tmp). Standard library only.
"""
import json
import os
import select
import subprocess
import sys
import time
from pathlib import Path

PLUGIN = Path(__file__).resolve().parents[2]
# the tool that runs any command by id, and the name of its id argument, per app
COMMAND_TOOL = {"gridcraft": ("execute_command", "command"), "deckcraft": ("run_command", "command"),
                "wordcraft": ("execute", "command"), "pdfcraft": ("command_run", "command")}


class App:
    def __init__(self, app, stage, client="office-skills"):
        self.app = app
        env = dict(os.environ, CLAUDE_PROJECT_DIR=str(stage), OFFICE_MCP_READ_ROOTS="", OFFICE_MCP_WRITE_ROOTS="")
        self.p = subprocess.Popen([sys.executable, "-I", str(PLUGIN / "scripts" / "mcp-launch"), app],
                                  stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                  text=True, cwd=stage, env=env)
        self.n = 0
        self._rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                 "clientInfo": {"name": client, "version": "1"}})
        self.p.stdin.write(json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n")
        self.p.stdin.flush()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def _rpc(self, method, params, timeout=180):
        self.n += 1
        self.p.stdin.write(json.dumps({"jsonrpc": "2.0", "id": self.n, "method": method, "params": params}) + "\n")
        self.p.stdin.flush()
        end = time.time() + timeout
        while time.time() < end:
            r, _, _ = select.select([self.p.stdout], [], [], 1)
            if not r:
                if self.p.poll() is not None:
                    break
                continue
            line = self.p.stdout.readline()
            if not line:
                break
            try:
                msg = json.loads(line)
            except ValueError:
                continue
            if msg.get("id") == self.n:
                if "error" in msg:
                    raise RuntimeError(f"{method}: {msg['error'].get('message', msg['error'])}")
                return msg.get("result")
        err = self.p.stderr.read() if self.p.poll() is not None else ""
        if self.p.poll() == 5:
            raise FileNotFoundError(f"{self.app} is not installed")
        raise RuntimeError(f"{self.app} did not answer {method}" + (f": {err.strip()[-400:]}" if err else ""))

    def tool(self, tool_name, /, **args):
        name = tool_name
        res = self._rpc("tools/call", {"name": name, "arguments": args})
        texts = [c.get("text", "") for c in (res or {}).get("content", []) if c.get("type") == "text"]
        if (res or {}).get("isError"):
            raise RuntimeError(f"{name} {json.dumps(args, ensure_ascii=False)[:200]}: {' '.join(texts)[:400]}")
        raw = "\n".join(texts)
        try:
            return json.loads(raw) if raw else None
        except ValueError:
            return raw

    def cmd(self, command, /, **params):
        tool, key = COMMAND_TOOL[self.app]
        return self.tool(tool, **{key: command, "params": params})

    def close(self):
        try:
            self.p.stdin.close()
            self.p.wait(timeout=10)
        except Exception:
            self.p.kill()
