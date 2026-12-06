"""Minimal MCP stdio client (stdlib only) for driving OneNoteMcp.exe in QA runs.

stdout of the server is the protocol; stderr is captured for the report.
"""
from __future__ import annotations

import json
import queue
import subprocess
import threading
import time


class McpError(RuntimeError):
    pass


class McpClient:
    def __init__(self, exe: str, env: dict | None = None):
        self.proc = subprocess.Popen(
            [exe], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", bufsize=1, env=env)
        self._next_id = 0
        self._out: "queue.Queue[str | None]" = queue.Queue()
        self.stderr_lines: list[str] = []
        threading.Thread(target=self._pump_out, daemon=True).start()
        threading.Thread(target=self._pump_err, daemon=True).start()
        self.server_info: dict = {}
        self.instructions: str | None = None
        self.last_images: list = []

    def _pump_out(self):
        for line in self.proc.stdout:
            self._out.put(line)
        self._out.put(None)

    def _pump_err(self):
        for line in self.proc.stderr:
            self.stderr_lines.append(line.rstrip("\n"))

    def _send(self, msg: dict):
        self.proc.stdin.write(json.dumps(msg) + "\n")
        self.proc.stdin.flush()

    def request(self, method: str, params: dict | None = None, timeout: float = 120):
        self._next_id += 1
        rid = self._next_id
        self._send({"jsonrpc": "2.0", "id": rid, "method": method, "params": params or {}})
        deadline = time.time() + timeout
        while True:
            remaining = deadline - time.time()
            if remaining <= 0:
                raise McpError(f"timeout after {timeout}s waiting for {method}")
            try:
                line = self._out.get(timeout=remaining)
            except queue.Empty:
                raise McpError(f"timeout after {timeout}s waiting for {method}")
            if line is None:
                raise McpError("server exited: " + " | ".join(self.stderr_lines[-5:]))
            line = line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError:
                continue  # not protocol noise we care about
            if msg.get("id") == rid and ("result" in msg or "error" in msg):
                if "error" in msg:
                    raise McpError(f"{method}: {msg['error']}")
                return msg["result"]
            # notifications / server requests are ignored

    def initialize(self):
        res = self.request("initialize", {
            "protocolVersion": "2025-06-18", "capabilities": {},
            "clientInfo": {"name": "live-qa", "version": "1"}})
        self._send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        self.server_info = res.get("serverInfo", {})
        self.instructions = res.get("instructions")
        return res

    def list_tools(self):
        return self.request("tools/list")["tools"]

    def call(self, name: str, args: dict | None = None, timeout: float = 300):
        """Returns (text, is_error, seconds)."""
        t0 = time.time()
        res = self.request("tools/call", {"name": name, "arguments": args or {}}, timeout)
        text = "".join(c.get("text", "") for c in res.get("content", []) if c.get("type") == "text")
        self.last_images = [c for c in res.get("content", []) if c.get("type") == "image"]
        return text, bool(res.get("isError")), time.time() - t0

    def call_json(self, name: str, args: dict | None = None, timeout: float = 300):
        text, is_err, secs = self.call(name, args, timeout)
        try:
            return json.loads(text), is_err, secs
        except json.JSONDecodeError:
            return text, is_err, secs

    def close(self):
        try:
            self.proc.stdin.close()
            self.proc.wait(timeout=5)
        except Exception:
            self.proc.kill()
