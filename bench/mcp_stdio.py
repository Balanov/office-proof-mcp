"""Small stdio MCP client used by the head-to-head benchmark (stdlib only)."""
from __future__ import annotations

import json
import os
import queue
import subprocess
import threading
import time
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]


class McpError(RuntimeError):
    pass


def result_text(result: dict[str, Any]) -> str:
    """Concatenate all text content blocks returned to the model."""
    blocks = result.get("content") or []
    texts = [block.get("text", "") for block in blocks if isinstance(block, dict) and block.get("type") == "text"]
    if texts:
        return "\n".join(texts)
    if "structuredContent" in result:
        return json.dumps(result["structuredContent"], ensure_ascii=False, separators=(",", ":"))
    return json.dumps(result, ensure_ascii=False, separators=(",", ":"))


class StdioClient:
    def __init__(self, command: list[str], cwd: str | Path | None = None, env: dict[str, str] | None = None,
                 timeout: float = 180.0, name: str = "server") -> None:
        self.name = name
        self.timeout = timeout
        self.command = list(command)
        self._stderr: list[str] = []
        self._noise: list[str] = []
        self._queue: queue.Queue[str | None] = queue.Queue()
        self._next_id = 0
        proc_env = dict(os.environ)
        if env:
            proc_env.update(env)
        self.proc = subprocess.Popen(
            self.command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", errors="replace", cwd=str(cwd or ROOT), env=proc_env, bufsize=1,
        )
        threading.Thread(target=self._pump_stdout, daemon=True).start()
        threading.Thread(target=self._pump_stderr, daemon=True).start()

    def _pump_stdout(self) -> None:
        try:
            for line in self.proc.stdout:
                self._queue.put(line)
        finally:
            self._queue.put(None)

    def _pump_stderr(self) -> None:
        try:
            for line in self.proc.stderr:
                self._stderr.append(line.rstrip())
                if len(self._stderr) > 300:
                    self._stderr.pop(0)
        except Exception:
            pass

    def stderr_tail(self, lines: int = 20) -> str:
        return "\n".join(self._stderr[-lines:])

    def _alive(self) -> None:
        if self.proc.poll() is not None:
            raise McpError(f"{self.name} exited with code {self.proc.returncode}: {self.stderr_tail()}")

    def _send(self, message: dict[str, Any]) -> None:
        if self.proc.stdin is None:
            raise McpError(f"{self.name} stdin is closed")
        try:
            self.proc.stdin.write(json.dumps(message, ensure_ascii=False) + "\n")
            self.proc.stdin.flush()
        except Exception as exc:
            raise McpError(f"{self.name} write failed: {type(exc).__name__}: {exc}; {self.stderr_tail()}") from exc

    def request(self, method: str, params: dict[str, Any] | None = None,
                timeout: float | None = None, notification: bool = False) -> dict[str, Any] | None:
        message: dict[str, Any] = {"jsonrpc": "2.0", "method": method}
        if not notification:
            self._next_id += 1
            message["id"] = self._next_id
        if params is not None:
            message["params"] = params
        self._send(message)
        if notification:
            return None
        deadline = time.monotonic() + (timeout if timeout is not None else self.timeout)
        wanted_id = message["id"]
        while True:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise McpError(f"{self.name} timed out waiting for {method}: {self.stderr_tail()}")
            try:
                line = self._queue.get(timeout=remaining)
            except queue.Empty:
                raise McpError(f"{self.name} timed out waiting for {method}: {self.stderr_tail()}") from None
            if line is None:
                raise McpError(f"{self.name} closed stdout while waiting for {method}: {self.stderr_tail()}")
            stripped = line.strip()
            if not stripped:
                continue
            try:
                response = json.loads(stripped)
            except json.JSONDecodeError:
                self._noise.append(stripped)
                continue
            if not isinstance(response, dict):
                continue
            if response.get("id") != wanted_id:
                continue
            return response

    def initialize(self, version: str = "2025-06-18", timeout: float | None = None) -> dict[str, Any]:
        response = self.request("initialize", {
            "protocolVersion": version, "capabilities": {},
            "clientInfo": {"name": "office-proof-bench", "version": "1.0"},
        }, timeout=timeout)
        if response is None or "error" in response:
            raise McpError(f"{self.name} initialize failed: {response}")
        self.request("notifications/initialized", notification=True)
        return response["result"]

    def list_tools(self, timeout: float | None = None) -> list[dict[str, Any]]:
        response = self.request("tools/list", timeout=timeout)
        if response is None or "error" in response:
            raise McpError(f"{self.name} tools/list failed: {response}")
        return response["result"].get("tools", [])

    def call_tool(self, name: str, arguments: dict[str, Any], timeout: float | None = None) -> dict[str, Any]:
        response = self.request("tools/call", {"name": name, "arguments": arguments}, timeout=timeout)
        if response is None or "error" in response:
            raise McpError(f"{self.name} {name} RPC error: {response}")
        result = response.get("result")
        if not isinstance(result, dict):
            raise McpError(f"{self.name} {name} returned no result object: {response}")
        return result

    def call_tool_ok(self, name: str, arguments: dict[str, Any], timeout: float | None = None) -> dict[str, Any]:
        result = self.call_tool(name, arguments, timeout=timeout)
        if result.get("isError"):
            raise McpError(f"{self.name} {name} tool error: {result_text(result)[:500]}")
        return result

    def close(self) -> None:
        try:
            if self.proc.stdin:
                self.proc.stdin.close()
        except Exception:
            pass
        try:
            self.proc.wait(timeout=10)
        except Exception:
            try:
                self.proc.kill()
                self.proc.wait(timeout=10)
            except Exception:
                pass
        for stream in (self.proc.stdout, self.proc.stderr):
            try:
                if stream:
                    stream.close()
            except Exception:
                pass
