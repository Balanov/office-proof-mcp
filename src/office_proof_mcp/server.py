"""JSON-RPC 2.0 / MCP server, transport-agnostic.

Supports the initialize handshake for 2025-06-18 and 2025-11-25, and stateless
2026-07-28 calls to tools/list and tools/call without initialize. Tool failures
are results with isError=true; protocol failures are JSON-RPC errors.
"""
from __future__ import annotations

import json
from typing import Any

from mcp_attest import jsonrpc

from . import __version__
from .tools import call_tool, has_tool, list_tools

PROTOCOL_VERSIONS = ("2026-07-28", "2025-11-25", "2025-06-18")
DEFAULT_PROTOCOL_VERSION = "2026-07-28"
SERVER_INFO = {"name": "office-proof-mcp", "version": __version__, "title": "office-proof-mcp"}
INSTRUCTIONS = (
    "Use compact docx_*, xlsx_* and pptx_* read tools to inspect only what you need, "
    "write tools for edits, then call office_verify before delivering a file. proven is true "
    "only when every blocking check passed; an unavailable formula backend is skipped and never proven."
)

PARSE_ERROR = jsonrpc.PARSE_ERROR
INVALID_REQUEST = jsonrpc.INVALID_REQUEST
METHOD_NOT_FOUND = jsonrpc.METHOD_NOT_FOUND
INVALID_PARAMS = jsonrpc.INVALID_PARAMS
INTERNAL_ERROR = jsonrpc.INTERNAL_ERROR


class RpcError(Exception):
    def __init__(self, code: int, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


def encode_message(message: dict[str, Any]) -> str:
    return json.dumps(message, ensure_ascii=False, separators=(",", ":"))


def _error(request_id: Any, code: int, message: str) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": request_id, "error": {"code": code, "message": message}}


def _result(request_id: Any, result: Any) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": request_id, "result": result}


def _initialize(params: dict[str, Any]) -> dict[str, Any]:
    requested = params.get("protocolVersion")
    if requested is not None and not isinstance(requested, str):
        raise RpcError(INVALID_PARAMS, "protocolVersion must be a string")
    version = requested if requested in PROTOCOL_VERSIONS else DEFAULT_PROTOCOL_VERSION
    return {
        "protocolVersion": version,
        "capabilities": {"tools": {"listChanged": False}},
        "serverInfo": SERVER_INFO,
        "instructions": INSTRUCTIONS,
    }


def _tools_call(params: dict[str, Any]) -> dict[str, Any]:
    name = params.get("name")
    if not isinstance(name, str) or not name:
        raise RpcError(INVALID_PARAMS, "tools/call requires params.name")
    arguments = params.get("arguments")
    if arguments is None:
        arguments = {}
    if not isinstance(arguments, dict):
        raise RpcError(INVALID_PARAMS, "tools/call arguments must be an object")
    if not has_tool(name):
        raise RpcError(INVALID_PARAMS, f"Unknown tool: {name}")
    return call_tool(name, arguments)


def handle_message(message: Any) -> dict[str, Any] | None:
    if not isinstance(message, dict):
        return _error(None, INVALID_REQUEST, "Invalid Request: a JSON-RPC object is required")
    request_id = message.get("id")
    if message.get("jsonrpc") != "2.0" or not isinstance(message.get("method"), str):
        return _error(request_id, INVALID_REQUEST, "Invalid Request")
    method = message["method"]
    is_notification = "id" not in message
    params = message.get("params")
    if params is None:
        params = {}
    if not isinstance(params, dict):
        return None if is_notification else _error(request_id, INVALID_PARAMS, "params must be an object")
    if method in ("notifications/initialized", "notifications/cancelled"):
        return None if is_notification else _result(request_id, {})
    if is_notification:
        return None
    try:
        if method == "initialize":
            return _result(request_id, _initialize(params))
        if method == "ping":
            return _result(request_id, {})
        if method == "tools/list":
            return _result(request_id, {"tools": list_tools()})
        if method == "tools/call":
            return _result(request_id, _tools_call(params))
        raise RpcError(METHOD_NOT_FOUND, f"Method not found: {method}")
    except RpcError as exc:
        return _error(request_id, exc.code, exc.message)
    except Exception as exc:
        return _error(request_id, INTERNAL_ERROR, f"{type(exc).__name__}: {exc}")


def handle_raw(text: str) -> dict[str, Any] | None:
    try:
        message = json.loads(text)
    except (json.JSONDecodeError, TypeError) as exc:
        return _error(None, PARSE_ERROR, f"Parse error: {exc}")
    return handle_message(message)
