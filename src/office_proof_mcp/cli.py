"""Command-line entry: office-proof-mcp [stdio|http]."""
from __future__ import annotations

import argparse
import os
from typing import Any

from . import __version__
from .transport_http import serve_http
from .transport_stdio import serve_stdio


def _env_port(default: int = 8765) -> int:
    raw = os.environ.get("OFFICE_PROOF_PORT")
    if not raw:
        return default
    try:
        return int(raw)
    except ValueError:
        return default


def main(argv: Any = None) -> int:
    parser = argparse.ArgumentParser(
        prog="office-proof-mcp",
        description="Local-first MCP server for reading, editing and proving Word, Excel and PowerPoint files.",
    )
    parser.add_argument("transport", nargs="?", choices=("stdio", "http"), default="stdio")
    parser.add_argument("--host", default=os.environ.get("OFFICE_PROOF_HOST", "127.0.0.1"))
    parser.add_argument("--port", type=int, default=_env_port())
    parser.add_argument("--path", default=os.environ.get("OFFICE_PROOF_PATH", "/mcp"))
    parser.add_argument("--version", action="version", version=f"office-proof-mcp {__version__}")
    args = parser.parse_args(argv)
    if args.transport == "http":
        return serve_http(args.host, args.port, args.path)
    return serve_stdio()
