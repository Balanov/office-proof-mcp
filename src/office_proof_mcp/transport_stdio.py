"""Newline-delimited JSON-RPC over stdio; nothing but protocol goes to stdout."""
from __future__ import annotations

import sys
from typing import Any

from .server import encode_message, handle_raw


def serve_stdio(stdin: Any = None, stdout: Any = None) -> int:
    source = stdin if stdin is not None else sys.stdin
    sink = stdout if stdout is not None else sys.stdout
    for stream in (source, sink):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try:
                reconfigure(encoding="utf-8")
            except Exception:
                pass
    for line in source:
        text = line.strip()
        if not text:
            continue
        response = handle_raw(text)
        if response is None:
            continue
        try:
            sink.write(encode_message(response) + "\n")
            sink.flush()
        except (BrokenPipeError, OSError):
            return 0
    return 0
