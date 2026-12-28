"""Streamable HTTP transport: one POST, one JSON or SSE answer, no sessions."""
from __future__ import annotations

import os
import sys
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

from .server import PARSE_ERROR, encode_message, handle_raw

MAX_BODY = 4 * 1024 * 1024


class OfficeProofHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self, address, path: str):
        super().__init__(address, Handler)
        self.mcp_path = path if path.startswith("/") else "/" + path
        self.dispatch_lock = threading.Lock()


class Handler(BaseHTTPRequestHandler):
    server_version = "OfficeProofMCP/0.1"
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):  # noqa: A002 - signature fixed by base class
        if os.environ.get("OFFICE_PROOF_HTTP_LOG") == "1":
            sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))

    def _send(self, code: int, body: bytes = b"", content_type: str | None = None) -> None:
        self.send_response(code)
        if content_type:
            self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        if code == 405:
            self.send_header("Allow", "POST")
        self.end_headers()
        if body and self.command != "HEAD":
            self.wfile.write(body)

    def do_POST(self):  # noqa: N802 - name fixed by base class
        if urlparse(self.path).path != self.server.mcp_path:
            self._send(404, b'{"error":"not found"}', "application/json")
            return
        if not (self.headers.get("Content-Type") or "").lower().startswith("application/json"):
            self._send(415, b'{"error":"Content-Type must be application/json"}', "application/json")
            return
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            self._send(411, b'{"error":"Content-Length required"}', "application/json")
            return
        if length < 0 or length > MAX_BODY:
            self._send(413, b'{"error":"request body too large"}', "application/json")
            return
        try:
            text = self.rfile.read(length).decode("utf-8")
        except UnicodeDecodeError:
            self._send(400, b'{"error":"body must be UTF-8"}', "application/json")
            return
        with self.server.dispatch_lock:
            response = handle_raw(text)
        if response is None:
            self._send(202)
            return
        encoded = encode_message(response)
        if isinstance(response.get("error"), dict) and response["error"].get("code") == PARSE_ERROR:
            self._send(400, encoded.encode("utf-8"), "application/json")
            return
        accept = (self.headers.get("Accept") or "").lower()
        wants_sse = "text/event-stream" in accept and "application/json" not in accept
        if wants_sse:
            body = ("event: message\ndata: " + encoded + "\n\n").encode("utf-8")
            self._send(200, body, "text/event-stream")
        else:
            self._send(200, encoded.encode("utf-8"), "application/json")

    def do_GET(self):  # noqa: N802
        self._send(405, b'{"error":"use POST"}', "application/json")

    def do_DELETE(self):  # noqa: N802
        self._send(405, b'{"error":"this server has no sessions"}', "application/json")

    def do_PUT(self):  # noqa: N802
        self._send(405, b'{"error":"use POST"}', "application/json")

    def do_PATCH(self):  # noqa: N802
        self._send(405, b'{"error":"use POST"}', "application/json")

    def do_HEAD(self):  # noqa: N802
        self._send(405)


def create_http_server(host: str = "127.0.0.1", port: int = 8765, path: str = "/mcp") -> OfficeProofHTTPServer:
    return OfficeProofHTTPServer((host, int(port)), path)


def serve_http(host: str = "127.0.0.1", port: int = 8765, path: str = "/mcp") -> int:
    server = create_http_server(host, port, path)
    sys.stderr.write(f"office-proof-mcp listening on http://{host}:{server.server_address[1]}{server.mcp_path}\n")
    sys.stderr.flush()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0
