import _support
import json
import os
import subprocess
import sys
import threading
import unittest
import urllib.error
import urllib.request

from office_proof_mcp import __version__
from office_proof_mcp.transport_http import create_http_server


def rpc(method, params=None, request_id=1):
    msg = {"jsonrpc": "2.0", "id": request_id, "method": method}
    if params is not None:
        msg["params"] = params
    return msg


class StdioTests(unittest.TestCase):
    def test_handshake_stateless_tools_and_errors(self):
        with _support.workdir("stdio") as tmp:
            env = dict(os.environ, PYTHONPATH=str(_support.SRC))
            proc = subprocess.Popen(
                [sys.executable, "-m", "office_proof_mcp", "stdio"],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                text=True, encoding="utf-8", env=env,
            )
            def ask(message):
                proc.stdin.write(json.dumps(message) + "\n")
                proc.stdin.flush()
                return json.loads(proc.stdout.readline())
            try:
                init = ask(rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "t", "version": "0"}}))
                self.assertEqual(init["result"]["protocolVersion"], "2025-06-18")
                self.assertEqual(init["result"]["serverInfo"]["name"], "office-proof-mcp")
                proc.stdin.write(json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n")
                proc.stdin.flush()
                listing = ask(rpc("tools/list"))
                self.assertEqual(len(listing["result"]["tools"]), 18)
                made = ask(rpc("tools/call", {"name": "docx_create", "arguments": {
                    "path": str(tmp / "s.docx"), "content": [{"type": "paragraph", "text": "Hi"}],
                }}))
                self.assertFalse(made["result"]["isError"], made)
                stateless = ask(rpc("tools/call", {"name": "docx_outline", "arguments": {"path": str(tmp / "s.docx")}}))
                self.assertEqual(stateless["result"]["structuredContent"]["paragraphs"][0]["text"], "Hi")
                tool_err = ask(rpc("tools/call", {"name": "docx_outline", "arguments": {"path": ""}}))
                self.assertNotIn("error", tool_err)
                self.assertTrue(tool_err["result"]["isError"])
                self.assertEqual(ask(rpc("nope"))["error"]["code"], -32601)
                self.assertEqual(ask(rpc("tools/call", {"name": "nope", "arguments": {}}))["error"]["code"], -32602)
                proc.stdin.write("not json\n")
                proc.stdin.flush()
                parse_error = json.loads(proc.stdout.readline())
                self.assertEqual(parse_error["error"]["code"], -32700)
                self.assertIsNone(parse_error["id"])
            finally:
                proc.stdin.close()
                proc.wait(timeout=10)
                proc.stdout.close()

    def test_cli_version(self):
        env = dict(os.environ, PYTHONPATH=str(_support.SRC))
        out = subprocess.check_output([sys.executable, "-m", "office_proof_mcp", "--version"], env=env, text=True)
        self.assertIn(__version__, out)


class HttpTests(unittest.TestCase):
    def setUp(self):
        self.server = create_http_server("127.0.0.1", 0, "/mcp")
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.url = f"http://127.0.0.1:{self.server.server_address[1]}/mcp"

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=5)

    def post(self, payload, accept="application/json", path="/mcp", raw=None, content_type="application/json"):
        data = raw if raw is not None else json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            self.url.rsplit("/mcp", 1)[0] + path, data=data, method="POST",
            headers={"Content-Type": content_type, "Accept": accept},
        )
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                return resp.status, resp.headers, resp.read().decode("utf-8")
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8")
            status = exc.code
            exc.close()
            return status, None, body

    def test_http_json_sse_stateless_and_no_sessions(self):
        status, headers, body = self.post(rpc("tools/list"))
        self.assertEqual(status, 200)
        self.assertIsNone(headers.get("Mcp-Session-Id"))
        self.assertEqual(len(json.loads(body)["result"]["tools"]), 18)

        init = self.post(rpc("initialize", {"protocolVersion": "2025-11-25", "capabilities": {}, "clientInfo": {"name": "t", "version": "0"}}))
        self.assertEqual(json.loads(init[2])["result"]["protocolVersion"], "2025-11-25")
        self.assertIsNone(init[1].get("Mcp-Session-Id"))

        status, headers, body = self.post(rpc("ping"), accept="text/event-stream")
        self.assertEqual(status, 200)
        self.assertIn("text/event-stream", headers.get("Content-Type"))
        self.assertTrue(body.startswith("event: message\ndata: "))
        self.assertIsNone(headers.get("Mcp-Session-Id"))

        status, headers, body = self.post(rpc("ping"), accept="application/json, text/event-stream")
        self.assertIn("application/json", headers.get("Content-Type"))
        self.assertEqual(json.loads(body)["result"], {})

        status, headers, body = self.post({"jsonrpc": "2.0", "method": "notifications/initialized"})
        self.assertEqual(status, 202)
        self.assertEqual(body, "")

        status, _, body = self.post(None, raw=b"{bad json")
        self.assertEqual(status, 400)
        self.assertEqual(json.loads(body)["error"]["code"], -32700)

        status, _, _ = self.post(rpc("ping"), path="/other")
        self.assertEqual(status, 404)
        status, _, _ = self.post(rpc("ping"), content_type="text/plain")
        self.assertEqual(status, 415)

        req = urllib.request.Request(self.url, method="GET")
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req, timeout=10)
        self.assertEqual(ctx.exception.code, 405)
        ctx.exception.close()
        req = urllib.request.Request(self.url, method="DELETE")
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req, timeout=10)
        self.assertEqual(ctx.exception.code, 405)
        ctx.exception.close()

    def test_stateless_tool_call_over_http(self):
        with _support.workdir("http") as tmp:
            created = self.post(rpc("tools/call", {"name": "pptx_create", "arguments": {
                "path": str(tmp / "d.pptx"), "slides": [{"title": "T", "bullets": ["One"]}],
            }}))
            result = json.loads(created[2])["result"]
            self.assertFalse(result["isError"], result)
            read = self.post(rpc("tools/call", {"name": "pptx_slide", "arguments": {"path": str(tmp / "d.pptx"), "index": 1}}))
            payload = json.loads(read[2])["result"]["structuredContent"]
            self.assertIn("One", payload["text"])
            err = self.post(rpc("tools/call", {"name": "nope", "arguments": {}}))
            self.assertEqual(json.loads(err[2])["error"]["code"], -32602)


if __name__ == "__main__":
    unittest.main()
