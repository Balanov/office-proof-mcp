import _support
import json
import os
import subprocess
import sys
import unittest

from office_proof_mcp.server import PROTOCOL_VERSIONS, handle_message, handle_raw

EXPECTED = {
    "docx_create", "docx_outline", "docx_find", "docx_paragraph", "docx_table", "docx_replace",
    "xlsx_create", "xlsx_sheets", "xlsx_range", "xlsx_find", "xlsx_formulas", "xlsx_set_cells", "xlsx_rename_sheet",
    "pptx_create", "pptx_outline", "pptx_slide", "pptx_add_slide", "office_verify",
}


def rpc(method, params=None, request_id=1):
    msg = {"jsonrpc": "2.0", "id": request_id, "method": method}
    if params is not None:
        msg["params"] = params
    return msg


class ProtocolTests(unittest.TestCase):
    def test_tools_list_is_complete_and_lazy(self):
        response = handle_message(rpc("tools/list"))
        tools = response["result"]["tools"]
        names = {tool["name"] for tool in tools}
        self.assertEqual(names, EXPECTED)
        self.assertEqual(len(tools), len(EXPECTED))
        for tool in tools:
            self.assertIn("inputSchema", tool)
            self.assertTrue(tool["description"])
        code = ("import sys; from office_proof_mcp.server import handle_message; "
                "handle_message({'jsonrpc':'2.0','id':1,'method':'tools/list'}); "
                "print([m for m in ('docx','openpyxl','pptx','formulas') if m in sys.modules])")
        env = dict(os.environ, PYTHONPATH=str(_support.SRC))
        out = subprocess.check_output([sys.executable, "-c", code], env=env, text=True, encoding="utf-8")
        self.assertEqual(out.strip(), "[]")

    def test_initialize_revisions_and_stateless_calls(self):
        for version in ("2025-06-18", "2025-11-25", "2026-07-28"):
            response = handle_message(rpc("initialize", {
                "protocolVersion": version, "capabilities": {},
                "clientInfo": {"name": "test", "version": "0"},
            }))
            result = response["result"]
            self.assertEqual(result["protocolVersion"], version)
            self.assertEqual(result["serverInfo"]["name"], "office-proof-mcp")
            self.assertIn("tools", result["capabilities"])
            self.assertTrue(result["instructions"])
        fallback = handle_message(rpc("initialize", {"protocolVersion": "1999-01-01"}))
        self.assertIn(fallback["result"]["protocolVersion"], PROTOCOL_VERSIONS)
        bad_version = handle_message(rpc("initialize", {"protocolVersion": 123}))
        self.assertEqual(bad_version["error"]["code"], -32602)
        stateless = handle_message(rpc("tools/call", {"name": "docx_outline", "arguments": {"path": ""}}))
        self.assertNotIn("error", stateless)
        self.assertTrue(stateless["result"]["isError"])
        with _support.workdir("protocol") as tmp:
            path = tmp / "book.xlsx"
            created = handle_message(rpc("tools/call", {"name": "xlsx_create", "arguments": {
                "path": str(path), "sheets": [{"name": "S", "rows": [["Value", 2], ["Double", {"formula": "=B1*3"}]]}],
            }}))
            self.assertFalse(created["result"]["isError"], created)
            listed = handle_message(rpc("tools/call", {"name": "xlsx_formulas", "arguments": {"path": str(path)}}))
            payload = listed["result"]["structuredContent"]
            self.assertEqual(payload["count"], 1)
            self.assertEqual(payload["formulas"][0]["formula"], "=B1*3")
            self.assertEqual(payload["formulas"][0]["cached"], 6)

    def test_protocol_errors_and_tool_error_results(self):
        self.assertEqual(handle_message(rpc("nope"))["error"]["code"], -32601)
        self.assertEqual(handle_message(rpc("resources/list"))["error"]["code"], -32601)
        self.assertEqual(handle_message(rpc("tools/call", {"name": "nope", "arguments": {}}))["error"]["code"], -32602)
        self.assertEqual(handle_message(rpc("tools/call", {"arguments": {}}))["error"]["code"], -32602)
        self.assertEqual(handle_message(rpc("tools/call", {"name": "docx_outline", "arguments": []}))["error"]["code"], -32602)
        self.assertEqual(handle_raw("{bad json")["error"]["code"], -32700)
        self.assertEqual(handle_message({"jsonrpc": "1.0", "id": 1, "method": "ping"})["error"]["code"], -32600)
        self.assertEqual(handle_message(rpc("ping"))["result"], {})
        self.assertIsNone(handle_message({"jsonrpc": "2.0", "method": "notifications/initialized"}))
        self.assertIsNone(handle_message({"jsonrpc": "2.0", "method": "nope/notification"}))


if __name__ == "__main__":
    unittest.main()
