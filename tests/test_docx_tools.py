import _support
import unittest

from docx import Document

from office_proof_mcp.docx_ops import (
    docx_find, docx_outline, docx_paragraph, docx_replace, docx_table, write_docx,
)
from office_proof_mcp.errors import ToolError


class DocxToolTests(unittest.TestCase):
    def setUp(self):
        self._ctx = _support.workdir("docx_tools")
        self.tmp = self._ctx.__enter__()
        self.addCleanup(self._ctx.__exit__, None, None, None)
        self.path = self.tmp / "brief.docx"
        write_docx(self.path, [
            {"type": "heading", "text": "Quarterly brief", "level": 1},
            {"type": "paragraph", "text": "Revenue grew by 20 percent."},
            {"type": "paragraph", "text": "Pipeline mentions zephyr once."},
            {"type": "table", "header": True, "rows": [["Metric", "Value"], ["Revenue", "120"]]},
        ])

    def test_compact_reads(self):
        outline = docx_outline(self.path)
        self.assertEqual(outline["paragraphs"][1]["text"], "Revenue grew by 20 percent.")
        self.assertEqual(outline["tables"], [{"index": 0, "rows": 2, "cols": 2}])
        self.assertEqual(docx_find(self.path, "zephyr")["matches"][0]["index"], 2)
        self.assertEqual(docx_paragraph(self.path, 2)["text"], "Pipeline mentions zephyr once.")
        self.assertEqual(docx_table(self.path, 0)["rows"][1], ["Revenue", "120"])
        with self.assertRaises(ToolError):
            docx_paragraph(self.path, 99)
        with self.assertRaises(ToolError):
            docx_table(self.path, 9)

    def test_replace_paragraph_and_receipt(self):
        receipt = docx_replace(self.path, index=1, text="Revenue grew by 25 percent.")
        self.assertEqual(receipt["replaced"], 1)
        self.assertTrue(receipt["ok"])
        self.assertEqual(len(receipt["sha256"]), 64)
        self.assertEqual(Document(str(self.path)).paragraphs[1].text, "Revenue grew by 25 percent.")
        with self.assertRaises(ToolError):
            docx_replace(self.path, index=99, text="nope")

    def test_replace_substring_requires_match(self):
        receipt = docx_replace(self.path, index=1, find="20 percent", replace="25 percent")
        self.assertEqual(receipt["replaced"], 1)
        self.assertEqual(Document(str(self.path)).paragraphs[1].text, "Revenue grew by 25 percent.")
        with self.assertRaises(ToolError):
            docx_replace(self.path, find="not present", replace="x")


if __name__ == "__main__":
    unittest.main()
