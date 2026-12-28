import _support
import unittest

from pptx import Presentation

from office_proof_mcp.errors import ToolError
from office_proof_mcp.pptx_ops import (
    pptx_add_slide, pptx_outline, pptx_slide, write_presentation,
)


class PptxToolTests(unittest.TestCase):
    def test_slide_outline_read_and_add_slide_with_table(self):
        with _support.workdir("pptx_tools") as tmp:
            path = tmp / "deck.pptx"
            write_presentation(path, [
                {"title": "Results", "bullets": ["Revenue up", "Costs down"], "notes": "Say thanks"},
                {"title": "Summary", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"]], "header": True}},
            ])
            outline = pptx_outline(path)
            self.assertEqual(outline["slide_count"], 2)
            self.assertEqual(outline["slides"][0]["title"], "Results")
            self.assertEqual(outline["slides"][1]["tables"], [{"rows": 2, "cols": 2}])
            slide = pptx_slide(path, 1)
            self.assertIn("Revenue up", slide["text"])
            self.assertEqual(slide["tables"], [])
            self.assertNotIn("notes", slide)
            self.assertIn("Say thanks", pptx_slide(path, 1, include_notes=True)["notes"])
            with self.assertRaises(ToolError):
                pptx_slide(path, 99)

            receipt = pptx_add_slide(path, {
                "title": "Numbers",
                "table": {"rows": [["Metric", "Value"], ["Revenue", "120"]], "header": True},
            })
            self.assertTrue(receipt["ok"])
            self.assertEqual(receipt["slides"], 3)
            self.assertEqual(receipt["index"], 3)
            prs = Presentation(str(path))
            self.assertEqual(len(prs.slides), 3)
            table = next(s for s in prs.slides[2].shapes if s.has_table).table
            self.assertEqual(table.cell(1, 1).text, "120")
            self.assertEqual(table.cell(0, 1).text, "Value")


if __name__ == "__main__":
    unittest.main()
