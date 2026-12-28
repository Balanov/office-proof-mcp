import _support
import unittest

from docx import Document
from docx.shared import Pt
from pptx import Presentation
from pptx.util import Inches

from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.layout import check_layout, estimate_text_overflow
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.xlsx_ops import write_workbook


class LayoutTests(unittest.TestCase):
    def test_overflow_estimator(self):
        short = estimate_text_overflow([{"text": "Short line", "font_pt": 18}], Inches(4), Inches(1), (91440, 91440, 45720, 45720), 18)
        self.assertFalse(short["overflow"])
        long = estimate_text_overflow([{"text": "word " * 400, "font_pt": 18}], Inches(3), Inches(1), (91440, 91440, 45720, 45720), 18)
        self.assertTrue(long["overflow"])
        self.assertIn("vertical", long["kinds"])
        unbreakable = estimate_text_overflow([{"text": "x" * 600, "font_pt": 20}], Inches(3), Inches(1), (91440, 91440, 45720, 45720), 20)
        self.assertIn("horizontal", unbreakable["kinds"])

    def test_clean_pptx_passes_and_layout_defects_fail(self):
        with _support.workdir("layout") as tmp:
            clean = tmp / "clean.pptx"
            write_presentation(clean, [{"title": "Clean", "bullets": ["Short point"]}])
            self.assertEqual(check_layout(clean, "pptx")[0], "passed", check_layout(clean, "pptx")[2])
            overflow = tmp / "overflow.pptx"
            write_presentation(overflow, [{"title": "Overflow", "bullets": ["word " * 500]}])
            status, _, ev = check_layout(overflow, "pptx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "text_overflow" for f in ev["findings"]))
            off = tmp / "off.pptx"
            write_presentation(off, [{"title": "Off slide", "bullets": ["Point"]}])
            prs = Presentation(str(off)); prs.slides[0].shapes[0].left = -Inches(1); prs.save(str(off))
            status, _, ev = check_layout(off, "pptx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "shape_outside_slide" for f in ev["findings"]))
            empty = tmp / "empty.pptx"
            prs = Presentation(); slide = prs.slides.add_slide(prs.slide_layouts[1]); slide.shapes.title.text = "Only a title"; prs.save(str(empty))
            status, _, ev = check_layout(empty, "pptx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "empty_placeholder" for f in ev["findings"]))

    def test_undeclared_font_in_pptx_and_docx(self):
        with _support.workdir("fonts") as tmp:
            deck = tmp / "font.pptx"
            write_presentation(deck, [{"title": "Fonts", "bullets": ["Point"]}])
            prs = Presentation(str(deck)); prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.name = "Comic Sans MS"; prs.save(str(deck))
            status, _, ev = check_layout(deck, "pptx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "undeclared_font" for f in ev["findings"]))
            doc = tmp / "font.docx"
            write_docx(doc, [{"type": "paragraph", "text": "Font check"}])
            obj = Document(str(doc)); obj.paragraphs[0].runs[0].font.name = "Comic Sans MS"; obj.save(str(doc))
            status, _, ev = check_layout(doc, "docx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "undeclared_font" for f in ev["findings"]))

    def test_clean_docx_passes_and_xlsx_is_skipped(self):
        with _support.workdir("layout_misc") as tmp:
            doc = tmp / "clean.docx"
            write_docx(doc, [{"type": "heading", "text": "Title"}, {"type": "paragraph", "text": "Plain body."}])
            self.assertEqual(check_layout(doc, "docx")[0], "passed", check_layout(doc, "docx")[2])
            book = tmp / "book.xlsx"
            write_workbook(book, [{"name": "S", "rows": [["a", 1]]}])
            status, _, ev = check_layout(book, "xlsx")
            self.assertEqual(status, "skipped")
            self.assertFalse(ev["applicable"])


if __name__ == "__main__":
    unittest.main()
