import _support
import unittest

from office_proof_mcp.consistency import check_consistency
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.xlsx_ops import write_workbook


class ConsistencyTests(unittest.TestCase):
    def test_table_matches_and_mismatch_has_evidence(self):
        with _support.workdir("consistency") as tmp:
            wb = tmp / "source.xlsx"
            write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120], ["Costs", 80]]}])
            good = tmp / "good.pptx"
            write_presentation(good, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"], ["Costs", "80"]], "header": True}}])
            status, _, ev = check_consistency(good, wb)
            self.assertEqual(status, "passed", ev)
            self.assertEqual(ev["matched"], 2)
            self.assertEqual(ev["comparisons"][0]["cell"], "Summary!B2")
            self.assertEqual(ev["comparisons"][0]["workbook_value"], 120)
            bad = tmp / "bad.pptx"
            write_presentation(bad, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "999"]], "header": True}}])
            status, _, ev = check_consistency(bad, wb)
            self.assertEqual(status, "failed")
            self.assertEqual(ev["comparisons"][0]["workbook_value"], 120)
            self.assertEqual(ev["mismatches"][0]["deck_text"], "999")

    def test_explicit_reference(self):
        with _support.workdir("consistency_ref") as tmp:
            wb = tmp / "source.xlsx"
            write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120]]}])
            deck = tmp / "deck.pptx"
            write_presentation(deck, [{"title": "Numbers", "bullets": ["120"]}])
            status, _, ev = check_consistency(deck, wb, [{"slide": 1, "shape": "Body", "cell": "Summary!B2"}])
            self.assertEqual(status, "passed", ev)
            self.assertEqual(ev["matched"], 1)
            bad = tmp / "bad.pptx"
            write_presentation(bad, [{"title": "Numbers", "bullets": ["999"]}])
            status, _, ev = check_consistency(bad, wb, [{"slide": 1, "shape": "Body", "cell": "Summary!B2"}])
            self.assertEqual(status, "failed")
            self.assertEqual(ev["mismatches"][0]["workbook_value"], 120)

    def test_no_matches_fails_closed(self):
        with _support.workdir("consistency_none") as tmp:
            wb = tmp / "source.xlsx"
            write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120]]}])
            deck = tmp / "deck.pptx"
            write_presentation(deck, [{"title": "Text only", "bullets": ["Nothing to compare"]}])
            status, _, ev = check_consistency(deck, wb)
            self.assertEqual(status, "failed")
            self.assertEqual(ev["matched"], 0)


if __name__ == "__main__":
    unittest.main()
