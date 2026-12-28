import _support
import json
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "bench"))
import corpus
import head_to_head


class BenchHelperTests(unittest.TestCase):
    def test_large_corpus_specs_are_large(self):
        spec = corpus.SPECS["large"]
        self.assertGreaterEqual(spec["docx_paragraphs"], 600)
        self.assertGreaterEqual(spec["pptx_slides"], 30)
        self.assertGreaterEqual(spec["xlsx_rows"], 2000)
        self.assertGreaterEqual(len(spec["docx_term_paragraphs"]), 3)

    def test_small_corpus_builds_ground_truth(self):
        with _support.workdir("bench_small") as tmp:
            built = corpus.build_size_corpus("small", tmp)
            for key in ("docx", "xlsx", "pptx"):
                self.assertTrue(Path(built[key]["path"]).is_file(), key)
            self.assertEqual(len(built["docx"]["term_markers"]), len(corpus.SPECS["small"]["docx_term_paragraphs"]))
            self.assertGreater(len(built["docx"]["table_markers"]), 0)
            self.assertEqual(len(built["xlsx"]["formula_items"]), built["xlsx"]["formula_count"])
            self.assertGreater(built["xlsx"]["formula_count"], 5)
            self.assertGreaterEqual(len(built["pptx"]["target_markers"]), 2)
            self.assertTrue(all(marker.startswith("zephyr-small-") for marker in built["docx"]["term_markers"]))
            self.assertTrue(all(marker.startswith("SlideTarget-small-") for marker in built["pptx"]["target_markers"]))

    def test_defect_corpus_has_required_counts(self):
        with _support.workdir("bench_defects") as tmp:
            built = corpus.build_defect_corpus(tmp)
            self.assertEqual(len(built["defective"]), 13)
            self.assertEqual(len(built["clean"]), 8)
            names = [item["name"] for item in built["defective"] + built["clean"]]
            self.assertEqual(len(names), len(set(names)))
            allowed = {"formulas", "layout", "consistency", "artifact"}
            for item in built["defective"]:
                self.assertIn(item["expected_check"], allowed)
                self.assertTrue(Path(item["path"]).is_file(), item["name"])
            for item in built["clean"]:
                self.assertTrue(Path(item["path"]).is_file(), item["name"])


class HeadToHeadHelperTests(unittest.TestCase):
    def _built(self):
        return {
            "formula_items": [
                {"sheet": "Data", "cell": "F2", "formula": "=B2+C2"},
                {"sheet": "Summary", "cell": "B2", "formula": "=SUM(Data!F2:F2)"},
            ],
            "term_markers": ["zephyr-test-01", "zephyr-test-02"],
            "table_markers": ["TableCell-test-r1-c1"],
            "target_markers": ["SlideTarget-test-line1", "SlideTarget-test-line2"],
        }

    def test_formula_set_equivalence_from_our_json(self):
        built = self._built()
        good = json.dumps({"count": 2, "formulas": [
            {"sheet": "Data", "cell": "F2", "formula": "=B2+C2", "cached": 3},
            {"sheet": "Summary", "cell": "B2", "formula": "=SUM(Data!F2:F2)", "cached": 3},
        ]})
        self.assertTrue(head_to_head._verify_xlsx_formulas_ours(good, built)["equivalent"])
        missing = json.dumps({"formulas": [{"sheet": "Data", "cell": "F2", "formula": "=B2+C2"}]})
        outcome = head_to_head._verify_xlsx_formulas_ours(missing, built)
        self.assertFalse(outcome["equivalent"])
        self.assertEqual(outcome["detail"]["missing_count"], 1)

    def test_formula_set_equivalence_from_incumbent_pages(self):
        built = self._built()
        data_page = json.dumps({"range": "A1:F2", "values": [["A", "B", "C", "D", "E", "Total"], [1, 2, 3, 4, 5, "=B2+C2"]]})
        summary_page = json.dumps({"range": "A1:B2", "values": [["Metric", "Value"], ["Grand", "=SUM(Data!F2:F2)"]]})
        pages = [("Data", [data_page]), ("Summary", [summary_page])]
        self.assertTrue(head_to_head._verify_xlsx_formulas_incumbent(pages, built)["equivalent"])
        wrong = json.dumps({"range": "A1:F2", "values": [["A", "B", "C", "D", "E", "Total"], [1, 2, 3, 4, 5, "=B2*C2"]]})
        outcome = head_to_head._verify_xlsx_formulas_incumbent([("Data", [wrong]), ("Summary", [summary_page])], built)
        self.assertFalse(outcome["equivalent"])
        self.assertEqual(outcome["detail"]["missing_count"], 1)
        self.assertEqual(outcome["detail"]["extra_count"], 1)

    def test_marker_and_find_equivalence_detect_missing(self):
        built = self._built()
        good = head_to_head._verify_markers("x zephyr-test-01 zephyr-test-02", built["term_markers"])
        self.assertTrue(good["equivalent"])
        find_ok = head_to_head._verify_docx_find(json.dumps({"matches": [
            {"index": 1, "text": "zephyr-test-01"}, {"index": 2, "text": "zephyr-test-02"},
        ]}), built)
        self.assertTrue(find_ok["equivalent"])
        find_short = head_to_head._verify_docx_find(json.dumps({
            "matches": [{"index": 1, "text": "zephyr-test-01"}], "raw": "zephyr-test-02",
        }), built)
        self.assertFalse(find_short["equivalent"])


if __name__ == "__main__":
    unittest.main()
