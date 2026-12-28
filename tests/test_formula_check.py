import _support
import unittest
from unittest import mock

from office_proof_mcp.formula_check import check_formulas, try_compute_workbook_values
from office_proof_mcp.xlsx_ops import write_workbook


class FormulaCheckTests(unittest.TestCase):
    def test_clean_formulas_pass(self):
        with _support.workdir("formula_clean") as tmp:
            path = tmp / "clean.xlsx"
            write_workbook(path, [{
                "name": "Data",
                "rows": [[2, 3, {"formula": "=A1+B1"}], ["x", "y", {"formula": '=A2&B2'}]],
            }])
            status, reason, evidence = check_formulas(path)
            self.assertEqual(status, "passed", evidence)
            self.assertEqual(evidence["backend"], "formulas")
            self.assertEqual(evidence["formula_cells"], 2)
            self.assertEqual(evidence["checked"], 2)
            self.assertEqual(evidence["mismatches"], [])

    def test_wrong_cached_value_fails_with_evidence(self):
        with _support.workdir("formula_bad") as tmp:
            path = tmp / "bad.xlsx"
            write_workbook(path, [{
                "name": "Data",
                "rows": [[2, 3, {"formula": "=SUM(A1:B1)", "cached": 99}]],
            }])
            status, reason, evidence = check_formulas(path)
            self.assertEqual(status, "failed")
            self.assertEqual(len(evidence["mismatches"]), 1)
            mismatch = evidence["mismatches"][0]
            self.assertEqual(mismatch["cell"], "C1")
            self.assertEqual(mismatch["cached"], 99)
            self.assertEqual(mismatch["recomputed"], 5)

    def test_missing_cache_fails(self):
        with _support.workdir("formula_missing") as tmp:
            path = tmp / "missing.xlsx"
            write_workbook(path, [{"name": "S", "rows": [[4, {"formula": "=A1*2", "cached": None}]]}])
            status, _, evidence = check_formulas(path)
            self.assertEqual(status, "failed")
            self.assertEqual(len(evidence["missing_cache"]), 1)

    def test_backend_unavailable_is_skipped_never_passed(self):
        with _support.workdir("formula_skipped") as tmp:
            path = tmp / "book.xlsx"
            write_workbook(path, [{"name": "S", "rows": [[2, {"formula": "=A1*2"}]]}])
            with mock.patch("office_proof_mcp.formula_check._load_compute", return_value=None):
                status, reason, evidence = check_formulas(path)
            self.assertEqual(status, "skipped")
            self.assertIsNone(evidence["backend"])
            self.assertIn("unavailable", reason)

    def test_no_formula_cells_passes_without_backend(self):
        with _support.workdir("formula_none") as tmp:
            path = tmp / "static.xlsx"
            write_workbook(path, [{"name": "S", "rows": [["a", 1]]}])
            with mock.patch("office_proof_mcp.formula_check._load_compute", return_value=None):
                status, _, evidence = check_formulas(path)
            self.assertEqual(status, "passed")
            self.assertEqual(evidence["formula_cells"], 0)

    def test_compute_helper_returns_sheet_cell_values(self):
        with _support.workdir("formula_compute") as tmp:
            path = tmp / "multi.xlsx"
            write_workbook(path, [
                {"name": "Data", "rows": [[2, 3, {"formula": "=SUM(A1:B1)"}]]},
                {"name": "Sales Q1", "rows": [[{"formula": "=Data!C1*10"}]]},
            ])
            values = try_compute_workbook_values(path)
            self.assertEqual(values[("DATA", "C1")], 5)
            self.assertEqual(values[("SALES Q1", "A1")], 50)


if __name__ == "__main__":
    unittest.main()
