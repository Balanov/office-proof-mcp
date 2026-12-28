import _support
import unittest

from office_proof_mcp.errors import ToolError
from office_proof_mcp.xlsx_ops import (
    find_cells, list_formulas, list_sheets, read_range, rename_sheet, set_cells, write_workbook,
)


class XlsxToolTests(unittest.TestCase):
    def test_compact_views_and_formula_listing(self):
        with _support.workdir("xlsx_tools") as tmp:
            path = tmp / "model.xlsx"
            write_workbook(path, [{
                "name": "Summary",
                "rows": [["Item", "Amount"], ["Revenue", 100], ["Costs", 40],
                         ["Profit", {"formula": "=B2-B3"}]],
            }])
            sheets = list_sheets(path)
            self.assertEqual(sheets["sheets"][0]["name"], "Summary")
            self.assertEqual(sheets["names"], ["Summary"])
            rng = read_range(path, "Summary", "A1:B4")
            self.assertEqual(rng["rows"], [["Item", "Amount"], ["Revenue", 100], ["Costs", 40], ["Profit", 60]])
            hit = find_cells(path, "revenue")
            self.assertEqual(hit["matches"][0]["cell"], "A2")
            formulas = list_formulas(path)
            self.assertEqual(formulas["formulas"],
                             [{"sheet": "Summary", "cell": "B4", "formula": "=B2-B3", "cached": 60}])
            with self.assertRaises(ToolError):
                read_range(path, "Missing", "A1")

    def test_set_formula_recomputes_cache_and_rename_preserves_data(self):
        with _support.workdir("xlsx_edit") as tmp:
            path = tmp / "edit.xlsx"
            write_workbook(path, [{"name": "S", "rows": [[2, 3], ["total", None]]}])
            receipt = set_cells(path, "S", [{"cell": "A2", "formula": "=A1+B1"}])
            self.assertEqual(receipt["updated"], 1)
            rows = read_range(path, "S", "A1:B2")["rows"]
            self.assertEqual(rows[1][0], 5)
            self.assertEqual(list_formulas(path)["formulas"][0]["cached"], 5)
            ren = rename_sheet(path, "S", "Data")
            self.assertEqual(ren["to"], "Data")
            self.assertEqual(list_sheets(path)["sheets"][0]["name"], "Data")
            self.assertEqual(read_range(path, "Data", "A1")["rows"], [[2]])


if __name__ == "__main__":
    unittest.main()
