import _support
import unittest

from office_proof_mcp.errors import ToolError
from office_proof_mcp.xlsx_ops import edit_workbook, read_workbook, write_workbook


class XlsxOpsTests(unittest.TestCase):
    def test_write_read_formula_cache_and_number_format(self):
        with _support.workdir("xlsx") as tmp:
            path = tmp / "model.xlsx"
            result = write_workbook(path, [{
                "name": "Summary",
                "rows": [
                    ["Item", "Amount"],
                    ["Revenue", {"value": 100, "format": "#,##0.00"}],
                    ["Costs", 40],
                    ["Profit", {"formula": "=B2-B3", "format": "#,##0.00"}],
                ],
            }])
            self.assertEqual(result["formula_cells"], 1)
            self.assertEqual(result["uncached_formula_cells"], [])
            data = read_workbook(path)
            cells = {c["ref"]: c for c in data["sheets"][0]["cells"]}
            self.assertEqual(cells["B4"]["formula"], "=B2-B3")
            self.assertEqual(cells["B4"]["cached"], 60)
            self.assertEqual(cells["B4"]["value"], 60)
            self.assertEqual(cells["B4"]["number_format"], "#,##0.00")

    def test_explicit_cached_value_is_written_as_given(self):
        with _support.workdir("xlsx_cache") as tmp:
            path = tmp / "wrong.xlsx"
            result = write_workbook(path, [{
                "name": "S",
                "rows": [["Label", "Value"], ["Base", 2], ["Derived", {"formula": "=B2*3", "cached": 999}]],
            }])
            self.assertEqual(result["cached_values_written"], 1)
            cells = {c["ref"]: c for c in read_workbook(path)["sheets"][0]["cells"]}
            self.assertEqual(cells["B3"]["cached"], 999)

    def test_edit_refreshes_dependent_cache_and_adds_sheet(self):
        with _support.workdir("xlsx_edit") as tmp:
            path = tmp / "model.xlsx"
            write_workbook(path, [{"name": "S", "rows": [["Label", "Value"], ["Base", 2], ["Derived", {"formula": "=B2*3"}]]}])
            result = edit_workbook(path, [
                {"op": "set_cell", "sheet": "S", "cell": "B2", "value": 5},
                {"op": "append_rows", "sheet": "S", "rows": [["Extra", 7]]},
                {"op": "add_sheet", "name": "Notes"},
            ])
            self.assertEqual(result["operations_applied"], 3)
            data = read_workbook(path)
            self.assertEqual(data["sheet_names"], ["S", "Notes"])
            cells = {c["ref"]: c for c in data["sheets"][0]["cells"]}
            self.assertEqual(cells["B3"]["cached"], 15)
            with self.assertRaises(ToolError):
                edit_workbook(path, [{"op": "set_cell", "sheet": "Missing", "cell": "A1", "value": 1}])

    def test_read_filters_sheet_and_range_and_rejects_bad_input(self):
        with _support.workdir("xlsx_read") as tmp:
            path = tmp / "two.xlsx"
            write_workbook(path, [
                {"name": "One", "rows": [["a", 1], ["b", 2], ["c", 3]]},
                {"name": "Two", "rows": [["x", 10]]},
            ])
            data = read_workbook(path, sheet="One", cell_range="A2:B3")
            self.assertEqual([s["name"] for s in data["sheets"]], ["One"])
            refs = [c["ref"] for c in data["sheets"][0]["cells"]]
            self.assertEqual(refs, ["A2", "B2", "A3", "B3"])
            with self.assertRaises(ToolError):
                read_workbook(path, sheet="Nope")
            with self.assertRaises(ToolError):
                read_workbook(path, cell_range="A1:B2")  # ambiguous with two sheets
            bad = tmp / "bad.xlsx"
            bad.write_bytes(b"not a workbook")
            with self.assertRaises(ToolError):
                read_workbook(bad)


if __name__ == "__main__":
    unittest.main()
