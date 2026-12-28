import _support
import unittest

from openpyxl import Workbook, load_workbook

from office_proof_mcp.errors import ToolError
from office_proof_mcp.fsutil import resolve_local_path
from office_proof_mcp.ooxml import inject_cached_values, sha256_file


class CacheInjectionTests(unittest.TestCase):
    def test_injects_numeric_string_boolean_and_error_caches(self):
        with _support.workdir("cache") as tmp:
            path = tmp / "book.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Data"
            ws["A1"] = 2
            ws["A2"] = 3
            ws["A3"] = "=SUM(A1:A2)"
            ws["A4"] = '=A3&" units"'
            ws["A5"] = "=A3>4"
            ws["A6"] = "=1/0"
            wb.save(path)
            written = inject_cached_values(
                path,
                {"Data": {"A3": 5, "A4": "5 units", "A5": True, "A6": "#DIV/0!"}},
            )
            self.assertEqual(written, 4)
            values = load_workbook(path, data_only=True)["Data"]
            self.assertEqual(values["A3"].value, 5)
            self.assertEqual(values["A4"].value, "5 units")
            self.assertIs(values["A5"].value, True)
            self.assertEqual(values["A6"].value, "#DIV/0!")
            formulas = load_workbook(path, data_only=False)["Data"]
            self.assertEqual(formulas["A3"].value, "=SUM(A1:A2)")

    def test_sha256_and_path_validation(self):
        with _support.workdir("paths") as tmp:
            path = tmp / "blob.bin"
            path.write_bytes(b"abc")
            self.assertEqual(
                sha256_file(path),
                "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
            )
            self.assertEqual(resolve_local_path(str(path)), path.resolve())
            with self.assertRaises(ToolError):
                resolve_local_path("https://example.com/file.docx")
            with self.assertRaises(ToolError):
                resolve_local_path("")


if __name__ == "__main__":
    unittest.main()
