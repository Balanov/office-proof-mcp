import _support
import os
import unittest
from unittest import mock

from mcp_attest.receipts import GENESIS, verify_receipts

from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.xlsx_ops import write_workbook
from office_proof_mcp.errors import ToolError
from office_proof_mcp.ooxml import sha256_file
from office_proof_mcp.verify import verify_office


class VerifyTests(unittest.TestCase):
    def test_clean_files_are_proven_and_chain_verifies(self):
        with _support.workdir("verify") as tmp:
            docx = tmp / "ok.docx"
            write_docx(docx, [{"type": "heading", "text": "Hi"}, {"type": "paragraph", "text": "Clean."}])
            report = verify_office(docx)
            self.assertTrue(report["proven"], report)
            self.assertEqual(report["artifact"]["sha256"], sha256_file(docx))
            self.assertEqual([c["id"] for c in report["checks"]],
                             ["formulas", "layout", "consistency", "integrity", "artifact"])
            records = report["evidence"]["records"]
            self.assertEqual(records[0]["prev"], GENESIS)
            ok, problems = verify_receipts(records)
            self.assertTrue(ok, problems)
            self.assertEqual(report["evidence"]["head"], records[-1]["hash"])

            xlsx = tmp / "ok.xlsx"
            write_workbook(xlsx, [{"name": "S", "rows": [["Value", 2], ["Double", {"formula": "=B1*2"}]]}])
            self.assertTrue(verify_office(xlsx)["proven"])

            pptx = tmp / "ok.pptx"
            write_presentation(pptx, [{"title": "Clean", "bullets": ["Short"]}])
            self.assertTrue(verify_office(pptx)["proven"])

    def test_tamper_after_verification_fails_artifact(self):
        with _support.workdir("verify_tamper") as tmp:
            path = tmp / "ok.docx"
            write_docx(path, [{"type": "paragraph", "text": "Original."}])
            before = verify_office(path)["artifact"]["sha256"]
            write_docx(path, [{"type": "paragraph", "text": "Changed."}])
            after = verify_office(path, expected_sha256=before)
            self.assertFalse(after["proven"])
            artifact = next(c for c in after["checks"] if c["id"] == "artifact")
            self.assertEqual(artifact["status"], "failed")
            self.assertFalse(artifact["evidence"]["matches_expected"])
            ok, _ = verify_receipts(after["evidence"]["records"])
            self.assertTrue(ok)

    def test_formula_backend_unavailable_is_skipped_and_not_proven(self):
        with _support.workdir("verify_skip") as tmp:
            path = tmp / "book.xlsx"
            write_workbook(path, [{"name": "S", "rows": [[2, {"formula": "=A1*2"}]]}])
            with mock.patch("office_proof_mcp.formula_check._load_compute", return_value=None):
                report = verify_office(path)
            formulas = next(c for c in report["checks"] if c["id"] == "formulas")
            self.assertEqual(formulas["status"], "skipped")
            self.assertTrue(formulas["blocking"])
            self.assertFalse(report["proven"])

    def test_source_mismatch_fails_consistency_and_expected_hash_is_validated(self):
        with _support.workdir("verify_source") as tmp:
            wb = tmp / "source.xlsx"
            write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120]]}])
            good = tmp / "good.pptx"
            write_presentation(good, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"]]}}])
            self.assertTrue(verify_office(good, source=wb)["proven"])
            bad = tmp / "bad.pptx"
            write_presentation(bad, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "999"]]}}])
            report = verify_office(bad, source=wb)
            self.assertFalse(report["proven"])
            consistency = next(c for c in report["checks"] if c["id"] == "consistency")
            self.assertEqual(consistency["status"], "failed")
            with self.assertRaises(ToolError):
                verify_office(good, expected_sha256="not-a-hash")

    def test_signed_evidence_verifies_with_key(self):
        with _support.workdir("verify_signed") as tmp:
            path = tmp / "ok.docx"
            write_docx(path, [{"type": "paragraph", "text": "Signed."}])
            with mock.patch.dict(os.environ, {"OFFICE_PROOF_EVIDENCE_KEY": "test-key"}, clear=False):
                report = verify_office(path)
            self.assertTrue(report["evidence"]["signed"])
            self.assertIn("sig", report["evidence"]["records"][0])
            ok, problems = verify_receipts(report["evidence"]["records"], key="test-key")
            self.assertTrue(ok, problems)


if __name__ == "__main__":
    unittest.main()
