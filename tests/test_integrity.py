import _support
import unittest
import zipfile

from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.integrity import check_integrity


class IntegrityTests(unittest.TestCase):
    def test_clean_secret_macro_and_corrupt(self):
        with _support.workdir("integrity") as tmp:
            clean = tmp / "clean.docx"
            write_docx(clean, [{"type": "paragraph", "text": "Nothing sensitive."}])
            self.assertEqual(check_integrity(clean, "docx")[0], "passed", check_integrity(clean, "docx")[2])
            secret = tmp / "secret.docx"
            write_docx(secret, [{"type": "paragraph", "text": "key sk-abcdefghijklmnopqrstuvwxyz123456"}])
            status, _, ev = check_integrity(secret, "docx")
            self.assertEqual(status, "failed")
            self.assertTrue(ev["secrets"])
            macro = tmp / "macro.docx"
            write_docx(macro, [{"type": "paragraph", "text": "macro"}])
            with zipfile.ZipFile(macro, "a") as zf:
                zf.writestr("word/vbaProject.bin", b"not really a macro")
            status, _, ev = check_integrity(macro, "docx")
            self.assertEqual(status, "failed")
            self.assertTrue(ev["macros"])
            bad = tmp / "broken.docx"
            bad.write_bytes(b"this is not a zip")
            status, _, ev = check_integrity(bad, "docx")
            self.assertEqual(status, "failed")
            self.assertTrue(ev["open_error"])

    def test_external_relationship_is_flagged(self):
        with _support.workdir("integrity_ext") as tmp:
            path = tmp / "external.docx"
            write_docx(path, [{"type": "paragraph", "text": "External link."}])
            with zipfile.ZipFile(path, "a") as zf:
                zf.writestr("word/_rels/external.xml.rels",
                            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                            'Target="https://example.com/" TargetMode="External"/></Relationships>')
            status, _, ev = check_integrity(path, "docx")
            self.assertEqual(status, "failed")
            self.assertTrue(ev["external_links"])


if __name__ == "__main__":
    unittest.main()
