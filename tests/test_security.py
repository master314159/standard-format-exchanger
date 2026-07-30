import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from helpers import add_external_relationship, inject_revision, make_sample_docx
from gongwen_formatter.security import DocumentSecurityError, inspect_docx


class SecurityTests(unittest.TestCase):
    def test_valid_features_are_reported_without_execution(self):
        with tempfile.TemporaryDirectory() as temp:
            path = make_sample_docx(Path(temp) / "sample.docx")
            inject_revision(path)
            add_external_relationship(path)
            inspection = inspect_docx(path)
            self.assertTrue(inspection.has_revisions)
            self.assertTrue(inspection.has_external_relationships)
            self.assertFalse(inspection.has_embedded_objects)
            self.assertGreater(inspection.entry_count, 5)

    def test_path_traversal_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "evil.docx"
            with zipfile.ZipFile(str(path), "w") as archive:
                archive.writestr("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>")
                archive.writestr("word/document.xml", "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'/>")
                archive.writestr("../escape.txt", "bad")
            with self.assertRaises(DocumentSecurityError) as context:
                inspect_docx(path)
            self.assertEqual(context.exception.code, "unsafe_path")

    def test_macro_part_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            base = make_sample_docx(Path(temp) / "macro.docx")
            with zipfile.ZipFile(str(base), "a") as archive:
                archive.writestr("word/vbaProject.bin", b"fake")
            with self.assertRaises(DocumentSecurityError) as context:
                inspect_docx(base)
            self.assertEqual(context.exception.code, "macro_document")


if __name__ == "__main__":
    unittest.main()
