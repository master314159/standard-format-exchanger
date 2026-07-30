import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document

from helpers import make_sample_docx
from gongwen_formatter.legacy_converter import (
    LegacyConversionResult,
    convert_legacy_to_docx,
)
from gongwen_formatter.processor import process_file
from gongwen_formatter.profile import load_builtin_profile
from gongwen_formatter.security import sha256_file


class _FakeDocument:
    def __init__(self):
        self.closed = False

    def SaveAs2(self, destination, FileFormat=None):
        document = Document()
        document.add_paragraph("转换后的测试正文")
        document.save(destination)

    def Close(self, SaveChanges=False):
        self.closed = True


class _FakeDocuments:
    def __init__(self, document):
        self.document = document
        self.open_kwargs = None

    def Open(self, source, *args, **kwargs):
        self.open_kwargs = kwargs
        return self.document


class _FakeOptions:
    UpdateLinksAtOpen = True
    SaveNormalPrompt = True


class _FakeApp:
    def __init__(self):
        self.document = _FakeDocument()
        self.Documents = _FakeDocuments(self.document)
        self.Options = _FakeOptions()
        self.quit_called = False
        self.AutomationSecurity = None
        self.Visible = True
        self.DisplayAlerts = 1

    def Quit(self):
        self.quit_called = True


class LegacyConverterTests(unittest.TestCase):
    def test_conversion_disables_automation_and_opens_read_only(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "输入.doc"
            source.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1legacy")
            app = _FakeApp()
            result = convert_legacy_to_docx(source, app_factory=lambda _prog_id: app)
            try:
                self.assertEqual(result.provider, "WPS")
                self.assertEqual(app.AutomationSecurity, 3)
                self.assertFalse(app.Visible)
                self.assertEqual(app.DisplayAlerts, 0)
                self.assertFalse(app.Options.UpdateLinksAtOpen)
                self.assertTrue(app.Documents.open_kwargs["ReadOnly"])
                self.assertFalse(app.Documents.open_kwargs["AddToRecentFiles"])
                self.assertTrue(app.document.closed)
                self.assertTrue(app.quit_called)
                self.assertEqual(Document(str(result.path)).paragraphs[0].text, "转换后的测试正文")
            finally:
                result.path.unlink(missing_ok=True)

    def test_processor_keeps_legacy_source_hash_and_reports_conversion(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source = root / "输入.wps"
            source.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1legacy-source")
            converted = make_sample_docx(root / "converted.docx")
            before = sha256_file(source)
            conversion = LegacyConversionResult(converted, "WPS")
            with patch("gongwen_formatter.processor.convert_legacy_to_docx", return_value=conversion):
                result = process_file(source, load_builtin_profile(), stamp="legacy-run")
            self.assertTrue(result.success, result.error_message)
            self.assertEqual(result.source_path, source.resolve())
            self.assertEqual(result.source_sha256, before)
            self.assertEqual(sha256_file(source), before)
            self.assertEqual(result.output_path.suffix, ".docx")
            self.assertTrue(any(item.code == "legacy_document_converted" for item in result.findings))


if __name__ == "__main__":
    unittest.main()
