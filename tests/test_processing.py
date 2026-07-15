import io
import sys
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt
from fontTools.ttLib import TTFont
from lxml import etree

from helpers import inject_revision, make_sample_docx, revision_count
from gongwen_formatter.font_embedder import prepare_font_plan
from gongwen_formatter.processor import process_batch, process_file
from gongwen_formatter.profile import load_builtin_profile, profile_from_dict, profile_to_dict
from gongwen_formatter.security import sha256_file


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


class ProcessingTests(unittest.TestCase):
    def test_processing_preserves_source_and_applies_format(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "输入.docx")
            before = sha256_file(source)
            profile = load_builtin_profile()
            font_plan = prepare_font_plan(profile)
            result = process_file(source, profile, stamp="test-run")
            self.assertTrue(result.success, result.error_message)
            self.assertTrue(result.output_path.exists())
            self.assertTrue(result.report_path.exists())
            self.assertEqual(before, sha256_file(source))
            output = Document(str(result.output_path))
            section = output.sections[0]
            self.assertAlmostEqual(section.top_margin.mm, 37, places=1)
            self.assertAlmostEqual(section.left_margin.mm, 28, places=1)
            self.assertEqual(output.paragraphs[3].text, "一、工作目标")
            self.assertEqual(output.paragraphs[9].text, "2026年7月14日")
            self.assertIn("https://example.com/a,b", output.paragraphs[2].text)
            outline_values = [
                paragraph._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val"))
                for paragraph in output.paragraphs[2:7]
            ]
            self.assertEqual(outline_values, ["9", "0", "1", "2", "3"])
            self.assertEqual(sum(item.code == "outline_level_applied" for item in result.findings), 4)
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                footer_parts = [name for name in archive.namelist() if name.startswith("word/footer") and name.endswith(".xml")]
                self.assertTrue(footer_parts)
                self.assertTrue(any(b"PAGE" in archive.read(name) for name in footer_parts))
                embedded_fonts = [name for name in archive.namelist() if name.startswith("word/fonts/") and name.endswith(".odttf")]
                expected_embedded = len({entry.family for entry in font_plan.values() if entry.should_embed})
                self.assertEqual(len(embedded_fonts), expected_embedded)
                if expected_embedded:
                    self.assertIn(b"embedRegular", archive.read("word/fontTable.xml"))
                    self.assertIn(b"altName", archive.read("word/fontTable.xml"))
                    settings = archive.read("word/settings.xml")
                    self.assertIn(b"embedTrueTypeFonts", settings)
                    self.assertNotIn(b"saveSubsetFonts", settings)

                if expected_embedded:
                    font_table = etree.fromstring(archive.read("word/fontTable.xml"))
                    rels = etree.fromstring(archive.read("word/_rels/fontTable.xml.rels"))
                    for embed in font_table.xpath(".//w:embedRegular", namespaces={"w": W_NS}):
                        rel_id = embed.get(etree.QName(R_NS, "id"))
                        font_key = uuid.UUID(embed.get(etree.QName(W_NS, "fontKey")).strip("{}"))
                        relationship = rels.xpath(
                            ".//r:Relationship[@Id=$rel_id]",
                            namespaces={"r": REL_NS},
                            rel_id=rel_id,
                        )[0]
                        encrypted = bytearray(archive.read("word/" + relationship.get("Target")))
                        key = font_key.bytes[::-1]
                        for index in range(min(32, len(encrypted))):
                            encrypted[index] ^= key[index % 16]
                        font = TTFont(io.BytesIO(bytes(encrypted)), lazy=False)
                        font.close()

    def test_complex_footer_and_picture_are_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "保护对象.docx", with_picture=True, with_footer=True)
            result = process_file(source, load_builtin_profile(), stamp="protected-run")
            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            self.assertEqual(output.sections[0].footer.paragraphs[0].text, "内部资料")
            self.assertTrue(output.inline_shapes)
            self.assertTrue(any(item.code == "complex_footer_preserved" for item in result.findings))

    def test_revisions_are_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "修订.docx")
            inject_revision(source)
            before_count = revision_count(source)
            result = process_file(source, load_builtin_profile(), stamp="revision-run")
            self.assertTrue(result.success, result.error_message)
            self.assertEqual(before_count, revision_count(result.output_path))

    def test_metadata_clean_option(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "属性.docx")
            result = process_file(source, load_builtin_profile(), stamp="metadata-run", clean_metadata=True)
            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            self.assertFalse(output.core_properties.author)
            self.assertFalse(output.core_properties.last_modified_by)

    def test_batch_continues_after_bad_file(self):
        with tempfile.TemporaryDirectory() as temp:
            good = make_sample_docx(Path(temp) / "正常.docx")
            bad = Path(temp) / "损坏.docx"
            bad.write_bytes(b"not a document")
            results = process_batch([good, bad], load_builtin_profile(), stamp="batch-run")
            self.assertEqual(len(results), 2)
            self.assertTrue(results[0].success)
            self.assertFalse(results[1].success)
            summary = good.parent / "公文格式整理结果" / "batch-run" / "批量处理汇总.html"
            self.assertTrue(summary.exists())

    def test_wps_font_plan_prefers_real_installed_official_fonts(self):
        profile = load_builtin_profile()
        installed = {
            "方正小标宋简体",
            "仿宋_GB2312",
            "SimHei",
            "KaiTi",
            "SimSun",
        }
        plan = prepare_font_plan(profile, installed_families=installed)
        self.assertEqual(plan["title"].family, "方正小标宋简体")
        self.assertEqual(plan["body"].family, "仿宋_GB2312")
        self.assertEqual(plan["hei"].family, "SimHei")
        self.assertEqual(plan["kai"].family, "KaiTi")
        self.assertEqual(plan["page_number"].family, "SimSun")
        self.assertTrue(all(entry.source == "installed" for entry in plan.values()))
        self.assertFalse(any(entry.should_embed for entry in plan.values()))

    def test_title_emphasis_is_normalized_but_body_emphasis_is_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "强调格式.docx")
            document = Document(str(source))
            document.paragraphs[0].runs[0].bold = True
            document.paragraphs[2].runs[0].bold = True
            document.save(str(source))
            result = process_file(source, load_builtin_profile(), stamp="emphasis-run")
            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            self.assertFalse(output.paragraphs[0].runs[0].bold)
            self.assertTrue(output.paragraphs[2].runs[0].bold)

    def test_isolated_manual_page_break_is_normalized(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "分页.docx", doc_type="材料")
            document = Document(str(source))
            break_paragraph = document.add_paragraph()
            break_paragraph.add_run().add_break(WD_BREAK.PAGE)
            document.add_paragraph("二、下一部分")
            document.save(str(source))
            result = process_file(source, load_builtin_profile(), stamp="page-break-run")
            self.assertTrue(result.success, result.error_message)
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            self.assertFalse(root.xpath(".//w:body/w:p[not(.//w:t[normalize-space()])]/w:r/w:br[@w:type='page']", namespaces={"w": W_NS}))
            self.assertTrue(any(item.code == "empty_page_breaks_removed" for item in result.findings))

    def test_simple_tables_are_formatted_while_layout_tables_are_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "表格规范化.docx")
            document = Document(str(source))
            document.tables[0].rows[1].height = Pt(10)
            document.tables[0].rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            layout = document.add_table(rows=1, cols=1)
            layout.cell(0, 0).text = "版式提示框"
            layout.cell(0, 0).paragraphs[0].runs[0].font.name = "Courier New"
            document.save(str(source))

            data = profile_to_dict(load_builtin_profile())
            data["tables"]["enabled"] = True
            profile = profile_from_dict(data)
            plan = prepare_font_plan(profile)
            result = process_file(source, profile, stamp="table-run")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            data_table = output.tables[0]
            self.assertEqual(data_table.cell(0, 0).vertical_alignment, WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            self.assertEqual(data_table.cell(0, 0).paragraphs[0].alignment, 1)
            self.assertAlmostEqual(data_table.cell(0, 0).paragraphs[0].runs[0].font.size.pt, 10.5, places=1)
            self.assertEqual(
                data_table.cell(0, 0).paragraphs[0].runs[0]._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")),
                plan[profile.tables.header_font_role].family,
            )
            self.assertEqual(data_table.rows[1]._tr.trPr.trHeight.get(qn("w:hRule")), "atLeast")
            self.assertIsNotNone(data_table.rows[0]._tr.trPr.find(qn("w:tblHeader")))
            self.assertEqual(output.tables[1].cell(0, 0).paragraphs[0].runs[0].font.name, "Courier New")
            self.assertTrue(any(item.code == "table_formatted" and item.applied for item in result.findings))
            self.assertTrue(any(item.code == "table_layout_preserved" for item in result.findings))


if __name__ == "__main__":
    unittest.main()
