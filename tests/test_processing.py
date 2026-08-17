import io
import sys
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Mm, Pt
from fontTools.ttLib import TTFont
from lxml import etree

from helpers import inject_revision, make_sample_docx, revision_count
from gongwen_formatter.font_embedder import prepare_font_plan
from gongwen_formatter.processor import process_batch, process_file
from gongwen_formatter.profile import load_builtin_profile, load_profile, profile_from_dict, profile_to_dict
from gongwen_formatter.security import sha256_file


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def add_large_gap_numbering(
    document,
    paragraphs,
    num_id=42,
    level_text="%1.",
    number_format="decimal",
):
    numbering = document.part.numbering_part.element
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(num_id))
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    for name, value in (("start", "1"), ("numFmt", number_format), ("lvlText", level_text), ("suff", "tab")):
        element = OxmlElement("w:" + name)
        element.set(qn("w:val"), value)
        level.append(element)
    level_ppr = OxmlElement("w:pPr")
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "num")
    tab.set(qn("w:pos"), "2880")
    tabs.append(tab)
    level_ppr.append(tabs)
    indent = OxmlElement("w:ind")
    indent.set(qn("w:left"), "2880")
    indent.set(qn("w:hanging"), "360")
    level_ppr.append(indent)
    level.append(level_ppr)
    abstract.append(level)

    first_num = numbering.find(qn("w:num"))
    if first_num is None:
        numbering.append(abstract)
    else:
        numbering.insert(numbering.index(first_num), abstract)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(num_id))
    num.append(abstract_ref)
    numbering.append(num)

    for paragraph in paragraphs:
        ppr = paragraph._p.get_or_add_pPr()
        num_pr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        paragraph_num_id = OxmlElement("w:numId")
        paragraph_num_id.set(qn("w:val"), str(num_id))
        num_pr.extend((ilvl, paragraph_num_id))
        ppr.insert(0, num_pr)


class ProcessingTests(unittest.TestCase):
    def test_network_course_outline_uses_selected_profile_not_source_instructions(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "课程大纲截图等价样本.docx"
            document = Document()
            document.add_paragraph("附件1：课程大纲模板")
            table = document.add_table(rows=3, cols=4)
            labels = (
                (0, 0, "课程名称"),
                (0, 2, "课程编码"),
                (1, 0, "编（修）单位"),
                (1, 2, "编（修）人与工号"),
                (2, 0, "审定人（组）"),
                (2, 2, "审定日期"),
            )
            for row, column, text in labels:
                table.cell(row, column).text = text
            # Deliberately conflicting source formatting/instructions must not
            # override the selected network-college profile.
            for row in table.rows:
                for cell in row.cells:
                    for run in cell.paragraphs[0].runs:
                        run.font.name = "宋体"
                        run.font.bold = cell.text in ("课程名称", "审定日期")
            title = document.add_paragraph("《****（课程名称）》课程大纲（宋体三号，加粗，居中）")
            title.alignment = 1
            title.runs[0].font.name = "宋体"
            document.add_paragraph("一、课程概述（宋体小四号，加粗）")
            auto_h2 = document.add_paragraph("课程结构")
            add_large_gap_numbering(
                document,
                [auto_h2],
                num_id=71,
                level_text="（%1）",
                number_format="chineseCounting",
            )
            manual_chapter = document.add_paragraph("第一章 概论")
            add_large_gap_numbering(document, [manual_chapter], num_id=72)
            inherited = manual_chapter._p.pPr.find(qn("w:numPr"))
            manual_chapter._p.pPr.remove(inherited)
            numbered_source_style = document.styles.add_style("Source Numbered Chapter", 1)
            numbered_source_style._element.get_or_add_pPr().append(inherited)
            manual_chapter.style = numbered_source_style
            auto_chapter = document.add_paragraph("***技术与工具")
            add_large_gap_numbering(
                document,
                [auto_chapter],
                num_id=73,
                level_text="第%1章：",
                number_format="chineseCounting",
            )
            document.add_paragraph("第三章 应用案例")
            instruction = document.add_paragraph("理论讲授：教师讲解、演示等方式，介绍基本概念、原理和技术。")
            add_large_gap_numbering(document, [instruction], num_id=74)
            document.save(str(source))

            profile = load_builtin_profile("network_college_text_v1")
            plan = prepare_font_plan(profile)
            result = process_file(source, profile, stamp="network-course-outline")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            output_title = output.paragraphs[1]
            self.assertEqual(output_title.style.name, "GWF Title")
            self.assertEqual(
                output_title.runs[0]._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")),
                plan[profile.styles["title"].font_role].family,
            )
            self.assertAlmostEqual(output_title.runs[0].font.size.pt, 22.0, places=1)

            output_manual = output.paragraphs[4]
            self.assertEqual(output_manual.style.style_id, "Heading1")
            self.assertIsNone(output_manual._p.pPr.find(qn("w:numPr")))
            self.assertEqual(output_manual._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")), "0")
            output_auto = output.paragraphs[5]
            self.assertIsNotNone(output_auto._p.pPr.find(qn("w:numPr")))
            self.assertEqual(output_auto._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")), "0")
            third_chapter = output.paragraphs[6]
            self.assertEqual(third_chapter.style.style_id, "Heading1")
            self.assertEqual(third_chapter._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")), "0")
            self.assertEqual(output.paragraphs[7]._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")), "9")

            heading_style = output.styles["Heading 1"]
            heading_ppr = heading_style._element.get_or_add_pPr()
            self.assertIsNone(heading_ppr.find(qn("w:numPr")))
            self.assertEqual(heading_ppr.find(qn("w:outlineLvl")).get(qn("w:val")), "0")
            self.assertEqual(heading_ppr.find(qn("w:ind")).get(qn("w:firstLineChars")), "200")
            self.assertIsNotNone(heading_style._element.find(qn("w:qFormat")))
            self.assertEqual(
                heading_style._element.get_or_add_rPr().rFonts.get(qn("w:eastAsia")),
                plan[profile.styles["heading_1"].font_role].family,
            )

            output_table = output.tables[0]
            self.assertIsNone(output_table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")))
            body_family = plan[profile.tables.body_font_role].family
            for row in output_table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            self.assertEqual(
                                run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")),
                                body_family,
                            )
                            self.assertFalse(bool(run.bold))
            self.assertTrue(any(item.code == "manual_numbering_preserved" for item in result.findings))
            self.assertTrue(any(item.code == "table_form_grid_detected" for item in result.findings))

    def test_automatic_numbering_large_gap_is_normalized_safely(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "自动编号大间距.docx", with_table=False)
            document = Document(str(source))
            add_large_gap_numbering(document, [document.paragraphs[2]])
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="number-spacing")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            output_num_id = output.paragraphs[2]._p.pPr.numPr.numId.val
            self.assertEqual(output_num_id, 42)
            numbering = output.part.numbering_part.element
            num = next(item for item in numbering.findall(qn("w:num")) if item.get(qn("w:numId")) == "42")
            abstract_id = num.find(qn("w:abstractNumId")).get(qn("w:val"))
            self.assertNotEqual(abstract_id, "42")
            abstract = next(
                item for item in numbering.findall(qn("w:abstractNum"))
                if item.get(qn("w:abstractNumId")) == abstract_id
            )
            level = abstract.find(qn("w:lvl"))
            self.assertEqual(level.find(qn("w:suff")).get(qn("w:val")), "space")
            level_ppr = level.find(qn("w:pPr"))
            self.assertIsNone(level_ppr.find(qn("w:tabs")))
            normalized_indent = level_ppr.find(qn("w:ind"))
            self.assertTrue(normalized_indent is None or qn("w:left") not in normalized_indent.attrib)
            self.assertTrue(normalized_indent is None or qn("w:hanging") not in normalized_indent.attrib)
            paragraph_indent = output.paragraphs[2]._p.pPr.find(qn("w:ind"))
            self.assertEqual(paragraph_indent.get(qn("w:left")), "0")
            self.assertEqual(paragraph_indent.get(qn("w:firstLine")), "640")
            self.assertNotIn(qn("w:firstLineChars"), paragraph_indent.attrib)
            original = next(
                item for item in numbering.findall(qn("w:abstractNum"))
                if item.get(qn("w:abstractNumId")) == "42"
            )
            self.assertEqual(original.find(qn("w:lvl")).find(qn("w:suff")).get(qn("w:val")), "tab")
            self.assertTrue(any(item.code == "automatic_number_spacing_normalized" and item.applied for item in result.findings))
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                self.assertFalse(any(name.startswith("word/header") for name in archive.namelist()))

    def test_numbering_inherited_from_source_style_survives_style_replacement(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "样式继承自动编号.docx", with_table=False)
            document = Document(str(source))
            paragraph = document.paragraphs[2]
            add_large_gap_numbering(document, [paragraph], num_id=43)
            direct_num_pr = paragraph._p.pPr.find(qn("w:numPr"))
            paragraph._p.pPr.remove(direct_num_pr)
            source_style = document.styles.add_style("Source Numbered Body", 1)
            source_style._element.get_or_add_pPr().append(direct_num_pr)
            paragraph.style = source_style
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="style-numbering")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            output_paragraph = output.paragraphs[2]
            self.assertEqual(output_paragraph._p.pPr.numPr.numId.val, 43)
            self.assertEqual(output_paragraph._p.pPr.numPr.ilvl.val, 0)
            paragraph_indent = output_paragraph._p.pPr.find(qn("w:ind"))
            self.assertEqual(paragraph_indent.get(qn("w:left")), "0")
            self.assertEqual(paragraph_indent.get(qn("w:firstLine")), "640")
            self.assertTrue(any(item.code == "style_numbering_materialized" for item in result.findings))

    def test_automatic_numbering_shared_with_table_is_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "共享自动编号.docx", with_table=True)
            document = Document(str(source))
            add_large_gap_numbering(
                document,
                [document.paragraphs[2], document.tables[0].cell(1, 1).paragraphs[0]],
            )
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="number-spacing-shared")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            numbering = output.part.numbering_part.element
            num = next(item for item in numbering.findall(qn("w:num")) if item.get(qn("w:numId")) == "42")
            self.assertEqual(num.find(qn("w:abstractNumId")).get(qn("w:val")), "42")
            self.assertTrue(any(item.code == "automatic_number_spacing_preserved_shared" for item in result.findings))

    def test_multiple_line_spacing_is_written_as_word_multiple_not_points(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "倍数行距.docx", with_table=False)
            data = profile_to_dict(load_builtin_profile())
            data["styles"]["body"]["line_spacing_mode"] = "one_and_half"
            data["styles"]["body"]["line_spacing_multiple"] = 1.5
            profile = profile_from_dict(data)

            result = process_file(source, profile, stamp="multiple-line-spacing")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            body = output.paragraphs[2]
            self.assertAlmostEqual(body.paragraph_format.line_spacing, 1.5, places=2)
            spacing = body._p.pPr.find(qn("w:spacing"))
            self.assertEqual(spacing.get(qn("w:lineRule")), "auto")
            self.assertEqual(spacing.get(qn("w:line")), "360")

    def test_missing_page_size_uses_profile_defaults_instead_of_failing(self):
        with tempfile.TemporaryDirectory() as temp:
            for variant in ("missing_both", "missing_width"):
                with self.subTest(variant=variant):
                    source = make_sample_docx(Path(temp) / (variant + ".docx"))
                    document = Document(str(source))
                    section_properties = document.sections[0]._sectPr
                    page_size = section_properties.find(qn("w:pgSz"))
                    self.assertIsNotNone(page_size)
                    if variant == "missing_both":
                        section_properties.remove(page_size)
                    else:
                        del page_size.attrib[qn("w:w")]
                    document.save(str(source))
                    reopened = Document(str(source))
                    self.assertIsNone(reopened.sections[0].page_width)

                    result = process_file(source, load_builtin_profile(), stamp="missing-page-size-" + variant)

                    self.assertTrue(result.success, result.error_message)
                    output = Document(str(result.output_path))
                    self.assertAlmostEqual(output.sections[0].page_width.mm, 210, places=1)
                    self.assertAlmostEqual(output.sections[0].page_height.mm, 297, places=1)
                    self.assertTrue(any(item.code == "page_size_missing_defaulted" for item in result.findings))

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
            self.assertAlmostEqual(section.top_margin.mm, 25.4, places=1)
            self.assertAlmostEqual(section.left_margin.mm, 25.4, places=1)
            self.assertEqual(output.paragraphs[3].text, "一、工作目标")
            self.assertEqual(output.paragraphs[9].text, "2026年7月14日")
            self.assertIn("https://example.com/a,b", output.paragraphs[2].text)
            outline_values = [
                paragraph._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val"))
                for paragraph in output.paragraphs[2:7]
            ]
            self.assertEqual(outline_values, ["9", "0", "1", "2", "3"])
            self.assertEqual(sum(item.code == "outline_level_applied" for item in result.findings), 4)
            self.assertEqual(
                [paragraph.style.style_id for paragraph in output.paragraphs[3:7]],
                ["Heading1", "Heading2", "Heading3", "Heading4"],
            )
            self.assertEqual(
                [paragraph._p.pPr.find(qn("w:ind")).get(qn("w:firstLineChars")) for paragraph in output.paragraphs[3:7]],
                ["200", "200", "200", "200"],
            )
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

    def test_source_physical_indents_are_cleared_before_character_indent_is_applied(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "混合缩进.docx", with_table=False)
            document = Document(str(source))
            body = document.paragraphs[2]
            body.runs[0].text = "\t　" + body.runs[0].text
            ind = body._p.get_or_add_pPr().get_or_add_ind()
            ind.set(qn("w:left"), "720")
            ind.set(qn("w:start"), "720")
            ind.set(qn("w:firstLine"), "640")
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="indent-cleanup")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            output_ind = output.paragraphs[2]._p.pPr.find(qn("w:ind"))
            self.assertFalse(output.paragraphs[2].text.startswith(("\t", " ", "　")))
            self.assertEqual(output_ind.get(qn("w:firstLineChars")), "200")
            self.assertIsNone(output_ind.get(qn("w:left")))
            self.assertIsNone(output_ind.get(qn("w:start")))
            self.assertIsNone(output_ind.get(qn("w:firstLine")))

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

    def test_inline_revision_and_hyperlink_runs_are_formatted_without_flattening(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "修订与链接.docx"
            document = Document()
            title = document.add_paragraph("关于开展链接与修订测试工作的通知")
            title.alignment = 1
            document.add_paragraph("各部门：")
            body = document.add_paragraph("正文前缀")
            hyperlink = OxmlElement("w:hyperlink")
            hyperlink.set(qn("r:id"), body.part.relate_to("https://example.com/test", RT.HYPERLINK, is_external=True))
            link_run = OxmlElement("w:r")
            link_properties = OxmlElement("w:rPr")
            link_fonts = OxmlElement("w:rFonts")
            link_fonts.set(qn("w:eastAsia"), "宋体")
            link_properties.append(link_fonts)
            link_run.append(link_properties)
            link_text = OxmlElement("w:t")
            link_text.text = "链接文字"
            link_run.append(link_text)
            hyperlink.append(link_run)
            body._p.append(hyperlink)
            revised_run = body.add_run("修订新增文字")
            body._p.remove(revised_run._r)
            insertion = OxmlElement("w:ins")
            insertion.set(qn("w:id"), "92")
            insertion.set(qn("w:author"), "审阅人")
            revision_hyperlink = OxmlElement("w:hyperlink")
            revision_hyperlink.set(
                qn("r:id"),
                body.part.relate_to("https://example.com/revised", RT.HYPERLINK, is_external=True),
            )
            revision_hyperlink.append(revised_run._r)
            insertion.append(revision_hyperlink)
            body._p.append(insertion)
            document.add_paragraph("示例单位")
            document.add_paragraph("2026年7月31日")
            document.save(str(source))

            before_revisions = revision_count(source)
            result = process_file(source, load_builtin_profile(), stamp="inline-visible-runs")

            self.assertTrue(result.success, result.error_message)
            self.assertEqual(revision_count(result.output_path), before_revisions)
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            hyperlink_fonts = root.xpath(".//w:hyperlink/w:r/w:rPr/w:rFonts/@w:eastAsia", namespaces={"w": W_NS})
            insertion_fonts = root.xpath(
                ".//w:ins/w:hyperlink/w:r/w:rPr/w:rFonts/@w:eastAsia",
                namespaces={"w": W_NS},
            )
            self.assertEqual(hyperlink_fonts, ["仿宋_GB2312", "仿宋_GB2312"])
            self.assertEqual(insertion_fonts, ["仿宋_GB2312"])
            self.assertTrue(root.xpath(".//w:hyperlink[@r:id]", namespaces={"w": W_NS, "r": R_NS}))

    def test_pagination_controls_keep_headings_and_signature_blocks_together(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "分页控制.docx")
            result = process_file(source, load_builtin_profile(), stamp="pagination-controls")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            for index in (0, 1, 3, 4, 5, 6, 7, 8):
                self.assertTrue(output.paragraphs[index].paragraph_format.keep_with_next, index)
                self.assertTrue(output.paragraphs[index].paragraph_format.keep_together, index)
                self.assertTrue(output.paragraphs[index].paragraph_format.widow_control, index)
            self.assertFalse(output.paragraphs[2].paragraph_format.keep_with_next)
            self.assertFalse(output.paragraphs[2].paragraph_format.keep_together)
            self.assertTrue(output.paragraphs[2].paragraph_format.widow_control)
            self.assertFalse(output.paragraphs[9].paragraph_format.keep_with_next)
            self.assertTrue(output.paragraphs[9].paragraph_format.keep_together)

    def test_long_technical_tokens_use_left_alignment_without_text_changes(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "长技术标识.docx", with_table=False)
            document = Document(str(source))
            token = "https://intranet.example/department/project/report?id=20260731,keep=true"
            document.paragraphs[2].text = "请核对网址 " + token + "，内容不得修改。"
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="technical-token")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            self.assertEqual(output.paragraphs[2].alignment, 0)
            self.assertIn(token, output.paragraphs[2].text)
            self.assertTrue(any(item.code == "technical_token_left_aligned" for item in result.findings))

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
        # The default network-college profile deliberately requires its
        # bundled fonts.  Use the legacy-compatible GB/T profile here to
        # verify the separate system-font preference path deterministically.
        profile = load_profile(
            Path(__file__).resolve().parents[1]
            / "src"
            / "gongwen_formatter"
            / "assets"
            / "profiles"
            / "gbt9704_2012_body_v1.json"
        )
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

    def test_academic_and_legal_profiles_apply_distinct_page_and_body_rules(self):
        cases = (
            ("academic_document_v1", 25, 12),
            ("legal_document_v1", 30, 14),
        )
        for profile_id, left_margin_mm, body_size in cases:
            with self.subTest(profile_id=profile_id), tempfile.TemporaryDirectory() as temp:
                source = make_sample_docx(Path(temp) / (profile_id + ".docx"))
                profile = load_builtin_profile(profile_id)
                result = process_file(source, profile, stamp="profile-run")
                self.assertTrue(result.success, result.error_message)
                output = Document(str(result.output_path))
                self.assertAlmostEqual(output.sections[0].left_margin.mm, left_margin_mm, places=1)
                self.assertAlmostEqual(output.paragraphs[2].runs[0].font.size.pt, body_size, places=1)
                self.assertEqual(output.paragraphs[3]._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")), "0")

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
            table_pr = data_table._tbl.tblPr
            table_width = int(table_pr.find(qn("w:tblW")).get(qn("w:w")))
            grid_widths = [
                int(column.get(qn("w:w")))
                for column in data_table._tbl.tblGrid.gridCol_lst
            ]
            self.assertEqual(table_pr.find(qn("w:jc")).get(qn("w:val")), "center")
            self.assertEqual(table_pr.find(qn("w:tblInd")).get(qn("w:w")), "0")
            self.assertEqual(table_pr.find(qn("w:tblLayout")).get(qn("w:type")), "fixed")
            self.assertLessEqual(table_width, 9072)
            self.assertEqual(sum(grid_widths), table_width)
            self.assertEqual(data_table.cell(0, 0).vertical_alignment, WD_CELL_VERTICAL_ALIGNMENT.CENTER)
            self.assertEqual(data_table.cell(0, 0).paragraphs[0].alignment, 1)
            self.assertAlmostEqual(data_table.cell(0, 0).paragraphs[0].runs[0].font.size.pt, 10.5, places=1)
            for row in data_table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
                        self.assertIsNotNone(indent)
                        self.assertIsNone(indent.get(qn("w:firstLineChars")))
                        self.assertIsNone(indent.get(qn("w:firstLine")))
                        self.assertIsNone(indent.get(qn("w:hangingChars")))
                        self.assertIsNone(indent.get(qn("w:hanging")))
                        self.assertIsNone(indent.get(qn("w:leftChars")))
                        self.assertIsNone(indent.get(qn("w:left")))
            self.assertEqual(
                data_table.cell(0, 0).paragraphs[0].runs[0]._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")),
                plan[profile.tables.header_font_role].family,
            )
            self.assertEqual(data_table.rows[1]._tr.trPr.trHeight.get(qn("w:hRule")), "atLeast")
            self.assertIsNotNone(data_table.rows[0]._tr.trPr.find(qn("w:tblHeader")))
            self.assertTrue(
                all(row._tr.get_or_add_trPr().find(qn("w:cantSplit")) is not None for row in data_table.rows)
            )
            self.assertEqual(output.tables[1].cell(0, 0).paragraphs[0].runs[0].font.name, "Courier New")
            self.assertTrue(any(item.code == "table_formatted" and item.applied for item in result.findings))
            self.assertTrue(any(item.code == "table_layout_preserved" for item in result.findings))

    def test_directly_nested_table_is_preserved_while_later_data_table_is_formatted(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "嵌套表格.docx", with_table=False)
            document = Document(str(source))
            outer = document.add_table(rows=2, cols=2)
            outer.cell(0, 0).text = "布局容器"
            inner = outer.cell(0, 1).add_table(rows=1, cols=2)
            inner.cell(0, 0).text = "嵌套"
            inner.cell(0, 1).text = "保持"
            outer.cell(0, 0).paragraphs[0].runs[0].font.name = "Courier New"
            floating = OxmlElement("w:tblpPr")
            floating.set(qn("w:tblpX"), "321")
            outer._tbl.tblPr.append(floating)
            ordinary = document.add_table(rows=3, cols=3)
            for row_index, row in enumerate(ordinary.rows):
                for column_index, cell in enumerate(row.cells):
                    cell.text = "数据%d-%d" % (row_index + 1, column_index + 1)
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="nested-table")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            preserved, formatted = output.tables
            self.assertIsNotNone(preserved._tbl.tblPr.find(qn("w:tblpPr")))
            self.assertEqual(preserved.cell(0, 0).paragraphs[0].runs[0].font.name, "Courier New")
            self.assertEqual(preserved.cell(0, 1).tables[0].cell(0, 1).text, "保持")
            self.assertEqual(formatted._tbl.tblPr.find(qn("w:jc")).get(qn("w:val")), "center")
            self.assertTrue(any(item.code == "table_complex_preserved" for item in result.findings))
            self.assertTrue(any(item.code == "table_formatted" and item.applied for item in result.findings))

    def test_oversized_tables_fit_their_actual_section_and_release_no_wrap(self):
        with tempfile.TemporaryDirectory() as temp:
            source = make_sample_docx(Path(temp) / "超宽表格.docx", with_table=False)
            document = Document(str(source))
            portrait_table = document.add_table(rows=4, cols=12)
            headers = ["序号", "单位", "项目名称", "类别", "负责人", "时间", "预算", "状态", "依据", "风险", "措施", "备注"]
            for column_index, header in enumerate(headers):
                portrait_table.cell(0, column_index).text = header
            for row_index in range(1, 4):
                for column_index in range(12):
                    portrait_table.cell(row_index, column_index).text = (
                        "第%d行第%d列较长内容，必须完整换行显示" % (row_index, column_index + 1)
                    )
            for grid_column in portrait_table._tbl.tblGrid.gridCol_lst:
                grid_column.set(qn("w:w"), "2400")
            floating = OxmlElement("w:tblpPr")
            floating.set(qn("w:tblpX"), "9000")
            portrait_table._tbl.tblPr.append(floating)
            for row in portrait_table.rows:
                for cell in row.cells:
                    tc_pr = cell._tc.get_or_add_tcPr()
                    tc_pr.append(OxmlElement("w:noWrap"))
                    tc_pr.append(OxmlElement("w:tcFitText"))

            landscape = document.add_section()
            landscape.orientation = WD_ORIENT.LANDSCAPE
            landscape.page_width = Mm(297)
            landscape.page_height = Mm(210)
            landscape.left_margin = Mm(18)
            landscape.right_margin = Mm(18)
            landscape_table = document.add_table(rows=3, cols=8)
            for row_index, row in enumerate(landscape_table.rows):
                for column_index, cell in enumerate(row.cells):
                    cell.text = "横向节字段%d-%d，按横向版心扩展" % (row_index + 1, column_index + 1)
            for grid_column in landscape_table._tbl.tblGrid.gridCol_lst:
                grid_column.set(qn("w:w"), "2600")
            document.save(str(source))

            result = process_file(source, load_builtin_profile(), stamp="oversized-table")

            self.assertTrue(result.success, result.error_message)
            output = Document(str(result.output_path))
            first, second = output.tables
            first_width = int(first._tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
            second_width = int(second._tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
            portrait_usable = int(output.sections[0].page_width.twips - output.sections[0].left_margin.twips - output.sections[0].right_margin.twips)
            landscape_usable = int(output.sections[1].page_width.twips - output.sections[1].left_margin.twips - output.sections[1].right_margin.twips)
            self.assertLessEqual(first_width, portrait_usable)
            self.assertEqual(first_width, sum(int(item.get(qn("w:w"))) for item in first._tbl.tblGrid.gridCol_lst))
            self.assertGreater(second_width, first_width)
            self.assertLessEqual(second_width, landscape_usable)
            self.assertIsNone(first._tbl.tblPr.find(qn("w:tblpPr")))
            self.assertFalse(first._element.xpath(".//w:noWrap | .//w:tcFitText"))
            self.assertAlmostEqual(first.cell(1, 1).paragraphs[0].runs[0].font.size.pt, 8.0, places=1)
            margins = first._tbl.tblPr.find(qn("w:tblCellMar"))
            self.assertEqual(margins.find(qn("w:left")).get(qn("w:w")), "30")
            self.assertEqual(margins.find(qn("w:right")).get(qn("w:w")), "30")
            self.assertIn("必须完整换行显示", first.cell(3, 11).text)
            self.assertTrue(any(item.code == "table_width_fitted" and item.applied for item in result.findings))
            self.assertTrue(any(item.code == "table_ultra_wide_compacted" and item.applied for item in result.findings))


if __name__ == "__main__":
    unittest.main()
