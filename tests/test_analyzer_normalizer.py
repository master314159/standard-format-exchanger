import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from helpers import make_sample_docx
from gongwen_formatter.analyzer import analyze_document
from gongwen_formatter.models import DocumentType, ParagraphRole
from gongwen_formatter.normalizer import normalize_chinese_punctuation, normalize_date, normalize_heading_prefix, normalize_text
from gongwen_formatter.profile import load_builtin_profile


def add_custom_numbering(document, paragraph, num_id, level_text, number_format):
    numbering = document.part.numbering_part.element
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(num_id))
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    for name, value in (
        ("start", "1"),
        ("numFmt", number_format),
        ("lvlText", level_text),
        ("suff", "space"),
    ):
        node = OxmlElement("w:" + name)
        node.set(qn("w:val"), value)
        level.append(node)
    abstract.append(level)
    first_num = numbering.find(qn("w:num"))
    if first_num is None:
        numbering.append(abstract)
    else:
        numbering.insert(numbering.index(first_num), abstract)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    reference = OxmlElement("w:abstractNumId")
    reference.set(qn("w:val"), str(num_id))
    num.append(reference)
    numbering.append(num)
    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    identifier = OxmlElement("w:numId")
    identifier.set(qn("w:val"), str(num_id))
    num_pr.extend((ilvl, identifier))
    paragraph._p.get_or_add_pPr().insert(0, num_pr)


class AnalyzerNormalizerTests(unittest.TestCase):
    def test_attachment_front_matter_title_and_hidden_numbering_are_recognized(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "课程大纲截图等价样本.docx"
            document = Document()
            document.add_paragraph("附件1：课程大纲模板")
            form = document.add_table(rows=3, cols=4)
            form.cell(0, 0).text = "课程名称"
            form.cell(0, 2).text = "课程编码"
            form.cell(1, 0).text = "编（修）单位"
            form.cell(1, 2).text = "编（修）人与工号"
            title = document.add_paragraph("《****（课程名称）》课程大纲（宋体三号，加粗，居中）")
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph("一、课程概述（宋体小四号，加粗）")
            auto_h2 = document.add_paragraph("课程结构")
            add_custom_numbering(document, auto_h2, 71, "（%1）", "chineseCounting")
            document.add_paragraph("第一章 概论")
            auto_chapter = document.add_paragraph("***技术与工具")
            add_custom_numbering(document, auto_chapter, 72, "第%1章：", "chineseCounting")
            numbered_instruction = document.add_paragraph("理论讲授：教师讲解、演示等方式，介绍基本概念和原理。")
            add_custom_numbering(document, numbered_instruction, 73, "%1.", "decimal")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.ATTACHMENT)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.TITLE)
            self.assertEqual(analysis.paragraphs[2].role, ParagraphRole.HEADING_1)
            self.assertEqual(analysis.paragraphs[3].role, ParagraphRole.HEADING_2)
            self.assertEqual(analysis.paragraphs[4].role, ParagraphRole.HEADING_1)
            self.assertEqual(analysis.paragraphs[5].role, ParagraphRole.HEADING_1)
            self.assertEqual(analysis.paragraphs[6].role, ParagraphRole.BODY)
            self.assertEqual(
                sum(item.code == "automatic_numbering_role_inferred" for item in analysis.findings),
                2,
            )

    def test_malformed_numbering_level_does_not_abort_other_formatting(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "异常编号层级.docx"
            document = Document()
            paragraph = document.add_paragraph("异常来源但仍可识别的章节")
            add_custom_numbering(document, paragraph, 81, "第%1章：", "chineseCounting")
            abstract = next(
                node
                for node in document.part.numbering_part.element.findall(qn("w:abstractNum"))
                if node.get(qn("w:abstractNumId")) == "81"
            )
            abstract.find(qn("w:lvl")).set(qn("w:ilvl"), "not-a-number")
            paragraph._p.pPr.numPr.ilvl.set(qn("w:val"), "not-a-number")
            document.add_paragraph("其余正文仍应继续处理。")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.HEADING_1)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.BODY)

    def test_visible_inline_revision_text_participates_in_analysis(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "inline-revision.docx"
            document = Document()
            paragraph = document.add_paragraph()
            run = paragraph.add_run("关于开展修订内容测试工作的通知")
            paragraph._p.remove(run._r)
            insertion = OxmlElement("w:ins")
            insertion.set(qn("w:id"), "1")
            insertion.set(qn("w:author"), "测试人员")
            insertion.append(run._r)
            paragraph._p.append(insertion)
            document.add_paragraph("各部门：")
            document.add_paragraph("正文内容。")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.document_type, DocumentType.NOTICE)
            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.TITLE)
            self.assertIn("关于开展修订内容测试工作的通知", analysis.paragraphs[0].text)

    def test_existing_outline_level_overrides_numbering_shape(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "outline-authority.docx"
            document = Document()
            document.add_paragraph("1、虽然使用整数序号但样式明确为二级标题", style="Heading 2")
            document.add_paragraph("正文内容。")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.HEADING_2)
            self.assertGreaterEqual(analysis.paragraphs[0].confidence, 0.95)

    def test_explanatory_numbered_sentence_with_heading_style_is_downgraded(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "misleading-outline.docx"
            document = Document()
            document.add_paragraph("课程大纲模板")
            paragraph = document.add_paragraph(
                "1.编制依据：需说明文件编号、文件名称以及文件来源（公司文件、外来文件或用户要求等）",
                style="Heading 3",
            )
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.BODY)
            self.assertTrue(
                any(item.code == "implausible_existing_outline_downgraded" for item in analysis.findings)
            )

    def test_short_explicit_heading_with_terminal_punctuation_is_preserved(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "short-heading-punctuation.docx"
            document = Document()
            document.add_paragraph("课程大纲模板")
            document.add_paragraph("一、工作安排。", style="Heading 1")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.HEADING_1)

    def test_document_type_and_roles(self):
        with tempfile.TemporaryDirectory() as temp:
            path = make_sample_docx(Path(temp) / "sample.docx", "通知")
            analysis = analyze_document(path)
            self.assertEqual(analysis.document_type, DocumentType.NOTICE)
            roles = [item.role for item in analysis.paragraphs]
            self.assertEqual(roles[0], ParagraphRole.TITLE)
            self.assertEqual(roles[1], ParagraphRole.RECIPIENT)
            self.assertIn(ParagraphRole.HEADING_1, roles)
            self.assertIn(ParagraphRole.HEADING_4, roles)
            self.assertEqual(roles[9], ParagraphRole.DATE)

    def test_limited_normalization(self):
        text = "根据安排,请落实!网址 https://example.com/a,b 不变。"
        self.assertEqual(normalize_chinese_punctuation(text), "根据安排，请落实！网址 https://example.com/a,b 不变。")
        self.assertEqual(normalize_date("2026-07-14"), "2026年7月14日")
        self.assertEqual(normalize_heading_prefix("一.任务", ParagraphRole.HEADING_1), "一、任务")
        self.assertEqual(normalize_heading_prefix("(一)任务", ParagraphRole.HEADING_2), "（一）任务")
        self.assertEqual(normalize_heading_prefix("1、任务", ParagraphRole.HEADING_3), "1.任务")
        self.assertEqual(normalize_heading_prefix("1、一级内容", ParagraphRole.HEADING_1), "一、一级内容")
        self.assertEqual(normalize_heading_prefix("3.2 二级内容", ParagraphRole.HEADING_2), "（二）二级内容")
        self.assertEqual(normalize_heading_prefix("3.2.4 三级内容", ParagraphRole.HEADING_3), "4.三级内容")
        self.assertEqual(normalize_heading_prefix("3.2.4.1 四级内容", ParagraphRole.HEADING_4), "（1）四级内容")
        self.assertEqual(normalize_heading_prefix("一、      工作安排", ParagraphRole.HEADING_1), "一、工作安排")
        self.assertEqual(normalize_heading_prefix("（一）\t总体要求", ParagraphRole.HEADING_2), "（一）总体要求")
        self.assertEqual(normalize_heading_prefix("1.　　具体任务", ParagraphRole.HEADING_3), "1.具体任务")
        self.assertEqual(normalize_heading_prefix("（1）   落实措施", ParagraphRole.HEADING_4), "（1）落实措施")
        rules = load_builtin_profile().normalization
        self.assertEqual(normalize_text("\t　　正文内容", ParagraphRole.BODY, rules), "正文内容")

    def test_centered_second_title_line_is_high_confidence(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "multi-title.docx"
            document = Document()
            for text, size in (("培训销售线索五看一判", 22), ("分层决策模型方法论", 18)):
                paragraph = document.add_paragraph(text)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.runs[0].font.size = Pt(size)
            document.add_paragraph("结构评分与行动分层版本")
            document.add_paragraph("一、模型定位")
            document.save(str(path))
            analysis = analyze_document(path)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.SUBTITLE)
            self.assertGreaterEqual(analysis.paragraphs[1].confidence, 0.85)

    def test_misaligned_subtitle_before_recipient_is_recognized(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "misaligned-subtitle.docx"
            document = Document()
            document.add_paragraph("关于开展测试工作的通知")
            document.add_paragraph("多类型文档转换与版式核验")
            document.add_paragraph("各部门、各单位：")
            document.add_paragraph("根据安排，现将有关事项通知如下。")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.TITLE)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.SUBTITLE)
            self.assertGreaterEqual(analysis.paragraphs[1].confidence, 0.85)
            self.assertEqual(analysis.paragraphs[2].role, ParagraphRole.RECIPIENT)

    def test_centered_generic_first_line_is_high_confidence_title(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "generic-centered-title.docx"
            document = Document()
            title = document.add_paragraph("合并单元格与附件格式测试材料")
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph("本材料用于验证普通文档格式转换。")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(analysis.paragraphs[0].role, ParagraphRole.TITLE)
            self.assertGreaterEqual(analysis.paragraphs[0].confidence, 0.85)

    def test_article_sections_and_existing_heading_styles_are_recognized(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "outline.docx"
            document = Document()
            document.add_paragraph("测试报告")
            document.add_paragraph("第一部分 市场洞察")
            document.add_paragraph("第一节 总体情况")
            styled = document.add_paragraph("既有样式标题")
            styled.style = document.styles["Heading 3"]
            document.add_paragraph("资料来源")
            document.save(str(path))
            analysis = analyze_document(path)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.HEADING_1)
            self.assertEqual(analysis.paragraphs[2].role, ParagraphRole.HEADING_2)
            self.assertEqual(analysis.paragraphs[3].role, ParagraphRole.HEADING_3)
            self.assertEqual(analysis.paragraphs[4].role, ParagraphRole.HEADING_1)

    def test_long_numbered_body_lists_are_not_misclassified_as_bold_headings(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "numbered-body.docx"
            document = Document()
            document.add_paragraph("测试报告")
            document.add_paragraph("1. 这是正文列表内容，包含完整句子和句号，不应被识别成三级标题，也不应被程序加粗。")
            document.add_paragraph("（1）这是另一条正文说明；它也不应被识别成四级标题。")
            document.save(str(path))
            analysis = analyze_document(path)
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.BODY)
            self.assertEqual(analysis.paragraphs[2].role, ParagraphRole.BODY)

    def test_markdown_headings_from_wps_conversion_become_outline_roles(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "markdown-headings.docx"
            document = Document()
            document.add_paragraph("# 功能清单")
            document.add_paragraph("## 1. 文档安全")
            document.add_paragraph("### 1.1 输入校验")
            document.add_paragraph("#### 注意事项")
            document.add_paragraph("- 这是普通正文列表。")
            document.save(str(path))
            analysis = analyze_document(path)
            self.assertEqual(
                [item.role for item in analysis.paragraphs],
                [
                    ParagraphRole.TITLE,
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_3,
                    ParagraphRole.BODY,
                ],
            )
            self.assertTrue(all(item.confidence >= 0.85 for item in analysis.paragraphs[:4]))
            self.assertEqual(normalize_heading_prefix("# 功能清单", ParagraphRole.TITLE), "功能清单")
            self.assertEqual(normalize_heading_prefix("## 1. 文档安全", ParagraphRole.HEADING_1), "一、文档安全")

    def test_decimal_outline_and_arabic_top_level_are_recognized_as_a_hierarchy(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "decimal-outline.docx"
            document = Document()
            document.add_paragraph("培训体系建设方案")
            document.add_paragraph("1、现有岗位资格培训情况")
            document.add_paragraph("1.1 全面梳理通用管理角色")
            document.add_paragraph("1.2 系统归集角色对应业务场景")
            document.add_paragraph("2、构建干部职工能力模型")
            document.add_paragraph("3.1 干部及一般管理人员")
            document.add_paragraph("3.2.1 技术型专家及一般技术人员")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(
                [item.role for item in analysis.paragraphs[1:]],
                [
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_3,
                ],
            )
            self.assertTrue(all(item.confidence >= 0.85 for item in analysis.paragraphs[1:]))

    def test_space_separated_arabic_top_level_is_recognized_with_decimal_children(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "space-decimal-outline.docx"
            document = Document()
            document.add_paragraph("测试报告")
            document.add_paragraph("1 主要进展")
            document.add_paragraph("1.1 结构识别")
            document.add_paragraph("1.1.1 字体处理")
            document.add_paragraph("2 下一步安排")
            document.add_paragraph("2.1 扩大测试")
            document.save(str(path))

            analysis = analyze_document(path)

            self.assertEqual(
                [item.role for item in analysis.paragraphs[1:]],
                [
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_3,
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                ],
            )
            self.assertEqual(
                normalize_heading_prefix("1 主要进展", ParagraphRole.HEADING_1),
                "一、主要进展",
            )


if __name__ == "__main__":
    unittest.main()
