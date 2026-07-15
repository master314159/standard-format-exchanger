import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from helpers import make_sample_docx
from gongwen_formatter.analyzer import analyze_document
from gongwen_formatter.models import DocumentType, ParagraphRole
from gongwen_formatter.normalizer import normalize_chinese_punctuation, normalize_date, normalize_heading_prefix


class AnalyzerNormalizerTests(unittest.TestCase):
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
            self.assertEqual(analysis.paragraphs[1].role, ParagraphRole.TITLE)
            self.assertGreaterEqual(analysis.paragraphs[1].confidence, 0.85)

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


if __name__ == "__main__":
    unittest.main()
