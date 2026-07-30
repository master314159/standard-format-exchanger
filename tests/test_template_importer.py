import tempfile
import unittest
import sys
import os
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from gongwen_formatter.models import ParagraphRole
from gongwen_formatter.font_embedder import embed_fonts, prepare_font_plan
from gongwen_formatter.profile import load_founder_profile
from gongwen_formatter.profile_store import ProfileStore
from gongwen_formatter.template_importer import analyze_template


def _set_run_font(run, family, size_pt, bold=False):
    run.font.name = family
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn("w:" + key), family)


def make_standard_description(path, body_family="仿宋_GB2312"):
    document = Document()
    section = document.sections[0]
    section.top_margin = Mm(37)
    section.bottom_margin = Mm(35)
    section.left_margin = Mm(28)
    section.right_margin = Mm(26)

    heading = document.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_run_font(heading.add_run("一级标题应使用黑体三号字，不额外加粗。"), "黑体", 16, False)

    body = document.add_paragraph()
    body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body.paragraph_format.first_line_indent = Pt(32)
    body.paragraph_format.line_spacing = Pt(28.95)
    _set_run_font(
        body.add_run("正文内容应使用仿宋_GB2312三号字，首行缩进二字符。"),
        body_family,
        16,
        False,
    )
    document.save(str(path))
    return path


class TemplateImporterTests(unittest.TestCase):
    def test_understands_unit_description_with_title_specification_and_declared_indents(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "网络学院文本材料格式规范.docx"
            document = Document()
            title = document.add_paragraph()
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _set_run_font(title.add_run("网络学院文本材料格式规范"), "FZXiaoBiaoSong-B05", 22, False)
            document.add_paragraph("（方正小标宋，二号，居中）")
            document.add_paragraph("副标题（楷体GB2312，三号，居中）")
            document.add_paragraph("时间、署名等（仿宋GB2312，三号，居中）")
            document.add_paragraph("正文（仿宋GB2312，三号，首行缩进2字符）")
            document.add_paragraph("一、……（一级标题，黑体，三号，首行缩进2字符）")
            document.add_paragraph("（一）……（二级标题，楷体GB2312，三号，首行缩进2字符）")
            document.add_paragraph("1.……（三级标题，仿宋GB2312，三号，首行缩进2字符）")
            document.add_paragraph("行距：固定值30磅")
            document.save(str(source))

            analysis = analyze_template(source)

            self.assertEqual(analysis.samples[ParagraphRole.TITLE].font_family, "FZXiaoBiaoSong-B05")
            self.assertEqual(analysis.samples[ParagraphRole.TITLE].size_pt, 22)
            self.assertEqual(analysis.samples[ParagraphRole.TITLE].alignment, "center")
            self.assertNotIn("副标题", analysis.samples[ParagraphRole.TITLE].text)
            self.assertEqual(analysis.samples[ParagraphRole.SUBTITLE].font_family, "楷体GB2312")
            self.assertEqual(analysis.samples[ParagraphRole.SUBTITLE].size_pt, 16)
            self.assertEqual(analysis.samples[ParagraphRole.SUBTITLE].alignment, "center")
            self.assertEqual(analysis.samples[ParagraphRole.BODY].font_family, "仿宋GB2312")
            self.assertEqual(analysis.samples[ParagraphRole.BODY].first_line_chars, 2)
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_1].font_family, "黑体")
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_1].first_line_chars, 2)
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_2].font_family, "楷体GB2312")
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_3].font_family, "仿宋GB2312")
            self.assertEqual(analysis.samples[ParagraphRole.SIGNATURE].alignment, "center")
            self.assertEqual(analysis.samples[ParagraphRole.DATE].alignment, "center")
            self.assertEqual(analysis.samples[ParagraphRole.BODY].line_spacing_mode, "exact")
            self.assertEqual(analysis.samples[ParagraphRole.BODY].line_spacing_pt, 30)
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_2].line_spacing_pt, 30)

            store = ProfileStore(Path(directory) / "profile-data")
            profile, _ = store.create_from_template(
                source,
                "network_school",
                "网络学院文本材料",
                load_founder_profile(),
            )
            self.assertEqual(profile.styles[ParagraphRole.SIGNATURE.value].alignment, "center")
            self.assertEqual(profile.styles[ParagraphRole.DATE.value].alignment, "center")
            self.assertEqual(profile.styles[ParagraphRole.BODY.value].alignment, "justify")

    def test_analyzes_multiple_line_spacing_without_converting_it_to_points(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "倍数行距说明.docx"
            document = Document()
            body = document.add_paragraph()
            body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            body.paragraph_format.line_spacing = 1.5
            _set_run_font(body.add_run("正文内容应使用仿宋三号字并采用1.5倍行距。"), "仿宋", 16, False)
            document.save(str(source))

            analysis = analyze_template(source)
            sample = analysis.samples[ParagraphRole.BODY]

            self.assertEqual(sample.line_spacing_mode, "one_and_half")
            self.assertEqual(sample.line_spacing_multiple, 1.5)
            self.assertIsNone(sample.line_spacing_pt)

    def test_analyzes_applied_heading_and_body_format(self):
        with tempfile.TemporaryDirectory() as directory:
            source = make_standard_description(Path(directory) / "标准格式说明.docx")
            analysis = analyze_template(source)
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_1].font_family, "黑体")
            self.assertEqual(analysis.samples[ParagraphRole.HEADING_1].size_pt, 16)
            self.assertEqual(analysis.samples[ParagraphRole.BODY].font_family, "仿宋_GB2312")
            self.assertEqual(analysis.samples[ParagraphRole.BODY].size_pt, 16)
            self.assertAlmostEqual(analysis.samples[ParagraphRole.BODY].first_line_chars, 2.0, places=1)
            self.assertTrue(any("未嵌入字体数据" in item for item in analysis.warnings))

    def test_resolves_applied_but_not_embedded_font_from_private_pack(self):
        licensed_pack = Path(__file__).resolve().parents[1] / ".build" / "licensed-fonts"
        supplemental = licensed_pack / "template-fonts" / "fangsong_gb2312.ttf"
        if not supplemental.is_file():
            self.skipTest("private supplemental sample font is not available")
        previous = os.environ.get("GONGWEN_LICENSED_FONT_PACK")
        os.environ["GONGWEN_LICENSED_FONT_PACK"] = str(licensed_pack)
        try:
            with tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                source = make_standard_description(root / "标准格式说明.docx")
                store = ProfileStore(root / "data")
                imported, _analysis = store.create_from_template(
                    source,
                    "applied_sample",
                    "已应用字体样稿",
                    load_founder_profile(),
                )
                body_role = imported.styles[ParagraphRole.BODY.value].font_role
                body_rule = imported.fonts[body_role]
                self.assertEqual(body_role, "template_body")
                self.assertEqual(body_rule.family, "FangSong_GB2312")
                self.assertTrue((store.fonts_dir / body_rule.asset).is_file())
                self.assertEqual(
                    imported.template_source["roles"]["body"]["requested_font"],
                    "仿宋_GB2312",
                )
                self.assertIn(
                    "程序内置同名字体",
                    imported.template_source["roles"]["body"]["font_source"],
                )
        finally:
            if previous is None:
                os.environ.pop("GONGWEN_LICENSED_FONT_PACK", None)
            else:
                os.environ["GONGWEN_LICENSED_FONT_PACK"] = previous

    def test_creates_profile_but_blocks_unresolved_exact_font(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = make_standard_description(root / "标准格式说明.docx", body_family="不存在的仿宋_测试")
            store = ProfileStore(root / "data")
            base = store.list_profiles()[0]
            profile, analysis = store.create_from_template(source, "unit_sample", "单位标准样稿", base)

            self.assertEqual(profile.profile_id, "unit_sample")
            self.assertEqual(profile.styles[ParagraphRole.HEADING_1.value].size_pt, 16)
            self.assertFalse(profile.styles[ParagraphRole.HEADING_1.value].bold)
            self.assertEqual(profile.styles[ParagraphRole.BODY.value].size_pt, 16)
            self.assertAlmostEqual(profile.styles[ParagraphRole.BODY.value].first_line_chars, 2.0, places=1)
            body_font_role = profile.styles[ParagraphRole.BODY.value].font_role
            self.assertEqual(body_font_role, "template_body")
            self.assertTrue(profile.fonts[body_font_role].required)
            self.assertTrue(profile.fonts[body_font_role].asset.startswith("unresolved-template-font-"))
            self.assertEqual(profile.template_source["source_name"], source.name)
            self.assertIn("heading_1", profile.template_source["roles"])
            self.assertTrue(analysis.summary_lines())

            loaded = store.get("unit_sample")
            self.assertEqual(loaded.template_source["source_sha256"], analysis.source_sha256)

    def test_reuses_valid_font_that_is_actually_embedded_in_sample(self):
        licensed_pack = Path(__file__).resolve().parents[1] / ".build" / "licensed-fonts"
        if not licensed_pack.is_dir():
            self.skipTest("private licensed font pack is not available")
        previous = os.environ.get("GONGWEN_LICENSED_FONT_PACK")
        os.environ["GONGWEN_LICENSED_FONT_PACK"] = str(licensed_pack)
        try:
            profile = load_founder_profile()
            plan = prepare_font_plan(profile)
            with tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                source = root / "内嵌字体标准说明.docx"
                document = Document()
                paragraph = document.add_paragraph()
                _set_run_font(
                    paragraph.add_run("二级标题应使用方正楷体三号字。"),
                    plan["kai"].family,
                    16,
                    False,
                )
                document.save(str(source))
                embed_fonts(source, {"kai": plan["kai"]})

                store = ProfileStore(root / "data")
                imported, analysis = store.create_from_template(
                    source,
                    "embedded_sample",
                    "内嵌字体样稿",
                    profile,
                )
                font_role = imported.styles[ParagraphRole.HEADING_2.value].font_role
                self.assertEqual(font_role, "template_heading_2")
                self.assertTrue((store.fonts_dir / imported.fonts[font_role].asset).is_file())
                self.assertTrue(analysis.embedded_fonts)
                self.assertEqual(imported.fonts[font_role].embedding_mode, "full")

                package = root / "embedded_sample.gfp"
                store.export_package(imported, package)
                second_store = ProfileStore(root / "second-data")
                round_tripped = second_store.import_package(package)
                second_role = round_tripped.styles[ParagraphRole.HEADING_2.value].font_role
                self.assertTrue((second_store.fonts_dir / round_tripped.fonts[second_role].asset).is_file())
        finally:
            if previous is None:
                os.environ.pop("GONGWEN_LICENSED_FONT_PACK", None)
            else:
                os.environ["GONGWEN_LICENSED_FONT_PACK"] = previous


if __name__ == "__main__":
    unittest.main()
