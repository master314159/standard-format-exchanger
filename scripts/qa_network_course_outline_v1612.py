import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from gongwen_formatter.font_embedder import prepare_font_plan
from gongwen_formatter.processor import process_file
from gongwen_formatter.profile import load_builtin_profile


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def add_numbering(document, paragraphs, num_id, level_text, number_format, start=1):
    numbering = document.part.numbering_part.element
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(num_id))
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    for name, value in (
        ("start", str(start)),
        ("numFmt", number_format),
        ("lvlText", level_text),
        ("suff", "tab"),
    ):
        node = OxmlElement("w:" + name)
        node.set(qn("w:val"), value)
        level.append(node)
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
    ref = OxmlElement("w:abstractNumId")
    ref.set(qn("w:val"), str(num_id))
    num.append(ref)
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


def create_source(path):
    document = Document()
    section = document.sections[0]
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(18)
    section.right_margin = Mm(18)

    document.add_paragraph("附件1：课程大纲模板")
    table = document.add_table(rows=3, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    labels = (
        (0, 0, "课程名称"),
        (0, 2, "课程编码"),
        (1, 0, "编（修）单位"),
        (1, 2, "编（修）人与工号"),
        (2, 0, "审定人（组）"),
        (2, 2, "审定日期"),
    )
    for row, column, text in labels:
        cell = table.cell(row, column)
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        run.font.name = "宋体"
        run.font.size = Pt(13 if row == 0 else 10.5)
        run.bold = (row, column) in ((0, 0), (2, 2))
        cell.paragraphs[0].paragraph_format.first_line_indent = Pt(21)
    for column in table._tbl.tblGrid.gridCol_lst:
        column.set(qn("w:w"), "4000")

    title = document.add_paragraph("《****（课程名称）》课程大纲（宋体三号，加粗，居中）")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.name = "宋体"
    title.runs[0].font.size = Pt(16)
    title.runs[0].bold = True

    document.add_paragraph("一、课程概述（宋体小四号，加粗）")
    document.add_paragraph("（具体内容）宋体5号")
    document.add_paragraph("如：本课程旨在介绍***领域的基本概念、原理和技术应用。")
    document.add_paragraph("二、课程目标")
    document.add_paragraph("（明确目标和培训成果）")
    document.add_paragraph("如：学员应该能够理解基本概念；掌握常用技术和工具。")
    document.add_paragraph("三、适用对象")
    document.add_paragraph("（明确课程适用的公司岗位或专业群体）")
    document.add_paragraph("四、主体内容")
    document.add_paragraph("提醒：（按课程结构，分章、节或专题列出具体内容和知识点，至少二级）")

    auto_h2_1 = document.add_paragraph("主要知识技能要点")
    auto_h2_2 = document.add_paragraph("课程结构")
    add_numbering(document, [auto_h2_1, auto_h2_2], 201, "（%1）", "chineseCounting")

    manual_chapter = document.add_paragraph("第一章 概论")
    add_numbering(document, [manual_chapter], 202, "%1.", "decimal")
    inherited_num_pr = manual_chapter._p.pPr.find(qn("w:numPr"))
    manual_chapter._p.pPr.remove(inherited_num_pr)
    old_style = document.styles.add_style("旧模板第一章", WD_STYLE_TYPE.PARAGRAPH)
    old_style._element.get_or_add_pPr().append(inherited_num_pr)
    old_style.font.name = "Calibri"
    manual_chapter.style = old_style

    auto_section_1 = document.add_paragraph("***概念")
    auto_section_2 = document.add_paragraph("***基本原理")
    add_numbering(document, [auto_section_1, auto_section_2], 203, "第%1节：", "chineseCounting")
    document.add_paragraph("******")

    auto_chapter_2 = document.add_paragraph("***技术与工具")
    add_numbering(document, [auto_chapter_2], 204, "第%1章：", "chineseCounting", start=2)
    document.add_paragraph("*****")
    document.add_paragraph("第三章：***应用案例")
    document.add_paragraph("******")

    document.add_paragraph("五、教学方法")
    document.add_paragraph("（说明教学策略和方法），如：")
    methods = [
        "理论讲授：教师讲解、演示等方式，介绍基本概念、原理和技术；",
        "实例分析：分析实际案例，加深理解和应用能力；",
        "实际操作：组织学员动手操作，巩固所学知识并训练实际操作能力；",
        "小组讨论：促进思维碰撞和合作分享。",
    ]
    method_paragraphs = [document.add_paragraph(text) for text in methods]
    add_numbering(document, method_paragraphs, 205, "%1.", "decimal")
    document.add_paragraph("六、课程载体要求")
    document.add_paragraph("明确课程包的载体形式。")
    document.save(str(path))


def paragraph_by_text(document, value):
    return next(paragraph for paragraph in document.paragraphs if paragraph.text == value)


def outline_value(paragraph):
    node = paragraph._p.get_or_add_pPr().find(qn("w:outlineLvl"))
    return None if node is None else node.get(qn("w:val"))


def main():
    root = Path("qa/v1.6.12-network-course-outline")
    root.mkdir(parents=True, exist_ok=True)
    source = root / "课程大纲截图等价原文.docx"
    create_source(source)
    source_hash = sha256(source)

    profile = load_builtin_profile("network_college_text_v1")
    plan = prepare_font_plan(profile)
    result = process_file(source, profile, stamp="v1612-screenshot-equivalent")
    if not result.success:
        raise RuntimeError(result.error_message)
    if sha256(source) != source_hash:
        raise AssertionError("源文件哈希发生变化")

    output = Document(str(result.output_path))
    expected_roles = {
        "一、课程概述（宋体小四号，加粗）": ("Heading1", "0"),
        "二、课程目标": ("Heading1", "0"),
        "三、适用对象": ("Heading1", "0"),
        "四、主体内容": ("Heading1", "0"),
        "主要知识技能要点": ("Heading2", "1"),
        "课程结构": ("Heading2", "1"),
        "第一章 概论": ("Heading1", "0"),
        "***概念": ("Heading2", "1"),
        "***基本原理": ("Heading2", "1"),
        "***技术与工具": ("Heading1", "0"),
        "第三章：***应用案例": ("Heading1", "0"),
        "五、教学方法": ("Heading1", "0"),
        "六、课程载体要求": ("Heading1", "0"),
    }
    for text, (style_id, outline) in expected_roles.items():
        paragraph = paragraph_by_text(output, text)
        assert paragraph.style.style_id == style_id, (text, paragraph.style.style_id)
        assert outline_value(paragraph) == outline, (text, outline_value(paragraph))

    title = paragraph_by_text(output, "《****（课程名称）》课程大纲（宋体三号，加粗，居中）")
    title_family = plan[profile.styles["title"].font_role].family
    assert title.style.style_id == "GWFTitle"
    assert title.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert all(
        run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) == title_family
        and abs(run.font.size.pt - 22.0) < 0.1
        and run.bold is False
        for run in title.runs
        if run.text
    )

    body_family = plan[profile.styles["body"].font_role].family
    body = paragraph_by_text(output, "如：本课程旨在介绍***领域的基本概念、原理和技术应用。")
    assert body._p.pPr.find(qn("w:ind")).get(qn("w:firstLineChars")) == "200"
    assert all(run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) == body_family for run in body.runs if run.text)

    manual_chapter = paragraph_by_text(output, "第一章 概论")
    third_chapter = paragraph_by_text(output, "第三章：***应用案例")
    auto_chapter = paragraph_by_text(output, "***技术与工具")
    assert manual_chapter._p.pPr.find(qn("w:numPr")) is None
    assert third_chapter._p.pPr.find(qn("w:numPr")) is None
    assert auto_chapter._p.pPr.find(qn("w:numPr")) is not None

    for style_name, outline in (("Heading 1", "0"), ("Heading 2", "1"), ("Heading 3", "2"), ("Heading 4", "3")):
        style = output.styles[style_name]
        ppr = style._element.get_or_add_pPr()
        assert ppr.find(qn("w:numPr")) is None
        assert ppr.find(qn("w:outlineLvl")).get(qn("w:val")) == outline
        assert ppr.find(qn("w:ind")).get(qn("w:firstLineChars")) == "200"
        assert style._element.find(qn("w:qFormat")) is not None

    table = output.tables[0]
    assert table.alignment == WD_TABLE_ALIGNMENT.CENTER
    assert table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is None
    table_width = int(table._tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
    assert table_width <= 9072
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
                assert indent is not None
                assert indent.get(qn("w:firstLineChars")) is None
                for run in paragraph.runs:
                    if run.text:
                        assert run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) == body_family
                        assert run.bold is False

    method = paragraph_by_text(output, methods_text := "理论讲授：教师讲解、演示等方式，介绍基本概念、原理和技术；")
    assert method.style.style_id == "GWFBody"
    assert outline_value(method) == "9"
    assert method._p.pPr.find(qn("w:numPr")) is not None

    required_findings = {
        "automatic_numbering_role_inferred",
        "manual_numbering_preserved",
        "table_form_grid_detected",
    }
    actual_findings = {item.code for item in result.findings}
    assert required_findings <= actual_findings, required_findings - actual_findings

    structural = {
        "source": str(source.resolve()),
        "output": str(result.output_path.resolve()),
        "report": str(result.report_path.resolve()),
        "source_sha256": source_hash,
        "output_sha256": sha256(result.output_path),
        "profile": profile.profile_id,
        "title_family": title_family,
        "body_family": body_family,
        "verified_heading_count": len(expected_roles),
        "table_width_twips": table_width,
        "required_findings": sorted(required_findings),
        "status": "PASS",
    }
    (root / "structural-qa.json").write_text(json.dumps(structural, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(structural, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
