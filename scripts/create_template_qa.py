from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


def set_font(run, family, size_pt, bold=False):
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


def make_standard_description(path):
    document = Document()
    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(37)
    section.bottom_margin = Mm(35)
    section.left_margin = Mm(28)
    section.right_margin = Mm(26)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.line_spacing = Pt(28.95)
    set_font(title.add_run("公文标题：使用方正小标宋_GBK二号字。"), "方正小标宋_GBK", 22)

    heading = document.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    heading.paragraph_format.line_spacing = Pt(28.95)
    set_font(heading.add_run("一级标题：使用黑体三号字，不额外加粗。"), "黑体", 16)

    body = document.add_paragraph()
    body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body.paragraph_format.first_line_indent = Pt(32)
    body.paragraph_format.line_spacing = Pt(28.95)
    set_font(
        body.add_run("正文内容：使用仿宋_GB2312三号字，首行缩进二字符，采用固定行距。"),
        "仿宋_GB2312",
        16,
    )

    second = document.add_paragraph()
    second.paragraph_format.line_spacing = Pt(28.95)
    set_font(second.add_run("二级标题：使用方正楷体_GB2312三号字。"), "方正楷体_GB2312", 16)

    document.save(str(path))


def make_unformatted_target(path):
    document = Document()
    section = document.sections[0]
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(20)
    section.right_margin = Mm(20)
    title = document.add_paragraph("关于开展样稿模板导入测试的报告")
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_font(title.runs[0], "Arial", 14, True)
    document.add_paragraph("测试单位：")
    document.add_paragraph("这是一段格式不规范的正文，用于确认程序能够使用标准说明样稿生成的模板进行整理。")
    document.add_paragraph("一、模板识别情况")
    document.add_paragraph("（一）格式应用结果")
    document.add_paragraph("本段用于检查正文的字体、字号、首行缩进和固定行距。")
    document.add_paragraph("2026年7月15日")
    document.save(str(path))


def main():
    output = Path(__file__).resolve().parents[1] / "qa" / "template-import-v1.4.0"
    output.mkdir(parents=True, exist_ok=True)
    make_standard_description(output / "标准公文格式说明_测试样稿.docx")
    make_unformatted_target(output / "待整理文档_模板测试.docx")
    print(output)


if __name__ == "__main__":
    main()

