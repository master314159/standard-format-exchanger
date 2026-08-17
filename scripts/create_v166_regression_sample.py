from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from gongwen_formatter.processor import process_file
from gongwen_formatter.profile import load_builtin_profile


def main():
    root = Path("qa/v1.6.6-font-table-regression")
    root.mkdir(parents=True, exist_ok=True)
    source = root / "network-college-font-table-source.docx"
    document = Document()
    section = document.sections[0]
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(16)
    section.right_margin = Mm(16)

    title = document.add_paragraph("网络学院文本材料格式回归测试报告")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph("表格、字体与大纲规则核验")
    document.add_paragraph(
        "本文用于检查网络学院默认方案。正文原来使用错误字体和混乱缩进，"
        "整理后应统一为仿宋GB2312三号字，首行缩进2字符。"
    )
    document.add_paragraph("一、字体规则")
    document.add_paragraph("（一）正文和标题")
    document.add_paragraph("1.核对三级标题")
    document.add_paragraph("（1）核对四级标题")
    document.add_paragraph(
        "正文第二段用于再次确认仿宋GB2312、固定30磅行距和首行缩进2字符。"
    )

    table = document.add_table(rows=4, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    values = [
        ["序号", "检查项目", "预期规则", "结果说明"],
        ["1", "字体", "仿宋GB2312", "正文和表体使用目标字体，不再使用GBK字体"],
        ["2", "表格位置", "版心内水平居中", "根据内容调整列宽，长文字自动换行并完整显示"],
        ["3", "表内缩进", "全部为零", "任何单元格都不能套用正文首行缩进2字符"],
    ]
    for row_index, row in enumerate(values):
        for column_index, value in enumerate(row):
            cell = table.cell(row_index, column_index)
            cell.text = value
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.first_line_indent = Pt(32)
            paragraph.paragraph_format.left_indent = Pt(18)
            paragraph.paragraph_format.right_indent = Pt(12)

    # Deliberately make the source wider than the page and give one row an
    # exact height that would clip wrapped text.  The formatter must repair
    # both issues without changing table content.
    for column in table._tbl.tblGrid.gridCol_lst:
        column.set(qn("w:w"), "3600")
    for row in table.rows:
        for cell in row.cells:
            width = cell._tc.tcPr.find(qn("w:tcW"))
            width.set(qn("w:w"), "3600")
    row_height = OxmlElement("w:trHeight")
    row_height.set(qn("w:val"), "180")
    row_height.set(qn("w:hRule"), "exact")
    table.rows[2]._tr.get_or_add_trPr().append(row_height)
    document.save(str(source))

    profile = load_builtin_profile()
    result = process_file(source, profile, stamp="v166-final5")
    if not result.success:
        raise RuntimeError(result.error_message)
    print("PROFILE", profile.profile_id)
    print("BODY_ROLE", profile.styles["body"].font_role)
    print("BODY_FAMILY", profile.fonts[profile.styles["body"].font_role].family)
    print("SOURCE", source.resolve())
    print("OUTPUT", result.output_path.resolve())
    print("REPORT", result.report_path.resolve())
    print("CHANGED", result.changed_count)
    print("WARNINGS", result.warning_count)


if __name__ == "__main__":
    main()
