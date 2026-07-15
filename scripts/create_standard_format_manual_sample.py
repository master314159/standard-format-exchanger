"""Create the manual standard-format DOCX used to test template import."""

import hashlib
import json
import os
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from gongwen_formatter.font_embedder import FontPlanEntry, embed_fonts


ROOT = Path(__file__).resolve().parents[1]
PACK = ROOT / ".build" / "licensed-fonts"
OUTPUT = ROOT / "manual-test" / "标准公文格式说明_手动测试样稿.docx"

TITLE_FONT = "方正小标宋_GBK"
BODY_FONT = "仿宋_GB2312"
HEI_FONT = "黑体"
KAI_FONT = "方正楷体_GB2312"
PAGE_FONT = "公文助手页码宋体替代"


def set_run_font(run, family, size_pt, bold=False):
    run.font.name = family
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = False
    run.font.underline = False
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn("w:" + name), family)
    color = rpr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rpr.append(color)
    color.set(qn("w:val"), "000000")


def set_outline(paragraph, level):
    ppr = paragraph._p.get_or_add_pPr()
    node = ppr.find(qn("w:outlineLvl"))
    if node is None:
        node = OxmlElement("w:outlineLvl")
        ppr.append(node)
    node.set(qn("w:val"), str(level))


def format_paragraph(paragraph, alignment, first_chars=0, before=0, after=0, line=28.95):
    paragraph.alignment = alignment
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(line)
    fmt.first_line_indent = Pt(16 * first_chars) if first_chars else Pt(0)
    fmt.left_indent = Pt(0)
    fmt.right_indent = Pt(0)


def add_role_paragraph(document, text, family, size, alignment, bold=False, first_chars=0, outline=None):
    paragraph = document.add_paragraph()
    format_paragraph(paragraph, alignment, first_chars=first_chars)
    run = paragraph.add_run(text)
    set_run_font(run, family, size, bold)
    if outline is not None:
        set_outline(paragraph, outline)
    return paragraph


def set_cell_margins(cell, top=80, start=100, bottom=80, end=100):
    tcpr = cell._tc.get_or_add_tcPr()
    margins = tcpr.find(qn("w:tcMar"))
    if margins is None:
        margins = OxmlElement("w:tcMar")
        tcpr.append(margins)
    for tag, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = margins.find(qn("w:" + tag))
        if node is None:
            node = OxmlElement("w:" + tag)
            margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblpr = table._tbl.tblPr
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:w"), str(sum(widths)))
    tblw.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            tcpr = cell._tc.get_or_add_tcPr()
            tcw = tcpr.find(qn("w:tcW"))
            if tcw is None:
                tcw = OxmlElement("w:tcW")
                tcpr.append(tcw)
            tcw.set(qn("w:w"), str(widths[index]))
            tcw.set(qn("w:type"), "dxa")
            set_cell_margins(cell)


def add_page_field(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    prefix = paragraph.add_run("— ")
    set_run_font(prefix, PAGE_FONT, 14)
    begin_run = OxmlElement("w:r")
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin_run.append(begin)
    instr_run = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    instr_run.append(instr)
    separate_run = OxmlElement("w:r")
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    separate_run.append(separate)
    number_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn("w:" + name), PAGE_FONT)
    rpr.append(rfonts)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "28")
    rpr.append(size)
    number_run.append(rpr)
    text = OxmlElement("w:t")
    text.text = "1"
    number_run.append(text)
    end_run = OxmlElement("w:r")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run.append(end)
    paragraph._p.extend((begin_run, instr_run, separate_run, number_run, end_run))
    suffix = paragraph.add_run(" —")
    set_run_font(suffix, PAGE_FONT, 14)


def set_document_defaults(document):
    section = document.sections[0]
    section.start_type = WD_SECTION_START.NEW_PAGE
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(37)
    section.bottom_margin = Mm(35)
    section.left_margin = Mm(28)
    section.right_margin = Mm(26)
    section.header_distance = Mm(15)
    section.footer_distance = Mm(17)

    normal = document.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(16)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    normal.paragraph_format.line_spacing = Pt(28.95)


def build_document(path):
    document = Document()
    set_document_defaults(document)

    add_role_paragraph(
        document,
        "公文标题：使用方正小标宋_GBK二号字",
        TITLE_FONT,
        22,
        WD_ALIGN_PARAGRAPH.CENTER,
    )
    add_role_paragraph(
        document,
        "本文件供离线公文格式整理器进行标准样稿导入测试。各说明段落本身已经应用所说明的目标格式。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_chars=2,
    )
    add_role_paragraph(
        document,
        "主送机关：使用仿宋_GB2312三号字，居左顶格，末尾使用全角冒号。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
    )
    add_role_paragraph(
        document,
        "正文内容：使用仿宋_GB2312三号字，两端对齐，首行缩进二字符，采用二十八点九五磅固定行距。正文中原有的必要强调可以保留，但普通正文不得无故加粗。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_chars=2,
    )

    add_role_paragraph(
        document,
        "一、一级标题：使用黑体三号字，不额外加粗",
        HEI_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
        outline=0,
    )
    add_role_paragraph(
        document,
        "一级标题使用汉字序号“一、”，标题段落进入大纲一级。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_chars=2,
    )
    add_role_paragraph(
        document,
        "（一）二级标题：使用方正楷体_GB2312三号字",
        KAI_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
        outline=1,
    )
    add_role_paragraph(
        document,
        "二级标题使用括号汉字序号“（一）”，标题段落进入大纲二级。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_chars=2,
    )
    add_role_paragraph(
        document,
        "1. 三级标题：使用仿宋_GB2312三号字并加粗",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
        bold=True,
        outline=2,
    )
    add_role_paragraph(
        document,
        "（1）四级标题：使用仿宋_GB2312三号字并加粗",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
        bold=True,
        outline=3,
    )

    page_break = document.add_paragraph()
    page_break.add_run().add_break(WD_BREAK.PAGE)

    add_role_paragraph(
        document,
        "附件说明：使用仿宋_GB2312三号字，位于正文之后，序号和名称规范排列。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
    )
    add_role_paragraph(
        document,
        "发文机关署名：使用仿宋_GB2312三号字，按版心和日期位置规范右对齐。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.RIGHT,
    )
    add_role_paragraph(
        document,
        "成文日期：使用仿宋_GB2312三号字，示例为二〇二六年七月十六日。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.RIGHT,
    )

    caption = add_role_paragraph(
        document,
        "表格格式示例",
        HEI_FONT,
        16,
        WD_ALIGN_PARAGRAPH.LEFT,
    )
    caption.paragraph_format.space_before = Pt(8)
    table = document.add_table(rows=4, cols=3)
    table.style = "Table Grid"
    values = [
        ("项目", "标准格式", "测试要点"),
        ("表头", "黑体四号", "居中、垂直居中"),
        ("表体", "仿宋_GB2312四号", "保留列宽、边框和合并关系"),
        ("复杂表格", "保护原布局", "无法安全判断时只报告，不强行重排"),
    ]
    for row_index, row in enumerate(table.rows):
        if row_index == 0:
            trpr = row._tr.get_or_add_trPr()
            repeat = OxmlElement("w:tblHeader")
            repeat.set(qn("w:val"), "true")
            trpr.append(repeat)
        for column_index, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if column_index != 2 else WD_ALIGN_PARAGRAPH.LEFT
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            run = paragraph.add_run(values[row_index][column_index])
            set_run_font(run, HEI_FONT if row_index == 0 else BODY_FONT, 14, False)
    set_table_geometry(table, [1500, 3100, 4240])

    add_role_paragraph(
        document,
        "页码说明：页码使用四号半角宋体类字体，置于版心下边缘之下，数字左右各放一条一字线。",
        BODY_FONT,
        16,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_chars=2,
    )

    footer = document.sections[0].footer
    footer.is_linked_to_previous = False
    add_page_field(footer.paragraphs[0])

    document.core_properties.title = "标准公文格式说明（手动测试样稿）"
    document.core_properties.subject = "离线公文格式整理器标准样稿导入测试"
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(path))


def embed_verified_fonts(path):
    os.environ["GONGWEN_LICENSED_FONT_PACK"] = str(PACK)
    manifest_path = PACK / "licensed-fonts-manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest_sha = hashlib.sha256(manifest_path.read_bytes()).hexdigest()
    display_names = {
        "title": TITLE_FONT,
        "hei": HEI_FONT,
        "kai": KAI_FONT,
    }
    standard_names = {
        "title": "二号方正小标宋 GBK",
        "hei": "三号黑体",
        "kai": "三号方正楷体 GB2312",
    }
    plan = {}
    for role in ("title", "hei", "kai"):
        item = manifest["fonts"][role]
        plan[role] = FontPlanEntry(
            role=role,
            family=display_names[role],
            fallback="SimSun",
            asset_path=PACK / item["file"],
            should_embed=True,
            source="licensed_full",
            standard_name=standard_names[role],
            requested_family=display_names[role],
            embedding_mode="full",
            required=True,
            editable_required=True,
            licensed=True,
            sha256=item["sha256"],
            postscript_name=item["postscript_name"],
            fs_type=item["fs_type"],
            manifest_sha256=manifest_sha,
            real_family=item["family"],
        )
    supplemental = PACK / "template-fonts" / "fangsong_gb2312.ttf"
    supplemental_manifest_path = PACK / "template-fonts" / "template-fonts-manifest.json"
    supplemental_manifest = json.loads(supplemental_manifest_path.read_text(encoding="utf-8"))
    supplemental_item = supplemental_manifest["fonts"]["fangsong_gb2312"]
    plan["body"] = FontPlanEntry(
        role="body",
        family=BODY_FONT,
        fallback="SimSun",
        asset_path=supplemental,
        should_embed=True,
        source="licensed_full",
        standard_name="三号仿宋 GB2312",
        requested_family=BODY_FONT,
        embedding_mode="full",
        required=True,
        editable_required=True,
        licensed=False,
        sha256=supplemental_item["sha256"],
        postscript_name=supplemental_item["postscript_name"],
        fs_type=supplemental_item["fs_type"],
        manifest_sha256=hashlib.sha256(supplemental_manifest_path.read_bytes()).hexdigest(),
        real_family=supplemental_item["family"],
    )
    page_path = ROOT / "src" / "gongwen_formatter" / "assets" / "fonts" / "GongwenAssistantSerif-SemiBold.ttf"
    plan["page_number"] = FontPlanEntry(
        role="page_number",
        family=PAGE_FONT,
        fallback="SimSun",
        asset_path=page_path,
        should_embed=True,
        source="embedded_full",
        standard_name="四号半角宋体类页码",
        requested_family=PAGE_FONT,
        embedding_mode="full",
        required=True,
        editable_required=False,
        licensed=False,
        sha256=hashlib.sha256(page_path.read_bytes()).hexdigest(),
        real_family=PAGE_FONT,
    )
    embed_fonts(path, plan)


def main():
    if not (PACK / "licensed-fonts-manifest.json").is_file():
        raise SystemExit("Validated private font pack is missing")
    build_document(OUTPUT)
    embed_verified_fonts(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
