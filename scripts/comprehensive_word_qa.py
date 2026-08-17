"""Generate, convert, and structurally audit a broad DOCX regression matrix.

This is intentionally an end-to-end release gate rather than a unit test.  It
creates deliberately untidy Word documents, runs the real processing pipeline,
and verifies source immutability, role formatting, font embedding, tables,
page geometry, page fields, and protected OOXML features.
"""

import base64
import hashlib
import json
import os
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Cm, Inches, Mm, Pt
from lxml import etree

from gongwen_formatter.analyzer import analyze_document
from gongwen_formatter.models import ParagraphRole
from gongwen_formatter.processor import process_batch
from gongwen_formatter.profile import load_builtin_profile
from gongwen_formatter.security import inspect_docx, sha256_file


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W_NS, "rel": REL_NS}
TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+X2NDWQAAAABJRU5ErkJggg=="
)


def _wrong_paragraph_format(paragraph):
    paragraph.paragraph_format.first_line_indent = Pt(47)
    paragraph.paragraph_format.left_indent = Pt(21)
    paragraph.paragraph_format.right_indent = Pt(13)
    paragraph.paragraph_format.space_before = Pt(9)
    paragraph.paragraph_format.space_after = Pt(12)
    paragraph.paragraph_format.line_spacing = 1.5
    for run in paragraph.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")


def _add_wrong_paragraph(document, text, alignment=None):
    paragraph = document.add_paragraph(text)
    if alignment is not None:
        paragraph.alignment = alignment
    _wrong_paragraph_format(paragraph)
    return paragraph


def _set_common_source_geometry(document):
    section = document.sections[0]
    section.top_margin = Mm(13)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(16)
    section.right_margin = Mm(19)


def _make_notification(path):
    document = Document()
    _set_common_source_geometry(document)
    title = _add_wrong_paragraph(document, "关于开展综合公文格式检查工作的通知", WD_ALIGN_PARAGRAPH.LEFT)
    title.runs[0].font.size = Pt(18)
    _add_wrong_paragraph(document, "多类型文档转换与版式核验", WD_ALIGN_PARAGRAPH.LEFT)
    _add_wrong_paragraph(document, "各部门、各单位:")
    body = _add_wrong_paragraph(
        document,
        "　　根据工作安排,请认真组织测试!网址 https://example.com/a,b、邮箱 qa@example.com "
        "以及路径 C:\\Office\\标准样稿.docx 不应被破坏。",
    )
    body.runs[0].bold = True
    emphasis = body.add_run(" 这一句保留斜体和下划线。")
    emphasis.italic = True
    emphasis.underline = True
    _add_wrong_paragraph(document, "一.工作要求")
    _add_wrong_paragraph(document, "(一)总体安排")
    _add_wrong_paragraph(document, "1、明确职责")
    _add_wrong_paragraph(document, "(1)落实责任")
    _add_wrong_paragraph(
        document,
        "　　正文段落应统一为仿宋GB2312三号字、固定30磅行距和首行缩进2字符，同时保留人工强调。",
    )

    table = document.add_table(rows=4, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    rows = [
        ("序号", "检查项目", "责任部门", "完成情况"),
        ("1", "字体与字号", "综合部", "正在核验"),
        ("2", "表格居中及列宽", "技术部", "长文字应完整换行且不能超出版心"),
        ("3", "单元格无首行缩进", "测试组", "完成"),
    ]
    for row_index, values in enumerate(rows):
        for column_index, value in enumerate(values):
            cell = table.cell(row_index, column_index)
            cell.text = value
            _wrong_paragraph_format(cell.paragraphs[0])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            width = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
            width.set(qn("w:type"), "dxa")
            width.set(qn("w:w"), "3600")
    for grid_column in table._tbl.tblGrid.gridCol_lst:
        grid_column.set(qn("w:w"), "3600")
    table.rows[2].height = Pt(8)
    table.rows[2].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    _add_wrong_paragraph(document, "附件:综合检查清单")
    _add_wrong_paragraph(document, "网络学院")
    _add_wrong_paragraph(document, "2026-07-31")
    document.save(str(path))


def _make_request(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "关于更新办公网文档处理环境的请示", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "上级主管部门:")
    _add_wrong_paragraph(
        document,
        "　　为提高公文处理质量,现申请更新相关环境。编号 A-2026/0731、数值 3.1415 和 "
        "https://intranet.example/test?a=1,b=2 应保持原样。",
    )
    _add_wrong_paragraph(document, "一、申请事项")
    _add_wrong_paragraph(document, "（一）主要内容")
    for index in range(1, 11):
        paragraph = _add_wrong_paragraph(
            document,
            "　　第%d段用于测试多页正文。转换后应保持内容完整，不得出现缺字、重叠、异常加粗或分页截断。"
            "同时检查固定30磅行距与两字符首行缩进。" % index,
        )
        if index == 4:
            paragraph.runs[0].bold = True
        if index == 6:
            paragraph.runs[0].italic = True
        if index == 8:
            paragraph.runs[0].underline = True
    break_paragraph = document.add_paragraph()
    break_paragraph.add_run().add_break(WD_BREAK.PAGE)
    _add_wrong_paragraph(document, "二、有关说明")
    _add_wrong_paragraph(
        document,
        "　　请示类文档中的人工分页应予保留；普通正文仍须完成字体、字号、缩进和行距规范化。",
    )
    _add_wrong_paragraph(document, "网络学院")
    _add_wrong_paragraph(document, "2026年7月31日")
    document.save(str(path))


def _make_report(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "办公网公文整理工具阶段测试报告", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "结构识别、横向页面与目录层级", WD_ALIGN_PARAGRAPH.LEFT)
    _add_wrong_paragraph(
        document,
        "　　本报告采用十进制大纲作为错误输入，用于验证程序是否能转换为规范的四级公文标题编号。",
    )
    for text in (
        "1 主要进展",
        "1.1 结构识别",
        "1.1.1 字体处理",
        "1.1.1.1 嵌入验证",
        "2 下一步安排",
        "2.1 完善复杂文档测试",
    ):
        _add_wrong_paragraph(document, text)
        _add_wrong_paragraph(
            document,
            "　　该标题后的正文用于验证大纲级别、导航窗格、标题字体及正文缩进能够同时正确写入。",
        )

    landscape = document.add_section(WD_SECTION.NEW_PAGE)
    landscape.orientation = WD_ORIENT.LANDSCAPE
    landscape.page_width = Mm(297)
    landscape.page_height = Mm(210)
    landscape.top_margin = Mm(20)
    landscape.bottom_margin = Mm(20)
    landscape.left_margin = Mm(18)
    landscape.right_margin = Mm(18)
    _add_wrong_paragraph(document, "三、横向附表")
    table = document.add_table(rows=5, cols=6)
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for column_index, cell in enumerate(row.cells):
            cell.text = "字段%d" % (column_index + 1) if row_index == 0 else "数据%d-%d" % (row_index, column_index + 1)
            _wrong_paragraph_format(cell.paragraphs[0])
    document.save(str(path))


def _make_letter_dense_table(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "关于反馈格式检查情况的函", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "有关单位:")
    _add_wrong_paragraph(
        document,
        "　　现将批量压力测试情况反馈如下。表格应在版心内居中，表头跨页重复，所有文字完整显示。",
    )
    _add_wrong_paragraph(document, "一、测试明细")
    table = document.add_table(rows=46, cols=7)
    table.style = "Table Grid"
    headers = ("序号", "文件类型", "结构", "字体", "缩进", "表格", "处理说明")
    for column_index, value in enumerate(headers):
        table.cell(0, column_index).text = value
    for row_index in range(1, 46):
        values = (
            str(row_index),
            ("通知", "请示", "报告", "函", "纪要")[row_index % 5],
            "四级标题",
            "仿宋GB2312",
            "2字符",
            "居中",
            "第%d项包含较长说明文字，用于验证自动换行、跨页表头、行高和列宽处理。" % row_index,
        )
        for column_index, value in enumerate(values):
            table.cell(row_index, column_index).text = value
    for row in table.rows:
        row.height = Pt(8)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for cell in row.cells:
            _wrong_paragraph_format(cell.paragraphs[0])
    _add_wrong_paragraph(document, "网络学院")
    _add_wrong_paragraph(document, "2026年7月31日")
    document.save(str(path))


def _inject_revision(docx_path):
    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=str(docx_path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(docx_path), "r") as source, zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                payload = source.read(info.filename)
                if info.filename == "word/document.xml":
                    root = etree.fromstring(payload)
                    paragraphs = root.xpath(".//w:body/w:p", namespaces=NS)
                    paragraph = paragraphs[2]
                    runs = paragraph.xpath("./w:r", namespaces=NS)
                    run = runs[-1]
                    paragraph.remove(run)
                    insertion = etree.Element("{%s}ins" % W_NS)
                    insertion.set("{%s}id" % W_NS, "314")
                    insertion.set("{%s}author" % W_NS, "回归测试")
                    insertion.append(run)
                    paragraph.append(insertion)
                    payload = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                target.writestr(info, payload)
        os.replace(temp_name, str(docx_path))
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def _add_external_relationship(docx_path):
    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=str(docx_path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(docx_path), "r") as source, zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                payload = source.read(info.filename)
                if info.filename == "word/_rels/document.xml.rels":
                    root = etree.fromstring(payload)
                    relationship = etree.SubElement(root, "{%s}Relationship" % REL_NS)
                    relationship.set("Id", "rIdComprehensiveQaExternal")
                    relationship.set(
                        "Type",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                    )
                    relationship.set("Target", "https://example.com/never-opened")
                    relationship.set("TargetMode", "External")
                    payload = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                target.writestr(info, payload)
        os.replace(temp_name, str(docx_path))
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def _make_minutes_protected(path):
    image_path = path.parent / "qa-protected-image.png"
    image_path.write_bytes(TINY_PNG)
    try:
        document = Document()
        _set_common_source_geometry(document)
        _add_wrong_paragraph(document, "综合公文格式测试会议纪要", WD_ALIGN_PARAGRAPH.CENTER)
        _add_wrong_paragraph(document, "2026年7月31日，网络学院召开格式转换测试会议。")
        _add_wrong_paragraph(
            document,
            "　　会议强调,普通可见文字应继续排版；图片、复杂页脚、修订和外部链接必须完整保留。",
        )
        _add_wrong_paragraph(document, "一、会议议题")
        _add_wrong_paragraph(document, "（一）检查保护对象")
        picture_paragraph = document.add_paragraph()
        picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        picture_paragraph.add_run().add_picture(str(image_path), width=Inches(0.4))
        _add_wrong_paragraph(document, "　　图片后的普通正文仍应完成规范化处理。")
        footer = document.sections[0].footer
        footer.paragraphs[0].text = "内部测试资料"
        footer_table = footer.add_table(rows=1, cols=2, width=Inches(6))
        footer_table.cell(0, 0).text = "密级：内部"
        footer_table.cell(0, 1).text = "版本：回归测试"
        document.save(str(path))
    finally:
        image_path.unlink()
    _inject_revision(path)
    _add_external_relationship(path)


def _make_generic_markdown(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "# 办公材料功能说明")
    _add_wrong_paragraph(document, "## 1. 文件安全")
    _add_wrong_paragraph(document, "### 1.1 本地处理")
    _add_wrong_paragraph(document, "#### 1.1.1 格式转换")
    _add_wrong_paragraph(
        document,
        "　　普通材料中的Markdown标题应转换为真实大纲级别；正文应规范字体、字号、行距和缩进。",
    )
    _add_wrong_paragraph(
        document,
        "1、这是一条较长的正文事项，包含完整句号，因此不能因为数字开头就被误判成需要加粗的大纲标题。",
    )
    _add_wrong_paragraph(
        document,
        "2、这也是正文事项，继续验证较长编号段落应保持正文角色，而不是被设置为一级标题。",
    )
    layout = document.add_table(rows=1, cols=1)
    layout.cell(0, 0).text = "提示框：单单元格布局表应保持原样"
    layout.cell(0, 0).paragraphs[0].runs[0].font.name = "Courier New"
    break_paragraph = document.add_paragraph()
    break_paragraph.add_run().add_break(WD_BREAK.PAGE)
    document.save(str(path))


def _make_merged_table(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "合并单元格与附件格式测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "　　本材料用于验证普通合并单元格不会因列宽重算而损坏。")
    _add_wrong_paragraph(document, "一、合并表格")
    table = document.add_table(rows=5, cols=4)
    table.style = "Table Grid"
    merged = table.cell(0, 0).merge(table.cell(0, 3))
    merged.text = "综合检查结果"
    values = (
        ("项目", "一季度", "二季度", "说明"),
        ("转换数量", "20", "25", "全部成功"),
        ("发现问题", "2", "1", "均已修复"),
        ("结论", "通过", "通过", "继续扩大测试范围"),
    )
    for row_index, row_values in enumerate(values, start=1):
        for column_index, value in enumerate(row_values):
            table.cell(row_index, column_index).text = value
    for row in table.rows:
        for cell in row.cells:
            _wrong_paragraph_format(cell.paragraphs[0])
    _add_wrong_paragraph(document, "附件:测试记录")
    document.save(str(path))


def _force_oversized_table_settings(table, column_width_twips):
    for grid_column in table._tbl.tblGrid.gridCol_lst:
        grid_column.set(qn("w:w"), str(column_width_twips))
    floating = OxmlElement("w:tblpPr")
    floating.set(qn("w:tblpX"), "9000")
    table._tbl.tblPr.append(floating)
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_pr.append(OxmlElement("w:noWrap"))
            tc_pr.append(OxmlElement("w:tcFitText"))


def _make_ultra_wide_portrait_table(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "超宽表格自动适配测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "一、纵向页面超宽表格")
    table = document.add_table(rows=7, cols=12)
    table.style = "Table Grid"
    headers = ("序号", "单位", "项目名称", "类别", "负责人", "计划时间", "预算", "状态", "政策依据", "风险", "处置措施", "备注")
    for column_index, header in enumerate(headers):
        table.cell(0, column_index).text = header
    for row_index in range(1, 7):
        values = (
            str(row_index),
            "第%d单位" % row_index,
            "综合格式转换项目%d" % row_index,
            "专项",
            "负责人%d" % row_index,
            "2026年%d月" % row_index,
            "%d万元" % (row_index * 10),
            "进行中",
            "依据第%d项管理规定执行" % row_index,
            "存在跨软件分页差异风险",
            "逐页检查并保留问题报告",
            "所有内容必须完整显示",
        )
        for column_index, value in enumerate(values):
            table.cell(row_index, column_index).text = value
    _force_oversized_table_settings(table, 2400)
    _add_wrong_paragraph(document, "表后正文必须保持正常位置，不得被浮动表格遮挡。")
    document.save(str(path))


def _make_landscape_wide_table(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "横向页面大表格适配测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "一、横向页面")
    _add_wrong_paragraph(document, "　　本材料用于验证横向节能够按实际版心宽度完整显示大表格。")
    landscape = document.add_section(WD_SECTION.NEW_PAGE)
    landscape.orientation = WD_ORIENT.LANDSCAPE
    landscape.page_width = Mm(297)
    landscape.page_height = Mm(210)
    landscape.top_margin = Mm(18)
    landscape.bottom_margin = Mm(18)
    landscape.left_margin = Mm(18)
    landscape.right_margin = Mm(18)
    table = document.add_table(rows=11, cols=8)
    table.style = "Table Grid"
    headers = ("编号", "业务领域", "工作任务", "责任部门", "协作部门", "完成时间", "完成标准", "当前进度")
    for column_index, header in enumerate(headers):
        table.cell(0, column_index).text = header
    for row_index in range(1, 11):
        values = (
            str(row_index),
            "业务领域%d" % row_index,
            "完成第%d项综合材料整理和逐页核验工作" % row_index,
            "责任部门%d" % row_index,
            "协作部门%d" % row_index,
            "2026年%d月" % ((row_index % 9) + 1),
            "内容完整、格式正确、页面无溢出",
            "完成%d%%" % (row_index * 10),
        )
        for column_index, value in enumerate(values):
            table.cell(row_index, column_index).text = value
    _force_oversized_table_settings(table, 2600)
    document.save(str(path))


def _make_inline_links_and_revisions(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "关于开展链接与修订兼容测试工作的通知", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "各部门：")
    paragraph = document.add_paragraph()
    paragraph.add_run("　　请访问")
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(
        qn("r:id"),
        paragraph.part.relate_to(
            "https://example.com/format?a=1,b=2",
            RT.HYPERLINK,
            is_external=True,
        ),
    )
    link_run = OxmlElement("w:r")
    link_properties = OxmlElement("w:rPr")
    link_fonts = OxmlElement("w:rFonts")
    link_fonts.set(qn("w:eastAsia"), "宋体")
    link_properties.append(link_fonts)
    link_run.append(link_properties)
    link_text = OxmlElement("w:t")
    link_text.text = "办公网格式说明"
    link_run.append(link_text)
    hyperlink.append(link_run)
    paragraph._p.append(hyperlink)
    paragraph.add_run("，并核对")
    revised = paragraph.add_run("修订新增的可见文字")
    paragraph._p.remove(revised._r)
    insertion = OxmlElement("w:ins")
    insertion.set(qn("w:id"), "508")
    insertion.set(qn("w:author"), "回归测试")
    insertion.append(revised._r)
    paragraph._p.append(insertion)
    paragraph.add_run("是否保持链接和修订结构。")
    _wrong_paragraph_format(paragraph)
    _add_wrong_paragraph(document, "一、处理原则")
    _add_wrong_paragraph(document, "　　链接地址不得访问或改写，链接文字和修订新增文字仍应采用正文格式。")
    _add_wrong_paragraph(document, "网络学院")
    _add_wrong_paragraph(document, "2026年7月31日")
    document.save(str(path))


def _make_pagination_stress(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "标题与署名分页控制压力测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    for index in range(1, 18):
        _add_wrong_paragraph(
            document,
            "　　第%d段正文用于把后续标题推近页面底部，检查孤行控制、标题与下一段同页以及跨页重排。" % index,
        )
    _add_wrong_paragraph(document, "一、不得孤立的一级标题")
    _add_wrong_paragraph(document, "（一）不得孤立的二级标题")
    _add_wrong_paragraph(
        document,
        "　　标题至少应与下一段正文保持在同一页，正文段落不得只留下单独首行或末行。",
    )
    for index in range(18, 25):
        _add_wrong_paragraph(
            document,
            "　　第%d段继续测试签名与日期能否作为连续落款块排版，不出现日期单独占页。" % index,
        )
    _add_wrong_paragraph(document, "网络学院")
    _add_wrong_paragraph(document, "2026年7月31日")
    document.save(str(path))


def _make_three_section_document(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "多分节页面与页码连续性测试报告", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "　　第一节为纵向正文，后续依次切换到横向附表和纵向结论。")

    landscape = document.add_section(WD_SECTION.NEW_PAGE)
    landscape.orientation = WD_ORIENT.LANDSCAPE
    landscape.page_width = Mm(297)
    landscape.page_height = Mm(210)
    landscape.top_margin = Mm(16)
    landscape.bottom_margin = Mm(17)
    landscape.left_margin = Mm(18)
    landscape.right_margin = Mm(18)
    _add_wrong_paragraph(document, "一、横向附表")
    table = document.add_table(rows=9, cols=8)
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for column_index, cell in enumerate(row.cells):
            cell.text = (
                "字段%d" % (column_index + 1)
                if row_index == 0
                else "第%d行第%d列内容" % (row_index, column_index + 1)
            )
            _wrong_paragraph_format(cell.paragraphs[0])

    portrait = document.add_section(WD_SECTION.NEW_PAGE)
    portrait.orientation = WD_ORIENT.PORTRAIT
    portrait.page_width = Mm(210)
    portrait.page_height = Mm(297)
    portrait.top_margin = Mm(12)
    portrait.bottom_margin = Mm(12)
    portrait.left_margin = Mm(12)
    portrait.right_margin = Mm(12)
    _add_wrong_paragraph(document, "二、纵向结论")
    _add_wrong_paragraph(document, "　　第三节应恢复所选方案的纵向页面参数，页码仍位于奇偶页外侧。")
    document.save(str(path))


def _make_long_tokens_and_split_runs(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "长链接、路径与分段文字保护测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "各部门：")
    paragraph = document.add_paragraph()
    paragraph.add_run("　　请核对网址 https://intranet.example/")
    paragraph.add_run("department/project/report?id=20260731,keep=true")
    paragraph.add_run("、邮箱 qa-team@example.com、路径 C:\\Office\\2026\\标准材料.docx 和编号 A-2026/0731。")
    _wrong_paragraph_format(paragraph)
    long_token = "X" * 96
    _add_wrong_paragraph(
        document,
        "　　连续英文标识 %s 用于检查换行和页面边界，不得丢失或截断。" % long_token,
    )
    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    values = (
        ("项目", "地址", "说明"),
        ("内部系统", "https://intranet.example/very/long/path/without/spaces/2026/07/31", "链接完整"),
        ("文件", "C:\\Office\\department\\project\\very-long-file-name.docx", "路径完整"),
    )
    for row_index, row_values in enumerate(values):
        for column_index, value in enumerate(row_values):
            table.cell(row_index, column_index).text = value
            _wrong_paragraph_format(table.cell(row_index, column_index).paragraphs[0])
    document.save(str(path))


def _make_nested_and_ordinary_tables(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "复杂布局表与普通数据表隔离测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "　　复杂布局表应保持原样，但不得阻止后续普通数据表继续整理。")
    outer = document.add_table(rows=2, cols=2)
    outer.style = "Table Grid"
    outer.cell(0, 0).text = "布局区域"
    inner = outer.cell(0, 1).add_table(rows=2, cols=2)
    inner.cell(0, 0).text = "嵌套"
    inner.cell(0, 1).text = "对象"
    inner.cell(1, 0).text = "保持"
    inner.cell(1, 1).text = "原样"
    outer.cell(1, 0).text = "说明"
    outer.cell(1, 1).text = "不得重排嵌套结构"

    _add_wrong_paragraph(document, "一、后续普通数据表")
    ordinary = document.add_table(rows=4, cols=4)
    ordinary.style = "Table Grid"
    for row_index, row in enumerate(ordinary.rows):
        for column_index, cell in enumerate(row.cells):
            cell.text = (
                ("序号", "项目", "责任人", "状态")[column_index]
                if row_index == 0
                else ("%d" % row_index, "检查项目%d" % row_index, "人员%d" % row_index, "完成")[column_index]
            )
            _wrong_paragraph_format(cell.paragraphs[0])
    document.save(str(path))


def _make_missing_table_widths_and_merges(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "缺失列宽与纵向合并容错测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "　　旧版Word或WPS转换后的表格可能缺少列宽，程序应继续处理。")
    _add_wrong_paragraph(document, "一、容错表格")
    table = document.add_table(rows=7, cols=5)
    table.style = "Table Grid"
    headers = ("类别", "序号", "事项", "责任部门", "结果")
    for column_index, value in enumerate(headers):
        table.cell(0, column_index).text = value
    for row_index in range(1, 7):
        values = ("综合", str(row_index), "检查事项%d" % row_index, "部门%d" % row_index, "通过")
        for column_index, value in enumerate(values):
            table.cell(row_index, column_index).text = value
            _wrong_paragraph_format(table.cell(row_index, column_index).paragraphs[0])
    table.cell(1, 0).merge(table.cell(3, 0))
    table.cell(4, 0).merge(table.cell(6, 0))
    for grid_column in table._tbl.tblGrid.gridCol_lst:
        grid_column.attrib.pop(qn("w:w"), None)
    for cell in table._tbl.iter_tcs():
        width = cell.tcPr.find(qn("w:tcW"))
        if width is not None:
            width.set(qn("w:type"), "auto")
            width.attrib.pop(qn("w:w"), None)
    for row in table.rows:
        row.height = Pt(7)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    document.save(str(path))


def _add_large_gap_automatic_numbering(document, paragraphs, num_id=42):
    numbering = document.part.numbering_part.element
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(num_id))
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    for name, value in (("start", "1"), ("numFmt", "decimal"), ("lvlText", "%1."), ("suff", "tab")):
        element = OxmlElement("w:" + name)
        element.set(qn("w:val"), value)
        level.append(element)
    level_ppr = OxmlElement("w:pPr")
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "num")
    tab.set(qn("w:pos"), "3600")
    tabs.append(tab)
    level_ppr.append(tabs)
    indent = OxmlElement("w:ind")
    indent.set(qn("w:left"), "3600")
    indent.set(qn("w:hanging"), "360")
    level_ppr.append(indent)
    level.append(level_ppr)
    abstract.append(level)
    first_num = numbering.find(qn("w:num"))
    numbering.insert(numbering.index(first_num), abstract) if first_num is not None else numbering.append(abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(num_id))
    num.append(abstract_ref)
    numbering.append(num)
    for paragraph in paragraphs:
        num_pr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        paragraph_num_id = OxmlElement("w:numId")
        paragraph_num_id.set(qn("w:val"), str(num_id))
        num_pr.extend((ilvl, paragraph_num_id))
        paragraph._p.get_or_add_pPr().insert(0, num_pr)


def _make_numbering_spacing(path):
    document = Document()
    _set_common_source_geometry(document)
    _add_wrong_paragraph(document, "自动编号与标题间距规范化测试材料", WD_ALIGN_PARAGRAPH.CENTER)
    _add_wrong_paragraph(document, "各部门：")
    _add_wrong_paragraph(document, "　　本材料用于检查自动编号的制表位、悬挂缩进以及手工编号后的异常空白。")
    _add_wrong_paragraph(document, "一、      手工一级标题间距")
    _add_wrong_paragraph(document, "（一）\t手工二级标题间距")
    _add_wrong_paragraph(document, "1.　　手工三级标题间距")
    _add_wrong_paragraph(document, "（1）   手工四级标题间距")
    numbered = []
    for text in (
        "第一项自动编号内容应紧跟编号，不应跳到页面中部。",
        "第二项自动编号内容用于检查连续编号和统一间距。",
        "第三项自动编号内容用于检查较长文字换行时的正文对齐效果，确保编号所在首行缩进两个字符，而后续换行回到正文左边界。",
    ):
        numbered.append(_add_wrong_paragraph(document, text))
    _add_large_gap_automatic_numbering(document, numbered)
    misleading = _add_wrong_paragraph(
        document,
        "1.编制依据：需说明文件编号、文件名称以及文件来源（公司文件、外来文件或用户要求等）",
    )
    misleading.style = document.styles["Heading 3"]
    document.save(str(path))


def create_sources(source_dir):
    source_dir.mkdir(parents=True, exist_ok=True)
    creators = (
        ("01_通知_完整结构.docx", _make_notification),
        ("02_请示_多页与强调.docx", _make_request),
        ("03_报告_十进制大纲与横向节.docx", _make_report),
        ("04_函_多页密集表格.docx", _make_letter_dense_table),
        ("05_纪要_图片复杂页脚修订外链.docx", _make_minutes_protected),
        ("06_通用材料_Markdown与空分页.docx", _make_generic_markdown),
        ("07_通用材料_合并单元格.docx", _make_merged_table),
        ("08_通用材料_纵向超宽浮动不换行表格.docx", _make_ultra_wide_portrait_table),
        ("09_通用材料_横向节超宽表格.docx", _make_landscape_wide_table),
        ("10_通知_超链接与行内修订.docx", _make_inline_links_and_revisions),
        ("11_通用材料_标题落款分页控制.docx", _make_pagination_stress),
        ("12_报告_纵横纵三分节与页码.docx", _make_three_section_document),
        ("13_通用材料_长链接路径与分段运行.docx", _make_long_tokens_and_split_runs),
        ("14_通用材料_嵌套表与普通表隔离.docx", _make_nested_and_ordinary_tables),
        ("15_通用材料_缺失列宽与纵向合并.docx", _make_missing_table_widths_and_merges),
        ("16_通用材料_自动编号与标题间距.docx", _make_numbering_spacing),
    )
    paths = []
    for filename, creator in creators:
        path = source_dir / filename
        creator(path)
        paths.append(path)
    return paths


def _revision_count(path):
    with zipfile.ZipFile(str(path), "r") as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return len(root.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo", namespaces=NS))


def _external_relationship_count(path):
    count = 0
    with zipfile.ZipFile(str(path), "r") as archive:
        for name in archive.namelist():
            if not name.endswith(".rels"):
                continue
            root = etree.fromstring(archive.read(name))
            count += len(root.xpath("./rel:Relationship[@TargetMode='External']", namespaces=NS))
    return count


def _image_count(path):
    with zipfile.ZipFile(str(path), "r") as archive:
        return sum(name.startswith("word/media/") for name in archive.namelist())


def _page_break_count(document):
    return len(document._element.xpath(".//w:br[@w:type='page']"))


def _assert_character_indent(paragraph, expected_first_line):
    indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
    assert indent is not None
    expected = None if not expected_first_line else str(int(expected_first_line * 100))
    assert indent.get(qn("w:firstLineChars")) == expected, (
        paragraph.text,
        indent.get(qn("w:firstLineChars")),
        expected,
    )
    for name in ("left", "leftChars", "right", "rightChars", "hanging", "hangingChars"):
        assert indent.get(qn("w:" + name)) is None, (paragraph.text, name, indent.attrib)


def _assert_numbered_indent(paragraph, rule):
    indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
    assert indent is not None
    twips_per_character = int(round(rule.size_pt * 20))
    assert indent.get(qn("w:left")) == str(int(round(rule.left_indent_chars * twips_per_character)))
    assert indent.get(qn("w:firstLine")) == str(int(round(rule.first_line_chars * twips_per_character)))
    for name in ("firstLineChars", "leftChars", "hanging", "hangingChars"):
        assert indent.get(qn("w:" + name)) is None, (paragraph.text, name, indent.attrib)


def _audit_profiled_paragraphs(source_path, output_path, profile):
    analysis = analyze_document(source_path, inspect_docx(source_path))
    output = Document(str(output_path))
    role_map = analysis.paragraph_map()
    hard_reasons = {"图片或绘图", "文本框", "域代码"}
    expected_prefix = {
        ParagraphRole.HEADING_1: ("一、", "二、", "三、"),
        ParagraphRole.HEADING_2: ("（一）", "（二）", "（三）"),
        ParagraphRole.HEADING_3: ("1.", "2.", "3."),
        ParagraphRole.HEADING_4: ("（1）", "（2）", "（3）"),
    }
    expected_outline = {
        ParagraphRole.HEADING_1: "0",
        ParagraphRole.HEADING_2: "1",
        ParagraphRole.HEADING_3: "2",
        ParagraphRole.HEADING_4: "3",
    }
    checked = 0
    for index, item in role_map.items():
        if index >= len(output.paragraphs) or not item.text.strip():
            continue
        if any(reason in hard_reasons for reason in item.reasons):
            continue
        if item.confidence < 0.65 or (item.confidence < 0.85 and item.role != ParagraphRole.BODY):
            continue
        paragraph = output.paragraphs[index]
        rule = profile.style_for(item.role)
        assert rule is not None
        if paragraph._p.get_or_add_pPr().find(qn("w:numPr")) is not None:
            _assert_numbered_indent(paragraph, rule)
        else:
            _assert_character_indent(paragraph, rule.first_line_chars)
        spacing = paragraph._p.get_or_add_pPr().find(qn("w:spacing"))
        assert spacing is not None
        assert spacing.get(qn("w:lineRule")) == "exact"
        assert spacing.get(qn("w:line")) == str(int(rule.line_spacing_pt * 20))
        outline = paragraph._p.get_or_add_pPr().find(qn("w:outlineLvl"))
        if item.role in expected_outline:
            assert outline is not None and outline.get(qn("w:val")) == expected_outline[item.role]
            assert paragraph.text.startswith(expected_prefix[item.role]), (item.role, paragraph.text)
        else:
            assert outline is not None and outline.get(qn("w:val")) == "9"
        checked += 1
    assert checked >= 3
    return analysis, output, checked


def _table_usable_widths(document):
    section_widths = []
    for section in document.sections:
        section_widths.append(
            int(
                section.page_width.twips
                - section.left_margin.twips
                - section.right_margin.twips
                - (section.gutter.twips if section.gutter is not None else 0)
            )
        )
    widths = {}
    section_index = 0
    for child in document._element.body.iterchildren():
        if child.tag == qn("w:tbl"):
            widths[child] = section_widths[min(section_index, len(section_widths) - 1)]
        if child.tag == qn("w:p") and child.xpath("./w:pPr/w:sectPr"):
            section_index += 1
    return widths


def _audit_tables(document, single_cell_must_remain=False):
    formatted = 0
    preserved = 0
    usable_widths = _table_usable_widths(document)
    for table in document.tables:
        if len(table.rows) == 1 and len(table.columns) == 1 and single_cell_must_remain:
            preserved += 1
            assert table.cell(0, 0).paragraphs[0].runs[0].font.name == "Courier New"
            continue
        if table._element.xpath(
            ".//w:tbl | .//w:drawing | .//w:pict | .//w:txbxContent | "
            ".//w:fldChar | .//w:instrText | .//w:object | .//w:oleObject | .//w:sdt | "
            ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | "
            ".//w:commentRangeStart | .//w:commentReference"
        ):
            preserved += 1
            continue
        properties = table._tbl.tblPr
        assert properties.find(qn("w:jc")).get(qn("w:val")) == "center"
        assert properties.find(qn("w:tblInd")).get(qn("w:w")) == "0"
        assert properties.find(qn("w:tblLayout")).get(qn("w:type")) == "fixed"
        width = int(properties.find(qn("w:tblW")).get(qn("w:w")))
        grid = [int(item.get(qn("w:w"))) for item in table._tbl.tblGrid.gridCol_lst]
        assert width <= usable_widths[table._tbl]
        assert sum(grid) == width
        assert table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is not None
        seen = set()
        for row in table.rows:
            assert row._tr.get_or_add_trPr().find(qn("w:cantSplit")) is not None
            height = row._tr.get_or_add_trPr().find(qn("w:trHeight"))
            if height is not None:
                assert height.get(qn("w:hRule")) != "exact"
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                assert cell.vertical_alignment == WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for paragraph in cell.paragraphs:
                    _assert_character_indent(paragraph, 0)
        formatted += 1
    return formatted, preserved


def audit_results(sources, results, profile):
    assert len(sources) == len(results)
    report = {"profile": profile.profile_id, "documents": []}
    by_name = {result.source_path.name: result for result in results}
    for source in sources:
        result = by_name[source.name]
        assert result.success, (source.name, result.error_message)
        assert sha256_file(source) == result.source_sha256
        assert result.output_path.is_file()
        assert result.report_path.is_file()
        inspect_docx(result.output_path)
        analysis, output, paragraph_checks = _audit_profiled_paragraphs(source, result.output_path, profile)
        tables_formatted, tables_preserved = _audit_tables(
            output,
            single_cell_must_remain=source.name.startswith("06_"),
        )

        if source.name.startswith("01_"):
            texts = [paragraph.text for paragraph in output.paragraphs]
            assert "一、工作要求" in texts
            assert "（一）总体安排" in texts
            assert "1.明确职责" in texts
            assert "（1）落实责任" in texts
            body = output.paragraphs[3]
            assert body.runs[0].bold is True
            assert any(run.italic and run.underline for run in body.runs)
            assert "https://example.com/a,b" in body.text
            assert "qa@example.com" in body.text
            assert "C:\\Office\\标准样稿.docx" in body.text
            assert tables_formatted == 1
        elif source.name.startswith("02_"):
            source_document = Document(str(source))
            assert _page_break_count(output) == _page_break_count(source_document) == 1
            assert output.paragraphs[8].runs[0].bold is True
            assert output.paragraphs[10].runs[0].italic is True
            assert output.paragraphs[12].runs[0].underline is True
        elif source.name.startswith("03_"):
            texts = [paragraph.text for paragraph in output.paragraphs]
            for expected in (
                "一、主要进展",
                "（一）结构识别",
                "1.字体处理",
                "（1）嵌入验证",
                "二、下一步安排",
                "（一）完善复杂文档测试",
            ):
                assert expected in texts
            assert len(output.sections) == 2
            assert output.sections[1].orientation == WD_ORIENT.LANDSCAPE
            assert tables_formatted == 1
        elif source.name.startswith("04_"):
            assert tables_formatted == 1
            assert len(output.tables[0].rows) == 46
            assert output.tables[0].cell(45, 6).text.startswith("第45项")
            assert any(item.code == "table_dense_font_reduced" for item in result.findings)
        elif source.name.startswith("05_"):
            assert _image_count(result.output_path) == _image_count(source) == 1
            assert _revision_count(result.output_path) == _revision_count(source) == 1
            assert _external_relationship_count(result.output_path) == _external_relationship_count(source) == 1
            assert output.sections[0].footer.tables[0].cell(0, 0).text == "密级：内部"
            assert any(item.code == "complex_footer_preserved" for item in result.findings)
            assert any(item.code == "revisions_preserved" for item in result.findings)
            assert any(item.code == "external_links_preserved" for item in result.findings)
        elif source.name.startswith("06_"):
            texts = [paragraph.text for paragraph in output.paragraphs if paragraph.text]
            assert texts[:4] == [
                "办公材料功能说明",
                "一、文件安全",
                "（一）本地处理",
                "1.格式转换",
            ]
            assert "较长的正文事项" in texts[5]
            assert output.paragraphs[5]._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")) == "9"
            assert _page_break_count(output) == 0
            assert tables_preserved == 1
            assert any(item.code == "empty_page_breaks_removed" for item in result.findings)
        elif source.name.startswith("07_"):
            assert tables_formatted == 1
            assert output.tables[0].cell(0, 0).text == "综合检查结果"
            assert output.tables[0].cell(0, 0)._tc is output.tables[0].cell(0, 3)._tc
        elif source.name.startswith("08_"):
            assert tables_formatted == 1
            table = output.tables[0]
            assert len(table.columns) == 12
            assert table._tbl.tblPr.find(qn("w:tblpPr")) is None
            assert not table._element.xpath(".//w:noWrap | .//w:tcFitText")
            assert table.cell(1, 1).paragraphs[0].runs[0].font.size.pt == 8.0
            assert "所有内容必须完整显示" in table.cell(6, 11).text
            assert any(item.code == "table_width_fitted" for item in result.findings)
            assert any(item.code == "table_ultra_wide_compacted" for item in result.findings)
        elif source.name.startswith("09_"):
            assert tables_formatted == 1
            assert len(output.sections) == 2
            assert output.sections[1].orientation == WD_ORIENT.LANDSCAPE
            table = output.tables[0]
            table_width = int(table._tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
            portrait_usable = int(
                output.sections[0].page_width.twips
                - output.sections[0].left_margin.twips
                - output.sections[0].right_margin.twips
            )
            assert table_width > portrait_usable
            assert not table._element.xpath(".//w:noWrap | .//w:tcFitText")
            assert any(item.code == "table_width_fitted" for item in result.findings)
        elif source.name.startswith("10_"):
            assert _revision_count(result.output_path) == _revision_count(source) == 1
            assert _external_relationship_count(result.output_path) == _external_relationship_count(source) == 1
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            hyperlink_fonts = root.xpath(".//w:hyperlink/w:r/w:rPr/w:rFonts/@w:eastAsia", namespaces=NS)
            insertion_fonts = root.xpath(".//w:ins/w:r/w:rPr/w:rFonts/@w:eastAsia", namespaces=NS)
            assert hyperlink_fonts == ["仿宋_GB2312"]
            assert insertion_fonts == ["仿宋_GB2312"]
            visible_text = "".join(
                root.xpath(
                    ".//w:body/w:p[3]//w:t[not(ancestor::w:del) and not(ancestor::w:moveFrom)]/text()",
                    namespaces=NS,
                )
            )
            assert "办公网格式说明" in visible_text
            assert "修订新增的可见文字" in visible_text
        elif source.name.startswith("11_"):
            for index in (0, 18, 19, 28):
                ppr = output.paragraphs[index]._p.get_or_add_pPr()
                assert ppr.find(qn("w:keepNext")) is not None
                assert ppr.find(qn("w:keepLines")) is not None
                assert ppr.find(qn("w:widowControl")) is not None
            assert output.paragraphs[1]._p.get_or_add_pPr().find(qn("w:widowControl")) is not None
            date_keep_next = output.paragraphs[29]._p.get_or_add_pPr().find(qn("w:keepNext"))
            assert date_keep_next is None or date_keep_next.get(qn("w:val")) in ("0", "false")
            assert output.paragraphs[29]._p.get_or_add_pPr().find(qn("w:keepLines")) is not None
        elif source.name.startswith("12_"):
            assert len(output.sections) == 3
            assert output.sections[0].orientation != WD_ORIENT.LANDSCAPE
            assert output.sections[1].orientation == WD_ORIENT.LANDSCAPE
            assert output.sections[2].orientation != WD_ORIENT.LANDSCAPE
            assert abs(output.sections[2].top_margin.mm - profile.page.margin_top_mm) < 0.2
            assert abs(output.sections[2].bottom_margin.mm - profile.page.margin_bottom_mm) < 0.2
            assert abs(output.sections[2].left_margin.mm - profile.page.margin_left_mm) < 0.2
            assert abs(output.sections[2].right_margin.mm - profile.page.margin_right_mm) < 0.2
            assert tables_formatted == 1
        elif source.name.startswith("13_"):
            text = "\n".join(paragraph.text for paragraph in output.paragraphs)
            assert "https://intranet.example/department/project/report?id=20260731,keep=true" in text
            assert "qa-team@example.com" in text
            assert "C:\\Office\\2026\\标准材料.docx" in text
            assert "X" * 96 in text
            assert output.paragraphs[2].alignment == WD_ALIGN_PARAGRAPH.LEFT
            assert output.paragraphs[3].alignment == WD_ALIGN_PARAGRAPH.LEFT
            assert tables_formatted == 1
            assert "https://intranet.example/very/long/path/without/spaces/2026/07/31" in output.tables[0].cell(1, 1).text
            assert any(item.code == "technical_token_left_aligned" for item in result.findings)
        elif source.name.startswith("14_"):
            assert tables_formatted == 1
            assert tables_preserved == 1
            assert output.tables[0].cell(0, 1).tables[0].cell(1, 1).text == "原样"
            assert output.tables[1].cell(3, 3).text == "完成"
            assert any(item.code == "table_complex_preserved" for item in result.findings)
            assert any(item.code == "table_formatted" for item in result.findings)
        elif source.name.startswith("15_"):
            assert tables_formatted == 1
            table = output.tables[0]
            assert all(int(column.get(qn("w:w"))) > 0 for column in table._tbl.tblGrid.gridCol_lst)
            assert len(table._element.xpath(".//w:vMerge")) >= 2
            assert not table._element.xpath(".//w:trHeight[@w:hRule='exact']")
        elif source.name.startswith("16_"):
            texts = [paragraph.text for paragraph in output.paragraphs]
            for expected in (
                "一、手工一级标题间距",
                "（一）手工二级标题间距",
                "1.手工三级标题间距",
                "（1）手工四级标题间距",
            ):
                assert expected in texts
            with zipfile.ZipFile(str(result.output_path), "r") as archive:
                numbering = etree.fromstring(archive.read("word/numbering.xml"))
            num = numbering.xpath("./w:num[@w:numId='42']", namespaces=NS)[0]
            normalized_abstract_id = num.xpath("./w:abstractNumId/@w:val", namespaces=NS)[0]
            assert normalized_abstract_id != "42"
            normalized = numbering.xpath(
                "./w:abstractNum[@w:abstractNumId=$value]",
                namespaces=NS,
                value=normalized_abstract_id,
            )[0]
            assert normalized.xpath("./w:lvl/w:suff/@w:val", namespaces=NS) == ["space"]
            assert not normalized.xpath("./w:lvl/w:pPr/w:tabs", namespaces=NS)
            assert not normalized.xpath("./w:lvl/w:pPr/w:ind/@w:left | ./w:lvl/w:pPr/w:ind/@w:hanging", namespaces=NS)
            for paragraph in output.paragraphs[7:10]:
                indent = paragraph._p.pPr.find(qn("w:ind"))
                assert indent.get(qn("w:left")) == "0"
                assert indent.get(qn("w:firstLine")) == "640"
                assert qn("w:firstLineChars") not in indent.attrib
            downgraded = output.paragraphs[10]
            assert downgraded._p.pPr.find(qn("w:outlineLvl")).get(qn("w:val")) == "9"
            assert downgraded.style.style_id == "GWFBody"
            assert any(item.code == "automatic_number_spacing_normalized" for item in result.findings)
            assert any(item.code == "automatic_number_word_indent_applied" for item in result.findings)
            assert any(item.code == "implausible_existing_outline_downgraded" for item in result.findings)

        with zipfile.ZipFile(str(result.output_path), "r") as archive:
            font_table = archive.read("word/fontTable.xml").decode("utf-8")
            assert "仿宋_GB2312" in font_table
            assert "FZFangSong-Z02" not in font_table
            footer_names = [
                name for name in archive.namelist()
                if name.startswith("word/footer") and name.endswith(".xml")
            ]
            assert footer_names
            if not source.name.startswith("05_"):
                assert any(b"PAGE" in archive.read(name) for name in footer_names)

        report["documents"].append(
            {
                "source": str(source.resolve()),
                "source_sha256": result.source_sha256,
                "document_type": result.document_type.value,
                "confidence": result.document_type_confidence,
                "output": str(result.output_path.resolve()),
                "output_sha256": sha256_file(result.output_path),
                "report": str(result.report_path.resolve()),
                "changes": result.changed_count,
                "warnings": result.warning_count,
                "paragraph_checks": paragraph_checks,
                "formatted_tables": tables_formatted,
                "preserved_tables": tables_preserved,
                "pages_rendered": 0,
            }
        )
    return report


def main():
    root = Path("qa/comprehensive-v1.6.11")
    source_dir = root / "sources"
    sources = create_sources(source_dir)
    source_hashes = {path: sha256_file(path) for path in sources}
    profile = load_builtin_profile()
    # Use a dedicated final-gate directory so repeated development runs never
    # cause the renderer to pick an older collision-suffixed output.
    stamp = "comprehensive-final-v1611"
    results = process_batch(sources, profile, stamp=stamp)
    for source, before_hash in source_hashes.items():
        assert sha256_file(source) == before_hash
    report = audit_results(sources, results, profile)
    report_path = root / "comprehensive-structural-results.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("PROFILE", profile.profile_id)
    print("DOCUMENTS", len(report["documents"]))
    print("SUCCEEDED", sum(1 for item in report["documents"] if item["output"]))
    print("STRUCTURAL_QA", "PASS")
    print("RESULTS", report_path.resolve())
    for item in report["documents"]:
        print(
            "%s | %s | changes=%d warnings=%d tables=%d"
            % (
                Path(item["source"]).name,
                item["document_type"],
                item["changes"],
                item["warnings"],
                item["formatted_tables"],
            )
        )


if __name__ == "__main__":
    main()
