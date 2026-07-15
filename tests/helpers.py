import base64
import os
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+X2NDWQAAAABJRU5ErkJggg=="
)


def make_sample_docx(path, doc_type="通知", with_table=True, with_picture=False, with_footer=False):
    path = Path(path)
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(20)
    section.right_margin = Mm(20)

    title = doc.add_paragraph("关于开展公文格式测试工作的%s" % doc_type)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.size = Pt(18)
    doc.add_paragraph("各部门:")
    doc.add_paragraph("根据工作安排,请认真落实!网址 https://example.com/a,b 不应修改。")
    doc.add_paragraph("一.工作目标")
    doc.add_paragraph("(一)统一认识")
    doc.add_paragraph("1、完成测试")
    doc.add_paragraph("(1)检查结果")
    doc.add_paragraph("附件:测试清单")
    doc.add_paragraph("示例单位")
    doc.add_paragraph("2026-07-14")
    if with_table:
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "项目"
        table.cell(0, 1).text = "内容"
        table.cell(1, 0).text = "一"
        table.cell(1, 1).text = "表格保持原样"
    if with_picture:
        image_path = path.parent / "tiny.png"
        image_path.write_bytes(TINY_PNG)
        doc.add_picture(str(image_path))
        image_path.unlink()
    if with_footer:
        section.footer.paragraphs[0].text = "内部资料"
    doc.core_properties.author = "测试作者"
    doc.core_properties.last_modified_by = "最后修改者"
    doc.save(str(path))
    return path


def inject_revision(docx_path):
    docx_path = Path(docx_path)
    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=str(docx_path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(docx_path), "r") as source, zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename == "word/document.xml":
                    from lxml import etree

                    root = etree.fromstring(data)
                    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                    paragraphs = root.xpath(".//w:body/w:p", namespaces=ns)
                    if len(paragraphs) >= 3:
                        paragraph = paragraphs[2]
                        runs = paragraph.xpath("./w:r", namespaces=ns)
                        if runs:
                            run = runs[-1]
                            paragraph.remove(run)
                            insertion = etree.Element("{%s}ins" % ns["w"])
                            insertion.set("{%s}id" % ns["w"], "77")
                            insertion.set("{%s}author" % ns["w"], "审阅人")
                            insertion.append(run)
                            paragraph.append(insertion)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                target.writestr(info, data)
        os.replace(temp_name, str(docx_path))
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)
    return docx_path


def add_external_relationship(docx_path):
    docx_path = Path(docx_path)
    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=str(docx_path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(docx_path), "r") as source, zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename == "word/_rels/document.xml.rels":
                    from lxml import etree

                    root = etree.fromstring(data)
                    ns = "http://schemas.openxmlformats.org/package/2006/relationships"
                    rel = etree.SubElement(root, "{%s}Relationship" % ns)
                    rel.set("Id", "rIdExternalTest")
                    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink")
                    rel.set("Target", "https://example.com")
                    rel.set("TargetMode", "External")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                target.writestr(info, data)
        os.replace(temp_name, str(docx_path))
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)
    return docx_path


def revision_count(docx_path):
    from lxml import etree

    with zipfile.ZipFile(str(docx_path), "r") as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    return len(root.xpath(".//w:ins | .//w:del", namespaces=ns))

