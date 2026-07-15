import base64
import os
import sys
import tempfile
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt


TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+X2NDWQAAAABJRU5ErkJggg=="
)


def add_common_content(doc, doc_type, repeat=0):
    title = doc.add_paragraph("关于开展离线公文格式整理测试工作的%s" % doc_type)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.name = "Calibri"
    title.runs[0].font.size = Pt(18)
    doc.add_paragraph("各部门:")
    doc.add_paragraph("为检验程序在旧电脑环境下的运行效果,现开展格式整理测试!详细说明见 https://example.com/a,b 。")
    doc.add_paragraph("一.总体要求")
    doc.add_paragraph("(一)坚持安全原则")
    doc.add_paragraph("1、保护原始文件")
    doc.add_paragraph("(1)不得覆盖原件")
    for index in range(repeat):
        paragraph = doc.add_paragraph("这是第%d段测试正文,用于检查固定行距、首行缩进、分页和奇偶页页码!" % (index + 1))
        if index % 11 == 0:
            paragraph.runs[0].bold = True
    doc.add_paragraph("附件:离线测试清单")
    doc.add_paragraph("示例单位办公室")
    doc.add_paragraph("2026-07-14")


def create_long_notice(path):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(20)
    section.right_margin = Mm(20)
    add_common_content(doc, "通知", repeat=56)
    table = doc.add_table(rows=3, cols=3)
    values = (("序号", "检查项目", "说明"), ("1", "原件", "必须保持不变"), ("2", "报告", "只显示短文本定位"))
    for row, values_row in zip(table.rows, values):
        for cell, value in zip(row.cells, values_row):
            cell.text = value
    doc.save(str(path))


def create_protected(path):
    doc = Document()
    add_common_content(doc, "报告", repeat=8)
    image_path = path.parent / "qa-image.png"
    image_path.write_bytes(TINY_PNG)
    doc.add_picture(str(image_path), width=Mm(18))
    image_path.unlink()
    doc.sections[0].footer.paragraphs[0].text = "内部资料  保持现有页脚"
    doc.save(str(path))


def inject_revision(path):
    fd, temporary = tempfile.mkstemp(suffix=".docx", dir=str(path.parent))
    os.close(fd)
    try:
        from lxml import etree

        with zipfile.ZipFile(str(path), "r") as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                payload = source.read(info.filename)
                if info.filename == "word/document.xml":
                    root = etree.fromstring(payload)
                    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                    paragraph = root.xpath(".//w:body/w:p", namespaces=ns)[2]
                    run = paragraph.xpath("./w:r", namespaces=ns)[0]
                    paragraph.remove(run)
                    insertion = etree.Element("{%s}ins" % ns["w"])
                    insertion.set("{%s}id" % ns["w"], "501")
                    insertion.set("{%s}author" % ns["w"], "审阅测试")
                    insertion.append(run)
                    paragraph.append(insertion)
                    payload = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                target.writestr(info, payload)
        os.replace(temporary, str(path))
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def main():
    output = ROOT / "qa" / "input"
    output.mkdir(parents=True, exist_ok=True)
    create_long_notice(output / "通知_多页混乱格式.docx")
    create_protected(output / "报告_复杂页脚和图片.docx")
    revision = output / "请示_带修订.docx"
    doc = Document()
    add_common_content(doc, "请示", repeat=12)
    doc.save(str(revision))
    inject_revision(revision)
    print(output)


if __name__ == "__main__":
    main()
