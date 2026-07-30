import hashlib
import uuid
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W_NS, "r": R_NS, "rel": REL_NS}


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main():
    root = Path("qa/v1.6.6-font-table-regression")
    source = root / "network-college-font-table-source.docx"
    output = (
        root
        / "公文格式整理结果"
        / "v166-final5"
        / "network-college-font-table-source_已规范.docx"
    )
    font_source = Path(".build/licensed-fonts/template-fonts/fangsong_gb2312.ttf")
    document = Document(str(output))

    expected_table_text = [
        ["序号", "检查项目", "预期规则", "结果说明"],
        ["1", "字体", "仿宋GB2312", "正文和表体使用目标字体，不再使用GBK字体"],
        ["2", "表格位置", "版心内水平居中", "根据内容调整列宽，长文字自动换行并完整显示"],
        ["3", "表内缩进", "全部为零", "任何单元格都不能套用正文首行缩进2字符"],
    ]
    table = document.tables[0]
    assert [[cell.text for cell in row.cells] for row in table.rows] == expected_table_text
    table_properties = table._tbl.tblPr
    width = int(table_properties.find(qn("w:tblW")).get(qn("w:w")))
    grid_widths = [
        int(column.get(qn("w:w")))
        for column in table._tbl.tblGrid.gridCol_lst
    ]
    assert table_properties.find(qn("w:jc")).get(qn("w:val")) == "center"
    assert table_properties.find(qn("w:tblInd")).get(qn("w:w")) == "0"
    assert table_properties.find(qn("w:tblLayout")).get(qn("w:type")) == "fixed"
    assert width <= 9072
    assert sum(grid_widths) == width
    assert table.rows[2]._tr.trPr.find(qn("w:trHeight")).get(qn("w:hRule")) == "atLeast"
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
                assert indent is not None
                for name in (
                    "firstLine",
                    "firstLineChars",
                    "hanging",
                    "hangingChars",
                    "left",
                    "leftChars",
                    "right",
                    "rightChars",
                ):
                    assert indent.get(qn("w:" + name)) is None

    body_paragraphs = [document.paragraphs[index] for index in (2, 7)]
    for paragraph in body_paragraphs:
        indent = paragraph._p.get_or_add_pPr().find(qn("w:ind"))
        assert indent.get(qn("w:firstLineChars")) == "200"
        for run in paragraph.runs:
            if run.text:
                assert run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) == "仿宋_GB2312"
                assert run.bold is False

    subtitle = document.paragraphs[1]
    assert subtitle.alignment == 1
    subtitle_indent = subtitle._p.get_or_add_pPr().find(qn("w:ind"))
    assert subtitle_indent.get(qn("w:firstLineChars")) is None
    for run in subtitle.runs:
        if run.text:
            assert run._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) == "方正楷体_GB2312"
            assert run.font.size.pt == 16
            assert run.bold is False

    expected_levels = ["0", "1", "2", "3"]
    for paragraph, level in zip(document.paragraphs[3:7], expected_levels):
        outline = paragraph._p.get_or_add_pPr().find(qn("w:outlineLvl"))
        assert outline.get(qn("w:val")) == level

    with zipfile.ZipFile(str(output), "r") as archive:
        font_table = etree.fromstring(archive.read("word/fontTable.xml"))
        relationships = etree.fromstring(archive.read("word/_rels/fontTable.xml.rels"))
        names = set(font_table.xpath("./w:font/@w:name", namespaces=NS))
        assert "仿宋_GB2312" in names
        assert "FangSong_GB2312" in names
        assert "FZFangSong-Z02" not in names
        font_node = font_table.xpath("./w:font[@w:name='仿宋_GB2312']", namespaces=NS)[0]
        embed = font_node.find(etree.QName(W_NS, "embedRegular"))
        assert embed.get(etree.QName(W_NS, "subsetted")) is None
        relationship_id = embed.get(etree.QName(R_NS, "id"))
        relationship = relationships.xpath(
            "./rel:Relationship[@Id=$relationship_id]",
            namespaces=NS,
            relationship_id=relationship_id,
        )[0]
        payload = bytearray(archive.read("word/" + relationship.get("Target")))
        key = uuid.UUID(embed.get(etree.QName(W_NS, "fontKey")).strip("{}")).bytes[::-1]
        for index in range(min(32, len(payload))):
            payload[index] ^= key[index % 16]
        assert bytes(payload) == font_source.read_bytes()

    print("SOURCE_SHA256", sha256(source))
    print("OUTPUT_SHA256", sha256(output))
    print("BODY_FONT", "仿宋_GB2312")
    print("BODY_INTERNAL_FONT", "FangSong_GB2312")
    print("TABLE_WIDTH_TWIPS", width)
    print("TABLE_WIDTH_CM", round(width / 567.0, 2))
    print("TABLE_GRID", grid_widths)
    print("STRUCTURAL_QA", "PASS")


if __name__ == "__main__":
    main()
