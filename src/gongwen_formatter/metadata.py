import os
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from .font_embedder import CT_NS, REL_NS
from .security import parse_xml_safely


CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _scrub_core(payload):
    root = parse_xml_safely(payload, "docProps/core.xml")
    for xpath in (".//dc:creator", ".//cp:lastModifiedBy"):
        for node in root.xpath(xpath, namespaces={"dc": DC_NS, "cp": CP_NS}):
            node.text = ""
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _scrub_rsids(payload, part_name):
    root = parse_xml_safely(payload, part_name)
    for element in root.iter():
        for key in list(element.attrib.keys()):
            local = etree.QName(key).localname
            if local.startswith("rsid"):
                del element.attrib[key]
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _remove_custom_relationship(payload):
    root = parse_xml_safely(payload, "_rels/.rels")
    for rel in list(root):
        if rel.get("Target", "").replace("\\", "/").endswith("docProps/custom.xml"):
            root.remove(rel)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _remove_custom_content_type(payload):
    root = parse_xml_safely(payload, "[Content_Types].xml")
    for node in list(root):
        if node.get("PartName") == "/docProps/custom.xml":
            root.remove(node)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def scrub_metadata(docx_path):
    path = Path(docx_path)
    fd, temporary = tempfile.mkstemp(prefix="privacy-", suffix=".docx", dir=str(path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(path), "r") as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                name = info.filename
                if name == "docProps/custom.xml":
                    continue
                payload = source.read(name)
                if name == "docProps/core.xml":
                    payload = _scrub_core(payload)
                elif name == "_rels/.rels":
                    payload = _remove_custom_relationship(payload)
                elif name == "[Content_Types].xml":
                    payload = _remove_custom_content_type(payload)
                elif name.startswith("word/") and name.endswith(".xml"):
                    payload = _scrub_rsids(payload, name)
                target.writestr(info, payload)
        os.replace(temporary, str(path))
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)

