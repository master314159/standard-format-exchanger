import hashlib
import posixpath
import re
import zipfile
from pathlib import Path

from lxml import etree

from .models import SecurityInspection


MAX_INPUT_BYTES = 100 * 1024 * 1024
MAX_EXPANDED_BYTES = 500 * 1024 * 1024
MAX_ENTRIES = 5000
MAX_XML_PART_BYTES = 25 * 1024 * 1024
MAX_COMPRESSION_RATIO = 200.0


class DocumentSecurityError(ValueError):
    def __init__(self, code, message):
        ValueError.__init__(self, message)
        self.code = code


def sha256_file(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def secure_xml_parser():
    return etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        huge_tree=False,
        recover=False,
        remove_blank_text=False,
    )


def parse_xml_safely(payload, part_name="XML"):
    if len(payload) > MAX_XML_PART_BYTES:
        raise DocumentSecurityError("xml_part_too_large", "%s 过大" % part_name)
    upper = payload[:4096].upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise DocumentSecurityError("unsafe_xml", "%s 包含不安全的 XML 声明" % part_name)
    try:
        return etree.fromstring(payload, parser=secure_xml_parser())
    except etree.XMLSyntaxError as exc:
        raise DocumentSecurityError("invalid_xml", "%s XML 损坏：%s" % (part_name, exc))


def _safe_member_name(name):
    normalized = name.replace("\\", "/")
    if normalized.startswith("/") or re.match(r"^[A-Za-z]:", normalized):
        return False
    collapsed = posixpath.normpath(normalized)
    if collapsed == ".." or collapsed.startswith("../"):
        return False
    return True


def _relationship_features(root):
    external = 0
    embedded = 0
    for rel in root:
        if rel.get("TargetMode") == "External":
            external += 1
        rel_type = rel.get("Type", "").rstrip("/").rsplit("/", 1)[-1].lower()
        # Match the relationship kind, not the namespace text.  Every OPC
        # relationship URI contains "...openxmlformats.org/package/...", so a
        # substring check falsely reported ordinary DOCX metadata as an
        # embedded object.
        if rel_type in ("oleobject", "package"):
            embedded += 1
    return external, embedded


def inspect_docx(path):
    path = Path(path).resolve()
    if path.suffix.lower() != ".docx":
        raise DocumentSecurityError("unsupported_extension", "只支持普通 .docx 文件")
    if not path.is_file():
        raise DocumentSecurityError("file_not_found", "文件不存在")
    size = path.stat().st_size
    if size > MAX_INPUT_BYTES:
        raise DocumentSecurityError("input_too_large", "文件超过 100 MB 上限")
    if size < 4:
        raise DocumentSecurityError("not_docx", "文件不是有效的 DOCX")

    try:
        archive = zipfile.ZipFile(str(path), "r")
    except (zipfile.BadZipFile, OSError) as exc:
        raise DocumentSecurityError("not_docx", "文件不是有效的普通 DOCX，可能已加密或损坏：%s" % exc)

    expanded = 0
    names = set()
    external = 0
    embedded = 0
    features = {"revisions": 0, "comments": 0, "external_relationships": 0, "embedded_objects": 0, "anchors": 0}
    try:
        infos = archive.infolist()
        if len(infos) > MAX_ENTRIES:
            raise DocumentSecurityError("too_many_entries", "DOCX 包内条目超过 5,000")
        for info in infos:
            if not _safe_member_name(info.filename):
                raise DocumentSecurityError("unsafe_path", "DOCX 包含不安全路径")
            names.add(info.filename)
            expanded += info.file_size
            if expanded > MAX_EXPANDED_BYTES:
                raise DocumentSecurityError("expanded_too_large", "DOCX 解压后超过 500 MB")
            if info.file_size > 10 * 1024 * 1024:
                ratio = float(info.file_size) / float(max(info.compress_size, 1))
                if ratio > MAX_COMPRESSION_RATIO:
                    raise DocumentSecurityError("compression_bomb", "DOCX 包含异常高压缩率条目")

        required = {"[Content_Types].xml", "word/document.xml"}
        if not required.issubset(names):
            raise DocumentSecurityError("not_word_docx", "压缩包缺少 DOCX 必需部件")
        if "word/vbaProject.bin" in names or any(name.lower().endswith("vbaproject.bin") for name in names):
            raise DocumentSecurityError("macro_document", "检测到宏部件，已拒绝处理")

        content_types = archive.read("[Content_Types].xml")
        ct_root = parse_xml_safely(content_types, "[Content_Types].xml")
        for node in ct_root:
            if "macroenabled" in node.get("ContentType", "").lower():
                raise DocumentSecurityError("macro_document", "检测到宏文档内容类型，已拒绝处理")

        for name in names:
            lower = name.lower()
            if lower.endswith(".xml") or lower.endswith(".rels"):
                payload = archive.read(name)
                root = parse_xml_safely(payload, name)
                if lower.endswith(".rels"):
                    ext_count, obj_count = _relationship_features(root)
                    external += ext_count
                    embedded += obj_count
                if lower.startswith("word/") and lower.endswith(".xml"):
                    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}
                    features["revisions"] += len(root.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo", namespaces=ns))
                    features["anchors"] += len(root.xpath(".//wp:anchor", namespaces=ns))

        features["comments"] = 1 if "word/comments.xml" in names else 0
        features["external_relationships"] = external
        features["embedded_objects"] = embedded + sum(1 for name in names if name.startswith("word/embeddings/"))
        return SecurityInspection(
            source_path=path,
            source_sha256=sha256_file(path),
            size_bytes=size,
            expanded_bytes=expanded,
            entry_count=len(infos),
            has_revisions=features["revisions"] > 0,
            has_comments=features["comments"] > 0,
            has_external_relationships=external > 0,
            has_embedded_objects=features["embedded_objects"] > 0,
            has_anchored_drawings=features["anchors"] > 0,
            feature_counts=features,
        )
    finally:
        archive.close()


def validate_generated_docx(path):
    inspection = inspect_docx(path)
    try:
        from docx import Document

        Document(str(path))
    except Exception as exc:
        raise DocumentSecurityError("generated_docx_invalid", "生成文件无法重新打开：%s" % exc)
    return inspection
