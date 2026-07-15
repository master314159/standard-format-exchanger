import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .models import (
    DocumentAnalysis,
    DocumentType,
    Finding,
    ParagraphAnalysis,
    ParagraphRole,
    Severity,
)


H1_RE = re.compile(r"^[一二三四五六七八九十百]+[、．.]\s*")
H2_RE = re.compile(r"^[（(][一二三四五六七八九十百]+[）)]\s*")
H3_RE = re.compile(r"^\d{1,3}[.．、]\s*")
H4_RE = re.compile(r"^[（(]\d{1,3}[）)]\s*")
SECTION_H1_RE = re.compile(r"^第[一二三四五六七八九十百零〇0-9]+(?:章|部分|篇)\s*")
SECTION_H2_RE = re.compile(r"^第[一二三四五六七八九十百零〇0-9]+节\s*")
COMMON_H1_RE = re.compile(r"^(?:前言|引言|概述|概况|结语|结论|资料来源|参考资料|附录)$")
ATTACHMENT_RE = re.compile(r"^附件(?:\s*\d+)?\s*[：:]?")
DATE_RE = re.compile(
    r"^(?:\d{4}\s*(?:年|[./-])\s*\d{1,2}\s*(?:月|[./-])\s*\d{1,2}\s*日?|[〇○零一二三四五六七八九十]{4}年[〇○零一二三四五六七八九十]{1,3}月[〇○零一二三四五六七八九十]{1,3}日)\s*$"
)

TYPE_KEYWORDS = (
    (DocumentType.MINUTES, ("会议纪要", "纪要")),
    (DocumentType.NOTICE, ("通知",)),
    (DocumentType.REQUEST, ("请示",)),
    (DocumentType.REPORT, ("报告",)),
    (DocumentType.LETTER, ("复函", "函")),
)


def short_excerpt(text, limit=36):
    compact = re.sub(r"\s+", " ", text).strip()
    if len(compact) <= limit:
        return compact
    return compact[:limit] + "…"


def _paragraph_has(paragraph, xpath):
    return bool(paragraph._p.xpath(xpath))


def paragraph_protection(paragraph):
    reasons = []
    checks = (
        (".//w:drawing | .//w:pict", "图片或绘图"),
        (".//w:txbxContent", "文本框"),
        (".//w:fldChar | .//w:instrText", "域代码"),
        (".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference", "批注锚点"),
        (".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo", "修订区域"),
    )
    for xpath, label in checks:
        if _paragraph_has(paragraph, xpath):
            reasons.append(label)
    return reasons


def _visible_paragraphs(document):
    return [(index, paragraph) for index, paragraph in enumerate(document.paragraphs) if paragraph.text.strip()]


def detect_document_type(document):
    visible = _visible_paragraphs(document)
    candidate = " ".join(paragraph.text.strip() for _, paragraph in visible[:3])
    for doc_type, keywords in TYPE_KEYWORDS:
        for keyword in keywords:
            if keyword in candidate:
                return doc_type, 0.96
    return DocumentType.GENERIC, 0.55


def _title_score(paragraph, visible_rank, document_type):
    text = paragraph.text.strip()
    score = 0.0
    if visible_rank == 0:
        score += 0.48
    elif visible_rank <= 2:
        score += 0.28
    if 4 <= len(text) <= 80:
        score += 0.12
    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        score += 0.2
    max_size = max((run.font.size.pt for run in paragraph.runs if run.font.size), default=0)
    if max_size >= 18:
        score += 0.12
    # A two-line centered title is common in official documents. The second
    # line should not be left at its source formatting merely because the
    # document type is generic.
    if visible_rank == 1 and paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER and max_size >= 18:
        score += 0.16
    if document_type != DocumentType.GENERIC and document_type.value in text:
        score += 0.28
    return min(score, 0.99)


def _looks_like_recipient(text, visible_rank):
    if visible_rank > 6 or len(text) > 80:
        return False
    if not text.endswith(("：", ":")):
        return False
    markers = ("各", "单位", "部门", "机关", "委员会", "政府", "局", "处", "室", "公司", "同志")
    return any(marker in text for marker in markers) or visible_rank <= 3


def _looks_like_heading_text(text, max_length):
    """Reject numbered body/list paragraphs that only resemble headings.

    Word 2003 and older WPS versions make a mistaken heading especially
    conspicuous because level-three/four headings are bold.  Official-document
    headings are normally short and do not contain sentence-ending punctuation.
    Existing Word/WPS outline styles remain authoritative and are handled
    separately.
    """

    compact = re.sub(r"\s+", "", text)
    if not compact or len(compact) > max_length:
        return False
    return not re.search(r"[。！？；;]", compact)


def _existing_outline_role(paragraph):
    values = paragraph._p.xpath("./w:pPr/w:outlineLvl/@w:val")
    if not values and paragraph.style is not None:
        values = paragraph.style._element.xpath("./w:pPr/w:outlineLvl/@w:val")
    if values:
        try:
            level = int(values[0])
        except (TypeError, ValueError):
            level = 9
        if 0 <= level <= 3:
            return (
                ParagraphRole.HEADING_1,
                ParagraphRole.HEADING_2,
                ParagraphRole.HEADING_3,
                ParagraphRole.HEADING_4,
            )[level]
    if paragraph.style is not None:
        style_label = "%s %s" % (paragraph.style.style_id or "", paragraph.style.name or "")
        match = re.search(r"(?:heading|标题|標題)\s*([1-4])", style_label, re.IGNORECASE)
        if match:
            return (
                ParagraphRole.HEADING_1,
                ParagraphRole.HEADING_2,
                ParagraphRole.HEADING_3,
                ParagraphRole.HEADING_4,
            )[int(match.group(1)) - 1]
    return None


def analyze_document(path, inspection=None):
    path = Path(path).resolve()
    document = Document(str(path))
    doc_type, type_confidence = detect_document_type(document)
    visible_indices = [index for index, paragraph in enumerate(document.paragraphs) if paragraph.text.strip()]
    visible_rank = {index: rank for rank, index in enumerate(visible_indices)}
    last_nonempty = visible_indices[-1] if visible_indices else -1
    result = DocumentAnalysis(path, doc_type, type_confidence)

    date_indices = set()
    for index, paragraph in enumerate(document.paragraphs):
        if DATE_RE.match(paragraph.text.strip()) and index >= max(0, last_nonempty - 6):
            date_indices.add(index)

    for index, paragraph in enumerate(document.paragraphs):
        text = paragraph.text.strip()
        if not text:
            result.paragraphs.append(ParagraphAnalysis(index, ParagraphRole.OTHER, 0.99, text))
            continue
        rank = visible_rank.get(index, 999)
        reasons = paragraph_protection(paragraph)
        protected = bool(reasons)
        role = ParagraphRole.BODY
        confidence = 0.84
        existing_outline_role = _existing_outline_role(paragraph)

        if index in date_indices:
            role, confidence = ParagraphRole.DATE, 0.96
        elif index + 1 in date_indices and index >= max(0, last_nonempty - 7) and len(text) <= 60:
            role, confidence = ParagraphRole.SIGNATURE, 0.86
        elif ATTACHMENT_RE.match(text):
            role, confidence = ParagraphRole.ATTACHMENT, 0.96
        elif SECTION_H2_RE.match(text) and _looks_like_heading_text(text, 100):
            role, confidence = ParagraphRole.HEADING_2, 0.95
        elif SECTION_H1_RE.match(text) and _looks_like_heading_text(text, 100):
            role, confidence = ParagraphRole.HEADING_1, 0.95
        elif H4_RE.match(text) and _looks_like_heading_text(text, 60):
            role, confidence = ParagraphRole.HEADING_4, 0.93
        elif H2_RE.match(text) and _looks_like_heading_text(text, 80):
            role, confidence = ParagraphRole.HEADING_2, 0.93
        elif H1_RE.match(text) and _looks_like_heading_text(text, 80):
            role, confidence = ParagraphRole.HEADING_1, 0.93
        elif H3_RE.match(text) and _looks_like_heading_text(text, 60):
            role, confidence = ParagraphRole.HEADING_3, 0.9
        elif COMMON_H1_RE.match(text):
            role, confidence = ParagraphRole.HEADING_1, 0.9
        elif existing_outline_role is not None and len(text) <= 200:
            role, confidence = existing_outline_role, 0.97
        elif _looks_like_recipient(text, rank):
            role, confidence = ParagraphRole.RECIPIENT, 0.9
        else:
            title_score = _title_score(paragraph, rank, doc_type)
            if title_score >= 0.65:
                role, confidence = ParagraphRole.TITLE, title_score
            elif rank == 0:
                role, confidence = ParagraphRole.TITLE, max(title_score, 0.68)
            else:
                role, confidence = ParagraphRole.BODY, 0.86

        result.paragraphs.append(ParagraphAnalysis(index, role, confidence, text, protected, reasons))
        if confidence < 0.85:
            result.findings.append(
                Finding(
                    Severity.WARNING,
                    "low_confidence_role",
                    "该段落识别置信度较低，将采用保守处理",
                    index,
                    short_excerpt(text),
                    confidence=confidence,
                )
            )
        if protected:
            result.findings.append(
                Finding(
                    Severity.WARNING,
                    "protected_paragraph",
                    "段落包含%s，文字规范化将跳过" % "、".join(reasons),
                    index,
                    short_excerpt(text),
                    confidence=confidence,
                )
            )

    if document.tables:
        result.protected_features.append("表格 %d 个" % len(document.tables))
        result.findings.append(
            Finding(
                Severity.INFO,
                "tables_detected",
                "检测到 %d 个表格；普通数据表将执行安全格式规范化，布局表和复杂表保持原样并单独提示"
                % len(document.tables),
            )
        )
    if inspection:
        feature_map = (
            (inspection.has_revisions, "修订", "revisions_preserved", "检测到修订，将保留修订结构并跳过含糊区域"),
            (inspection.has_comments, "批注", "comments_preserved", "检测到批注，将原样保留"),
            (inspection.has_external_relationships, "外部关系", "external_links_preserved", "检测到外部关系，程序不会访问这些地址"),
            (inspection.has_embedded_objects, "嵌入对象", "embedded_objects_preserved", "检测到嵌入对象，程序不会执行或重排"),
            (inspection.has_anchored_drawings, "锚定绘图", "anchors_preserved", "检测到锚定绘图，将保护页面几何以避免位移"),
        )
        for present, label, code, message in feature_map:
            if present:
                result.protected_features.append(label)
                result.findings.append(Finding(Severity.WARNING, code, message))
    return result


def apply_document_type_override(analysis, value):
    if not value:
        return analysis
    try:
        analysis.document_type = value if isinstance(value, DocumentType) else DocumentType(value)
        analysis.document_type_confidence = 1.0
        analysis.findings.append(Finding(Severity.INFO, "document_type_override", "文种已由用户指定为%s" % analysis.document_type.value, applied=True))
    except ValueError:
        pass
    return analysis
