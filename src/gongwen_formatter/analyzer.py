import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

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
ARABIC_HEADING_RE = re.compile(r"^\d{1,3}(?:[.．、]|\s+)\s*")
H4_RE = re.compile(r"^[（(]\d{1,3}[）)]\s*")
DECIMAL_HEADING_RE = re.compile(r"^(\d{1,3}(?:\.\d{1,3}){1,3})(?:[.．、]|\s+|(?=[^\d.]))\s*")
MARKDOWN_HEADING_RE = re.compile(r"^(#{1,4})[ \t]+(.+?)\s*$")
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


def paragraph_visible_text(paragraph):
    """Return visible paragraph text, including hyperlinks and inline insertions.

    python-docx 1.1 does not expose text nested in ``w:hyperlink`` or
    ``w:ins`` through ``Paragraph.text``.  Treating those paragraphs as empty
    caused otherwise ordinary visible content to miss role analysis and
    formatting.  Deleted/moved-from text remains deliberately excluded.
    """

    parts = []
    nodes = paragraph._p.xpath(
        ".//w:t[not(ancestor::w:del) and not(ancestor::w:moveFrom)]"
        " | .//w:tab[not(ancestor::w:del) and not(ancestor::w:moveFrom)]"
        " | .//w:br[not(ancestor::w:del) and not(ancestor::w:moveFrom)]"
    )
    for node in nodes:
        if node.tag.endswith("}t"):
            parts.append(node.text or "")
        elif node.tag.endswith("}tab"):
            parts.append("\t")
        else:
            parts.append("\n")
    return "".join(parts)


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
    return [
        (index, paragraph)
        for index, paragraph in enumerate(document.paragraphs)
        if paragraph_visible_text(paragraph).strip()
    ]


def detect_document_type(document):
    visible = _visible_paragraphs(document)
    candidate = " ".join(paragraph_visible_text(paragraph).strip() for _, paragraph in visible[:3])
    for doc_type, keywords in TYPE_KEYWORDS:
        for keyword in keywords:
            if keyword in candidate:
                return doc_type, 0.96
    return DocumentType.GENERIC, 0.55


def _title_score(paragraph, visible_rank, document_type):
    text = paragraph_visible_text(paragraph).strip()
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
    if document_type != DocumentType.GENERIC and document_type.value in text:
        score += 0.28
    return min(score, 0.99)


def _paragraph_is_centered(paragraph):
    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        return True
    try:
        return paragraph.style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    except (AttributeError, TypeError):
        return False


def _looks_like_subtitle(paragraph, text, visible_rank, first_role, next_text):
    if first_role != ParagraphRole.TITLE or visible_rank not in (1, 2):
        return False
    compact = re.sub(r"\s+", "", text)
    if not compact or len(compact) > 60:
        return False
    if text.endswith(("：", ":")) or re.search(r"[。！？；;]$", compact):
        return False
    if "副标题" in compact:
        return True
    if _paragraph_is_centered(paragraph):
        return True
    if visible_rank == 1 and _looks_like_recipient(next_text or "", visible_rank + 1):
        return True
    # A source subtitle can itself be misaligned.  A short, non-sentence line
    # immediately below the title and followed by a substantially longer
    # introductory paragraph is still a strong subtitle signal.
    next_compact = re.sub(r"\s+", "", next_text or "")
    return visible_rank == 1 and len(next_compact) >= max(30, len(compact) * 2)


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


def _looks_like_explanatory_body(text):
    """Detect complete numbered instructions that inherited a heading style.

    Templates assembled with Format Painter often leave ordinary numbered
    instructions in a Heading style.  Trusting that style unconditionally
    puts a full sentence in the navigation pane and makes Word apply list
    geometry instead of ordinary body indentation.
    """

    compact = re.sub(r"\s+", "", text or "")
    if not compact:
        return False
    numbered = bool(ARABIC_HEADING_RE.match(text) or H4_RE.match(text))
    if re.search(r"[。！？；;]$", compact):
        return len(compact) >= 25 or bool(numbered and re.search(r"[：:，,、]", compact))
    if not numbered:
        return False
    punctuation_count = len(re.findall(r"[，,、]", compact))
    if len(compact) >= 45 and punctuation_count >= 2:
        return True
    if re.search(r"[：:]", compact):
        tail = re.split(r"[：:]", compact, maxsplit=1)[-1]
        if len(compact) >= 30 and re.search(r"(?:需|应|必须|包括|用于|说明|要求|例如|如|等)", tail):
            return True
    return False


def _existing_outline_is_plausible(text):
    return len(re.sub(r"\s+", "", text or "")) <= 100 and not _looks_like_explanatory_body(text)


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


def _numbering_info_from_ppr(ppr):
    """Return ``(numId, ilvl)`` without rendering a Word list label."""

    if ppr is None:
        return None
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is None:
        return None
    num_id = num_pr.find(qn("w:numId"))
    if num_id is None:
        return None
    try:
        num_id_value = int(num_id.get(qn("w:val")))
    except (TypeError, ValueError):
        return None
    if num_id_value <= 0:
        return None
    ilvl = num_pr.find(qn("w:ilvl"))
    try:
        ilvl_value = int(ilvl.get(qn("w:val"))) if ilvl is not None else 0
    except (TypeError, ValueError):
        ilvl_value = 0
    return num_id_value, max(0, ilvl_value)


def _style_numbering_info(document):
    raw = {}
    for style in document.styles:
        element = style._element
        based_on = element.find(qn("w:basedOn"))
        raw[style.style_id] = (
            _numbering_info_from_ppr(element.find(qn("w:pPr"))),
            based_on.get(qn("w:val")) if based_on is not None else None,
        )
    resolved = {}

    def resolve(style_id, seen=None):
        if not style_id:
            return None
        if style_id in resolved:
            return resolved[style_id]
        seen = set(seen or ())
        if style_id in seen:
            return None
        seen.add(style_id)
        direct, parent = raw.get(style_id, (None, None))
        value = direct if direct is not None else resolve(parent, seen)
        resolved[style_id] = value
        return value

    for style_id in raw:
        resolve(style_id)
    return resolved


def _effective_numbering_info(paragraph, style_numbering):
    ppr = paragraph._p.find(qn("w:pPr"))
    direct = _numbering_info_from_ppr(ppr)
    if direct is not None:
        return direct
    if ppr is None:
        return None
    style = ppr.find(qn("w:pStyle"))
    return style_numbering.get(style.get(qn("w:val"))) if style is not None else None


def _numbering_level_descriptions(document):
    """Resolve the label format hidden behind Word/WPS automatic numbering."""

    try:
        numbering = document.part.numbering_part.element
    except (AttributeError, KeyError):
        return {}
    abstract_by_id = {
        node.get(qn("w:abstractNumId")): node
        for node in numbering.findall(qn("w:abstractNum"))
    }
    descriptions = {}
    for num in numbering.findall(qn("w:num")):
        num_id = num.get(qn("w:numId"))
        abstract_ref = num.find(qn("w:abstractNumId"))
        abstract = (
            abstract_by_id.get(abstract_ref.get(qn("w:val")))
            if abstract_ref is not None
            else None
        )
        if abstract is None:
            continue
        levels = {}
        for level in abstract.findall(qn("w:lvl")):
            try:
                level_index = int(level.get(qn("w:ilvl")) or "0")
            except (TypeError, ValueError):
                level_index = 0
            levels[max(0, level_index)] = level
        for override in num.findall(qn("w:lvlOverride")):
            level = override.find(qn("w:lvl"))
            try:
                override_index = int(override.get(qn("w:ilvl")) or "0")
            except (TypeError, ValueError):
                override_index = 0
            if level is not None:
                levels[override_index] = level
        try:
            num_id_value = int(num_id)
        except (TypeError, ValueError):
            continue
        for ilvl, level in levels.items():
            level_text = level.find(qn("w:lvlText"))
            num_format = level.find(qn("w:numFmt"))
            descriptions[(num_id_value, ilvl)] = (
                level_text.get(qn("w:val")) if level_text is not None else "",
                num_format.get(qn("w:val")) if num_format is not None else "",
            )
    return descriptions


def _role_from_automatic_numbering(label_pattern, number_format, text):
    """Infer headings whose visible prefix exists only in numbering.xml.

    Strong chapter/section and official Chinese patterns are accepted.  Plain
    decimal lists remain body text unless their short text is heading-like;
    this prevents numbered teaching steps from entering the navigation pane.
    """

    pattern = re.sub(r"\s+", "", label_pattern or "")
    compact = re.sub(r"\s+", "", text or "")
    if not pattern or not compact or not _looks_like_heading_text(text, 80):
        return None
    if re.search(r"第%\d+(?:章|部分|篇)", pattern):
        return ParagraphRole.HEADING_1
    if re.search(r"第%\d+节", pattern):
        return ParagraphRole.HEADING_2
    if re.match(r"^[（(]%\d+[）)]", pattern):
        return ParagraphRole.HEADING_2 if number_format != "decimal" else ParagraphRole.HEADING_4
    if re.match(r"^%\d+[、．.]", pattern):
        if number_format in (
            "chineseCounting",
            "chineseCountingThousand",
            "chineseLegalSimplified",
            "ideographTraditional",
        ):
            return ParagraphRole.HEADING_1
        # A short decimal automatic-list item can be a third-level heading;
        # complete instructions containing a colon/comma remain body text.
        if len(compact) <= 30 and not re.search(r"[：:，,、]", compact):
            return ParagraphRole.HEADING_3
    return None


def _automatic_numbering_roles(document):
    style_numbering = _style_numbering_info(document)
    descriptions = _numbering_level_descriptions(document)
    result = {}
    for index, paragraph in enumerate(document.paragraphs):
        text = paragraph_visible_text(paragraph).strip()
        if (
            H1_RE.match(text)
            or H2_RE.match(text)
            or H3_RE.match(text)
            or H4_RE.match(text)
            or DECIMAL_HEADING_RE.match(text)
            or SECTION_H1_RE.match(text)
            or SECTION_H2_RE.match(text)
        ):
            # The number is already part of the editable text.  A list
            # definition inherited from a source style would otherwise add a
            # second, hidden source of numbering and distort the hierarchy.
            continue
        info = _effective_numbering_info(paragraph, style_numbering)
        description = descriptions.get(info) if info is not None else None
        if description is None:
            continue
        role = _role_from_automatic_numbering(
            description[0], description[1], text
        )
        if role is not None:
            result[index] = (role, description[0])
    return result


def _primary_title_candidate(document, visible_indices):
    """Find a centered title after an attachment label/front-matter table."""

    if not visible_indices:
        return None
    first_text = paragraph_visible_text(document.paragraphs[visible_indices[0]]).strip()
    leading_attachment = bool(ATTACHMENT_RE.match(first_text))
    for rank, index in enumerate(visible_indices[:6]):
        paragraph = document.paragraphs[index]
        text = paragraph_visible_text(paragraph).strip()
        compact = re.sub(r"\s+", "", text)
        if not compact or ATTACHMENT_RE.match(text):
            continue
        if rank > 2 and not leading_attachment:
            break
        if (
            _paragraph_is_centered(paragraph)
            and 4 <= len(compact) <= 100
            and not DATE_RE.match(text)
            and not (H1_RE.match(text) or H2_RE.match(text) or H3_RE.match(text) or H4_RE.match(text))
        ):
            return index
    return None


def analyze_document(path, inspection=None):
    path = Path(path).resolve()
    document = Document(str(path))
    doc_type, type_confidence = detect_document_type(document)
    visible_indices = [
        index
        for index, paragraph in enumerate(document.paragraphs)
        if paragraph_visible_text(paragraph).strip()
    ]
    visible_rank = {index: rank for rank, index in enumerate(visible_indices)}
    first_visible_text = (
        paragraph_visible_text(document.paragraphs[visible_indices[0]]).strip()
        if visible_indices
        else ""
    )
    first_markdown = MARKDOWN_HEADING_RE.match(first_visible_text)
    markdown_document_title = bool(first_markdown and len(first_markdown.group(1)) == 1)
    last_nonempty = visible_indices[-1] if visible_indices else -1
    result = DocumentAnalysis(path, doc_type, type_confidence)
    primary_title_index = _primary_title_candidate(document, visible_indices)
    automatic_numbering_roles = _automatic_numbering_roles(document)
    visible_texts = [
        paragraph_visible_text(document.paragraphs[index]).strip()
        for index in visible_indices
    ]
    has_decimal_hierarchy = any(
        DECIMAL_HEADING_RE.match(text) and _looks_like_heading_text(text, 100)
        for text in visible_texts
    )
    has_official_chinese_hierarchy = any(
        (H1_RE.match(text) or H2_RE.match(text)) and _looks_like_heading_text(text, 100)
        for text in visible_texts
    )
    short_arabic_headings = sum(
        bool(ARABIC_HEADING_RE.match(text) and _looks_like_heading_text(text, 80))
        for text in visible_texts
    )
    # Generic reports and training materials frequently use 1、/2、 followed
    # by 1.1/1.2.1.  In that numbering system the integer item is level one,
    # rather than the level-three item used by GB/T 9704 official documents.
    arabic_integer_is_top_level = has_decimal_hierarchy or (
        not has_official_chinese_hierarchy and short_arabic_headings >= 2
    )

    date_indices = set()
    for index, paragraph in enumerate(document.paragraphs):
        if DATE_RE.match(paragraph_visible_text(paragraph).strip()) and index >= max(0, last_nonempty - 6):
            date_indices.add(index)

    for index, paragraph in enumerate(document.paragraphs):
        text = paragraph_visible_text(paragraph).strip()
        if not text:
            result.paragraphs.append(ParagraphAnalysis(index, ParagraphRole.OTHER, 0.99, text))
            continue
        rank = visible_rank.get(index, 999)
        reasons = paragraph_protection(paragraph)
        protected = bool(reasons)
        role = ParagraphRole.BODY
        confidence = 0.84
        existing_outline_role = _existing_outline_role(paragraph)
        rejected_existing_outline = bool(
            existing_outline_role is not None and not _existing_outline_is_plausible(text)
        )
        markdown_heading = MARKDOWN_HEADING_RE.match(text)

        automatic_numbering = automatic_numbering_roles.get(index)

        if index in date_indices:
            role, confidence = ParagraphRole.DATE, 0.96
        elif index + 1 in date_indices and index >= max(0, last_nonempty - 7) and len(text) <= 60:
            role, confidence = ParagraphRole.SIGNATURE, 0.86
        elif ATTACHMENT_RE.match(text):
            role, confidence = ParagraphRole.ATTACHMENT, 0.96
        elif index == primary_title_index:
            role, confidence = ParagraphRole.TITLE, 0.96
        elif markdown_heading is not None:
            markdown_level = len(markdown_heading.group(1))
            if rank == 0 and markdown_level == 1:
                role, confidence = ParagraphRole.TITLE, 0.98
            else:
                heading_level = markdown_level - 1 if markdown_document_title else markdown_level
                heading_level = min(4, max(1, heading_level))
                role = (
                    ParagraphRole.HEADING_1,
                    ParagraphRole.HEADING_2,
                    ParagraphRole.HEADING_3,
                    ParagraphRole.HEADING_4,
                )[heading_level - 1]
                confidence = 0.97
        elif automatic_numbering is not None:
            role, confidence = automatic_numbering[0], 0.96
        elif existing_outline_role is not None and not rejected_existing_outline:
            # A real Word/WPS outline level is stronger evidence than the
            # paragraph's visible numbering.  This also prevents a level-two
            # heading whose text starts with "1、" from being promoted to
            # level one merely because of its prefix.
            role, confidence = existing_outline_role, 0.97
        elif rejected_existing_outline:
            role, confidence = ParagraphRole.BODY, 0.9
        elif SECTION_H2_RE.match(text) and _looks_like_heading_text(text, 100):
            role, confidence = ParagraphRole.HEADING_2, 0.95
        elif SECTION_H1_RE.match(text) and _looks_like_heading_text(text, 100):
            role, confidence = ParagraphRole.HEADING_1, 0.95
        elif DECIMAL_HEADING_RE.match(text) and _looks_like_heading_text(text, 100):
            decimal = DECIMAL_HEADING_RE.match(text).group(1)
            depth = min(4, len(decimal.split(".")))
            role = (
                ParagraphRole.HEADING_1,
                ParagraphRole.HEADING_2,
                ParagraphRole.HEADING_3,
                ParagraphRole.HEADING_4,
            )[depth - 1]
            confidence = 0.96
        elif H4_RE.match(text) and _looks_like_heading_text(text, 60):
            role, confidence = ParagraphRole.HEADING_4, 0.93
        elif H2_RE.match(text) and _looks_like_heading_text(text, 80):
            role, confidence = ParagraphRole.HEADING_2, 0.93
        elif H1_RE.match(text) and _looks_like_heading_text(text, 80):
            role, confidence = ParagraphRole.HEADING_1, 0.93
        elif ARABIC_HEADING_RE.match(text) and _looks_like_heading_text(text, 80):
            role = ParagraphRole.HEADING_1 if arabic_integer_is_top_level else ParagraphRole.HEADING_3
            confidence = 0.92 if arabic_integer_is_top_level else 0.9
        elif COMMON_H1_RE.match(text):
            role, confidence = ParagraphRole.HEADING_1, 0.9
        elif _looks_like_recipient(text, rank):
            role, confidence = ParagraphRole.RECIPIENT, 0.9
        else:
            title_score = _title_score(paragraph, rank, doc_type)
            first_role = result.paragraphs[visible_indices[0]].role if result.paragraphs and visible_indices else None
            next_text = ""
            if rank + 1 < len(visible_indices):
                next_text = paragraph_visible_text(document.paragraphs[visible_indices[rank + 1]]).strip()
            if _looks_like_subtitle(paragraph, text, rank, first_role, next_text):
                role, confidence = ParagraphRole.SUBTITLE, 0.9
            elif title_score >= 0.65:
                role = ParagraphRole.TITLE
                confidence = max(title_score, 0.9) if rank == 0 and _paragraph_is_centered(paragraph) else title_score
            elif rank == 0:
                role, confidence = ParagraphRole.TITLE, max(title_score, 0.68)
            else:
                role, confidence = ParagraphRole.BODY, 0.86

        result.paragraphs.append(ParagraphAnalysis(index, role, confidence, text, protected, reasons))
        if automatic_numbering is not None and role == automatic_numbering[0]:
            result.findings.append(
                Finding(
                    Severity.INFO,
                    "automatic_numbering_role_inferred",
                    "已根据 Word/WPS 自动编号格式“%s”识别为%s；保留原自动编号，不把手工编号强制改成自动编号"
                    % (automatic_numbering[1], role.value),
                    index,
                    short_excerpt(text),
                    applied=True,
                    confidence=confidence,
                )
            )
        if rejected_existing_outline:
            result.findings.append(
                Finding(
                    Severity.WARNING,
                    "implausible_existing_outline_downgraded",
                    "原段落带有标题/大纲样式，但内容更像完整说明文字；已按正文处理并从导航大纲移除",
                    index,
                    short_excerpt(text),
                    applied=True,
                    confidence=confidence,
                )
            )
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
