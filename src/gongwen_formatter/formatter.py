from copy import deepcopy
from pathlib import Path
import re

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Mm, Pt, RGBColor
from docx.text.run import Run

from .analyzer import paragraph_visible_text, short_excerpt
from .models import DocumentType, Finding, ParagraphRole, Severity
from .normalizer import normalize_text, paragraph_is_simple_for_text_change, replace_text_preserving_runs


STYLE_NAMES = {
    ParagraphRole.TITLE: "GWF Title",
    ParagraphRole.SUBTITLE: "GWF Subtitle",
    ParagraphRole.RECIPIENT: "GWF Recipient",
    ParagraphRole.BODY: "GWF Body",
    ParagraphRole.HEADING_1: "GWF Heading 1",
    ParagraphRole.HEADING_2: "GWF Heading 2",
    ParagraphRole.HEADING_3: "GWF Heading 3",
    ParagraphRole.HEADING_4: "GWF Heading 4",
    ParagraphRole.ATTACHMENT: "GWF Attachment",
    ParagraphRole.SIGNATURE: "GWF Signature",
    ParagraphRole.DATE: "GWF Date",
    ParagraphRole.OTHER: "GWF Other",
}

BUILTIN_HEADING_STYLE_IDS = {
    ParagraphRole.HEADING_1: "Heading1",
    ParagraphRole.HEADING_2: "Heading2",
    ParagraphRole.HEADING_3: "Heading3",
    ParagraphRole.HEADING_4: "Heading4",
}

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

OUTLINE_LEVELS = {
    ParagraphRole.HEADING_1: 0,
    ParagraphRole.HEADING_2: 1,
    ParagraphRole.HEADING_3: 2,
    ParagraphRole.HEADING_4: 3,
}

TECHNICAL_TOKEN_RE = re.compile(
    r"(?:https?://|www\.|[A-Za-z]:\\|\\\\|[\w.+-]+@)\S+"
    r"|[A-Za-z0-9_./\\:?=&,%+-]{32,}",
    re.IGNORECASE,
)
MANUAL_HEADING_PREFIX_RE = re.compile(
    r"^(?:"
    r"[一二三四五六七八九十百]+[、．.]|"
    r"[（(][一二三四五六七八九十百0-9]+[）)]|"
    r"\d{1,3}(?:[.．、]|\s+)|"
    r"\d{1,3}(?:\.\d{1,3}){1,3}(?:[.．、]|\s+|(?=[^\d.]))|"
    r"第[一二三四五六七八九十百零〇0-9]+(?:章|节|部分|篇)"
    r")\s*"
)


def _set_rfonts(rpr, family, fallback):
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), family)
    rfonts.set(qn("w:hAnsi"), family)
    rfonts.set(qn("w:eastAsia"), family)
    rfonts.set(qn("w:cs"), fallback)


def _set_font(target, family, fallback, size_pt, bold=None):
    font = target.font
    font.name = family
    font.size = Pt(size_pt)
    font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        font.bold = bold
    rpr = target._element.get_or_add_rPr()
    _set_rfonts(rpr, family, fallback)
    if bold is not None:
        # python-docx writes w:b but can leave a source w:bCs behind.  Word
        # 2003 compatibility components and some WPS builds may apply bCs to
        # East Asian text, making ordinary body text look unexpectedly bold.
        for tag in ("w:b", "w:bCs"):
            node = rpr.find(qn(tag))
            if node is None:
                node = OxmlElement(tag)
                rpr.append(node)
            node.set(qn("w:val"), "true" if bold else "false")


def _coverage_segments(text, primary_codepoints, fallback_codepoints):
    segments = []
    current_kind = None
    current = []
    unavailable = []
    for character in text:
        codepoint = ord(character)
        if codepoint in primary_codepoints:
            kind = "primary"
        elif codepoint in fallback_codepoints:
            kind = "fallback"
        else:
            kind = "unavailable"
            unavailable.append(character)
        if current and kind != current_kind:
            segments.append((current_kind, "".join(current)))
            current = []
        current_kind = kind
        current.append(character)
    if current:
        segments.append((current_kind, "".join(current)))
    return segments, unavailable


def _visible_runs(paragraph):
    """Yield visible text runs without accepting/rejecting revision markup."""

    elements = paragraph._p.xpath(
        ".//w:r[not(ancestor::w:del) and not(ancestor::w:moveFrom)"
        " and not(ancestor::w:txbxContent)]"
    )
    return [Run(element, paragraph) for element in elements]


def _capture_run_properties(paragraph):
    return {
        id(run._r): deepcopy(run._r.rPr) if run._r.rPr is not None else None
        for run in _visible_runs(paragraph)
    }


def _restore_run_properties(run, original_rpr):
    current = run._r.rPr
    if current is not None:
        run._r.remove(current)
    if original_rpr is not None:
        run._r.insert(0, deepcopy(original_rpr))


def _character_labels(characters):
    labels = []
    for character in dict.fromkeys(characters):
        visible = character if character.strip() else repr(character)
        labels.append("%s (U+%04X)" % (visible, ord(character)))
    return "、".join(labels)


def _apply_glyph_fallback(
    paragraph,
    primary_entry,
    fallback_entry,
    size_pt,
    paragraph_index,
    findings,
    original_rpr_by_id=None,
    location_label="",
):
    if not primary_entry.codepoints:
        return
    fallback_codepoints = fallback_entry.codepoints if fallback_entry is not None else frozenset()
    fallback_name = fallback_entry.family if fallback_entry is not None else "未配置备用字体"
    replaced = []
    preserved = []
    original_rpr_by_id = original_rpr_by_id or {}
    for run in list(_visible_runs(paragraph)):
        if not run.text:
            continue
        segments, unavailable = _coverage_segments(run.text, primary_entry.codepoints, fallback_codepoints)
        if len(segments) == 1 and segments[0][0] == "primary":
            continue
        allowed_tags = {qn("w:rPr"), qn("w:t")}
        if any(child.tag not in allowed_tags for child in run._r):
            if unavailable:
                _restore_run_properties(run, original_rpr_by_id.get(id(run._r)))
                preserved.extend(unavailable)
            findings.append(
                Finding(
                    Severity.WARNING,
                    "font_glyph_fallback_skipped",
                    "段落包含复杂运行，未拆分缺字字符；该运行保持原格式，其余内容继续处理",
                    paragraph_index,
                    short_excerpt((location_label + "：" if location_label else "") + run.text),
                )
            )
            continue
        template = deepcopy(run._r)
        previous = run._r
        bold = run.bold
        original_rpr = original_rpr_by_id.get(id(run._r))
        for segment_index, (kind, value) in enumerate(segments):
            if segment_index == 0:
                target_run = run
            else:
                new_element = deepcopy(template)
                previous.addnext(new_element)
                previous = new_element
                target_run = Run(new_element, paragraph)
            target_run.text = value
            if kind == "unavailable":
                _restore_run_properties(target_run, original_rpr)
                preserved.extend(value)
                continue
            entry = fallback_entry if kind == "fallback" else primary_entry
            _set_font(target_run, entry.family, entry.fallback, size_pt, bold)
            if kind == "fallback":
                replaced.extend(value)
    if replaced:
        unique = "".join(dict.fromkeys(replaced))
        findings.append(
            Finding(
                Severity.WARNING,
                "font_glyph_fallback",
                "主字体缺少部分字符，已使用内置备用字体 %s" % fallback_name,
                paragraph_index,
                short_excerpt(unique, 24),
                applied=True,
            )
        )
    if preserved:
        unique = "".join(dict.fromkeys(preserved))
        findings.append(
            Finding(
                Severity.WARNING,
                "font_glyph_unavailable_preserved",
                "主字体 %s 和备用字体 %s 均不含部分字符；已仅保留这些字符的原格式，其余内容继续处理"
                % (primary_entry.family, fallback_name),
                paragraph_index,
                short_excerpt((location_label + "：" if location_label else "") + _character_labels(unique), 80),
            )
        )


def _set_character_indents(paragraph, first_line_chars=0, left_chars=0, right_chars=0):
    ppr = paragraph._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    # Clear both character-based and physical indents inherited directly from
    # old DOC/WPS conversions.  Leaving w:left/w:start in place while adding
    # w:firstLineChars causes the two offsets to appear to stack in Word.
    for attribute in (
        "firstLine",
        "hanging",
        "firstLineChars",
        "hangingChars",
        "left",
        "start",
        "right",
        "end",
        "leftChars",
        "rightChars",
    ):
        key = qn("w:" + attribute)
        if key in ind.attrib:
            del ind.attrib[key]
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
    if left_chars:
        ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
    if right_chars:
        ind.set(qn("w:rightChars"), str(int(right_chars * 100)))


def _num_info_from_ppr(ppr):
    if ppr is None:
        return None
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is None:
        return None
    num_id = num_pr.find(qn("w:numId"))
    if num_id is None:
        return None
    try:
        value = int(num_id.get(qn("w:val")))
    except (TypeError, ValueError):
        return None
    if value <= 0:
        return None
    level = num_pr.find(qn("w:ilvl"))
    try:
        level_value = int(level.get(qn("w:val"))) if level is not None else 0
    except (TypeError, ValueError):
        level_value = 0
    return value, max(0, level_value)


def _num_id_from_ppr(ppr):
    info = _num_info_from_ppr(ppr)
    return info[0] if info is not None else None


def _style_numbering_info_map(document):
    """Resolve paragraph-style numbering, including based-on inheritance."""

    raw = {}
    for style in document.styles:
        element = style._element
        based_on = element.find(qn("w:basedOn"))
        raw[style.style_id] = (
            _num_info_from_ppr(element.find(qn("w:pPr"))),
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


def _style_numbering_map(document):
    return {
        style_id: info[0] if info is not None else None
        for style_id, info in _style_numbering_info_map(document).items()
    }


def _effective_num_info(paragraph_element, style_numbering):
    ppr = paragraph_element.find(qn("w:pPr"))
    direct = _num_info_from_ppr(ppr)
    if direct is not None:
        return direct
    if ppr is None:
        return None
    style = ppr.find(qn("w:pStyle"))
    if style is None:
        return None
    return style_numbering.get(style.get(qn("w:val")))


def _materialize_style_numbering(paragraph, numbering_info):
    """Keep numbering that would otherwise disappear when a style is replaced."""

    if numbering_info is None or _num_info_from_ppr(paragraph._p.find(qn("w:pPr"))) is not None:
        return False
    num_id, level_value = numbering_info
    ppr = paragraph._p.get_or_add_pPr()
    num_pr = OxmlElement("w:numPr")
    level = OxmlElement("w:ilvl")
    level.set(qn("w:val"), str(level_value))
    num_id_element = OxmlElement("w:numId")
    num_id_element.set(qn("w:val"), str(num_id))
    num_pr.extend((level, num_id_element))
    ppr.insert(0, num_pr)
    return True


def _remove_direct_numbering(paragraph):
    ppr = paragraph._p.find(qn("w:pPr"))
    num_pr = ppr.find(qn("w:numPr")) if ppr is not None else None
    if num_pr is None:
        return False
    ppr.remove(num_pr)
    return True


def _effective_num_id(paragraph_element, style_numbering):
    ppr = paragraph_element.find(qn("w:pPr"))
    direct = _num_id_from_ppr(ppr)
    if direct is not None:
        return direct
    if ppr is None:
        return None
    style = ppr.find(qn("w:pStyle"))
    if style is None:
        return None
    return style_numbering.get(style.get(qn("w:val")))


def _normalize_numbering_level_spacing(level):
    """Use one ordinary space after a list label and remove tab-based gaps."""

    suffix = level.find(qn("w:suff"))
    if suffix is None:
        suffix = OxmlElement("w:suff")
        level_text = level.find(qn("w:lvlText"))
        if level_text is None:
            level.append(suffix)
        else:
            level.insert(level.index(level_text), suffix)
    suffix.set(qn("w:val"), "space")

    ppr = level.find(qn("w:pPr"))
    if ppr is None:
        return
    tabs = ppr.find(qn("w:tabs"))
    if tabs is not None:
        ppr.remove(tabs)
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        return
    for attribute in (
        "firstLine",
        "hanging",
        "firstLineChars",
        "hangingChars",
        "left",
        "start",
        "right",
        "end",
        "leftChars",
        "rightChars",
    ):
        key = qn("w:" + attribute)
        if key in ind.attrib:
            del ind.attrib[key]
    if not ind.attrib and len(ind) == 0:
        ppr.remove(ind)


def _set_word_compatible_numbered_indent(paragraph, rule):
    """Write a physical first-line fallback for Word/WPS automatic lists.

    Word applies numbering geometry before character-based paragraph indents
    in several DOC/WPS conversion cases.  A direct twip value keeps the list
    marker at the requested first-line position while wrapped lines return to
    the paragraph's left edge.  Non-numbered paragraphs continue to use the
    character-based setting so they scale naturally with edited font sizes.
    """

    ppr = paragraph._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for attribute in (
        "firstLine",
        "hanging",
        "firstLineChars",
        "hangingChars",
        "left",
        "start",
        "right",
        "end",
        "leftChars",
        "rightChars",
    ):
        ind.attrib.pop(qn("w:" + attribute), None)
    twips_per_character = max(1, int(round(float(rule.size_pt) * 20.0)))
    ind.set(qn("w:left"), str(int(round(float(rule.left_indent_chars) * twips_per_character))))
    ind.set(qn("w:firstLine"), str(int(round(float(rule.first_line_chars) * twips_per_character))))
    if rule.right_indent_chars:
        ind.set(qn("w:right"), str(int(round(float(rule.right_indent_chars) * twips_per_character))))


def normalize_automatic_numbering_spacing(document, formatted_paragraphs, findings, paragraph_rules=None):
    """Normalize Word/WPS automatic-list spacing without touching shared lists."""

    target_ids = {id(paragraph._p) for paragraph in formatted_paragraphs}
    if not target_ids:
        return
    style_numbering = _style_numbering_map(document)

    story_roots = [document._element]
    seen_roots = {id(document._element)}
    # Scan only header/footer parts that already exist. Accessing section.header
    # directly can create an empty part in an otherwise header-free document.
    for relationship in document.part.rels.values():
        if relationship.reltype not in (RT.HEADER, RT.FOOTER):
            continue
        root = relationship.target_part._element
        if id(root) not in seen_roots:
            seen_roots.add(id(root))
            story_roots.append(root)

    usage = {}
    for root in story_roots:
        for paragraph_element in root.xpath(".//w:p"):
            num_id = _effective_num_id(paragraph_element, style_numbering)
            if num_id is not None:
                usage.setdefault(num_id, []).append(paragraph_element)

    paragraph_rules = paragraph_rules or {}
    target_num_ids = set()
    for paragraph in formatted_paragraphs:
        num_id = _effective_num_id(paragraph._p, style_numbering)
        if num_id is None:
            continue
        target_num_ids.add(num_id)
        rule = paragraph_rules.get(id(paragraph._p))
        if rule is not None:
            _set_word_compatible_numbered_indent(paragraph, rule)
            findings.append(
                Finding(
                    Severity.INFO,
                    "automatic_number_word_indent_applied",
                    "自动编号已写入 Word/WPS 兼容的物理首行缩进；换行后回到正文左边界",
                    excerpt=short_excerpt(paragraph_visible_text(paragraph)),
                    applied=True,
                )
            )
    target_num_ids.discard(None)
    if not target_num_ids:
        return

    try:
        numbering_root = document.part.numbering_part.element
    except (AttributeError, KeyError):
        findings.append(
            Finding(
                Severity.WARNING,
                "automatic_number_spacing_preserved_missing_definition",
                "检测到自动编号，但文档缺少可安全读取的编号定义；编号间距保持原样，其余内容继续处理",
            )
        )
        return

    abstract_by_id = {
        element.get(qn("w:abstractNumId")): element
        for element in numbering_root.findall(qn("w:abstractNum"))
    }
    nums_by_id = {
        element.get(qn("w:numId")): element
        for element in numbering_root.findall(qn("w:num"))
    }
    existing_abstract_ids = [int(value) for value in abstract_by_id if str(value).isdigit()]
    next_abstract_id = max(existing_abstract_ids or [0]) + 1

    for num_id in sorted(target_num_ids):
        paragraphs = usage.get(num_id, [])
        if not paragraphs or any(id(element) not in target_ids for element in paragraphs):
            findings.append(
                Finding(
                    Severity.WARNING,
                    "automatic_number_spacing_preserved_shared",
                    "自动编号与未处理或受保护内容共用同一编号定义；为避免影响表格、页眉页脚或复杂内容，编号间距保持原样",
                    excerpt="编号 %d" % num_id,
                )
            )
            continue

        num = nums_by_id.get(str(num_id))
        abstract_ref = num.find(qn("w:abstractNumId")) if num is not None else None
        abstract = abstract_by_id.get(abstract_ref.get(qn("w:val"))) if abstract_ref is not None else None
        if num is None or abstract is None:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "automatic_number_spacing_preserved_missing_definition",
                    "自动编号定义不完整，编号间距保持原样，其余内容继续处理",
                    excerpt="编号 %d" % num_id,
                )
            )
            continue

        cloned_abstract = deepcopy(abstract)
        cloned_abstract.set(qn("w:abstractNumId"), str(next_abstract_id))
        for level in cloned_abstract.iter(qn("w:lvl")):
            _normalize_numbering_level_spacing(level)
        first_num = numbering_root.find(qn("w:num"))
        if first_num is None:
            numbering_root.append(cloned_abstract)
        else:
            numbering_root.insert(numbering_root.index(first_num), cloned_abstract)
        abstract_ref.set(qn("w:val"), str(next_abstract_id))
        for override in num.findall(qn("w:lvlOverride")):
            override_level = override.find(qn("w:lvl"))
            if override_level is not None:
                _normalize_numbering_level_spacing(override_level)
        next_abstract_id += 1
        findings.append(
            Finding(
                Severity.INFO,
                "automatic_number_spacing_normalized",
                "自动编号与后文之间已统一为一个正常空格，并清除造成大段空白的编号制表位和悬挂缩进",
                excerpt="编号 %d" % num_id,
                applied=True,
            )
        )


def _apply_line_spacing(paragraph_format, rule):
    mode = getattr(rule, "line_spacing_mode", "exact") or "exact"
    if mode == "exact":
        paragraph_format.line_spacing = Pt(rule.line_spacing_pt)
    else:
        multiples = {
            "single": 1.0,
            "one_and_half": 1.5,
            "double": 2.0,
        }
        paragraph_format.line_spacing = multiples.get(
            mode,
            float(getattr(rule, "line_spacing_multiple", 1.0) or 1.0),
        )


def _configure_paragraph_format(paragraph, rule, role=None):
    paragraph.alignment = ALIGNMENTS[rule.alignment]
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(rule.space_before_pt)
    fmt.space_after = Pt(rule.space_after_pt)
    _apply_line_spacing(fmt, rule)
    keep_with_next_roles = {
        ParagraphRole.TITLE,
        ParagraphRole.SUBTITLE,
        ParagraphRole.RECIPIENT,
        ParagraphRole.HEADING_1,
        ParagraphRole.HEADING_2,
        ParagraphRole.HEADING_3,
        ParagraphRole.HEADING_4,
        ParagraphRole.ATTACHMENT,
        ParagraphRole.SIGNATURE,
    }
    keep_together_roles = keep_with_next_roles | {ParagraphRole.DATE}
    fmt.keep_with_next = role in keep_with_next_roles
    fmt.keep_together = role in keep_together_roles
    fmt.widow_control = True
    _set_character_indents(paragraph, rule.first_line_chars, rule.left_indent_chars, rule.right_indent_chars)


def _configure_style_indents(style, rule):
    """Write canonical indents to the style itself for one-click manual use."""

    ppr = style._element.get_or_add_pPr()
    for tag in ("w:numPr", "w:tabs"):
        node = ppr.find(qn(tag))
        if node is not None:
            ppr.remove(node)
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for attribute in (
        "firstLine",
        "hanging",
        "firstLineChars",
        "hangingChars",
        "left",
        "start",
        "right",
        "end",
        "leftChars",
        "rightChars",
    ):
        ind.attrib.pop(qn("w:" + attribute), None)
    if rule.first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(round(rule.first_line_chars * 100))))
    if rule.left_indent_chars:
        ind.set(qn("w:leftChars"), str(int(round(rule.left_indent_chars * 100))))
    if rule.right_indent_chars:
        ind.set(qn("w:rightChars"), str(int(round(rule.right_indent_chars * 100))))


def _contains_long_technical_token(text):
    tokens = [match.group(0) for match in TECHNICAL_TOKEN_RE.finditer(text or "")]
    return any(len(token) >= 32 for token in tokens) or (
        len(tokens) >= 2 and sum(len(token) for token in tokens) >= 36
    )


def _set_outline_level(ppr, level):
    outline = ppr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        ppr.append(outline)
    outline.set(qn("w:val"), str(9 if level is None else int(level)))


def _find_builtin_heading_style(document, role):
    expected_id = BUILTIN_HEADING_STYLE_IDS.get(role)
    if not expected_id:
        return None
    level = int(expected_id[-1])
    for style in document.styles:
        style_id = re.sub(r"[^a-z0-9]+", "", str(style.style_id or "").casefold())
        style_name = re.sub(r"\s+", "", str(style.name or "").casefold())
        if style_id == expected_id.casefold() or style_name in (
            ("heading%d" % level),
            ("标题%d" % level),
            ("標題%d" % level),
        ):
            return style
    return None


def _ensure_styles(document, profile, font_plan):
    resolved_styles = {}
    for role, style_name in STYLE_NAMES.items():
        rule = profile.style_for(role)
        if rule is None:
            continue
        builtin_heading = _find_builtin_heading_style(document, role)
        if builtin_heading is not None:
            style = builtin_heading
        elif style_name in document.styles:
            style = document.styles[style_name]
        else:
            style = document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        resolved_styles[role] = style
        font_entry = font_plan[rule.font_role]
        style.font.name = font_entry.family
        style.font.size = Pt(rule.size_pt)
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.font.bold = rule.bold
        _set_rfonts(style._element.get_or_add_rPr(), font_entry.family, font_entry.fallback)
        style.paragraph_format.alignment = ALIGNMENTS[rule.alignment]
        style.paragraph_format.space_before = Pt(rule.space_before_pt)
        style.paragraph_format.space_after = Pt(rule.space_after_pt)
        _apply_line_spacing(style.paragraph_format, rule)
        style.paragraph_format.keep_with_next = role in {
            ParagraphRole.TITLE,
            ParagraphRole.SUBTITLE,
            ParagraphRole.RECIPIENT,
            ParagraphRole.HEADING_1,
            ParagraphRole.HEADING_2,
            ParagraphRole.HEADING_3,
            ParagraphRole.HEADING_4,
            ParagraphRole.ATTACHMENT,
            ParagraphRole.SIGNATURE,
        }
        style.paragraph_format.keep_together = role in {
            ParagraphRole.TITLE,
            ParagraphRole.SUBTITLE,
            ParagraphRole.RECIPIENT,
            ParagraphRole.HEADING_1,
            ParagraphRole.HEADING_2,
            ParagraphRole.HEADING_3,
            ParagraphRole.HEADING_4,
            ParagraphRole.ATTACHMENT,
            ParagraphRole.SIGNATURE,
            ParagraphRole.DATE,
        }
        style.paragraph_format.widow_control = True
        _configure_style_indents(style, rule)
        _set_outline_level(style._element.get_or_add_pPr(), OUTLINE_LEVELS.get(role))
        try:
            style.quick_style = role in OUTLINE_LEVELS
            style.hidden = False
            style.unhide_when_used = True
        except AttributeError:
            pass
    body_style = resolved_styles.get(ParagraphRole.BODY)
    if body_style is not None:
        for role in (
            ParagraphRole.TITLE,
            ParagraphRole.SUBTITLE,
            ParagraphRole.HEADING_1,
            ParagraphRole.HEADING_2,
            ParagraphRole.HEADING_3,
            ParagraphRole.HEADING_4,
        ):
            style = resolved_styles.get(role)
            if style is not None:
                try:
                    style.next_paragraph_style = body_style
                except (AttributeError, ValueError):
                    pass
    return resolved_styles


def _set_doc_grid(section, line_pitch_twips):
    sect_pr = section._sectPr
    grid = sect_pr.find(qn("w:docGrid"))
    if grid is None:
        grid = OxmlElement("w:docGrid")
        sect_pr.append(grid)
    grid.set(qn("w:type"), "linesAndChars")
    grid.set(qn("w:linePitch"), str(int(line_pitch_twips)))
    grid.set(qn("w:charSpace"), "0")


def apply_page_geometry(document, profile, inspection, findings):
    if inspection and inspection.has_anchored_drawings:
        findings.append(Finding(Severity.WARNING, "page_geometry_preserved", "检测到锚定绘图，为避免红头或印章位移，页面几何保持原样"))
        return
    changed = 0
    for index, section in enumerate(document.sections):
        section_number = index + 1
        try:
            orientation = section.orientation
        except (AttributeError, TypeError, ValueError):
            orientation = None
        try:
            page_width = section.page_width
        except (AttributeError, TypeError, ValueError):
            page_width = None
        try:
            page_height = section.page_height
        except (AttributeError, TypeError, ValueError):
            page_height = None

        # Old WPS files and some DOC-to-DOCX converters omit w:pgSz entirely
        # (or only write one dimension).  python-docx correctly exposes those
        # missing values as None, so they must never participate in a numeric
        # comparison.  An explicit landscape marker still takes precedence;
        # otherwise incomplete geometry is recoverable and the selected
        # profile supplies the missing values.
        explicit_landscape = orientation == WD_ORIENT.LANDSCAPE
        dimensions_landscape = (
            page_width is not None and page_height is not None and page_width > page_height
        )
        if explicit_landscape or dimensions_landscape:
            findings.append(Finding(Severity.WARNING, "landscape_section_preserved", "第 %d 节为横向页面，页面几何保持原样" % (index + 1)))
            continue
        if page_width is None or page_height is None:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "page_size_missing_defaulted",
                    "第 %d 节未声明完整纸张尺寸，已采用所选方案的页面参数继续处理" % section_number,
                    applied=True,
                )
            )
        try:
            section.page_width = Mm(profile.page.width_mm)
            section.page_height = Mm(profile.page.height_mm)
            section.top_margin = Mm(profile.page.margin_top_mm)
            section.bottom_margin = Mm(profile.page.margin_bottom_mm)
            section.left_margin = Mm(profile.page.margin_left_mm)
            section.right_margin = Mm(profile.page.margin_right_mm)
            section.gutter = Mm(0)
            _set_doc_grid(section, profile.page.line_pitch_twips)
        except (AttributeError, TypeError, ValueError) as exc:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "page_geometry_section_skipped",
                    "第 %d 节页面结构不完整，已保持该节原样；其他内容继续处理（%s）"
                    % (section_number, str(exc) or exc.__class__.__name__),
                )
            )
            continue
        changed += 1
    if changed:
        findings.append(Finding(Severity.INFO, "page_geometry_applied", "已对 %d 个纵向节应用 A4 公文页面参数" % changed, applied=True))


def _footer_is_simple(footer):
    element = footer._element
    if element.xpath(".//w:tbl | .//w:drawing | .//w:pict | .//w:txbxContent"):
        return False
    text = "".join(node.text or "" for node in element.xpath(".//w:t"))
    instructions = " ".join(node.text or "" for node in element.xpath(".//w:instrText"))
    if "PAGE" in instructions.upper():
        return True
    stripped = text.replace("—", "").replace("-", "").strip()
    return not stripped or stripped.isdigit()


def _clear_paragraph(paragraph):
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def _append_page_field(paragraph, family, fallback, alignment):
    _clear_paragraph(paragraph)
    paragraph.alignment = alignment
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(14)
    paragraph.add_run("— ")
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instruction, separate, text, end])
    paragraph.add_run(" —")
    for page_run in paragraph.runs:
        _set_font(page_run, family, fallback, 14, False)


def apply_page_numbers(document, profile, font_plan, findings):
    footers = []
    seen = set()
    for section in document.sections:
        for footer in (section.footer, section.even_page_footer):
            key = str(footer.part.partname)
            if key not in seen:
                seen.add(key)
                footers.append(footer)
    if any(not _footer_is_simple(footer) for footer in footers):
        findings.append(Finding(Severity.WARNING, "complex_footer_preserved", "检测到复杂页脚，页码保持原样"))
        return
    try:
        document.settings.odd_and_even_pages_header_footer = True
    except AttributeError:
        pass
    entry = font_plan["page_number"]
    for section in document.sections:
        section.footer.is_linked_to_previous = False
        section.even_page_footer.is_linked_to_previous = False
        odd = section.footer.paragraphs[0] if section.footer.paragraphs else section.footer.add_paragraph()
        even = section.even_page_footer.paragraphs[0] if section.even_page_footer.paragraphs else section.even_page_footer.add_paragraph()
        _append_page_field(odd, entry.family, entry.fallback, WD_ALIGN_PARAGRAPH.RIGHT)
        _append_page_field(even, entry.family, entry.fallback, WD_ALIGN_PARAGRAPH.LEFT)
    findings.append(Finding(Severity.INFO, "page_numbers_applied", "已设置奇偶页外侧页码", applied=True))


def _table_is_complex(table):
    return bool(
        table._element.xpath(
            ".//w:tbl | .//w:drawing | .//w:pict | .//w:txbxContent | "
            ".//w:fldChar | .//w:instrText | .//w:object | .//w:oleObject | .//w:sdt | "
            ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | "
            ".//w:commentRangeStart | .//w:commentReference"
        )
    )


def _table_text_should_center(text):
    compact = "".join(text.split())
    if not compact:
        return False
    if re.match(r"^[+-]?[0-9０-９][0-9０-９.,，％%/：:年月日时分秒—-]*$", compact):
        return True
    if len(compact) <= 12 and not re.search(r"[。；;！？!?]", compact):
        return True
    return False


def _cell_has_explicit_visual_header(cell):
    tc_pr = cell._tc.tcPr
    shading = tc_pr.find(qn("w:shd"))
    if shading is not None:
        fill = str(shading.get(qn("w:fill")) or "").upper()
        if fill not in ("", "AUTO", "FFFFFF"):
            return True
    text_runs = [run for paragraph in cell.paragraphs for run in _visible_runs(paragraph) if run.text.strip()]
    return bool(text_runs) and all(bool(run.bold) for run in text_runs)


def _table_has_header_row(table):
    """Distinguish a data header from an alternating-label form table."""

    if not table.rows:
        return False
    first_row = table.rows[0]
    marker = first_row._tr.get_or_add_trPr().find(qn("w:tblHeader"))
    if marker is not None and marker.get(qn("w:val"), "true") not in ("0", "false", "off"):
        return True
    unique_cells = []
    seen = set()
    for cell in first_row.cells:
        if cell._tc in seen:
            continue
        seen.add(cell._tc)
        unique_cells.append(cell)
    nonempty = [cell for cell in unique_cells if "".join(cell.text.split())]
    if not nonempty:
        return False
    filled_ratio = len(nonempty) / float(max(1, len(unique_cells)))
    explicit = sum(_cell_has_explicit_visual_header(cell) for cell in nonempty)
    if filled_ratio >= 0.75 and explicit >= max(1, (len(nonempty) + 1) // 2):
        return True
    # A conventional data table normally fills nearly every first-row cell.
    # The screenshot case fills only alternating label cells, so it is a form
    # grid and must not have an invented header row.
    return (
        len(table.rows) >= 2
        and len(nonempty) >= 2
        and filled_ratio >= 0.75
        and all(len("".join(cell.text.split())) <= 24 for cell in nonempty)
    )


def _mark_repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    marker = trpr.find(qn("w:tblHeader"))
    if marker is None:
        marker = OxmlElement("w:tblHeader")
        trpr.append(marker)
    marker.set(qn("w:val"), "true")


def _prevent_row_split(row):
    trpr = row._tr.get_or_add_trPr()
    marker = trpr.find(qn("w:cantSplit"))
    if marker is None:
        marker = OxmlElement("w:cantSplit")
        trpr.append(marker)
    marker.set(qn("w:val"), "true")


def _relax_exact_row_heights(table):
    changed = 0
    for height in table._element.xpath(".//w:trHeight[@w:hRule='exact']"):
        height.set(qn("w:hRule"), "atLeast")
        changed += 1
    return changed


def _table_grid_span(cell_element):
    grid_span = cell_element.tcPr.find(qn("w:gridSpan"))
    if grid_span is None:
        return 1
    try:
        return max(1, int(grid_span.get(qn("w:val")) or "1"))
    except (TypeError, ValueError):
        return 1


def _table_grid_before(row_element):
    trpr = row_element.trPr
    if trpr is None:
        return 0
    grid_before = trpr.find(qn("w:gridBefore"))
    if grid_before is None:
        return 0
    try:
        return max(0, int(grid_before.get(qn("w:val")) or "0"))
    except (TypeError, ValueError):
        return 0


def _display_text_units(text):
    """Approximate visual width: CJK counts as one, ASCII as half a character."""

    value = "".join(str(text or "").split())
    return sum(1.0 if ord(character) > 0xFF else 0.5 for character in value)


def _safe_twips(value, fallback):
    try:
        twips = int(value.twips)
    except (AttributeError, TypeError, ValueError):
        twips = 0
    return twips if twips > 0 else int(fallback)


def _table_usable_widths(document, profile):
    """Return the text-area width for each top-level table's actual section."""

    fallback_page = int(Mm(profile.page.width_mm).twips)
    fallback_left = int(Mm(profile.page.margin_left_mm).twips)
    fallback_right = int(Mm(profile.page.margin_right_mm).twips)
    section_widths = []
    for section in document.sections:
        page_width = _safe_twips(section.page_width, fallback_page)
        left = _safe_twips(section.left_margin, fallback_left)
        right = _safe_twips(section.right_margin, fallback_right)
        gutter = _safe_twips(getattr(section, "gutter", None), 0)
        section_widths.append(max(int(Mm(20).twips), page_width - left - right - gutter))
    if not section_widths:
        section_widths.append(max(int(Mm(20).twips), fallback_page - fallback_left - fallback_right))

    widths_by_element = {}
    section_index = 0
    for child in document._element.body.iterchildren():
        if child.tag == qn("w:tbl"):
            widths_by_element[child] = section_widths[min(section_index, len(section_widths) - 1)]
        if child.tag == qn("w:p") and child.xpath("./w:pPr/w:sectPr"):
            section_index += 1
    return widths_by_element


def _table_fit_metrics(table, usable_width_twips):
    grid = table._tbl.tblGrid
    original_width = 0
    if grid is not None:
        for column in grid.gridCol_lst:
            try:
                original_width += max(0, int(column.get(qn("w:w")) or "0"))
            except (TypeError, ValueError):
                pass

    grid_count = len(grid.gridCol_lst) if grid is not None else 0
    max_row_columns = 0
    max_cell_units = 0.0
    for row in table._tbl.tr_lst:
        width = _table_grid_before(row)
        for cell in row.tc_lst:
            width += _table_grid_span(cell)
            max_cell_units = max(
                max_cell_units,
                _display_text_units("".join(cell.xpath(".//w:t/text()"))),
            )
        max_row_columns = max(max_row_columns, width)
    column_count = max(grid_count, max_row_columns)
    overflow = bool(original_width and original_width > usable_width_twips)
    ultra_wide = (
        column_count >= 10
        or original_width > usable_width_twips * 1.35
        or (column_count >= 8 and max_cell_units >= 24)
    )
    wide = overflow or ultra_wide or column_count >= 7
    return {
        "column_count": column_count,
        "original_width": original_width,
        "max_cell_units": max_cell_units,
        "overflow": overflow,
        "wide": wide,
        "ultra_wide": ultra_wide,
    }


def _make_table_inline_and_wrappable(table):
    """Remove simple-table settings that can force content outside the page."""

    tbl_pr = table._tbl.tblPr
    changed = 0
    floating = tbl_pr.find(qn("w:tblpPr"))
    if floating is not None:
        tbl_pr.remove(floating)
        changed += 1
    for cell in table._tbl.iter_tcs():
        tc_pr = cell.tcPr
        for tag in ("w:noWrap", "w:tcFitText"):
            node = tc_pr.find(qn(tag))
            if node is not None:
                tc_pr.remove(node)
                changed += 1
    return changed


def _table_column_geometry(table, usable_width_twips, compact_level=0):
    """Center a simple table and fit explicit column geometry inside the text area."""

    grid = table._tbl.tblGrid
    grid_count = len(grid.gridCol_lst) if grid is not None else 0
    row_count = 0
    max_row_columns = 0
    for row in table._tbl.tr_lst:
        row_count += 1
        width = _table_grid_before(row) + sum(_table_grid_span(cell) for cell in row.tc_lst)
        max_row_columns = max(max_row_columns, width)
    column_count = max(grid_count, max_row_columns)
    if not column_count or not row_count:
        return 0, []

    weights = [4.0] * column_count
    max_cell_units = 0.0
    for row in table._tbl.tr_lst:
        position = _table_grid_before(row)
        for cell in row.tc_lst:
            span = _table_grid_span(cell)
            text = "".join(cell.xpath(".//w:t/text()"))
            units = max(1.0, _display_text_units(text))
            max_cell_units = max(max_cell_units, units)
            per_column = min(80.0, units) / span
            for column_index in range(position, min(column_count, position + span)):
                weights[column_index] = max(weights[column_index], per_column)
            position += span

    # Short two-column tables should not be stretched edge-to-edge.  Wider or
    # text-heavy tables are allowed to use more of the text area, but never
    # exceed it.
    width_ratio = min(
        1.0,
        max(0.65, 0.50 + 0.10 * column_count + min(0.25, max_cell_units / 160.0)),
    )
    target_width = max(1, int(round(usable_width_twips * width_ratio)))
    minimum_column = min(900, max(360, target_width // max(1, column_count * 3)))
    remaining = max(0, target_width - minimum_column * column_count)
    total_weight = sum(weights) or float(column_count)
    column_widths = [
        minimum_column + int(round(remaining * weight / total_weight))
        for weight in weights
    ]
    column_widths[-1] += target_width - sum(column_widths)

    tbl_pr = table._tbl.tblPr
    for tag, attributes in (
        ("w:tblW", {"w:type": "dxa", "w:w": str(target_width)}),
        ("w:jc", {"w:val": "center"}),
        ("w:tblInd", {"w:type": "dxa", "w:w": "0"}),
        ("w:tblLayout", {"w:type": "fixed"}),
    ):
        node = tbl_pr.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            tbl_pr.append(node)
        for name, value in attributes.items():
            node.set(qn(name), value)

    cell_margins = tbl_pr.find(qn("w:tblCellMar"))
    if cell_margins is None:
        cell_margins = OxmlElement("w:tblCellMar")
        tbl_pr.append(cell_margins)
    if compact_level >= 2:
        vertical_margin, horizontal_margin = 35, 30
    elif compact_level == 1:
        # Save horizontal room without flattening ordinary table rows.  The
        # normal vertical padding also produces more natural multi-page
        # breaks around following signatures and dates.
        vertical_margin, horizontal_margin = 60, 50
    else:
        vertical_margin, horizontal_margin = 60, 80
    for side, value in (
        ("top", vertical_margin),
        ("left", horizontal_margin),
        ("bottom", vertical_margin),
        ("right", horizontal_margin),
    ):
        node = cell_margins.find(qn("w:" + side))
        if node is None:
            node = OxmlElement("w:" + side)
            cell_margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")

    if grid is None:
        grid = OxmlElement("w:tblGrid")
        table._tbl.insert(1, grid)
    else:
        for child in list(grid):
            grid.remove(child)
    for width in column_widths:
        column = OxmlElement("w:gridCol")
        column.set(qn("w:w"), str(width))
        grid.append(column)

    for row in table._tbl.tr_lst:
        position = _table_grid_before(row)
        for cell in row.tc_lst:
            span = _table_grid_span(cell)
            cell_width = sum(column_widths[position : min(column_count, position + span)])
            if cell_width <= 0:
                cell_width = target_width
            tc_width = cell.tcPr.find(qn("w:tcW"))
            if tc_width is None:
                tc_width = OxmlElement("w:tcW")
                cell.tcPr.insert(0, tc_width)
            tc_width.set(qn("w:type"), "dxa")
            tc_width.set(qn("w:w"), str(cell_width))
            position += span
    return target_width, column_widths


def _format_table_paragraph(
    paragraph,
    entry,
    fallback_entry,
    size_pt,
    line_spacing_pt,
    alignment,
    bold,
    findings,
    location_label,
):
    original_rpr = _capture_run_properties(paragraph)
    paragraph.alignment = alignment
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(line_spacing_pt)
    _set_character_indents(paragraph, 0, 0, 0)
    for run in _visible_runs(paragraph):
        preserved_underline = run.underline
        is_hyperlink = run._r.getparent() is not None and run._r.getparent().tag == qn("w:hyperlink")
        _set_font(run, entry.family, entry.fallback, size_pt, bool(bold))
        run.italic = False
        run.underline = preserved_underline if is_hyperlink else False
    _apply_glyph_fallback(
        paragraph,
        entry,
        fallback_entry,
        size_pt,
        None,
        findings,
        original_rpr_by_id=original_rpr,
        location_label=location_label,
    )


def format_tables(document, profile, font_plan, findings):
    rules = profile.tables
    if not rules.enabled or not document.tables:
        return
    body_entry = font_plan[rules.body_font_role]
    header_entry = font_plan[rules.header_font_role]
    body_fallback = font_plan.get(body_entry.fallback_role) if body_entry.fallback_role else None
    header_fallback = font_plan.get(header_entry.fallback_role) if header_entry.fallback_role else None
    usable_widths = _table_usable_widths(document, profile)

    for table_index, table in enumerate(document.tables, start=1):
        row_count = len(table.rows)
        column_count = len(table.columns)
        label = "表 %d" % table_index
        if rules.preserve_single_cell and row_count == 1 and column_count == 1:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "table_layout_preserved",
                    "%s 为单单元格布局框，已保持原样，避免破坏提示框或版式容器" % label,
                )
            )
            continue
        if _table_is_complex(table):
            findings.append(
                Finding(
                    Severity.WARNING,
                    "table_complex_preserved",
                    "%s 含嵌套表格、对象、域、修订或其他复杂结构，已保持原样；其他内容继续处理" % label,
                )
            )
            continue

        usable_width_twips = usable_widths.get(
            table._tbl,
            int(
                Mm(
                    max(
                        20.0,
                        profile.page.width_mm
                        - profile.page.margin_left_mm
                        - profile.page.margin_right_mm,
                    )
                ).twips
            ),
        )
        fit = _table_fit_metrics(table, usable_width_twips)
        has_header_row = _table_has_header_row(table)
        compact_level = 2 if fit["ultra_wide"] else 1 if fit["wide"] else 0
        released_constraints = _make_table_inline_and_wrappable(table)
        table_width, column_widths = _table_column_geometry(
            table,
            usable_width_twips,
            compact_level=compact_level,
        )
        max_cell_chars = max((len("".join(cell.text.split())) for row in table.rows for cell in row.cells), default=0)
        dense = column_count >= rules.dense_column_threshold or max_cell_chars >= rules.dense_cell_chars
        if fit["ultra_wide"]:
            body_size = rules.minimum_size_pt
            header_size = rules.minimum_size_pt
        elif dense:
            body_size = max(rules.minimum_size_pt, min(rules.body_size_pt, 9.0))
            header_size = max(rules.minimum_size_pt, min(rules.header_size_pt, 9.0))
        else:
            body_size = rules.body_size_pt
            header_size = rules.header_size_pt
        # Keep the normal 15 pt table rhythm for ordinary dense/wide tables.
        # Over-compressing a long table can pull its final rows onto the prior
        # page and leave a signature date orphaned on an otherwise blank page.
        # Only truly ultra-wide tables use a tighter, still-readable rhythm.
        table_line_spacing = (
            max(body_size + 3.0, min(rules.line_spacing_pt, 12.0))
            if fit["ultra_wide"]
            else rules.line_spacing_pt
        )
        if rules.repeat_header and has_header_row and table.rows:
            _mark_repeat_header(table.rows[0])
        relaxed_heights = _relax_exact_row_heights(table)
        for row in table.rows:
            _prevent_row_split(row)

        seen_cells = set()
        for row_index, row in enumerate(table.rows, start=1):
            for column_index, cell in enumerate(row.cells, start=1):
                # Keep the XML element itself alive in the set.  Storing only
                # id(cell._tc) allowed CPython to recycle a wrapper id between
                # cells, which could silently skip an unrelated table cell.
                cell_key = cell._tc
                if cell_key in seen_cells:
                    continue
                seen_cells.add(cell_key)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                is_header = has_header_row and row_index == 1
                entry = header_entry if is_header else body_entry
                fallback_entry = header_fallback if is_header else body_fallback
                size_pt = header_size if is_header else body_size
                alignment = WD_ALIGN_PARAGRAPH.CENTER if is_header or _table_text_should_center(cell.text) else WD_ALIGN_PARAGRAPH.LEFT
                for paragraph_index, paragraph in enumerate(cell.paragraphs, start=1):
                    _format_table_paragraph(
                        paragraph,
                        entry,
                        fallback_entry,
                        size_pt,
                        table_line_spacing,
                        alignment,
                        rules.header_bold if is_header else False,
                        findings,
                        "%s 第 %d 行第 %d 列第 %d 段" % (label, row_index, column_index, paragraph_index),
                    )

        findings.append(
            Finding(
                Severity.INFO,
                "table_formatted",
                "%s（%d 行×%d 列）已在版心内水平居中，并按内容安全调整为 %.1f 厘米宽（%d 列）；"
                "表内段落已清除首行、悬挂及左右缩进，同时规范字体、字号、对齐、段距和垂直居中；"
                "表格已按所在页面的实际版心宽度计算，数据行已设置为不跨页拆分；"
                "合并、边框、底纹及内容保持不变%s%s"
                % (
                    label,
                    row_count,
                    column_count,
                    table_width / 567.0,
                    len(column_widths),
                    "，并放宽 %d 处固定行高" % relaxed_heights if relaxed_heights else "",
                    "，并解除 %d 处浮动/强制不换行设置" % released_constraints if released_constraints else "",
                ),
                applied=True,
            )
        )
        if not has_header_row:
            findings.append(
                Finding(
                    Severity.INFO,
                    "table_form_grid_detected",
                    "%s 首行不是完整数据表头，已按表单型表格统一处理全部单元格，未擅自把第一行改成黑体表头" % label,
                    applied=True,
                )
            )
        if fit["overflow"]:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "table_width_fitted",
                    "%s 原始宽度约 %.1f 厘米，超过本节 %.1f 厘米版心，现已完整压缩至版心内并允许单元格自动换行"
                    % (
                        label,
                        fit["original_width"] / 567.0,
                        usable_width_twips / 567.0,
                    ),
                    applied=True,
                )
            )
        if fit["ultra_wide"]:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "table_ultra_wide_compacted",
                    "%s 属于超宽表格，已使用全部版心宽度、紧凑单元格边距和 %.1f 磅最低可读字号；内容未删减"
                    % (label, body_size),
                    applied=True,
                )
            )
        if dense:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "table_dense_font_reduced",
                    "%s 列数较多或含长文本，表内字号已安全降至 %.1f 磅，避免分页、换行和截断异常" % (label, body_size),
                    applied=True,
                )
            )


def remove_empty_manual_page_breaks(document, findings):
    """Remove isolated manual-break paragraphs from generic materials.

    Generic reports often contain hard page breaks tuned for their original
    small type. After applying 16 pt official-document text and larger
    margins, those empty break paragraphs frequently become blank pages.
    Official document types keep their manual breaks; this cleanup is only
    called for generic material and never touches breaks inside text/tables.
    """

    body = document._element.body
    children = list(body)
    changed = 0
    for child in children:
        if child.tag != qn("w:p"):
            continue
        visible_text = "".join(child.xpath(".//w:t/text() ")).strip()
        if visible_text or not child.xpath(".//w:br[@w:type='page']"):
            continue
        if child.xpath(".//w:drawing | .//w:pict | .//w:txbxContent | .//w:fldChar"):
            continue
        if child.getparent() is body:
            body.remove(child)
            changed += 1
    if changed:
        findings.append(
            Finding(
                Severity.INFO,
                "empty_page_breaks_removed",
                "通用材料已移除 %d 处空段手动分页，避免标准字号重排后产生空白页" % changed,
                applied=True,
            )
        )


def format_document(source_path, output_path, analysis, profile, font_plan, inspection=None):
    document = Document(str(source_path))
    findings = list(analysis.findings)
    original_style_numbering = _style_numbering_info_map(document)
    resolved_styles = _ensure_styles(document, profile, font_plan)
    apply_page_geometry(document, profile, inspection, findings)
    paragraph_map = analysis.paragraph_map()
    formatted_paragraphs = []
    formatted_paragraph_rules = {}

    for index, paragraph in enumerate(document.paragraphs):
        item = paragraph_map.get(index)
        visible_text = paragraph_visible_text(paragraph)
        if item is None or not visible_text.strip():
            continue
        hard_protected = any(reason in item.reasons for reason in ("图片或绘图", "文本框", "域代码"))
        if hard_protected:
            continue
        if item.confidence < 0.65:
            continue
        if item.confidence < 0.85 and item.role != ParagraphRole.BODY:
            continue
        rule = profile.style_for(item.role)
        if rule is None:
            continue
        original_rpr = _capture_run_properties(paragraph)
        inherited_numbering = _effective_num_info(paragraph._p, original_style_numbering)
        manual_heading_prefix = bool(MANUAL_HEADING_PREFIX_RE.match(visible_text.strip()))
        if inherited_numbering is not None and manual_heading_prefix:
            _remove_direct_numbering(paragraph)
            findings.append(
                Finding(
                    Severity.INFO,
                    "manual_numbering_preserved",
                    "段落已含手工输入的标题序号，已保持为手工编号并隔离旧样式的自动编号，避免重复或部分段落突然自动编号",
                    index,
                    short_excerpt(visible_text),
                    applied=True,
                    confidence=item.confidence,
                )
            )
        elif _materialize_style_numbering(paragraph, inherited_numbering):
            findings.append(
                Finding(
                    Severity.INFO,
                    "style_numbering_materialized",
                    "原段落的自动编号来自旧样式；已将编号直接保存在段落中，避免应用新格式后编号丢失",
                    index,
                    short_excerpt(visible_text),
                    applied=True,
                    confidence=item.confidence,
                )
            )
        paragraph.style = resolved_styles[item.role]
        _configure_paragraph_format(paragraph, rule, item.role)
        formatted_paragraphs.append(paragraph)
        formatted_paragraph_rules[id(paragraph._p)] = rule
        if (
            item.role in (ParagraphRole.BODY, ParagraphRole.OTHER)
            and rule.alignment == "justify"
            and _contains_long_technical_token(visible_text)
        ):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            findings.append(
                Finding(
                    Severity.INFO,
                    "technical_token_left_aligned",
                    "段落含较长网址、路径或连续英文标识，为避免两端对齐异常拉伸，已改为左对齐；文字内容保持不变",
                    index,
                    short_excerpt(visible_text),
                    applied=True,
                    confidence=item.confidence,
                )
            )
        outline_level = OUTLINE_LEVELS.get(item.role)
        _set_outline_level(paragraph._p.get_or_add_pPr(), outline_level)
        font_entry = font_plan[rule.font_role]
        preserve_emphasis = item.role in (
            ParagraphRole.BODY,
            ParagraphRole.RECIPIENT,
            ParagraphRole.ATTACHMENT,
            ParagraphRole.SIGNATURE,
            ParagraphRole.DATE,
            ParagraphRole.OTHER,
        )
        for run in _visible_runs(paragraph):
            preserved_bold = run.bold
            preserved_italic = run.italic
            preserved_underline = run.underline
            target_bold = bool(rule.bold or (preserve_emphasis and preserved_bold))
            _set_font(run, font_entry.family, font_entry.fallback, rule.size_pt, target_bold)
            run.italic = preserved_italic if preserve_emphasis else False
            run.underline = preserved_underline if preserve_emphasis else False

        findings.append(
            Finding(
                Severity.INFO,
                "paragraph_formatted",
                "已按%s角色应用格式" % item.role.value,
                index,
                short_excerpt(paragraph_visible_text(paragraph)),
                applied=True,
                confidence=item.confidence,
            )
        )
        if outline_level is not None:
            findings.append(
                Finding(
                    Severity.INFO,
                    "outline_level_applied",
                    "已设置为大纲 %d 级，可在 Word/WPS 导航窗格和目录中识别" % (outline_level + 1),
                    index,
                    short_excerpt(paragraph_visible_text(paragraph)),
                    applied=True,
                    confidence=item.confidence,
                )
            )

        if item.confidence >= 0.85 and not item.protected and paragraph_is_simple_for_text_change(paragraph):
            old_text = paragraph.text
            new_text = normalize_text(old_text, item.role, profile.normalization)
            if new_text != old_text:
                if replace_text_preserving_runs(paragraph, new_text):
                    findings.append(
                        Finding(
                            Severity.INFO,
                            "text_normalized",
                            "已执行有限文字规范化",
                            index,
                            short_excerpt(new_text),
                            old_value=short_excerpt(old_text),
                            new_value=short_excerpt(new_text),
                            applied=True,
                            confidence=item.confidence,
                        )
                    )
                else:
                    findings.append(
                        Finding(
                            Severity.WARNING,
                            "text_normalization_skipped",
                            "段落由多个复杂文字片段组成，未删除人工空格或执行文字规范化；其余格式已继续处理",
                            index,
                            short_excerpt(old_text),
                            applied=False,
                            confidence=item.confidence,
                        )
                    )
        fallback_entry = font_plan.get(font_entry.fallback_role) if font_entry.fallback_role else None
        _apply_glyph_fallback(
            paragraph,
            font_entry,
            fallback_entry,
            rule.size_pt,
            index,
            findings,
            original_rpr_by_id=original_rpr,
        )

    normalize_automatic_numbering_spacing(
        document,
        formatted_paragraphs,
        findings,
        paragraph_rules=formatted_paragraph_rules,
    )
    if analysis.document_type == DocumentType.GENERIC:
        remove_empty_manual_page_breaks(document, findings)
    format_tables(document, profile, font_plan, findings)
    apply_page_numbers(document, profile, font_plan, findings)
    document.save(str(output_path))
    return findings
