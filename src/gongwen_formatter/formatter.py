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
from docx.shared import Mm, Pt, RGBColor
from docx.text.run import Run

from .analyzer import short_excerpt
from .models import DocumentType, Finding, ParagraphRole, Severity
from .normalizer import normalize_text, paragraph_is_simple_for_text_change, replace_text_preserving_runs


STYLE_NAMES = {
    ParagraphRole.TITLE: "GWF Title",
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


def _capture_run_properties(paragraph):
    return {
        id(run._r): deepcopy(run._r.rPr) if run._r.rPr is not None else None
        for run in paragraph.runs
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
    for run in list(paragraph.runs):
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
    for attribute in ("firstLine", "hanging", "firstLineChars", "hangingChars", "leftChars", "rightChars"):
        key = qn("w:" + attribute)
        if key in ind.attrib:
            del ind.attrib[key]
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
    if left_chars:
        ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
    if right_chars:
        ind.set(qn("w:rightChars"), str(int(right_chars * 100)))


def _configure_paragraph_format(paragraph, rule):
    paragraph.alignment = ALIGNMENTS[rule.alignment]
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(rule.space_before_pt)
    fmt.space_after = Pt(rule.space_after_pt)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(rule.line_spacing_pt)
    fmt.keep_with_next = rule is not None and False
    _set_character_indents(paragraph, rule.first_line_chars, rule.left_indent_chars, rule.right_indent_chars)


def _set_outline_level(ppr, level):
    outline = ppr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        ppr.append(outline)
    outline.set(qn("w:val"), str(9 if level is None else int(level)))


def _ensure_styles(document, profile, font_plan):
    for role, style_name in STYLE_NAMES.items():
        rule = profile.style_for(role)
        if rule is None:
            continue
        if style_name in document.styles:
            style = document.styles[style_name]
        else:
            style = document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        font_entry = font_plan[rule.font_role]
        style.font.name = font_entry.family
        style.font.size = Pt(rule.size_pt)
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.font.bold = rule.bold
        _set_rfonts(style._element.get_or_add_rPr(), font_entry.family, font_entry.fallback)
        style.paragraph_format.alignment = ALIGNMENTS[rule.alignment]
        style.paragraph_format.space_before = Pt(rule.space_before_pt)
        style.paragraph_format.space_after = Pt(rule.space_after_pt)
        style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        style.paragraph_format.line_spacing = Pt(rule.line_spacing_pt)
        _set_outline_level(style._element.get_or_add_pPr(), OUTLINE_LEVELS.get(role))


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
        if section.orientation == WD_ORIENT.LANDSCAPE or section.page_width > section.page_height:
            findings.append(Finding(Severity.WARNING, "landscape_section_preserved", "第 %d 节为横向页面，页面几何保持原样" % (index + 1)))
            continue
        section.page_width = Mm(profile.page.width_mm)
        section.page_height = Mm(profile.page.height_mm)
        section.top_margin = Mm(profile.page.margin_top_mm)
        section.bottom_margin = Mm(profile.page.margin_bottom_mm)
        section.left_margin = Mm(profile.page.margin_left_mm)
        section.right_margin = Mm(profile.page.margin_right_mm)
        section.gutter = Mm(0)
        _set_doc_grid(section, profile.page.line_pitch_twips)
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
            ".//w:tbl//w:tbl | .//w:drawing | .//w:pict | .//w:txbxContent | "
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


def _mark_repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    marker = trpr.find(qn("w:tblHeader"))
    if marker is None:
        marker = OxmlElement("w:tblHeader")
        trpr.append(marker)
    marker.set(qn("w:val"), "true")


def _relax_exact_row_heights(table):
    changed = 0
    for height in table._element.xpath(".//w:trHeight[@w:hRule='exact']"):
        height.set(qn("w:hRule"), "atLeast")
        changed += 1
    return changed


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
    for run in paragraph.runs:
        preserved_bold = run.bold
        preserved_italic = run.italic
        preserved_underline = run.underline
        _set_font(run, entry.family, entry.fallback, size_pt, bool(bold or preserved_bold))
        run.italic = preserved_italic
        run.underline = preserved_underline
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

        max_cell_chars = max((len("".join(cell.text.split())) for row in table.rows for cell in row.cells), default=0)
        dense = column_count >= rules.dense_column_threshold or max_cell_chars >= rules.dense_cell_chars
        body_size = rules.minimum_size_pt if dense else rules.body_size_pt
        header_size = rules.minimum_size_pt if dense else rules.header_size_pt
        if rules.repeat_header and table.rows:
            _mark_repeat_header(table.rows[0])
        relaxed_heights = _relax_exact_row_heights(table)

        seen_cells = set()
        for row_index, row in enumerate(table.rows, start=1):
            for column_index, cell in enumerate(row.cells, start=1):
                cell_key = id(cell._tc)
                if cell_key in seen_cells:
                    continue
                seen_cells.add(cell_key)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                is_header = row_index == 1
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
                        rules.line_spacing_pt,
                        alignment,
                        rules.header_bold if is_header else False,
                        findings,
                        "%s 第 %d 行第 %d 列第 %d 段" % (label, row_index, column_index, paragraph_index),
                    )

        findings.append(
            Finding(
                Severity.INFO,
                "table_formatted",
                "%s（%d 行×%d 列）已规范表头、表体字体、字号、对齐、段距和垂直居中；列宽、合并、边框、底纹及内容保持不变%s"
                % (label, row_count, column_count, "，并放宽 %d 处固定行高" % relaxed_heights if relaxed_heights else ""),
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
    _ensure_styles(document, profile, font_plan)
    apply_page_geometry(document, profile, inspection, findings)
    paragraph_map = analysis.paragraph_map()

    for index, paragraph in enumerate(document.paragraphs):
        item = paragraph_map.get(index)
        if item is None or not paragraph.text.strip():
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
        paragraph.style = document.styles[STYLE_NAMES[item.role]]
        _configure_paragraph_format(paragraph, rule)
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
        for run in paragraph.runs:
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
                short_excerpt(paragraph.text),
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
                    short_excerpt(paragraph.text),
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
                    findings.append(Finding(Severity.WARNING, "text_normalization_skipped", "段落包含多重格式，已跳过可能破坏强调样式的文字修改", index, short_excerpt(old_text)))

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

    if analysis.document_type == DocumentType.GENERIC:
        remove_empty_manual_page_breaks(document, findings)
    format_tables(document, profile, font_plan, findings)
    apply_page_numbers(document, profile, font_plan, findings)
    document.save(str(output_path))
    return findings
