import hashlib
import os
import posixpath
import re
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .font_embedder import inspect_font_file
from .licensed_fonts import inspect_font_metadata
from .models import ParagraphRole
from .profile import profile_to_dict
from .resources import asset_path, licensed_font_pack_root
from .security import inspect_docx, parse_xml_safely, sha256_file


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W_NS, "r": R_NS, "pr": PKG_REL_NS}


ROLE_NAMES = {
    ParagraphRole.TITLE: "公文标题",
    ParagraphRole.SUBTITLE: "副标题",
    ParagraphRole.RECIPIENT: "主送机关",
    ParagraphRole.BODY: "正文",
    ParagraphRole.HEADING_1: "一级标题",
    ParagraphRole.HEADING_2: "二级标题",
    ParagraphRole.HEADING_3: "三级标题",
    ParagraphRole.HEADING_4: "四级标题",
    ParagraphRole.ATTACHMENT: "附件说明",
    ParagraphRole.SIGNATURE: "署名",
    ParagraphRole.DATE: "成文日期",
}


STYLE_TARGETS = {
    ParagraphRole.BODY: (
        ParagraphRole.BODY,
        ParagraphRole.RECIPIENT,
        ParagraphRole.ATTACHMENT,
        ParagraphRole.SIGNATURE,
        ParagraphRole.DATE,
        ParagraphRole.OTHER,
    ),
}


ROLE_FONT_KEYS = {
    ParagraphRole.TITLE: "title",
    ParagraphRole.SUBTITLE: "kai",
    ParagraphRole.RECIPIENT: "body",
    ParagraphRole.BODY: "body",
    ParagraphRole.HEADING_1: "hei",
    ParagraphRole.HEADING_2: "kai",
    ParagraphRole.HEADING_3: "body",
    ParagraphRole.HEADING_4: "body",
    ParagraphRole.ATTACHMENT: "body",
    ParagraphRole.SIGNATURE: "body",
    ParagraphRole.DATE: "body",
}


@dataclass
class SampleFormat:
    role: ParagraphRole
    text: str
    location: str
    font_family: str = ""
    size_pt: Optional[float] = None
    bold: Optional[bool] = None
    alignment: str = ""
    first_line_chars: Optional[float] = None
    left_indent_chars: Optional[float] = None
    right_indent_chars: Optional[float] = None
    line_spacing_pt: Optional[float] = None
    line_spacing_mode: str = ""
    line_spacing_multiple: Optional[float] = None
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None
    outline_level: Optional[int] = None
    score: int = 0

    def summary(self):
        parts = [ROLE_NAMES.get(self.role, self.role.value)]
        if self.font_family:
            parts.append(self.font_family)
        if self.size_pt is not None:
            parts.append("%g 磅" % self.size_pt)
        if self.line_spacing_mode == "exact" and self.line_spacing_pt is not None:
            parts.append("固定行距 %g 磅" % self.line_spacing_pt)
        elif self.line_spacing_multiple is not None:
            parts.append("%g 倍行距" % self.line_spacing_multiple)
        if self.bold is True:
            parts.append("加粗")
        return "：".join((parts[0], "、".join(parts[1:]))) if len(parts) > 1 else parts[0]


@dataclass
class EmbeddedFont:
    names: List[str]
    data: bytes
    subsetted: bool
    family: str = ""
    postscript_name: str = ""
    fs_type: int = 0
    sha256: str = ""


@dataclass
class TemplateAnalysis:
    source_path: Path
    source_sha256: str
    samples: Dict[ParagraphRole, SampleFormat] = field(default_factory=dict)
    embedded_fonts: Dict[str, EmbeddedFont] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)

    def summary_lines(self):
        lines = [self.samples[role].summary() for role in ROLE_NAMES if role in self.samples]
        lines.extend("提示：%s" % item for item in self.warnings)
        return lines


def _name_key(value):
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", str(value or "").casefold())


def _name_keys(value):
    key = _name_key(value)
    keys = {key}
    replacements = (
        ("仿宋", "fangsong"),
        ("楷体", "kaiti"),
        ("黑体", "heiti"),
        ("小标宋", "xiaobiaosong"),
        ("书宋", "shusong"),
        ("宋体", "simsun"),
    )
    translated = key
    for chinese, latin in replacements:
        translated = translated.replace(chinese, latin)
    keys.add(translated)
    return {item for item in keys if item}


def _short_text(value, limit=48):
    value = re.sub(r"\s+", " ", str(value or "")).strip()
    return value if len(value) <= limit else value[:limit] + "…"


def _iter_paragraphs(document):
    for index, paragraph in enumerate(document.paragraphs):
        yield "正文第 %d 段" % (index + 1), paragraph
    table_seen = set()
    for table_index, table in enumerate(document.tables):
        for row_index, row in enumerate(table.rows):
            for column_index, cell in enumerate(row.cells):
                cell_key = id(cell._tc)
                if cell_key in table_seen:
                    continue
                table_seen.add(cell_key)
                for paragraph_index, paragraph in enumerate(cell.paragraphs):
                    yield (
                        "表格 %d 第 %d 行第 %d 列第 %d 段"
                        % (table_index + 1, row_index + 1, column_index + 1, paragraph_index + 1),
                        paragraph,
                    )


def _style_chain(style):
    seen = set()
    current = style
    while current is not None and current.style_id not in seen:
        seen.add(current.style_id)
        yield current
        current = current.base_style


def _rpr_values(rpr):
    if rpr is None:
        return "", None, None
    fonts = rpr.find(qn("w:rFonts"))
    family = ""
    if fonts is not None:
        for key in ("eastAsia", "ascii", "hAnsi", "cs"):
            value = fonts.get(qn("w:" + key))
            if value:
                family = value
                break
    size = None
    size_node = rpr.find(qn("w:sz"))
    if size_node is not None:
        try:
            size = float(size_node.get(qn("w:val"))) / 2.0
        except (TypeError, ValueError):
            pass
    bold = None
    bold_node = rpr.find(qn("w:b"))
    if bold_node is not None:
        bold = str(bold_node.get(qn("w:val"), "1")).lower() not in ("0", "false", "off", "no")
    return family, size, bold


def _paragraph_rpr_sources(paragraph, run):
    if run is not None:
        yield run._r.rPr
        for style in _style_chain(run.style):
            yield style.element.rPr
    for style in _style_chain(paragraph.style):
        yield style.element.rPr


def _dominant_run(paragraph):
    runs = [run for run in paragraph.runs if run.text and run.text.strip()]
    if not runs:
        return None
    return sorted(runs, key=lambda run: len(re.sub(r"\s+", "", run.text)), reverse=True)[0]


def _first_resolved(values, index):
    for value in values:
        if value[index] not in (None, ""):
            return value[index]
    return None


def _ppr_sources(paragraph):
    yield paragraph._p.pPr
    for style in _style_chain(paragraph.style):
        yield style.element.pPr


def _ppr_value(paragraph, tag, attribute="val"):
    for ppr in _ppr_sources(paragraph):
        if ppr is None:
            continue
        node = ppr.find(qn("w:" + tag))
        if node is not None:
            value = node.get(qn("w:" + attribute))
            return value, node
    return None, None


def _twips(value):
    try:
        return float(value) / 20.0
    except (TypeError, ValueError):
        return None


def _parse_font_from_text(text):
    patterns = (
        r"方正小标宋(?:[_ -]?GBK)?",
        r"方正仿宋(?:[_ -]?(?:GBK|GB2312))?",
        r"仿宋(?:[_ -]?GB2312)?",
        r"方正黑体(?:[_ -]?GBK)?",
        r"黑体",
        r"方正楷体(?:[_ -]?(?:GBK|GB2312))?",
        r"楷体(?:[_ -]?GB2312)?",
        r"方正书宋(?:简体|[_ -]?GBK)?",
    )
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(0)
    return ""


def _parse_size_from_text(text):
    match = re.search(r"(\d+(?:\.\d+)?)\s*(?:磅|pt)", text, re.IGNORECASE)
    if match:
        return float(match.group(1))
    sizes = {
        "初号": 42.0,
        "小初": 36.0,
        "一号": 26.0,
        "小一": 24.0,
        "二号": 22.0,
        "小二": 18.0,
        "三号": 16.0,
        "3号": 16.0,
        "小三": 15.0,
        "四号": 14.0,
        "4号": 14.0,
        "小四": 12.0,
        "五号": 10.5,
        "5号": 10.5,
        "小五": 9.0,
    }
    for name, size in sizes.items():
        if name in text:
            return size
    return None


def _parse_alignment_from_text(text):
    compact = re.sub(r"\s+", "", text)
    if "居中" in compact or "居中对齐" in compact:
        return "center"
    if "两端对齐" in compact:
        return "justify"
    if "右对齐" in compact:
        return "right"
    if "左对齐" in compact:
        return "left"
    return ""


def _parse_chars(value):
    values = {
        "零": 0.0,
        "〇": 0.0,
        "一": 1.0,
        "二": 2.0,
        "两": 2.0,
        "三": 3.0,
        "四": 4.0,
    }
    try:
        return float(value)
    except (TypeError, ValueError):
        return values.get(str(value))


def _parse_first_line_from_text(text):
    compact = re.sub(r"\s+", "", text)
    if re.search(r"(?:首行)?无缩进|不缩进", compact):
        return 0.0
    match = re.search(r"首行缩进([0-9]+(?:\.[0-9]+)?|[零〇一二两三四])(?:个)?(?:字符|字)", compact)
    return _parse_chars(match.group(1)) if match else None


def _parse_line_spacing_from_text(text):
    compact = re.sub(r"\s+", "", text)
    multiple = re.search(r"([0-9]+(?:\.[0-9]+)?)倍行距", compact)
    if multiple:
        value = float(multiple.group(1))
        if abs(value - 1.0) < 0.001:
            return "single", None, 1.0
        if abs(value - 1.5) < 0.001:
            return "one_and_half", None, 1.5
        if abs(value - 2.0) < 0.001:
            return "double", None, 2.0
        return "multiple", None, value
    named = (
        ("单倍行距", "single", 1.0),
        ("一点五倍行距", "one_and_half", 1.5),
        ("两倍行距", "double", 2.0),
    )
    for label, mode, value in named:
        if label in compact:
            return mode, None, value
    exact = re.search(r"(?:行距[:：]?)?(?:固定值|固定行距)([0-9]+(?:\.[0-9]+)?)磅", compact)
    if exact:
        return "exact", float(exact.group(1)), None
    return "", None, None


def _parse_bold_from_text(text):
    compact = re.sub(r"\s+", "", text)
    if any(label in compact for label in ("不额外加粗", "不加粗", "无加粗", "非粗体")):
        return False
    if "加粗" in compact:
        return True
    return None


def _infer_role(text):
    compact = re.sub(r"\s+", "", text)
    patterns = (
        (ParagraphRole.HEADING_1, r"(?:一级|一层|第一层)标题"),
        (ParagraphRole.HEADING_2, r"(?:二级|二层|第二层)标题"),
        (ParagraphRole.HEADING_3, r"(?:三级|三层|第三层)标题"),
        (ParagraphRole.HEADING_4, r"(?:四级|四层|第四层)标题"),
        (ParagraphRole.RECIPIENT, r"主送机关"),
        (ParagraphRole.ATTACHMENT, r"附件(?:说明|格式)"),
        (ParagraphRole.SIGNATURE, r"(?:发文机关)?署名"),
        (ParagraphRole.DATE, r"(?:成文)?日期"),
        (ParagraphRole.SUBTITLE, r"副标题"),
        (ParagraphRole.TITLE, r"(?<!副)(?:公文|文件|文章)?标题"),
        (ParagraphRole.BODY, r"正文(?:内容|文字|格式|段落)?"),
    )
    for role, pattern in patterns:
        if re.search(pattern, compact):
            return role
    return None


def _infer_roles(text):
    compact = re.sub(r"\s+", "", text)
    primary = _infer_role(text)
    roles = [primary] if primary is not None else []
    if "署名" in compact and ("时间" in compact or "日期" in compact):
        if ParagraphRole.SIGNATURE not in roles:
            roles.append(ParagraphRole.SIGNATURE)
        if ParagraphRole.DATE not in roles:
            roles.append(ParagraphRole.DATE)
    return roles


def _extract_sample(role, text, location, paragraph):
    run = _dominant_run(paragraph)
    resolved = [_rpr_values(rpr) for rpr in _paragraph_rpr_sources(paragraph, run)]
    declared_family = _parse_font_from_text(text)
    declared_size = _parse_size_from_text(text)
    # The user-supplied sample's actually applied font remains authoritative;
    # the wording is a fallback for paragraphs whose formatting is inherited
    # only through an unresolved theme.
    family = _first_resolved(resolved, 0) or declared_family
    size = _first_resolved(resolved, 1)
    if size is None:
        size = declared_size
    bold = _first_resolved(resolved, 2)
    declared_bold = _parse_bold_from_text(text)
    if declared_bold is not None:
        bold = declared_bold

    alignment_value, _alignment_node = _ppr_value(paragraph, "jc")
    alignment_map = {"both": "justify", "distribute": "justify", "start": "left", "end": "right"}
    alignment = alignment_map.get(str(alignment_value), str(alignment_value or ""))
    if alignment not in ("left", "center", "right", "justify"):
        alignment = ""
    declared_alignment = _parse_alignment_from_text(text)
    if declared_alignment:
        alignment = declared_alignment

    indent_value, indent_node = _ppr_value(paragraph, "ind")
    del indent_value
    first_line_chars = left_chars = right_chars = None
    if indent_node is not None and size:
        first_line = indent_node.get(qn("w:firstLine"))
        first_line_chars_value = indent_node.get(qn("w:firstLineChars"))
        left = indent_node.get(qn("w:left")) or indent_node.get(qn("w:start"))
        right = indent_node.get(qn("w:right")) or indent_node.get(qn("w:end"))
        if first_line_chars_value is not None:
            try:
                first_line_chars = float(first_line_chars_value) / 100.0
            except ValueError:
                pass
        elif first_line is not None:
            points = _twips(first_line)
            first_line_chars = round(points / size, 2) if points is not None else None
        left_points, right_points = _twips(left), _twips(right)
        left_chars = round(left_points / size, 2) if left_points is not None else None
        right_chars = round(right_points / size, 2) if right_points is not None else None
    declared_first_line = _parse_first_line_from_text(text)
    if declared_first_line is not None:
        first_line_chars = declared_first_line

    spacing_value, spacing_node = _ppr_value(paragraph, "spacing")
    del spacing_value
    line_spacing = line_spacing_multiple = before = after = None
    line_spacing_mode = ""
    if spacing_node is not None:
        before = _twips(spacing_node.get(qn("w:before")))
        after = _twips(spacing_node.get(qn("w:after")))
        line = spacing_node.get(qn("w:line"))
        rule = spacing_node.get(qn("w:lineRule"), "auto")
        if line is not None:
            if rule in ("exact", "atLeast"):
                line_spacing = _twips(line)
                line_spacing_mode = "exact"
            elif rule == "auto":
                try:
                    line_spacing_multiple = round(float(line) / 240.0, 3)
                    if abs(line_spacing_multiple - 1.0) < 0.001:
                        line_spacing_mode = "single"
                    elif abs(line_spacing_multiple - 1.5) < 0.001:
                        line_spacing_mode = "one_and_half"
                    elif abs(line_spacing_multiple - 2.0) < 0.001:
                        line_spacing_mode = "double"
                    else:
                        line_spacing_mode = "multiple"
                except ValueError:
                    pass
    declared_spacing_mode, declared_spacing_pt, declared_spacing_multiple = _parse_line_spacing_from_text(text)
    if declared_spacing_mode:
        line_spacing_mode = declared_spacing_mode
        line_spacing = declared_spacing_pt
        line_spacing_multiple = declared_spacing_multiple

    outline_value, _outline_node = _ppr_value(paragraph, "outlineLvl")
    try:
        outline_level = int(outline_value) if outline_value is not None else None
    except ValueError:
        outline_level = None

    score = 10
    if family:
        score += 4
    if size is not None:
        score += 3
    if any(word in text for word in ("字体", "字号", "号字", "磅")):
        score += 2
    if any(word in text for word in ("居中", "缩进", "行距", "加粗")):
        score += 2
    if len(text) <= 120:
        score += 1
    return SampleFormat(
        role=role,
        text=_short_text(text),
        location=location,
        font_family=family or "",
        size_pt=size,
        bold=bold,
        alignment=alignment,
        first_line_chars=first_line_chars,
        left_indent_chars=left_chars,
        right_indent_chars=right_chars,
        line_spacing_pt=line_spacing,
        line_spacing_mode=line_spacing_mode,
        line_spacing_multiple=line_spacing_multiple,
        space_before_pt=before,
        space_after_pt=after,
        outline_level=outline_level,
        score=score,
    )


def _guid_bytes(value):
    return uuid.UUID(str(value).strip("{}")).bytes[::-1]


def _deobfuscate_font(data, font_key):
    payload = bytearray(data)
    key = _guid_bytes(font_key)
    for index in range(min(32, len(payload))):
        payload[index] ^= key[index % len(key)]
    return bytes(payload)


def _embedded_fonts(source_path, warnings):
    fonts = {}
    with zipfile.ZipFile(str(source_path), "r") as archive:
        names = set(archive.namelist())
        if "word/fontTable.xml" not in names or "word/_rels/fontTable.xml.rels" not in names:
            return fonts
        font_table = parse_xml_safely(archive.read("word/fontTable.xml"), "word/fontTable.xml")
        relationships = parse_xml_safely(
            archive.read("word/_rels/fontTable.xml.rels"), "word/_rels/fontTable.xml.rels"
        )
        targets = {
            node.get("Id"): node.get("Target", "")
            for node in relationships.findall("{%s}Relationship" % PKG_REL_NS)
            if node.get("TargetMode") != "External"
        }
        for font_node in font_table.findall("{%s}font" % W_NS):
            declared_name = font_node.get(qn("w:name"), "")
            alt_node = font_node.find(qn("w:altName"))
            declared_names = [declared_name]
            if alt_node is not None and alt_node.get(qn("w:val")):
                declared_names.append(alt_node.get(qn("w:val")))
            embed = font_node.find(qn("w:embedRegular"))
            if embed is None:
                continue
            rel_id = embed.get(qn("r:id"))
            font_key = embed.get(qn("w:fontKey"))
            target = targets.get(rel_id, "")
            if not rel_id or not font_key or not target:
                warnings.append("字体 %s 的嵌入关系不完整，未导入该字体" % (declared_name or "未命名"))
                continue
            part_name = posixpath.normpath(posixpath.join("word", target.replace("\\", "/")))
            if part_name not in names or not part_name.startswith("word/fonts/"):
                warnings.append("字体 %s 的嵌入文件不存在或路径异常" % (declared_name or "未命名"))
                continue
            try:
                data = _deobfuscate_font(archive.read(part_name), font_key)
                with tempfile.NamedTemporaryFile(suffix=".ttf", delete=False) as handle:
                    handle.write(data)
                    temporary = Path(handle.name)
                try:
                    metadata = inspect_font_metadata(temporary, editable_required=True, allow_subsetting=False)
                finally:
                    temporary.unlink()
            except Exception as exc:
                warnings.append("字体 %s 无法作为可复用字体导入：%s" % (declared_name or "未命名", exc))
                continue
            all_names = declared_names + [metadata.family, metadata.full_name, metadata.postscript_name]
            embedded = EmbeddedFont(
                names=[value for value in all_names if value],
                data=data,
                subsetted=str(embed.get(qn("w:subsetted"), "false")).lower() in ("1", "true", "on"),
                family=metadata.family,
                postscript_name=metadata.postscript_name,
                fs_type=metadata.fs_type,
                sha256=metadata.sha256,
            )
            for name in embedded.names:
                for key in _name_keys(name):
                    fonts[key] = embedded
    return fonts


def analyze_template(source_path):
    source_path = Path(source_path).resolve()
    inspection = inspect_docx(source_path)
    document = Document(str(source_path))
    warnings = []
    samples = {}
    global_line_spacing = None
    paragraphs = list(_iter_paragraphs(document))
    previous_nonempty = None
    for location, paragraph in paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        roles = _infer_roles(text)
        sample_paragraph = paragraph
        sample_location = location
        sample_text = text
        # A common unit template places an already-formatted title on one
        # line and its declaration "(方正小标宋，二号，居中)" on the next.
        # Pair those two lines instead of accidentally treating "副标题" as
        # the document title.
        if (
            not roles
            and previous_nonempty is not None
            and "小标宋" in text
            and _parse_size_from_text(text) is not None
            and _parse_alignment_from_text(text) == "center"
        ):
            roles = [ParagraphRole.TITLE]
            previous_location, previous_paragraph = previous_nonempty
            sample_paragraph = previous_paragraph
            sample_location = "%s（格式说明：%s）" % (previous_location, location)
            sample_text = "%s %s" % (previous_paragraph.text.strip(), text)
        if not roles:
            compact = re.sub(r"\s+", "", text)
            spacing = _parse_line_spacing_from_text(text)
            if compact.startswith(("行距", "段落行距")) and spacing[0]:
                global_line_spacing = spacing
            previous_nonempty = (location, paragraph)
            continue
        for role in roles:
            sample = _extract_sample(role, sample_text, sample_location, sample_paragraph)
            current = samples.get(role)
            if current is None or sample.score > current.score:
                samples[role] = sample
        previous_nonempty = (location, paragraph)
    if not samples:
        raise ValueError("样稿中未识别到“公文标题、正文、一级标题”等格式说明文字")
    if global_line_spacing is not None:
        mode, exact_pt, multiple = global_line_spacing
        for role in (
            ParagraphRole.SUBTITLE,
            ParagraphRole.BODY,
            ParagraphRole.HEADING_1,
            ParagraphRole.HEADING_2,
            ParagraphRole.HEADING_3,
            ParagraphRole.HEADING_4,
        ):
            sample = samples.get(role)
            if sample is None or sample.line_spacing_mode:
                continue
            sample.line_spacing_mode = mode
            sample.line_spacing_pt = exact_pt
            sample.line_spacing_multiple = multiple
    embedded = _embedded_fonts(source_path, warnings)
    if not embedded:
        warnings.append("已读取样稿段落实际应用的目标字体；该 DOCX 包内未嵌入字体数据，程序将继续严格查找同一字体文件")
    if sha256_file(source_path) != inspection.source_sha256:
        raise ValueError("分析期间标准样稿发生变化，已停止创建模板")
    return TemplateAnalysis(source_path, inspection.source_sha256, samples, embedded, warnings)


def _family_matches_rule(family, font_rule, font_key=""):
    requested = _name_key(family)
    if not requested:
        return True
    aliases = [font_rule.family, font_rule.embedded_family, font_rule.standard_name, font_rule.fallback]
    aliases.extend(font_rule.installed_candidates)
    normalized = [_name_key(value) for value in aliases if value]
    if requested in normalized:
        return True
    if font_key == "hei":
        black_aliases = ("黑体", "heiti", "simhei", "fzhei", "fzht")
        combined = " ".join([requested] + normalized)
        return any(alias in combined for alias in black_aliases)
    return False


def _safe_font_filename(role, embedded):
    return "template-%s-%s.ttf" % (role.value.replace("_", "-"), embedded.sha256[:16])


def _installed_font_paths():
    if os.name != "nt":
        return []
    try:
        import winreg
    except ImportError:
        return []
    paths = []
    windows_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    locations = (
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    )
    for root, subkey in locations:
        try:
            with winreg.OpenKey(root, subkey) as key:
                index = 0
                while True:
                    try:
                        _display, value, _kind = winreg.EnumValue(key, index)
                    except OSError:
                        break
                    index += 1
                    candidate = Path(os.path.expandvars(str(value)))
                    if not candidate.is_absolute():
                        candidate = windows_fonts / candidate
                    if candidate.suffix.lower() == ".ttf" and candidate.is_file():
                        paths.append(candidate.resolve())
        except OSError:
            continue
    return paths


def _font_metadata_names(metadata):
    values = (metadata.family, metadata.full_name, metadata.postscript_name)
    keys = set()
    for value in values:
        keys.update(_name_keys(value))
    return keys


def _locate_exact_font(requested_family):
    requested = _name_keys(requested_family)
    roots = ((licensed_font_pack_root(), "程序内置同名字体"), (asset_path("fonts"), "程序内置同名字体"))
    candidates = []
    seen = set()
    for root, label in roots:
        if root.is_dir():
            for path in root.rglob("*.ttf"):
                candidates.append((path.resolve(), label))
    candidates.extend((path, "本机已授权同名字体") for path in _installed_font_paths())
    for path, label in candidates:
        key = str(path).casefold()
        if key in seen:
            continue
        seen.add(key)
        try:
            metadata = inspect_font_metadata(path, editable_required=True, allow_subsetting=False)
        except Exception:
            continue
        if requested.intersection(_font_metadata_names(metadata)):
            return path, metadata, label
    return None, None, ""


def _copy_exact_font(source, metadata, fonts_dir, role):
    embedded = EmbeddedFont(
        names=[metadata.family, metadata.full_name, metadata.postscript_name],
        data=Path(source).read_bytes(),
        subsetted=False,
        family=metadata.family,
        postscript_name=metadata.postscript_name,
        fs_type=metadata.fs_type,
        sha256=metadata.sha256,
    )
    return _write_embedded_font(embedded, fonts_dir, role), embedded


def _write_embedded_font(embedded, fonts_dir, role):
    fonts_dir.mkdir(parents=True, exist_ok=True)
    filename = _safe_font_filename(role, embedded)
    target = fonts_dir / filename
    if target.exists():
        if hashlib.sha256(target.read_bytes()).hexdigest() != embedded.sha256:
            raise ValueError("模板字体文件已存在但哈希不一致：%s" % filename)
    else:
        fd, temporary = tempfile.mkstemp(prefix=".template-font-", suffix=".ttf", dir=str(fonts_dir))
        try:
            with os.fdopen(fd, "wb") as handle:
                handle.write(embedded.data)
                handle.flush()
                os.fsync(handle.fileno())
            os.replace(temporary, str(target))
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)
    inspect_font_file(target)
    return target


def _apply_sample_to_style(style, sample):
    if sample.size_pt is not None:
        style["size_pt"] = round(float(sample.size_pt), 2)
    if sample.alignment:
        style["alignment"] = sample.alignment
    if sample.first_line_chars is not None:
        style["first_line_chars"] = round(float(sample.first_line_chars), 2)
    if sample.left_indent_chars is not None:
        style["left_indent_chars"] = round(float(sample.left_indent_chars), 2)
    if sample.right_indent_chars is not None:
        style["right_indent_chars"] = round(float(sample.right_indent_chars), 2)
    if sample.line_spacing_pt is not None and sample.line_spacing_pt >= 8:
        style["line_spacing_pt"] = round(float(sample.line_spacing_pt), 2)
        style["line_spacing_mode"] = "exact"
        style["line_spacing_multiple"] = 1.0
    elif sample.line_spacing_mode and sample.line_spacing_multiple is not None:
        style["line_spacing_mode"] = sample.line_spacing_mode
        style["line_spacing_multiple"] = round(float(sample.line_spacing_multiple), 3)
    if sample.space_before_pt is not None:
        style["space_before_pt"] = round(float(sample.space_before_pt), 2)
    if sample.space_after_pt is not None:
        style["space_after_pt"] = round(float(sample.space_after_pt), 2)
    if sample.bold is not None:
        style["bold"] = bool(sample.bold)


def _bind_template_font(data, targets, template_font_key, embedded, target, existing_rule, sample, required=True):
    data["fonts"][template_font_key] = {
        "family": embedded.family,
        "fallback": existing_rule.fallback if existing_rule else "SimSun",
        "asset": target.name,
        "embedded_family": embedded.family,
        "installed_candidates": [],
        "standard_name": sample.font_family,
        "axes": {},
        "embedding_mode": "subset" if embedded.subsetted else "full",
        "required": required,
        "editable_required": not embedded.subsetted,
        "expected_charset": "",
        "licensed": False,
        "fallback_role": existing_rule.fallback_role if existing_rule else "",
    }
    for target_role in targets:
        if target_role.value in data["styles"]:
            data["styles"][target_role.value]["font_role"] = template_font_key


def _bind_unresolved_font(data, targets, template_font_key, existing_rule, sample):
    digest = hashlib.sha256(sample.font_family.encode("utf-8")).hexdigest()[:16]
    data["fonts"][template_font_key] = {
        "family": sample.font_family,
        "fallback": existing_rule.fallback if existing_rule else "SimSun",
        "asset": "unresolved-template-font-%s.ttf" % digest,
        "embedded_family": sample.font_family,
        "installed_candidates": [],
        "standard_name": sample.font_family,
        "axes": {},
        "embedding_mode": "full",
        "required": True,
        "editable_required": True,
        "expected_charset": "",
        "licensed": False,
        "fallback_role": existing_rule.fallback_role if existing_rule else "",
    }
    for target_role in targets:
        if target_role.value in data["styles"]:
            data["styles"][target_role.value]["font_role"] = template_font_key


def build_profile_from_template(analysis, base_profile, profile_id, name, fonts_dir):
    data = profile_to_dict(base_profile)
    data["profile_id"] = profile_id
    data["name"] = name
    data["profile_version"] = "1.0.0"
    data["readonly"] = False
    warnings = list(analysis.warnings)
    role_records = {}
    imported_by_hash = {}

    document = Document(str(analysis.source_path))
    if document.sections:
        section = document.sections[0]
        page = data["page"]
        for key, value in (
            ("width_mm", section.page_width),
            ("height_mm", section.page_height),
            ("margin_top_mm", section.top_margin),
            ("margin_bottom_mm", section.bottom_margin),
            ("margin_left_mm", section.left_margin),
            ("margin_right_mm", section.right_margin),
        ):
            if value is not None:
                page[key] = round(value.mm, 2)

    for role, sample in analysis.samples.items():
        targets = STYLE_TARGETS.get(role, (role,))
        if role == ParagraphRole.BODY:
            # Body is a useful fallback for related official-document roles,
            # but an explicit sample for signature/date/recipient must win
            # regardless of the paragraph order in the source template.
            targets = tuple(
                target_role
                for target_role in targets
                if target_role == ParagraphRole.BODY or target_role not in analysis.samples
            )
        for target_role in targets:
            style = data["styles"].get(target_role.value)
            if style is not None:
                _apply_sample_to_style(style, sample)

        font_key = ROLE_FONT_KEYS.get(role)
        applied_family = ""
        font_source = "程序内置字体"
        if font_key and sample.font_family:
            existing_rule = base_profile.fonts.get(font_key)
            embedded = None
            for family_key in _name_keys(sample.font_family):
                embedded = analysis.embedded_fonts.get(family_key)
                if embedded is not None:
                    break
            if embedded is not None:
                if embedded.sha256 in imported_by_hash:
                    target = imported_by_hash[embedded.sha256]
                else:
                    target = _write_embedded_font(embedded, Path(fonts_dir), role)
                    imported_by_hash[embedded.sha256] = target
                template_font_key = "template_%s" % role.value
                _bind_template_font(data, targets, template_font_key, embedded, target, existing_rule, sample)
                applied_family = embedded.family
                font_source = "样稿嵌入字体%s" % ("（子集）" if embedded.subsetted else "")
                if embedded.subsetted:
                    warnings.append("%s 的样稿字体是字符子集，样稿未包含的字符将使用程序备用字体" % ROLE_NAMES[role])
            elif existing_rule is not None and _family_matches_rule(sample.font_family, existing_rule, font_key):
                applied_family = existing_rule.family
                font_source = "程序内置同一字体"
            else:
                located_path, metadata, located_source = _locate_exact_font(sample.font_family)
                if located_path is not None:
                    target, located_font = _copy_exact_font(located_path, metadata, Path(fonts_dir), role)
                    template_font_key = "template_%s" % role.value
                    _bind_template_font(data, targets, template_font_key, located_font, target, existing_rule, sample)
                    applied_family = located_font.family
                    font_source = located_source
                    warnings.append(
                        "%s 已识别目标字体“%s”；样稿未嵌入字体数据，已从%s载入并完整嵌入"
                        % (ROLE_NAMES[role], sample.font_family, located_source)
                    )
                else:
                    template_font_key = "template_%s" % role.value
                    _bind_unresolved_font(data, targets, template_font_key, existing_rule, sample)
                    applied_family = "未就绪"
                    font_source = "未找到字体数据"
                    warnings.append(
                        "%s 已识别目标字体“%s”，但样稿未嵌入字体数据，程序内置字体和本机字体中也未找到同一字体；该模板暂时不能开始整理"
                        % (ROLE_NAMES[role], sample.font_family)
                    )

        role_records[role.value] = {
            "name": ROLE_NAMES.get(role, role.value),
            "location": sample.location,
            "excerpt": sample.text,
            "requested_font": sample.font_family,
            "applied_font": applied_family,
            "font_source": font_source,
            "size_pt": sample.size_pt,
            "line_spacing_mode": sample.line_spacing_mode,
            "line_spacing_pt": sample.line_spacing_pt,
            "line_spacing_multiple": sample.line_spacing_multiple,
        }

    data["template_source"] = {
        "kind": "standard_docx_sample",
        "source_name": analysis.source_path.name,
        "source_sha256": analysis.source_sha256,
        "roles": role_records,
        "warnings": list(dict.fromkeys(warnings)),
    }
    return data
