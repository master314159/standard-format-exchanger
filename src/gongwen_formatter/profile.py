import json
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

from .models import ParagraphRole
from .resources import asset_path, licensed_font_pack_root


@dataclass
class PageSettings:
    width_mm: float
    height_mm: float
    margin_top_mm: float
    margin_bottom_mm: float
    margin_left_mm: float
    margin_right_mm: float
    lines_per_page: int
    chars_per_line: int
    line_pitch_twips: int


@dataclass
class StyleRule:
    font_role: str
    size_pt: float
    alignment: str
    first_line_chars: float = 0.0
    left_indent_chars: float = 0.0
    right_indent_chars: float = 0.0
    line_spacing_pt: float = 28.95
    line_spacing_mode: str = "exact"
    line_spacing_multiple: float = 1.0
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    bold: bool = False


@dataclass
class FontRule:
    family: str
    fallback: str
    asset: str = ""
    embedded_family: str = ""
    installed_candidates: List[str] = field(default_factory=list)
    standard_name: str = ""
    axes: Dict[str, float] = field(default_factory=dict)
    embedding_mode: str = ""
    required: bool = False
    editable_required: bool = False
    expected_charset: str = ""
    licensed: bool = False
    licensed_role: str = ""
    fallback_role: str = ""


@dataclass
class NormalizationRules:
    dates: bool = True
    heading_punctuation: bool = True
    chinese_punctuation: bool = True


@dataclass
class ProtectionRules:
    tables: bool = True
    drawings: bool = True
    textboxes: bool = True
    footnotes: bool = True
    endnotes: bool = True
    complex_fields: bool = True
    revisions: bool = True
    comments: bool = True


@dataclass
class TableRules:
    enabled: bool = False
    body_font_role: str = "body"
    header_font_role: str = "hei"
    body_size_pt: float = 10.5
    header_size_pt: float = 10.5
    minimum_size_pt: float = 8.0
    line_spacing_pt: float = 15.0
    header_bold: bool = False
    repeat_header: bool = True
    preserve_single_cell: bool = True
    dense_column_threshold: int = 5
    dense_cell_chars: int = 80


@dataclass
class FormatProfile:
    schema_version: int
    profile_id: str
    profile_version: str
    name: str
    readonly: bool
    basis: str
    page: PageSettings
    fonts: Dict[str, FontRule]
    styles: Dict[str, StyleRule]
    numbering: Dict[str, str]
    normalization: NormalizationRules
    protection: ProtectionRules
    tables: TableRules = field(default_factory=TableRules)
    supported_document_types: List[str] = field(default_factory=list)
    template_source: Dict = field(default_factory=dict)

    def style_for(self, role):
        key = role.value if isinstance(role, ParagraphRole) else str(role)
        return self.styles.get(key)

    def font_for_style(self, style):
        return self.fonts[style.font_role]


class ProfileValidationError(ValueError):
    pass


def _require_number(mapping, key, minimum=None, maximum=None):
    value = mapping.get(key)
    if not isinstance(value, (int, float)):
        raise ProfileValidationError("%s 必须是数字" % key)
    if minimum is not None and value < minimum:
        raise ProfileValidationError("%s 小于允许值" % key)
    if maximum is not None and value > maximum:
        raise ProfileValidationError("%s 大于允许值" % key)
    return value


def validate_profile_dict(data):
    required = ["schema_version", "profile_id", "profile_version", "name", "page", "fonts", "styles"]
    for key in required:
        if key not in data:
            raise ProfileValidationError("缺少字段：%s" % key)
    if data["schema_version"] not in (1, 2):
        raise ProfileValidationError("不支持的方案结构版本")
    if "template_source" in data and not isinstance(data["template_source"], dict):
        raise ProfileValidationError("template_source 必须是对象")
    if not isinstance(data["profile_id"], str) or not data["profile_id"].strip():
        raise ProfileValidationError("profile_id 无效")
    page = data["page"]
    for key in ["width_mm", "height_mm"]:
        _require_number(page, key, 100, 500)
    for key in ["margin_top_mm", "margin_bottom_mm", "margin_left_mm", "margin_right_mm"]:
        _require_number(page, key, 0, 100)
    _require_number(page, "lines_per_page", 1, 100)
    _require_number(page, "chars_per_line", 1, 200)
    _require_number(page, "line_pitch_twips", 100, 2000)
    for font_key, font in data["fonts"].items():
        if not font.get("family") or not font.get("fallback"):
            raise ProfileValidationError("字体映射 %s 无效" % font_key)
        candidates = font.get("installed_candidates", [])
        if not isinstance(candidates, list) or not all(isinstance(item, str) and item.strip() for item in candidates):
            raise ProfileValidationError("字体映射 %s 的本机候选列表无效" % font_key)
        axes = font.get("axes", {})
        if not isinstance(axes, dict) or not all(isinstance(tag, str) and len(tag) == 4 and isinstance(value, (int, float)) for tag, value in axes.items()):
            raise ProfileValidationError("字体映射 %s 的可变字体轴设置无效" % font_key)
        embedding_mode = font.get("embedding_mode", "")
        if data["schema_version"] == 2 and embedding_mode not in ("none", "subset", "full"):
            raise ProfileValidationError("字体映射 %s 的嵌入模式无效" % font_key)
        if data["schema_version"] == 1 and embedding_mode not in ("", "none", "subset", "full"):
            raise ProfileValidationError("字体映射 %s 的嵌入模式无效" % font_key)
        for flag in ("required", "editable_required", "licensed"):
            if flag in font and not isinstance(font[flag], bool):
                raise ProfileValidationError("字体映射 %s 的 %s 必须是布尔值" % (font_key, flag))
        charset = str(font.get("expected_charset", "")).upper()
        if charset not in ("", "GBK"):
            raise ProfileValidationError("字体映射 %s 的字符集无效" % font_key)
        fallback_role = font.get("fallback_role", "")
        if fallback_role and (not isinstance(fallback_role, str) or fallback_role not in data["fonts"]):
            raise ProfileValidationError("字体映射 %s 的备用角色无效" % font_key)
        licensed_role = font.get("licensed_role", "")
        if licensed_role and licensed_role not in ("title", "body", "hei", "kai", "page_number"):
            raise ProfileValidationError("字体映射 %s 的授权字体来源角色无效" % font_key)
    valid_roles = set(role.value for role in ParagraphRole)
    for role, style in data["styles"].items():
        if role not in valid_roles:
            raise ProfileValidationError("未知段落角色：%s" % role)
        if style.get("font_role") not in data["fonts"]:
            raise ProfileValidationError("角色 %s 引用了未知字体" % role)
        _require_number(style, "size_pt", 5, 72)
        line_spacing_mode = style.get("line_spacing_mode", "exact")
        if line_spacing_mode not in ("exact", "single", "one_and_half", "double", "multiple"):
            raise ProfileValidationError("角色 %s 的行距类型无效" % role)
        if line_spacing_mode == "exact" and "line_spacing_pt" in style:
            _require_number(style, "line_spacing_pt", 5, 100)
        else:
            multiple = style.get("line_spacing_multiple", 1.0)
            if not isinstance(multiple, (int, float)) or not 0.5 <= multiple <= 5:
                raise ProfileValidationError("角色 %s 的倍数行距无效" % role)
        if style.get("alignment") not in ("left", "center", "right", "justify"):
            raise ProfileValidationError("角色 %s 的对齐方式无效" % role)
    table_rules = data.get("tables", {})
    if not isinstance(table_rules, dict):
        raise ProfileValidationError("表格规则必须是对象")
    for flag in ("enabled", "header_bold", "repeat_header", "preserve_single_cell"):
        if flag in table_rules and not isinstance(table_rules[flag], bool):
            raise ProfileValidationError("表格规则 %s 必须是布尔值" % flag)
    for role_key in ("body_font_role", "header_font_role"):
        if role_key in table_rules and table_rules[role_key] not in data["fonts"]:
            raise ProfileValidationError("表格规则 %s 引用了未知字体角色" % role_key)
    for key in ("body_size_pt", "header_size_pt", "minimum_size_pt", "line_spacing_pt"):
        if key in table_rules:
            _require_number(table_rules, key, 5, 30)
    for key in ("dense_column_threshold", "dense_cell_chars"):
        if key in table_rules:
            _require_number(table_rules, key, 1, 1000)
    return data


def profile_from_dict(data):
    validate_profile_dict(data)
    page = PageSettings(**data["page"])
    fonts = {key: FontRule(**value) for key, value in data["fonts"].items()}
    styles = {key: StyleRule(**value) for key, value in data["styles"].items()}
    normalization = NormalizationRules(**data.get("normalization", {}))
    protection = ProtectionRules(**data.get("protection", {}))
    tables = TableRules(**data.get("tables", {}))
    return FormatProfile(
        schema_version=data["schema_version"],
        profile_id=data["profile_id"],
        profile_version=data["profile_version"],
        name=data["name"],
        readonly=bool(data.get("readonly", False)),
        basis=data.get("basis", ""),
        page=page,
        fonts=fonts,
        styles=styles,
        numbering=data.get("numbering", {}),
        normalization=normalization,
        protection=protection,
        tables=tables,
        supported_document_types=list(data.get("supported_document_types", [])),
        template_source=dict(data.get("template_source", {})),
    )


def load_profile(path):
    path = Path(path)
    with path.open("r", encoding="utf-8") as handle:
        return profile_from_dict(json.load(handle))


def _primary_builtin_profile_path():
    licensed_manifest = licensed_font_pack_root() / "licensed-fonts-manifest.json"
    if licensed_manifest.is_file():
        return asset_path("profiles", "gbt9704_2012_founder_gbk_v2.json")
    return asset_path("profiles", "gbt9704_2012_body_v1.json")


def load_network_college_profile():
    """Build the default unit profile from the supplied format guide image."""

    profile = deepcopy(load_profile(_primary_builtin_profile_path()))
    profile.profile_id = "network_college_text_v1"
    profile.profile_version = "1.0.0"
    profile.name = "网络学院文本材料格式规范（默认）"
    profile.readonly = True
    profile.basis = "用户提供的《网络学院文本材料格式规范》：常规页边距、固定30磅行距、四级标题均首行缩进2字符"
    profile.supported_document_types = [
        "通知",
        "请示",
        "报告",
        "函",
        "纪要",
        "通用材料",
    ]
    profile.page = PageSettings(
        width_mm=210.0,
        height_mm=297.0,
        margin_top_mm=25.4,
        margin_bottom_mm=25.4,
        margin_left_mm=25.4,
        margin_right_mm=25.4,
        lines_per_page=23,
        chars_per_line=28,
        line_pitch_twips=600,
    )

    # The network-college guide explicitly requires 仿宋_GB2312, which is a
    # different font file from the 方正仿宋_GBK used by the GB/T profile.  A
    # private build contains the user-supplied GB2312 TTF in the supplemental
    # template-font pack.  Reference that exact file instead of inheriting the
    # GBK body role merely because this profile was cloned from the GB/T one.
    body_font_role = "body"
    licensed_root = licensed_font_pack_root()
    main_manifest = licensed_root / "licensed-fonts-manifest.json"
    template_manifest = licensed_root / "template-fonts" / "template-fonts-manifest.json"
    if template_manifest.is_file():
        try:
            template_data = json.loads(template_manifest.read_text(encoding="utf-8-sig"))
            candidates = [
                item
                for item in template_data.get("fonts", {}).values()
                if str(item.get("display_family") or "").replace(" ", "").replace("_", "").casefold()
                == "仿宋gb2312"
            ]
        except (OSError, ValueError, TypeError):
            candidates = []
        if len(candidates) == 1:
            item = candidates[0]
            filename = str(item.get("file", "")).strip()
            if filename:
                body_font_role = "network_body_gb2312"
                profile.fonts[body_font_role] = FontRule(
                    family="仿宋_GB2312",
                    fallback="FangSong",
                    asset="licensed/template-fonts/%s" % filename,
                    embedded_family="",
                    installed_candidates=[],
                    standard_name="网络学院正文指定字体：仿宋_GB2312",
                    axes={},
                    embedding_mode="full",
                    required=True,
                    editable_required=bool(item.get("editable_embedding", False)),
                    expected_charset="",
                    licensed=False,
                    licensed_role="",
                    fallback_role="fallback_open" if "fallback_open" in profile.fonts else "",
                )
    elif main_manifest.is_file():
        # A private font pack without the supplied GB2312 font must fail
        # visibly.  Falling back to the GBK body font would create a document
        # that looks plausible but violates the selected unit standard.
        body_font_role = "network_body_gb2312"
        profile.fonts[body_font_role] = FontRule(
            family="仿宋_GB2312",
            fallback="FangSong",
            asset="licensed/template-fonts/fangsong_gb2312.ttf",
            standard_name="网络学院正文指定字体：仿宋_GB2312",
            embedding_mode="full",
            required=True,
            editable_required=True,
            licensed=False,
            fallback_role="fallback_open" if "fallback_open" in profile.fonts else "",
        )

    style_values = {
        ParagraphRole.TITLE: ("title", 22.0, "center", 0.0, False),
        ParagraphRole.SUBTITLE: ("kai", 16.0, "center", 0.0, False),
        ParagraphRole.RECIPIENT: (body_font_role, 16.0, "left", 0.0, False),
        ParagraphRole.BODY: (body_font_role, 16.0, "justify", 2.0, False),
        ParagraphRole.HEADING_1: ("hei", 16.0, "left", 2.0, False),
        ParagraphRole.HEADING_2: ("kai", 16.0, "left", 2.0, False),
        ParagraphRole.HEADING_3: (body_font_role, 16.0, "left", 2.0, False),
        ParagraphRole.HEADING_4: (body_font_role, 16.0, "left", 2.0, False),
        ParagraphRole.ATTACHMENT: (body_font_role, 16.0, "left", 0.0, False),
        ParagraphRole.SIGNATURE: (body_font_role, 16.0, "center", 0.0, False),
        ParagraphRole.DATE: (body_font_role, 16.0, "center", 0.0, False),
        ParagraphRole.OTHER: (body_font_role, 16.0, "left", 0.0, False),
    }
    for role, (font_role, size_pt, alignment, first_line_chars, bold) in style_values.items():
        rule = profile.styles[role.value]
        rule.font_role = font_role
        rule.size_pt = size_pt
        rule.alignment = alignment
        rule.first_line_chars = first_line_chars
        rule.left_indent_chars = 0.0
        rule.right_indent_chars = 0.0
        rule.line_spacing_mode = "exact"
        rule.line_spacing_pt = 30.0
        rule.line_spacing_multiple = 1.0
        rule.space_before_pt = 0.0
        rule.space_after_pt = 0.0
        rule.bold = bold
    profile.numbering = {
        ParagraphRole.HEADING_1.value: "一、",
        ParagraphRole.HEADING_2.value: "（一）",
        ParagraphRole.HEADING_3.value: "1.",
        ParagraphRole.HEADING_4.value: "（1）",
    }
    profile.tables.enabled = True
    profile.tables.body_font_role = body_font_role
    profile.tables.header_font_role = "hei"
    profile.tables.body_size_pt = 10.5
    profile.tables.header_size_pt = 10.5
    profile.tables.minimum_size_pt = 8.0
    profile.tables.line_spacing_pt = 15.0
    profile.tables.header_bold = False
    profile.tables.repeat_header = True
    profile.tables.preserve_single_cell = True
    if body_font_role != "body":
        # Do not embed the inherited GBK body font into network-college
        # outputs when no paragraph or table uses it.  This avoids confusing
        # users who inspect the document font list and also reduces file size.
        profile.fonts.pop("body", None)
    return profile


def load_builtin_profiles():
    paths = (
        _primary_builtin_profile_path(),
        asset_path("profiles", "academic_document_v1.json"),
        asset_path("profiles", "legal_document_v1.json"),
    )
    return [load_network_college_profile()] + [load_profile(path) for path in paths]


def load_builtin_profile(profile_id=None):
    profiles = load_builtin_profiles()
    if profile_id:
        for profile in profiles:
            if profile.profile_id == profile_id:
                return profile
    return profiles[0]


def load_founder_profile():
    return load_profile(asset_path("profiles", "gbt9704_2012_founder_gbk_v2.json"))


def profile_to_dict(profile):
    return {
        "schema_version": profile.schema_version,
        "profile_id": profile.profile_id,
        "profile_version": profile.profile_version,
        "name": profile.name,
        "readonly": profile.readonly,
        "basis": profile.basis,
        "supported_document_types": list(profile.supported_document_types),
        "page": vars(profile.page).copy(),
        "fonts": {key: vars(value).copy() for key, value in profile.fonts.items()},
        "styles": {key: vars(value).copy() for key, value in profile.styles.items()},
        "numbering": dict(profile.numbering),
        "normalization": vars(profile.normalization).copy(),
        "protection": vars(profile.protection).copy(),
        "tables": vars(profile.tables).copy(),
        "template_source": dict(profile.template_source),
    }
