import copy
import json
import re
from dataclasses import dataclass

from .font_embedder import installed_font_families, resolve_font_asset
from .resources import asset_path, licensed_font_pack_root, user_data_root


COMMON_FONTS_BY_CATEGORY = {
    "title": ("方正小标宋简体", "小标宋体", "华文中宋", "宋体", "黑体", "微软雅黑"),
    "body": ("方正仿宋简体", "仿宋_GB2312", "仿宋", "宋体", "微软雅黑", "等线"),
    "heading_1": ("方正黑体_GBK", "黑体", "微软雅黑", "等线", "宋体"),
    "heading_2": ("方正楷体_GBK", "楷体_GB2312", "楷体", "华文楷体", "宋体"),
}


@dataclass
class FontChoice:
    label: str
    family: str
    config: dict
    availability: str


def _name_key(value):
    key = re.sub(r"[\s_\-]+", "", str(value or "")).casefold()
    aliases = {
        "simhei": "黑体",
        "simsun": "宋体",
        "fangsong": "仿宋",
        "fangsonggb2312": "仿宋gb2312",
        "kaiti": "楷体",
        "kaitigb2312": "楷体gb2312",
        "microsoftyahei": "微软雅黑",
    }
    return aliases.get(key, key)


def _is_installed(family, installed):
    wanted = _name_key(family)
    return any(_name_key(item) == wanted for item in installed)


def _embedded_status(asset):
    normalized = str(asset or "").replace("\\", "/")
    if normalized.startswith("licensed/"):
        return "已内置"
    if normalized and (user_data_root() / "fonts" / normalized).is_file():
        return "已导入"
    return "已内置·开源"


def system_font_config(current, family):
    config = copy.deepcopy(current)
    config.update(
        {
            "family": family,
            "asset": "",
            "embedded_family": "",
            "installed_candidates": [],
            "standard_name": "用户选择的常用字体；不随文档嵌入时依赖本机安装",
            "axes": {},
            "embedding_mode": "none",
            "required": False,
            "editable_required": False,
            "expected_charset": "",
            "licensed": False,
            "licensed_role": "",
            "fallback_role": "",
        }
    )
    return config


def _packaged_font_rules():
    """Yield fonts bundled with the app, regardless of the active profile."""
    profile_path = asset_path("profiles", "gbt9704_2012_founder_gbk_v2.json")
    if profile_path.is_file():
        try:
            data = json.loads(profile_path.read_text(encoding="utf-8"))
            for role, rule in data.get("fonts", {}).items():
                yield role, copy.deepcopy(rule)
        except (OSError, ValueError, TypeError):
            pass

    manifest_path = licensed_font_pack_root() / "template-fonts" / "template-fonts-manifest.json"
    if not manifest_path.is_file():
        return
    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, ValueError, TypeError):
        return
    for key, entry in manifest.get("fonts", {}).items():
        filename = str(entry.get("file", "")).strip()
        family = str(entry.get("display_family") or entry.get("family") or "").strip()
        if _name_key(family) == _name_key("仿宋_GB2312"):
            family = "仿宋_GB2312"
        if not filename or not family:
            continue
        yield "template_%s" % key, {
            "family": family,
            "fallback": "FangSong",
            "asset": "licensed/template-fonts/%s" % filename,
            "embedded_family": "",
            "standard_name": "标准样稿补充内置字体",
            "installed_candidates": [],
            "axes": {},
            "embedding_mode": "full",
            "required": True,
            "editable_required": bool(entry.get("editable_embedding", False)),
            "expected_charset": "",
            "licensed": False,
            "licensed_role": "",
            "fallback_role": "",
        }


def build_font_choices(fonts, target_role, category, installed=None):
    installed = set(installed_font_families() if installed is None else installed)
    current = copy.deepcopy(fonts[target_role])
    choices = []
    seen = set()

    def add(choice):
        key = _name_key(choice.family)
        if not key or key in seen:
            return
        seen.add(key)
        choices.append(choice)

    # Every actual embedded/imported font in the selected scheme is available
    # for another role too. licensed_role keeps manifest validation tied to the
    # source font rather than to the destination paragraph role.
    packaged = list(fonts.items()) + list(_packaged_font_rules())
    for source_role, source_rule in packaged:
        asset = str(source_rule.get("asset", ""))
        mode = str(source_rule.get("embedding_mode", ""))
        if not asset or mode not in ("full", "subset") or not resolve_font_asset(asset).is_file():
            continue
        config = copy.deepcopy(source_rule)
        config["fallback"] = current.get("fallback", config.get("fallback", "SimSun"))
        if config.get("licensed"):
            config["licensed_role"] = config.get("licensed_role") or source_role
        status = _embedded_status(asset)
        family = str(config.get("family", "")).strip()
        display = "黑体（SimHei）" if family == "SimHei" else family
        add(FontChoice("[%s] %s" % (status, display), family, config, status))

    for family in COMMON_FONTS_BY_CATEGORY.get(category, COMMON_FONTS_BY_CATEGORY["body"]):
        installed_here = _is_installed(family, installed)
        status = "本机已安装·不内置" if installed_here else "未检测到·不内置"
        add(FontChoice("[%s] %s" % (status, family), family, system_font_config(current, family), status))

    current_family = str(current.get("family", "")).strip()
    if _name_key(current_family) not in seen:
        asset = str(current.get("asset", ""))
        if asset and resolve_font_asset(asset).is_file():
            status = _embedded_status(asset)
            config = copy.deepcopy(current)
            if config.get("licensed"):
                config["licensed_role"] = config.get("licensed_role") or target_role
        else:
            installed_here = _is_installed(current_family, installed)
            status = "本机已安装·不内置" if installed_here else "未检测到·不内置"
            config = system_font_config(current, current_family)
        choices.insert(0, FontChoice("[%s] %s" % (status, current_family), current_family, config, status))
    return choices


def resolve_font_choice(value, choices, current):
    value = str(value or "").strip()
    for choice in choices:
        if value == choice.label or _name_key(value) == _name_key(choice.family):
            return copy.deepcopy(choice.config)
    if not value:
        raise ValueError("字体名称不能为空")
    return system_font_config(current, value)
