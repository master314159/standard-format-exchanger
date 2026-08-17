import hashlib
import json
import re
import shutil
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Dict, Iterable, Optional, Set


LICENSED_FONT_ROLES = ("title", "body", "hei", "kai", "page_number")
REQUIRED_LICENSED_FONT_ROLES = ("title", "body", "hei", "kai")
LICENSED_MANIFEST_NAME = "licensed-fonts-manifest.json"


class LicensedFontError(ValueError):
    pass


@dataclass(frozen=True)
class FontMetadata:
    path: Path
    family: str
    full_name: str
    postscript_name: str
    sha256: str
    size_bytes: int
    fs_type: int
    codepoints: frozenset


def sha256_path(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


@lru_cache(maxsize=1)
def gbk_codepoints():
    codepoints = set(range(0x20, 0x7F))
    for lead in range(0x81, 0xFF):
        for trail in range(0x40, 0xFF):
            if trail == 0x7F:
                continue
            try:
                value = bytes((lead, trail)).decode("gbk")
            except UnicodeDecodeError:
                continue
            if len(value) == 1:
                codepoints.add(ord(value))
    return frozenset(codepoints)


def _font_names(font, name_id):
    values = []
    if "name" not in font:
        return values
    for record in font["name"].names:
        if record.nameID != name_id:
            continue
        try:
            value = record.toUnicode().strip()
        except Exception:
            continue
        if value and value not in values:
            values.append(value)
    return values


def _first_name(font, preferred_ids):
    for name_id in preferred_ids:
        values = _font_names(font, name_id)
        if values:
            return values[0]
    return ""


def _validate_embedding_permission(fs_type, editable_required, allow_subsetting):
    embedding_level = fs_type & 0x000F
    if embedding_level == 0x0002:
        raise LicensedFontError("字体许可位禁止嵌入（restricted-license embedding）")
    if editable_required and embedding_level == 0x0004:
        raise LicensedFontError("字体只允许预览/打印嵌入，不允许继续编辑")
    if editable_required and embedding_level not in (0, 0x0008):
        raise LicensedFontError("字体许可位未明确允许可编辑嵌入")
    if allow_subsetting and (fs_type & 0x0100):
        raise LicensedFontError("字体许可位禁止子集化")
    if fs_type & 0x0200:
        raise LicensedFontError("字体只允许位图嵌入")


def inspect_font_metadata(
    path,
    expected_charset="",
    editable_required=False,
    allow_subsetting=False,
    required_codepoints=None,
):
    from fontTools.ttLib import TTFont

    path = Path(path).resolve()
    if path.suffix.lower() != ".ttf":
        raise LicensedFontError("完整可编辑字体必须是独立 TTF 文件")
    if not path.is_file():
        raise LicensedFontError("字体文件不存在：%s" % path)
    if path.stat().st_size > 100 * 1024 * 1024:
        raise LicensedFontError("字体文件超过 100 MB")

    try:
        font = TTFont(str(path), lazy=False, recalcBBoxes=False, recalcTimestamp=False)
    except Exception as exc:
        raise LicensedFontError("无法读取字体：%s" % exc)
    try:
        if font.sfntVersion == "OTTO" or "glyf" not in font:
            raise LicensedFontError("字体不是 WPS 兼容的 TrueType glyf 轮廓")
        if "fvar" in font:
            raise LicensedFontError("不接受可变字体，请提供静态 GBK TTF")
        family = _first_name(font, (16, 1))
        full_name = _first_name(font, (4, 1, 16))
        postscript_name = _first_name(font, (6,))
        if not family or not postscript_name:
            raise LicensedFontError("字体缺少家族名或 PostScript 名")
        fs_type = int(font["OS/2"].fsType or 0) if "OS/2" in font else 0
        _validate_embedding_permission(fs_type, editable_required, allow_subsetting)
        cmap = font.getBestCmap() or {}
        coverage = frozenset(int(value) for value in cmap.keys())
        required = required_codepoints
        if required is None and str(expected_charset).upper() == "GBK":
            required = gbk_codepoints()
        if required:
            missing = sorted(set(required) - set(coverage))
            if missing:
                preview = "、".join("U+%04X" % value for value in missing[:12])
                raise LicensedFontError("字体未完整覆盖 %s，缺少 %d 个字符（%s）" % (expected_charset or "要求字符", len(missing), preview))
        return FontMetadata(
            path=path,
            family=family,
            full_name=full_name or family,
            postscript_name=postscript_name,
            sha256=sha256_path(path),
            size_bytes=path.stat().st_size,
            fs_type=fs_type,
            codepoints=coverage,
        )
    finally:
        font.close()


def _name_key(value):
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", str(value or "").casefold())


def infer_font_role(metadata):
    value = _name_key(" ".join((metadata.family, metadata.full_name, metadata.postscript_name)))
    patterns = (
        ("title", ("小标宋", "xiaobiaosong", "fzxbs")),
        ("body", ("仿宋", "fangsong", "fzfs")),
        ("page_number", ("书宋", "shusong", "fzss")),
        ("kai", ("楷体", "kaiti", "fzkai", "fzkt")),
        ("hei", ("黑体", "heiti", "simhei", "fzhei", "fzht")),
    )
    matches = [role for role, aliases in patterns if any(alias in value for alias in aliases)]
    if len(matches) != 1:
        raise LicensedFontError("无法唯一识别字体角色：%s（%s）" % (metadata.family, metadata.postscript_name))
    return matches[0]


def load_licensed_manifest(path):
    path = Path(path)
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        raise LicensedFontError("授权字体清单无法读取：%s" % exc)
    if data.get("schema_version") != 1 or data.get("pack_id") != "office_fonts_private_v1":
        raise LicensedFontError("授权字体清单类型或版本无效")
    fonts = data.get("fonts")
    if not isinstance(fonts, dict) or not set(REQUIRED_LICENSED_FONT_ROLES).issubset(fonts) or not set(fonts).issubset(LICENSED_FONT_ROLES):
        raise LicensedFontError("授权字体清单必须包含标题、正文、黑体和楷体四个角色")
    license_entry = data.get("license_document")
    if license_entry:
        relative = Path(str(license_entry.get("file", "")))
        if relative.is_absolute() or ".." in relative.parts:
            raise LicensedFontError("授权说明路径无效")
        license_path = path.parent / relative
        if not license_path.is_file() or sha256_path(license_path) != license_entry.get("sha256"):
            raise LicensedFontError("授权说明文件缺失或哈希不一致")
    elif not data.get("authorization_basis"):
        raise LicensedFontError("授权字体清单缺少授权依据")
    return data


def validate_manifest_font(asset_path, role, editable_required=True, expected_charset=""):
    asset_path = Path(asset_path).resolve()
    manifest_path = asset_path.parent / LICENSED_MANIFEST_NAME
    manifest = load_licensed_manifest(manifest_path)
    entry = manifest["fonts"].get(role, {})
    if entry.get("file") != asset_path.name:
        raise LicensedFontError("授权字体清单中的文件映射不一致：%s" % role)
    metadata = inspect_font_metadata(
        asset_path,
        expected_charset=expected_charset,
        editable_required=editable_required,
        allow_subsetting=False,
    )
    checks = {
        "family": metadata.family,
        "postscript_name": metadata.postscript_name,
        "sha256": metadata.sha256,
        "fs_type": metadata.fs_type,
        "bytes": metadata.size_bytes,
    }
    for key, actual in checks.items():
        if entry.get(key) != actual:
            raise LicensedFontError("授权字体 %s 的 %s 与清单不一致" % (role, key))
    return metadata, manifest, sha256_path(manifest_path)


def validate_template_manifest_font(asset_path, editable_required=True, expected_charset=""):
    """Validate a supplemental exact-match font against its private manifest."""

    asset_path = Path(asset_path).resolve()
    manifest_path = asset_path.parent / "template-fonts-manifest.json"
    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        raise LicensedFontError("样稿字体清单无法读取：%s" % exc)
    if manifest.get("schema_version") != 1 or not manifest.get("private_use_only"):
        raise LicensedFontError("样稿字体清单类型或版本无效")
    matches = [
        entry
        for entry in manifest.get("fonts", {}).values()
        if entry.get("file") == asset_path.name
    ]
    if len(matches) != 1:
        raise LicensedFontError("样稿字体清单中的文件映射不唯一：%s" % asset_path.name)
    entry = matches[0]
    if editable_required and not entry.get("editable_embedding"):
        raise LicensedFontError("样稿字体不允许可编辑嵌入：%s" % asset_path.name)
    metadata = inspect_font_metadata(
        asset_path,
        expected_charset=expected_charset,
        editable_required=editable_required,
        allow_subsetting=False,
    )
    checks = {
        "family": metadata.family,
        "postscript_name": metadata.postscript_name,
        "sha256": metadata.sha256,
        "fs_type": metadata.fs_type,
        "bytes": metadata.size_bytes,
    }
    for key, actual in checks.items():
        if entry.get(key) != actual:
            raise LicensedFontError("样稿字体 %s 的 %s 与清单不一致" % (asset_path.name, key))
    return metadata, manifest, sha256_path(manifest_path)


def import_licensed_font_pack(
    source_dir,
    license_document,
    destination,
    required_codepoints=None,
    role_overrides=None,
    expected_charset="",
):
    source_dir = Path(source_dir).resolve()
    license_document = Path(license_document).resolve() if license_document else None
    destination = Path(destination).resolve()
    if not source_dir.is_dir():
        raise LicensedFontError("授权字体目录不存在")
    if license_document is not None and not license_document.is_file():
        raise LicensedFontError("授权说明文件不存在")
    if destination.exists() and any(destination.iterdir()):
        raise LicensedFontError("授权字体暂存目录必须为空")
    destination.mkdir(parents=True, exist_ok=True)

    candidates = sorted(list(source_dir.glob("*.ttf")) + list(source_dir.glob("*.TTF")))
    candidates = sorted(set(path.resolve() for path in candidates), key=lambda path: path.name.casefold())
    if len(candidates) < len(REQUIRED_LICENSED_FONT_ROLES):
        raise LicensedFontError("授权字体目录至少需要标题、正文、黑体和楷体四个 TTF 文件")
    role_overrides = dict(role_overrides or {})
    choices = {}
    for path in candidates:
        metadata = inspect_font_metadata(
            path,
            expected_charset=expected_charset,
            editable_required=False,
            allow_subsetting=False,
            required_codepoints=required_codepoints,
        )
        try:
            role = role_overrides.get(path.name) or infer_font_role(metadata)
        except LicensedFontError:
            continue
        if role not in LICENSED_FONT_ROLES:
            raise LicensedFontError("未知字体角色：%s" % role)
        embedding_level = metadata.fs_type & 0x000F
        score = (
            len(metadata.codepoints),
            1 if embedding_level in (0, 0x0008) else 0,
            1 if ("FZ" in metadata.postscript_name.upper() or "方正" in metadata.family) else 0,
        )
        choices.setdefault(role, []).append((score, path, metadata))
    selected = {}
    metadata_by_role = {}
    for role, items in choices.items():
        _score, path, metadata = sorted(items, key=lambda item: item[0], reverse=True)[0]
        selected[role] = path
        metadata_by_role[role] = metadata
    missing_roles = [role for role in REQUIRED_LICENSED_FONT_ROLES if role not in selected]
    if missing_roles:
        raise LicensedFontError("缺少字体角色：%s" % "、".join(missing_roles))
    families = [metadata_by_role[role].family for role in selected]
    if len({_name_key(value) for value in families}) != len(families):
        raise LicensedFontError("五款授权字体的家族名不能重复")

    font_entries = {}
    for role in LICENSED_FONT_ROLES:
        if role not in selected:
            continue
        source = selected[role]
        target = destination / (role + ".ttf")
        shutil.copy2(str(source), str(target))
        metadata = inspect_font_metadata(
            target,
            expected_charset=expected_charset,
            editable_required=False,
            allow_subsetting=False,
            required_codepoints=required_codepoints,
        )
        font_entries[role] = {
            "file": target.name,
            "family": metadata.family,
            "full_name": metadata.full_name,
            "postscript_name": metadata.postscript_name,
            "sha256": metadata.sha256,
            "bytes": metadata.size_bytes,
            "fs_type": metadata.fs_type,
            "charset": expected_charset,
            "coverage_count": len(metadata.codepoints),
            "editable_embedding": (metadata.fs_type & 0x000F) in (0, 0x0008),
        }

    license_entry = None
    if license_document is not None:
        license_dir = destination / "license"
        license_dir.mkdir(parents=True, exist_ok=True)
        license_target = license_dir / license_document.name
        shutil.copy2(str(license_document), str(license_target))
        license_entry = {
            "file": "license/%s" % license_target.name,
            "sha256": sha256_path(license_target),
        }
    manifest = {
        "schema_version": 1,
        "pack_id": "office_fonts_private_v1",
        "private_use_only": True,
        "authorization_basis": "用户确认仅限本机使用且已有授权",
        "license_document": license_entry,
        "fonts": font_entries,
    }
    manifest_path = destination / LICENSED_MANIFEST_NAME
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest_path
