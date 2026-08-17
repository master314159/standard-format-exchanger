import hashlib
import io
import os
import re
import sys
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

from lxml import etree

from .licensed_fonts import (
    inspect_font_metadata,
    validate_manifest_font,
    validate_template_manifest_font,
)
from .models import Finding, Severity
from .resources import asset_path, licensed_font_pack_root, user_data_root
from .security import parse_xml_safely


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
FONT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
FONT_TABLE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
OBFUSCATED_FONT_TYPE = "application/vnd.openxmlformats-officedocument.obfuscatedFont"


@dataclass
class FontPlanEntry:
    role: str
    family: str
    fallback: str
    asset_path: Path
    should_embed: bool
    source: str
    standard_name: str = ""
    requested_family: str = ""
    axes: Dict[str, float] = field(default_factory=dict)
    embedding_mode: str = ""
    required: bool = False
    editable_required: bool = False
    expected_charset: str = ""
    licensed: bool = False
    fallback_role: str = ""
    sha256: str = ""
    postscript_name: str = ""
    fs_type: int = 0
    codepoints: frozenset = field(default_factory=frozenset)
    manifest_sha256: str = ""
    real_family: str = ""


def fonttools_available():
    try:
        import fontTools  # noqa: F401

        return True
    except ImportError:
        return False


def resolve_font_asset(asset_name):
    if not asset_name:
        return Path()
    candidate = Path(asset_name)
    if candidate.is_absolute() and candidate.is_file():
        return candidate
    user_candidate = user_data_root() / "fonts" / asset_name
    if user_candidate.is_file():
        return user_candidate
    normalized = str(asset_name).replace("\\", "/")
    if normalized.startswith("licensed/"):
        return licensed_font_pack_root() / normalized.split("/", 1)[1]
    return asset_path("fonts", asset_name)


def _font_name_key(value):
    return re.sub(r"[\s_\-]+", "", str(value or "")).casefold()


def _registry_font_names():
    if sys.platform != "win32":
        return set()
    try:
        import winreg
    except ImportError:
        return set()

    names = set()
    suffix = re.compile(r"\s*\((?:TrueType|OpenType|All res)\)\s*$", re.I)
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
                        display_name, _value, _kind = winreg.EnumValue(key, index)
                    except OSError:
                        break
                    index += 1
                    display_name = suffix.sub("", display_name).strip()
                    for family in display_name.split("&"):
                        family = family.strip()
                        if family:
                            names.add(family)
        except OSError:
            continue
    return names


def installed_font_families():
    """Return Windows font-family names for concise UI availability labels."""
    return _registry_font_names()


def resolve_installed_font(candidates, installed_families=None):
    installed = _registry_font_names() if installed_families is None else set(installed_families)
    installed_keys = {_font_name_key(name) for name in installed}
    for candidate in candidates:
        if _font_name_key(candidate) in installed_keys:
            return candidate
    return ""


def prepare_font_plan(profile, installed_families=None):
    plan = {}
    tools_ready = fonttools_available()
    for role, rule in profile.fonts.items():
        font_path = resolve_font_asset(rule.asset)
        mode = rule.embedding_mode or "legacy"
        metadata = None
        manifest_sha256 = ""
        codepoints = frozenset()
        if mode in ("full", "subset"):
            if not tools_ready:
                if rule.required:
                    raise ValueError("必需字体 %s 无法检查：程序未包含字体组件" % role)
                family = rule.fallback
                should_embed = False
                source = "fallback"
            elif not rule.asset or not font_path.is_file():
                if rule.required:
                    raise ValueError("缺少必需的内置字体：%s（%s）" % (role, font_path))
                family = rule.fallback
                should_embed = False
                source = "fallback"
            elif mode == "full":
                if rule.licensed:
                    metadata, _manifest, manifest_sha256 = validate_manifest_font(
                        font_path,
                        rule.licensed_role or role,
                        editable_required=rule.editable_required,
                        expected_charset=rule.expected_charset,
                    )
                elif str(rule.asset).replace("\\", "/").startswith("licensed/template-fonts/"):
                    metadata, _manifest, manifest_sha256 = validate_template_manifest_font(
                        font_path,
                        editable_required=rule.editable_required,
                        expected_charset=rule.expected_charset,
                    )
                else:
                    metadata = inspect_font_metadata(
                        font_path,
                        expected_charset=rule.expected_charset,
                        editable_required=rule.editable_required,
                        allow_subsetting=False,
                    )
                # Keep the exact display family requested by the scheme while
                # retaining metadata.family as the internal alias in
                # fontTable.xml.  This is required for 仿宋_GB2312: the TTF
                # internally reports FangSong_GB2312, but Word/WPS should show
                # the Chinese target name used by the unit standard.
                family = rule.family or metadata.family
                should_embed = True
                source = "licensed_full" if rule.licensed else "embedded_full"
                codepoints = metadata.codepoints
            else:
                family = rule.embedded_family or rule.family
                should_embed = True
                source = "embedded_subset"
                codepoints = _font_codepoints(font_path)
        elif mode == "none":
            candidates = [rule.family] + list(rule.installed_candidates)
            installed = resolve_installed_font(candidates, installed_families)
            if installed:
                family = installed
                should_embed = False
                source = "installed"
            elif rule.required:
                raise ValueError("未安装必需字体：%s" % role)
            else:
                family = rule.fallback
                should_embed = False
                source = "fallback"
        else:
            candidates = [rule.family] + list(rule.installed_candidates)
            installed = resolve_installed_font(candidates, installed_families)
            if installed:
                family = installed
                should_embed = False
                source = "installed"
            else:
                should_embed = tools_ready and bool(rule.asset) and font_path.is_file()
                if should_embed:
                    family = rule.embedded_family or rule.family
                    source = "embedded_subset"
                    codepoints = _font_codepoints(font_path)
                else:
                    family = rule.fallback
                    source = "fallback"
        plan[role] = FontPlanEntry(
            role,
            family,
            rule.fallback,
            font_path,
            should_embed,
            source,
            rule.standard_name,
            rule.family,
            dict(rule.axes),
            mode,
            rule.required,
            rule.editable_required,
            rule.expected_charset,
            rule.licensed,
            rule.fallback_role,
            metadata.sha256 if metadata else "",
            metadata.postscript_name if metadata else "",
            metadata.fs_type if metadata else 0,
            codepoints,
            manifest_sha256,
            metadata.family if metadata else family,
        )
    return plan


def _font_codepoints(font_path):
    from fontTools.ttLib import TTFont

    font = TTFont(str(font_path), lazy=False, recalcBBoxes=False, recalcTimestamp=False)
    try:
        return frozenset(int(value) for value in (font.getBestCmap() or {}).keys())
    finally:
        font.close()


def font_family_map(plan):
    return {role: entry.family for role, entry in plan.items()}


def collect_document_text(docx_path):
    chars = set("—0123456789 ")
    with zipfile.ZipFile(str(docx_path), "r") as archive:
        for name in archive.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            root = parse_xml_safely(archive.read(name), name)
            for node in root.xpath(".//w:t | .//w:delText | .//w:instrText", namespaces={"w": W_NS}):
                if node.text:
                    chars.update(node.text)
    return "".join(sorted(chars))


def _read_embedding_permission(font):
    if "OS/2" not in font:
        return True
    fs_type = int(font["OS/2"].fsType or 0)
    # Bit 1 means restricted-license embedding. Bits 8/9 mean no subsetting/bitmap-only.
    if fs_type & 0x0002:
        return False
    if fs_type & 0x0100:
        return False
    return True


def _rename_subset_font(font, family, digest):
    if "name" not in font:
        return
    name_table = font["name"]
    postscript = "Gongwen%s%s" % (hashlib.sha1(family.encode("utf-8")).hexdigest()[:8], digest[:8])
    full_name = family
    unique = "%s;%s" % (family, digest[:16])
    records = {1: family, 2: "Regular", 3: unique, 4: full_name, 6: postscript}
    for name_id, value in records.items():
        for platform_id, encoding_id, language_id in ((3, 1, 0x409), (3, 1, 0x804)):
            name_table.setName(value, name_id, platform_id, encoding_id, language_id)


def subset_font_bytes(font_path, family, text, axes=None):
    from fontTools import subset
    from fontTools.ttLib import TTFont

    font = TTFont(str(font_path), recalcBBoxes=False, recalcTimestamp=False)
    if not _read_embedding_permission(font):
        font.close()
        raise ValueError("字体许可禁止子集嵌入")
    if axes and "fvar" in font:
        from fontTools.varLib.instancer import instantiateVariableFont

        instantiateVariableFont(font, axes, inplace=True, optimize=True)
    options = subset.Options()
    options.layout_features = ["*"]
    options.name_IDs = [0, 1, 2, 3, 4, 5, 6, 13, 14]
    options.name_legacy = True
    options.name_languages = ["*"]
    options.notdef_glyph = True
    options.recommended_glyphs = True
    options.retain_gids = False
    subsetter = subset.Subsetter(options=options)
    subsetter.populate(text=text)
    subsetter.subset(font)
    digest = hashlib.sha256((family + text).encode("utf-8")).hexdigest()
    _rename_subset_font(font, family, digest)
    output = io.BytesIO()
    font.save(output)
    font.close()
    return output.getvalue()


def obfuscate_font(font_bytes, font_key):
    data = bytearray(font_bytes)
    # ECMA-376 uses the 16 GUID bytes in reverse order, repeated over the
    # first 32 bytes. WPS and Word both reject the little-endian UUID layout.
    key = font_key.bytes[::-1]
    for index in range(min(32, len(data))):
        data[index] ^= key[index % 16]
    return bytes(data)


def _new_relationship_id(root):
    used = set(node.get("Id", "") for node in root)
    index = 1
    while "rId%d" % index in used:
        index += 1
    return "rId%d" % index


def _ensure_font_table(parts, save_subset_fonts=True):
    if "word/fontTable.xml" not in parts:
        root = etree.Element(etree.QName(W_NS, "fonts"), nsmap={"w": W_NS, "r": R_NS})
        parts["word/fontTable.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    if "word/_rels/fontTable.xml.rels" not in parts:
        root = etree.Element(etree.QName(REL_NS, "Relationships"), nsmap={None: REL_NS})
        parts["word/_rels/fontTable.xml.rels"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    doc_rels_name = "word/_rels/document.xml.rels"
    doc_rels = parse_xml_safely(parts[doc_rels_name], doc_rels_name)
    if not any(node.get("Type") == FONT_TABLE_REL_TYPE for node in doc_rels):
        rel = etree.SubElement(doc_rels, etree.QName(REL_NS, "Relationship"))
        rel.set("Id", _new_relationship_id(doc_rels))
        rel.set("Type", FONT_TABLE_REL_TYPE)
        rel.set("Target", "fontTable.xml")
        parts[doc_rels_name] = etree.tostring(doc_rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    ct_name = "[Content_Types].xml"
    content_types = parse_xml_safely(parts[ct_name], ct_name)
    if not any(node.get("Extension") == "odttf" for node in content_types):
        default = etree.SubElement(content_types, etree.QName(CT_NS, "Default"))
        default.set("Extension", "odttf")
        default.set("ContentType", OBFUSCATED_FONT_TYPE)
    if not any(node.get("PartName") == "/word/fontTable.xml" for node in content_types):
        override = etree.SubElement(content_types, etree.QName(CT_NS, "Override"))
        override.set("PartName", "/word/fontTable.xml")
        override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml")
    parts[ct_name] = etree.tostring(content_types, xml_declaration=True, encoding="UTF-8", standalone=True)

    settings_name = "word/settings.xml"
    if settings_name in parts:
        settings = parse_xml_safely(parts[settings_name], settings_name)
        insertion_index = len(settings)
        for index, child in enumerate(settings):
            if etree.QName(child).localname in ("documentProtection", "defaultTabStop", "compat", "rsids"):
                insertion_index = index
                break
        embed_setting = settings.find(etree.QName(W_NS, "embedTrueTypeFonts"))
        if embed_setting is None:
            settings.insert(insertion_index, etree.Element(etree.QName(W_NS, "embedTrueTypeFonts")))
            insertion_index += 1
        subset_setting = settings.find(etree.QName(W_NS, "saveSubsetFonts"))
        if save_subset_fonts and subset_setting is None:
            settings.insert(insertion_index, etree.Element(etree.QName(W_NS, "saveSubsetFonts")))
        elif not save_subset_fonts and subset_setting is not None:
            settings.remove(subset_setting)
        parts[settings_name] = etree.tostring(settings, xml_declaration=True, encoding="UTF-8", standalone=True)


def _append_font_table_entry(font_table, family, alternate, rel_id, font_key, subsetted):
    font = etree.SubElement(font_table, etree.QName(W_NS, "font"))
    font.set(etree.QName(W_NS, "name"), family)
    alt_name = etree.SubElement(font, etree.QName(W_NS, "altName"))
    alt_name.set(etree.QName(W_NS, "val"), alternate)
    charset = etree.SubElement(font, etree.QName(W_NS, "charset"))
    charset.set(etree.QName(W_NS, "val"), "86")
    family_node = etree.SubElement(font, etree.QName(W_NS, "family"))
    family_node.set(etree.QName(W_NS, "val"), "auto")
    pitch = etree.SubElement(font, etree.QName(W_NS, "pitch"))
    pitch.set(etree.QName(W_NS, "val"), "default")
    embed = etree.SubElement(font, etree.QName(W_NS, "embedRegular"))
    embed.set(etree.QName(R_NS, "id"), rel_id)
    embed.set(etree.QName(W_NS, "fontKey"), "{%s}" % str(font_key).upper())
    if subsetted:
        embed.set(etree.QName(W_NS, "subsetted"), "true")


def _add_font_to_parts(parts, family, fallback, font_data, index, subsetted=True, internal_family=""):
    font_table = parse_xml_safely(parts["word/fontTable.xml"], "word/fontTable.xml")
    rels = parse_xml_safely(parts["word/_rels/fontTable.xml.rels"], "word/_rels/fontTable.xml.rels")

    aliases = {family}
    if internal_family:
        aliases.add(internal_family)
    for node in list(font_table):
        if node.get(etree.QName(W_NS, "name")) in aliases:
            font_table.remove(node)

    rel_id = _new_relationship_id(rels)
    font_key = uuid.uuid4()
    part_name = "word/fonts/gongwen-font-%d.odttf" % index
    rel = etree.SubElement(rels, etree.QName(REL_NS, "Relationship"))
    rel.set("Id", rel_id)
    rel.set("Type", FONT_REL_TYPE)
    rel.set("Target", "fonts/gongwen-font-%d.odttf" % index)

    alternate = internal_family or fallback
    _append_font_table_entry(font_table, family, alternate, rel_id, font_key, subsetted)
    # Word 2003's DOCX compatibility component and older WPS releases may
    # resolve an embedded font by its internal family rather than the Chinese
    # display name written in w:rFonts.  Point both names at the same odttf;
    # the licensed TTF bytes remain completely unchanged.
    if internal_family and internal_family != family:
        _append_font_table_entry(font_table, internal_family, family, rel_id, font_key, subsetted)

    parts[part_name] = obfuscate_font(font_data, font_key)
    parts["word/fontTable.xml"] = etree.tostring(font_table, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/_rels/fontTable.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rewrite_zip(path, replacements):
    path = Path(path)
    fd, temporary = tempfile.mkstemp(prefix="font-embed-", suffix=".docx", dir=str(path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(str(path), "r") as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
            existing = set(source.namelist())
            for info in source.infolist():
                payload = replacements.get(info.filename)
                if payload is None:
                    payload = source.read(info.filename)
                target.writestr(info, payload)
            for name, payload in replacements.items():
                if name not in existing:
                    target.writestr(name, payload)
        os.replace(temporary, str(path))
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def embed_fonts(docx_path, plan):
    findings = []
    unique = {}
    for entry in plan.values():
        if entry.should_embed:
            unique[entry.family] = entry
        elif entry.source == "installed":
            target = "（%s）" % entry.standard_name if entry.standard_name else ""
            findings.append(
                Finding(
                    Severity.INFO,
                    "font_installed_used",
                    "字体角色 %s 使用本机字体：%s%s" % (entry.role, entry.family, target),
                    applied=True,
                )
            )
        else:
            findings.append(
                Finding(
                    Severity.WARNING,
                    "font_fallback",
                    "字体角色 %s 未嵌入，使用系统回退字体 %s" % (entry.role, entry.fallback),
                )
            )
    if not unique:
        return findings

    text = collect_document_text(docx_path)
    with zipfile.ZipFile(str(docx_path), "r") as archive:
        parts = {
            name: archive.read(name)
            for name in (
                "[Content_Types].xml",
                "word/_rels/document.xml.rels",
                "word/settings.xml",
                "word/fontTable.xml",
                "word/_rels/fontTable.xml.rels",
            )
            if name in archive.namelist()
        }
    if "word/_rels/document.xml.rels" not in parts:
        raise ValueError("DOCX 缺少 document.xml.rels")

    has_full_fonts = any(entry.embedding_mode == "full" for entry in unique.values())
    _ensure_font_table(parts, save_subset_fonts=not has_full_fonts)
    manifest_hashes = sorted(set(entry.manifest_sha256 for entry in unique.values() if entry.manifest_sha256))
    for manifest_hash in manifest_hashes:
        findings.append(
            Finding(
                Severity.INFO,
                "licensed_font_manifest_verified",
                "已验证内置授权字体清单：%s" % manifest_hash,
                applied=True,
            )
        )

    for index, (family, entry) in enumerate(sorted(unique.items()), start=1):
        try:
            if entry.embedding_mode == "full":
                font_data = entry.asset_path.read_bytes()
                _add_font_to_parts(
                    parts,
                    family,
                    entry.fallback,
                    font_data,
                    index,
                    subsetted=False,
                    internal_family=entry.real_family,
                )
                permission = "可编辑嵌入" if entry.editable_required else "按字体许可完整嵌入"
                family_description = family
                if entry.real_family and entry.real_family != family:
                    family_description += "（内部字体族 %s）" % entry.real_family
                findings.append(
                    Finding(
                        Severity.INFO,
                        "font_embedded_full",
                        "已完整嵌入字体：%s（%s，SHA-256 %s）" % (family_description, permission, entry.sha256),
                        applied=True,
                    )
                )
                if not entry.editable_required and (entry.fs_type & 0x000F) == 0x0004:
                    findings.append(
                        Finding(
                            Severity.WARNING,
                            "font_preview_print_only",
                            "字体 %s 的许可位仅允许预览/打印嵌入；在未安装该字体的电脑上继续编辑对应文字时可能回退" % family,
                        )
                    )
            else:
                font_data = subset_font_bytes(entry.asset_path, family, text, entry.axes)
                _add_font_to_parts(parts, family, entry.fallback, font_data, index, subsetted=True)
                findings.append(Finding(Severity.INFO, "font_embedded", "已嵌入字体子集：%s" % family, applied=True))
            if entry.source == "embedded_subset" and entry.requested_family and entry.requested_family != family:
                findings.append(
                    Finding(
                        Severity.WARNING,
                        "font_preferred_missing",
                        "本机未检测到目标字体 %s，已嵌入合法离线替代 %s；导入单位授权字体后将优先使用目标字体"
                        % (entry.requested_family, family),
                    )
                )
        except Exception as exc:
            if entry.required:
                raise ValueError("必需字体 %s 嵌入失败：%s" % (family, exc))
            findings.append(Finding(Severity.WARNING, "font_embed_failed", "字体 %s 嵌入失败：%s" % (family, exc)))
    _rewrite_zip(docx_path, parts)
    findings.append(
        Finding(
            Severity.INFO,
            "embedded_output_size",
            "字体嵌入后的 DOCX 大小为 %.1f MB" % (Path(docx_path).stat().st_size / 1024.0 / 1024.0),
            applied=True,
        )
    )
    return findings


def inspect_font_file(path):
    from fontTools.ttLib import TTFont

    font = TTFont(str(path), lazy=False)
    try:
        if not _read_embedding_permission(font):
            raise ValueError("字体许可不允许可编辑文档嵌入或子集化")
        family = ""
        if "name" in font:
            for record in font["name"].names:
                if record.nameID == 1:
                    try:
                        family = record.toUnicode().strip()
                    except Exception:
                        continue
                    if family:
                        break
        if not family:
            raise ValueError("无法识别字体家族名称")
        return family
    finally:
        font.close()
