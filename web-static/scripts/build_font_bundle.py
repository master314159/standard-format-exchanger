import argparse
import base64
import hashlib
import io
import json
import zipfile
from pathlib import Path

from fontTools.ttLib import TTFont


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def font_family(font):
    for name_id in (16, 1):
        for record in font["name"].names:
            if record.nameID == name_id:
                try:
                    value = record.toUnicode().strip()
                except Exception:
                    continue
                if value:
                    return value
    raise ValueError("无法读取字体家族名")


def localized_family(font, fallback):
    for name_id in (16, 1):
        for record in font["name"].names:
            if record.nameID != name_id:
                continue
            try:
                value = record.toUnicode().strip()
            except Exception:
                continue
            if value and any("\u4e00" <= char <= "\u9fff" for char in value):
                return value
    return fallback


def coverage_ranges(codepoints):
    ranges = []
    for codepoint in sorted(set(int(value) for value in codepoints)):
        if not ranges or codepoint > ranges[-1][1] + 1:
            ranges.append([codepoint, codepoint])
        else:
            ranges[-1][1] = codepoint
    return ranges


def compressed_archive_base64(path):
    buffer = io.BytesIO()
    info = zipfile.ZipInfo("font.ttf", date_time=(1980, 1, 1, 0, 0, 0))
    info.compress_type = zipfile.ZIP_DEFLATED
    info.external_attr = 0o600 << 16
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        archive.writestr(info, Path(path).read_bytes())
    return base64.b64encode(buffer.getvalue()).decode("ascii")


def font_payload(path, expected_sha=None, expected_family=None, prefer_localized_family=False):
    path = Path(path)
    actual_sha = sha256(path)
    if expected_sha and actual_sha.lower() != expected_sha.lower():
        raise ValueError("字体哈希不一致：%s" % path.name)
    font = TTFont(str(path), lazy=False, recalcBBoxes=False, recalcTimestamp=False)
    try:
        family = font_family(font)
        if expected_family and family != expected_family:
            raise ValueError("字体家族名不一致：%s" % path.name)
        display_family = localized_family(font, family) if prefer_localized_family else family
        codepoints = (font.getBestCmap() or {}).keys()
    finally:
        font.close()
    return {
        "family": family,
        "displayFamily": display_family,
        "fallback": "SimSun",
        "sha256": actual_sha,
        "coverageRanges": coverage_ranges(codepoints),
        "archiveBase64": compressed_archive_base64(path),
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--licensed-pack", required=True)
    parser.add_argument("--fallback-font", required=True)
    parser.add_argument("--template-font-manifest")
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    pack_root = Path(args.licensed_pack).resolve()
    manifest_path = pack_root / "licensed-fonts-manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if not manifest.get("private_use_only"):
        raise ValueError("仅允许使用私有授权字体包生成静态版本")
    fonts = {}
    role_names = {
        "title": "方正小标宋_GBK",
        "body": "方正仿宋_GBK",
        "hei": "黑体",
        "kai": "方正楷体_GB2312",
    }
    for role in ("title", "body", "hei", "kai"):
        item = manifest["fonts"][role]
        fonts[role] = font_payload(
            pack_root / item["file"],
            item["sha256"],
            item["family"],
            prefer_localized_family=(role == "kai"),
        )
        fonts[role]["displayFamily"] = role_names[role]
        fonts[role]["aliases"] = [role_names[role], item["family"]]
    fonts["fallback"] = font_payload(Path(args.fallback_font))
    if args.template_font_manifest:
        template_manifest_path = Path(args.template_font_manifest).resolve()
        template_manifest = json.loads(template_manifest_path.read_text(encoding="utf-8"))
        if not template_manifest.get("private_use_only"):
            raise ValueError("样稿字体清单必须标记为仅限私有使用")
        for key, item in template_manifest.get("fonts", {}).items():
            if not item.get("editable_embedding"):
                raise ValueError("样稿字体不允许可编辑嵌入：%s" % key)
            role = "template_" + key
            payload = font_payload(
                template_manifest_path.parent / item["file"],
                item["sha256"],
                item["family"],
            )
            payload["displayFamily"] = item.get("display_family") or payload["displayFamily"]
            payload["aliases"] = [payload["displayFamily"], item["family"], item.get("full_name"), item.get("postscript_name")]
            fonts[role] = payload
    bundle = {
        "ready": True,
        "version": "1.3.5",
        "privateUseOnly": True,
        "manifestSha256": sha256(manifest_path),
        "fonts": fonts,
    }
    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(
        "window.GONGWEN_PRIVATE_FONTS=" + json.dumps(bundle, ensure_ascii=False, separators=(",", ":")) + ";\n",
        encoding="utf-8",
    )
    print(json.dumps({
        "output": str(output),
        "bytes": output.stat().st_size,
        "fonts": {role: {"family": item["family"], "sha256": item["sha256"]} for role, item in fonts.items()},
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
