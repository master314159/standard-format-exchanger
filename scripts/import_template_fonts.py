import argparse
import json
import re
import shutil
import sys
from pathlib import Path


PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT / "src"))

from gongwen_formatter.licensed_fonts import inspect_font_metadata, sha256_path  # noqa: E402


def safe_key(value):
    key = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(value or "")).strip("_.-").lower()
    return key or "template_font"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", required=True)
    parser.add_argument("--destination", required=True)
    args = parser.parse_args()
    source = Path(args.source).resolve()
    destination = Path(args.destination).resolve()
    if not source.is_dir():
        raise ValueError("模板字体目录不存在")
    alias_path = source / "template-font-aliases.json"
    aliases = json.loads(alias_path.read_text(encoding="utf-8-sig")) if alias_path.is_file() else {}
    if not isinstance(aliases, dict):
        raise ValueError("模板字体别名清单无效")
    candidates = sorted(set(list(source.glob("*.ttf")) + list(source.glob("*.TTF"))))
    if not candidates:
        raise ValueError("模板字体目录没有 TTF 文件")
    if destination.exists():
        shutil.rmtree(str(destination))
    destination.mkdir(parents=True)
    entries = {}
    for candidate in candidates:
        metadata = inspect_font_metadata(candidate, editable_required=True, allow_subsetting=False)
        key = safe_key(metadata.postscript_name)
        if key in entries:
            raise ValueError("模板字体角色重复：%s" % key)
        target = destination / (key + ".ttf")
        shutil.copy2(str(candidate), str(target))
        display_family = str(aliases.get(candidate.name) or metadata.family)
        entries[key] = {
            "file": target.name,
            "display_family": display_family,
            "family": metadata.family,
            "full_name": metadata.full_name,
            "postscript_name": metadata.postscript_name,
            "sha256": metadata.sha256,
            "bytes": metadata.size_bytes,
            "fs_type": metadata.fs_type,
            "editable_embedding": True,
        }
    manifest = {
        "schema_version": 1,
        "pack_id": "standard_template_fonts_private_v1",
        "private_use_only": True,
        "fonts": entries,
    }
    manifest_path = destination / "template-fonts-manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"manifest": str(manifest_path), "sha256": sha256_path(manifest_path), "fonts": entries}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

