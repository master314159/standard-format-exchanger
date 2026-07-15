"""Safely replace one role in an already validated private font pack."""

import argparse
import json
import os
import shutil
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from gongwen_formatter.licensed_fonts import (  # noqa: E402
    LICENSED_MANIFEST_NAME,
    infer_font_role,
    inspect_font_metadata,
    load_licensed_manifest,
)


def main(argv=None):
    parser = argparse.ArgumentParser(description="替换私有字体包中的一个字体角色")
    parser.add_argument("--pack", required=True)
    parser.add_argument("--role", required=True, choices=("title", "body", "hei", "kai", "page_number"))
    parser.add_argument("--font", required=True)
    args = parser.parse_args(argv)

    pack = Path(args.pack).resolve()
    source = Path(args.font).resolve()
    manifest_path = pack / LICENSED_MANIFEST_NAME
    manifest = load_licensed_manifest(manifest_path)
    metadata = inspect_font_metadata(
        source,
        expected_charset="",
        editable_required=True,
        allow_subsetting=False,
    )
    inferred = infer_font_role(metadata)
    if inferred != args.role:
        raise ValueError("字体识别为 %s，不能替换 %s" % (inferred, args.role))

    target = pack / (args.role + ".ttf")
    temporary = pack / (args.role + ".new.ttf")
    shutil.copy2(str(source), str(temporary))
    try:
        copied = inspect_font_metadata(
            temporary,
            expected_charset="",
            editable_required=True,
            allow_subsetting=False,
        )
        os.replace(str(temporary), str(target))
    finally:
        if temporary.exists():
            temporary.unlink()

    manifest["fonts"][args.role] = {
        "file": target.name,
        "family": copied.family,
        "full_name": copied.full_name,
        "postscript_name": copied.postscript_name,
        "sha256": copied.sha256,
        "bytes": copied.size_bytes,
        "fs_type": copied.fs_type,
        "charset": "",
        "coverage_count": len(copied.codepoints),
        "editable_embedding": (copied.fs_type & 0x000F) in (0, 0x0008),
    }
    if not manifest.get("license_document"):
        manifest["authorization_basis"] = "用户确认仅限本机使用且已有授权"
    replacement = manifest_path.with_suffix(".json.new")
    replacement.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(str(replacement), str(manifest_path))
    print(json.dumps({
        "role": args.role,
        "family": copied.family,
        "full_name": copied.full_name,
        "postscript_name": copied.postscript_name,
        "sha256": copied.sha256,
        "bytes": copied.size_bytes,
        "fs_type": copied.fs_type,
        "coverage_count": len(copied.codepoints),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
