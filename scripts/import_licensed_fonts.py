"""Validate and stage a private licensed-font pack for the portable build."""

import argparse
import json
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from gongwen_formatter.licensed_fonts import import_licensed_font_pack, load_licensed_manifest  # noqa: E402


def main(argv=None):
    parser = argparse.ArgumentParser(description="导入本机已获授权的公文字体")
    parser.add_argument("--source", required=True, help="包含授权 TTF 的目录")
    parser.add_argument("--destination", required=True, help="私有构建暂存目录（必须为空）")
    parser.add_argument("--license", help="可选的授权说明文件")
    args = parser.parse_args(argv)
    manifest_path = import_licensed_font_pack(
        args.source,
        args.license,
        args.destination,
        expected_charset="",
    )
    manifest = load_licensed_manifest(manifest_path)
    print(
        json.dumps(
            {
                "manifest": str(manifest_path),
                "fonts": {
                    role: {
                        "family": item["family"],
                        "postscript_name": item["postscript_name"],
                        "editable_embedding": item["editable_embedding"],
                        "coverage_count": item["coverage_count"],
                    }
                    for role, item in manifest["fonts"].items()
                },
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
