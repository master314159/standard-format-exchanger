"""Verify that a DOCX contains the private full fonts byte-for-byte."""

import argparse
import hashlib
import json
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _decode(payload, font_key):
    data = bytearray(payload)
    key = uuid.UUID(font_key.strip("{}")) .bytes[::-1]
    for index in range(min(32, len(data))):
        data[index] ^= key[index % 16]
    return bytes(data)


def verify(docx_path, font_pack, template_font_manifest=None):
    manifest_path = font_pack / "licensed-fonts-manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    expected = {entry["family"]: entry for entry in manifest["fonts"].values()}
    if template_font_manifest:
        supplemental = json.loads(Path(template_font_manifest).read_text(encoding="utf-8"))
        for entry in supplemental.get("fonts", {}).values():
            expected[entry["family"]] = entry
    expected_by_sha = {entry["sha256"]: entry for entry in expected.values()}
    results = {}
    with zipfile.ZipFile(str(docx_path), "r") as archive:
        table = ElementTree.fromstring(archive.read("word/fontTable.xml"))
        rels = ElementTree.fromstring(archive.read("word/_rels/fontTable.xml.rels"))
        targets = {
            node.get("Id"): node.get("Target")
            for node in rels.findall("{%s}Relationship" % REL_NS)
        }
        for font in table.findall("{%s}font" % W_NS):
            document_family = font.get("{%s}name" % W_NS)
            embed = font.find("{%s}embedRegular" % W_NS)
            if embed is None:
                continue
            rel_id = embed.get("{%s}id" % R_NS)
            target = targets.get(rel_id, "")
            data = _decode(
                archive.read("word/" + target),
                embed.get("{%s}fontKey" % W_NS),
            )
            digest = hashlib.sha256(data).hexdigest()
            expected_entry = expected_by_sha.get(digest)
            if not expected_entry:
                continue
            family = expected_entry["family"]
            results[family] = {
                "ok": embed.get("{%s}subsetted" % W_NS) is None,
                "document_family": document_family,
                "sha256": digest,
                "bytes": len(data),
                "subsetted": embed.get("{%s}subsetted" % W_NS),
            }
        settings = archive.read("word/settings.xml")
    passed = (
        set(results) == set(expected)
        and all(item["ok"] for item in results.values())
        and b"embedTrueTypeFonts" in settings
        and b"saveSubsetFonts" not in settings
    )
    return {
        "passed": passed,
        "font_count": len(results),
        "embedTrueTypeFonts": b"embedTrueTypeFonts" in settings,
        "saveSubsetFonts": b"saveSubsetFonts" in settings,
        "fonts": results,
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    parser.add_argument("font_pack", type=Path)
    parser.add_argument("--template-font-manifest", type=Path)
    args = parser.parse_args()
    result = verify(
        args.docx.resolve(),
        args.font_pack.resolve(),
        args.template_font_manifest.resolve() if args.template_font_manifest else None,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["passed"] else 1)


if __name__ == "__main__":
    main()
