import io
import json
import shutil
import sys
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from fontTools.ttLib import TTFont
from lxml import etree
from docx import Document
from docx.oxml.ns import qn

from helpers import make_sample_docx
from gongwen_formatter.font_embedder import FontPlanEntry, embed_fonts, prepare_font_plan
from gongwen_formatter.formatter import _apply_glyph_fallback, _capture_run_properties, _set_font
from gongwen_formatter.licensed_fonts import (
    LicensedFontError,
    import_licensed_font_pack,
    infer_font_role,
    inspect_font_metadata,
    load_licensed_manifest,
    validate_manifest_font,
)
from gongwen_formatter.profile import load_founder_profile, profile_from_dict


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
SOURCE_TTF = ROOT / "src" / "gongwen_formatter" / "assets" / "fonts" / "GongwenAssistantSerif-SemiBold.ttf"


def _rename_test_font(source, destination, family, postscript):
    font = TTFont(str(source), lazy=False)
    try:
        if "OS/2" in font:
            font["OS/2"].fsType = 0
        for name_id, value in ((1, family), (4, family), (6, postscript), (16, family)):
            for platform_id, encoding_id, language_id in ((3, 1, 0x409), (3, 1, 0x804)):
                font["name"].setName(value, name_id, platform_id, encoding_id, language_id)
        font.save(str(destination))
    finally:
        font.close()


class LicensedFontTests(unittest.TestCase):
    def test_simhei_internal_name_is_recognized_as_black_role(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "black.ttf"
            _rename_test_font(SOURCE_TTF, path, "SimHei", "SimHei")
            self.assertEqual(infer_font_role(inspect_font_metadata(path)), "hei")

    def test_missing_character_run_is_split_to_embedded_fallback(self):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("A中B")
        run.bold = True
        primary = FontPlanEntry(
            role="body",
            family="Primary Embedded",
            fallback="SimSun",
            asset_path=Path(),
            should_embed=True,
            source="embedded_full",
            codepoints=frozenset({ord("A"), ord("B")}),
        )
        fallback = FontPlanEntry(
            role="body_fallback",
            family="Fallback Embedded",
            fallback="SimSun",
            asset_path=Path(),
            should_embed=True,
            source="embedded_subset",
            codepoints=frozenset({ord("中")}),
        )
        findings = []

        _apply_glyph_fallback(paragraph, primary, fallback, 16, 1, findings)

        self.assertEqual([item.text for item in paragraph.runs], ["A", "中", "B"])
        self.assertEqual(
            [item._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")) for item in paragraph.runs],
            ["Primary Embedded", "Fallback Embedded", "Primary Embedded"],
        )
        self.assertTrue(all(item.bold for item in paragraph.runs))
        self.assertEqual(len(findings), 1)
        self.assertTrue(findings[0].applied)

    def test_character_missing_from_both_fonts_keeps_original_format(self):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("A▪B")
        run.font.name = "Original Symbol Font"
        run._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Original Symbol Font")
        original = _capture_run_properties(paragraph)
        _set_font(run, "Primary Embedded", "SimSun", 16, False)
        self.assertEqual(run._r.get_or_add_rPr().find(qn("w:b")).get(qn("w:val")), "false")
        self.assertEqual(run._r.get_or_add_rPr().find(qn("w:bCs")).get(qn("w:val")), "false")
        primary = FontPlanEntry(
            role="body",
            family="Primary Embedded",
            fallback="SimSun",
            asset_path=Path(),
            should_embed=True,
            source="embedded_full",
            codepoints=frozenset({ord("A"), ord("B")}),
        )
        fallback = FontPlanEntry(
            role="body_fallback",
            family="Fallback Embedded",
            fallback="SimSun",
            asset_path=Path(),
            should_embed=True,
            source="embedded_subset",
            codepoints=frozenset({ord("中")}),
        )
        findings = []

        _apply_glyph_fallback(paragraph, primary, fallback, 16, 7, findings, original)

        self.assertEqual([item.text for item in paragraph.runs], ["A", "▪", "B"])
        self.assertEqual(paragraph.runs[1]._r.get_or_add_rPr().rFonts.get(qn("w:eastAsia")), "Original Symbol Font")
        self.assertTrue(any(item.code == "font_glyph_unavailable_preserved" for item in findings))

    def test_v1_and_v2_profiles_remain_supported(self):
        profile = load_founder_profile()
        self.assertEqual(profile.schema_version, 2)
        self.assertEqual(profile.fonts["title"].embedding_mode, "full")
        self.assertTrue(profile.fonts["hei"].editable_required)
        self.assertEqual(profile.fonts["kai"].family, "方正楷体_GB2312")

    def test_full_embedding_preserves_original_font_bytes(self):
        with tempfile.TemporaryDirectory() as temp:
            docx_path = make_sample_docx(Path(temp) / "完整字体.docx")
            metadata = inspect_font_metadata(SOURCE_TTF, editable_required=True)
            entry = FontPlanEntry(
                role="title",
                family="测试中文字体名",
                fallback="SimSun",
                asset_path=SOURCE_TTF,
                should_embed=True,
                source="embedded_full",
                embedding_mode="full",
                required=True,
                editable_required=True,
                sha256=metadata.sha256,
                postscript_name=metadata.postscript_name,
                fs_type=metadata.fs_type,
                codepoints=metadata.codepoints,
                real_family=metadata.family,
            )
            embed_fonts(docx_path, {"title": entry})
            with zipfile.ZipFile(str(docx_path), "r") as archive:
                font_table = etree.fromstring(archive.read("word/fontTable.xml"))
                rels = etree.fromstring(archive.read("word/_rels/fontTable.xml.rels"))
                embeds = font_table.xpath(".//w:embedRegular", namespaces={"w": W_NS})
                self.assertEqual(len(embeds), 2)
                names = set(font_table.xpath("./w:font/@w:name", namespaces={"w": W_NS}))
                self.assertIn("测试中文字体名", names)
                self.assertIn(metadata.family, names)
                self.assertTrue(all(embed.get(etree.QName(W_NS, "subsetted")) is None for embed in embeds))
                self.assertEqual(len(set(embed.get(etree.QName(R_NS, "id")) for embed in embeds)), 1)
                rel_id = embeds[0].get(etree.QName(R_NS, "id"))
                font_key = uuid.UUID(embeds[0].get(etree.QName(W_NS, "fontKey")).strip("{}"))
                relationship = rels.xpath(
                    ".//r:Relationship[@Id=$rel_id]",
                    namespaces={"r": REL_NS},
                    rel_id=rel_id,
                )[0]
                payload = bytearray(archive.read("word/" + relationship.get("Target")))
                key = font_key.bytes[::-1]
                for index in range(min(32, len(payload))):
                    payload[index] ^= key[index % 16]
                self.assertEqual(bytes(payload), SOURCE_TTF.read_bytes())
                settings = archive.read("word/settings.xml")
                self.assertIn(b"embedTrueTypeFonts", settings)
                self.assertNotIn(b"saveSubsetFonts", settings)

    def test_editable_requirement_rejects_preview_print_font(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "preview-only.ttf"
            shutil.copy2(str(SOURCE_TTF), str(path))
            font = TTFont(str(path), lazy=False)
            font["OS/2"].fsType = 4
            font.save(str(path))
            font.close()
            with self.assertRaisesRegex(LicensedFontError, "预览/打印"):
                inspect_font_metadata(path, editable_required=True)
            metadata = inspect_font_metadata(path, editable_required=False)
            self.assertEqual(metadata.fs_type & 0xF, 4)

    def test_restricted_font_is_rejected_for_any_embedding(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "restricted.ttf"
            shutil.copy2(str(SOURCE_TTF), str(path))
            font = TTFont(str(path), lazy=False)
            font["OS/2"].fsType = 2
            font.save(str(path))
            font.close()
            with self.assertRaises(LicensedFontError):
                inspect_font_metadata(path, editable_required=False)

    def test_explicit_full_mode_ignores_installed_font(self):
        data = {
            "schema_version": 2,
            "profile_id": "test_full",
            "profile_version": "1",
            "name": "test",
            "readonly": False,
            "page": {
                "width_mm": 210,
                "height_mm": 297,
                "margin_top_mm": 37,
                "margin_bottom_mm": 35,
                "margin_left_mm": 28,
                "margin_right_mm": 26,
                "lines_per_page": 22,
                "chars_per_line": 28,
                "line_pitch_twips": 578,
            },
            "fonts": {
                "body": {
                    "family": "Installed Same Name",
                    "fallback": "SimSun",
                    "asset": str(SOURCE_TTF),
                    "embedding_mode": "full",
                    "required": True,
                    "editable_required": True,
                    "expected_charset": "",
                    "licensed": False,
                }
            },
            "styles": {"body": {"font_role": "body", "size_pt": 16, "alignment": "justify"}},
        }
        plan = prepare_font_plan(profile_from_dict(data), installed_families={"Installed Same Name"})
        self.assertTrue(plan["body"].should_embed)
        self.assertEqual(plan["body"].embedding_mode, "full")
        self.assertEqual(plan["body"].source, "embedded_full")

    def test_importer_builds_private_manifest_and_detects_tamper(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source = root / "input"
            output = root / "output"
            source.mkdir()
            roles = ("title", "body", "hei", "kai")
            overrides = {}
            for index, role in enumerate(roles, start=1):
                filename = "%s.ttf" % role
                _rename_test_font(SOURCE_TTF, source / filename, "Test Family %d" % index, "TestFamily%d" % index)
                overrides[filename] = role
            manifest_path = import_licensed_font_pack(
                source,
                None,
                output,
                required_codepoints={ord("A"), ord("中")},
                role_overrides=overrides,
                expected_charset="",
            )
            manifest = load_licensed_manifest(manifest_path)
            self.assertEqual(set(manifest["fonts"]), set(roles))
            metadata, _data, _manifest_hash = validate_manifest_font(output / "title.ttf", "title", expected_charset="")
            self.assertEqual(metadata.family, "Test Family 1")
            with (output / "title.ttf").open("ab") as handle:
                handle.write(b"tamper")
            with self.assertRaisesRegex(LicensedFontError, "清单不一致"):
                validate_manifest_font(output / "title.ttf", "title", expected_charset="")


if __name__ == "__main__":
    unittest.main()
