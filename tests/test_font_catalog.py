import unittest
from pathlib import Path
from unittest.mock import patch

from gongwen_formatter.font_catalog import build_font_choices, resolve_font_choice


def rule(family, asset="", mode="none", licensed=False):
    return {
        "family": family,
        "fallback": "SimSun",
        "asset": asset,
        "embedded_family": "",
        "installed_candidates": [],
        "standard_name": family,
        "axes": {},
        "embedding_mode": mode,
        "required": bool(asset),
        "editable_required": bool(licensed),
        "expected_charset": "",
        "licensed": licensed,
        "licensed_role": "",
        "fallback_role": "",
    }


class FontCatalogTests(unittest.TestCase):
    def test_embedded_fonts_are_labelled_and_can_be_reused_for_another_role(self):
        fonts = {
            "title": rule("方正小标宋_GBK", "licensed/title.ttf", "full", True),
            "body": rule("方正仿宋_GBK", "licensed/body.ttf", "full", True),
        }
        with patch("gongwen_formatter.font_catalog.resolve_font_asset", return_value=Path(__file__)):
            choices = build_font_choices(fonts, "body", "body", installed=set())
        title = next(item for item in choices if item.family == "方正小标宋_GBK")
        self.assertIn("[已内置]", title.label)
        selected = resolve_font_choice(title.label, choices, fonts["body"])
        self.assertEqual(selected["asset"], "licensed/title.ttf")
        self.assertEqual(selected["licensed_role"], "title")

    def test_common_fonts_distinguish_installed_and_missing(self):
        fonts = {"body": rule("仿宋")}
        choices = build_font_choices(fonts, "body", "body", installed={"宋体"})
        labels = {item.family: item.label for item in choices}
        self.assertIn("本机已安装", labels["宋体"])
        self.assertIn("未检测到", labels["微软雅黑"])

    def test_manual_font_name_becomes_non_embedded_system_choice(self):
        current = rule("方正仿宋_GBK", "licensed/body.ttf", "full", True)
        selected = resolve_font_choice("单位自定义字体", [], current)
        self.assertEqual(selected["family"], "单位自定义字体")
        self.assertEqual(selected["embedding_mode"], "none")
        self.assertEqual(selected["asset"], "")
        self.assertFalse(selected["licensed"])

    def test_packaged_fonts_are_offered_outside_active_profile(self):
        fonts = {"body": rule("宋体")}
        packaged = (
            (
                "title",
                rule("方正小标宋_GBK", "licensed/title.ttf", "full", True),
            ),
        )
        with patch("gongwen_formatter.font_catalog._packaged_font_rules", return_value=packaged), patch(
            "gongwen_formatter.font_catalog.resolve_font_asset", return_value=Path(__file__)
        ):
            choices = build_font_choices(fonts, "body", "body", installed=set())
        embedded = next(item for item in choices if item.family == "方正小标宋_GBK")
        self.assertEqual(embedded.availability, "已内置")
        self.assertEqual(embedded.config["licensed_role"], "title")


if __name__ == "__main__":
    unittest.main()
