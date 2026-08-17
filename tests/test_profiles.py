import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from gongwen_formatter.profile_store import ProfileStore
from gongwen_formatter.font_embedder import prepare_font_plan
from gongwen_formatter.profile import load_builtin_profile, load_builtin_profiles


class ProfileTests(unittest.TestCase):
    def test_network_college_profile_is_the_default(self):
        profile = load_builtin_profile()
        self.assertEqual(profile.profile_id, "network_college_text_v1")
        self.assertEqual(profile.name, "网络学院文本材料格式规范（默认）")
        self.assertAlmostEqual(profile.page.margin_left_mm, 25.4)
        self.assertEqual(profile.styles["body"].first_line_chars, 2)
        self.assertEqual(profile.styles["heading_1"].first_line_chars, 2)
        self.assertEqual(profile.styles["heading_2"].first_line_chars, 2)
        self.assertEqual(profile.styles["heading_3"].first_line_chars, 2)
        self.assertEqual(profile.styles["heading_4"].first_line_chars, 2)
        self.assertEqual(profile.styles["body"].line_spacing_pt, 30)
        self.assertEqual(profile.styles["subtitle"].font_role, "kai")
        self.assertEqual(profile.styles["subtitle"].alignment, "center")
        self.assertEqual(profile.styles["subtitle"].size_pt, 16)
        self.assertEqual(profile.numbering["heading_1"], "一、")
        body_role = profile.styles["body"].font_role
        self.assertEqual(profile.fonts[body_role].family, "仿宋_GB2312")
        self.assertTrue(profile.tables.enabled)
        self.assertEqual(profile.tables.body_font_role, body_role)

    def test_private_network_profile_uses_exact_supplied_fangsong_gb2312(self):
        licensed_pack = Path(__file__).resolve().parents[1] / ".build" / "licensed-fonts"
        supplemental = licensed_pack / "template-fonts" / "fangsong_gb2312.ttf"
        if not supplemental.is_file():
            self.skipTest("private supplemental GB2312 font is not available")
        previous = os.environ.get("GONGWEN_LICENSED_FONT_PACK")
        os.environ["GONGWEN_LICENSED_FONT_PACK"] = str(licensed_pack)
        try:
            profile = load_builtin_profile()
            body_role = profile.styles["body"].font_role
            self.assertEqual(body_role, "network_body_gb2312")
            self.assertEqual(profile.fonts[body_role].family, "仿宋_GB2312")
            self.assertTrue(profile.fonts[body_role].asset.endswith("fangsong_gb2312.ttf"))
            self.assertNotIn("body", profile.fonts)
            plan = prepare_font_plan(profile)
            self.assertEqual(plan[body_role].family, "仿宋_GB2312")
            self.assertEqual(plan[body_role].real_family, "FangSong_GB2312")
            self.assertTrue(plan[body_role].should_embed)
        finally:
            if previous is None:
                os.environ.pop("GONGWEN_LICENSED_FONT_PACK", None)
            else:
                os.environ["GONGWEN_LICENSED_FONT_PACK"] = previous

    def test_builtin_academic_and_legal_profiles_are_available(self):
        profiles = {profile.profile_id: profile for profile in load_builtin_profiles()}
        self.assertIn("academic_document_v1", profiles)
        self.assertIn("legal_document_v1", profiles)
        self.assertEqual(profiles["academic_document_v1"].styles["body"].size_pt, 12)
        self.assertEqual(profiles["legal_document_v1"].styles["body"].size_pt, 14)
        self.assertTrue(profiles["academic_document_v1"].readonly)

    def test_clone_uses_selected_builtin_profile(self):
        with tempfile.TemporaryDirectory() as temp:
            store = ProfileStore(temp)
            academic = next(profile for profile in store.list_profiles() if profile.profile_id == "academic_document_v1")
            cloned = store.clone_builtin("unit_academic", "单位论文方案", academic)
            self.assertEqual(cloned.styles["body"].size_pt, 12)
            self.assertFalse(cloned.readonly)

    def test_clone_export_import(self):
        with tempfile.TemporaryDirectory() as first, tempfile.TemporaryDirectory() as second:
            store = ProfileStore(first)
            profile = store.clone_builtin("unit_test", "单位测试方案")
            package = Path(first) / "unit_test.gfp"
            store.export_package(profile, package)
            imported = ProfileStore(second).import_package(package)
            self.assertEqual(imported.profile_id, "unit_test")
            self.assertEqual(imported.name, "单位测试方案")


if __name__ == "__main__":
    unittest.main()
