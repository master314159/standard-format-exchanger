import json
import tempfile
import unittest
from pathlib import Path

from gongwen_formatter.ui_settings import (
    DEFAULT_PERSONAL_NOTE,
    load_personal_note,
    save_personal_note,
    verify_admin_password,
)


class UiSettingsTests(unittest.TestCase):
    def test_admin_password_uses_digest_check(self):
        self.assertTrue(verify_admin_password("640321"))
        self.assertFalse(verify_admin_password("640322"))
        self.assertFalse(verify_admin_password(""))

    def test_note_is_saved_and_loaded_locally(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            self.assertEqual(load_personal_note(root), DEFAULT_PERSONAL_NOTE)
            self.assertEqual(save_personal_note(root, "自定义留言"), "自定义留言")
            self.assertEqual(load_personal_note(root), "自定义留言")
            data = json.loads((root / "ui-settings.json").read_text(encoding="utf-8"))
            self.assertEqual(data["personal_note"], "自定义留言")

    def test_blank_restores_default_and_long_note_is_rejected(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            self.assertEqual(save_personal_note(root, ""), DEFAULT_PERSONAL_NOTE)
            with self.assertRaises(ValueError):
                save_personal_note(root, "字" * 201)


if __name__ == "__main__":
    unittest.main()
