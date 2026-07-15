import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from gongwen_formatter.profile_store import ProfileStore


class ProfileTests(unittest.TestCase):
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
