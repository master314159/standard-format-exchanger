import json
import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

from .font_embedder import fonttools_available, inspect_font_file
from .profile import load_builtin_profile, load_builtin_profiles, load_profile, profile_to_dict, validate_profile_dict
from .resources import user_data_root
from .security import sha256_file
from .template_importer import analyze_template, build_profile_from_template


class ProfileStore:
    def __init__(self, root=None):
        self.root = Path(root) if root else user_data_root()
        self.profiles_dir = self.root / "profiles"
        self.fonts_dir = self.root / "fonts"
        self.profiles_dir.mkdir(parents=True, exist_ok=True)
        self.fonts_dir.mkdir(parents=True, exist_ok=True)

    def list_profiles(self):
        profiles = load_builtin_profiles()
        for path in sorted(self.profiles_dir.glob("*.json")):
            try:
                profiles.append(load_profile(path))
            except Exception:
                continue
        unique = {}
        for profile in profiles:
            unique[profile.profile_id] = profile
        return list(unique.values())

    def get(self, profile_id):
        for profile in self.list_profiles():
            if profile.profile_id == profile_id:
                return profile
        return load_builtin_profile()

    def save_dict(self, data):
        validate_profile_dict(data)
        readonly_ids = {profile.profile_id for profile in load_builtin_profiles()}
        if data.get("profile_id") in readonly_ids:
            raise ValueError("内置只读方案不能覆盖")
        data["readonly"] = False
        safe_id = re.sub(r"[^A-Za-z0-9_.-]", "_", data["profile_id"])
        if not safe_id:
            raise ValueError("方案标识无效")
        path = self.profiles_dir / (safe_id + ".json")
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        return load_profile(path)

    def clone_builtin(self, profile_id, name, source_profile=None):
        data = profile_to_dict(source_profile or load_builtin_profile())
        data["profile_id"] = profile_id
        data["name"] = name
        data["profile_version"] = "1.0.0"
        data["readonly"] = False
        return self.save_dict(data)

    def create_from_template(self, source, profile_id, name, base_profile=None):
        if not fonttools_available():
            raise ValueError("当前程序未包含字体检查组件，不能安全导入样稿")
        analysis = analyze_template(source)
        base_profile = base_profile or load_builtin_profile()
        data = build_profile_from_template(
            analysis,
            base_profile,
            profile_id,
            name,
            self.fonts_dir,
        )
        return self.save_dict(data), analysis

    def export_package(self, profile, destination):
        destination = Path(destination)
        data = profile_to_dict(profile)
        font_assets = {}
        for font in data.get("fonts", {}).values():
            asset = str(font.get("asset", ""))
            if not asset or "/" in asset or "\\" in asset:
                continue
            source = self.fonts_dir / asset
            if source.is_file():
                font_assets[asset] = {
                    "path": "fonts/%s" % asset,
                    "sha256": sha256_file(source),
                    "bytes": source.stat().st_size,
                }
        manifest = {
            "package_type": "gongwen-format-profile",
            "schema_version": 2,
            "profile_id": profile.profile_id,
            "fonts": font_assets,
        }
        with zipfile.ZipFile(str(destination), "w", zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
            archive.writestr("profile.json", json.dumps(data, ensure_ascii=False, indent=2))
            for asset, entry in font_assets.items():
                archive.write(str(self.fonts_dir / asset), entry["path"])
        return destination

    def import_package(self, source):
        source = Path(source)
        if source.stat().st_size > 150 * 1024 * 1024:
            raise ValueError("方案包超过 150 MB")
        with zipfile.ZipFile(str(source), "r") as archive:
            names = set(archive.namelist())
            if len(names) > 100 or "manifest.json" not in names or "profile.json" not in names:
                raise ValueError("方案包结构无效")
            for name in names:
                normalized = name.replace("\\", "/")
                if normalized.startswith("/") or normalized == ".." or normalized.startswith("../"):
                    raise ValueError("方案包包含不安全路径")
            manifest = json.loads(archive.read("manifest.json").decode("utf-8"))
            version = manifest.get("schema_version")
            if manifest.get("package_type") != "gongwen-format-profile" or version not in (1, 2):
                raise ValueError("方案包类型或版本不受支持")
            data = json.loads(archive.read("profile.json").decode("utf-8"))
            if version == 1:
                if names != {"manifest.json", "profile.json"}:
                    raise ValueError("旧版方案包结构无效")
            else:
                fonts = manifest.get("fonts", {})
                if not isinstance(fonts, dict):
                    raise ValueError("方案包字体清单无效")
                expected = {"manifest.json", "profile.json"}
                expected.update(str(entry.get("path", "")) for entry in fonts.values())
                if names != expected:
                    raise ValueError("方案包内容与字体清单不一致")
                asset_targets = {}
                for asset, entry in fonts.items():
                    archive_path = str(entry.get("path", ""))
                    payload = archive.read(archive_path)
                    if len(payload) > 100 * 1024 * 1024:
                        raise ValueError("方案包字体超过 100 MB")
                    import hashlib

                    digest = hashlib.sha256(payload).hexdigest()
                    if digest != entry.get("sha256") or len(payload) != entry.get("bytes"):
                        raise ValueError("方案包字体哈希或大小不一致：%s" % asset)
                    safe_asset = re.sub(r"[^A-Za-z0-9_.-]", "_", Path(asset).name)
                    target = self.fonts_dir / safe_asset
                    if target.exists() and sha256_file(target) != digest:
                        target = self.fonts_dir / ("imported-%s.ttf" % digest[:16])
                    fd, temporary = tempfile.mkstemp(prefix=".profile-font-", suffix=".ttf", dir=str(self.fonts_dir))
                    try:
                        with os.fdopen(fd, "wb") as handle:
                            handle.write(payload)
                            handle.flush()
                            os.fsync(handle.fileno())
                        inspect_font_file(temporary)
                        os.replace(temporary, str(target))
                    finally:
                        if os.path.exists(temporary):
                            os.unlink(temporary)
                    asset_targets[asset] = target.name
                for font in data.get("fonts", {}).values():
                    if font.get("asset") in asset_targets:
                        font["asset"] = asset_targets[font["asset"]]
        return self.save_dict(data)

    def import_font(self, source):
        if not fonttools_available():
            raise ValueError("当前程序未包含字体检查组件")
        source = Path(source)
        if source.suffix.lower() not in (".ttf", ".otf"):
            raise ValueError("只允许导入 TTF 或 OTF 字体")
        if source.stat().st_size > 50 * 1024 * 1024:
            raise ValueError("字体文件超过 50 MB")
        family = inspect_font_file(source)
        safe_name = re.sub(r"[^A-Za-z0-9_.-]", "_", source.name)
        target = self.fonts_dir / safe_name
        shutil.copy2(str(source), str(target))
        return family, target
