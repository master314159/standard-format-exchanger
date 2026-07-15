import os
import sys
from pathlib import Path


def package_root():
    # PyInstaller exposes bundled data under _MEIPASS.
    frozen_root = getattr(sys, "_MEIPASS", None)
    if frozen_root:
        candidate = Path(frozen_root) / "gongwen_formatter"
        if candidate.exists():
            return candidate
        return Path(frozen_root)
    return Path(__file__).resolve().parent


def asset_path(*parts):
    return package_root().joinpath("assets", *parts)


def licensed_font_pack_root():
    configured = os.environ.get("GONGWEN_LICENSED_FONT_PACK", "").strip()
    if configured:
        candidate = Path(configured).resolve()
        if candidate.is_dir():
            return candidate
    return asset_path("fonts", "licensed")


def application_root():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def user_data_root():
    portable = application_root() / "data"
    try:
        portable.mkdir(parents=True, exist_ok=True)
        probe = portable / ".write-test"
        probe.write_text("ok", encoding="ascii")
        probe.unlink()
        return portable
    except OSError:
        base = os.environ.get("LOCALAPPDATA") or str(Path.home())
        fallback = Path(base) / "公文格式整理器"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback
