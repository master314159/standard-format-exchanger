# -*- mode: python ; coding: utf-8 -*-
import os
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files


ROOT = Path(SPECPATH)
APP_NAME = os.environ.get("GONGWEN_APP_NAME", "公文格式整理器")
assets_root = ROOT / "src" / "gongwen_formatter" / "assets"
compact_private = os.environ.get("GONGWEN_COMPACT_PRIVATE_BUILD", "").strip() == "1"
if compact_private:
    datas = [
        (str(assets_root / "profiles"), "gongwen_formatter/assets/profiles"),
        (str(assets_root / "schema"), "gongwen_formatter/assets/schema"),
        (str(assets_root / "ui"), "gongwen_formatter/assets/ui"),
        (
            str(assets_root / "fonts" / "GongwenAssistantSerif-SemiBold.ttf"),
            "gongwen_formatter/assets/fonts",
        ),
    ]
else:
    datas = [(str(assets_root), "gongwen_formatter/assets")]
datas += collect_data_files("tkinterdnd2")
licensed_pack = os.environ.get("GONGWEN_LICENSED_FONT_PACK", "").strip()
if licensed_pack:
    licensed_path = Path(licensed_pack)
    if not licensed_path.is_dir():
        raise SystemExit("Licensed font pack is missing: %s" % licensed_path)
    datas.append((str(licensed_path), "gongwen_formatter/assets/fonts/licensed"))

a = Analysis(
    [str(ROOT / "run_app.py")],
    pathex=[str(ROOT / "src")],
    binaries=[],
    datas=datas,
    hiddenimports=[
        "tkinterdnd2",
        "tkinterdnd2.TkinterDnD",
        "pythoncom",
        "pywintypes",
        "win32com",
        "win32com.client",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "numpy", "matplotlib"],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=None,
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=None)
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name=APP_NAME,
)
