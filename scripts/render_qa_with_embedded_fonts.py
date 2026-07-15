"""Render a DOCX with its embedded fonts available to LibreOffice.

This helper is for development QA only. LibreOffice on Windows does not
reliably consume WordprocessingML embedded fonts. The helper de-obfuscates
the fonts into a temporary directory, makes them available for the current
Windows session, runs the tested renderer, and removes them immediately.
It does not copy fonts to the Windows Fonts directory or touch the registry.
"""

import argparse
import ctypes
import re
import shutil
import subprocess
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
HWND_BROADCAST = 0xFFFF
WM_FONTCHANGE = 0x001D
SMTO_ABORTIFHUNG = 0x0002
PDFTOCAIRO = Path(r"D:\Apps\Poppler\poppler-25.07.0\Library\bin\pdftocairo.exe")

SOURCE_FONT_MAP = {
    "ZhuqueFangsong-Regular.ttf": ("公文助手仿宋替代", "Zhuque Fangsong (technical preview)"),
    "SourceHanSerifSC-SemiBold.otf": ("公文助手宋体替代", "Source Han Serif SC SemiBold"),
    "LXGWWenKaiGB-Regular.ttf": ("公文助手楷体替代", "LXGW WenKai GB"),
    "SourceHanSansSC-Medium.otf": ("公文助手黑体替代", "Source Han Sans SC Medium"),
}

SYSTEM_FALLBACK_MAP = {
    "公文助手仿宋替代": "SimSun",
    "公文助手宋体替代": "SimSun",
    "公文助手楷体替代": "SimSun",
    "公文助手黑体替代": "Microsoft YaHei",
}


def _deobfuscate(payload, font_key):
    data = bytearray(payload)
    key = uuid.UUID(font_key.strip("{}")).bytes_le
    for index in range(min(32, len(data))):
        data[index] ^= key[index % 16]
    return bytes(data)


def extract_embedded_fonts(docx_path, output_dir):
    extracted = []
    with zipfile.ZipFile(str(docx_path), "r") as archive:
        table = ElementTree.fromstring(archive.read("word/fontTable.xml"))
        rels = ElementTree.fromstring(archive.read("word/_rels/fontTable.xml.rels"))
        targets = {
            node.get("Id"): node.get("Target")
            for node in rels.findall("{%s}Relationship" % REL_NS)
        }
        for index, font in enumerate(table.findall("{%s}font" % W_NS), start=1):
            embed = font.find("{%s}embedRegular" % W_NS)
            if embed is None:
                continue
            rel_id = embed.get("{%s}id" % R_NS)
            target = targets.get(rel_id)
            if not target:
                continue
            payload = _deobfuscate(
                archive.read("word/" + target),
                embed.get("{%s}fontKey" % W_NS),
            )
            suffix = ".otf" if payload[:4] == b"OTTO" else ".ttf"
            path = output_dir / ("embedded-%d%s" % (index, suffix))
            path.write_bytes(payload)
            extracted.append(path)
    return extracted


def prepare_full_source_fonts(font_dir, output_dir):
    """Return the bundled full source fonts for stable LibreOffice QA.

    FontTools subsets are structurally verified separately.  Some LibreOffice
    builds still render dynamically registered subset fonts intermittently,
    so the full-source mode uses a temporary DOCX whose family names point to
    the original full fonts.  The deliverable DOCX is never changed.
    """
    prepared = []
    for filename in SOURCE_FONT_MAP:
        source = font_dir / filename
        if not source.is_file():
            raise FileNotFoundError("Missing QA source font: %s" % source)
        prepared.append(source)
    return prepared


def make_render_copy(source_path, target_path, family_map):
    """Create a temporary rendering-only DOCX with substituted family names."""
    replacements = {
        custom.encode("utf-8"): original.encode("utf-8")
        for custom, original in family_map.items()
    }
    with zipfile.ZipFile(str(source_path), "r") as source, zipfile.ZipFile(
        str(target_path), "w", zipfile.ZIP_DEFLATED
    ) as target:
        for info in source.infolist():
            if info.filename.startswith("word/fonts/gongwen-font-"):
                continue
            payload = source.read(info.filename)
            if info.filename.endswith(".xml"):
                for old, new in replacements.items():
                    payload = payload.replace(old, new)
            if info.filename == "word/fontTable.xml":
                root = ElementTree.fromstring(payload)
                for font in root.findall("{%s}font" % W_NS):
                    for tag in ("embedRegular", "embedBold", "embedItalic", "embedBoldItalic"):
                        node = font.find("{%s}%s" % (W_NS, tag))
                        if node is not None:
                            font.remove(node)
                payload = ElementTree.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "word/_rels/fontTable.xml.rels":
                root = ElementTree.fromstring(payload)
                for relationship in list(root):
                    if (relationship.get("Type") or "").endswith("/font"):
                        root.remove(relationship)
                payload = ElementTree.tostring(root, encoding="utf-8", xml_declaration=True)
            target.writestr(info, payload)


def _broadcast_font_change():
    result = ctypes.c_ulong()
    ctypes.windll.user32.SendMessageTimeoutW(
        HWND_BROADCAST,
        WM_FONTCHANGE,
        0,
        0,
        SMTO_ABORTIFHUNG,
        1000,
        ctypes.byref(result),
    )


def register_fonts(paths):
    registered = []
    for path in paths:
        count = ctypes.windll.gdi32.AddFontResourceExW(str(path), 0, 0)
        if count:
            registered.append(path)
    if registered:
        _broadcast_font_change()
    return registered


def unregister_fonts(paths):
    for path in reversed(paths):
        ctypes.windll.gdi32.RemoveFontResourceExW(str(path), 0, 0)
    if paths:
        _broadcast_font_change()


def rerender_pdf_with_cairo(pdf_path, output_dir, temporary_dir, dpi):
    """Replace pdftoppm previews with the more reliable Cairo backend."""
    if not PDFTOCAIRO.is_file():
        raise FileNotFoundError("pdftocairo not found: %s" % PDFTOCAIRO)
    cairo_dir = temporary_dir / "cairo"
    cairo_dir.mkdir(parents=True, exist_ok=True)
    prefix = cairo_dir / "page"
    subprocess.run(
        [
            str(PDFTOCAIRO),
            "-png",
            "-r",
            str(dpi),
            str(pdf_path),
            str(prefix),
        ],
        check=True,
    )
    for old_page in output_dir.glob("page-*.png"):
        old_page.unlink()

    def page_number(path):
        match = re.search(r"-(\d+)\.png$", path.name)
        return int(match.group(1)) if match else 0

    pages = sorted(cairo_dir.glob("page-*.png"), key=page_number)
    for index, page in enumerate(pages, start=1):
        shutil.copy2(str(page), str(output_dir / ("page-%d.png" % index)))
    if not pages:
        raise RuntimeError("pdftocairo did not produce any page previews")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input_path")
    parser.add_argument("--output_dir", required=True)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument(
        "--renderer",
        default=r"D:\Apps\CodexTools\render_docx_windows.py",
    )
    parser.add_argument("--emit_pdf", action="store_true")
    font_mode = parser.add_mutually_exclusive_group()
    font_mode.add_argument(
        "--use_full_source_fonts",
        action="store_true",
        help="Use renamed full bundled fonts for stable LibreOffice visual QA",
    )
    font_mode.add_argument(
        "--use_system_fallback_fonts",
        action="store_true",
        help="Use the product's SimSun/YaHei fallback mapping for stable layout QA",
    )
    args = parser.parse_args()

    input_path = Path(args.input_path).resolve()
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    renderer = Path(args.renderer).resolve()

    with tempfile.TemporaryDirectory(prefix="gongwen_embedded_fonts_") as temporary:
        temporary_path = Path(temporary)
        render_input = input_path
        if args.use_full_source_fonts:
            font_dir = Path(__file__).resolve().parents[1] / "src" / "gongwen_formatter" / "assets" / "fonts"
            font_paths = prepare_full_source_fonts(font_dir, temporary_path)
            render_input = temporary_path / input_path.name
            make_render_copy(
                input_path,
                render_input,
                {custom: original for custom, original in SOURCE_FONT_MAP.values()},
            )
        elif args.use_system_fallback_fonts:
            font_paths = []
            render_input = temporary_path / input_path.name
            make_render_copy(input_path, render_input, SYSTEM_FALLBACK_MAP)
        else:
            font_paths = extract_embedded_fonts(input_path, temporary_path)
        registered = register_fonts(font_paths)
        if len(registered) != len(font_paths):
            unregister_fonts(registered)
            raise RuntimeError("One or more embedded font subsets could not be loaded for QA")
        try:
            command = [
                sys.executable,
                str(renderer),
                str(render_input),
                "--output_dir",
                str(output_dir),
                "--dpi",
                str(args.dpi),
            ]
            command.append("--emit_pdf")
            subprocess.run(command, check=True)
            pdf_path = output_dir / (input_path.stem + ".pdf")
            rerender_pdf_with_cairo(pdf_path, output_dir, temporary_path, args.dpi)
            if not args.emit_pdf:
                pdf_path.unlink(missing_ok=True)
        finally:
            unregister_fonts(registered)


if __name__ == "__main__":
    main()
