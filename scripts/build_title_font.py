import argparse
from pathlib import Path

from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont


def build_static_title_font(source, output, weight=600):
    source = Path(source)
    output = Path(output)
    font = TTFont(str(source), recalcBBoxes=False, recalcTimestamp=False)
    try:
        if "fvar" not in font:
            raise ValueError("输入字体不是可变字体")
        instantiateVariableFont(font, {"wght": float(weight)}, inplace=True, optimize=True)
        if "OS/2" in font:
            font["OS/2"].usWeightClass = int(weight)
        family = "Gongwen Assistant Serif Source"
        full_name = "%s SemiBold" % family
        postscript = "GongwenAssistantSerifSource-SemiBold"
        values = {1: family, 2: "SemiBold", 3: "%s;%s" % (family, weight), 4: full_name, 6: postscript}
        if "name" in font:
            for name_id, value in values.items():
                for platform_id, encoding_id, language_id in ((3, 1, 0x409), (3, 1, 0x804)):
                    font["name"].setName(value, name_id, platform_id, encoding_id, language_id)
        output.parent.mkdir(parents=True, exist_ok=True)
        font.save(str(output))
    finally:
        font.close()


def main():
    parser = argparse.ArgumentParser(description="Build the static WPS-compatible title fallback font")
    parser.add_argument("source")
    parser.add_argument("output")
    parser.add_argument("--weight", type=int, default=600)
    args = parser.parse_args()
    build_static_title_font(args.source, args.output, args.weight)


if __name__ == "__main__":
    main()
