import re


CHINESE_SIZE_NAMES = {
    42.0: "初号",
    36.0: "小初",
    26.0: "一号",
    24.0: "小一",
    22.0: "二号",
    18.0: "小二",
    16.0: "三号",
    15.0: "小三",
    14.0: "四号",
    12.0: "小四",
    10.5: "五号",
    9.0: "小五",
    7.5: "六号",
    6.5: "小六",
    5.5: "七号",
    5.0: "八号",
}


def _number_text(value):
    value = float(value)
    return str(int(value)) if value.is_integer() else ("%.2f" % value).rstrip("0").rstrip(".")


def font_size_choice(value):
    value = float(value)
    name = CHINESE_SIZE_NAMES.get(value)
    return "%s 磅（%s）" % (_number_text(value), name) if name else "%s 磅" % _number_text(value)


def line_spacing_choice(value):
    value = float(value)
    suffix = "（公文每页 22 行常用值）" if abs(value - 28.95) < 0.001 else "（固定值）"
    return "%s 磅%s" % (_number_text(value), suffix)


MULTIPLE_LINE_SPACING_CHOICES = (
    ("单倍行距", "single", 1.0),
    ("1.15 倍行距", "multiple", 1.15),
    ("1.25 倍行距", "multiple", 1.25),
    ("1.5 倍行距", "one_and_half", 1.5),
    ("2 倍行距", "double", 2.0),
)


def line_spacing_choices(exact_values=(18, 20, 24, 26, 28, 28.95, 30)):
    return tuple(item[0] for item in MULTIPLE_LINE_SPACING_CHOICES) + tuple(
        line_spacing_choice(item) for item in exact_values
    )


def current_line_spacing_choice(style):
    mode = str(style.get("line_spacing_mode", "exact") or "exact")
    multiple = float(style.get("line_spacing_multiple", 1.0) or 1.0)
    if mode != "exact":
        for label, preset_mode, preset_multiple in MULTIPLE_LINE_SPACING_CHOICES:
            if mode == preset_mode and abs(multiple - preset_multiple) < 0.001:
                return label
        return "%s 倍行距" % _number_text(multiple)
    return line_spacing_choice(style.get("line_spacing_pt", 28.95))


def parse_line_spacing_setting(value, current_exact_pt=28.95):
    text = str(value or "").strip()
    for label, mode, multiple in MULTIPLE_LINE_SPACING_CHOICES:
        if text == label:
            return {"line_spacing_mode": mode, "line_spacing_multiple": multiple, "line_spacing_pt": float(current_exact_pt)}
    match = re.match(r"^([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*倍(?:行距)?$", text)
    if match:
        multiple = float(match.group(1))
        if not 0.5 <= multiple <= 5:
            raise ValueError("倍数行距必须在 0.5 至 5 倍之间")
        return {"line_spacing_mode": "multiple", "line_spacing_multiple": multiple, "line_spacing_pt": float(current_exact_pt)}
    points = parse_measurement(text)
    return {"line_spacing_mode": "exact", "line_spacing_multiple": 1.0, "line_spacing_pt": points}


def parse_measurement(value):
    text = str(value or "").strip()
    for points, name in CHINESE_SIZE_NAMES.items():
        if text == name:
            return points
    match = re.match(r"^([+-]?(?:\d+(?:\.\d*)?|\.\d+))", text)
    if not match:
        raise ValueError("请输入数字，或从下拉菜单选择带‘磅/字号’说明的项目")
    return float(match.group(1))
