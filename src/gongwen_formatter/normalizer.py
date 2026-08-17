import re

from .models import ParagraphRole


PROTECTED_TOKEN_RE = re.compile(
    r"https?://\S+|www\.\S+|[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}|[A-Za-z]:\\\S+|\\\\\S+|\b\d+\.\d+\b|\b[A-Za-z]+[-_/A-Za-z0-9.]*\b"
)
NUMERIC_DATE_RE = re.compile(r"^(\d{4})\s*(?:年|[./-])\s*(\d{1,2})\s*(?:月|[./-])\s*(\d{1,2})\s*日?$")
DECIMAL_PREFIX_RE = re.compile(r"^(\d{1,3}(?:\.\d{1,3}){1,3})(?:[.．、]|\s+|(?=[^\d.]))\s*")


def is_cjk(char):
    return bool(char and ("\u3400" <= char <= "\u4dbf" or "\u4e00" <= char <= "\u9fff"))


def _protected_positions(text):
    positions = set()
    for match in PROTECTED_TOKEN_RE.finditer(text):
        positions.update(range(match.start(), match.end()))
    return positions


def normalize_chinese_punctuation(text):
    if not text:
        return text
    protected = _protected_positions(text)
    mapping = {",": "，", ";": "；", ":": "：", "?": "？", "!": "！"}
    chars = list(text)
    for index, char in enumerate(chars):
        if index in protected or char not in mapping:
            continue
        prev_char = chars[index - 1] if index > 0 else ""
        next_char = chars[index + 1] if index + 1 < len(chars) else ""
        if is_cjk(prev_char) or is_cjk(next_char):
            chars[index] = mapping[char]
    for index, char in enumerate(chars):
        if index in protected:
            continue
        if char == "(" and index + 1 < len(chars) and is_cjk(chars[index + 1]):
            chars[index] = "（"
        elif char == ")" and index > 0 and is_cjk(chars[index - 1]):
            chars[index] = "）"
    return "".join(chars)


def normalize_heading_prefix(text, role):
    if role in (
        ParagraphRole.TITLE,
        ParagraphRole.SUBTITLE,
        ParagraphRole.HEADING_1,
        ParagraphRole.HEADING_2,
        ParagraphRole.HEADING_3,
        ParagraphRole.HEADING_4,
    ):
        text = re.sub(r"^\s*#{1,4}[ \t]+", "", text, count=1)
    if role == ParagraphRole.HEADING_1:
        numeric = re.match(r"^(\d{1,3})(?:[、.．]|\s+)\s*", text)
        if numeric:
            return _chinese_number(int(numeric.group(1))) + "、" + text[numeric.end() :]
        return re.sub(r"^([一二三四五六七八九十百]+)[.．、]\s*", r"\1、", text, count=1)
    if role == ParagraphRole.HEADING_2:
        decimal = DECIMAL_PREFIX_RE.match(text)
        if decimal:
            ordinal = int(decimal.group(1).split(".")[-1])
            return "（%s）%s" % (_chinese_number(ordinal), text[decimal.end() :])
        return re.sub(r"^[（(]([一二三四五六七八九十百]+)[）)]\s*", r"（\1）", text, count=1)
    if role == ParagraphRole.HEADING_3:
        decimal = DECIMAL_PREFIX_RE.match(text)
        if decimal:
            ordinal = int(decimal.group(1).split(".")[-1])
            return "%d.%s" % (ordinal, text[decimal.end() :])
        return re.sub(r"^(\d{1,3})[.、．]\s*", r"\1.", text, count=1)
    if role == ParagraphRole.HEADING_4:
        decimal = DECIMAL_PREFIX_RE.match(text)
        if decimal:
            ordinal = int(decimal.group(1).split(".")[-1])
            return "（%d）%s" % (ordinal, text[decimal.end() :])
        return re.sub(r"^[（(](\d{1,3})[）)]\s*", r"（\1）", text, count=1)
    return text


def _chinese_number(value):
    value = int(value)
    digits = "零一二三四五六七八九"
    if value < 10:
        return digits[value]
    if value < 100:
        tens, ones = divmod(value, 10)
        prefix = "" if tens == 1 else digits[tens]
        return prefix + "十" + (digits[ones] if ones else "")
    if value < 1000:
        hundreds, remainder = divmod(value, 100)
        if not remainder:
            return digits[hundreds] + "百"
        if remainder < 10:
            return digits[hundreds] + "百零" + digits[remainder]
        return digits[hundreds] + "百" + _chinese_number(remainder)
    return str(value)


def normalize_date(text):
    match = NUMERIC_DATE_RE.match(text.strip())
    if not match:
        return text
    year, month, day = match.groups()
    return "%s年%d月%d日" % (year, int(month), int(day))


def normalize_text(text, role, rules):
    normalized = text
    if role in (
        ParagraphRole.TITLE,
        ParagraphRole.SUBTITLE,
        ParagraphRole.RECIPIENT,
        ParagraphRole.BODY,
        ParagraphRole.HEADING_1,
        ParagraphRole.HEADING_2,
        ParagraphRole.HEADING_3,
        ParagraphRole.HEADING_4,
        ParagraphRole.ATTACHMENT,
        ParagraphRole.SIGNATURE,
        ParagraphRole.DATE,
    ):
        # Tabs/full-width spaces used as visual indentation would stack with
        # the paragraph's real first-line indent after formatting.
        normalized = re.sub(r"^[ \t\u3000]+", "", normalized)
    if rules.heading_punctuation:
        normalized = normalize_heading_prefix(normalized, role)
    if rules.dates and role == ParagraphRole.DATE:
        normalized = normalize_date(normalized)
    if rules.chinese_punctuation and role not in (ParagraphRole.TITLE, ParagraphRole.SUBTITLE, ParagraphRole.DATE):
        normalized = normalize_chinese_punctuation(normalized)
    return normalized


def paragraph_is_simple_for_text_change(paragraph):
    forbidden = ".//w:drawing | .//w:pict | .//w:txbxContent | .//w:fldChar | .//w:instrText | .//w:hyperlink | .//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference | .//w:ins | .//w:del"
    return not bool(paragraph._p.xpath(forbidden))


def replace_text_preserving_runs(paragraph, new_text):
    runs = paragraph.runs
    old_text = "".join(run.text for run in runs)
    if old_text == new_text:
        return True
    if not runs:
        return False
    if len(old_text) == len(new_text):
        cursor = 0
        for run in runs:
            length = len(run.text)
            run.text = new_text[cursor : cursor + length]
            cursor += length
        return True
    nonempty = [run for run in runs if run.text]
    if len(nonempty) == 1:
        nonempty[0].text = new_text
        return True
    return False
