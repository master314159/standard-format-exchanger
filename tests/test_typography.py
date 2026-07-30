import unittest

from gongwen_formatter.typography import (
    current_line_spacing_choice,
    font_size_choice,
    line_spacing_choice,
    line_spacing_choices,
    parse_line_spacing_setting,
    parse_measurement,
)


class TypographyTests(unittest.TestCase):
    def test_font_size_labels_include_chinese_size_names(self):
        self.assertEqual(font_size_choice(16), "16 磅（三号）")
        self.assertEqual(font_size_choice(10.5), "10.5 磅（五号）")
        self.assertEqual(font_size_choice(20), "20 磅")

    def test_line_spacing_label_explains_official_document_value(self):
        self.assertIn("公文每页 22 行", line_spacing_choice(28.95))
        self.assertIn("固定值", line_spacing_choice(24))

    def test_measurement_parser_accepts_labels_numbers_and_size_names(self):
        self.assertEqual(parse_measurement("16 磅（三号）"), 16)
        self.assertEqual(parse_measurement("28.95 pt"), 28.95)
        self.assertEqual(parse_measurement("三号"), 16)

    def test_line_spacing_supports_exact_and_multiple_modes(self):
        self.assertIn("单倍行距", line_spacing_choices())
        self.assertIn("1.5 倍行距", line_spacing_choices())
        exact = parse_line_spacing_setting("28.95 磅（公文每页 22 行常用值）")
        self.assertEqual(exact["line_spacing_mode"], "exact")
        self.assertEqual(exact["line_spacing_pt"], 28.95)
        one_half = parse_line_spacing_setting("1.5 倍行距")
        self.assertEqual(one_half["line_spacing_mode"], "one_and_half")
        self.assertEqual(one_half["line_spacing_multiple"], 1.5)
        custom = parse_line_spacing_setting("1.3倍行距")
        self.assertEqual(custom["line_spacing_mode"], "multiple")
        self.assertEqual(current_line_spacing_choice(custom), "1.3 倍行距")
