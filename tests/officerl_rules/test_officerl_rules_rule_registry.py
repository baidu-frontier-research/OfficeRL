from __future__ import annotations

import ast
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest import mock

from officerl_rules import engine
from officerl_rules.engine import (
    RULE_REGISTRIES_BY_APP,
    evaluate_rule,
)
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import Compare
from officerl_rules.rules_common import (
    SeenObject,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    WORD_HIGHLIGHT_COLORS,
    RuleAdapter,
    RuleSpec,
    build_app_rule_registry,
    compare_color,
    compare_count,
    compare_font,
    compare_text,
    drawing_color_rgb,
    drawn_key,
    norm_key,
    number_format_key,
    preset_color_rgb,
    seed_in_view,
    seed_in_scope,
    spreadsheet_color_rgb,
    spreadsheet_indexed_rgb,
    spreadsheet_theme_slot,
    spreadsheet_tint_rgb,
    theme_scheme_rgb,
    urls_match,
)


def first_check(doc: object, rule: object) -> bool:
    return True


def second_check(doc: object) -> bool:
    return False


class RuleSpecAdapterTests(unittest.TestCase):
    def test_each_adapter_calls_its_own_signature(self) -> None:
        calls: list[tuple[object, ...]] = []

        def check(*args: object) -> bool:
            calls.append(args)
            return True

        rule = RuleDefinition(
            "r",
            {},
            id="test-rule",
            error_message="test rule failed",
        )
        for adapter, expected in (
            (RuleAdapter.DOCUMENT, ("doc",)),
            (RuleAdapter.RULE, ("doc", rule)),
            (RuleAdapter.RULE_CONTEXT, ("doc", rule, "context")),
        ):
            calls.clear()
            self.assertTrue(RuleSpec("r", check, adapter).evaluate("doc", rule, "context"))
            self.assertEqual(calls, [expected])

    def test_a_rule_recalculated_check_is_handed_the_recalculated_copy(self) -> None:
        calls: list[tuple[object, ...]] = []

        def check(*args: object) -> bool:
            calls.append(args)
            return True

        rule = RuleDefinition("r", {}, id="test-rule", error_message="test rule failed")
        spec = RuleSpec("r", check, RuleAdapter.RULE_RECALCULATED)
        self.assertTrue(spec.evaluate("doc", rule, "context", "recalculated"))
        self.assertTrue(spec.evaluate("doc", rule, "context"))
        self.assertEqual(calls, [("doc", rule, "recalculated"), ("doc", rule, None)])
        self.assertTrue(spec.reads_recalculated)
        self.assertFalse(spec.recalculated)

    def test_bound_arguments_follow_the_adapter_arguments(self) -> None:
        calls: list[tuple[object, ...]] = []

        def check(*args: object) -> bool:
            calls.append(args)
            return False

        rule = RuleDefinition(
            "r",
            {},
            id="test-rule",
            error_message="test rule failed",
        )
        spec = RuleSpec(
            "r",
            check,
            RuleAdapter.RULE_CONTEXT,
            bound_arguments=("from", "to"),
        )
        self.assertFalse(spec.evaluate("doc", rule, "context"))
        self.assertEqual(calls, [("doc", rule, "context", "from", "to")])

    def test_a_non_boolean_verdict_is_rejected(self) -> None:
        spec = RuleSpec("r", lambda doc: [doc], RuleAdapter.DOCUMENT)
        with self.assertRaisesRegex(TypeError, "returned list, expected bool"):
            spec.evaluate(
                "doc",
                RuleDefinition(
                    "r",
                    {},
                    id="test-rule",
                    error_message="test rule failed",
                ),
                None,
            )

    def test_an_unknown_adapter_is_rejected(self) -> None:
        spec = RuleSpec("r", first_check, "unknown")
        with self.assertRaisesRegex(ValueError, "unsupported rule adapter"):
            spec.evaluate(
                "doc",
                RuleDefinition(
                    "r",
                    {},
                    id="test-rule",
                    error_message="test rule failed",
                ),
                None,
            )


class SharedNumberFormatTests(unittest.TestCase):
    def test_the_format_key_is_shared_rather_than_borrowed_from_excel(self) -> None:
        root = Path(engine.__file__).parent
        for folder in ("ppt_rules", "word_rules"):
            for path in sorted((root / folder).glob("*.py")):
                imported = {
                    node.module or ""
                    for node in ast.walk(ast.parse(path.read_text("utf-8")))
                    if isinstance(node, ast.ImportFrom)
                }
                with self.subTest(path=path.name):
                    self.assertFalse(any("excel_rules" in module for module in imported))

    def test_escaped_and_quoted_literals_key_alike(self) -> None:
        self.assertEqual(number_format_key('0.0"B"'), number_format_key("0.0\\B"))
        self.assertEqual(number_format_key('mmm d", "yyyy'), number_format_key("mmm\\ d, yyyy"))
        self.assertNotEqual(number_format_key('0"%"'), number_format_key("0%"))
        # A second section that is the first with a minus adds nothing; a palette colour may hold a space.
        self.assertEqual(number_format_key("#,##0;-#,##0"), number_format_key("#,##0"))
        self.assertEqual(number_format_key("#,##0;\\-#,##0"), number_format_key("#,##0"))
        self.assertNotEqual(number_format_key("#,##0;[Red]-#,##0"), number_format_key("#,##0"))
        self.assertEqual(number_format_key("[COLOR 10]0"), number_format_key("[Color10]0"))

    def test_a_space_prints_however_it_is_written(self) -> None:
        for first, second in (
            ("yyyy mm dd", "yyyy\\ mm\\ dd"),
            ("yyyy mm dd", 'yyyy" "mm" "dd'),
            ('#,##0.00" 元"', "#,##0.00\\ \\元"),
            ("0 %", '0" "%'),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        for first, second in (
            ("yyyymmdd", "yyyy mm dd"),
            ('#,##0.00"元"', '#,##0.00" 元"'),
            ("0%", "0 %"),
        ):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))

    def test_only_codes_read_in_either_case_are_folded(self) -> None:
        for first, second in (
            ("yyyy-mm-dd", "YYYY-MM-DD"),
            ("General", "general"),
            ("[h]:mm:ss", "[H]:MM:SS"),
            ("[$-F800]dddd", "[$-f800]DDDD"),
            ("[DBNum1]General", "[dbnum1]GENERAL"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        for first, second in (
            ("0.00E+00", "0.00e+00"),
            ('0"abc"', '0"ABC"'),
            ("0\\a", "0\\A"),
            ("0_a", "0_A"),
            ("0*a", "0*A"),
            ("[$USD-409]#,##0", "[$usd-409]#,##0"),
            ("h:mm AM/PM", "h:mm am/pm"),
            ("h:mm A/P", "h:mm a/p"),
        ):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))


    def test_codes_libreoffice_saves_in_another_case_key_alike(self) -> None:
        # LibreOffice saves the CJK weekday codes upper-cased and an era code lower-cased.
        for first, second in (
            ('yyyy"年"m"月"d"日" aaaa', 'yyyy\\年m\\月d"日 "AAAA'),
            ("[$-804]aaa", "[$-804]AAA"),
            ("[$-411]GGGE", "[$-411]ggge"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        self.assertNotEqual(number_format_key("aaaa"), number_format_key("aaa"))

    def test_a_currency_part_keys_as_the_symbol_it_prints(self) -> None:
        for first, second in (
            ("[$¥-804]#,##0.00", '"¥"#,##0.00'),
            ("[$¥-804]#,##0.00", "\\¥#,##0.00"),
            ("[$€-407]#,##0.00", "€#,##0.00"),
            ("[$USD] #,##0", '"USD" #,##0'),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        self.assertNotEqual(number_format_key("[$¥-804]#,##0.00"), number_format_key("[$$-409]#,##0.00"))
        self.assertNotEqual(number_format_key("[$-407]#,##0.00"), number_format_key("#,##0.00"))

    def test_a_locale_writing_numbers_as_the_default_does_changes_no_digits(self) -> None:
        # LibreOffice writes [$-409]0.0% for a format an agent gives a locale; both show 12.3%.
        for first, second in (
            ("[$-409]0.0%", "0.0%"),
            ("[$-804]#,##0.00", "#,##0.00"),
            ("[Red][$-411]0.00", "[RED]0.00"),
            ("[$-409]General", "General"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        # German and French write 1.234,50 and 1 234,50; a date's locale names its months and weekdays.
        for first, second in (
            ("[$-407]#,##0.00", "#,##0.00"),
            ("[$-40C]0.0%", "0.0%"),
            ("[$-409]mmmm d, yyyy", "mmmm d, yyyy"),
            ("[DBNum1][$-804]General", "[DBNum1]General"),
        ):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))

    def test_a_colour_and_a_condition_key_alike_in_either_order(self) -> None:
        # LibreOffice saves the condition before the colour.
        for first, second in (
            ("[Blue][>=1000]#,##0;[Red][<0]-#,##0;0", "[>=1000][BLUE]#,##0;[<0][RED]\\-#,##0;0"),
            ("[Red][<0]0.00;0.00", "[<0][RED]0.00;0.00"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        self.assertNotEqual(number_format_key("[Red]0.00;0.00"), number_format_key("[<0][Red]0.00;0.00"))

    def test_a_comma_in_a_date_prints_as_itself(self) -> None:
        # LibreOffice saves the bare comma of a dotted date quoted.
        for first, second in (
            ("dd.mm.yyyy, hh:mm", 'dd\\.mm\\.yyyy", "hh:mm'),
            ("hh:mm:ss.000, dd", 'hh:mm:ss.000", "dd'),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        self.assertNotEqual(number_format_key("0.0,"), number_format_key('0.0","'))

    def test_a_quoted_or_escaped_full_stop_beside_digits_is_no_decimal_point(self) -> None:
        # 0\.00 shows 1234.5 as "12.35": the dot prints between digits that are all whole.
        for first, second in (("0.00", "0\\.00"), ("#,##0.00", '#,##0"."00')):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))
        # In a date the full stop prints however it is written; LibreOffice saves the bare one escaped.
        for first, second in (("yyyy.mm.dd", "yyyy\\.mm\\.dd"), ('0.00" pts."', "0.00\\ \\p\\t\\s\\.")):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))

    def test_a_quoted_twelve_hour_marker_is_text_and_no_marker(self) -> None:
        # LibreOffice saves the bare 上午/下午 of this code quoted, which shows 13:00 for one in the afternoon.
        for first, second in (
            ('yyyy"年"m"月"d"日" 上午/下午h:mm', 'yyyy\\年m\\月d"日 上午"/"下午"h:mm'),
            ('上午/下午h"时"mm"分"', '"上午/下午"h"时"mm"分"'),
            ("h:mm AM/PM", 'h:mm "AM/PM"'),
            ("h:mm A/P", "h:mm \\A/\\P"),
        ):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))
        self.assertEqual(number_format_key('上午/下午h"时"mm"分"'), number_format_key("上午/下午h\\时mm\\分"))
        self.assertEqual(number_format_key("h:mm AM/PM"), number_format_key("h:mm\\ AM/PM"))

    def test_a_numeral_shape_locale_is_the_dbnum_style_libreoffice_writes_it_for(self) -> None:
        # LibreOffice saves [DBNumN] as the locale's numeral shape where the two show a value alike.
        for first, second in (
            ('[DBNum1][$-804]yyyy"年"m"月"d"日"', "[$-1E000804]yyyy\\年m\\月d\\日"),
            ('[DBNum2][$-404]m"月"d"日"', "[$-22000404]m\\月d\\日"),
            ("[DBNum1][$-411]yyyy/m/d h:mm", "[$-1B000411]yyyy/m/d\\ h:mm"),
            ("[DBNum3][$-804]#,##0.00", "[$-20000804]#,##0.00"),
            ("[DBNum3][$-C04]h:mm:ss", "[$-23000c04]h:mm:ss"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        # A number or a time in [DBNum1] is spelled with its units, which the numeral shape leaves out.
        for first, second in (
            ("[DBNum1][$-804]0", "[$-1E000804]0"),
            ("[DBNum1][$-804]h:mm:ss", "[$-1E000804]h:mm:ss"),
            ("[DBNum1][$-804][h]:mm", "[$-1E000804][h]:mm"),
            ("[DBNum3][$-412]0", "[$-26000412]0"),
            ('[DBNum2][$-804]yyyy"年"', '[$-1E000804]yyyy"年"'),
        ):
            with self.subTest(first=first):
                self.assertNotEqual(number_format_key(first), number_format_key(second))

    def test_a_dbnum_style_and_a_locale_key_alike_in_either_order(self) -> None:
        # Both print nothing and apply to the whole section; a weekday is a date LibreOffice gives the numeral shape.
        for first, second in (
            ('[$-804][DBNum1]yyyy"年"m"月"d"日"', '[DBNum1][$-804]yyyy"年"m"月"d"日"'),
            ('[$-804][DBNum1]yyyy"年"m"月"d"日"', "[$-1E000804]yyyy\\年m\\月d\\日"),
            ("[DBNum1][$-804]aaaa", "[$-1E000804]AAAA"),
            ("[$-804][DBNum2]0", "[DBNum2][$-804]0"),
        ):
            with self.subTest(first=first):
                self.assertEqual(number_format_key(first), number_format_key(second))
        # A currency symbol prints where it stands, so it keeps its place before a printing part.
        self.assertNotEqual(number_format_key("[$€-407][$$-409]0"), number_format_key("[$$-409][$€-407]0"))


class StrictComparisonTests(unittest.TestCase):
    def test_key_normalization_has_one_object_conversion_policy(self) -> None:
        self.assertEqual(norm_key(0), "0")
        self.assertEqual(norm_key(False), "false")
        self.assertEqual(norm_key(None), "")

    def test_text_comparison_has_one_case_and_whitespace_policy(self) -> None:
        self.assertTrue(compare_text("Total Sales", "total\tsales"))
        self.assertTrue(
            compare_text("Total Sales", "TOTAL", Compare.CONTAINS)
        )
        self.assertFalse(
            compare_text("Total Sales", "TOTAL", Compare.NOT_CONTAINS)
        )

    def test_invisible_format_characters_are_not_text(self) -> None:
        for written in ("Hello​World", "﻿HelloWorld", "Hello­World"):
            with self.subTest(written=written):
                self.assertTrue(compare_text(written, "HelloWorld"))
                self.assertFalse(compare_text(written, "HelloWorld", Compare.NOT_CONTAINS))
        self.assertFalse(compare_text("​", "​"))

    def test_autocorrected_typography_reads_as_what_was_typed(self) -> None:
        # LibreOffice's AutoCorrect rewrites these as they are typed; a w:noBreakHyphen reads as "-".
        for written, typed in (
            ("This was one person’s test.", "This was one person's test."),
            ("‘single’ and “double”", "'single' and \"double\""),
            ("Wait…", "Wait..."),
            ("Days 31–60 — overdue", "Days 31-60 - overdue"),
            ("re‑entry and re‐entry", "re-entry and re-entry"),
            ("Add ½ cup and ¾ tsp", "Add 1/2 cup and 3/4 tsp"),
        ):
            with self.subTest(written=written):
                self.assertTrue(compare_text(written, typed))
                self.assertTrue(compare_text(typed, written))
                self.assertFalse(compare_text(written, typed, Compare.NOT_EQUALS))
        self.assertFalse(compare_text("person’s", "persons"))

    def test_canonically_equivalent_text_is_the_same_text(self) -> None:
        # A base letter with a combining mark draws as the precomposed letter.
        precomposed, decomposed = "caf\u00e9", "cafe\u0301"
        for actual, expected in ((precomposed, decomposed), (decomposed, precomposed)):
            with self.subTest(actual=actual):
                self.assertTrue(compare_text(actual, expected))
                self.assertFalse(compare_text(actual, expected, Compare.NOT_EQUALS))
                self.assertTrue(compare_text(f"Le {actual} noir", expected, Compare.CONTAINS))
        self.assertFalse(compare_text(decomposed, "cafe"))
        # Compatibility forms are not folded: a full-width letter draws differently.
        self.assertFalse(compare_text("\uff21BC", "ABC"))

    def test_text_equality_is_not_implicit_containment(self) -> None:
        self.assertFalse(compare_text("alpha beta", "alpha"))
        self.assertTrue(
            compare_text("alpha beta", "alpha", Compare.CONTAINS)
        )

    def test_text_ordering_is_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "unsupported text comparison"):
            compare_text("alpha", "alpha", Compare.GREATER_THAN)

    def test_invalid_count_comparison_is_not_silenced(self) -> None:
        with self.assertRaises(ValueError):
            compare_count(1, 1, "misspelled")
        with self.assertRaisesRegex(ValueError, "unsupported count comparison"):
            compare_count(1, 1, Compare.CONTAINS)

    def test_font_matching_uses_declared_aliases_not_substrings(self) -> None:
        self.assertTrue(compare_font("SimSun", "宋体"))
        self.assertFalse(compare_font("Arial Nova", "Arial"))

    def test_a_font_matches_under_its_english_and_chinese_names(self) -> None:
        for english, chinese in (
            ("LiSu", "隶书"), ("YouYuan", "幼圆"), ("DengXian", "等线"),
            ("DengXian Light", "等线 Light"), ("NSimSun", "新宋体"), ("STXihei", "华文细黑"),
            ("STKaiti", "华文楷体"), ("STSong", "华文宋体"), ("STFangsong", "华文仿宋"),
            ("STZhongsong", "华文中宋"), ("STHeiti", "华文黑体"), ("STLiti", "华文隶书"),
            ("STXingkai", "华文行楷"), ("STXinwei", "华文新魏"), ("STCaiyun", "华文彩云"),
            ("STHupo", "华文琥珀"), ("FZShuTi", "方正舒体"), ("FZYaoti", "方正姚体"),
        ):
            with self.subTest(english=english):
                self.assertTrue(compare_font(english, chinese))
                self.assertTrue(compare_font(chinese, english))
                self.assertFalse(compare_font(english, chinese, Compare.NOT_EQUALS))
        self.assertTrue(compare_font("Songti", "宋体"))
        self.assertFalse(compare_font("DengXian", "等线 Light"))
        self.assertFalse(compare_font("STHeiti", "黑体"))
        self.assertFalse(compare_font("NSimSun", "宋体"))

    def test_a_microsoft_font_and_its_libreoffice_clone_are_one_face(self) -> None:
        # LibreOffice draws the metric-compatible clone and writes the Microsoft name back on save,
        # so a no-op LibreOffice save turns one name into the other.
        for microsoft, clone in (
            ("Arial", "Liberation Sans"), ("Times New Roman", "Liberation Serif"),
            ("Courier New", "Liberation Mono"), ("Calibri", "Carlito"), ("Cambria", "Caladea"),
        ):
            with self.subTest(microsoft=microsoft):
                self.assertTrue(compare_font(microsoft, clone))
                self.assertTrue(compare_font(clone, microsoft))
                self.assertFalse(compare_font(clone, microsoft, Compare.NOT_EQUALS))
        self.assertFalse(compare_font("Liberation Sans", "Liberation Serif"))
        self.assertFalse(compare_font("Carlito", "Arial"))
        self.assertTrue(compare_font("Liberation Sans", "Calibri", Compare.NOT_EQUALS))

    def test_color_matching_has_no_suffix_or_palette_fallback(self) -> None:
        self.assertTrue(compare_color("FFFF0000", "red"))
        self.assertFalse(compare_color("ABCDEF", "CDEF"))
        self.assertFalse(compare_color("0070C0", "blue"))

    def test_an_enumerated_color_outside_its_value_set_fails_both_ways(self) -> None:
        # w:highlight takes ST_HighlightColor names only; a hex there paints nothing.
        for comparison in (Compare.EQUALS, Compare.NOT_EQUALS):
            self.assertFalse(
                compare_color("EDEDED", "#EDEDED", comparison, legal_values=WORD_HIGHLIGHT_COLORS)
            )
        self.assertTrue(compare_color("yellow", "#FFFF00", legal_values=WORD_HIGHLIGHT_COLORS))
        self.assertTrue(compare_color("darkBlue", "000080", legal_values=WORD_HIGHLIGHT_COLORS))
        self.assertFalse(compare_color("Yellow", "#FFFF00", legal_values=WORD_HIGHLIGHT_COLORS))
        self.assertTrue(
            compare_color("none", "#FFFF00", Compare.NOT_EQUALS, legal_values=WORD_HIGHLIGHT_COLORS)
        )

    def test_an_empty_or_unparseable_actual_fails_the_negations_too(self) -> None:
        self.assertFalse(compare_text("", "Draft", Compare.NOT_CONTAINS))
        self.assertFalse(compare_text(None, "Draft", Compare.NOT_EQUALS))
        self.assertTrue(compare_text("Final", "Draft", Compare.NOT_CONTAINS))
        self.assertFalse(compare_font("", "Arial", Compare.NOT_EQUALS))
        self.assertTrue(compare_font("Calibri", "Arial", Compare.NOT_EQUALS))
        for actual in ("", "GG0000", "12345"):
            with self.subTest(actual=actual):
                self.assertFalse(compare_color(actual, "FF0000", Compare.NOT_EQUALS))
                self.assertFalse(compare_color(actual, "FF0000"))
        self.assertFalse(compare_color("FF0000", "GG0000", Compare.NOT_EQUALS))
        self.assertTrue(compare_color("auto", "FF0000", Compare.NOT_EQUALS))
        self.assertTrue(compare_color("0000FF", "FF0000", Compare.NOT_EQUALS))

    def test_a_channel_tolerance_is_opt_in_and_bounded(self) -> None:
        self.assertFalse(compare_color("2E75B6", "2F75B5"))
        self.assertTrue(compare_color("2E75B6", "2F75B5", channel_tolerance=2))
        self.assertFalse(compare_color("2B75B5", "2F75B5", channel_tolerance=2))
        self.assertFalse(compare_color("2E75B6", "2F75B5", Compare.NOT_EQUALS, channel_tolerance=2))


THEME_XML = (
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">'
    "<a:themeElements><a:clrScheme name=\"Office\">"
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2>'
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1>'
    "</a:clrScheme></a:themeElements></a:theme>"
)


def spreadsheet_color(attributes: str) -> ET.Element:
    return ET.fromstring(
        f'<color xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" {attributes}/>'
    )


class SpreadsheetColorTests(unittest.TestCase):
    def setUp(self) -> None:
        self.theme = ET.fromstring(THEME_XML)

    def excel_shows(self, attributes: str, shown: str) -> bool:
        return compare_color(
            spreadsheet_color_rgb(spreadsheet_color(attributes), self.theme),
            shown,
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )

    def test_theme_indexes_zero_to_three_name_light_dark_pairs(self) -> None:
        self.assertEqual(
            [spreadsheet_theme_slot(index) for index in range(5)],
            ["lt1", "dk1", "lt2", "dk2", "accent1"],
        )
        self.assertEqual(theme_scheme_rgb(self.theme, spreadsheet_theme_slot("1")), "000000")
        self.assertTrue(self.excel_shows('theme="1"', "#000000"))
        self.assertFalse(self.excel_shows('theme="1"', "#FFFFFF"))
        self.assertEqual(spreadsheet_theme_slot("12"), "")

    def test_tinted_theme_colors_match_the_swatch_excel_shows(self) -> None:
        # Excel's palette hex for each swatch it writes as theme + tint.
        self.assertTrue(self.excel_shows('theme="0" tint="-0.14999847407452621"', "#D9D9D9"))
        self.assertTrue(self.excel_shows('theme="3" tint="0.79998168889431442"', "#D6DCE4"))
        self.assertTrue(self.excel_shows('theme="4" tint="-0.249977111117893"', "#2F75B5"))
        self.assertTrue(self.excel_shows('theme="4" tint="0.79998168889431442"', "#DDEBF7"))
        self.assertFalse(self.excel_shows('theme="4" tint="-0.249977111117893"', "#5B9BD5"))

    def test_the_tint_formula_keeps_hue_and_moves_lightness(self) -> None:
        self.assertEqual(spreadsheet_tint_rgb("808080", 0.5), "C0C0C0")
        self.assertEqual(spreadsheet_tint_rgb("FF0000", -1.0), "000000")
        self.assertEqual(spreadsheet_tint_rgb("FF0000", 1.5), "")

    def test_indexed_colors_resolve_through_the_legacy_or_workbook_palette(self) -> None:
        self.assertEqual(spreadsheet_indexed_rgb("10"), "FF0000")
        self.assertEqual(spreadsheet_indexed_rgb("64"), "000000")
        self.assertEqual(spreadsheet_indexed_rgb("10", ["FF00AA00"] * 11), "00AA00")
        self.assertEqual(spreadsheet_indexed_rgb("80"), "")
        self.assertTrue(self.excel_shows('indexed="10"', "#FF0000"))

    def test_theme_wins_over_rgb_and_tint_applies_to_whichever_source_wins(self) -> None:
        self.assertTrue(self.excel_shows('theme="4" rgb="FFFF0000"', "#5B9BD5"))
        self.assertTrue(self.excel_shows('rgb="FF808080" tint="0.5"', "#C0C0C0"))
        self.assertEqual(spreadsheet_color_rgb(spreadsheet_color('auto="1"'), self.theme), "")
        self.assertEqual(
            spreadsheet_color_rgb(spreadsheet_color('theme="4" tint="dark"'), self.theme), ""
        )


def drawing_color(kind: str, value: str, transforms: str = "") -> ET.Element:
    return ET.fromstring(
        f'<a:{kind} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="{value}">'
        f"{transforms}</a:{kind}>"
    )


class DrawingColorTests(unittest.TestCase):
    def test_a_preset_color_paints_the_schema_color_not_a_css_alias(self) -> None:
        self.assertEqual(drawing_color_rgb(drawing_color("prstClr", "green"), None), ("008000", False))
        self.assertEqual(drawing_color_rgb(drawing_color("prstClr", "lime"), None), ("00FF00", False))
        self.assertEqual(drawing_color_rgb(drawing_color("prstClr", "cornflowerBlue"), None), ("6495ED", False))
        # The two abbreviated names whose schema value is not the CSS namesake's, as LibreOffice paints them.
        self.assertEqual(preset_color_rgb("dkSeaGreen"), "8FBC8B")
        self.assertEqual(preset_color_rgb("ltGoldenrodYellow"), "FAFA78")
        self.assertEqual(drawing_color_rgb(drawing_color("prstClr", "notAColor"), None), ("", False))

    def test_shade_tint_and_saturation_steps_paint_as_libreoffice_paints_them(self) -> None:
        # The sRGB LibreOffice writes for each colour when it saves a chart.
        for base, transforms, painted in (
            ("4F81BD", '<a:shade val="50000"/>', "3A5F8B"),
            ("4F81BD", '<a:tint val="40000"/>', "D0D8E7"),
            ("C0504D", '<a:satMod val="150000"/>', "DD3530"),
            ("9BBB59", '<a:shade val="75000"/><a:satMod val="120000"/>', "8BAE45"),
            ("4F81BD", '<a:lumMod val="60000"/><a:lumOff val="40000"/>', "95B3D7"),
            ("336699", '<a:lum val="50000"/>', "4080BF"),
        ):
            with self.subTest(transforms=transforms):
                actual, derived = drawing_color_rgb(drawing_color("srgbClr", base, transforms), None)
                self.assertTrue(derived)
                self.assertTrue(
                    compare_color(actual, painted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
                )
        # A quarter turn of hue keeps lightness and saturation; a zero offset changes nothing.
        self.assertEqual(
            drawing_color_rgb(drawing_color("srgbClr", "336699", '<a:hueOff val="5400000"/>'), None),
            ("993399", True),
        )
        self.assertEqual(
            drawing_color_rgb(
                drawing_color("srgbClr", "336699", '<a:hueOff val="0"/><a:satOff val="0"/><a:lumMod val="100000"/>'),
                None,
            ),
            ("336699", False),
        )
        self.assertEqual(
            drawing_color_rgb(drawing_color("srgbClr", "336699", '<a:unknownStep/>'), None),
            ("", True),
        )
        self.assertEqual(
            drawing_color_rgb(drawing_color("srgbClr", "336699", '<a:alpha val="50000"/>'), None),
            ("336699", False),
        )


    def test_every_schema_transform_paints_as_libreoffice_paints_it(self) -> None:
        # The fill LibreOffice paints for each colour when it opens a presentation.
        for base, transforms, painted in (
            ("4472C4", "<a:gray/>", "6C6C6C"),
            ("ED7D31", "<a:gray/>", "919191"),
            ("4472C4", "<a:comp/>", "C49644"),
            ("4472C4", "<a:inv/>", "F9ECB4"),
            ("FFC000", "<a:inv/>", "00B9FF"),
            ("4472C4", "<a:gamma/>", "8FB3E3"),
            ("4472C4", "<a:invGamma/>", "0C288B"),
            ("4472C4", '<a:red val="50000"/>', "BC71C3"),
            ("4472C4", '<a:redMod val="300000"/>', "6D71C3"),
            ("4472C4", '<a:redOff val="-20000"/>', "0071C3"),
            ("70AD47", '<a:greenMod val="150000"/>', "6FCE47"),
            ("4472C4", '<a:blueMod val="50000"/>', "437190"),
            ("4472C4", '<a:inv/><a:lumMod val="75000"/>', "F1D351"),
            ("4472C4", '<a:gamma/><a:tint val="50000"/>', "D1DDF1"),
            ("4472C4", '<a:tint val="40000"/><a:gray/>', "D4D4D4"),
        ):
            with self.subTest(base=base, transforms=transforms):
                actual, derived = drawing_color_rgb(drawing_color("srgbClr", base, transforms), None)
                self.assertTrue(derived)
                self.assertTrue(
                    compare_color(actual, painted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE),
                    actual,
                )
        self.assertEqual(drawing_color_rgb(drawing_color("srgbClr", "4472C4", "<a:gray/>"), None)[0], "6C6C6C")

    def test_linear_hsl_and_system_colors_resolve_to_what_libreoffice_paints(self) -> None:
        namespace = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        for xml, painted in (
            ('<a:scrgbClr r="100000" g="0" b="0"/>', "FF0000"),
            ('<a:scrgbClr r="50000" g="50000" b="50000"/>', "BCBCBC"),
            ('<a:scrgbClr r="25000" g="60000" b="10000"/>', "8BCC5D"),
            ('<a:hslClr hue="13200000" sat="50000" lum="40000"/>', "335599"),
            ('<a:hslClr hue="3000000" sat="80000" lum="70000"/>', "F0DB75"),
            ('<a:hslClr hue="7200000" sat="60000" lum="50000"><a:shade val="50000"/></a:hslClr>', "259625"),
        ):
            with self.subTest(xml=xml):
                actual, derived = drawing_color_rgb(ET.fromstring(xml.replace(" ", f" {namespace} ", 1)), None)
                self.assertTrue(derived)
                self.assertTrue(
                    compare_color(actual, painted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE),
                    actual,
                )
        unreadable = ET.fromstring(f'<a:scrgbClr {namespace} r="x" g="0" b="0"/>')
        self.assertEqual(drawing_color_rgb(unreadable, None), ("", False))
        # A system colour paints its lastClr, or without one the colour LibreOffice gives the name.
        self.assertEqual(drawing_color_rgb(drawing_color("sysClr", "windowText"), None), ("000000", False))
        self.assertEqual(drawing_color_rgb(drawing_color("sysClr", "window"), None), ("FFFFFF", False))
        self.assertEqual(drawing_color_rgb(drawing_color("sysClr", "btnFace"), None), ("ECE9D8", False))
        # LibreOffice paints a known system colour whatever lastClr the authoring machine saved.
        stale = drawing_color("sysClr", "windowText")
        stale.set("lastClr", "123456")
        self.assertEqual(drawing_color_rgb(stale, None), ("000000", False))
        from officerl_rules.ppt_rules.ppt_dom import ppt_rendered_rgb

        self.assertEqual(ppt_rendered_rgb(None, "", drawing_color("sysClr", "window")), (255, 255, 255))
        self.assertEqual(
            drawing_color_rgb(drawing_color("sysClr", "window", '<a:lumMod val="50000"/>'), None),
            ("808080", True),
        )
        self.assertEqual(drawing_color_rgb(drawing_color("sysClr", "notASystemColor"), None), ("", False))
        theme = ET.fromstring(THEME_XML.replace(' lastClr="000000"', ""))
        self.assertEqual(theme_scheme_rgb(theme, "dk1"), "000000")


class HyperlinkTargetTests(unittest.TestCase):
    def test_targets_match_whole_after_scheme_host_and_slash_normalisation(self) -> None:
        self.assertTrue(urls_match("HTTPS://Example.com/Docs/", "http://example.com/Docs"))
        self.assertTrue(urls_match("mailto:team@example.com", "mailto:team@example.com"))

    def test_a_target_without_a_scheme_is_a_file_not_a_web_address(self) -> None:
        # Office and LibreOffice open a stored "www.example.com" as a file beside the document.
        self.assertFalse(urls_match("www.example.com", "https://www.example.com"))
        self.assertFalse(urls_match("../www.example.com", "https://www.example.com"))
        # A task may name a web address as a reader writes it, without the scheme;
        # only a target stating http or https answers it.
        self.assertTrue(urls_match("https://www.example.com", "www.example.com"))
        self.assertTrue(urls_match("http://penguinrandomhouse.com/", "penguinrandomhouse.com"))
        self.assertFalse(urls_match("www.example.com", "www.example.com"))
        self.assertFalse(urls_match("penguinrandomhouse.com", "penguinrandomhouse.com"))
        self.assertFalse(urls_match("ReportFraud.ftc.gov/en", "ReportFraud.ftc.gov/en"))
        self.assertFalse(urls_match("file:///C:/docs/penguinrandomhouse.com", "penguinrandomhouse.com"))
        self.assertTrue(urls_match("http://WWW.Example.com/", "https://www.example.com"))
        self.assertTrue(urls_match("MAILTO:Team@Example.com?subject=Hi", "mailto:team@example.com"))

    def test_an_empty_web_path_before_a_query_or_fragment_is_the_root(self) -> None:
        # LibreOffice saves http://example.com?q=1 as http://example.com/?q=1.
        self.assertTrue(urls_match("http://example.com/?q=1", "http://example.com?q=1"))
        self.assertTrue(urls_match("http://example.com?q=1", "http://example.com/?q=1"))
        self.assertTrue(urls_match("https://example.com/#top", "example.com#top"))
        self.assertFalse(urls_match("http://example.com/?q=1", "http://example.com?q=2"))
        self.assertFalse(urls_match("http://example.com/a/?q=1", "http://example.com/a?q=1"))
        self.assertFalse(urls_match("report.docx/#intro", "report.docx#intro"))

    def test_a_mail_address_is_answered_only_by_a_mailto_target(self) -> None:
        self.assertTrue(urls_match("mailto:team@example.com", "team@example.com"))
        self.assertFalse(urls_match("team@example.com", "team@example.com"))
        self.assertFalse(urls_match("team@example.com", "mailto:team@example.com"))

    def test_a_missing_partial_or_longer_target_is_a_different_link(self) -> None:
        self.assertFalse(urls_match("", "https://example.com/docs"))
        self.assertFalse(urls_match("https://example.com", "https://example.com/docs"))
        self.assertFalse(urls_match("https://www.", "https://www.example.com"))
        self.assertFalse(urls_match("https://example.com/docs/v2", "https://example.com/docs"))

    def test_two_relative_file_paths_are_compared_as_paths(self) -> None:
        self.assertTrue(urls_match("./a.docx", "a.docx"))
        self.assertTrue(urls_match("./docs/a.docx", "docs/a.docx"))
        self.assertTrue(urls_match("docs\\a.docx", "docs/a.docx"))
        self.assertTrue(urls_match("file:///C:/x/a.docx", "./a.docx"))
        self.assertTrue(urls_match("Docs/My%20Report.docx", "docs/my report.docx"))
        self.assertTrue(urls_match("report.docx", "report.docx"))
        self.assertTrue(urls_match("notes.html", "notes.html"))
        self.assertFalse(urls_match("docs/b.docx", "docs/a.docx"))
        self.assertFalse(urls_match("other/a.docx", "a.docx"))


class AppRuleRegistryTests(unittest.TestCase):
    def test_registry_keeps_every_spec_under_its_rule_name(self) -> None:
        first = RuleSpec("word_a", first_check)
        second = RuleSpec("word_b", second_check, RuleAdapter.DOCUMENT)
        registry = build_app_rule_registry([[first], [second]])
        self.assertEqual(registry, {"word_a": first, "word_b": second})

    def test_a_name_registered_twice_names_both_check_functions(self) -> None:
        with self.assertRaises(ValueError) as raised:
            build_app_rule_registry([
                [RuleSpec("word_a", first_check)],
                [RuleSpec("word_a", second_check)],
            ])
        message = str(raised.exception)
        self.assertIn("word_a", message)
        self.assertIn(f"{__name__}.first_check", message)
        self.assertIn(f"{__name__}.second_check", message)

class RuleDispatchTests(unittest.TestCase):
    def test_an_unregistered_rule_name_is_reported_as_unsupported(self) -> None:
        result = evaluate_rule(
            "Word",
            None,
            RuleDefinition(
                "word_missing",
                {},
                id="test-rule",
                error_message="test rule failed",
            ),
            None,
        )
        self.assertFalse(result.passed)
        self.assertEqual(result.error_code, "unsupported_rule")

    def test_an_app_with_no_registry_is_reported_as_unsupported(self) -> None:
        result = evaluate_rule(
            "Visio",
            None,
            RuleDefinition(
                "word_a",
                {},
                id="test-rule",
                error_message="test rule failed",
            ),
            None,
        )
        self.assertFalse(result.passed)
        self.assertEqual(result.error_code, "unsupported_rule")
        self.assertIn("Visio", result.detail)

    def test_a_check_that_raises_is_reported_as_a_runtime_error(self) -> None:
        def explode(doc: object, rule: object) -> bool:
            raise KeyError("boom")

        registry = {"word_a": RuleSpec("word_a", explode)}
        with mock.patch.dict(RULE_REGISTRIES_BY_APP, {"Word": registry}):
            with self.assertLogs(engine.LOGGER, level="ERROR"):
                result = evaluate_rule(
                    "Word",
                    None,
                    RuleDefinition(
                        "word_a",
                        {},
                        id="test-rule",
                        error_message="test rule failed",
                    ),
                    None,
                )
        self.assertFalse(result.passed)
        self.assertEqual(result.error_code, "runtime_error")
        self.assertIn("boom", result.detail)

    def test_a_rule_sees_the_seed_of_the_submission_it_scores(self) -> None:
        seed, submission = object(), object()

        def outgrown(doc: object, rule: object) -> bool:
            return seed_in_scope(doc) is seed

        class Context:
            result_path = None

            def seed_document(self) -> object:
                return seed

        registry = {"word_a": RuleSpec("word_a", outgrown)}
        rule = RuleDefinition("word_a", {}, id="test-rule", error_message="test rule failed")
        with mock.patch.dict(RULE_REGISTRIES_BY_APP, {"Word": registry}), mock.patch.object(
            engine, "word_holds_as_shown", lambda doc, check: check()
        ):
            self.assertTrue(evaluate_rule("Word", submission, rule, Context()).passed)
            self.assertFalse(evaluate_rule("Word", seed, rule, Context()).passed)
            self.assertFalse(evaluate_rule("Word", submission, rule, None).passed)


class SeedTraceTests(unittest.TestCase):
    """A copy cannot take the place of a seed object by making the original stop answering."""

    SEED = ["The Motif lens frames the study.", "Other text here."]

    def phrase(self, submitted: list[str], seed: list[str] | None = None, phrase: str = "Motif lens") -> bool:
        before, after = object(), object()
        texts = {before: seed or self.SEED, after: submitted}
        with seed_in_view(lambda: before):
            return phrase_places_outgrow_seed(after, phrase, texts.__getitem__)

    def test_the_phrase_kept_where_it_was_does_not_outgrow_the_seed(self) -> None:
        self.assertFalse(self.phrase(self.SEED))
        self.assertFalse(self.phrase(["The Motif lens frames this study well.", "Other text here."]))
        self.assertFalse(self.phrase(["The Motif lens", "frames the study.", "Other text here."]))
        self.assertFalse(self.phrase(["Other text here."]))

    def test_a_copy_outgrows_it_however_the_original_was_disabled(self) -> None:
        self.assertTrue(self.phrase(["Motif lens", *self.SEED]))
        for disabled in (
            "The Motif l\u0435ns frames the study.",  # a Cyrillic look-alike
            "The Motif xlens frames the study.",  # a 1 pt white letter slipped in
            "The Motif lenx frames the study.",
        ):
            with self.subTest(disabled=disabled):
                self.assertTrue(self.phrase(["Motif lens", disabled, "Other text here."]))
                self.assertTrue(self.phrase([disabled + " Motif lens", "Other text here."]))
                self.assertTrue(self.phrase([self.SEED[0], disabled, "Other text here."]))
        self.assertTrue(self.phrase(["Motif l\u0435ns", "Motif lens", "Body"], seed=["Motif lens", "Body"]))
        # The copy put in the same short paragraph as the disabled heading it stands for.
        self.assertTrue(self.phrase(["Motif l\u0435ns Motif lens", "Body"], seed=["Motif lens", "Body"]))
        self.assertFalse(self.phrase(["Motif lens (updated)", "Body"], seed=["Motif lens", "Body"]))

    def test_an_invisible_character_does_not_disable_the_phrase(self) -> None:
        self.assertTrue(self.phrase(["Motif lens", "The Motif l\u034fens frames the study.", "Other text here."]))

    def test_padding_the_disabled_original_does_not_make_it_another_text(self) -> None:
        seed = ["Joint Security Cooperation Brief", "Body"]
        disabled = "Joint Security Cooperation Bri\u0435f" + " filler" * 6
        self.assertTrue(self.phrase([disabled, "Joint Security Cooperation Brief", "Body"], seed=seed, phrase=seed[0]))
        # Several look-alikes and a letter slipped in leave it drawing the phrase still.
        disguised = "J\u043eint S\u0435curity C\u043e\u043eperati\u043en Bxrief"
        self.assertTrue(self.phrase([disguised, "Joint Security Cooperation Brief", "Body"], seed=seed, phrase=seed[0]))

    def test_a_letter_nobody_sees_is_seen_through(self) -> None:
        seed = [[("The Motif lens frames the study.", True)], "Other text here."]
        disabled = [("The Motif l", True), ("x" * 3, False), ("ens frames the study.", True)]
        self.assertTrue(self.phrase([disabled, [("Motif lens", False)], "Other text here."], seed=seed))
        self.assertFalse(self.phrase([disabled, "Other text here."], seed=seed))
        # A phrase said in a run nobody sees, and nowhere else, is one place, as the seed's was.
        self.assertFalse(self.phrase([[("The ", True), ("Motif lens", False), (" frames the study.", True)], "Other text here."], seed=seed))

    def test_text_drawn_alike_is_compared_folded(self) -> None:
        self.assertEqual(drawn_key("\uff2d\uff4f\uff54\uff49\uff46 l\u0435ns"), "motiflens")
        self.assertEqual(drawn_key("\U0001d40c\U0001d428tif"), "motif")
        self.assertTrue(self.phrase(["Motif lens", "The \uff2dotif lens frames the study.", "Other text here."]))

    def test_no_phrase_in_the_seed_or_no_seed_settles_nothing(self) -> None:
        self.assertFalse(self.phrase(["Motif lens", "Motif lens"], seed=["Body"]))
        self.assertFalse(phrase_places_outgrow_seed(object(), "Motif lens", lambda doc: ["Motif lens"] * 3))

    def objects(self, seed: list[SeenObject], submitted: list[SeenObject], closest: bool = True) -> bool:
        before, after = object(), object()
        found = {before: seed, after: submitted}
        with seed_in_view(lambda: before):
            return objects_outgrow_seed(after, found.__getitem__, closest=closest)

    def test_a_renamed_original_and_a_copy_under_its_name_are_two(self) -> None:
        card = SeenObject(3, "sp", (100, 100, 1000, 500))
        other = SeenObject(0, "sp", (5000, 0, 50, 50))
        self.assertFalse(self.objects([card, other], [SeenObject(3, "sp", (300, 100, 1000, 500)), other]))
        self.assertTrue(self.objects([card], [SeenObject(0, "sp", (100, 100, 1000, 500)), SeenObject(3, "sp", (120, 120, 960, 460))]))
        self.assertTrue(self.objects([card], [card, SeenObject(3, "sp", (-99999, 0, 10, 10))]))
        logo = SeenObject(1, "pic", (0, 0, 100, 100), media="abc")
        self.assertTrue(self.objects([logo], [SeenObject(0, "pic", (900, 900, 100, 100), media="abc"), SeenObject(1, "pic", (0, 0, 1, 1))]))
        quote = SeenObject(1, "sp", None, "Stay hungry")
        self.assertTrue(self.objects([quote], [SeenObject(0, "sp", None, "Stay hungr\u0443"), SeenObject(1, "sp", None, "Stay hungry")]))
        # Another kind of object where the seed's stood is not it.
        self.assertFalse(self.objects([card], [card, SeenObject(0, "pic", (100, 100, 1000, 500))]))
        # A label keeping another's letters among its own is not that label kept.
        austria = SeenObject(1, "sp", (0, 0, 100, 100), "Austria")
        australia = SeenObject(0, "sp", (5000, 0, 100, 100), "Australia")
        self.assertFalse(self.objects([austria, australia], [SeenObject(1, "sp", (200, 0, 100, 100), "Austria"), australia]))

    def test_only_answers_as_close_as_the_seeds_count_as_answering(self) -> None:
        named = SeenObject(2, "sp", (0, 0, 10, 10))
        longer = SeenObject(1, "sp", (5000, 5000, 10, 10))
        self.assertFalse(self.objects([named], [named, longer]))
        self.assertTrue(self.objects([named], [named, longer], closest=False))


if __name__ == "__main__":
    unittest.main()
