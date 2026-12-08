from __future__ import annotations

import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.excel_rules import chart, excel_dom
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage, first_child
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"
TABLE_TYPE = f"{R}/table"

STYLES = (
    f'<styleSheet xmlns="{S}"><fonts>'
    '<font><name val="Calibri"/><sz val="11"/><scheme val="minor"/></font>'
    '<font><name val="Microsoft YaHei"/><b val="1"/><sz val="20"/></font>'
    "</fonts>"
    '<cellStyleXfs><xf numFmtId="0" fontId="0"/></cellStyleXfs>'
    '<cellXfs><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="1"/></cellXfs>'
    "</styleSheet>"
)


class ExcelDomCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def package(self, parts: dict[str, str]) -> OpenXmlPackage:
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            for name, content in parts.items():
                archive.writestr(name, content)
        doc = OpenXmlPackage(path)
        self.addCleanup(doc.close)
        return doc

    def workbook(
        self,
        cells: str = "",
        *,
        shared_strings: str = "",
        sheet_rels: str = "",
        extra: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        """One worksheet named 表 holding ``cells`` in its first row."""
        parts = {
            "xl/workbook.xml": (
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="表" sheetId="1" r:id="rId1"/></sheets></workbook>'
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" '
                'Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{R}/styles" Target="styles.xml"/></Relationships>'
            ),
            "xl/styles.xml": STYLES,
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{S}" xmlns:r="{R}">'
                f'<sheetData><row r="1">{cells}</row></sheetData></worksheet>'
            ),
            "xl/worksheets/_rels/sheet1.xml.rels": (
                f'<Relationships xmlns="{RELATIONSHIPS}">{sheet_rels}</Relationships>'
            ),
        }
        if shared_strings:
            parts["xl/sharedStrings.xml"] = f'<sst xmlns="{S}">{shared_strings}</sst>'
        parts.update(extra or {})
        return self.package(parts)


class TextMatchTests(unittest.TestCase):
    def test_the_value_is_folded_as_the_expectation_is(self) -> None:
        # Typography and invisible format characters fold on both sides (norm_key).
        self.assertTrue(excel_dom.text_matches("Council Planning | 2026–27", "Council Planning | 2026-27"))
        self.assertTrue(excel_dom.text_matches("one person’s test", "person's"))
        self.assertTrue(excel_dom.text_matches("Gate\u200bA opens", "GateA"))

    def test_a_fragment_has_to_be_a_whole_token_of_the_value(self) -> None:
        for actual, expected in (
            ("Lists!$A$2:$A$80", "Lists!$A$2:$A$8"),
            ("'Farrier Visits'!A10", "'Farrier Visits'!A1"),
            ("800", "80"),
            ("10000", "1000"),
            ("13", "3"),
            ("3.5", "3"),
            ("SafetyTrendPivot2", "SafetyTrendPivot"),
        ):
            with self.subTest(actual=actual, expected=expected):
                self.assertFalse(excel_dom.text_matches(actual, expected))

    def test_a_whole_token_fragment_still_matches(self) -> None:
        for actual, expected in (
            ("Q1 Sales", "Q1"),
            ("Total Sales 2024", "sales2024"),
            ("=SUM(A1:A9)", "SUM("),
            ("第一季度销售额", "季度"),
            ("Lists!$A$2:$A$8", "$A$2:$A$8"),
            ("$B2>1000", "1000"),
        ):
            with self.subTest(actual=actual, expected=expected):
                self.assertTrue(excel_dom.text_matches(actual, expected))

    def test_exact_matching_ignores_only_case_and_whitespace(self) -> None:
        self.assertTrue(excel_dom.text_matches("Safety Trend", "safetytrend", exactly=True))
        self.assertFalse(excel_dom.text_matches("NOT(FALSE)", "FALSE", exactly=True))

    def test_absence_is_not_broken_by_a_longer_token(self) -> None:
        self.assertTrue(excel_dom.texts_match("Q10", ["Q1"], "absent"))
        self.assertFalse(excel_dom.texts_match("Q1 Q10", ["Q1"], "absent"))


class ReferenceKeyTests(unittest.TestCase):
    def test_a_formula_bar_spelling_reads_as_the_stored_reference(self) -> None:
        self.assertEqual(
            excel_dom.excel_ref_key("='Lists'!$A$2:$A$6"),
            excel_dom.excel_ref_key("Lists!$A$2:$A$6"),
        )
        self.assertEqual(excel_dom.excel_ref_key("=ProductList"), "PRODUCTLIST")

    def test_references_match_the_same_range_only(self) -> None:
        self.assertTrue(
            excel_dom.excel_references_match("'Release Tracker'!$E$6:$E$17", "='Release Tracker'!E6:E17")
        )
        self.assertFalse(
            excel_dom.excel_references_match("'Release Tracker'!$E$6:$E$170", "'Release Tracker'!$E$6:$E$17")
        )
        self.assertFalse(excel_dom.excel_references_match("Sheet1!A1,Sheet1!B1", "Sheet1!A1"))

    def test_an_expectation_without_a_sheet_compares_the_body(self) -> None:
        self.assertTrue(excel_dom.excel_references_match("'Farrier Visits'!A1", "A1"))
        self.assertFalse(excel_dom.excel_references_match("'Farrier Visits'!A10", "A1"))
        self.assertFalse(excel_dom.excel_references_match("Other!A1", "'Farrier Visits'!A1"))

    def test_a_quoted_sheet_name_reads_a_doubled_apostrophe_as_one(self) -> None:
        self.assertEqual(
            excel_dom.excel_formula_references("SUM('Critic''s Board'!B2:B20)+'Q1'!A1"),
            ["'Critic''s Board'!B2:B20", "'Q1'!A1"],
        )
        self.assertEqual(excel_dom.excel_reference_sheet("'Critic''s Board'!B2:B20"), "Critic's Board")
        self.assertEqual(excel_dom.excel_reference_sheet("Lists!A1"), "Lists")
        self.assertEqual(excel_dom.excel_reference_sheet("A1"), "")

    def test_values_match_as_numbers_or_as_whole_text(self) -> None:
        self.assertTrue(excel_dom.excel_values_match("80.0", "80"))
        self.assertFalse(excel_dom.excel_values_match("800", "80"))
        self.assertTrue(excel_dom.excel_values_match("*North*", "*north*"))
        self.assertFalse(excel_dom.excel_values_match("Northeast", "North"))


class FormulaTextTests(unittest.TestCase):
    def test_a_function_under_two_prefixes_is_read_as_one_call(self) -> None:
        calls = excel_dom.excel_formula_calls("_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A2:A9,B2:B9>0))")
        self.assertEqual([call.name for call in calls], ["SORT", "FILTER"])
        self.assertEqual([call.depth for call in calls], [0, 1])
        self.assertEqual(excel_dom.excel_function_name_key("_xlfn._xlws.FILTER"), "FILTER")

    def test_filling_keeps_a_quoted_sheet_name_quoted(self) -> None:
        self.assertEqual(
            excel_dom.excel_shift_formula("='My Sheet'!A1+B$1", 0, 1),
            "'My Sheet'!A2+B$1",
        )
        self.assertEqual(
            excel_dom.excel_shift_reference("'My Sheet'!A1:B2", 1, 0),
            "'My Sheet'!B1:C2",
        )

    def test_filling_moves_whole_column_ranges(self) -> None:
        self.assertEqual(excel_dom.excel_shift_formula("SUM(A:A)", 1, 0), "SUM(B:B)")

    def test_array_constants_and_quoted_names_are_single_arguments(self) -> None:
        """A comma inside an array constant or a quoted name is not an argument separator."""
        lookup = excel_dom.excel_formula_calls('LOOKUP(B2,{0,60,80},{"差","中","优"})')
        self.assertEqual(lookup[0].name, "LOOKUP")
        self.assertEqual(lookup[0].arguments, ("B2", "{0,60,80}", '{"差","中","优"}'))
        vlookup = excel_dom.excel_formula_calls("VLOOKUP(A2,'Rates, 2024'!$A$2:$B$5,2,FALSE)")
        self.assertEqual(
            vlookup[0].arguments,
            ("A2", "'Rates, 2024'!$A$2:$B$5", "2", "FALSE"),
        )


class FutureFunctionCallTests(unittest.TestCase):
    """A function Excel stores with _xlfn., written without it, is an unknown name (#NAME?), not a call."""

    def test_an_unprefixed_future_function_is_no_call_but_its_arguments_are(self) -> None:
        calls = excel_dom.excel_formula_calls("=IFERROR(XLOOKUP(C9,A2:A9,SUM(B2:B9)),0)")
        self.assertEqual([(call.name, call.depth) for call in calls], [("IFERROR", 0), ("SUM", 2)])
        everything = excel_dom.excel_formula_calls("=IFERROR(XLOOKUP(C9,A2:A9,SUM(B2:B9)),0)", unknown=True)
        self.assertEqual(
            [(call.name, call.known) for call in everything], [("IFERROR", True), ("XLOOKUP", False), ("SUM", True)]
        )
        self.assertEqual(everything[1].arguments, ("C9", "A2:A9", "SUM(B2:B9)"))

    def test_a_prefixed_or_first_edition_function_is_a_call(self) -> None:
        for formula, name in (
            ("_xlfn.XLOOKUP(C9,A2:A9,B2:B9)", "XLOOKUP"),
            ("_xlfn._xlws.SORT(A2:A9)", "SORT"),
            ("NETWORKDAYS.INTL(A2,A3)", "NETWORKDAYS.INTL"),
            ("SUBTOTAL(9,A2:A9)", "SUBTOTAL"),
        ):
            with self.subTest(formula=formula):
                self.assertEqual([call.name for call in excel_dom.excel_formula_calls(formula)], [name])
        # LibreOffice keeps an unknown name lower-cased; it is no call either.
        self.assertEqual(excel_dom.excel_formula_calls("xlookup(C9,A2:A9,B2:B9)"), [])

    def test_only_the_prefixes_excel_stores_make_a_call(self) -> None:
        # Each of these shows #NAME? in Excel and LibreOffice alike.
        for formula in (
            "_xlfn.FILTER(A2:A9,B2:B9>0)", "_xlfn.SORT(A2:A9)", "_xlws.SORT(A2:A9)", "_xlfn._xlws.XLOOKUP(C9,A2:A9,B2:B9)",
            "_xlfn.SUM(A2:A9)", "_xlfn.NETWORKDAYS.INTL(A2,A3)", "_xlfn.ISO.CEILING(A2)", "_xll.SUM(A2:A9)",
            "_xlws._xlfn.FILTER(A2:A9,B2:B9>0)", "ENCODEURL(A2)", "BAHTTEXT(A2)",
        ):
            with self.subTest(formula=formula):
                self.assertEqual(excel_dom.excel_formula_calls(formula), [])
                self.assertEqual([call.known for call in excel_dom.excel_formula_calls(formula, unknown=True)], [False])
        calls = excel_dom.excel_formula_calls('IFERROR(_xlfn.VLOOKUP(20,A1:B3,2,FALSE),"")', unknown=True)
        self.assertEqual([(call.name, call.known) for call in calls], [("IFERROR", True), ("VLOOKUP", False)])
        for formula, name in (("_xlfn.ENCODEURL(A2)", "ENCODEURL"), ("_xlfn.BAHTTEXT(A2)", "BAHTTEXT"), ("ISO.CEILING(A2)", "ISO.CEILING")):
            with self.subTest(formula=formula):
                self.assertEqual([call.name for call in excel_dom.excel_formula_calls(formula)], [name])

    def test_a_function_libreoffice_does_not_compute_as_excel_stores_it_is_no_call(self) -> None:
        # LibreOffice reads the IM* functions only bare, which Excel does not; it has no REGEXEXTRACT or LAMBDA.
        for formula in ("IMSINH(A2)", "_xlfn.IMSINH(A2)", "_xlfn.REGEXEXTRACT(A2,\"[0-9]+\")", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)", "ECMA.CEILING(A2,1)"):
            with self.subTest(formula=formula):
                self.assertNotIn(
                    True, [call.known for call in excel_dom.excel_formula_calls(formula, unknown=True) if call.depth == 0]
                )


class ComparisonParameterTests(ExcelDomCase):
    """A comparison parameter naming no comparison fails the rule both ways instead of raising."""

    def test_an_unknown_comparison_reads_as_none(self) -> None:
        def stated(value: object) -> object:
            rule = RuleDefinition("t", {"number_comparison": value}, id="t", error_message="t")
            return excel_dom.comparison(rule, "number_comparison")

        self.assertEqual(stated(None), excel_dom.Compare.EQUALS)
        self.assertEqual(stated("greater_than"), excel_dom.Compare.GREATER_THAN)
        self.assertIsNone(stated("about"))
        self.assertIsNone(stated(["equals"]))
        # Containment is a relation of texts, which no number stands in.
        self.assertIsNone(stated("contains"))
        self.assertIsNone(stated("not_contains"))

    def test_the_rules_reading_it_fail_rather_than_raise(self) -> None:
        doc = self.workbook('<c r="A1"><v>1</v></c>')
        for name, params in (
            ("excel_chart_axis_scale", {"axis_property": "maximum", "expected_value": 10}),
            ("excel_chart_series_overlap", {"expected_percent": 100}),
        ):
            spec = next(spec for spec in chart.RULE_SPECS if spec.name == name)
            for kind in ("about", "not_equals", "contains", "not_contains"):
                with self.subTest(rule=name, comparison=kind):
                    rule = RuleDefinition(name, {**params, "number_comparison": kind}, id="t", error_message="t")
                    self.assertFalse(spec.evaluate(doc, rule, None))


class BorderSideTests(unittest.TestCase):
    def test_a_side_styled_none_draws_no_line(self) -> None:
        border = ET.fromstring(
            f'<border xmlns="{S}"><left style="none"/><right/><top/>'
            '<bottom style="thin"/></border>'
        )
        def drawn(side: str) -> bool:
            return excel_dom.excel_border_line_drawn(excel_dom.first_child(border, side))

        self.assertFalse(drawn("left"))
        self.assertFalse(drawn("right"))
        self.assertTrue(drawn("bottom"))


class ExpandRefsTests(unittest.TestCase):
    def test_a_data_table_expands_and_a_reference_past_the_limit_names_none(self) -> None:
        self.assertEqual(len(excel_dom.excel_expand_refs("A1:J60")), 600)
        limit = excel_dom.ADDRESS_CELL_LIMIT
        self.assertEqual(len(excel_dom.excel_expand_refs(f"A1:A{limit}")), limit)
        self.assertEqual(excel_dom.excel_expand_refs(f"A1:A{limit + 1}"), [])
        self.assertEqual(excel_dom.excel_expand_refs("A1:A1048576"), [])
        self.assertEqual(excel_dom.excel_expand_refs("B2:C3", max_cells=3), [])

    def test_an_item_that_is_not_a_cell_or_a_range_names_nothing(self) -> None:
        """A phantom cell would read as empty and let a negation pass, so the whole reference names none."""
        self.assertEqual(excel_dom.excel_expand_refs("a2|$B$3"), ["A2", "B3"])
        self.assertEqual(excel_dom.excel_expand_refs(" B2 : C2 "), ["B2", "C2"])
        self.assertEqual(excel_dom.excel_expand_refs("XFD1048576"), ["XFD1048576"])
        for stated in (
            "Data!A2", "A2 A3", "A2,A3", "A2；A3", "A2|Data!A3", "A:A", "2:2", "A2:",
            "A2:B3:C4", "XFE1", "A0", "A1048577", "AAAA1", "A2:Data!B3",
        ):
            with self.subTest(stated=stated):
                self.assertEqual(excel_dom.excel_expand_refs(stated), [])


class ColumnFormatTests(ExcelDomCase):
    def test_of_overlapping_column_spans_the_first_formats_the_column(self) -> None:
        # As LibreOffice shows it, and as cell.column_element reads widths.
        doc = self.workbook(
            extra={
                "xl/worksheets/sheet1.xml": (
                    f'<worksheet xmlns="{S}"><cols><col min="3" max="4" style="1"/>'
                    '<col min="4" max="4" style="0"/><col min="6" max="6" style="1"/>'
                    '<col min="5" max="7" style="0"/></cols><sheetData/></worksheet>'
                ),
            }
        )
        styles = [excel_dom.excel_cell_style_index(doc, "表", f"{column}9") for column in "BCDEFG"]
        self.assertEqual(styles, [0, 1, 1, 0, 1, 0])


class UnstyledCellTests(ExcelDomCase):
    """A written cell stating no format in a row or column that has one."""

    def book(self, sheet: str) -> OpenXmlPackage:
        return self.workbook(extra={"xl/worksheets/sheet1.xml": f'<worksheet xmlns="{S}">{sheet}</worksheet>'})

    def bold(self, doc: OpenXmlPackage, address: str, expected: bool) -> bool:
        rule = RuleDefinition(
            "excel_cell_font_bold",
            {"sheet": "表", "addresses": address, "expected_bold": expected},
            id="test",
            error_message="test",
        )
        return evaluate_rule("Excel", doc, rule, ScoreContext("/tmp", {})).passed

    def test_excel_draws_it_with_the_first_format_and_libreoffice_with_its_line_format(self) -> None:
        # openpyxl's column_dimensions["B"].font and row_dimensions[3].font,
        # set after the cells were filled, leave the cells without s.
        doc = self.book(
            '<cols><col min="2" max="2" style="1"/></cols><sheetData>'
            '<row r="2"><c r="B2"><v>1</v></c></row>'
            '<row r="3" customFormat="1" s="1"><c r="A3"><v>2</v></c></row></sheetData>'
        )
        readings: list[int | None] = []

        def read() -> bool:
            readings.extend(excel_dom.excel_cell_style_index(doc, "表", address) for address in ("B2", "A3"))
            return True

        self.assertEqual(excel_dom.excel_cell_style_index(doc, "表", "B2"), 0)
        self.assertTrue(excel_dom.excel_holds_as_shown(doc, read))
        self.assertEqual(readings, [0, 0, 1, 1])

    def test_a_format_the_two_show_differently_answers_neither_way(self) -> None:
        doc = self.book(
            '<cols><col min="2" max="2" style="1"/></cols><sheetData>'
            '<row r="2"><c r="B2"><v>1</v></c><c r="B3" s="1"><v>2</v></c>'
            '<c r="B4" s="0"><v>3</v></c></row></sheetData>'
        )
        self.assertFalse(self.bold(doc, "B2", True))
        self.assertFalse(self.bold(doc, "B2", False))
        # A cell naming its format, even the first, is drawn alike.
        self.assertTrue(self.bold(doc, "B3", True))
        self.assertTrue(self.bold(doc, "B4", False))

    def test_a_workbook_without_such_a_cell_is_checked_once(self) -> None:
        doc = self.book(
            '<cols><col min="2" max="2" style="1"/></cols><sheetData>'
            '<row r="2"><c r="A2"><v>1</v></c><c r="B2" s="1"><v>2</v></c></row></sheetData>'
        )
        calls: list[None] = []
        self.assertTrue(excel_dom.excel_holds_as_shown(doc, lambda: calls.append(None) is None))
        self.assertEqual(len(calls), 1)


class SeedCellsKeptTests(ExcelDomCase):
    """A negation given ``kept`` holds the cells it names to the seed, on the seed's own worksheet."""

    def judged(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, sheet: str = "表") -> bool:
        rule = RuleDefinition("t", {"sheet": sheet}, id="t", error_message="t")
        with seed_in_view(lambda: seed):
            return excel_dom.on_selected_sheets(
                doc, rule, lambda name: True, negated=True, kept=lambda package, name: ["A1"]
            )

    def test_the_named_cells_have_to_hold_their_seed_values(self) -> None:
        seed = self.workbook('<c r="A1" t="inlineStr"><is><t>Total</t></is></c>')
        self.assertTrue(self.judged(self.workbook('<c r="A1" t="inlineStr"><is><t>Total</t></is></c>'), seed))
        self.assertFalse(self.judged(self.workbook(""), seed))
        self.assertFalse(self.judged(self.workbook('<c r="A1"><v>3</v></c>'), seed))
        # Without the seed, or scoring the seed itself, nothing is asked of the cells.
        self.assertTrue(self.judged(self.workbook(""), None))
        self.assertTrue(self.judged(seed, seed))

    def test_a_formula_the_seed_saved_without_its_result_is_kept_in_another_spelling(self) -> None:
        # LibreOffice reprints FALSE as FALSE(), 1.30 as 1.3, 1E-6 as 0.000001 and adds _xlfn. prefixes.
        for seed_formula, kept_formula in (
            ("VLOOKUP(A2,Rates!$A$1:$B$3,2,FALSE)", "VLOOKUP(A2,Rates!$A$1:$B$3,2,FALSE())"),
            ("E7*1.30", "E7*1.3"),
            ('IF(H6&lt;=1E-6,"Converged","Review")', 'IF(H6&lt;=0.000001,"Converged","Review")'),
            ("IFS(B2&gt;5,1,TRUE,2)", "_xlfn.IFS(B2&gt;5,1,TRUE(),2)"),
            ("sum( B1:B3 )", "SUM(B1:B3)"),
        ):
            with self.subTest(seed=seed_formula):
                seed = self.workbook(f'<c r="A1"><f>{seed_formula}</f></c>')
                self.assertTrue(self.judged(self.workbook(f'<c r="A1"><f>{kept_formula}</f><v>1</v></c>'), seed))
        seed = self.workbook('<c r="A1"><f>IF(B1="x",1.5,2)</f></c>')
        for changed in ('IF(B1="X",1.5,2)', 'IF(B1="x",1.6,2)', 'IF(B1="x ",1.5,2)', "1.5"):
            with self.subTest(changed=changed):
                self.assertFalse(self.judged(self.workbook(f'<c r="A1"><f>{changed}</f><v>1</v></c>'), seed))

    def test_a_formula_spelling_key_reads_only_what_the_formula_computes(self) -> None:
        key = excel_dom.excel_formula_spelling_key
        self.assertEqual(key("=vlookup( a2 , Rates!$A$1:$B$3 , 2 , false() )"), key("VLOOKUP(A2,Rates!$A$1:$B$3,2,FALSE)"))
        self.assertEqual(key("LOG10(A1)+SUM(1:3)+Sheet1!A1*1.50"), "LOG10(A1)+SUM(1:3)+SHEET1!A1*1.5")
        # A space between two references is the intersection, and a literal is kept as written.
        self.assertNotEqual(key("SUM(A1:B5 B2:C3)"), key("SUM(A1:B5B2:C3)"))
        self.assertEqual(key('"FALSE()"&" a "'), '"FALSE()"&" a "')
        self.assertEqual(key(""), "")

    def test_a_worksheet_the_seed_does_not_have_keeps_nothing(self) -> None:
        seed = self.workbook('<c r="A1" t="inlineStr"><is><t>Total</t></is></c>')
        renamed = self.package(
            {
                "xl/workbook.xml": f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="汇总" sheetId="1" r:id="rId1"/></sheets></workbook>',
                "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" Target="worksheets/sheet1.xml"/></Relationships>',
                "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{S}"><sheetData/></worksheet>',
            }
        )
        self.assertTrue(self.judged(renamed, seed, sheet="汇总"))
        # Named by its old name too, the renamed worksheet is held against the seed's.
        self.assertFalse(self.judged(renamed, seed, sheet="表|汇总"))


class NumberFormatCurrencyTests(unittest.TestCase):
    def test_a_quoted_or_escaped_symbol_is_the_currency_shown(self) -> None:
        for section, symbol in (
            ('"$"#,##0.00', "$"),
            ('_("$"* #,##0.00_)', "$"),
            ("\\$#,##0.00", "$"),
            ('"€"#,##0.00', "€"),
            ("[$$-409]#,##0.00", "$"),
            ("$#,##0.00", "$"),
        ):
            with self.subTest(section=section):
                skeleton = excel_dom.excel_number_format_skeleton(section)
                self.assertEqual(excel_dom.excel_number_format_currency(section, skeleton), symbol)
                self.assertEqual(excel_dom.excel_number_format_kind(section), "currency")

    def test_a_unit_suffix_is_not_a_currency(self) -> None:
        self.assertEqual(excel_dom.excel_number_format_kind('0.00"万元"'), "number")


class CellRunFontTests(ExcelDomCase):
    def test_a_plain_cell_is_drawn_in_its_style_font(self) -> None:
        doc = self.workbook('<c r="A1" s="1" t="inlineStr"><is><t>Quarterly review</t></is></c>')
        fonts = excel_dom.excel_cell_fonts(doc, "表", "A1")
        self.assertEqual(
            [first_child(font, "name").get("val") for font in fonts],
            ["Microsoft YaHei"],
        )

    def test_a_run_stating_its_font_overrides_the_style_font(self) -> None:
        doc = self.workbook(
            '<c r="A1" s="1" t="inlineStr"><is><r><rPr><rFont val="Arial"/>'
            '<sz val="11"/><b val="0"/></rPr><t>Quarterly review</t></r></is></c>'
        )
        (font,) = excel_dom.excel_cell_fonts(doc, "表", "A1")
        self.assertEqual(first_child(font, "name").get("val"), "Arial")
        self.assertEqual(first_child(font, "sz").get("val"), "11")
        self.assertEqual(first_child(font, "b").get("val"), "0")
        self.assertEqual(
            first_child(excel_dom.excel_cell_font(doc, "表", "A1"), "name").get("val"),
            "Microsoft YaHei",
        )

    def test_a_partial_run_takes_the_workbook_default_for_what_it_omits(self) -> None:
        doc = self.workbook(
            '<c r="A1" s="1" t="s"><v>0</v></c>',
            shared_strings=(
                "<si><r><rPr><i/></rPr><t>Quarterly</t></r>"
                '<r><t xml:space="preserve"> review</t></r><r><rPr><sz val="8"/></rPr><t/></r></si>'
            ),
        )
        first, second = excel_dom.excel_cell_fonts(doc, "表", "A1")
        self.assertEqual(first_child(first, "name").get("val"), "Calibri")
        self.assertIsNotNone(first_child(first, "i"))
        self.assertIsNone(first_child(first, "b"))
        self.assertEqual(first_child(second, "name").get("val"), "Microsoft YaHei")

    def test_a_cell_the_sheet_does_not_write_has_the_default_font(self) -> None:
        fonts = excel_dom.excel_cell_fonts(self.workbook(), "表", "Z9")
        self.assertEqual(len(fonts), 1)
        self.assertEqual(first_child(fonts[0], "name").get("val"), "Calibri")

    def test_a_cell_of_a_missing_sheet_has_no_fonts(self) -> None:
        self.assertEqual(excel_dom.excel_cell_fonts(self.workbook(), "缺失", "A1"), [])


class CellRawTextTests(ExcelDomCase):
    def test_a_phonetic_guide_is_not_part_of_a_string_value(self) -> None:
        doc = self.workbook(
            '<c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
            '<c r="C1" t="inlineStr"><is><t>大阪</t><rPh sb="0" eb="2"><t>オオサカ</t></rPh></is></c>',
            shared_strings=(
                '<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si>'
                '<si><r><t>東</t></r><r><rPr><b/></rPr><t>京</t></r><rPh sb="0" eb="1"><t>トウ</t></rPh></si>'
            ),
        )
        self.assertEqual(doc.excel_cell_raw_text("表", "A1"), "東京")
        self.assertEqual(doc.excel_cell_raw_text("表", "B1"), "東京")
        self.assertEqual(doc.excel_cell_raw_text("表", "C1"), "大阪")


class DefinedNameTests(ExcelDomCase):
    def test_a_worksheet_name_is_matched_ignoring_case(self) -> None:
        doc = self.package(
            {
                "xl/workbook.xml": (
                    f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                    '<sheet name="Sales" sheetId="1" r:id="rId1"/>'
                    '<sheet name="Costs" sheetId="2" r:id="rId2"/></sheets><definedNames>'
                    '<definedName name="_xlnm._FilterDatabase" localSheetId="1">Costs!$A$1:$C$9</definedName>'
                    '<definedName name="_xlnm._FilterDatabase">Sales!$A$1:$B$4</definedName>'
                    "</definedNames></workbook>"
                ),
            }
        )
        for sheet in ("Costs", "costs", "COSTS"):
            with self.subTest(sheet=sheet):
                self.assertEqual(
                    excel_dom.excel_defined_name_text(doc, sheet, "_xlnm._FilterDatabase"),
                    "Costs!$A$1:$C$9",
                )
        self.assertEqual(
            excel_dom.excel_defined_name_text(doc, "sales", "_xlnm._FilterDatabase"),
            "Sales!$A$1:$B$4",
        )


class TablePathTests(ExcelDomCase):
    def test_an_unrelated_table_part_is_not_a_table_of_the_workbook(self) -> None:
        table = f'<table xmlns="{S}" id="1" name="T1" ref="A1:B3"/>'
        live = self.workbook(
            sheet_rels=f'<Relationship Id="rIdT" Type="{TABLE_TYPE}" Target="../tables/table1.xml"/>',
            extra={"xl/tables/table1.xml": table, "xl/tables/table2.xml": table},
        )
        self.assertEqual(excel_dom.excel_table_paths(live), ["xl/tables/table1.xml"])
        orphan = self.workbook(extra={"xl/tables/table1.xml": table})
        self.assertEqual(excel_dom.excel_table_paths(orphan), [])


class ChartPathTests(ExcelDomCase):
    DRAWING = (
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{R}">'
        '<xdr:twoCellAnchor><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/>'
        "</xdr:nvGraphicFramePr><a:graphic><a:graphicData>"
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC"/>'
        "</a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>"
    )

    def book(self, drawing_element: str) -> OpenXmlPackage:
        """表 relating a drawing that shows one chart, naming it with ``drawing_element``."""
        return self.workbook(
            sheet_rels=f'<Relationship Id="rIdD" Type="{R}/drawing" Target="../drawings/drawing1.xml"/>',
            extra={
                "xl/worksheets/sheet1.xml": (
                    f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/>{drawing_element}</worksheet>'
                ),
                "xl/drawings/drawing1.xml": self.DRAWING,
                "xl/drawings/_rels/drawing1.xml.rels": (
                    f'<Relationships xmlns="{RELATIONSHIPS}">'
                    f'<Relationship Id="rIdC" Type="{R}/chart" Target="../charts/chart1.xml"/></Relationships>'
                ),
                "xl/charts/chart1.xml": '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
            },
        )

    def test_a_sheet_shows_the_drawing_its_drawing_element_names(self) -> None:
        self.assertEqual(excel_dom.excel_chart_paths(self.book('<drawing r:id="rIdD"/>'), "表"), ["xl/charts/chart1.xml"])

    def test_a_drawing_relationship_no_element_names_shows_nothing(self) -> None:
        # LibreOffice drops such a drawing and its chart on save.
        for element in ("", '<drawing r:id="rIdMissing"/>', '<legacyDrawing r:id="rIdD"/>'):
            with self.subTest(element=element):
                doc = self.book(element)
                self.assertEqual(excel_dom.excel_chart_paths(doc, "表"), [])
                self.assertEqual(excel_dom.excel_chart_paths(doc), [])


class RowHiddenTests(ExcelDomCase):
    def sheet(self, properties: str) -> OpenXmlPackage:
        """表 listing row 1 with nothing said, row 2 hidden and row 3 shown, after ``properties``."""
        return self.workbook(
            extra={
                "xl/worksheets/sheet1.xml": (
                    f'<worksheet xmlns="{S}">{properties}<sheetData>'
                    '<row r="1"/><row r="2" hidden="1"/><row r="3" hidden="0"/>'
                    "</sheetData></worksheet>"
                ),
            }
        )

    def hidden(self, doc: OpenXmlPackage) -> list[int]:
        rows = excel_dom.excel_row_elements(doc, "表")
        unlisted = excel_dom.excel_unlisted_rows_hidden(doc, "表")
        return [number for number in range(1, 6) if excel_dom.excel_row_hidden(rows.get(number), unlisted)]

    def test_a_sheet_defaulting_its_rows_to_no_height_hides_only_the_rows_it_leaves_out(self) -> None:
        self.assertEqual(self.hidden(self.sheet('<sheetFormatPr zeroHeight="1"/>')), [2, 4, 5])

    def test_an_ordinary_sheet_hides_only_the_rows_saying_so(self) -> None:
        for properties in ("", '<sheetFormatPr defaultRowHeight="15"/>', '<sheetFormatPr zeroHeight="0"/>'):
            with self.subTest(properties=properties):
                self.assertEqual(self.hidden(self.sheet(properties)), [2])

    def test_a_chart_leaves_out_the_rows_the_sheet_hides_by_default(self) -> None:
        doc = self.sheet('<sheetFormatPr zeroHeight="1"/>')
        self.assertEqual(
            [number for number in range(1, 6) if chart.cell_hidden(doc, "表", f"A{number}")], [2, 4, 5]
        )


if __name__ == "__main__":
    unittest.main()
