from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import formula_formatting
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"
THEME_TYPE = f"{R}/theme"

THEME = (
    f'<a:theme xmlns:a="{A}"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>'
    '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
    "</a:clrScheme></a:themeElements></a:theme>"
)

OFFICE_2013_THEME = (
    f'<a:theme xmlns:a="{A}"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2>'
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1>'
    '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
"""The colour scheme of the Office 2013 theme, whose palette swatches the
colour tests name: accent 1 darker 25% is #2F75B5 there."""


def cell(reference: str, *, value: str = "", formula: str = "", style: int | None = None) -> str:
    """One worksheet cell, optionally computed and optionally styled."""
    attributes = f' s="{style}"' if style is not None else ""
    body = f"<f>{formula}</f>" if formula else ""
    body += f"<v>{value}</v>" if value else ""
    return f'<c r="{reference}"{attributes}>{body}</c>'


def shared_formula(reference: str, index: str, *, formula: str = "") -> str:
    """One cell reading a formula the sheet states once."""
    text = f">{formula}</f>" if formula else "/>"
    return f'<c r="{reference}"><f t="shared" ref="A1:A9" si="{index}"{text}</c>'


def row(index: int, cells: str) -> str:
    return f'<row r="{index}">{cells}</row>'


def sheet(
    conditional: str = "",
    *,
    cells: str = "",
    properties: str = "",
    extension: str = "",
) -> str:
    """One worksheet: its properties, its cells and its conditional formats."""
    return f"{properties}<sheetData>{cells}</sheetData>{conditional}{extension}"


def tab_color(**attributes: str) -> str:
    """The sheet properties that paint a worksheet's tab."""
    stated = " ".join(f'{name}="{value}"' for name, value in attributes.items())
    return f"<sheetPr><tabColor {stated}/></sheetPr>"


def conditional(sqref: str, rules: str) -> str:
    """One conditional-format block painting a range."""
    return f'<conditionalFormatting sqref="{sqref}">{rules}</conditionalFormatting>'


def extension_conditional(sqref: str, rules: str) -> str:
    """The extension list Excel writes the conditional formats it added into."""
    return (
        f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931}}">'
        f'<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}">'
        f'{rules}<xm:sqref>{sqref}</xm:sqref>'
        "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"
    )


def cf_rule(
    kind: str,
    *,
    dxf_id: int | None = None,
    operator: str = "",
    formulas: tuple[str, ...] = (),
    body: str = "",
    priority: int = 1,
    **attributes: str,
) -> str:
    """One cfRule stating a condition and, usually, a differential format.

    Rules reaching the same cells need priorities of their own, which order them.
    """
    stated = f'type="{kind}" priority="{priority}"'
    if dxf_id is not None:
        stated += f' dxfId="{dxf_id}"'
    if operator:
        stated += f' operator="{operator}"'
    stated += "".join(f' {name}="{value}"' for name, value in attributes.items())
    inner = "".join(f"<formula>{value}</formula>" for value in formulas) + body
    return f"<cfRule {stated}>{inner}</cfRule>"


def bar_rule(bar_color: str = "", **attributes: str) -> str:
    """One data-bar rule, with the two boundary values Excel always writes."""
    stated = " ".join(f'{name}="{value}"' for name, value in attributes.items())
    return (
        f'<cfRule type="dataBar" priority="1"><dataBar {stated}>'
        '<cfvo type="min"/><cfvo type="max"/>'
        f"{bar_color}</dataBar></cfRule>"
    )


def color(**attributes: str) -> str:
    stated = " ".join(f'{name}="{value}"' for name, value in attributes.items())
    return f"<color {stated}/>"


def dxf(*, font: str = "", fill: str = "", border: str = "") -> str:
    """One differential format, the format a conditional rule paints with."""
    font_block = f"<font>{font}</font>" if font else ""
    fill_block = f"<fill><patternFill {fill}</fill>" if fill else ""
    border_block = f"<border>{border}</border>" if border else ""
    return f"<dxf>{font_block}{fill_block}{border_block}</dxf>"


def pattern_fill(kind: str = "solid", *, background: str = "", foreground: str = "") -> str:
    """The body of a patternFill, opened by dxf() and by fills()."""
    background_block = f'<bgColor {background}/>' if background else ""
    foreground_block = f'<fgColor {foreground}/>' if foreground else ""
    return f'patternType="{kind}">{foreground_block}{background_block}</patternFill>'


def styles(
    *,
    number_formats: str = "",
    fonts: str = '<font><color rgb="FF000000"/></font>',
    fills: str = "<fill><patternFill patternType=\"none\"/></fill>",
    borders: str = "",
    cell_xfs: str = '<xf numFmtId="0"/>',
    cell_styles: str = "",
    dxfs: str = "",
) -> str:
    """A styles part holding only the tables the rules read."""
    return (
        f'<styleSheet xmlns="{S}">'
        f'{f"<numFmts>{number_formats}</numFmts>" if number_formats else ""}'
        f"<fonts>{fonts}</fonts><fills>{fills}</fills>"
        f'{f"<borders>{borders}</borders>" if borders else ""}'
        f"<cellXfs>{cell_xfs}</cellXfs>"
        f'{f"<cellStyles>{cell_styles}</cellStyles>" if cell_styles else ""}'
        f'{f"<dxfs>{dxfs}</dxfs>" if dxfs else ""}'
        "</styleSheet>"
    )


class ExcelFormulaFormattingCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        sheets: dict[str, str],
        *,
        style_part: str = "",
        shared_strings: str = "",
        defined_names: str = "",
        theme: str = THEME,
    ) -> OpenXmlPackage:
        """Build a workbook out of worksheet bodies and one styles part."""
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        names = list(sheets)
        entries = "".join(
            f'<sheet name="{name}" sheetId="{index}" r:id="rId{index}"/>'
            for index, name in enumerate(names, start=1)
        )
        rels = "".join(
            f'<Relationship Id="rId{index}" Type="{WORKSHEET_TYPE}" '
            f'Target="worksheets/sheet{index}.xml"/>'
            for index, name in enumerate(names, start=1)
        )
        rels += f'<Relationship Id="rIdTheme" Type="{THEME_TYPE}" Target="theme/theme1.xml"/>'
        rels += f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>'
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">'
                f"<sheets>{entries}</sheets>"
                f'{f"<definedNames>{defined_names}</definedNames>" if defined_names else ""}'
                "</workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">{rels}</Relationships>',
            )
            archive.writestr("xl/theme/theme1.xml", theme)
            archive.writestr("xl/styles.xml", style_part or styles())
            if shared_strings:
                archive.writestr(
                    "xl/sharedStrings.xml",
                    f'<sst xmlns="{S}">{shared_strings}</sst>',
                )
            for index, name in enumerate(names, start=1):
                archive.writestr(
                    f"xl/worksheets/sheet{index}.xml",
                    f'<worksheet xmlns="{S}" xmlns:r="{R}">{sheets[name]}</worksheet>',
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(
            spec for spec in formula_formatting.RULE_SPECS if spec.name == name
        )
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class CellFormulaTests(ExcelFormulaFormattingCase):
    def test_every_listed_cell_has_to_compute_its_value(self) -> None:
        doc = self.workbook(
            {
                "统计": sheet(
                    cells=row(1, cell("A1", formula="SUM(B1:B9)", value="9")
                                + cell("B1", value="4"))
                )
            }
        )
        self.assertTrue(
            self.check(doc, "excel_cell_formula_present", sheet="统计", addresses="A1")
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_present", sheet="统计", addresses="A1|B1"
            )
        )

    def test_a_rule_naming_no_cell_asserts_nothing(self) -> None:
        doc = self.workbook({"统计": sheet()})
        self.assertFalse(
            self.check(doc, "excel_cell_formula_present", sheet="统计", addresses="")
        )

    def test_a_shared_formula_is_resolved(self) -> None:
        doc = self.workbook(
            {
                "统计": sheet(
                    cells=row(1, shared_formula("A1", "0", formula="B1*2"))
                    + row(2, shared_formula("A2", "0"))
                )
            }
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_formula_present", sheet="统计", addresses="A1|A2"
            )
        )

    def test_addresses_expand_a_range(self) -> None:
        doc = self.workbook(
            {
                "统计": sheet(
                    cells=row(1, cell("A1", formula="C1+1") + cell("B1", formula="C1*2"))
                )
            }
        )
        self.assertTrue(
            self.check(doc, "excel_cell_formula_present", sheet="统计", addresses="A1:B1")
        )

    def test_a_sheet_offers_alternative_spellings(self) -> None:
        doc = self.workbook({"统计": sheet(cells=row(1, cell("A1", formula="B1+1")))})
        self.assertTrue(
            self.check(
                doc, "excel_cell_formula_present", sheet="Sheet1|统计", addresses="A1"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_present", sheet="Sheet1", addresses="A1"
            )
        )

    def test_formula_text_ignores_case_and_whitespace(self) -> None:
        doc = self.workbook(
            {"统计": sheet(cells=row(1, cell("A1", formula="subtotal(109, B1:B9)")))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_contains",
                sheet="统计",
                addresses="A1",
                expected_texts="SUBTOTAL(109,",
            )
        )

    def test_one_alternative_has_to_be_in_every_formula(self) -> None:
        doc = self.workbook(
            {
                "统计": sheet(
                    cells=row(
                        1,
                        cell("A1", formula="SUM(B1:B9)")
                        + cell("A2", formula="AVERAGE(B1:B9)"),
                    )
                )
            }
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_contains",
                sheet="统计",
                addresses="A1|A2",
                expected_texts="SUM|AVERAGE",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_contains",
                sheet="统计",
                addresses="A1|A2",
                expected_texts="(B1:B9)",
            )
        )

    def test_a_cell_without_a_formula_fails_the_text_rule(self) -> None:
        doc = self.workbook(
            {"统计": sheet(cells=row(1, cell("A1", formula="SUM(B1:B9)") + cell("A2", value="4")))}
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_contains",
                sheet="统计",
                addresses="A1|A2",
                expected_texts="SUM",
            )
        )


class NumberFormatTests(ExcelFormulaFormattingCase):
    def workbook_with_format(self, code: str) -> OpenXmlPackage:
        return self.workbook(
            {"账": sheet(cells=row(1, cell("A1", value="4", style=0)))},
            style_part=styles(
                number_formats=f'<numFmt numFmtId="200" formatCode="{code}"/>',
                cell_xfs='<xf numFmtId="200" applyNumberFormat="1"/>',
            ),
        )

    def test_escaping_and_spacing_do_not_change_a_code(self) -> None:
        doc = self.workbook_with_format("&quot;¥&quot;#,##0.00")
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["\\¥#,##0.00"],
            )
        )

    def test_trailing_whitespace_is_part_of_an_expected_code(self) -> None:
        for stored, stated, answer in (
            ("#,##0.00_ ", "#,##0.00_ ", True),
            ("0.00 ", "0.00 ", True),
            ("0.00", "0.00 ", False),
            ("0.00 ", "0.00", False),
        ):
            with self.subTest(stored=stored, stated=stated):
                self.assertEqual(
                    self.check(
                        self.workbook_with_format(stored), "excel_cell_number_format",
                        sheet="账", addresses="A1", expected_formats=[stated],
                    ),
                    answer,
                )

    def test_a_colour_is_named_without_regard_to_case(self) -> None:
        # LibreOffice writes [Red] back as [RED] and escapes the literals it keeps.
        doc = self.workbook_with_format("0.0%;[RED]\\-0.0%;\\—")
        self.assertTrue(
            self.check(
                doc, "excel_cell_number_format", sheet="账", addresses="A1",
                expected_formats=['0.0%;[Red]-0.0%;"—"'],
            )
        )
        currency = self.workbook_with_format("[$usd-409]#,##0")
        self.assertFalse(
            self.check(
                currency, "excel_cell_number_format", sheet="账", addresses="A1",
                expected_formats=["[$USD-409]#,##0"],
            )
        )

    def test_date_and_time_codes_are_read_in_either_case(self) -> None:
        # LibreOffice writes YYYY-MM-DD back for the yyyy-mm-dd Excel writes.
        for stored, stated in (
            ("YYYY-MM-DD", "yyyy-mm-dd"),
            ("[H]:MM:SS", "[h]:mm:ss"),
            ("GENERAL", "General"),
            ("YYYY&quot;年&quot;M&quot;月&quot;D&quot;日&quot;", 'yyyy"年"m"月"d"日"'),
        ):
            with self.subTest(stored=stored):
                self.assertTrue(
                    self.check(
                        self.workbook_with_format(stored), "excel_cell_number_format",
                        sheet="账", addresses="A1", expected_formats=[stated],
                    )
                )
        for stored, stated in (("0.00e+00", "0.00E+00"), ("0&quot;abc&quot;", '0"ABC"')):
            with self.subTest(stored=stored):
                self.assertFalse(
                    self.check(
                        self.workbook_with_format(stored), "excel_cell_number_format",
                        sheet="账", addresses="A1", expected_formats=[stated],
                    )
                )

    def test_a_comma_in_a_date_prints_as_itself_however_it_is_written(self) -> None:
        # LibreOffice writes mmm d, yyyy back as mmm\ d", "yyyy.
        doc = self.workbook_with_format("mmm\\ d&quot;, &quot;yyyy")
        self.assertTrue(
            self.check(
                doc, "excel_cell_number_format", sheet="账", addresses="A1",
                expected_formats=["mmm d, yyyy"],
            )
        )

    def test_a_comma_among_digits_is_a_code_and_a_quoted_one_is_not(self) -> None:
        for code, literal in (("#,##0", "#\\,##0"), ("0,", "0\\,")):
            with self.subTest(code=code):
                self.assertFalse(
                    self.check(
                        self.workbook_with_format(literal), "excel_cell_number_format",
                        sheet="账", addresses="A1", expected_formats=[code],
                    )
                )
                self.assertTrue(
                    self.check(
                        self.workbook_with_format(code), "excel_cell_number_format",
                        sheet="账", addresses="A1", expected_formats=[code],
                    )
                )

    def test_a_reserved_width_control_is_part_of_the_code(self) -> None:
        doc = self.workbook_with_format("0.00")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["0_"],
                format_comparison="contains",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["0.00"],
                format_comparison="contains",
            )
        )

    def test_a_cell_with_no_code_only_answers_not_contains(self) -> None:
        doc = self.workbook({"账": sheet(cells=row(1, cell("A1", value="4")))})
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["¥"],
                format_comparison="not_contains",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["¥"],
                format_comparison="contains",
            )
        )

    def test_a_builtin_format_is_resolved(self) -> None:
        doc = self.workbook(
            {"账": sheet(cells=row(1, cell("A1", value="0.4", style=0)))},
            style_part=styles(cell_xfs='<xf numFmtId="9"/>'),
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=["0%"],
            )
        )

    def test_a_rule_naming_no_format_asserts_nothing(self) -> None:
        doc = self.workbook_with_format("0.00")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_number_format",
                sheet="账",
                addresses="A1",
                expected_formats=[],
            )
        )


class CellPaintTests(ExcelFormulaFormattingCase):
    def test_a_font_colour_compares_with_and_without_its_alpha(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                fonts='<font><color rgb="FFFF0000"/></font>',
                cell_xfs='<xf fontId="0"/>',
            ),
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_font_color",
                sheet="表",
                addresses="A1",
                expected_colors="FF0000",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_font_color",
                sheet="表",
                addresses="A1",
                expected_colors="FF0000",
                color_comparison="not_equals",
            )
        )

    def test_no_fill_and_the_automatic_colour_are_asked_by_name(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0) + cell("B1", value="2", style=1) + cell("C1", value="3", style=2)))},
            style_part=styles(
                fonts='<font/><font><color rgb="FFFF0000"/></font><font><color auto="1"/></font>',
                fills='<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>',
                cell_xfs='<xf fontId="0" fillId="0"/><xf fontId="1" fillId="2"/><xf fontId="2" fillId="0"/>',
            ),
        )

        def fill(addresses: str, **params: object) -> bool:
            return self.check(doc, "excel_cell_fill_color", sheet="表", addresses=addresses, expected_colors="none", **params)

        def font(addresses: str, **params: object) -> bool:
            return self.check(doc, "excel_cell_font_color", sheet="表", addresses=addresses, expected_colors="automatic", **params)

        self.assertTrue(fill("A1"))
        self.assertTrue(fill("A1:C1") is False)
        self.assertFalse(fill("B1"))  # white is a fill: it hides the gridlines
        self.assertTrue(fill("B1", color_comparison="not_equals"))
        self.assertTrue(font("A1"))
        self.assertTrue(font("C1"))
        self.assertFalse(font("B1"))
        self.assertTrue(font("B1", color_comparison="not_equals"))

    def test_a_cell_stating_no_font_colour_draws_black_text(self) -> None:
        # LibreOffice writes no colour for automatic text, which is drawn black.
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(fonts="<font/>", cell_xfs='<xf fontId="0"/>'),
        )
        for colour, comparison, answer in (
            ("000000", "equals", True),
            ("000000", "not_equals", False),
            ("FF0000", "equals", False),
            ("FF0000", "not_equals", True),
        ):
            with self.subTest(colour=colour, comparison=comparison):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_font_color", sheet="表", addresses="A1",
                        expected_colors=colour, color_comparison=comparison,
                    ),
                    answer,
                )
        # A cell the worksheet does not hold shows no text to be "not red".
        self.assertFalse(
            self.check(
                doc, "excel_cell_font_color", sheet="表", addresses="B9",
                expected_colors="FF0000", color_comparison="not_equals",
            )
        )

    def test_an_unfilled_cell_is_filled_in_no_colour(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0) + cell("B1", value="2", style=1)))},
            style_part=styles(
                fills='<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                + "<fill><patternFill " + pattern_fill("solid", foreground='rgb="FFFFFF00"') + "</fill>",
                cell_xfs='<xf fillId="0"/><xf fillId="2"/>',
            ),
        )
        for address, answer in (("A1", True), ("B1", False), ("C9", False)):
            with self.subTest(address=address):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_fill_color", sheet="表", addresses=address,
                        expected_colors="FFFF00", color_comparison="not_equals",
                    ),
                    answer,
                )

    def test_a_plain_fill_records_its_colour_as_the_foreground(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                fills="<fill><patternFill "
                + pattern_fill("solid", foreground='rgb="FFFFFF00"')
                + "</fill>",
                cell_xfs='<xf fillId="0"/>',
            ),
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_fill_color",
                sheet="表",
                addresses="A1",
                expected_colors="FFFF00",
            )
        )

    def test_a_pattern_fill_records_the_colour_behind_it_too(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                fills="<fill><patternFill "
                + pattern_fill(
                    "lightGray", foreground='rgb="FF4F81BD"', background='rgb="FFFFFFFF"'
                )
                + "</fill>",
                cell_xfs='<xf fillId="0"/>',
            ),
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_fill_color",
                sheet="表",
                addresses="A1",
                expected_colors="FFFFFF",
            )
        )

    def test_every_listed_cell_has_to_carry_the_fill(self) -> None:
        doc = self.workbook(
            {
                "表": sheet(
                    cells=row(1, cell("A1", value="1", style=1) + cell("B1", value="2", style=0))
                )
            },
            style_part=styles(
                fills=(
                    '<fill><patternFill patternType="none"/></fill>'
                    "<fill><patternFill "
                    + pattern_fill("solid", foreground='rgb="FFFFFF00"')
                    + "</fill>"
                ),
                cell_xfs='<xf fillId="0"/><xf fillId="1"/>',
            ),
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_fill_color", sheet="表", addresses="A1",
                expected_colors="FFFF00",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_fill_color", sheet="表", addresses="A1|B1",
                expected_colors="FFFF00",
            )
        )

    def test_a_named_cell_style_ignores_case_and_whitespace(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                cell_xfs='<xf xfId="3"/>',
                cell_styles='<cellStyle name="标题 1" xfId="3"/>',
            ),
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_style", sheet="表", addresses="A1", expected_styles="标题1"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_style", sheet="表", addresses="A1", expected_styles="标题2"
            )
        )

    def test_a_cell_using_no_named_style_is_not_styled(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                cell_xfs='<xf xfId="0"/>',
                cell_styles='<cellStyle name="常规" xfId="0"/>',
            ),
        )
        self.assertFalse(
            self.check(doc, "excel_cell_styled", sheet="表", addresses="A1")
        )

    def test_a_cell_style_other_than_the_default_counts(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                cell_xfs='<xf xfId="4"/>',
                cell_styles='<cellStyle name="常规" xfId="0"/>'
                '<cellStyle name="20% - 强调文字颜色 1" xfId="4"/>',
            ),
        )
        self.assertTrue(
            self.check(doc, "excel_cell_styled", sheet="表", addresses="A1")
        )

    def test_a_tab_colour_is_read_from_the_sheet_properties(self) -> None:
        doc = self.workbook({"表": sheet(properties=tab_color(rgb="FF7030A0"))})
        self.assertTrue(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="7030A0"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="FF0000"
            )
        )

    def test_a_themed_tab_colour_resolves_through_the_theme(self) -> None:
        doc = self.workbook({"表": sheet(properties=tab_color(theme="3"))})
        self.assertTrue(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="1F497D"
            )
        )

    def test_a_theme_colour_asked_for_is_the_hex_the_theme_gives_it(self) -> None:
        """A theme colour reads the same stated as a theme index or as the RGB the theme gives it."""
        themed = self.workbook({"表": sheet(properties=tab_color(theme="4"))})
        typed = self.workbook({"表": sheet(properties=tab_color(rgb="FF4F81BD"))})
        text = self.workbook({"表": sheet(properties=tab_color(theme="1"))})
        for doc, stated, comparison, answer in (
            (themed, "accent1", "equals", True),
            (themed, "accent1", "not_equals", False),
            (typed, "Accent 1", "equals", True),
            (typed, "accent1", "not_equals", False),
            (typed, "dk2", "equals", False),
            (typed, "dk2", "not_equals", True),
            (text, "Text 1", "equals", True),
            (text, "tx1", "equals", True),
            (text, "dk1", "equals", True),
            (text, "bg1", "equals", False),
            # The theme defines no accent2, so the name paints no colour either way.
            (themed, "accent2", "equals", False),
            (themed, "accent2", "not_equals", False),
        ):
            with self.subTest(stated=stated, comparison=comparison):
                self.assertIs(
                    self.check(
                        doc, "excel_sheet_tab_color", sheet="表",
                        expected_colors=stated, color_comparison=comparison,
                    ),
                    answer,
                )

    def test_the_first_four_theme_indexes_name_light_dark_pairs(self) -> None:
        for index, expected, other in (
            ("0", "FFFFFF", "000000"),
            ("1", "000000", "FFFFFF"),
            ("2", "EEECE1", "1F497D"),
            ("3", "1F497D", "EEECE1"),
        ):
            with self.subTest(theme=index):
                doc = self.workbook({"表": sheet(properties=tab_color(theme=index))})
                self.assertTrue(
                    self.check(
                        doc, "excel_sheet_tab_color", sheet="表", expected_colors=expected
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_sheet_tab_color", sheet="表", expected_colors=other
                    )
                )

    def test_a_tint_lightens_the_theme_colour_it_is_stated_on(self) -> None:
        doc = self.workbook({"表": sheet(properties=tab_color(theme="1", tint="0.5"))})
        self.assertFalse(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="000000"
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="808080"
            )
        )

    def test_a_worksheet_without_a_tab_colour_states_none(self) -> None:
        doc = self.workbook({"表": sheet()})
        self.assertFalse(
            self.check(
                doc, "excel_sheet_tab_color", sheet="表", expected_colors="FF0000"
            )
        )


class ConditionalFormatSelectorTests(ExcelFormulaFormattingCase):
    def highlight_book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "成绩": sheet(
                    conditional=conditional(
                        "F3:F32",
                        cf_rule(
                            "cellIs",
                            dxf_id=0,
                            operator="lessThan",
                            formulas=("60",),
                        ),
                    )
                    + conditional("G3:G32", cf_rule("duplicateValues", dxf_id=1))
                )
            },
            style_part=styles(
                dxfs=dxf(
                    font=color(rgb="FF9C0006"),
                    fill=pattern_fill("solid", background='rgb="FFFFC7CE"'),
                )
                + dxf(fill=pattern_fill("solid", background='rgb="FFFCE4D6"')),
            ),
        )

    def test_a_rule_stating_only_a_sheet_reads_every_conditional_format(self) -> None:
        doc = self.highlight_book()
        self.assertTrue(
            self.check(doc, "excel_conditional_format_present", sheet="成绩")
        )
        self.assertFalse(
            self.check(doc, "excel_conditional_format_present", sheet="缺席")
        )

    def test_the_painted_cells_have_to_appear_in_the_range(self) -> None:
        doc = self.highlight_book()
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", applies_to="F3:F32"
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", applies_to="$F$3:$F$32"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", applies_to="H3:H32"
            )
        )

    def test_a_whole_column_relative_formula_matches_the_region_the_task_names(self) -> None:
        """=B1 painted down the whole column reads the same cell per row as =B2 over B2:B13."""
        doc = self.workbook(
            {
                "S": sheet(
                    conditional(
                        "B1:B1048576",
                        cf_rule("expression", dxf_id=0, formulas=("B1>1000",)),
                    )
                )
            },
            style_part=styles(dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFFFC7CE"'))),
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="S",
                rule_kind="expression", formulas="B2>1000", applies_to="B2:B13",
            )
        )
        # A reference one row off is a different per-cell condition and must not match.
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_present", sheet="S",
                rule_kind="expression", formulas="B3>1000", applies_to="B2:B13",
            )
        )

    def test_a_formula_over_rows_and_columns_is_read_from_the_asked_top_left(self) -> None:
        """A whole-row band is written for its own top-left and read from the cells the task names."""
        for painted, stored in (("A2:H11", '$G2="Pending"'), ("A1:H11", '$G1="Pending"')):
            doc = self.workbook(
                {"S": sheet(conditional(painted, cf_rule("expression", dxf_id=0, formulas=(stored,))))},
                style_part=styles(dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFF4CCCC"'))),
            )
            for applies_to, stated, answer in (
                ("G2:G11", '$G2="Pending"', True),
                ("G2:G11", 'G2="Pending"', True),
                ("G2:G11", '$G3="Pending"', False),
                ("A2:H11", '$G2="Pending"', True),
                ("A2:H11", 'G2="Pending"', False),
                ("A2:H11", '$G$2="Pending"', False),
                ("B3:H11", '$G3="Pending"', True),
                ("B3:H11", '$G2="Pending"', False),
            ):
                with self.subTest(painted=painted, applies_to=applies_to, stated=stated):
                    self.assertIs(
                        self.check(
                            doc, "excel_conditional_format_fill_color", sheet="S", rule_kind="expression",
                            formulas=stated, applies_to=applies_to, expected_colors="F4CCCC",
                        ),
                        answer,
                    )

    def test_over_a_single_cell_anchoring_decides_nothing(self) -> None:
        """A format painting one cell reads the same cell through B5, $B$5, $B5 and B$5."""
        for stored in ("$B$5>0", "B5>0", "$B5>0"):
            doc = self.workbook(
                {"S": sheet(conditional("A1", cf_rule("expression", dxf_id=0, formulas=(stored,))))},
                style_part=styles(dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFFF0000"'))),
            )
            for stated, answer in (("B5>0", True), ("$B$5>0", True), ("B$5>0", True), ("C5>0", False)):
                with self.subTest(stored=stored, stated=stated):
                    self.assertEqual(
                        self.check(
                            doc, "excel_conditional_format_fill_color", sheet="S", rule_kind="expression",
                            formulas=stated, applies_to="A1", expected_colors="FF0000",
                        ),
                        answer,
                    )

    def test_a_bare_column_keys_the_formula_over_the_format_s_own_cells(self) -> None:
        """A task asking for column F writes its formula for the first cell the format paints."""
        for painted, first in (("F3:F32", "F3"), ("F1:F1048576", "F1")):
            doc = self.workbook(
                {"S": sheet(conditional(painted, cf_rule("expression", dxf_id=0, formulas=(f"{first}>100",))))}
            )
            for column in ("F", "F:F", "$F:$F"):
                with self.subTest(painted=painted, column=column):
                    self.assertTrue(
                        self.check(
                            doc, "excel_conditional_format_present", sheet="S",
                            rule_kind="expression", formulas=f"{first}>100", applies_to=column,
                        )
                    )
                    self.assertFalse(
                        self.check(
                            doc, "excel_conditional_format_present", sheet="S",
                            rule_kind="expression", formulas="F2>100", applies_to=column,
                        )
                    )

    def test_a_condition_this_rule_does_not_offer_selects_nothing(self) -> None:
        doc = self.highlight_book()
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="highlight",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                operator="小于",
            )
        )

    def test_the_condition_is_named_the_way_the_rules_spell_it(self) -> None:
        doc = self.highlight_book()
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="cell_value",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="duplicate_values",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="expression",
            )
        )

    def test_an_operator_is_compared_however_the_file_spells_it(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional(
                        "F3:F32",
                        cf_rule("cellIs", dxf_id=0, operator="GreaterThan", formulas=("80",)),
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                operator="greaterThan",
            )
        )

    def test_one_formula_alternative_has_to_appear_in_the_condition(self) -> None:
        doc = self.highlight_book()
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", formulas="70|60"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", formulas="70|80"
            )
        )

    def test_a_threshold_is_not_found_inside_a_longer_number(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional(
                        "F3:F32",
                        cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("10000",)),
                    )
                )
            }
        )
        self.assertFalse(
            self.check(doc, "excel_conditional_format_present", sheet="成绩", formulas="1000")
        )
        self.assertTrue(
            self.check(doc, "excel_conditional_format_present", sheet="成绩", formulas="10000")
        )

    def test_a_quoted_number_is_a_text_compare_and_not_a_threshold(self) -> None:
        # A greaterThan rule whose operand is the quoted "70" compares cells with
        # the text "70", which a number never exceeds, so it is not the rule a
        # task naming the threshold 70 asks for. LibreOffice keeps the operand
        # quoted on resave (<formula>"70"</formula>), confirming the text compare.
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional(
                        "F3:F32",
                        cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=('"70"',)),
                    )
                )
            }
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩",
                operator="greaterThan", formulas="70",
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩",
                operator="greaterThan", formulas='"70"',
            )
        )

    def test_a_top_rule_is_told_from_a_bottom_rule(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional("F3:F32", cf_rule("top10", dxf_id=0, rank="3", bottom="1"))
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="bottom_rank",
                rank=3,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="top_rank",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="bottom_rank",
                rank=10,
            )
        )

    def test_a_top_percentage_is_told_from_a_top_count(self) -> None:
        # The attributes LibreOffice writes for its "Top N %" and "Top N elements" conditions.
        for percent, kind, other in (
            ("1", "top_rank_percent", "top_rank"),
            ("0", "top_rank", "top_rank_percent"),
        ):
            with self.subTest(percent=percent):
                doc = self.workbook(
                    {
                        "成绩": sheet(
                            conditional(
                                "F3:F32",
                                cf_rule("top10", dxf_id=0, rank="10", bottom="0", percent=percent),
                            )
                        )
                    }
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        rule_kind=kind, rank=10,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        rule_kind=other, rank=10,
                    )
                )
        doc = self.workbook(
            {"成绩": sheet(conditional("F3:F32", cf_rule("top10", dxf_id=0, rank="5", bottom="1", percent="1")))}
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩",
                rule_kind="bottom_rank_percent", rank=5,
            )
        )
        for kind in ("bottom_rank", "top_rank_percent"):
            with self.subTest(kind=kind):
                self.assertFalse(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        rule_kind=kind, rank=5,
                    )
                )

    def test_an_average_rule_keeps_the_values_above_it_by_default(self) -> None:
        doc = self.workbook(
            {"成绩": sheet(conditional("F3:F32", cf_rule("aboveAverage", dxf_id=0)))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="above_average",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="below_average",
            )
        )

    def test_a_below_average_rule_clears_the_flag(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional("F3:F32", cf_rule("aboveAverage", dxf_id=0, aboveAverage="0"))
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_present",
                sheet="成绩",
                rule_kind="below_average",
            )
        )


class ConditionalFormatPaintTests(ExcelFormulaFormattingCase):
    def painted(self, differential: str, rules: str = "") -> OpenXmlPackage:
        return self.workbook(
            {
                "成绩": sheet(
                    conditional(
                        "F3:F32",
                        rules
                        or cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",)),
                    )
                )
            },
            style_part=styles(dxfs=differential),
        )

    def test_a_conditional_fill_records_its_colour_as_the_background(self) -> None:
        doc = self.painted(dxf(fill=pattern_fill("solid", background='rgb="FFFFC7CE"')))
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_fill_color",
                sheet="成绩",
                applies_to="F3:F32",
                expected_colors="FFC7CE",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_fill_color",
                sheet="成绩",
                expected_colors="C6EFCE",
            )
        )

    def test_a_solid_conditional_fill_paints_its_background_over_its_foreground(self) -> None:
        # openpyxl's PatternFill(fill_type="solid", fgColor=..., bgColor=...) in a differential style.
        both = self.painted(
            dxf(fill=pattern_fill("solid", foreground='rgb="FFFF0000"', background='rgb="FF00FF00"'))
        )
        alone = self.painted(dxf(fill=pattern_fill("solid", foreground='rgb="FF0000FF"')))
        for doc, stated, comparison, answer in (
            (both, "00FF00", "equals", True),
            (both, "FF0000", "equals", False),
            (both, "FF0000", "not_equals", True),
            (alone, "0000FF", "equals", True),
        ):
            with self.subTest(color=stated, comparison=comparison):
                self.assertEqual(
                    self.check(
                        doc, "excel_conditional_format_fill_color", sheet="成绩",
                        applies_to="F3:F32", expected_colors=stated, color_comparison=comparison,
                    ),
                    answer,
                )

    def test_a_foreground_colour_stated_without_a_pattern_is_no_fill(self) -> None:
        """openpyxl's PatternFill(start_color=...) without fill_type: LibreOffice paints nothing and drops it."""
        doc = self.painted(dxf(fill='><fgColor rgb="FFFF0000"/></patternFill>'))
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_fill_color", sheet="成绩", applies_to="F3:F32",
                expected_colors="FF0000",
            )
        )
        self.assertFalse(self.check(doc, "excel_conditional_format_count", sheet="成绩", expected_count=1))
        background = self.painted(dxf(fill='><bgColor rgb="FFFF0000"/></patternFill>'))
        self.assertTrue(
            self.check(
                background, "excel_conditional_format_fill_color", sheet="成绩", applies_to="F3:F32",
                expected_colors="FF0000",
            )
        )

    def test_a_patterned_conditional_fill_records_the_pattern_colour(self) -> None:
        doc = self.painted(
            dxf(fill=pattern_fill("lightHorizontal", foreground='rgb="FFC00000"'))
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_fill_color",
                sheet="成绩",
                expected_colors="C00000",
            )
        )

    def test_a_conditional_font_colour_may_be_excluded(self) -> None:
        doc = self.painted(dxf(font=color(rgb="FF9C0006")))
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_font_color",
                sheet="成绩",
                expected_colors="9C0006",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_font_color",
                sheet="成绩",
                expected_colors="FFFFFF",
                color_comparison="not_equals",
            )
        )

    def test_a_conditional_format_leaving_the_text_alone_states_no_colour(self) -> None:
        doc = self.painted(dxf(fill=pattern_fill("solid", background='rgb="FFFFC7CE"')))
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_font_color",
                sheet="成绩",
                expected_colors="000000",
                color_comparison="not_equals",
            )
        )

    def test_a_themed_conditional_font_colour_resolves_through_the_theme(self) -> None:
        doc = self.painted(dxf(font=color(theme="4")))
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_font_color",
                sheet="成绩",
                expected_colors="4F81BD",
            )
        )

    def test_a_conditional_colour_named_as_a_theme_colour_is_its_hex(self) -> None:
        for differential in (dxf(font=color(theme="4")), dxf(font=color(rgb="FF4F81BD"))):
            doc = self.painted(differential)
            with self.subTest(differential=differential):
                self.assertTrue(
                    self.check(doc, "excel_conditional_format_font_color", sheet="成绩", expected_colors="accent1")
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_conditional_format_font_color", sheet="成绩",
                        expected_colors="accent1", color_comparison="not_equals",
                    )
                )

    def test_a_conditional_border_is_asked_about_by_side(self) -> None:
        doc = self.painted(dxf(border='<bottom style="thin"/><top/>'))
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_border",
                sheet="成绩",
                border_side="bottom",
            )
        )
        # All Borders asks for every edge, and its negation for none: one edge answers neither.
        for expected in (True, False):
            with self.subTest(border_side="all", expected_present=expected):
                self.assertFalse(
                    self.check(
                        doc, "excel_conditional_format_border", sheet="成绩", border_side="all",
                        expected_present=expected,
                    )
                )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_border", sheet="成绩", border_side="top"
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_border",
                sheet="成绩",
                border_side="top",
                expected_present=False,
            )
        )

    def test_a_negation_holds_for_every_selected_conditional_format(self) -> None:
        two_rules = cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",)) + cf_rule(
            "cellIs", dxf_id=1, operator="greaterThan", formulas=("90",), priority=2
        )
        red_fill = dxf(fill=pattern_fill("solid", background='rgb="FFFF0000"'))
        green_fill = dxf(fill=pattern_fill("solid", background='rgb="FF00FF00"'))
        colour = {"expected_colors": "FF0000"}
        for kind, first, second, asked, negated in (
            (
                "excel_conditional_format_fill_color",
                green_fill,
                red_fill,
                colour,
                {**colour, "color_comparison": "not_equals"},
            ),
            (
                "excel_conditional_format_font_color",
                dxf(font=color(rgb="FF000000")),
                dxf(font=color(rgb="FFFF0000")),
                colour,
                {**colour, "color_comparison": "not_equals"},
            ),
            (
                "excel_conditional_format_border",
                dxf(font=color(rgb="FF000000")),
                dxf(border='<bottom style="thin"/>'),
                {"border_side": "bottom"},
                {"border_side": "bottom", "expected_present": False},
            ),
        ):
            with self.subTest(rule=kind):
                doc = self.painted(first + second, two_rules)
                self.assertTrue(self.check(doc, kind, sheet="成绩", **asked))
                self.assertFalse(self.check(doc, kind, sheet="成绩", **negated))
        # A format that paints no fill does not paint the forbidden one.
        doc = self.painted(green_fill + dxf(font=color(rgb="FFFF0000")), two_rules)
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_fill_color",
                sheet="成绩",
                expected_colors="FF0000",
                color_comparison="not_equals",
            )
        )

    def test_an_extension_rule_paints_with_its_inline_format(self) -> None:
        # Excel keeps a rule reading another worksheet in the extension list, its format inline.
        extension = extension_conditional(
            "F3:F32",
            f'<x14:cfRule xmlns:x14="{X14}" type="cellIs" priority="1" operator="greaterThan" id="{{1}}">'
            "<xm:f>Limits!$A$1</xm:f><x14:dxf>"
            '<font><b/><color rgb="FF9C0006"/></font>'
            '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>'
            '<border><bottom style="thin"/></border>'
            "</x14:dxf></x14:cfRule>",
        )
        doc = self.workbook({"成绩": sheet(extension=extension), "Limits": sheet()})
        selector = {"sheet": "成绩", "applies_to": "F3:F32", "rule_kind": "cell_value"}
        self.assertTrue(self.check(doc, "excel_conditional_format_fill_color", expected_colors="FFC7CE", **selector))
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_fill_color", expected_colors="FFC7CE",
                color_comparison="not_equals", **selector,
            )
        )
        self.assertTrue(self.check(doc, "excel_conditional_format_font_color", expected_colors="9C0006", **selector))
        self.assertTrue(self.check(doc, "excel_conditional_format_font_style", font_style="bold", **selector))
        self.assertTrue(self.check(doc, "excel_conditional_format_border", border_side="bottom", **selector))
        self.assertTrue(self.check(doc, "excel_conditional_format_count", sheet="成绩", expected_count=1))

    def test_an_unknown_border_side_asserts_nothing(self) -> None:
        doc = self.painted(dxf(border='<bottom style="thin"/>'))
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_border", sheet="成绩", border_side="下边框"
            )
        )

    def test_all_borders_is_every_edge_drawn_and_its_negation_none(self) -> None:
        every = '<left style="thin"/><right style="thin"/><top style="thin"/><bottom style="medium"/>'
        for border, present, absent in (
            (every, True, False),
            (every.replace('<top style="thin"/>', '<top style="none"/>'), False, False),
            ('<left/><right style="none"/><top/><bottom/>', False, True),
        ):
            doc = self.painted(dxf(border=border))
            for expected, answer in ((True, present), (False, absent)):
                with self.subTest(border=border, expected_present=expected):
                    self.assertIs(
                        self.check(
                            doc, "excel_conditional_format_border", sheet="成绩", border_side="all",
                            expected_present=expected,
                        ),
                        answer,
                    )

    def test_how_many_conditional_formats_paint_a_colour(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional("F3:F32", cf_rule("cellIs", dxf_id=0, formulas=("60",)))
                    + conditional("G3:G32", cf_rule("duplicateValues", dxf_id=1))
                    + conditional("H3:H32", bar_rule(color(rgb="FF638EC6")))
                )
            },
            style_part=styles(
                dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFFFC7CE"'))
                + dxf(font=color(rgb="FF9C0006")),
            ),
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_count", sheet="成绩", expected_count=2
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_count", sheet="成绩", expected_count=3
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_count", sheet="成绩", expected_count=-1
            )
        )

    def test_with_no_sheet_the_whole_workbook_is_counted(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    conditional("F3:F32", cf_rule("cellIs", dxf_id=0, formulas=("60",)))
                    + conditional("G3:G32", cf_rule("duplicateValues", dxf_id=0))
                ),
                "备注": sheet(conditional("B2:B9", cf_rule("duplicateValues", dxf_id=0))),
                "空白": sheet(),
            },
            style_part=styles(dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFFFC7CE"'))),
        )
        # A worksheet with no formats never answers an upper bound for the ones holding them.
        for params, answer in (
            ({"expected_count": 3}, True),
            ({"expected_count": 0}, False),
            ({"expected_count": 2, "count_comparison": "less_than"}, False),
            ({"expected_count": 2, "count_comparison": "not_equals"}, True),
            ({"expected_count": 3, "count_comparison": "not_equals"}, False),
            ({"sheet": "成绩", "expected_count": 2}, True),
            ({"sheet": "空白", "expected_count": 0}, True),
            ({"sheet": "成绩|空白", "expected_count": 2}, True),
            ({"sheet": "缺席", "expected_count": 0}, False),
        ):
            with self.subTest(**params):
                self.assertIs(self.check(doc, "excel_conditional_format_count", **params), answer)


class IconSetAndColorScaleTests(ExcelFormulaFormattingCase):
    def test_the_icon_set_a_conditional_format_marks_cells_with(self) -> None:
        doc = self.workbook(
            {
                "排名": sheet(
                    conditional(
                        "E7:E17",
                        cf_rule(
                            "iconSet",
                            body='<iconSet iconSet="3TrafficLights1">'
                            '<cfvo type="num" val="0"/></iconSet>',
                        ),
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_icon_set",
                sheet="排名",
                applies_to="E7:E17",
                expected_icon_set="3TrafficLights1",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_icon_set",
                sheet="排名",
                expected_icon_set="3Arrows",
            )
        )

    def test_an_icon_set_added_later_is_read_from_the_extension_list(self) -> None:
        doc = self.workbook(
            {
                "排名": sheet(
                    extension=extension_conditional(
                        "C3:H5",
                        '<x14:cfRule type="iconSet" priority="1">'
                        '<x14:iconSet iconSet="3Triangles"/></x14:cfRule>',
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_icon_set",
                sheet="排名",
                applies_to="C3:H5",
                expected_icon_set="3Triangles",
            )
        )

    def test_every_colour_of_a_scale_has_to_be_one_of_its_stops(self) -> None:
        doc = self.workbook(
            {
                "排名": sheet(
                    conditional(
                        "F4:H7",
                        cf_rule(
                            "colorScale",
                            body="<colorScale>"
                            + color(rgb="FFF8696B")
                            + color(rgb="FFFFEB84")
                            + color(rgb="FF63BE7B")
                            + "</colorScale>",
                        ),
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_conditional_format_color_scale",
                sheet="排名",
                applies_to="F4:H7",
                expected_colors="F8696B|FFEB84|63BE7B",
            )
        )
        # The run has a direction: LibreOffice and Excel store the stops from the
        # lowest value to the highest and draw red-to-green and green-to-red
        # differently, so the colours named the other way round are a different
        # scale (LibreOffice resave keeps <color rgb="FFF8696B"/> first for the
        # file above and <color rgb="FF63BE7B"/> first for its reverse).
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_color_scale",
                sheet="排名",
                expected_colors="63BE7B|FFEB84|F8696B",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_conditional_format_color_scale",
                sheet="排名",
                expected_colors="F8696B|00B050",
            )
        )


class DataBarCase(ExcelFormulaFormattingCase):
    def book(self, **attributes: str) -> OpenXmlPackage:
        """A worksheet whose G5:G16 carries one teal data bar."""
        return self.workbook(
            {
                "记录": sheet(
                    conditional(
                        "G5:G16",
                        bar_rule(color(rgb="FF008577"), **attributes),
                    )
                )
            }
        )

    def solid_bar_book(
        self,
        *,
        base: str = "",
        extension: str = 'gradient="0"',
    ) -> OpenXmlPackage:
        """A data bar written as Excel writes one: the 2006 rule and its x14 twin."""
        twin = "{00000000-0000-0000-0000-00000000AB01}"
        rule = (
            f'<cfRule type="dataBar" priority="1"><dataBar {base}>'
            '<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>'
            f'<extLst><ext xmlns:x14="{X14}" uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}">'
            f"<x14:id>{twin}</x14:id></ext></extLst></cfRule>"
        )
        return self.workbook(
            {
                "记录": sheet(
                    conditional("G5:G16", rule),
                    extension=extension_conditional(
                        "G5:G16",
                        f'<x14:cfRule type="dataBar" id="{twin}">'
                        f'<x14:dataBar minLength="0" maxLength="100" {extension}>'
                        '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
                        "</x14:dataBar></x14:cfRule>",
                    ),
                )
            }
        )


class DataBarTests(DataBarCase):

    def test_the_colour_a_data_bar_is_drawn_in(self) -> None:
        doc = self.book()
        self.assertTrue(
            self.check(
                doc,
                "excel_data_bar_color",
                sheet="记录",
                applies_to="G5:G16",
                expected_colors="008577",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_data_bar_color", sheet="记录", expected_colors="638EC6"
            )
        )

    def test_a_data_bar_outside_the_asked_for_cells_answers_nothing(self) -> None:
        doc = self.book()
        self.assertFalse(
            self.check(
                doc,
                "excel_data_bar_color",
                sheet="记录",
                applies_to="H5:H16",
                expected_colors="008577",
            )
        )

    def test_a_data_bar_that_says_nothing_fades_and_shows_its_number(self) -> None:
        doc = self.book()
        self.assertTrue(
            self.check(doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=True)
        )
        self.assertTrue(
            self.check(doc, "excel_data_bar_shows_value", sheet="记录", expected_shown=True)
        )

    def test_a_solid_data_bar_states_that_it_does_not_fade(self) -> None:
        doc = self.solid_bar_book()
        self.assertTrue(
            self.check(
                doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=False
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=True
            )
        )

    def test_a_data_bar_may_hide_the_cell_number(self) -> None:
        doc = self.book(showValue="0")
        self.assertTrue(
            self.check(
                doc, "excel_data_bar_shows_value", sheet="记录", expected_shown=False
            )
        )

    def test_an_unreadable_switch_answers_neither_expectation(self) -> None:
        for value in ("True", ""):
            with self.subTest(value=value):
                for expected in (True, False):
                    self.assertFalse(
                        self.check(
                            self.book(showValue=value), "excel_data_bar_shows_value", sheet="记录",
                            expected_shown=expected,
                        )
                    )
                    self.assertFalse(
                        self.check(
                            self.solid_bar_book(extension=f'gradient="{value}"'), "excel_data_bar_gradient",
                            sheet="记录", expected_gradient=expected,
                        )
                    )

    def test_a_worksheet_without_a_data_bar_answers_neither_expectation(self) -> None:
        doc = self.workbook({"记录": sheet()})
        self.assertFalse(
            self.check(doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=True)
        )
        self.assertFalse(
            self.check(
                doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=False
            )
        )

class CellBorderColorTests(ExcelFormulaFormattingCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "销售记录": sheet(
                    cells=row(
                        1,
                        cell("A1", value="1", style=1)
                        + cell("B1", value="1", style=2)
                        + cell("C1", value="1", style=3),
                    )
                ),
            },
            # The first format draws every cell the worksheet does not write, so it has no border.
            style_part=styles(
                borders='<border><left style="thin"><color rgb="FFFF0000"/></left>'
                '<right style="thin"><color rgb="FFFF0000"/></right>'
                '<top style="thin"><color rgb="FFFF0000"/></top>'
                '<bottom style="thin"><color rgb="FF0070C0"/></bottom></border>'
                '<border><bottom style="thin"/></border>'
                "<border/>",
                cell_xfs='<xf borderId="2"/><xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )

    def test_one_side_is_read_off_its_own_colour(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_border_color",
                sheet="销售记录",
                addresses="A1",
                border_side="bottom",
                expected_colors="0070C0",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_border_color",
                sheet="销售记录",
                addresses="A1",
                border_side="bottom",
                expected_colors="FF0000",
            )
        )

    def test_all_reads_every_one_of_the_four_edges(self) -> None:
        book = self.book()
        for stated, comparison, expected in (
            ("FF0000", "equals", False),
            ("0070C0", "equals", False),
            ("FF0000|0070C0", "equals", True),
            ("FF0000", "not_equals", False),
            ("00B050", "not_equals", True),
        ):
            with self.subTest(color=stated, comparison=comparison):
                self.assertEqual(
                    self.check(
                        book,
                        "excel_cell_border_color",
                        sheet="销售记录",
                        addresses="A1",
                        border_side="all",
                        expected_colors=stated,
                        color_comparison=comparison,
                    ),
                    expected,
                )

    def test_an_edge_drawn_by_the_neighbouring_cell_is_read(self) -> None:
        # B2's top border is the line under B1, and C2's the line under C1.
        book = self.workbook(
            {
                "表": sheet(
                    cells=row(1, cell("B1", value="1", style=0) + cell("C1", value="1", style=0))
                    + row(2, cell("B2", value="1", style=1) + cell("C2", value="1", style=2))
                ),
            },
            style_part=styles(
                borders="<border/>"
                '<border><top style="medium"><color rgb="FF2F75B5"/></top></border>'
                '<border><top style="thin"><color rgb="FFFF0000"/></top></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )
        for address, stated, comparison, expected in (
            ("B1", "2F75B5", "equals", True),
            ("B1", "2F75B5", "not_equals", False),
            ("B1", "FF0000", "not_equals", True),
            ("C1", "FF0000", "equals", True),
            ("C1", "2F75B5", "equals", False),
        ):
            with self.subTest(address=address, color=stated, comparison=comparison):
                self.assertEqual(
                    self.check(
                        book, "excel_cell_border_color", sheet="表", addresses=address,
                        border_side="bottom", expected_colors=stated, color_comparison=comparison,
                    ),
                    expected,
                )

    def test_the_wider_of_two_lines_on_one_edge_shows_its_colour(self) -> None:
        def book(lower: str) -> OpenXmlPackage:
            return self.workbook(
                {"表": sheet(cells=row(1, cell("A1", value="1", style=1)) + row(2, cell("A2", value="1", style=2)))},
                style_part=styles(
                    borders="<border/>"
                    '<border><bottom style="thin"><color rgb="FFFF0000"/></bottom></border>'
                    f"<border>{lower}</border>",
                    cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
                ),
            )

        wider = book('<top style="thick"><color rgb="FF0070C0"/></top>')
        level = book('<top style="dashed"><color rgb="FF0070C0"/></top>')
        for doc, stated, comparison, expected in (
            (wider, "0070C0", "equals", True),
            (wider, "FF0000", "equals", False),
            (wider, "FF0000", "not_equals", True),
            # Two lines of one width: LibreOffice draws the lower cell's.
            (level, "0070C0", "equals", True),
            (level, "FF0000", "equals", False),
            (level, "FF0000", "not_equals", True),
        ):
            with self.subTest(wider=doc is wider, color=stated, comparison=comparison):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_border_color", sheet="表", addresses="A1",
                        border_side="bottom", expected_colors=stated, color_comparison=comparison,
                    ),
                    expected,
                )

    def test_of_two_lines_of_one_width_the_right_or_lower_cells_shows(self) -> None:
        """LibreOffice draws B2's thin grey right border meeting C2's thin blue left one blue, and the reverse grey."""
        def book(left: str, right: str) -> OpenXmlPackage:
            return self.workbook(
                {"表": sheet(cells=row(2, cell("B2", value="1", style=1) + cell("C2", value="1", style=2)))},
                style_part=styles(
                    borders="<border/>"
                    f'<border><right style="thin"><color rgb="{left}"/></right></border>'
                    f'<border><left style="thin"><color rgb="{right}"/></left></border>',
                    cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
                ),
            )

        for doc, shown in ((book("FFB7C9D3", "FF2F75B5"), "2F75B5"), (book("FF2F75B5", "FFB7C9D3"), "B7C9D3")):
            for address, side in (("B2", "right"), ("C2", "left")):
                with self.subTest(shown=shown, address=address):
                    self.assertTrue(
                        self.check(
                            doc, "excel_cell_border_color", sheet="表", addresses=address,
                            border_side=side, expected_colors=shown,
                        )
                    )
                    hidden = "B7C9D3" if shown == "2F75B5" else "2F75B5"
                    self.assertTrue(
                        self.check(
                            doc, "excel_cell_border_color", sheet="表", addresses=address,
                            border_side=side, expected_colors=hidden, color_comparison="not_equals",
                        )
                    )

    def test_a_diagonal_is_drawn_only_in_a_direction_its_flags_turn_on(self) -> None:
        book = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="1", style=0) + cell("B1", value="1", style=1)))},
            style_part=styles(
                borders='<border><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border>'
                '<border diagonalDown="1"><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        for address, comparison, expected in (
            ("A1", "equals", False),
            ("A1", "not_equals", False),
            ("B1", "equals", True),
        ):
            with self.subTest(address=address, comparison=comparison):
                self.assertEqual(
                    self.check(
                        book, "excel_cell_border_color", sheet="表", addresses=address,
                        border_side="diagonal", expected_colors="FF0000", color_comparison=comparison,
                    ),
                    expected,
                )

    def test_a_border_left_in_the_automatic_colour_is_drawn_black(self) -> None:
        # openpyxl's Side(style="thin") writes no colour child; Excel and LibreOffice draw it black.
        automatic = self.workbook(
            {"销售记录": sheet(cells=row(1, cell("A1", value="1", style=0)))},
            style_part=styles(
                borders='<border><bottom style="thin"><color auto="1"/></bottom></border>',
                cell_xfs='<xf borderId="0"/>',
            ),
        )
        for book, address in ((self.book(), "B1"), (automatic, "A1")):
            for stated, comparison, expected in (
                ("000000", "equals", True),
                ("000000", "not_equals", False),
                ("FF0000", "equals", False),
                ("FF0000", "not_equals", True),
            ):
                with self.subTest(address=address, color=stated, comparison=comparison):
                    self.assertEqual(
                        self.check(
                            book,
                            "excel_cell_border_color",
                            sheet="销售记录",
                            addresses=address,
                            border_side="bottom",
                            expected_colors=stated,
                            color_comparison=comparison,
                        ),
                        expected,
                    )

    def test_a_cell_with_no_border_at_all_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_border_color",
                sheet="销售记录",
                addresses="C1",
                border_side="all",
                expected_colors="FF0000",
            )
        )

    def test_a_rule_naming_no_colour_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_border_color",
                sheet="销售记录",
                addresses="A1",
                border_side="left",
                expected_colors="",
            )
        )

class FormulaKindTests(ExcelFormulaFormattingCase):
    def book(self) -> OpenXmlPackage:
        cells = row(
            1,
            '<c r="A1"><f t="array" ref="A1:A3">SUM(B1:B3*C1:C3)</f><v>9</v></c>'
            + cell("B1", formula="B2+1", value="3")
            + shared_formula("C1", "0", formula="C2*2")
            + '<c r="D1"><f t="dataTable" ref="D1:D5" dt2D="0" dtr="0"/><v>7</v></c>'
            + cell("E1", value="5"),
        )
        return self.workbook({"测算": sheet(cells=cells)})

    def test_each_kind_is_read_off_the_formula_type(self) -> None:
        book = self.book()
        for address, kind in (
            ("A1", "array"),
            ("B1", "normal"),
            ("C1", "normal"),
            ("D1", "dataTable"),
        ):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_cell_formula_kind",
                        sheet="测算",
                        addresses=address,
                        expected_kind=kind,
                    )
                )

    def test_one_kind_does_not_answer_for_another(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_formula_kind",
                sheet="测算",
                addresses="B1",
                expected_kind="array",
            )
        )

    def test_a_cell_holding_no_formula_matches_no_kind(self) -> None:
        book = self.book()
        for kind in ("normal", "array"):
            with self.subTest(expected_kind=kind):
                self.assertFalse(
                    self.check(
                        book,
                        "excel_cell_formula_kind",
                        sheet="测算",
                        addresses="E1",
                        expected_kind=kind,
                    )
                )

    def test_every_listed_cell_has_to_be_of_that_kind(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_formula_kind",
                sheet="测算",
                addresses="A1|B1",
                expected_kind="array",
            )
        )


class CellRichTextTests(ExcelFormulaFormattingCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "说明": sheet(
                    cells=row(
                        1,
                        '<c r="A1" t="s"><v>0</v></c>'
                        + '<c r="B1" t="s"><v>1</v></c>'
                        + cell("C1", value="7"),
                    )
                ),
            },
            shared_strings='<si><r><rPr><b/></rPr><t>注意</t></r>'
            '<r><rPr><color rgb="FFFF0000"/><i/></rPr><t>红字</t></r></si>'
            "<si><t>普通文本</t></si>",
        )

    def test_a_run_property_is_found_on_part_of_the_text(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book, "excel_cell_rich_text_format", sheet="说明", addresses="A1", property="bold"
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_rich_text_format",
                sheet="说明",
                addresses="A1",
                property="color",
                expected_value="FF0000",
            )
        )

    def test_a_property_no_run_states_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_rich_text_format",
                sheet="说明",
                addresses="A1",
                property="underline",
            )
        )

    def test_a_cell_formatted_in_one_piece_has_no_runs(self) -> None:
        book = self.book()
        for address in ("B1", "C1"):
            with self.subTest(address=address):
                self.assertFalse(
                    self.check(
                        book,
                        "excel_cell_rich_text_format",
                        sheet="说明",
                        addresses=address,
                        property="bold",
                    )
                )

class CellRichTextOnePieceTests(ExcelFormulaFormattingCase):
    """A string in one run looks the same as a plain string in a cell font carrying the run's formatting."""

    def book(self, text: str, *, cell_font: str) -> OpenXmlPackage:
        return self.workbook(
            {"说明": sheet(cells=row(1, '<c r="A1" t="s" s="1"><v>0</v></c>'))},
            shared_strings=text,
            style_part=styles(
                fonts=f'<font><sz val="11"/><name val="Calibri"/></font>{cell_font}',
                cell_xfs='<xf numFmtId="0"/><xf numFmtId="0" fontId="1" applyFont="1"/>',
            ),
        )

    def asks(self, doc: OpenXmlPackage, property_name: str, expected: str = "") -> bool:
        params: dict[str, object] = {"sheet": "说明", "addresses": "A1", "property": property_name}
        if expected:
            params["expected_value"] = expected
        return self.check(doc, "excel_cell_rich_text_format", **params)

    def test_a_whole_text_run_and_the_cell_font_it_is_saved_as_agree(self) -> None:
        run = self.book(
            '<si><r><rPr><b/><sz val="18"/></rPr><t>标题</t></r></si>',
            cell_font='<font><sz val="11"/><name val="Calibri"/></font>',
        )
        plain = self.book(
            "<si><t>标题</t></si>",
            cell_font='<font><b val="true"/><sz val="18"/><name val="Calibri"/></font>',
        )
        for doc in (run, plain):
            with self.subTest(doc=doc.filename):
                self.assertTrue(self.asks(doc, "bold"))
                self.assertTrue(self.asks(doc, "size", "18"))
                self.assertTrue(self.asks(doc, "size"))
                self.assertFalse(self.asks(doc, "italic"))
                self.assertFalse(self.asks(doc, "size", "11"))

    def test_a_plain_string_in_the_default_font_carries_nothing_of_its_own(self) -> None:
        plain = self.book(
            "<si><t>标题</t></si>",
            cell_font='<font><sz val="11"/><name val="Calibri"/></font>',
        )
        self.assertFalse(self.asks(plain, "bold"))
        self.assertFalse(self.asks(plain, "size"))
        self.assertFalse(self.asks(plain, "font"))


class ConditionalFormatPriorityTests(ExcelFormulaFormattingCase):
    """A rule's format shows only where no rule painting before it holds, and two rules of one priority have no order."""

    GREEN = dxf(fill=pattern_fill("solid", background='rgb="FF00B050"'))
    RED = dxf(fill=pattern_fill("solid", background='rgb="FFFF0000"'))
    BOLD = dxf(font="<b/>")

    def book(self, blocks: str, dxfs: str = GREEN + RED) -> OpenXmlPackage:
        return self.workbook({"成绩": sheet(blocks)}, style_part=styles(dxfs=dxfs))

    def red(
        self, doc: OpenXmlPackage, operator: str = "greaterThan", formulas: str = "100", applies_to: str = "A2:A7"
    ) -> tuple[bool, bool]:
        """The red-fill check on the rule asked about, and its negation."""
        asked = dict(sheet="成绩", applies_to=applies_to, rule_kind="cell_value", operator=operator, formulas=formulas)
        return (
            self.check(doc, "excel_conditional_format_fill_color", expected_colors="FF0000", **asked),
            self.check(
                doc, "excel_conditional_format_fill_color", expected_colors="FF0000",
                color_comparison="not_equals", **asked,
            ),
        )

    def test_a_rule_painting_first_hides_a_later_one_wherever_both_hold(self) -> None:
        """openpyxl appends the added rule after the seed's: > 50 green shows on every cell > 100 red reaches."""
        seed_first = self.book(conditional(
            "A2:A7",
            cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("50",), priority=1)
            + cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2),
        ))
        self.assertEqual(self.red(seed_first), (False, False))
        # The seed's rule is still the one painting first, so it is told.
        self.assertTrue(
            self.check(
                seed_first, "excel_conditional_format_fill_color", sheet="成绩", applies_to="A2:A7",
                rule_kind="cell_value", operator="greaterThan", formulas="50", expected_colors="00B050",
            )
        )
        # The added rule put first, as Excel's dialog puts a new rule, paints its own cells.
        added_first = self.book(conditional(
            "A2:A7",
            cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("50",), priority=2)
            + cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=1),
        ))
        self.assertEqual(self.red(added_first), (True, False))

    def test_a_first_rule_setting_something_else_still_hides_the_later_one_in_libreoffice(self) -> None:
        """Excel adds the red fill to a bold cell, LibreOffice paints the first rule's format alone."""
        doc = self.book(
            conditional("A2:B7", cf_rule("cellIs", dxf_id=2, operator="greaterThan", formulas=("50",), priority=1))
            + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
            dxfs=self.GREEN + self.RED + self.BOLD,
        )
        self.assertEqual(self.red(doc), (False, False))
        # Ranges that do not meet, or the cells asked about lying outside the first rule, leave it painted.
        apart = self.book(
            conditional("B2:B7", cf_rule("cellIs", dxf_id=2, operator="greaterThan", formulas=("50",), priority=1))
            + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
            dxfs=self.GREEN + self.RED + self.BOLD,
        )
        self.assertEqual(self.red(apart), (True, False))
        partly = self.book(
            conditional("A2:A3", cf_rule("cellIs", dxf_id=2, operator="greaterThan", formulas=("50",), priority=1))
            + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
            dxfs=self.GREEN + self.RED + self.BOLD,
        )
        self.assertEqual(self.red(partly), (False, False))
        self.assertEqual(self.red(partly, applies_to="A4:A7"), (True, False))

    def test_conditions_that_cannot_hold_together_leave_the_later_rule_painted(self) -> None:
        for first, second, operator, formulas, told in (
            (("greaterThan", ("100",)), ("lessThan", ("50",)), "lessThan", "50", True),
            (("greaterThan", ("100",)), ("lessThanOrEqual", ("100",)), "lessThanOrEqual", "100", True),
            (("greaterThanOrEqual", ("100",)), ("lessThanOrEqual", ("100",)), "lessThanOrEqual", "100", False),
            (("between", ("60", "80")), ("notBetween", ("50", "90")), "notBetween", "50|90", True),
            (("between", ("60", "80")), ("greaterThan", ("70",)), "greaterThan", "70", False),
            (("equal", ('"Late"',)), ("equal", ('"Done"',)), "equal", '"Done"', True),
            (("equal", ('"Late"',)), ("equal", ('"late"',)), "equal", '"late"', False),
            (("equal", ('"Late"',)), ("notEqual", ('"Late"',)), "notEqual", '"Late"', True),
            (("notEqual", ('"Late"',)), ("notEqual", ('"Done"',)), "notEqual", '"Done"', False),
            (("equal", ('"Late"',)), ("greaterThan", ("100",)), "greaterThan", "100", False),
            (("greaterThan", ("B2",)), ("lessThan", ("50",)), "lessThan", "50", False),
        ):
            doc = self.book(conditional(
                "A2:A7",
                cf_rule("cellIs", dxf_id=0, operator=first[0], formulas=first[1], priority=1)
                + cf_rule("cellIs", dxf_id=1, operator=second[0], formulas=second[1], priority=2),
            ))
            with self.subTest(first=first, second=second):
                self.assertEqual(self.red(doc, operator, formulas), (True, False) if told else (False, False))

    def test_an_expression_comparing_each_cell_is_read_as_the_comparison(self) -> None:
        for formula, told in (("A2>100", True), ("$A2>=40", False), ("$B2>100", False)):
            doc = self.book(conditional(
                "A2:A7",
                cf_rule("expression", dxf_id=0, formulas=(formula,), priority=1)
                + cf_rule("cellIs", dxf_id=1, operator="lessThan", formulas=("50",), priority=2),
            ))
            with self.subTest(formula=formula):
                self.assertEqual(self.red(doc, "lessThan", "50"), (True, False) if told else (False, False))

    def test_only_a_rule_painting_a_format_paints_first(self) -> None:
        """A colour scale, a data bar or a rule naming no format leaves a later rule's font as it is."""
        for first in (
            '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/>'
            '<color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule>',
            bar_rule(color(rgb="FF638EC6")),
            cf_rule("cellIs", operator="greaterThan", formulas=("50",), priority=1),
            cf_rule("expression", dxf_id=0, formulas=("Pending",), priority=1),
        ):
            doc = self.book(
                conditional("A2:A7", first)
                + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
                dxfs=self.GREEN + dxf(font=color(rgb="FFFF0000")),
            )
            with self.subTest(first=first):
                self.assertTrue(
                    self.check(
                        doc, "excel_conditional_format_font_color", sheet="成绩", applies_to="A2:A7",
                        rule_kind="cell_value", operator="greaterThan", formulas="100", expected_colors="FF0000",
                    )
                )

    def test_a_colour_scale_paints_its_colour_over_a_fill(self) -> None:
        """LibreOffice fills a graded cell with the scale's colour whatever the priorities."""
        scale = (
            '<cfRule type="colorScale" priority="{priority}"><colorScale><cfvo type="min"/><cfvo type="max"/>'
            '<color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule>'
        )
        for priority in (1, 3):
            doc = self.book(
                conditional("A2:A7", scale.format(priority=priority))
                + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
            )
            with self.subTest(priority=priority):
                self.assertEqual(self.red(doc), (False, False))
        elsewhere = self.book(
            conditional("B2:B7", scale.format(priority=1))
            + conditional("A2:A7", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2)),
        )
        self.assertEqual(self.red(elsewhere), (True, False))

    def test_two_rules_of_one_priority_reaching_one_cell_are_told_neither_way(self) -> None:
        """LibreOffice keeps one rule per priority of a block, which a seed it saved and openpyxl's numbering leave behind."""
        blocks = conditional(
            "A2:A7",
            cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("50",), priority=2)
            + cf_rule("cellIs", dxf_id=1, operator="greaterThanOrEqual", formulas=("90",), priority=2),
        )
        doc = self.book(blocks)
        self.assertEqual(self.red(doc, "greaterThanOrEqual", "90"), (False, False))
        for comparison in ("equals", "not_equals", "greater_or_equal"):
            with self.subTest(count_comparison=comparison):
                self.assertFalse(
                    self.check(
                        doc, "excel_conditional_format_count", sheet="成绩",
                        expected_count=2, count_comparison=comparison,
                    )
                )
        self.assertFalse(
            self.check(doc, "excel_conditional_format_present", sheet="成绩", applies_to="A2:A7",
                       rule_kind="cell_value", operator="greaterThanOrEqual", formulas="90")
        )
        # One priority over cells that do not meet orders nothing and is told.
        apart = self.book(
            conditional("A2:A7", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("50",), priority=2))
            + conditional("B2:B7", cf_rule("cellIs", dxf_id=1, operator="greaterThanOrEqual", formulas=("90",), priority=2))
        )
        self.assertTrue(self.check(apart, "excel_conditional_format_count", sheet="成绩", expected_count=2))
        self.assertTrue(
            self.check(apart, "excel_conditional_format_present", sheet="成绩", applies_to="B2:B7",
                       rule_kind="cell_value", operator="greaterThanOrEqual", formulas="90")
        )

    def test_one_priority_in_two_blocks_paints_the_earlier_block_first(self) -> None:
        """openpyxl numbers a rule it adds over a range of its own after a LibreOffice-saved seed's rules alike.

        LibreOffice keeps both, paints the block written first first and
        numbers them apart when it saves.
        """
        doc = self.book(
            conditional("A2:A7", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("50",), priority=2))
            + conditional("A2:A20", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2))
        )
        self.assertEqual(self.red(doc), (True, False))
        self.assertTrue(
            self.check(doc, "excel_conditional_format_present", sheet="成绩", applies_to="A2:A7",
                       rule_kind="cell_value", operator="greaterThan", formulas="100")
        )
        self.assertTrue(self.check(doc, "excel_conditional_format_count", sheet="成绩", expected_count=2))
        # Conditions holding together: the earlier block's rule paints those cells.
        green_first = self.book(
            conditional("A2:A7", cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("50",), priority=2))
            + conditional("A2:A20", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2))
        )
        self.assertEqual(self.red(green_first), (False, False))
        red_first = self.book(
            conditional("A2:A20", cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=2))
            + conditional("A2:A7", cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("50",), priority=2))
        )
        self.assertEqual(self.red(red_first), (True, False))

    def test_an_untold_rule_beside_a_told_one_leaves_the_assertion_to_the_told_one(self) -> None:
        """One selected format painting what is asked is enough; the negation still covers the untold one."""
        doc = self.book(conditional(
            "A2:A7",
            cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("50",), priority=2)
            + cf_rule("cellIs", dxf_id=1, operator="greaterThan", formulas=("100",), priority=1),
        ))
        by_kind = dict(sheet="成绩", applies_to="A2:A7", rule_kind="cell_value")
        self.assertTrue(self.check(doc, "excel_conditional_format_fill_color", expected_colors="FF0000", **by_kind))
        self.assertFalse(self.check(doc, "excel_conditional_format_fill_color", expected_colors="00B050", **by_kind))
        self.assertFalse(
            self.check(doc, "excel_conditional_format_fill_color", expected_colors="0000FF",
                       color_comparison="not_equals", **by_kind)
        )
        for bold_priority, told in ((1, True), (2, False)):
            contains = (
                '<cfRule type="containsText" priority="{priority}" operator="containsText" text="{text}" dxfId="{dxf}">'
                '<formula>NOT(ISERROR(SEARCH("{text}",A2)))</formula></cfRule>'
            )
            styled = self.book(
                conditional(
                    "A2:A7",
                    contains.format(priority=3 - bold_priority, text="Pending", dxf=0)
                    + contains.format(priority=bold_priority, text="Verified", dxf=1),
                ),
                dxfs=self.GREEN + dxf(font="<b/>", border='<bottom style="thin"/>'),
            )
            asked = dict(sheet="成绩", applies_to="A2:A7", rule_kind="contains_text", operator="containsText")
            with self.subTest(bold_priority=bold_priority):
                self.assertEqual(
                    self.check(styled, "excel_conditional_format_font_style", font_style="bold", **asked), told
                )
                self.assertFalse(
                    self.check(styled, "excel_conditional_format_font_style", font_style="italic",
                               expected_present=False, **asked)
                )
                self.assertEqual(
                    self.check(styled, "excel_conditional_format_border", border_side="bottom", **asked), told
                )
                self.assertFalse(
                    self.check(styled, "excel_conditional_format_border", border_side="top",
                               expected_present=False, **asked)
                )

    def test_a_data_bar_and_its_extension_twin_are_one_rule(self) -> None:
        twinned = (
            '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/>'
            '<color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" '
            f'xmlns:x14="{X14}"><x14:id>{{AB}}</x14:id></ext></extLst></cfRule>'
        )
        twin = (
            f'<x14:cfRule xmlns:x14="{X14}" type="dataBar" priority="1" id="{{AB}}">'
            '<x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
            "</x14:dataBar></x14:cfRule>"
        )
        doc = self.workbook({"成绩": sheet(conditional("A2:A7", twinned), extension=extension_conditional("A2:A7", twin))})
        self.assertTrue(
            self.check(doc, "excel_conditional_format_present", sheet="成绩", applies_to="A2:A7", rule_kind="data_bar")
        )


class ConditionalFontStyleTests(ExcelFormulaFormattingCase):
    def book(self) -> OpenXmlPackage:
        rules = (
            '<cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="0">'
            "<formula>90</formula></cfRule>"
        )
        return self.workbook(
            {"成绩": sheet(conditional("B2:B20", rules))},
            style_part=styles(dxfs=dxf(font='<b/><i val="0"/>')),
        )

    def test_a_toggle_the_format_paints_is_found(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_conditional_format_font_style",
                sheet="成绩",
                font_style="bold",
            )
        )

    def test_a_toggle_the_format_clears_is_not_present(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_conditional_format_font_style",
                sheet="成绩",
                font_style="italic",
                expected_present=False,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_conditional_format_font_style",
                sheet="成绩",
                font_style="italic",
            )
        )

    def test_turning_a_toggle_off_holds_for_every_format_naming_it(self) -> None:
        rules = (
            '<cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="0">'
            "<formula>90</formula></cfRule>"
            '<cfRule type="cellIs" priority="2" operator="lessThan" dxfId="1">'
            "<formula>60</formula></cfRule>"
        )
        book = self.workbook(
            {"成绩": sheet(conditional("B2:B20", rules))},
            style_part=styles(dxfs=dxf(font='<b val="0"/>') + dxf(font="<b/>")),
        )
        self.assertFalse(
            self.check(
                book,
                "excel_conditional_format_font_style",
                sheet="成绩",
                font_style="bold",
                expected_present=False,
            )
        )
        self.assertTrue(
            self.check(book, "excel_conditional_format_font_style", sheet="成绩", font_style="bold")
        )

    def test_a_toggle_the_format_leaves_alone_answers_neither_way(self) -> None:
        for expected in (True, False):
            with self.subTest(expected_present=expected):
                self.assertFalse(
                    self.check(
                        self.book(),
                        "excel_conditional_format_font_style",
                        sheet="成绩",
                        font_style="underline",
                        expected_present=expected,
                    )
                )


if __name__ == "__main__":
    unittest.main()


class FormulaFunctionTests(ExcelFormulaFormattingCase):
    def book(self, *formulas: str) -> OpenXmlPackage:
        """One worksheet holding each formula in its own column of row 1."""
        cells = "".join(
            cell(f"{chr(ord('A') + index)}1", formula=text)
            for index, text in enumerate(formulas)
        )
        return self.workbook({"成绩": sheet(cells=row(1, cells))})

    def test_the_name_is_matched_as_a_whole_call(self) -> None:
        doc = self.book("SUMIFS(C:C,A:A,&quot;张&quot;,B:B,1)")
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="SUMIFS",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="SUMIF",
            )
        )

    def test_a_function_stored_under_two_prefixes_is_a_call(self) -> None:
        """Excel saves FILTER and SORT as _xlfn._xlws.FILTER and _xlfn._xlws.SORT."""
        doc = self.book("_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A2:B9,B2:B9&gt;0))")
        for name in ("SORT", "FILTER"):
            with self.subTest(name=name):
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_function",
                        sheet="成绩",
                        addresses="A1",
                        expected_function=name,
                    )
                )

    def test_a_name_inside_a_text_literal_is_not_a_call(self) -> None:
        doc = self.book('IF(A2&gt;0,"用 VLOOKUP(x) 查","")')
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="VLOOKUP",
            )
        )

    def test_every_listed_cell_has_to_call_the_same_alternative(self) -> None:
        doc = self.book("VLOOKUP(D1,G:H,2,0)", "LOOKUP(D1,G:H)")
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="VLOOKUP|LOOKUP",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1|B1",
                expected_function="VLOOKUP|LOOKUP",
            )
        )

    def test_the_negation_asks_for_no_call_at_any_depth(self) -> None:
        doc = self.book("IFERROR(VLOOKUP(D1,G:H,2,0),0)")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="VLOOKUP",
                expected_present=False,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="HLOOKUP",
                expected_present=False,
            )
        )

    def test_a_prefixed_name_is_compared_without_its_prefix(self) -> None:
        doc = self.book("_xlfn.IFS(A2&gt;90,1,A2&gt;60,2)")
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="IFS",
            )
        )

    def test_a_function_wrapping_only_typed_constants_is_not_a_use_of_it(self) -> None:
        # =SUM(210) is a total typed in behind an equals sign, not one computed
        # with SUM, so it does not answer a task asking the column use SUM; a SUM
        # over cells does.
        hardcoded = self.book("SUM(210)")
        self.assertFalse(
            self.check(
                hardcoded, "excel_cell_formula_function", sheet="成绩",
                addresses="A1", expected_function="SUM",
            )
        )
        self.assertFalse(
            self.check(
                hardcoded, "excel_cell_formula_outer_function", sheet="成绩",
                addresses="A1", expected_function="SUM",
            )
        )
        computed = self.book("SUM(A2:A9)")
        self.assertTrue(
            self.check(
                computed, "excel_cell_formula_function", sheet="成绩",
                addresses="A1", expected_function="SUM",
            )
        )

    def test_a_link_made_from_constants_is_a_formula(self) -> None:
        """=HYPERLINK("#Summary!A1","Back") makes a link no typed value makes; both applications show the formula."""
        doc = self.book("HYPERLINK(&quot;#Summary!A1&quot;,&quot;Back&quot;)")
        self.assertTrue(self.check(doc, "excel_cell_formula_present", sheet="成绩", addresses="A1"))
        for name in ("excel_cell_formula_function", "excel_cell_formula_outer_function"):
            with self.subTest(rule=name):
                self.assertTrue(
                    self.check(doc, name, sheet="成绩", addresses="A1", expected_function="HYPERLINK")
                )


class FormulaOuterFunctionTests(ExcelFormulaFormattingCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook({"成绩": sheet(cells=row(1, cell("A1", formula=formula)))})

    def test_the_outer_function_is_the_one_wrapping_the_rest(self) -> None:
        doc = self.book('IFERROR(VLOOKUP(D1,G:H,2,0),"")')
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_outer_function",
                sheet="成绩",
                addresses="A1",
                expected_function="IFERROR",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_outer_function",
                sheet="成绩",
                addresses="A1",
                expected_function="VLOOKUP",
            )
        )

    def test_a_formula_that_is_not_one_call_has_no_outer_function(self) -> None:
        for formula in ("SUM(A2:A9)/2", "SUM(A2)+SUM(B2)", "-SUM(A2:A9)"):
            with self.subTest(formula=formula):
                self.assertFalse(
                    self.check(
                        self.book(formula),
                        "excel_cell_formula_outer_function",
                        sheet="成绩",
                        addresses="A1",
                        expected_function="SUM",
                    )
                )

    def test_the_plain_call_rule_still_answers_those(self) -> None:
        self.assertTrue(
            self.check(
                self.book("SUM(A2:A9)/2"),
                "excel_cell_formula_function",
                sheet="成绩",
                addresses="A1",
                expected_function="SUM",
            )
        )


class FormulaNestingTests(ExcelFormulaFormattingCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook({"成绩": sheet(cells=row(1, cell("A1", formula=formula)))})

    def test_a_nested_if_is_found_inside_its_outer_call(self) -> None:
        doc = self.book('IF(B1&gt;=60,"及格",IF(B1&gt;=40,"补考","不及格"))')
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_nests",
                sheet="成绩",
                addresses="A1",
                outer_function="IF",
                inner_function="IF",
            )
        )

    def test_two_calls_side_by_side_are_not_nested(self) -> None:
        doc = self.book("SUM(A2:A9)+SUM(B2:B9)")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_nests",
                sheet="成绩",
                addresses="A1",
                outer_function="SUM",
                inner_function="SUM",
            )
        )

    def test_the_order_of_the_two_names_matters(self) -> None:
        doc = self.book('IFERROR(VLOOKUP(D1,G:H,2,0),"")')
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_nests",
                sheet="成绩",
                addresses="A1",
                outer_function="IFERROR",
                inner_function="VLOOKUP",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_nests",
                sheet="成绩",
                addresses="A1",
                outer_function="VLOOKUP",
                inner_function="IFERROR",
            )
        )

    def test_a_rule_naming_only_one_function_asserts_nothing(self) -> None:
        doc = self.book("IF(A2,IF(B2,1,2),3)")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_nests",
                sheet="成绩",
                addresses="A1",
                outer_function="IF",
            )
        )


class FormulaReferenceTests(ExcelFormulaFormattingCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook(
            {"成绩": sheet(cells=row(1, cell("A1", formula=formula))), "参数": sheet()}
        )

    def test_a_reference_is_compared_without_its_anchors(self) -> None:
        doc = self.book("VLOOKUP(D1,$G$2:$H$9,2,0)")
        for stated in ("G2:H9", "$G$2:$H$9", "g2:h9"):
            with self.subTest(stated=stated):
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_reference",
                        sheet="成绩",
                        addresses="A1",
                        expected_reference=stated,
                    )
                )

    def test_a_named_sheet_requires_the_reference_to_be_qualified(self) -> None:
        doc = self.book("SUM(参数!B2:B9)")
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_reference",
                sheet="成绩",
                addresses="A1",
                expected_reference="B2:B9",
                expected_sheet="参数",
            )
        )
        self.assertFalse(
            self.check(
                self.book("SUM(B2:B9)"),
                "excel_cell_formula_reference",
                sheet="成绩",
                addresses="A1",
                expected_reference="B2:B9",
                expected_sheet="参数",
            )
        )

    def test_a_quoted_sheet_name_keeps_its_doubled_apostrophe(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(cells=row(1, cell("A1", formula="SUM('Critic''s Board'!B2:B20)"))),
                "Critic's Board": sheet(),
            }
        )
        for expected_sheet, verdict in (("Critic's Board", True), ("s Board", False)):
            with self.subTest(expected_sheet=expected_sheet):
                self.assertIs(
                    self.check(
                        doc,
                        "excel_cell_formula_reference",
                        sheet="成绩",
                        addresses="A1",
                        expected_reference="B2:B20",
                        expected_sheet=expected_sheet,
                    ),
                    verdict,
                )

    def test_a_whole_column_or_row_is_one_reference(self) -> None:
        doc = self.book("SUM(B:B)+VLOOKUP(D1,$F:$G,2,0)+SUM(2:2)+SUM(参数!A:A)")
        for stated in ("B:B", "F:G", "$F:$G", "2:2", "参数!A:A"):
            with self.subTest(stated=stated):
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_reference",
                        sheet="成绩",
                        addresses="A1",
                        expected_reference=stated,
                    )
                )
        for stated in ("B1:B100", "F:F", "3:3", "成绩!A:A"):
            with self.subTest(stated=stated):
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_formula_reference",
                        sheet="成绩",
                        addresses="A1",
                        expected_reference=stated,
                    )
                )

    def test_a_function_name_is_not_read_as_a_reference(self) -> None:
        self.assertFalse(
            self.check(
                self.book("LOG10(B2)"),
                "excel_cell_formula_reference",
                sheet="成绩",
                addresses="A1",
                expected_reference="LOG10",
            )
        )

    def test_a_reference_inside_a_text_literal_is_not_one(self) -> None:
        self.assertFalse(
            self.check(
                self.book('IF(B1&gt;0,"见 G2:H9","")'),
                "excel_cell_formula_reference",
                sheet="成绩",
                addresses="A1",
                expected_reference="G2:H9",
            )
        )


class FormulaAnchoringTests(ExcelFormulaFormattingCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook({"成绩": sheet(cells=row(1, cell("A1", formula=formula)))})

    def test_the_four_anchorings_are_told_apart(self) -> None:
        for written, anchoring in (
            ("$G$2", "absolute"),
            ("G2", "relative"),
            ("$G2", "mixed_column"),
            ("G$2", "mixed_row"),
        ):
            with self.subTest(written=written):
                doc = self.book(f"VLOOKUP(D1,{written},2,0)")
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference="G2",
                        expected_anchoring=anchoring,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference="G2",
                        expected_anchoring=(
                            "relative" if anchoring == "absolute" else "absolute"
                        ),
                    )
                )

    def test_a_whole_column_or_row_is_anchored_by_its_parts(self) -> None:
        for written, reference, anchoring in (
            ("$F:$G", "F:G", "absolute"),
            ("F:G", "$F:$G", "relative"),
            ("$2:$3", "2:3", "absolute"),
            ("2:3", "2:3", "relative"),
        ):
            with self.subTest(written=written):
                doc = self.book(f"VLOOKUP(D1,{written},2,0)")
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference=reference,
                        expected_anchoring=anchoring,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference=reference,
                        expected_anchoring=(
                            "relative" if anchoring == "absolute" else "absolute"
                        ),
                    )
                )
        doc = self.book("SUM($F:G)")
        for anchoring in ("absolute", "relative", "mixed_column", "mixed_row"):
            with self.subTest(anchoring=anchoring):
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference="F:G",
                        expected_anchoring=anchoring,
                    )
                )

    def test_a_range_anchored_two_ways_answers_none_of_them(self) -> None:
        doc = self.book("SUM($G$2:H9)")
        for anchoring in ("absolute", "relative", "mixed_column", "mixed_row"):
            with self.subTest(anchoring=anchoring):
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_formula_reference_anchoring",
                        sheet="成绩",
                        addresses="A1",
                        reference="G2:H9",
                        expected_anchoring=anchoring,
                    )
                )

    def test_an_anchoring_the_rule_cannot_read_fails_both_ways(self) -> None:
        doc = self.book("SUM($G$2:$H$9)")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_reference_anchoring",
                sheet="成绩",
                addresses="A1",
                reference="G2:H9",
                expected_anchoring="__not_an_anchoring__",
            )
        )


class FormulaDefinedNameTests(ExcelFormulaFormattingCase):
    def book(self, formula: str, *, defined: str = "单价") -> OpenXmlPackage:
        names = (
            f'<definedName name="{defined}">Sheet1!$B$1</definedName>' if defined else ""
        )
        return self.workbook(
            {"成绩": sheet(cells=row(1, cell("A1", formula=formula)))},
            defined_names=names,
        )

    def test_the_name_has_to_be_defined_as_well_as_used(self) -> None:
        self.assertTrue(
            self.check(
                self.book("C1*单价"),
                "excel_cell_formula_uses_defined_name",
                sheet="成绩",
                addresses="A1",
                expected_name="单价",
            )
        )
        self.assertFalse(
            self.check(
                self.book("C1*单价", defined=""),
                "excel_cell_formula_uses_defined_name",
                sheet="成绩",
                addresses="A1",
                expected_name="单价",
            )
        )

    def test_a_formula_that_does_not_use_it_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book("C1*B1"),
                "excel_cell_formula_uses_defined_name",
                sheet="成绩",
                addresses="A1",
                expected_name="单价",
            )
        )

    def test_a_name_in_call_position_is_a_function(self) -> None:
        self.assertFalse(
            self.check(
                self.book("TOTAL(C1)", defined="TOTAL"),
                "excel_cell_formula_uses_defined_name",
                sheet="成绩",
                addresses="A1",
                expected_name="TOTAL",
            )
        )

    def test_a_sheet_or_table_spelt_like_the_name_is_not_a_use_of_it(self) -> None:
        for formula in (
            "VLOOKUP(C1,Prices!$A$2:$B$20,2,FALSE)",
            "VLOOKUP(C1,'Prices'!$A$2:$B$20,2,FALSE)",
            "SUM(Prices:Other!B2)",
            "SUM(Sales[Prices])",
            "Prices[Rate]*2",
            '"Prices"&amp;C1',
        ):
            with self.subTest(formula=formula):
                self.assertFalse(
                    self.check(
                        self.book(formula, defined="Prices"),
                        "excel_cell_formula_uses_defined_name",
                        sheet="成绩",
                        addresses="A1",
                        expected_name="Prices",
                    )
                )
        for formula in ("VLOOKUP(C1,Prices,2,FALSE)", "VLOOKUP(C1, prices ,2,FALSE)"):
            with self.subTest(formula=formula):
                self.assertTrue(
                    self.check(
                        self.book(formula, defined="Prices"),
                        "excel_cell_formula_uses_defined_name",
                        sheet="成绩",
                        addresses="A1",
                        expected_name="Prices",
                    )
                )


class FormulaArgumentTests(ExcelFormulaFormattingCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook({"成绩": sheet(cells=row(1, cell("A1", formula=formula)))})

    def test_the_argument_is_counted_from_one(self) -> None:
        doc = self.book("VLOOKUP(D1,$G$2:$H$9,2,FALSE)")
        for index, expected in ((1, "D1"), (2, "$G$2:$H$9"), (3, "2"), (4, "false")):
            with self.subTest(index=index):
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_cell_formula_argument",
                        sheet="成绩",
                        addresses="A1",
                        function="VLOOKUP",
                        argument_index=index,
                        expected_texts=expected,
                    )
                )

    def test_a_reference_argument_is_compared_by_the_range_it_names(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    cells=row(1, cell("A1", formula="VLOOKUP(D1,$F$2:$G$10,2,FALSE)"))
                    + row(2, cell("A2", formula="VLOOKUP(D2,'Price List'!$A$2:$C$20,3,FALSE)"))
                )
            }
        )
        for address, stated in (
            ("A1", "F2:G10"),
            ("A1", "$F$2:$G$10"),
            ("A2", "'Price List'!A2:C20"),
            ("A2", "'price list'!$A$2:$C$20"),
        ):
            with self.subTest(stated=stated):
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses=address,
                        function="VLOOKUP", argument_index=2, expected_texts=stated,
                    )
                )
        for address, stated in (("A1", "F2:G11"), ("A1", "F2"), ("A2", "'Price List'!A2:C19")):
            with self.subTest(stated=stated):
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses=address,
                        function="VLOOKUP", argument_index=2, expected_texts=stated,
                    )
                )

    def test_a_logical_function_call_is_the_value_it_returns(self) -> None:
        # LibreOffice writes VLOOKUP's FALSE back as FALSE().
        for formula in ("VLOOKUP(D1,$G$2:$H$9,2,FALSE())", "VLOOKUP(D1,$G$2:$H$9,2, false ( ) )"):
            with self.subTest(formula=formula):
                doc = self.book(formula)
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses="A1",
                        function="VLOOKUP", argument_index=4, expected_texts="FALSE",
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses="A1",
                        function="VLOOKUP", argument_index=4, expected_texts="TRUE",
                    )
                )
        self.assertFalse(
            self.check(
                self.book("VLOOKUP(D1,$G$2:$H$9,2,NOT(TRUE()))"), "excel_cell_formula_argument",
                sheet="成绩", addresses="A1", function="VLOOKUP", argument_index=4,
                expected_texts="FALSE",
            )
        )

    def test_a_longer_number_is_not_the_argument_asked_for(self) -> None:
        doc = self.book("VLOOKUP(D1,$G$2:$T$9,13,FALSE)")
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_formula_argument",
                sheet="成绩",
                addresses="A1",
                function="VLOOKUP",
                argument_index=3,
                expected_texts="3",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_argument",
                sheet="成绩",
                addresses="A1",
                function="VLOOKUP",
                argument_index=3,
                expected_texts="13",
            )
        )

    def test_a_flag_argument_is_compared_as_the_value_the_function_reads(self) -> None:
        for formula, function, index, stated, answer in (
            ("VLOOKUP(D1,$G$2:$H$9,2,0)", "VLOOKUP", 4, "FALSE", True),
            ("VLOOKUP(D1,$G$2:$H$9,2,0)", "VLOOKUP", 4, "TRUE", False),
            ("VLOOKUP(D1,$G$2:$H$9,2,FALSE())", "VLOOKUP", 4, "0", True),
            ("VLOOKUP(D1,$G$2:$H$9,2,1)", "VLOOKUP", 4, "TRUE", True),
            ("HLOOKUP(D1,$G$2:$H$9,2,0)", "HLOOKUP", 4, "FALSE", True),
            ("MATCH(D1,$G$2:$G$9,FALSE)", "MATCH", 3, "0", True),
            ("MATCH(D1,$G$2:$G$9,0)", "MATCH", 3, "FALSE", True),
            ("MATCH(D1,$G$2:$G$9,-1)", "MATCH", 3, "TRUE", False),
            ("_xlfn.XLOOKUP(D1,$G$2:$G$9,$H$2:$H$9,,FALSE)", "XLOOKUP", 5, "0", True),
            ("RANK(B1,$B$1:$B$9,1)", "RANK", 3, "TRUE", True),
            ("RANK(B1,$B$1:$B$9,0)", "RANK", 3, "TRUE", False),
        ):
            with self.subTest(formula=formula, stated=stated):
                self.assertEqual(
                    self.check(
                        self.book(formula), "excel_cell_formula_argument", sheet="成绩", addresses="A1",
                        function=function, argument_index=index, expected_texts=stated,
                    ),
                    answer,
                )

    def test_a_flag_argument_left_out_is_the_default_the_function_applies(self) -> None:
        for formula, function, index, stated, answer in (
            ("_xlfn.XLOOKUP(&quot;b&quot;,A2:A4,B2:B4)", "XLOOKUP", 5, "0", True),
            ("_xlfn.XLOOKUP(&quot;b&quot;,A2:A4,B2:B4)", "XLOOKUP", 6, "1", True),
            ("_xlfn.XLOOKUP(&quot;b&quot;,A2:A4,B2:B4)", "XLOOKUP", 5, "2", False),
            ("_xlfn.RANK.EQ(B3,$B$2:$B$4)", "RANK.EQ", 3, "0", True),
            ("RANK(B3,$B$2:$B$4)", "RANK", 3, "1", False),
            ("VLOOKUP(D1,$G$2:$H$9,2)", "VLOOKUP", 4, "TRUE", True),
            ("VLOOKUP(D1,$G$2:$H$9,2)", "VLOOKUP", 4, "FALSE", False),
            ("MATCH(D1,$G$2:$G$9)", "MATCH", 3, "1", True),
            ("MATCH(D1,$G$2:$G$9)", "MATCH", 3, "0", False),
            ("SUM(A2:A9)", "SUM", 2, "0", False),
        ):
            with self.subTest(formula=formula, index=index, stated=stated):
                self.assertEqual(
                    self.check(
                        self.book(formula), "excel_cell_formula_argument", sheet="成绩", addresses="A1",
                        function=function, argument_index=index, expected_texts=stated,
                    ),
                    answer,
                )

    def test_a_task_accepting_two_spellings_states_both(self) -> None:
        # IF returns the argument it is given, and a cell shows 0 and FALSE differently.
        doc = self.book("IF(B1&gt;0,0,1)")
        for stated, answer in (("FALSE|0", True), ("FALSE", False)):
            with self.subTest(stated=stated):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses="A1",
                        function="IF", argument_index=2, expected_texts=stated,
                    ),
                    answer,
                )

    def test_a_literal_comma_does_not_split_the_arguments(self) -> None:
        doc = self.book('IF(B1&gt;0,"甲,乙","丙")')
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_formula_argument",
                sheet="成绩",
                addresses="A1",
                function="IF",
                argument_index=3,
                expected_texts='"丙"',
            )
        )

    def test_an_index_past_the_call_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book("SUM(A2:A9)"),
                "excel_cell_formula_argument",
                sheet="成绩",
                addresses="A1",
                function="SUM",
                argument_index=2,
                expected_texts="A2:A9",
            )
        )

    def test_an_index_that_is_not_a_whole_position_asserts_nothing(self) -> None:
        for index in (0, -1, 1.5):
            with self.subTest(index=index):
                self.assertFalse(
                    self.check(
                        self.book("SUM(A2:A9)"),
                        "excel_cell_formula_argument",
                        sheet="成绩",
                        addresses="A1",
                        function="SUM",
                        argument_index=index,
                        expected_texts="A2:A9",
                    )
                )


class FormulaFilledTests(ExcelFormulaFormattingCase):
    def book(self, *formulas: str) -> OpenXmlPackage:
        """A1 down, each cell holding the formula it was written with."""
        cells = "".join(
            row(index, cell(f"A{index}", formula=text))
            for index, text in enumerate(formulas, start=1)
        )
        return self.workbook({"成绩": sheet(cells=cells)})

    def test_the_relative_parts_move_and_the_anchored_parts_hold(self) -> None:
        doc = self.book(
            "VLOOKUP(D1,$G$2:$H$9,2,0)",
            "VLOOKUP(D2,$G$2:$H$9,2,0)",
            "VLOOKUP(D3,$G$2:$H$9,2,0)",
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A3"
            )
        )

    def test_an_unanchored_lookup_table_breaks_the_fill(self) -> None:
        doc = self.book("VLOOKUP(D1,G2:H9,2,0)", "VLOOKUP(D2,$G$2:$H$9,2,0)")
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A2"
            )
        )

    def test_a_cell_typed_by_hand_breaks_the_fill(self) -> None:
        doc = self.book("B1*2", "B2*2", "B9*2")
        self.assertTrue(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A2"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A3"
            )
        )

    def test_a_shared_formula_is_filled_by_construction(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    cells=row(1, shared_formula("A1", "0", formula="B1*2"))
                    + row(2, shared_formula("A2", "0"))
                    + row(3, shared_formula("A3", "0"))
                )
            }
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A3"
            )
        )

    def test_a_sibling_sharing_another_master_is_not_the_same_fill(self) -> None:
        doc = self.workbook(
            {
                "成绩": sheet(
                    cells=row(1, shared_formula("A1", "0", formula="B1*2"))
                    + row(2, shared_formula("A2", "7"))
                )
            }
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_filled", sheet="成绩", addresses="A1:A2"
            )
        )

    def test_a_range_of_one_cell_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book("B1*2"),
                "excel_cell_formula_filled",
                sheet="成绩",
                addresses="A1",
            )
        )


class NumberFormatPropertyCase(ExcelFormulaFormattingCase):
    """One worksheet whose cells each carry a format code of their own."""

    def book(self, *codes: str) -> OpenXmlPackage:
        cells = "".join(
            cell(f"{chr(ord('A') + index)}1", value="4", style=index)
            for index in range(len(codes))
        )
        return self.workbook(
            {"账": sheet(cells=row(1, cells))},
            style_part=styles(
                number_formats="".join(
                    # A format code's own quotation marks have to be escaped:
                    # formatCode is an XML attribute, and a raw " ends it.
                    f'<numFmt numFmtId="{200 + index}" '
                    f'formatCode="{code.replace(chr(34), "&quot;")}"/>'
                    for index, code in enumerate(codes)
                ),
                cell_xfs="".join(
                    f'<xf numFmtId="{200 + index}" applyNumberFormat="1"/>'
                    for index in range(len(codes))
                ),
            ),
        )


class NumberFormatDecimalsTests(NumberFormatPropertyCase):
    def test_two_codes_showing_two_decimals_answer_the_same(self) -> None:
        doc = self.book("0.00", "#,##0.00")
        self.assertTrue(
            self.check(
                doc, "excel_number_format_decimals", sheet="账",
                addresses="A1|B1", expected_decimals=2,
            )
        )

    def test_the_count_is_exact(self) -> None:
        doc = self.book("0.000")
        self.assertFalse(
            self.check(
                doc, "excel_number_format_decimals", sheet="账",
                addresses="A1", expected_decimals=2,
            )
        )

    def test_a_code_with_no_decimal_point_shows_none(self) -> None:
        self.assertTrue(
            self.check(
                self.book("#,##0"), "excel_number_format_decimals", sheet="账",
                addresses="A1", expected_decimals=0,
            )
        )

    def test_an_exponent_is_not_counted_as_decimals(self) -> None:
        self.assertTrue(
            self.check(
                self.book("0.00E+00"), "excel_number_format_decimals", sheet="账",
                addresses="A1", expected_decimals=2,
            )
        )

    def test_a_quoted_dot_is_a_literal_and_not_a_decimal_point(self) -> None:
        self.assertTrue(
            self.check(
                self.book('0"."00'), "excel_number_format_decimals", sheet="账",
                addresses="A1", expected_decimals=0,
            )
        )


class NumberFormatThousandsTests(NumberFormatPropertyCase):
    def test_a_comma_between_placeholders_separates_thousands(self) -> None:
        doc = self.book("#,##0.00")
        self.assertTrue(
            self.check(
                doc, "excel_number_format_thousands", sheet="账",
                addresses="A1", expected_present=True,
            )
        )

    def test_a_trailing_comma_scales_instead_of_separating(self) -> None:
        doc = self.book("0.0,")
        self.assertFalse(
            self.check(
                doc, "excel_number_format_thousands", sheet="账",
                addresses="A1", expected_present=True,
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_number_format_thousands", sheet="账",
                addresses="A1", expected_present=False,
            )
        )

    def test_a_comma_inside_a_literal_is_not_a_separator(self) -> None:
        self.assertFalse(
            self.check(
                self.book('0"1,000"'), "excel_number_format_thousands", sheet="账",
                addresses="A1", expected_present=True,
            )
        )


class NumberFormatIntegerDigitsTests(NumberFormatPropertyCase):
    def test_only_the_forced_placeholder_pads(self) -> None:
        self.assertTrue(
            self.check(
                self.book("0000"), "excel_number_format_integer_digits", sheet="账",
                addresses="A1", expected_digits=4,
            )
        )
        self.assertTrue(
            self.check(
                self.book("####"), "excel_number_format_integer_digits", sheet="账",
                addresses="A1", expected_digits=0,
            )
        )

    def test_the_decimals_are_not_counted(self) -> None:
        self.assertTrue(
            self.check(
                self.book("00.000"), "excel_number_format_integer_digits", sheet="账",
                addresses="A1", expected_digits=2,
            )
        )


class NumberFormatKindTests(NumberFormatPropertyCase):
    def test_each_family_is_told_apart(self) -> None:
        for code, kind in (
            ("General", "general"),
            ("#,##0.00", "number"),
            ("0.00%", "percent"),
            ("¥#,##0.00", "currency"),
            ("[$€-407]#,##0.00", "currency"),
            ('yyyy"年"m"月"d"日"', "date"),
            ("mm-dd-yy", "date"),
            ("h:mm:ss", "time"),
            ("# ?/?", "fraction"),
            ("0.00E+00", "scientific"),
            ("@", "text"),
        ):
            with self.subTest(code=code):
                self.assertTrue(
                    self.check(
                        self.book(code), "excel_number_format_kind", sheet="账",
                        addresses="A1", expected_kind=kind,
                    )
                )

    def test_a_twelve_hour_or_elapsed_time_is_a_time(self) -> None:
        for code in (
            "h:mm AM/PM",
            "[$-804]hh:mm\\ AM/PM",
            "h:mm:ss a/p",
            '上午/下午h"时"mm"分"',
            "[h]:mm",
            "[$-804][hh]:mm",
            "[mm]:ss",
        ):
            with self.subTest(code=code):
                doc = self.book(code)
                self.assertTrue(
                    self.check(doc, "excel_number_format_kind", sheet="账", addresses="A1", expected_kind="time")
                )
                self.assertFalse(
                    self.check(doc, "excel_number_format_kind", sheet="账", addresses="A1", expected_kind="date")
                )

    def test_a_date_with_a_time_of_day_is_a_date(self) -> None:
        self.assertTrue(
            self.check(
                self.book("yyyy/m/d h:mm AM/PM"), "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="date",
            )
        )

    def test_a_literal_suffix_does_not_change_the_family(self) -> None:
        self.assertTrue(
            self.check(
                self.book('0.00"万元"'), "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="number",
            )
        )

    def test_a_percent_is_not_answered_as_a_plain_number(self) -> None:
        self.assertFalse(
            self.check(
                self.book("0.00%"), "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="number",
            )
        )

    def test_a_family_the_rule_cannot_read_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book("0.00"), "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="__not_a_family__",
            )
        )


class NumberFormatLiteralTests(NumberFormatPropertyCase):
    def test_a_quoted_suffix_is_read_as_its_text(self) -> None:
        self.assertTrue(
            self.check(
                self.book('0.00"万元"'), "excel_number_format_literal", sheet="账",
                addresses="A1", expected_texts="万元",
            )
        )

    def test_an_escaped_suffix_reads_the_same_way(self) -> None:
        self.assertTrue(
            self.check(
                self.book("0.00\\万\\元"), "excel_number_format_literal", sheet="账",
                addresses="A1", expected_texts="万元",
            )
        )

    def test_a_code_printing_nothing_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book("0.00"), "excel_number_format_literal", sheet="账",
                addresses="A1", expected_texts="万元",
            )
        )

    def test_text_printing_unquoted_is_literal_text(self) -> None:
        # LibreOffice saves 0.00元 as 0.00\元; a currency part prints the symbol it names.
        for code, text in (
            ("0.00元", "元"),
            ("0.00\\元", "元"),
            ("[$USD] #,##0.00", "USD"),
            ("#,##0.00 [$€-407]", "€"),
            ("yyyy年m月d日", "年月日"),
        ):
            with self.subTest(code=code):
                self.assertTrue(
                    self.check(
                        self.book(code), "excel_number_format_literal", sheet="账",
                        addresses="A1", expected_texts=text,
                    )
                )

    def test_codes_are_not_literal_text(self) -> None:
        # LibreOffice reads a bare ASCII unit as no format at all, so only a quoted one prints.
        for code, text in (
            ("#,##0 kg", "kg"),
            ("[$-804]0.00", "804"),
            ("[Red]0.00", "Red"),
            ("h:mm AM/PM", "AM"),
            ("上午/下午h:mm", "上午"),
        ):
            with self.subTest(code=code):
                self.assertFalse(
                    self.check(
                        self.book(code), "excel_number_format_literal", sheet="账",
                        addresses="A1", expected_texts=text,
                    )
                )


class NumberFormatColorTests(NumberFormatPropertyCase):
    def test_the_negative_section_carries_the_colour(self) -> None:
        doc = self.book("#,##0.00;[红色]-#,##0.00")
        self.assertTrue(
            self.check(
                doc, "excel_number_format_color", sheet="账",
                addresses="A1", section="negative", expected_color="red",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_number_format_color", sheet="账",
                addresses="A1", section="positive", expected_color="red",
            )
        )

    def test_both_spellings_of_a_colour_read_the_same(self) -> None:
        for code in ("#,##0;[Red](#,##0)", "#,##0;[红色](#,##0)"):
            with self.subTest(code=code):
                self.assertTrue(
                    self.check(
                        self.book(code), "excel_number_format_color", sheet="账",
                        addresses="A1", section="negative", expected_color="red",
                    )
                )

    def test_a_palette_index_is_left_unanswered(self) -> None:
        self.assertFalse(
            self.check(
                self.book("#,##0;[Color 3](#,##0)"), "excel_number_format_color",
                sheet="账", addresses="A1", section="negative", expected_color="red",
            )
        )

    def test_a_colour_the_rule_cannot_read_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book("#,##0;[Red](#,##0)"), "excel_number_format_color",
                sheet="账", addresses="A1", section="negative",
                expected_color="__not_a_colour__",
            )
        )


class NumberFormatCurrencyTests(NumberFormatPropertyCase):
    def test_both_spellings_of_a_symbol_read_the_same(self) -> None:
        for code in ("¥#,##0.00", "[$¥-804]#,##0.00"):
            with self.subTest(code=code):
                self.assertTrue(
                    self.check(
                        self.book(code), "excel_number_format_currency", sheet="账",
                        addresses="A1", expected_symbols="¥",
                    )
                )

    def test_the_full_width_yuan_sign_is_the_same_symbol(self) -> None:
        for code in ('"￥"#,##0.00', "￥#,##0.00", "[$￥-804]#,##0.00", "¥#,##0.00"):
            doc = self.book(code)
            for asked in ("¥", "￥"):
                with self.subTest(code=code, asked=asked):
                    self.assertTrue(
                        self.check(
                            doc, "excel_number_format_currency", sheet="账",
                            addresses="A1", expected_symbols=asked,
                        )
                    )
            self.assertTrue(
                self.check(doc, "excel_number_format_kind", sheet="账", addresses="A1", expected_kind="currency")
            )

    def test_a_plain_number_carries_no_symbol(self) -> None:
        self.assertFalse(
            self.check(
                self.book("#,##0.00"), "excel_number_format_currency", sheet="账",
                addresses="A1", expected_symbols="¥",
            )
        )

    def test_the_currency_and_accounting_buttons_write_a_quoted_symbol(self) -> None:
        """Excel's Currency and Accounting formats and openpyxl's currency
        constants quote the symbol; a hand-typed code may escape it."""
        for code, symbol in (
            ('"$"#,##0.00', "$"),
            ('"$"#,##0.00_-', "$"),
            ('_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', "$"),
            ("\\$#,##0.00", "$"),
            ('"€"#,##0.00', "€"),
        ):
            with self.subTest(code=code):
                doc = self.book(code)
                self.assertTrue(
                    self.check(
                        doc, "excel_number_format_currency", sheet="账",
                        addresses="A1", expected_symbols=symbol,
                    )
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_number_format_kind", sheet="账",
                        addresses="A1", expected_kind="currency",
                    )
                )

    def test_a_task_accepting_two_symbols_states_both(self) -> None:
        self.assertTrue(
            self.check(
                self.book("[$$-409]#,##0.00"), "excel_number_format_currency",
                sheet="账", addresses="A1", expected_symbols="¥|$",
            )
        )

    def test_a_built_in_currency_id_reads_as_its_code(self) -> None:
        """Excel and openpyxl may state the Currency and Accounting formats
        by built-in id alone, with no numFmts entry spelling the code."""
        for format_id in (5, 6, 7, 8, 42, 44):
            with self.subTest(format_id=format_id):
                doc = self.workbook(
                    {"账": sheet(cells=row(1, cell("A1", value="4", style=0)))},
                    style_part=styles(cell_xfs=f'<xf numFmtId="{format_id}"/>'),
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_number_format_currency", sheet="账",
                        addresses="A1", expected_symbols="$",
                    )
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_number_format_kind", sheet="账",
                        addresses="A1", expected_kind="currency",
                    )
                )
        for format_id in (41, 43):
            with self.subTest(format_id=format_id):
                doc = self.workbook(
                    {"账": sheet(cells=row(1, cell("A1", value="4", style=0)))},
                    style_part=styles(cell_xfs=f'<xf numFmtId="{format_id}"/>'),
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_number_format_currency", sheet="账",
                        addresses="A1", expected_symbols="$",
                    )
                )

    def test_every_unicode_currency_sign_is_a_currency_symbol(self) -> None:
        # LibreOffice saves a bare sign escaped, \₺#,##0.00.
        for code, symbol in (("₺#,##0.00", "₺"), ("\\₹#,##0.00", "₹"), ('#,##0"₫"', "₫"), ("＄#,##0", "$")):
            with self.subTest(code=code):
                doc = self.book(code)
                self.assertTrue(
                    self.check(doc, "excel_number_format_currency", sheet="账", addresses="A1", expected_symbols=symbol)
                )
                self.assertTrue(
                    self.check(doc, "excel_number_format_kind", sheet="账", addresses="A1", expected_kind="currency")
                )


class NumberFormatSectionCountTests(NumberFormatPropertyCase):
    def test_the_sections_are_counted_at_the_top_level(self) -> None:
        self.assertTrue(
            self.check(
                self.book('0.00;-0.00;"-";@'), "excel_number_format_section_count",
                sheet="账", addresses="A1", expected_sections=4,
            )
        )

    def test_a_separator_inside_a_literal_does_not_split(self) -> None:
        self.assertTrue(
            self.check(
                self.book('0.00"a;b"'), "excel_number_format_section_count",
                sheet="账", addresses="A1", expected_sections=1,
            )
        )

    def test_at_least_accepts_a_longer_code(self) -> None:
        doc = self.book('0.00;-0.00;"-"')
        self.assertTrue(
            self.check(
                doc, "excel_number_format_section_count", sheet="账",
                addresses="A1", expected_sections=3, match="at_least",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_number_format_section_count", sheet="账",
                addresses="A1", expected_sections=4, match="at_least",
            )
        )


class NumberFormatSectionSelectionTests(NumberFormatPropertyCase):
    def test_one_section_formats_every_value(self) -> None:
        doc = self.book("0.00")
        for section in ("positive", "negative", "zero"):
            with self.subTest(section=section):
                self.assertTrue(
                    self.check(
                        doc, "excel_number_format_decimals", sheet="账",
                        addresses="A1", section=section, expected_decimals=2,
                    )
                )

    def test_a_section_the_code_never_wrote_answers_nothing(self) -> None:
        doc = self.book("0.00;-0.000")
        self.assertTrue(
            self.check(
                doc, "excel_number_format_decimals", sheet="账",
                addresses="A1", section="negative", expected_decimals=3,
            )
        )
        for decimals in (0, 2, 3):
            with self.subTest(decimals=decimals):
                self.assertFalse(
                    self.check(
                        doc, "excel_number_format_decimals", sheet="账",
                        addresses="A1", section="zero", expected_decimals=decimals,
                    )
                )

    def test_a_section_the_rule_cannot_read_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book("0.00"), "excel_number_format_decimals", sheet="账",
                addresses="A1", section="__not_a_section__", expected_decimals=2,
            )
        )

    def test_a_cell_stating_no_style_still_has_the_general_format(self) -> None:
        doc = self.workbook({"账": sheet(cells=row(1, cell("A1", value="4")))})
        self.assertTrue(
            self.check(
                doc, "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="general",
            )
        )

    def test_with_no_sheet_named_one_worksheet_answering_is_enough(self) -> None:
        doc = self.workbook(
            {
                "数据": sheet(cells=row(2, cell("B2", value="1"))),
                "报表": sheet(cells=row(2, cell("B2", value="3.14159", style=1))),
            },
            style_part=styles(
                number_formats='<numFmt numFmtId="200" formatCode="0.00;-0.00"/>',
                cell_xfs='<xf/><xf numFmtId="200" applyNumberFormat="1"/>',
            ),
        )
        for name, params in (
            ("excel_number_format_decimals", {"expected_decimals": 2}),
            ("excel_number_format_kind", {"expected_kind": "number"}),
            ("excel_number_format_section_count", {"expected_sections": 2}),
        ):
            with self.subTest(rule=name):
                self.assertTrue(self.check(doc, name, addresses="B2", **params))
        self.assertTrue(self.check(doc, "excel_number_format_kind", addresses="B2", expected_kind="general"))
        self.assertFalse(
            self.check(doc, "excel_number_format_decimals", sheet="数据", addresses="B2", expected_decimals=2)
        )

    def test_an_empty_cell_takes_its_column_format(self) -> None:
        doc = self.workbook(
            {"账": '<cols><col min="2" max="2" style="1"/></cols>' + sheet(cells=row(1, cell("A1", value="4")))},
            style_part=styles(
                number_formats='<numFmt numFmtId="200" formatCode="0.000"/>',
                cell_xfs='<xf/><xf numFmtId="200" applyNumberFormat="1"/>',
            ),
        )
        self.assertTrue(
            self.check(doc, "excel_number_format_decimals", sheet="账", addresses="B7", expected_decimals=3)
        )
        self.assertTrue(
            self.check(doc, "excel_cell_number_format", sheet="账", addresses="B7", expected_formats="0.000")
        )

    def test_a_cell_whose_style_is_not_there_answers_nothing(self) -> None:
        doc = self.workbook({"账": sheet(cells=row(1, cell("A1", value="4", style=9)))})
        self.assertFalse(
            self.check(
                doc, "excel_number_format_kind", sheet="账",
                addresses="A1", expected_kind="general",
            )
        )


class PaintedColorTests(ExcelFormulaFormattingCase):
    """A colour is compared as the swatch Excel paints for it."""

    def filled(self, fill: str, *, theme: str = THEME, font: str = "<font/>") -> OpenXmlPackage:
        return self.workbook(
            {"表": sheet(cells=row(4, cell("A4", value="1", style=0)))},
            style_part=styles(fonts=font, fills=f"<fill>{fill}</fill>", cell_xfs='<xf fontId="0" fillId="0"/>'),
            theme=theme,
        )

    def fill_is(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(
            doc, "excel_cell_fill_color", sheet="表", addresses="A4", expected_colors=expected
        )

    def test_palette_tints_of_the_light_and_dark_theme_colours(self) -> None:
        for theme_index, tint, swatch, dark in (
            ("0", "-0.14999847407452621", "D9D9D9", "000000"),
            ("3", "0.79998168889431442", "D6DCE4", "E7E6E6"),
        ):
            with self.subTest(theme=theme_index):
                doc = self.filled(
                    '<patternFill patternType="solid">'
                    f'<fgColor theme="{theme_index}" tint="{tint}"/><bgColor indexed="64"/>'
                    "</patternFill>",
                    theme=OFFICE_2013_THEME,
                )
                self.assertTrue(self.fill_is(doc, swatch))
                self.assertFalse(self.fill_is(doc, dark))

    def test_a_darker_accent_matches_the_swatch_excel_shows(self) -> None:
        doc = self.filled(
            '<patternFill patternType="solid">'
            '<fgColor theme="4" tint="-0.249977111117893"/></patternFill>',
            theme=OFFICE_2013_THEME,
        )
        self.assertTrue(self.fill_is(doc, "#2F75B5"))
        self.assertFalse(self.fill_is(doc, "#5B9BD5"))

    def test_the_default_text_colour_is_the_dark_theme_colour(self) -> None:
        doc = self.filled(
            '<patternFill patternType="none"/>', font='<font><color theme="1"/></font>'
        )
        for expected, answer in (("000000", True), ("FFFFFF", False)):
            with self.subTest(expected=expected):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_font_color", sheet="表", addresses="A4",
                        expected_colors=expected,
                    ),
                    answer,
                )

    def test_an_indexed_colour_resolves_through_the_legacy_palette(self) -> None:
        doc = self.filled(
            '<patternFill patternType="none"/>', font='<font><color indexed="10"/></font>'
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_font_color", sheet="表", addresses="A4",
                expected_colors="#FF0000",
            )
        )


class FillPatternEffectTests(ExcelFormulaFormattingCase):
    """A fill colour counts only where the fill's pattern paints it."""

    def openpyxl_book(self) -> OpenXmlPackage:
        import openpyxl
        from openpyxl.styles import PatternFill

        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Tracker"
        for address in ("A4", "B4", "C4"):
            worksheet[address] = "hdr"
        worksheet["A4"].fill = PatternFill(fgColor="2F75B5")
        worksheet["B4"].fill = PatternFill(fill_type="solid", bgColor="2F75B5")
        worksheet["C4"].fill = PatternFill(fill_type="solid", fgColor="2F75B5")
        path = self.root / "fills.xlsx"
        workbook.save(path)
        return OpenXmlPackage(path)

    def test_a_fill_with_no_pattern_paints_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.openpyxl_book(), "excel_cell_fill_color", sheet="Tracker",
                addresses="A4", expected_colors="#2F75B5",
            )
        )

    def test_a_solid_fill_paints_its_foreground_not_its_background(self) -> None:
        doc = self.openpyxl_book()
        self.assertFalse(
            self.check(
                doc, "excel_cell_fill_color", sheet="Tracker", addresses="B4",
                expected_colors="#2F75B5",
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_cell_fill_color", sheet="Tracker", addresses="C4",
                expected_colors="#2F75B5",
            )
        )

    def test_a_gradient_fill_paints_one_colour_only_when_its_stops_agree(self) -> None:
        def stops(*colors: str) -> str:
            return "".join(
                f'<stop position="{index}"><color rgb="FF{value}"/></stop>' for index, value in enumerate(colors)
            )

        doc = self.workbook(
            {"表": sheet(cells=row(4, cell("C4", value="1", style=0) + cell("D4", value="1", style=1)))},
            style_part=styles(
                fills=f'<fill><gradientFill degree="90">{stops("FF0000", "FF0000")}</gradientFill></fill>'
                f'<fill><gradientFill degree="90">{stops("FF0000", "0000FF")}</gradientFill></fill>',
                cell_xfs='<xf fillId="0"/><xf fillId="1"/>',
            ),
        )
        for address, stated, comparison, answer in (
            ("C4", "FF0000", "equals", True),
            ("C4", "none", "equals", False),
            ("C4", "FF0000", "not_equals", False),
            ("C4", "none", "not_equals", True),
            # A blend of red and blue is filled, in neither colour, and not in green.
            ("D4", "FF0000", "equals", False),
            ("D4", "0000FF", "equals", False),
            ("D4", "none", "equals", False),
            ("D4", "FF0000", "not_equals", False),
            ("D4", "00FF00", "not_equals", True),
        ):
            with self.subTest(address=address, color=stated, comparison=comparison):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_fill_color", sheet="表", addresses=address,
                        expected_colors=stated, color_comparison=comparison,
                    ),
                    answer,
                )

    def test_a_border_side_with_no_line_style_is_not_drawn(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(4, cell("C4", value="1", style=0) + cell("D4", value="1", style=1)))},
            style_part=styles(
                borders='<border><bottom><color rgb="FF2F75B5"/></bottom></border>'
                '<border><bottom style="thin"><color rgb="FF2F75B5"/></bottom></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        for address, answer in (("C4", False), ("D4", True)):
            with self.subTest(address=address):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_border_color", sheet="表", addresses=address,
                        border_side="bottom", expected_colors="#2F75B5",
                    ),
                    answer,
                )


class RichTextRunTests(ExcelFormulaFormattingCase):
    """Runs are read wherever the cell's string keeps them, as Office reads them."""

    def test_openpyxl_rich_text_is_an_inline_string(self) -> None:
        import openpyxl
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont

        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Release Dashboard"
        worksheet["B2"] = CellRichText(
            ["Status: ", TextBlock(InlineFont(b=True, color="2F75B5"), "On track")]
        )
        path = self.root / "rich.xlsx"
        workbook.save(path)
        doc = OpenXmlPackage(path)
        for prop, value in (("color", "#2F75B5"), ("bold", ""), ("bold", "1")):
            with self.subTest(property=prop, expected_value=value):
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_rich_text_format", sheet="Release Dashboard",
                        addresses="B2", property=prop, expected_value=value,
                    )
                )

    def excel_book(self) -> OpenXmlPackage:
        return self.workbook(
            {"说明": sheet(cells=row(8, '<c r="B8" t="s"><v>0</v></c>'))},
            shared_strings='<si><r><t xml:space="preserve">Status: </t></r>'
            '<r><rPr><b/><sz val="11"/><color theme="4" tint="-0.249977111117893"/>'
            '<rFont val="Calibri"/><u val="none"/></rPr><t>On track</t></r>'
            '<r><rPr><i val="0"/></rPr><t> today</t></r></si>',
            theme=OFFICE_2013_THEME,
        )

    def test_a_bare_toggle_is_on(self) -> None:
        doc = self.excel_book()
        for value, answer in (("1", True), ("true", True), ("0", False)):
            with self.subTest(expected_value=value):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_rich_text_format", sheet="说明", addresses="B8",
                        property="bold", expected_value=value,
                    ),
                    answer,
                )

    def test_a_toggle_stated_off_is_not_formatting_of_its_own(self) -> None:
        doc = self.excel_book()
        for prop in ("italic", "underline"):
            with self.subTest(property=prop):
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_rich_text_format", sheet="说明", addresses="B8",
                        property=prop,
                    )
                )

    def test_a_run_colour_resolves_through_the_theme_and_tint(self) -> None:
        self.assertTrue(
            self.check(
                self.excel_book(), "excel_cell_rich_text_format", sheet="说明",
                addresses="B8", property="color", expected_value="#2F75B5",
            )
        )

    def test_a_size_is_compared_as_a_number(self) -> None:
        doc = self.excel_book()
        for value, answer in (("11", True), ("11.0", True), ("1", False)):
            with self.subTest(expected_value=value):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_rich_text_format", sheet="说明", addresses="B8",
                        property="size", expected_value=value,
                    ),
                    answer,
                )

    def test_a_font_colour_has_to_hold_for_every_run(self) -> None:
        doc = self.workbook(
            {"说明": sheet(cells=row(1, '<c r="A1" s="0" t="s"><v>0</v></c>'))},
            style_part=styles(
                fonts='<font><color rgb="FFFF0000"/><sz val="11"/></font>',
                cell_xfs='<xf fontId="0"/>',
            ),
            shared_strings='<si><r><t>红字</t></r>'
            '<r><rPr><color rgb="FF000000"/></rPr><t>黑字</t></r></si>',
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_font_color", sheet="说明", addresses="A1",
                expected_colors="FF0000",
            )
        )


class ConditionalFormatEncodingTests(ExcelFormulaFormattingCase):
    def test_openpyxl_differential_background_is_a_solid_fill(self) -> None:
        import openpyxl
        from openpyxl.formatting.rule import IconSetRule, Rule
        from openpyxl.styles import PatternFill
        from openpyxl.styles.differential import DifferentialStyle

        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Stream Health"
        for index in range(6, 12):
            worksheet[f"D{index}"] = index * 300
            worksheet[f"F{index}"] = index
        worksheet.conditional_formatting.add(
            "D6:D11",
            Rule(
                type="cellIs",
                operator="greaterThan",
                formula=["1000"],
                dxf=DifferentialStyle(fill=PatternFill(bgColor="FFC7CE")),
            ),
        )
        worksheet.conditional_formatting.add(
            "F6:F11", IconSetRule("3TrafficLights1", "percent", [0, 33, 67])
        )
        path = self.root / "cf.xlsx"
        workbook.save(path)
        doc = OpenXmlPackage(path)
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_icon_set", sheet="Stream Health",
                applies_to="F6:F11", expected_icon_set="3TrafficLights1",
            )
        )

    def test_a_fill_stating_the_none_pattern_paints_no_colour(self) -> None:
        doc = self.workbook(
            {"成绩": sheet(conditional("F3:F32", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",))))},
            style_part=styles(dxfs=dxf(fill=pattern_fill("none", background='rgb="FFFFC7CE"'))),
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_fill_color", sheet="成绩",
                expected_colors="FFC7CE",
            )
        )

    def test_an_omitted_icon_set_is_the_default_traffic_lights(self) -> None:
        doc = self.workbook(
            {
                "排名": sheet(
                    conditional(
                        "F6:F11",
                        cf_rule(
                            "iconSet",
                            body='<iconSet><cfvo type="percent" val="0"/>'
                            '<cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>',
                        ),
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_icon_set", sheet="排名",
                applies_to="F6:F11", expected_icon_set="3TrafficLights1",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_icon_set", sheet="排名",
                applies_to="F6:F11", expected_icon_set="3Arrows",
            )
        )

    def test_an_underline_of_none_is_no_underline(self) -> None:
        doc = self.workbook(
            {"成绩": sheet(conditional("G5:G24", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("0",))))},
            style_part=styles(dxfs=dxf(font='<u val="none"/>')),
        )
        for expected, answer in ((True, False), (False, True)):
            with self.subTest(expected_present=expected):
                self.assertEqual(
                    self.check(
                        doc, "excel_conditional_format_font_style", sheet="成绩",
                        font_style="underline", expected_present=expected,
                    ),
                    answer,
                )

    def test_a_format_on_part_of_the_range_does_not_paint_it(self) -> None:
        doc = self.workbook(
            {"成绩": sheet(conditional("F3", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",)))
                           + conditional("H3:H10 J3:J10", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",))))},
        )
        for asked, answer in (
            ("F3:F32", False),
            ("F3", True),
            ("H5:H6", True),
            ("H3:J10", False),
            ("H", True),
            ("F", True),
            ("G", False),
        ):
            with self.subTest(applies_to=asked):
                self.assertEqual(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        applies_to=asked,
                    ),
                    answer,
                )

    def test_a_condition_formula_is_compared_whole(self) -> None:
        doc = self.workbook(
            {"成绩": sheet(conditional("D6:E11", cf_rule("expression", dxf_id=0, formulas=("$D6>1000",))))},
        )
        for asked, answer in (("1000", False), ("$D6>1000", True), ("=$D6>1000", True), ("D6>1000", False)):
            with self.subTest(formulas=asked):
                self.assertEqual(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        formulas=asked,
                    ),
                    answer,
                )

    def test_an_anchor_that_changes_no_cell_read_is_the_same_condition(self) -> None:
        """Over one column a column anchor reads the same cells; over two it does not."""
        for cells, stated, asked, answer in (
            ("H6:H17", "$G6&gt;0.05", "G6>0.05", True),
            ("H6:H17", "G6&gt;0.05", "$G6>0.05", True),
            ("H6:H17", "$G$6&gt;0.05", "G6>0.05", False),
            ("H6:H17", "$G6&gt;0.05", "G6>0.5", False),
            ("H6:I17", "$G6&gt;0.05", "G6>0.05", False),
            ("H6:J6", "G$6&gt;0.05", "G6>0.05", True),
            ("H6:J7", "G$6&gt;0.05", "G6>0.05", False),
            ("H6:H17", '$G6=&quot;$A&quot;', 'G6="$A"', True),
            ("H6:H17", '$G6=&quot;$A&quot;', 'G6="A"', False),
        ):
            with self.subTest(cells=cells, stated=stated, asked=asked):
                doc = self.workbook(
                    {"成绩": sheet(conditional(cells, cf_rule("expression", dxf_id=0, formulas=(stated,))))},
                )
                self.assertEqual(
                    self.check(doc, "excel_conditional_format_present", sheet="成绩", formulas=asked),
                    answer,
                )

    def test_a_text_condition_is_named_by_the_text_it_compares_with(self) -> None:
        """A cell-value rule states text as a literal, a text rule in @text and its formula."""
        literal = self.workbook(
            {"成绩": sheet(conditional("F6:F17", cf_rule(
                "cellIs", dxf_id=0, operator="equal", formulas=("&quot;At Risk&quot;",),
            )))},
        )
        for asked, answer in (
            ("At Risk", True), ('"At Risk"', True), ("at risk", True), ("Risk", False), ("At", False),
        ):
            with self.subTest(asked=asked):
                self.assertEqual(
                    self.check(literal, "excel_conditional_format_present", sheet="成绩", formulas=asked),
                    answer,
                )
        named = self.workbook(
            {"成绩": sheet(conditional("F6:F17", cf_rule(
                "cellIs", dxf_id=0, operator="equal", formulas=("AtRisk",),
            )))},
        )
        self.assertFalse(
            self.check(named, "excel_conditional_format_present", sheet="成绩", formulas='"AtRisk"')
        )
        search = "NOT(ISERROR(SEARCH(&quot;Review&quot;,I6)))"
        for kind, stated, formulas, answer in (
            ("containsText", "Review", (search,), True),
            ("containsText", "Review", ("NOT(ISERROR(SEARCH(&quot;Other&quot;,I6)))",), False),
            ("containsText", "Review", (), False),
            ("beginsWith", "Review", ("LEFT(I6,LEN(&quot;Review&quot;))=&quot;Review&quot;",), True),
            # An expression evaluating the containsText test keeps the cells that rule keeps.
            ("expression", "", (search,), True),
            # FIND heeds case, which a text rule does not.
            ("expression", "", ("NOT(ISERROR(FIND(&quot;Review&quot;,I6)))",), False),
        ):
            with self.subTest(kind=kind, formulas=formulas):
                doc = self.workbook(
                    {"成绩": sheet(conditional("I6:I17", cf_rule(
                        kind, dxf_id=0, operator=kind if kind != "expression" else "",
                        formulas=formulas, text=stated,
                    )))},
                )
                self.assertEqual(
                    self.check(doc, "excel_conditional_format_present", sheet="成绩", formulas="Review"),
                    answer,
                )
                self.assertEqual(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩",
                        formulas='NOT(ISERROR(SEARCH("Review",I6)))',
                    ),
                    kind != "beginsWith" and formulas == (search,),
                )


class TextConditionFormulaTests(ExcelFormulaFormattingCase):
    """A text condition is the text its formula tests, and nothing when the formula tests no text."""

    def present(self, kind: str, formulas: tuple[str, ...], **attributes: str) -> bool:
        doc = self.workbook(
            {"成绩": sheet(conditional("H8:H19", cf_rule(
                kind, dxf_id=0, operator=kind, formulas=formulas, **attributes,
            )))},
        )
        return self.check(doc, "excel_conditional_format_present", sheet="成绩", formulas="High")

    def test_each_kind_is_tested_the_way_excel_writes_it(self) -> None:
        for kind, formula in (
            ("containsText", "NOT(ISERROR(SEARCH(&quot;High&quot;,H8)))"),
            ("containsText", "ISNUMBER(SEARCH(&quot;high&quot;, $H8))"),
            ("notContainsText", "ISERROR(SEARCH(&quot;High&quot;,H8))"),
            ("beginsWith", "LEFT(H8,LEN(&quot;High&quot;))=&quot;High&quot;"),
            ("beginsWith", "LEFT(H8,4)=&quot;High&quot;"),
            ("endsWith", "RIGHT(H8,LEN(&quot;High&quot;))=&quot;High&quot;"),
        ):
            with self.subTest(kind=kind, formula=formula):
                self.assertTrue(self.present(kind, (formula,), text="High"))

    def test_a_bare_word_formula_tests_nothing(self) -> None:
        # A bare word is an undefined name to Excel; LibreOffice saves it as SEARCH("",H8).
        self.assertFalse(self.present("containsText", ("High",)))
        self.assertFalse(self.present("containsText", ("High",), text="High"))
        self.assertFalse(
            self.present("containsText", ("NOT(ISERROR(SEARCH(&quot;&quot;,H8)))",), text="")
        )

    def test_the_formula_has_to_test_the_first_painted_cell(self) -> None:
        self.assertFalse(
            self.present("containsText", ("NOT(ISERROR(SEARCH(&quot;High&quot;,H9)))",), text="High")
        )
        self.assertFalse(
            self.present("containsText", ("NOT(ISERROR(FIND(&quot;High&quot;,H8)))",), text="High")
        )

    def test_a_text_with_no_formula_is_not_evaluated(self) -> None:
        self.assertFalse(self.present("containsText", (), text="High"))


class DataBarPairTests(DataBarCase):
    def test_an_excel_solid_bar_does_not_fade(self) -> None:
        doc = self.solid_bar_book()
        self.assertFalse(
            self.check(
                doc, "excel_data_bar_gradient", sheet="记录", applies_to="G5:G16",
                expected_gradient=True,
            )
        )

    def test_a_gradient_on_the_2006_bar_is_not_read(self) -> None:
        doc = self.book(gradient="0")
        self.assertTrue(
            self.check(doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=True)
        )
        self.assertFalse(
            self.check(doc, "excel_data_bar_gradient", sheet="记录", expected_gradient=False)
        )

    def test_the_extension_twin_does_not_answer_for_a_hidden_number(self) -> None:
        doc = self.solid_bar_book(base='showValue="0"', extension='gradient="1"')
        self.assertFalse(
            self.check(doc, "excel_data_bar_shows_value", sheet="记录", expected_shown=True)
        )
        self.assertTrue(
            self.check(doc, "excel_data_bar_shows_value", sheet="记录", expected_shown=False)
        )
        self.assertTrue(
            self.check(doc, "excel_data_bar_color", sheet="记录", expected_colors="638EC6")
        )


class NumberFormatEffectTests(NumberFormatPropertyCase):
    def test_a_quoted_code_character_prints_rather_than_acts(self) -> None:
        doc = self.book('0"%"', "0%", "0\\%")
        for address, answer in (("A1", False), ("B1", True), ("C1", False)):
            with self.subTest(address=address):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_number_format", sheet="账", addresses=address,
                        expected_formats=["0%"],
                    ),
                    answer,
                )
        self.assertTrue(
            self.check(
                doc, "excel_cell_number_format", sheet="账", addresses="A1|C1",
                expected_formats=['0"%"'],
            )
        )

    def test_a_literal_printing_as_itself_may_be_quoted_or_not(self) -> None:
        doc = self.book('"$"#,##0.00', "\\$#,##0.00")
        self.assertTrue(
            self.check(
                doc, "excel_cell_number_format", sheet="账", addresses="A1|B1",
                expected_formats=["$#,##0.00"],
            )
        )

    def test_general_shows_no_fixed_number_of_decimals(self) -> None:
        doc = self.book("General", "0", "@")
        for address, answer in (("A1", False), ("B1", True), ("C1", False)):
            with self.subTest(address=address):
                self.assertEqual(
                    self.check(
                        doc, "excel_number_format_decimals", sheet="账", addresses=address,
                        expected_decimals=0,
                    ),
                    answer,
                )


class FormulaEffectTests(ExcelFormulaFormattingCase):
    def test_a_function_named_in_a_text_literal_is_not_contained(self) -> None:
        doc = self.workbook(
            {
                "表": sheet(
                    cells=row(8, cell("E8", formula='"AVERAGE: "&amp;B8')
                              + cell("F8", formula="AVERAGE(B8:D8)")
                              + cell("G8", formula='IF(B8&gt;60,"合格","")'))
                )
            }
        )
        for address, expected, answer in (
            ("E8", "AVERAGE", False),
            ("F8", "AVERAGE", True),
            ("G8", '"合格"', True),
        ):
            with self.subTest(address=address):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_formula_contains", sheet="表", addresses=address,
                        expected_texts=expected,
                    ),
                    answer,
                )

    def test_every_cell_of_an_array_formula_computes_with_it(self) -> None:
        doc = self.workbook(
            {
                "表": sheet(
                    cells=row(12, '<c r="J12"><f t="array" ref="J12:J14">B12:B14*C12:C14</f><v>1</v></c>')
                    + row(13, cell("J13", value="2"))
                    + row(14, cell("J14", value="3"))
                    + row(15, cell("J15", value="4"))
                )
            }
        )
        self.assertTrue(self.check(doc, "excel_cell_formula_present", sheet="表", addresses="J12:J14"))
        self.assertFalse(self.check(doc, "excel_cell_formula_present", sheet="表", addresses="J12:J15"))
        self.assertTrue(
            self.check(doc, "excel_cell_formula_kind", sheet="表", addresses="J13", expected_kind="array")
        )

    def test_a_shared_formula_is_an_ordinary_formula(self) -> None:
        doc = self.workbook(
            {
                "表": sheet(
                    cells=row(5, '<c r="C5"><f t="shared" ref="C5:C8" si="0">B5*2</f><v>2</v></c>')
                    + row(8, '<c r="C8"><f t="shared" si="0"/><v>8</v></c>')
                )
            }
        )
        for kind, answer in (("normal", True), ("shared", False)):
            with self.subTest(expected_kind=kind):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_formula_kind", sheet="表", addresses="C5|C8",
                        expected_kind=kind,
                    ),
                    answer,
                )
        self.assertTrue(
            self.check(doc, "excel_cell_formula_reference", sheet="表", addresses="C8", expected_reference="B8")
        )

    def test_an_argument_is_the_whole_argument(self) -> None:
        for formula, answer in (
            ("VLOOKUP(A7,$E$2:$H$20,3,NOT(FALSE))", False),
            ("VLOOKUP(A7,$E$2:$H$20,3,1-FALSE)", False),
            ("VLOOKUP(A7,$E$2:$H$20,3,FALSE)", True),
        ):
            with self.subTest(formula=formula):
                doc = self.workbook({"表": sheet(cells=row(7, cell("H7", formula=formula)))})
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="表", addresses="H7",
                        function="VLOOKUP", argument_index=4, expected_texts="FALSE",
                    ),
                    answer,
                )


class BuiltinCellStyleTests(ExcelFormulaFormattingCase):
    def book(self, name: str, builtin: str) -> OpenXmlPackage:
        return self.workbook(
            {"表": sheet(cells=row(2, cell("B2", value="1", style=1)))},
            style_part=styles(
                cell_xfs='<xf xfId="0"/><xf xfId="1"/>',
                cell_styles='<cellStyle name="常规" xfId="0" builtinId="0"/>'
                f'<cellStyle name="{name}" xfId="1" builtinId="{builtin}"/>',
            ),
        )

    def test_a_built_in_style_answers_to_each_of_its_names(self) -> None:
        for name, builtin, asked in (
            ("标题", "15", "Title"),
            ("Title", "15", "标题"),
            ("Headline 1", "16", "标题 1"),
            ("Headline 1", "16", "Heading 1"),
            ("20 % - Accent1", "30", "20% - 强调文字颜色 1"),
        ):
            with self.subTest(name=name, asked=asked):
                self.assertTrue(
                    self.check(
                        self.book(name, builtin), "excel_cell_style", sheet="表",
                        addresses="B2", expected_styles=asked,
                    )
                )
        self.assertFalse(
            self.check(
                self.book("标题", "15"), "excel_cell_style", sheet="表",
                addresses="B2", expected_styles="Heading 1",
            )
        )

    def test_a_style_libreoffice_renamed_answers_to_its_built_in_names(self) -> None:
        # LibreOffice saves an Excel built-in style as "Excel Built-in <name>"
        # without builtinId, and its own styles under their own names.
        for name, asked in (
            ("Excel Built-in Title", "Title"),
            ("Excel Built-in Title", "标题"),
            ("Excel Built-in Accent1", "强调文字颜色 1"),
            ("Excel Built-in Heading 1", "标题 1"),
            ("Excel Built-in 20% - Accent1", "20% - 着色 1"),
            ("Heading 1", "标题 1"),
            ("Accent 1", "Accent1"),
            ("Good", "好"),
        ):
            doc = self.workbook(
                {"表": sheet(cells=row(2, cell("B2", value="1", style=1)))},
                style_part=styles(
                    cell_xfs='<xf xfId="0"/><xf xfId="1"/>',
                    cell_styles='<cellStyle name="Normal" xfId="0" builtinId="0"/>'
                    f'<cellStyle name="{name}" xfId="1"/>',
                ),
            )
            with self.subTest(name=name, asked=asked):
                self.assertTrue(
                    self.check(doc, "excel_cell_style", sheet="表", addresses="B2", expected_styles=asked)
                )
                self.assertFalse(
                    self.check(doc, "excel_cell_style", sheet="表", addresses="B2", expected_styles="Bad")
                )
                self.assertTrue(self.check(doc, "excel_cell_styled", sheet="表", addresses="B2"))

    def test_the_built_in_default_is_not_a_style_of_its_own(self) -> None:
        self.assertFalse(
            self.check(self.book("Default", "0"), "excel_cell_styled", sheet="表", addresses="B2")
        )
        self.assertTrue(
            self.check(self.book("标题", "15"), "excel_cell_styled", sheet="表", addresses="B2")
        )


class SeedContext:
    """What the scorer is given about the task: here only the file the submission started from."""

    result_path = None

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> None:
        return None


class PastedValuesTests(ExcelFormulaFormattingCase):
    """``excel_cell_formula_present`` negated: the cells hold the values the seed's formulas gave."""

    SEED_CELLS = cell("A1", formula="C1*3", value="12") + cell("B1", formula="C1*7.5", value="30") + cell("C1", value="4")

    def book(self, cells: str, **other_sheets: str) -> OpenXmlPackage:
        return self.workbook({"统计": sheet(cells=row(1, cells)), **{name: sheet(cells=row(1, body)) for name, body in other_sheets.items()}})

    def seed(self) -> OpenXmlPackage:
        return self.book(self.SEED_CELLS)

    def check_values(
        self,
        doc: OpenXmlPackage,
        addresses: str = "A1:B1",
        seed: OpenXmlPackage | None = None,
        **params: object,
    ) -> bool:
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_cell_formula_present")
        stated = {"sheet": "统计", "addresses": addresses, "expected_present": False, **params}
        rule = RuleDefinition(spec.name, {k: v for k, v in stated.items() if v is not None}, id="t", error_message="t")
        return spec.evaluate(doc, rule, SeedContext(seed if seed is not None else self.seed()))

    def test_values_pasted_over_formulas_pass(self) -> None:
        doc = self.book(cell("A1", value="12") + cell("B1", value="30.000000000000004") + cell("C1", value="4"))
        self.assertTrue(self.check_values(doc))
        self.assertTrue(self.check_values(doc, sheet=None))
        self.assertFalse(
            self.check(doc, "excel_cell_formula_present", sheet="统计", addresses="A1:B1")
        )

    def test_a_value_other_than_the_cached_result_fails(self) -> None:
        self.assertFalse(self.check_values(self.book(cell("A1", value="0") + cell("B1", value="0"))))
        self.assertFalse(
            self.check_values(
                self.workbook(
                    {"统计": sheet(cells=row(1, '<c r="A1" t="inlineStr"><is><t>x</t></is></c>' + cell("B1", value="30")))}
                )
            )
        )

    def test_another_worksheet_does_not_answer_for_the_one_the_seed_computes(self) -> None:
        # With sheet omitted a new worksheet of constants is not read: the seed does not compute there.
        doc = self.book(self.SEED_CELLS, 备注=cell("A1", value="12") + cell("B1", value="30"))
        self.assertFalse(self.check_values(doc, sheet=None))
        pasted = self.book(cell("A1", value="12") + cell("B1", value="30"), 备注=cell("A1", value="n"))
        self.assertTrue(self.check_values(pasted, sheet=None))

    def test_no_seed_or_no_cached_result_fails(self) -> None:
        doc = self.book(cell("A1", value="12") + cell("B1", value="30"))
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_cell_formula_present")
        rule = RuleDefinition(spec.name, {"sheet": "统计", "addresses": "A1:B1", "expected_present": False}, id="t", error_message="t")
        self.assertFalse(spec.evaluate(doc, rule, SeedContext(None)))
        uncached = self.book(cell("A1", formula="C1*3") + cell("B1", formula="C1*7.5"))
        self.assertFalse(self.check_values(doc, seed=uncached))
        # The seed does not compute a cell holding a constant.
        self.assertFalse(self.check_values(doc, addresses="C1"))
        self.assertTrue(spec.recalculated)

    def test_a_cell_still_computing_fails(self) -> None:
        doc = self.book(cell("A1", value="12") + cell("B1", formula="C1*7.5", value="30"))
        self.assertFalse(self.check_values(doc))
        self.assertTrue(self.check_values(doc, addresses="A1"))

    def test_every_kind_of_formula_element_is_a_formula(self) -> None:
        follower = self.book(cell("A1", value="12") + '<c r="B1"><f t="shared" si="0"/><v>30</v></c>')
        self.assertFalse(self.check_values(follower))
        seed = self.book(
            '<c r="A1"><f t="array" ref="A1:B1">TRANSPOSE(C1:C2)</f><v>1</v></c>' + cell("B1", value="2")
        )
        self.assertFalse(self.check_values(seed, addresses="B1", seed=seed))
        self.assertTrue(self.check_values(self.book(cell("A1", value="1") + cell("B1", value="2")), addresses="B1", seed=seed))

    def test_a_cleared_cell_and_a_missing_sheet_answer_neither_form(self) -> None:
        doc = self.book(cell("A1", value="12") + '<c r="B1"/>')
        self.assertFalse(self.check_values(doc))
        self.assertFalse(
            self.check(doc, "excel_cell_formula_present", sheet="统计", addresses="A1:B1")
        )
        doc = self.book(cell("A1", value="12") + cell("B1", value="30"))
        self.assertFalse(self.check_values(doc, sheet="缺失", addresses="A1"))

    def test_a_text_value_held_in_a_shared_string_counts(self) -> None:
        seed = self.workbook({"统计": sheet(cells=row(1, '<c r="A1" t="str"><f>IF(C1&gt;3,"合格","")</f><v>合格</v></c>'))})
        doc = self.workbook(
            {"统计": sheet(cells=row(1, '<c r="A1" t="s"><v>0</v></c>'))},
            shared_strings="<si><t>合格</t></si>",
        )
        self.assertTrue(self.check_values(doc, addresses="A1", seed=seed))


class ConditionalFormatClearedTests(ExcelFormulaFormattingCase):
    """``excel_conditional_format_present`` negated: the formats are gone from a range or sheet."""

    THRESHOLD = cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("90",))

    def cleared(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None = None, **params: object) -> bool:
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_conditional_format_present")
        stated = {"sheet": "成绩", "expected_present": False, **params}
        rule = RuleDefinition(spec.name, stated, id="t", error_message="t")
        return spec.evaluate(doc, rule, SeedContext(seed if seed is not None else self.seed()))

    def seed(self) -> OpenXmlPackage:
        """A seed painting B2:B20 with a threshold rule and a data bar, and E1:E4 where they are blank."""
        return self.book(
            sheet(
                conditional("B2:B20", self.THRESHOLD)
                + conditional("B2:B20", bar_rule(color(rgb="FF638EC6")))
                + conditional("E1:E4", cf_rule("containsBlanks", dxf_id=0))
            )
        )

    def book(self, body: str) -> OpenXmlPackage:
        return self.workbook({"成绩": body, "其他": sheet()})

    def test_a_sheet_without_any_format_is_cleared(self) -> None:
        self.assertTrue(self.cleared(self.book(sheet())))
        self.assertTrue(self.cleared(self.book(sheet()), applies_to="B2:B20"))

    def test_cells_deleted_with_their_format_are_not_a_format_cleared(self) -> None:
        """Deleting the rows a format paints takes the format along and moves the rows below up."""
        scores = [("B2", "95"), ("B3", "40"), ("B4", "88"), ("B5", "71")]
        painted = conditional("B2:B5", self.THRESHOLD)

        def scored(values: list[tuple[str, str]], body: str = "") -> OpenXmlPackage:
            cells = "".join(row(int(address[1:]), cell(address, value=value)) for address, value in values)
            return self.book(sheet(body, cells=cells))

        seed = scored(scores, painted)
        self.assertTrue(self.cleared(scored(scores), seed=seed, applies_to="B2:B5"))
        self.assertTrue(self.cleared(scored(scores), seed=seed))
        # One value changed besides: the content is still there.
        self.assertTrue(self.cleared(scored([("B2", "96"), *scores[1:]]), seed=seed, applies_to="B2:B5"))
        moved_up = scored([("B2", "12"), ("B3", "13")])
        self.assertFalse(self.cleared(moved_up, seed=seed, applies_to="B2:B5"))
        self.assertFalse(self.cleared(moved_up, seed=seed))
        self.assertFalse(self.cleared(scored([]), seed=seed, applies_to="B2:B5"))

    def test_without_the_seed_or_with_nothing_to_clear_there_the_negation_fails(self) -> None:
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_conditional_format_present")
        rule = RuleDefinition(spec.name, {"sheet": "成绩", "expected_present": False}, id="t", error_message="t")
        self.assertFalse(spec.evaluate(self.book(sheet()), rule, SeedContext(None)))
        self.assertFalse(self.cleared(self.book(sheet()), seed=self.book(sheet())))
        self.assertFalse(self.cleared(self.book(sheet()), applies_to="H1:H9"))

    def test_a_rule_edited_instead_of_cleared_fails(self) -> None:
        params = {"applies_to": "B2:B20", "rule_kind": "cell_value", "operator": "greaterThan", "formulas": "90"}
        kept_bar = conditional("B2:B20", bar_rule(color(rgb="FF638EC6")))
        self.assertTrue(self.cleared(self.book(sheet(kept_bar)), **params))
        moved = cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("91",))
        self.assertFalse(self.cleared(self.book(sheet(conditional("B2:B20", moved) + kept_bar)), **params))
        widened = cf_rule("cellIs", dxf_id=0, operator="greaterThanOrEqual", formulas=("90",))
        self.assertFalse(self.cleared(self.book(sheet(conditional("B2:B20", widened) + kept_bar)), **params))
        # Another rule left elsewhere on the sheet is not an edit of the cleared cells.
        self.assertTrue(self.cleared(self.book(sheet(kept_bar + conditional("H1:H9", moved))), **params))

    def test_a_kept_rule_saved_again_by_another_writer_is_the_same_rule(self) -> None:
        # LibreOffice writes a data bar's defaults out and renumbers its priority.
        rewritten = conditional(
            "B2:B20",
            '<cfRule type="dataBar" priority="7"><dataBar showValue="1" minLength="10" maxLength="90">'
            '<cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FF638EC6"/></dataBar></cfRule>',
        )
        self.assertTrue(self.cleared(self.book(sheet(rewritten)), applies_to="B2:B20", rule_kind="cell_value"))

    def test_a_kept_rule_written_out_with_every_default_is_the_same_rule(self) -> None:
        # LibreOffice writes every rule with the attributes of the other rule types at their defaults.
        seed = self.book(
            sheet(
                conditional("B2:B20", self.THRESHOLD)
                + conditional("B2:B20", cf_rule("cellIs", dxf_id=1, operator="lessThan", formulas=("60",)))
            )
        )
        defaults = {"aboveAverage": "0", "equalAverage": "0", "bottom": "0", "percent": "0", "rank": "0", "text": ""}
        kept = conditional(
            "B2:B20", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("60",), **defaults)
        )
        params = {"applies_to": "B2:B20", "rule_kind": "cell_value", "operator": "greaterThan", "formulas": "90"}
        self.assertTrue(self.cleared(self.book(sheet(kept)), seed=seed, **params))
        moved = conditional(
            "B2:B20", cf_rule("cellIs", dxf_id=0, operator="lessThan", formulas=("61",), **defaults)
        )
        self.assertFalse(self.cleared(self.book(sheet(moved)), seed=seed, **params))
        # The attributes of its own type still state a rule's condition.
        top = self.book(sheet(conditional("B2:B20", cf_rule("top10", dxf_id=0, rank="5"))))
        bottom = self.book(sheet(conditional("B2:B20", cf_rule("top10", dxf_id=0, rank="5", bottom="1", text=""))))
        self.assertFalse(self.cleared(bottom, seed=top, applies_to="B2:B20", rule_kind="cell_value"))

    def test_every_kind_of_rule_keeps_a_sheet_from_being_cleared(self) -> None:
        kinds = {
            "cell rule": conditional(
                "B2:B20", cf_rule("cellIs", dxf_id=0, operator="greaterThan", formulas=("90",))
            ),
            "data bar": conditional("B2:B20", bar_rule(color(rgb="FF638EC6"))),
            "colour scale": conditional(
                "B2:B20",
                '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/>'
                '<cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/>'
                "</colorScale></cfRule>",
            ),
            "icon set": conditional(
                "B2:B20",
                '<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows">'
                '<cfvo type="percent" val="0"/><cfvo type="percent" val="33"/>'
                '<cfvo type="percent" val="67"/></iconSet></cfRule>',
            ),
        }
        for label, block in kinds.items():
            with self.subTest(kind=label):
                doc = self.book(sheet(block))
                self.assertFalse(self.cleared(doc))
                self.assertFalse(self.cleared(doc, applies_to="B5"))
                self.assertTrue(self.check(doc, "excel_conditional_format_present", sheet="成绩"))

    def test_a_rule_written_only_into_the_extension_list_is_not_cleared(self) -> None:
        extension = extension_conditional(
            "C2:C9",
            f'<x14:cfRule xmlns:x14="{X14}" type="dataBar" id="{{1}}"><x14:dataBar>'
            '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule>',
        )
        doc = self.book(sheet(extension=extension))
        self.assertFalse(self.cleared(doc))
        self.assertFalse(self.cleared(doc, applies_to="C2:C9"))
        self.assertTrue(self.cleared(doc, applies_to="B2:B9"))

    def test_a_format_reaching_one_cell_of_the_range_has_not_been_cleared_from_it(self) -> None:
        doc = self.book(sheet(conditional("E1:E4", cf_rule("containsBlanks", dxf_id=0))))
        self.assertFalse(self.cleared(doc, applies_to="B2:E2"))
        self.assertFalse(self.cleared(doc, applies_to="E"))
        self.assertTrue(self.cleared(doc, applies_to="A1:D9"))
        # The seed paints nothing in E5:E9, so there is nothing that could have been cleared.
        self.assertFalse(self.cleared(doc, applies_to="E5:E9"))

    def test_the_other_selectors_narrow_what_has_to_be_gone(self) -> None:
        doc = self.book(sheet(conditional("B2:B20", bar_rule(color(rgb="FF638EC6")))))
        self.assertTrue(self.cleared(doc, rule_kind="cell_value", applies_to="B2:B20"))
        self.assertFalse(self.cleared(doc, rule_kind="data_bar"))
        # The seed has no icon set to clear.
        self.assertFalse(self.cleared(doc, rule_kind="icon_set"))

    def test_an_unreadable_selector_or_a_missing_sheet_answers_neither_form(self) -> None:
        doc = self.book(sheet())
        self.assertFalse(self.cleared(doc, rule_kind="sparkles"))
        self.assertFalse(self.cleared(doc, applies_to="not a range"))
        self.assertFalse(self.cleared(doc, operator="roughly"))
        self.assertFalse(
            self.check(doc, "excel_conditional_format_present", sheet="缺失", expected_present=False)
        )


class LibreOfficeConstantTests(ExcelFormulaFormattingCase):
    """LibreOffice stores a typed logical or error value as a formula restating it."""

    def book(self, cells: str) -> OpenXmlPackage:
        return self.workbook({"数据": sheet(cells=row(2, cells))})

    def test_a_typed_number_or_text_after_an_equals_sign_is_no_formula(self) -> None:
        formulas = (
            ("600", False), ("-3.5", False), ("(600)", False), ("+5", False), ("-(2)", False),
            ("50%", False), ("&quot;abc&quot;", False), ("TRUE", False),
            ("1+2", False), ("A2", True), ("-A2", True), ("TODAY()", True), ("(1)+(2)", False),
        )
        doc = self.book("".join(cell(f"{chr(66 + index)}2", formula=text) for index, (text, _) in enumerate(formulas)))
        for index, (text, answer) in enumerate(formulas):
            with self.subTest(formula=text):
                self.assertIs(
                    self.check(doc, "excel_cell_formula_present", sheet="数据", addresses=f"{chr(66 + index)}2"),
                    answer,
                )

    def test_a_restated_constant_is_no_formula(self) -> None:
        doc = self.book(
            '<c r="B2" t="b"><f aca="false">TRUE()</f><v>1</v></c>'
            '<c r="C2" t="e"><f aca="false">#N/A</f><v>#N/A</v></c>'
            '<c r="D2" t="b"><f aca="false">A2&gt;A3</f><v>1</v></c>'
        )
        for address, answer in (("B2", False), ("C2", False), ("D2", True)):
            with self.subTest(address=address):
                self.assertIs(
                    self.check(doc, "excel_cell_formula_present", sheet="数据", addresses=address), answer
                )

    def test_pasting_the_value_of_a_logical_formula_is_a_pasted_value(self) -> None:
        seed = self.book('<c r="B2" t="b"><f aca="false">A2&gt;A3</f><v>1</v></c>')
        pasted = self.book('<c r="B2" t="b"><f aca="false">TRUE()</f><v>1</v></c>')
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_cell_formula_present")
        rule = RuleDefinition(
            spec.name, {"sheet": "数据", "addresses": "B2", "expected_present": False}, id="t", error_message="t"
        )
        self.assertTrue(spec.evaluate(pasted, rule, SeedContext(seed)))
        # A seed cell restating a constant computes nothing, so there was no formula to paste over.
        self.assertFalse(spec.evaluate(pasted, rule, SeedContext(pasted)))

    def test_a_logical_call_reads_as_its_constant_in_a_formula(self) -> None:
        doc = self.book('<c r="B2"><f aca="false">VLOOKUP(A2,$F$2:$G$3,2,FALSE())</f><v>1</v></c>')
        for expected in ("VLOOKUP(A2,$F$2:$G$3,2,FALSE)", "FALSE", "VLOOKUP(A2,$F$2:$G$3,2,FALSE())"):
            with self.subTest(expected=expected):
                self.assertTrue(
                    self.check(doc, "excel_cell_formula_contains", sheet="数据", addresses="B2", expected_texts=expected)
                )
        self.assertFalse(
            self.check(doc, "excel_cell_formula_contains", sheet="数据", addresses="B2", expected_texts="TRUE")
        )


class StructuredReferenceTests(ExcelFormulaFormattingCase):
    """A formula reading a table through its name reads the cells the table holds there."""

    TABLE = (
        f'<table xmlns="{S}" id="1" name="Table1" displayName="Sales" ref="A1:C7" totalsRowCount="1">'
        '<tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/>'
        '<tableColumn id="3" name="Unit Price"/></tableColumns></table>'
    )

    def book(self, formula: str, address: str = "E2", sheet_name: str = "数据") -> OpenXmlPackage:
        cells = {"数据": "", "汇总": ""}
        cells[sheet_name] = f'<c r="{address}"><f>{formula}</f><v>1</v></c>'
        self.workbook(
            {name: sheet(cells=row(int(address[1:]), body) if body else "") for name, body in cells.items()}
        )
        path = self.root / f"book{self._count}.xlsx"
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rIdT" '
                f'Type="{R}/table" Target="../tables/table1.xml"/></Relationships>',
            )
            archive.writestr("xl/tables/table1.xml", self.TABLE)
        return OpenXmlPackage(path)

    def reads(self, doc: OpenXmlPackage, reference: str, sheet_name: str = "数据", address: str = "E2", **params: object) -> bool:
        return self.check(
            doc, "excel_cell_formula_reference", sheet=sheet_name, addresses=address,
            expected_reference=reference, **params,
        )

    def test_a_column_reads_its_data_cells(self) -> None:
        for formula in ("SUM(Sales[Amount])", "SUM(Sales[[#Data],[Amount]])", "SUM(sales[amount])"):
            with self.subTest(formula=formula):
                doc = self.book(formula)
                self.assertTrue(self.reads(doc, "B2:B6"))
                self.assertFalse(self.reads(doc, "B2:B7"))

    def test_the_special_items_read_their_rows(self) -> None:
        for formula, reference in (
            ("COUNTA(Sales[#All])", "A1:C7"),
            ("ROWS(Sales)", "A2:C6"),
            ("COUNTA(Sales[#Headers])", "A1:C1"),
            ("SUM(Sales[[#Totals],[Amount]])", "B7"),
            ("SUM(Sales[[Amount]:[Unit Price]])", "B2:C6"),
            ("SUM(Sales[[#Headers],[#Data],[Amount]])", "B1:B6"),
            ("SUM(Sales[Nope])", "B2:B6"),
        ):
            with self.subTest(formula=formula):
                self.assertIs(self.reads(self.book(formula), reference), formula != "SUM(Sales[Nope])")

    def test_this_row_reads_the_formulas_own_row(self) -> None:
        for formula in ("Sales[[#This Row],[Amount]]*2", "[@Amount]*2", "[@[Unit Price]]*2"):
            with self.subTest(formula=formula):
                doc = self.book(formula, address="C4")
                wanted = "C4" if "Unit" in formula else "B4"
                self.assertTrue(self.reads(doc, wanted, address="C4"))

    def test_a_table_is_read_by_its_display_name_alone(self) -> None:
        """The internal name Table1 beside displayName Sales names nothing: LibreOffice computes #VALUE! for it."""
        doc = self.book("SUM(Table1[Amount])")
        self.assertFalse(self.reads(doc, "B2:B6"))
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_argument", sheet="数据", addresses="E2",
                function="SUM", argument_index=1, expected_texts="B2:B6",
            )
        )
        self.assertTrue(self.reads(self.book("SUM(Sales[Amount])"), "B2:B6"))

    def test_another_sheets_table_is_qualified_with_its_sheet(self) -> None:
        doc = self.book("SUM(Sales[Amount])", sheet_name="汇总")
        self.assertTrue(self.reads(doc, "B2:B6", sheet_name="汇总"))
        self.assertTrue(self.reads(doc, "数据!B2:B6", sheet_name="汇总", expected_sheet="数据"))
        own = self.book("SUM(Sales[Amount])")
        self.assertFalse(self.reads(own, "B2:B6", expected_sheet="数据"))

    def test_a_literal_spelling_a_reference_reads_nothing(self) -> None:
        doc = self.book('COUNTIF(A2:A6,"Sales[Amount]")')
        self.assertFalse(self.reads(doc, "B2:B6"))
        self.assertTrue(self.reads(doc, "A2:A6"))

    def test_an_argument_is_the_range_its_structured_reference_names(self) -> None:
        doc = self.book('SUMIF(Sales[Region],"N",Sales[Amount])')
        for expected, answer in (("B2:B6", True), ("Sales[Amount]", True), ("A2:A6", False)):
            with self.subTest(expected=expected):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="数据", addresses="E2",
                        function="SUMIF", argument_index=3, expected_texts=expected,
                    ),
                    answer,
                )
        plain = self.book('SUMIF(A2:A6,"N",B2:B6)')
        self.assertTrue(
            self.check(
                plain, "excel_cell_formula_argument", sheet="数据", addresses="E2",
                function="SUMIF", argument_index=3, expected_texts="Sales[Amount]",
            )
        )


class ConditionalFormatRewrittenTests(ExcelFormulaFormattingCase):
    """What LibreOffice writes into a conditional format it did not change."""

    THRESHOLD = ConditionalFormatClearedTests.THRESHOLD
    book = ConditionalFormatClearedTests.book
    seed = ConditionalFormatClearedTests.seed
    cleared = ConditionalFormatClearedTests.cleared

    def test_a_rule_stated_in_attributes_keeps_its_condition_whatever_formula_is_written(self) -> None:
        threshold = conditional("B2:B20", self.THRESHOLD)
        seed = self.book(
            sheet(
                threshold
                + conditional("B2:B20", cf_rule("aboveAverage", dxf_id=0))
                + conditional(
                    "B2:B20",
                    cf_rule(
                        "timePeriod", dxf_id=0, timePeriod="lastMonth",
                        formulas=("AND(MONTH(B2)=MONTH(EDATE(TODAY(),0-1)),YEAR(B2)=YEAR(EDATE(TODAY(),0-1)))",),
                    ),
                )
            )
        )
        resaved = self.book(
            sheet(
                conditional("B2:B20", cf_rule("aboveAverage", dxf_id=0, aboveAverage="1", formulas=("0",)))
                + conditional("B2:B20", cf_rule("timePeriod", dxf_id=0, timePeriod="lastMonth"))
            )
        )
        params = {"applies_to": "B2:B20", "rule_kind": "cell_value", "operator": "greaterThan", "formulas": "90"}
        self.assertTrue(self.cleared(resaved, seed=seed, **params))
        edited = self.book(sheet(conditional("B2:B20", cf_rule("timePeriod", dxf_id=0, timePeriod="today"))))
        self.assertFalse(self.cleared(edited, seed=seed, **params))

    def test_a_function_name_is_not_a_cell_of_the_condition(self) -> None:
        # The format paints B1:B20 and the task asks for B2:B10: each formula is read from its own top-left.
        doc = self.book(sheet(conditional("B1:B20", cf_rule("expression", dxf_id=0, formulas=("LOG10(B1)&gt;1",)))))
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="成绩", rule_kind="expression",
                formulas="LOG10(B2)>1", applies_to="B2:B10",
            )
        )

    def test_a_range_rule_is_named_by_both_bounds(self) -> None:
        doc = self.book(
            sheet(conditional("B2:B20", cf_rule("cellIs", dxf_id=0, operator="between", formulas=("60", "999"))))
        )
        for formulas, answer in (("60|999", True), ("60|100", False), ("60", False), ("999|60|=60", True)):
            with self.subTest(formulas=formulas):
                self.assertIs(
                    self.check(
                        doc, "excel_conditional_format_present", sheet="成绩", operator="between",
                        formulas=formulas,
                    ),
                    answer,
                )


class RichTextRunValueTests(ExcelFormulaFormattingCase):
    """A run property asked for without a value has to set part of the text apart."""

    def book(self, runs: str) -> OpenXmlPackage:
        return self.workbook(
            {"数据": sheet(cells=row(1, '<c r="A1" t="s"><v>0</v></c>'))},
            shared_strings=f"<si>{runs}</si>",
            style_part=styles(fonts='<font><sz val="10"/><name val="Arial"/></font>', cell_xfs='<xf fontId="0"/>'),
        )

    def test_libreoffice_stating_size_and_font_on_every_run_sets_nothing_apart(self) -> None:
        # Only "Total" was made bold; LibreOffice writes sz and rFont on both runs.
        doc = self.book(
            '<r><rPr><b val="true"/><sz val="10"/><rFont val="Arial"/></rPr><t>Total</t></r>'
            '<r><rPr><sz val="10"/><rFont val="Arial"/></rPr><t xml:space="preserve"> Revenue</t></r>'
        )
        for prop, answer in (("bold", True), ("size", False), ("font", False), ("color", False)):
            with self.subTest(property=prop):
                self.assertIs(
                    self.check(doc, "excel_cell_rich_text_format", sheet="数据", addresses="A1", property=prop), answer
                )

    def test_a_run_differing_from_another_or_from_the_cell_font_is_set_apart(self) -> None:
        bigger = self.book(
            '<r><rPr><sz val="14"/><rFont val="Arial"/></rPr><t>Total</t></r>'
            '<r><rPr><sz val="10"/><rFont val="Arial"/></rPr><t xml:space="preserve"> Revenue</t></r>'
        )
        self.assertTrue(self.check(bigger, "excel_cell_rich_text_format", sheet="数据", addresses="A1", property="size"))
        typeface = self.book(
            '<r><rPr><rFont val="Cambria"/></rPr><t>Total</t></r><r><t xml:space="preserve"> Revenue</t></r>'
        )
        self.assertTrue(
            self.check(typeface, "excel_cell_rich_text_format", sheet="数据", addresses="A1", property="font")
        )


class SelectedSheetNegationTests(ExcelFormulaFormattingCase):
    """A negation over the selected worksheets holds on each one holding the cells, not on any."""

    STYLES = styles(
        fonts='<font><color rgb="FF000000"/></font><font><color rgb="FFFF0000"/></font>',
        fills='<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        + "<fill><patternFill " + pattern_fill("solid", foreground='rgb="FFFFFF00"') + "</fill>",
        number_formats='<numFmt numFmtId="200" formatCode="#,##0.00"/><numFmt numFmtId="201" formatCode="0.00"/>',
        cell_xfs='<xf fontId="0" fillId="0" numFmtId="201"/><xf fontId="1" fillId="2" numFmtId="200"/>',
    )

    def book(self, changed: int, left: int, extra: str = "") -> OpenXmlPackage:
        return self.workbook(
            {
                "改": sheet(cells=row(1, cell("A1", value="1", style=changed) + extra)),
                "原": sheet(cells=row(1, cell("A1", value="1", style=left))),
                "空": sheet(),
            },
            style_part=self.STYLES,
        )

    def test_a_negation_holds_on_every_worksheet_holding_the_cells(self) -> None:
        # Style 1 is red text on yellow with a thousands separator; style 0 is none of these.
        for changed, left, answer in ((0, 0, True), (1, 0, False), (0, 1, False)):
            doc = self.book(changed, left)
            with self.subTest(changed=changed, left=left):
                for name, params in (
                    ("excel_cell_fill_color", {"expected_colors": "FFFF00", "color_comparison": "not_equals"}),
                    ("excel_cell_font_color", {"expected_colors": "FF0000", "color_comparison": "not_equals"}),
                    ("excel_cell_fill_color", {"expected_colors": "none"}),
                    ("excel_cell_font_color", {"expected_colors": "automatic"}),
                    ("excel_cell_number_format", {"expected_formats": "#,##0", "format_comparison": "not_contains"}),
                    ("excel_number_format_thousands", {"expected_present": False}),
                ):
                    with self.subTest(rule=name, **params):
                        self.assertIs(self.check(doc, name, addresses="A1", **params), answer)
        # An assertion is still answered by the one worksheet that was changed.
        self.assertTrue(
            self.check(self.book(1, 0), "excel_cell_fill_color", addresses="A1", expected_colors="FFFF00")
        )

    def test_a_negation_needs_a_worksheet_holding_the_cells(self) -> None:
        doc = self.book(0, 0)
        self.assertFalse(
            self.check(
                doc, "excel_cell_fill_color", sheet="空", addresses="A1",
                expected_colors="FFFF00", color_comparison="not_equals",
            )
        )

    def test_a_function_left_on_another_worksheet_keeps_the_negation_false(self) -> None:
        doc = self.workbook(
            {
                "改": sheet(cells=row(1, cell("A1", formula="SUM(B1:B3)", value="1"))),
                "原": sheet(cells=row(1, cell("A1", formula="VLOOKUP(B1,C1:D3,2,FALSE)", value="1"))),
                "空": sheet(cells=row(1, cell("A1", value="1"))),
            }
        )
        params = {"addresses": "A1", "expected_function": "VLOOKUP", "expected_present": False}
        self.assertFalse(self.check(doc, "excel_cell_formula_function", **params))
        self.assertTrue(self.check(doc, "excel_cell_formula_function", sheet="改|空", **params))
        self.assertFalse(self.check(doc, "excel_cell_formula_function", sheet="空", **params))


class MergedCellPaintTests(ExcelFormulaFormattingCase):
    """A cell a merge covers is drawn as the merge's top-left cell."""

    def test_a_covered_cell_shows_the_top_left_cells_fill_and_format(self) -> None:
        doc = self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value="4", style=1) + cell("B1", style=0)))
             + '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>'},
            style_part=styles(
                fills='<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                + "<fill><patternFill " + pattern_fill("solid", foreground='rgb="FFFFFF00"') + "</fill>",
                number_formats='<numFmt numFmtId="200" formatCode="0.00"/>',
                cell_xfs='<xf fillId="0"/><xf fillId="2" numFmtId="200" applyNumberFormat="1"/>',
            ),
        )
        for address in ("B1", "C1", "A1:C1"):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(doc, "excel_cell_fill_color", sheet="表", addresses=address, expected_colors="FFFF00")
                )
                self.assertTrue(
                    self.check(doc, "excel_cell_number_format", sheet="表", addresses=address, expected_formats="0.00")
                )
                self.assertTrue(
                    self.check(doc, "excel_number_format_decimals", sheet="表", addresses=address, expected_decimals=2)
                )


class ConstantFormulaTests(ExcelFormulaFormattingCase):
    """A formula computing only from the constants typed into it shows a value typed in behind an ``=``."""

    def book(self, *formulas: str) -> OpenXmlPackage:
        cells = "".join(cell(f"{chr(66 + index)}2", formula=text) for index, text in enumerate(formulas))
        return self.workbook({"数据": sheet(cells=row(2, cell("A2", value="7") + cells))})

    def test_a_constant_behind_arithmetic_or_a_call_is_no_formula(self) -> None:
        formulas = (
            ("1234+0", False), ("SUM(1234)", False), ("(1234)*1", False), ("ROUND(1234,0)", False),
            ("SUM(2.1E+2)", False), ("PI()*2", False), ("IF(TRUE,1,2)", False), ("#N/A", False),
            ("A2*2", True), ("SUM(A2:A9)", True), ("ROUND(A2,0)", True), ("Rate*2", True),
            ("TODAY()-1", True), ("RAND()", True), ("INDIRECT(&quot;A2&quot;)", True),
        )
        doc = self.book(*(text for text, _ in formulas))
        for index, (text, answer) in enumerate(formulas):
            with self.subTest(formula=text):
                self.assertIs(
                    self.check(doc, "excel_cell_formula_present", sheet="数据", addresses=f"{chr(66 + index)}2"),
                    answer,
                )

    def test_every_listed_cell_has_to_read_input(self) -> None:
        doc = self.book("A2*2", "1234+0")
        self.assertTrue(self.check(doc, "excel_cell_formula_present", sheet="数据", addresses="B2"))
        self.assertFalse(self.check(doc, "excel_cell_formula_present", sheet="数据", addresses="B2:C2"))

    def test_a_seed_cell_computing_from_constants_has_no_formula_to_paste_over(self) -> None:
        seed = self.workbook(
            {"数据": sheet(cells=row(2, cell("A2", value="7") + cell("B2", formula="A2*2", value="14")
                                     + cell("C2", formula="1234+0", value="1234")))}
        )
        pasted = self.workbook(
            {"数据": sheet(cells=row(2, cell("A2", value="7") + cell("B2", value="14") + cell("C2", value="1234")))}
        )
        spec = next(spec for spec in formula_formatting.RULE_SPECS if spec.name == "excel_cell_formula_present")
        for address, answer in (("B2", True), ("C2", False)):
            with self.subTest(address=address):
                rule = RuleDefinition(
                    spec.name, {"sheet": "数据", "addresses": address, "expected_present": False},
                    id="t", error_message="t",
                )
                self.assertIs(spec.evaluate(pasted, rule, SeedContext(seed)), answer)


class NumberExponentTests(ExcelFormulaFormattingCase):
    """The exponent of a number in scientific notation and the letters of an error literal are no names."""

    def test_an_exponent_or_an_error_literal_is_not_read_as_a_name(self) -> None:
        for formula, names in (
            ("SUM(2.1E+2)", []),
            ("SUM(21E1)", []),
            ("ROUND(3.14159E0,2)", []),
            ("1.E3+Rate", ["Rate"]),
            ("E1+1E1", ["E1"]),
            ("IF(A1,#N/A,0)", ["A1"]),
            ("#DIV/0!+#NAME?", []),
        ):
            with self.subTest(formula=formula):
                self.assertEqual(formula_formatting.formula_names(formula), names)
        self.assertFalse(formula_formatting.reads_undefined_name("ISNA(#N/A)", set()))

    def test_a_call_over_a_number_in_scientific_notation_is_not_a_use_of_it(self) -> None:
        for formula, function, answer in (
            ("SUM(2.1E+2)", "SUM", False),
            ("SUM(21E1)", "SUM", False),
            ("ROUND(3.14159E0,2)", "ROUND", False),
            ("ROUND(B2*1E2,0)", "ROUND", True),
        ):
            doc = self.workbook({"表": sheet(cells=row(1, cell("A1", formula=formula)))})
            for name in ("excel_cell_formula_function", "excel_cell_formula_outer_function"):
                with self.subTest(formula=formula, rule=name):
                    self.assertIs(
                        self.check(doc, name, sheet="表", addresses="A1", expected_function=function), answer
                    )


class DefinedNameReferenceTests(ExcelFormulaFormattingCase):
    """A defined name standing for one range reads that range, as a structured reference reads its table's."""

    NAMES = (
        "<definedName name=\"BaseRate\">'Package Rates'!$B$5</definedName>"
        "<definedName name=\"Fees\">'Package Rates'!$C$2:$C$9</definedName>"
        '<definedName name="Local" localSheetId="0">Departures!$F$2</definedName>'
        "<definedName name=\"Local\" localSheetId=\"1\">'Package Rates'!$A$1</definedName>"
        '<definedName name="Tax">0.13</definedName>'
    )

    def book(self, *formulas: str) -> OpenXmlPackage:
        rows = "".join(row(8 + index, cell(f"G{8 + index}", formula=text)) for index, text in enumerate(formulas))
        return self.workbook(
            {"Departures": sheet(cells=rows), "Package Rates": sheet()}, defined_names=self.NAMES
        )

    def reads(self, doc: OpenXmlPackage, address: str, reference: str, sheet_name: str = "") -> bool:
        params = {"expected_sheet": sheet_name} if sheet_name else {}
        return self.check(
            doc, "excel_cell_formula_reference", sheet="Departures", addresses=address,
            expected_reference=reference, **params,
        )

    def test_a_name_reads_the_range_it_stands_for(self) -> None:
        doc = self.book(
            "BaseRate*F8", "SUM(Fees)", "Local*2", "'Package Rates'!Local+1", "Tax*F8", '"BaseRate"&amp;F8'
        )
        for address, reference, sheet_name, answer in (
            ("G8", "B5", "Package Rates", True),
            ("G8", "'Package Rates'!$B$5", "", True),
            ("G8", "B6", "Package Rates", False),
            ("G8", "B5", "Departures", False),
            ("G9", "C2:C9", "Package Rates", True),
            # A sheet-level name is the formula's own sheet's, which needs no qualifier.
            ("G10", "F2", "", True),
            ("G10", "A1", "Package Rates", False),
            ("G11", "A1", "Package Rates", True),
            # A name standing for a constant reads no cell.
            ("G12", "F8", "", True),
            ("G13", "B5", "Package Rates", False),
        ):
            with self.subTest(address=address, reference=reference, sheet=sheet_name):
                self.assertIs(self.reads(doc, address, reference, sheet_name), answer)

    def test_a_name_argument_is_the_range_it_stands_for(self) -> None:
        doc = self.book("SUM(Fees)")
        for expected, answer in (("'Package Rates'!C2:C9", True), ("Fees", True), ("C2:C9", True), ("C2:C8", False)):
            with self.subTest(expected=expected):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="Departures", addresses="G8",
                        function="SUM", argument_index=1, expected_texts=expected,
                    ),
                    answer,
                )


class ConditionalFormatEquivalentKindTests(ExcelFormulaFormattingCase):
    """An expression rule keeping exactly the cells a cell-value or text rule keeps is that rule too."""

    def book(self, cells: str, formula: str) -> OpenXmlPackage:
        return self.workbook(
            {"Lift Log": sheet(conditional(cells, cf_rule("expression", dxf_id=0, formulas=(formula,))))},
            style_part=styles(dxfs=dxf(fill=pattern_fill("solid", background='rgb="FFFCE4D6"'))),
        )

    def test_comparing_each_painted_cell_is_a_cell_value_rule(self) -> None:
        params = {
            "sheet": "Lift Log", "applies_to": "D5:D19", "rule_kind": "cell_value",
            "operator": "greaterThan", "formulas": "150", "expected_colors": "FCE4D6",
        }
        for cells, formula, answer in (
            ("D5:D19", "D5&gt;150", True),
            ("D5:D19", "150&lt;D5", True),
            ("D5:D19", "$D5&gt;150", True),
            ("D5:E19", "D5&gt;150", True),
            # Over two columns a column anchor compares column D in both.
            ("D5:E19", "$D5&gt;150", False),
            ("D5:D19", "$D$5&gt;150", False),
            ("D5:D19", "D6&gt;150", False),
            ("D5:D19", "D5&gt;=150", False),
            ("D5:D19", "D5&gt;1500", False),
            ("D5:D19", "AND(D5&gt;150,D5&lt;900)", False),
        ):
            with self.subTest(cells=cells, formula=formula):
                self.assertIs(
                    self.check(self.book(cells, formula), "excel_conditional_format_fill_color", **params), answer
                )
        equal = self.book("I5:I19", "I5=&quot;Review&quot;")
        self.assertTrue(
            self.check(
                equal, "excel_conditional_format_present", sheet="Lift Log", applies_to="I5:I19",
                rule_kind="cell_value", operator="equal", formulas="Review",
            )
        )

    def test_the_test_a_text_rule_evaluates_is_that_text_rule(self) -> None:
        for formula, kind, answer in (
            ("ISNUMBER(SEARCH(&quot;Review&quot;,I5))", "contains_text", True),
            ("NOT(ISERROR(SEARCH(&quot;Review&quot;,I5)))", "contains_text", True),
            ("ISERROR(SEARCH(&quot;Review&quot;,I5))", "not_contains_text", True),
            ("LEFT(I5,LEN(&quot;Review&quot;))=&quot;Review&quot;", "begins_with", True),
            ("ISNUMBER(SEARCH(&quot;Review&quot;,I5))", "not_contains_text", False),
            ("ISNUMBER(FIND(&quot;Review&quot;,I5))", "contains_text", False),
            ("ISNUMBER(SEARCH(&quot;Review&quot;,I6))", "contains_text", False),
        ):
            with self.subTest(formula=formula, kind=kind):
                self.assertIs(
                    self.check(
                        self.book("I5:I19", formula), "excel_conditional_format_present", sheet="Lift Log",
                        applies_to="I5:I19", rule_kind=kind, formulas="Review",
                    ),
                    answer,
                )

    def test_the_rule_is_still_an_expression_painting_with_its_own_format(self) -> None:
        doc = self.book("D5:D19", "D5&gt;150")
        self.assertTrue(
            self.check(
                doc, "excel_conditional_format_present", sheet="Lift Log", applies_to="D5:D19",
                rule_kind="expression", formulas="D5>150",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_present", sheet="Lift Log", applies_to="D5:D19",
                rule_kind="contains_text",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_conditional_format_fill_color", sheet="Lift Log", applies_to="D5:D19",
                rule_kind="cell_value", expected_colors="FF0000",
            )
        )


class FormulaTypedValueGuardTests(ExcelFormulaFormattingCase):
    def test_a_link_wrapped_in_another_call_is_a_value_typed_in(self) -> None:
        """=SUM(HYPERLINK("",1000)) shows the total 1000 typed in; only a HYPERLINK that is the whole formula links."""
        doc = self.workbook(
            {
                "成绩": sheet(
                    cells=row(
                        1,
                        cell("A1", formula="SUM(HYPERLINK(&quot;&quot;,1000))")
                        + cell("B1", formula="HYPERLINK(&quot;#成绩!A1&quot;,1000)")
                        + cell("C1", formula="SUM(A2:A5)"),
                    )
                )
            }
        )
        self.assertFalse(self.check(doc, "excel_cell_formula_present", sheet="成绩", addresses="A1"))
        for name in ("excel_cell_formula_function", "excel_cell_formula_outer_function"):
            with self.subTest(rule=name):
                self.assertFalse(self.check(doc, name, sheet="成绩", addresses="A1", expected_function="SUM"))
                self.assertTrue(self.check(doc, name, sheet="成绩", addresses="C1", expected_function="SUM"))
        self.assertTrue(self.check(doc, "excel_cell_formula_present", sheet="成绩", addresses="B1"))


class FormulaFutureFunctionTests(ExcelFormulaFormattingCase):
    """openpyxl stores =XLOOKUP(...) as typed; Excel and LibreOffice show #NAME? until it carries _xlfn."""

    def book(self) -> OpenXmlPackage:
        formulas = {
            "A1": "XLOOKUP(C9,A2:A9,B2:B9)",
            "B1": "_xlfn.XLOOKUP(C9,A2:A9,B2:B9)",
            "C1": "IFERROR(XLOOKUP(C9,A2:A9,B2:B9),0)",
            "D1": "IFERROR(_xlfn.XLOOKUP(C9,A2:A9,B2:B9),0)",
            "E1": "SORT(A2:A9)",
            "F1": "_xlfn._xlws.SORT(A2:A9)",
            "G1": "NETWORKDAYS.INTL(A2,A3)",
            "H1": "IFS(A2&gt;1,A3,TRUE,A4)",
            "I1": "STDEV.S(A2:A9)",
        }
        return self.workbook(
            {"成绩": sheet(cells=row(1, "".join(cell(address, formula=text) for address, text in formulas.items())))}
        )

    def test_a_future_function_without_its_prefix_is_no_call_of_it(self) -> None:
        doc = self.book()
        for address, function, answer in (
            ("A1", "XLOOKUP", False),
            ("B1", "XLOOKUP", True),
            ("E1", "SORT", False),
            ("F1", "SORT", True),
            ("G1", "NETWORKDAYS.INTL", True),
            ("H1", "IFS", False),
            ("I1", "STDEV.S", False),
        ):
            for name in ("excel_cell_formula_function", "excel_cell_formula_outer_function"):
                with self.subTest(address=address, rule=name):
                    self.assertIs(
                        self.check(doc, name, sheet="成绩", addresses=address, expected_function=function), answer
                    )
        for address, answer in (("C1", False), ("D1", True)):
            with self.subTest(address=address):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_formula_nests", sheet="成绩", addresses=address,
                        outer_function="IFERROR", inner_function="XLOOKUP",
                    ),
                    answer,
                )
                self.assertIs(
                    self.check(
                        doc, "excel_cell_formula_argument", sheet="成绩", addresses=address,
                        function="XLOOKUP", argument_index=1, expected_texts="C9",
                    ),
                    answer,
                )
        # The unknown name is not a use of XLOOKUP, nor its absence: the negation fails too.
        self.assertFalse(
            self.check(
                doc, "excel_cell_formula_function", sheet="成绩", addresses="A1",
                expected_function="XLOOKUP", expected_present=False,
            )
        )


class FormulaDefinedNameScopeTests(ExcelFormulaFormattingCase):
    def book(self, formula: str, scope: str) -> OpenXmlPackage:
        local = f' localSheetId="{scope}"' if scope else ""
        return self.workbook(
            {"成绩": sheet(cells=row(1, cell("A1", formula=formula))), "Rates": sheet()},
            defined_names=f'<definedName name="TaxRate"{local}>Rates!$B$2</definedName>',
        )

    def test_a_name_scoped_to_another_worksheet_is_read_only_after_its_prefix(self) -> None:
        """A name defined for Rates is #NAME? on 成绩 unless written Rates!TaxRate."""
        for formula, scope, answer in (
            ("C1*TaxRate", "1", False),
            ("C1*Rates!TaxRate", "1", True),
            ("C1*TaxRate", "0", True),
            ("C1*TaxRate", "", True),
            ("C1*TaxRate", "7", False),
        ):
            with self.subTest(formula=formula, scope=scope):
                self.assertIs(
                    self.check(
                        self.book(formula, scope), "excel_cell_formula_uses_defined_name",
                        sheet="成绩", addresses="A1", expected_name="TaxRate",
                    ),
                    answer,
                )

    def test_a_workbook_name_behind_a_sheet_prefix_is_no_use_of_it(self) -> None:
        """Rates!TaxRate reads the TaxRate defined for Rates; with only a workbook-level TaxRate
        LibreOffice computes #NAME?, whichever sheet the prefix names."""
        for formula, scope, answer in (
            ("C1*Rates!TaxRate", "", False),
            ("C1*成绩!TaxRate", "", False),
            ("C1*'Rates'!TaxRate", "", False),
            ("C1*成绩!TaxRate", "0", True),
            ("C1*Rates!TaxRate", "0", False),
        ):
            with self.subTest(formula=formula, scope=scope):
                self.assertIs(
                    self.check(
                        self.book(formula, scope), "excel_cell_formula_uses_defined_name",
                        sheet="成绩", addresses="A1", expected_name="TaxRate",
                    ),
                    answer,
                )


class FormulaEmptyArgumentTests(ExcelFormulaFormattingCase):
    def argument(self, formula: str, function: str, index: int, expected: str) -> bool:
        doc = self.workbook({"成绩": sheet(cells=row(1, cell("A1", formula=formula)))})
        return self.check(
            doc, "excel_cell_formula_argument", sheet="成绩", addresses="A1",
            function=function, argument_index=index, expected_texts=expected,
        )

    def test_an_empty_flag_is_the_default_where_libreoffice_applies_it(self) -> None:
        """LibreOffice computes SORT(A2:A9,,-1) by the first column and ADDRESS(2,3,,) as $C$2, where 0 is #VALUE!."""
        for formula, function, index, expected, answer in (
            ("_xlfn._xlws.SORT(A2:A9,,-1)", "SORT", 2, "1", True),
            ("_xlfn._xlws.SORT(A2:A9,,-1)", "SORT", 2, "0", False),
            ("_xlfn._xlws.SORT(A2:A9,1,)", "SORT", 3, "1", True),
            ("ADDRESS(2,3,,,&quot;S&quot;)", "ADDRESS", 3, "1", True),
            ("ADDRESS(2,3,,,&quot;S&quot;)", "ADDRESS", 4, "TRUE", True),
            ("ADDRESS(2,3,,,&quot;S&quot;)", "ADDRESS", 4, "FALSE", False),
            ("WEEKNUM(B2,)", "WEEKNUM", 2, "1", True),
            ("WEEKDAY(B2,)", "WEEKDAY", 2, "1", False),
            ("WEEKDAY(B2,)", "WEEKDAY", 2, "0", True),
            ("VLOOKUP(D2,A2:B4,2,)", "VLOOKUP", 4, "FALSE", True),
            ("MATCH(D2,A2:A4,)", "MATCH", 3, "0", True),
        ):
            with self.subTest(formula=formula, index=index, expected=expected):
                self.assertIs(self.argument(formula, function, index, expected), answer)


class StructuredReferenceHeaderTests(ExcelFormulaFormattingCase):
    """openpyxl renames a header cell and leaves tableColumn@name; LibreOffice computes the column under both."""

    def book(self, formula: str) -> OpenXmlPackage:
        table = (
            f'<table xmlns="{S}" id="1" name="Table1" displayName="Sales" ref="A1:C5">'
            '<tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/>'
            '<tableColumn id="3" name="Tax"/></tableColumns></table>'
        )
        headers = "".join(
            f'<c r="{address}" t="inlineStr"><is><t>{text}</t></is></c>'
            for address, text in (("A1", "Region"), ("B1", "Revenue"), ("C1", "Tax"))
        )
        self.workbook(
            {"数据": sheet(cells=row(1, headers) + row(2, f"<c r=\"E2\"><f>{formula}</f><v>1</v></c>"))}
        )
        path = self.root / f"book{self._count}.xlsx"
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rIdT" '
                f'Type="{R}/table" Target="../tables/table1.xml"/></Relationships>',
            )
            archive.writestr("xl/tables/table1.xml", table)
        return OpenXmlPackage(path)

    def test_a_column_is_named_by_its_header_cell_as_well_as_its_record(self) -> None:
        for formula, answer in (
            ("SUM(Sales[Revenue])", True),
            ("SUM(Sales[Amount])", True),
            ("SUM(Sales[[#Data],[revenue]])", True),
            ("SUM(Sales[Profit])", False),
        ):
            with self.subTest(formula=formula):
                doc = self.book(formula)
                self.assertIs(
                    self.check(
                        doc, "excel_cell_formula_reference", sheet="数据", addresses="E2", expected_reference="B2:B5"
                    ),
                    answer,
                )


class GradingPriorityTests(ExcelFormulaFormattingCase):
    """A cell shows one colour scale, one data bar and one icon set: the first of each kind that reaches it."""

    @staticmethod
    def scale(low: str, high: str, priority: int) -> str:
        return cf_rule(
            "colorScale", priority=priority,
            body='<colorScale><cfvo type="min"/><cfvo type="max"/>'
            + color(rgb=low) + color(rgb=high) + "</colorScale>",
        )

    @staticmethod
    def icons(name: str, priority: int) -> str:
        return cf_rule(
            "iconSet", priority=priority, body=f'<iconSet iconSet="{name}"><cfvo type="percent" val="0"/></iconSet>'
        )

    @staticmethod
    def bar(rgb: str, priority: int, **attributes: str) -> str:
        stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
        return cf_rule(
            "dataBar", priority=priority,
            body=f'<dataBar{stated}><cfvo type="min"/><cfvo type="max"/>' + color(rgb=rgb) + "</dataBar>",
        )

    def scales(self, blocks: str, expected: str, applies_to: str = "A2:A7") -> bool:
        doc = self.workbook({"数据": sheet(blocks)})
        return self.check(
            doc, "excel_conditional_format_color_scale", sheet="数据", applies_to=applies_to, expected_colors=expected
        )

    def test_a_colour_scale_another_paints_before_is_not_shown(self) -> None:
        red_green, blue_white = self.scale("FFF8696B", "FF63BE7B", 2), self.scale("FF5A8AC6", "FFFFFFFF", 2)
        # One block, one priority: LibreOffice keeps one of the two, so neither is told.
        one_block = conditional("A2:A7", red_green + blue_white)
        for expected in ("F8696B|63BE7B", "5A8AC6|FFFFFF"):
            with self.subTest(case="one block", expected=expected):
                self.assertFalse(self.scales(one_block, expected))
        # Two blocks of one priority: the block written first paints first.
        two_blocks = conditional("A2:A7", red_green) + conditional("A2:A20", blue_white)
        self.assertTrue(self.scales(two_blocks, "F8696B|63BE7B"))
        self.assertFalse(self.scales(two_blocks, "5A8AC6|FFFFFF"))
        # A lower priority number paints first whatever the block order.
        ordered = conditional("A2:A7", self.scale("FFF8696B", "FF63BE7B", 3)) + conditional(
            "A2:A20", self.scale("FF5A8AC6", "FFFFFFFF", 1)
        )
        self.assertTrue(self.scales(ordered, "5A8AC6|FFFFFF"))
        self.assertFalse(self.scales(ordered, "F8696B|63BE7B"))
        # A scale over cells the other does not reach is shown there.
        apart = conditional("A2:A7", red_green) + conditional("A8:A20", blue_white)
        self.assertTrue(self.scales(apart, "5A8AC6|FFFFFF", applies_to="A8:A20"))
        self.assertTrue(self.scales(apart, "F8696B|63BE7B"))

    def test_an_icon_set_another_paints_before_is_not_shown(self) -> None:
        doc = self.workbook(
            {
                "数据": sheet(
                    conditional("A2:A7", self.icons("3TrafficLights1", 2))
                    + conditional("A2:A20", self.icons("3Arrows", 2))
                )
            }
        )
        for name, answer in (("3TrafficLights1", True), ("3Arrows", False)):
            with self.subTest(icon_set=name):
                self.assertIs(
                    self.check(
                        doc, "excel_conditional_format_icon_set", sheet="数据", applies_to="A2:A7",
                        expected_icon_set=name,
                    ),
                    answer,
                )

    def test_a_data_bar_another_paints_before_is_not_drawn(self) -> None:
        doc = self.workbook(
            {
                "数据": sheet(
                    conditional("A2:A7", self.bar("FF638EC6", 2))
                    + conditional("A2:A20", self.bar("FFFF0000", 2, showValue="0"))
                )
            }
        )
        for rgb, answer in (("638EC6", True), ("FF0000", False)):
            with self.subTest(colour=rgb):
                self.assertIs(
                    self.check(doc, "excel_data_bar_color", sheet="数据", applies_to="A2:A7", expected_colors=rgb),
                    answer,
                )
        # The hidden number belongs to the bar that is not drawn: the cells show theirs.
        self.assertFalse(
            self.check(doc, "excel_data_bar_shows_value", sheet="数据", applies_to="A2:A7", expected_shown=False)
        )
        self.assertTrue(
            self.check(doc, "excel_data_bar_shows_value", sheet="数据", applies_to="A2:A7", expected_shown=True)
        )

    def test_an_extension_twin_paints_where_its_2006_rule_does(self) -> None:
        """The x14 twin of a data bar states no priority; it is its 2006 rule written again, so a bar given
        priority 1 over the same cells is drawn, as LibreOffice draws it."""
        twin = "{00000000-0000-0000-0000-00000000AB02}"
        blue = (
            '<cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/>'
            '<color rgb="FF638EC6"/></dataBar>'
            f'<extLst><ext xmlns:x14="{X14}" uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}">'
            f"<x14:id>{twin}</x14:id></ext></extLst></cfRule>"
        )
        extension = extension_conditional(
            "A2:A7",
            f'<x14:cfRule type="dataBar" id="{twin}"><x14:dataBar minLength="0" maxLength="100">'
            '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:fillColor rgb="FF638EC6"/>'
            "</x14:dataBar></x14:cfRule>",
        )
        doc = self.workbook(
            {
                "数据": sheet(
                    conditional("A2:A7", self.bar("FFFF0000", 1)) + conditional("A2:A7", blue),
                    extension=extension,
                )
            }
        )
        for rgb, answer in (("FF0000", True), ("638EC6", False)):
            with self.subTest(colour=rgb):
                self.assertIs(
                    self.check(doc, "excel_data_bar_color", sheet="数据", applies_to="A2:A7", expected_colors=rgb),
                    answer,
                )

    def test_a_switch_turned_off_has_to_be_off_on_every_selected_bar(self) -> None:
        doc = self.workbook(
            {
                "数据": sheet(
                    conditional("A2:A7", self.bar("FF638EC6", 1, showValue="0"))
                    + conditional("B2:B7", self.bar("FF638EC6", 2))
                )
            }
        )
        self.assertFalse(self.check(doc, "excel_data_bar_shows_value", sheet="数据", expected_shown=False))
        self.assertTrue(self.check(doc, "excel_data_bar_shows_value", sheet="数据", expected_shown=True))
        self.assertTrue(
            self.check(doc, "excel_data_bar_shows_value", sheet="数据", applies_to="A2:A7", expected_shown=False)
        )


class MalformedComparisonTests(ExcelFormulaFormattingCase):
    def test_a_comparison_the_rule_cannot_read_fails_both_ways(self) -> None:
        doc = self.workbook(
            {"数据": sheet(cells=row(1, cell("A1", value="1")), properties=tab_color(rgb="FF2F75B5"))}
        )
        for stated in ("=", "Sheet1!A1", {"a": 1}, ["A1"], -1):
            for name, params in (
                ("excel_sheet_tab_color", {"expected_colors": "2F75B5", "color_comparison": stated}),
                ("excel_cell_font_color", {"addresses": "A1", "expected_colors": "000000", "color_comparison": stated}),
                (
                    "excel_cell_number_format",
                    {"addresses": "A1", "expected_formats": "General", "format_comparison": stated},
                ),
                ("excel_conditional_format_count", {"expected_count": 0, "count_comparison": stated}),
            ):
                with self.subTest(rule=name, comparison=stated):
                    self.assertFalse(self.check(doc, name, sheet="数据", **params))


class MergedBorderColorTests(ExcelFormulaFormattingCase):
    """A merged cell's edge is the merge's: every piece of it has to be drawn in the colour."""

    RED_BOX = (
        '<border><left style="medium"><color rgb="FFFF0000"/></left>'
        '<right style="medium"><color rgb="FFFF0000"/></right>'
        '<top style="medium"><color rgb="FFFF0000"/></top>'
        '<bottom style="medium"><color rgb="FFFF0000"/></bottom></border>'
    )

    def book(self, boxed: tuple[str, ...]) -> OpenXmlPackage:
        cells = "".join(cell(address, value="1" if address == "B2" else "", style=1) for address in boxed)
        return self.workbook(
            {"表": sheet(cells=row(2, cells)) + '<mergeCells count="1"><mergeCell ref="B2:D2"/></mergeCells>'},
            style_part=styles(borders="<border/>" + self.RED_BOX, cell_xfs='<xf borderId="0"/><xf borderId="1"/>'),
        )

    def colour(self, doc: OpenXmlPackage, side: str, comparison: str = "equals") -> bool:
        return self.check(
            doc, "excel_cell_border_color", sheet="表", addresses="B2", border_side=side,
            expected_colors="FF0000", color_comparison=comparison,
        )

    def test_a_border_on_the_top_left_cell_alone_does_not_colour_the_merge(self) -> None:
        """openpyxl's ws["B2"].border over a merge draws B2's stretch of the top edge in Excel and no right edge."""
        doc = self.book(("B2",))
        for side in ("top", "right", "bottom", "all"):
            with self.subTest(side=side):
                self.assertFalse(self.colour(doc, side))
                self.assertFalse(self.colour(doc, side, "not_equals"))
        self.assertTrue(self.colour(doc, "left"))
        boxed = self.book(("B2", "C2", "D2"))
        for side in ("top", "right", "bottom", "left", "all"):
            with self.subTest(side=side, boxed=True):
                self.assertTrue(self.colour(boxed, side))


class CellNegationKeepsContentTests(ExcelFormulaFormattingCase):
    """A fill or colour taken off by deleting the row, the row below moving up, is not taken off."""

    def book(self, value: str, style: int) -> OpenXmlPackage:
        return self.workbook(
            {"表": sheet(cells=row(1, cell("A1", value=value, style=style)))},
            style_part=styles(
                fills='<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                + "<fill><patternFill " + pattern_fill("solid", foreground='rgb="FFFFFF00"') + "</fill>",
                cell_xfs='<xf fillId="0"/><xf fillId="2"/>',
            ),
        )

    def test_a_negation_has_to_keep_the_listed_cells(self) -> None:
        seed = self.book("5", 1)
        for value, answer in (("5", True), ("7", False)):
            doc = self.book(value, 0)
            with self.subTest(value=value), seed_in_view(lambda: seed):
                self.assertIs(
                    self.check(doc, "excel_cell_fill_color", sheet="表", addresses="A1", expected_colors="none"), answer
                )
                self.assertIs(
                    self.check(
                        doc, "excel_cell_fill_color", sheet="表", addresses="A1", expected_colors="FFFF00",
                        color_comparison="not_equals",
                    ),
                    answer,
                )


class NumberFormatNegationKeepsContentTests(NumberFormatPropertyCase):
    """A separator taken off by deleting the rows, unformatted rows moving up, is not taken off."""

    def formatted(self, value: str, code: str) -> OpenXmlPackage:
        return self.workbook(
            {"账": sheet(cells=row(1, cell("A1", value=value, style=0)))},
            style_part=styles(
                number_formats=f'<numFmt numFmtId="200" formatCode="{code}"/>',
                cell_xfs='<xf numFmtId="200" applyNumberFormat="1"/>',
            ),
        )

    def test_a_negated_property_has_to_keep_the_listed_cells(self) -> None:
        seed = self.formatted("1234", "#,##0")
        for value, answer in (("1234", True), ("7", False)):
            doc = self.formatted(value, "0")
            with self.subTest(value=value), seed_in_view(lambda: seed):
                self.assertIs(
                    self.check(
                        doc, "excel_number_format_thousands", sheet="账", addresses="A1", expected_present=False
                    ),
                    answer,
                )
        with seed_in_view(lambda: seed):
            self.assertTrue(
                self.check(
                    self.formatted("7", "#,##0"), "excel_number_format_thousands", sheet="账", addresses="A1",
                    expected_present=True,
                )
            )


class StructuredReferenceEscapeTests(ExcelFormulaFormattingCase):
    """A header starting with # is written escaped, Sales['# Units]: a column, not a special item."""

    def book(self, formula: str) -> OpenXmlPackage:
        table = (
            f'<table xmlns="{S}" id="1" name="Sales" displayName="Sales" ref="A1:B5">'
            '<tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="# Units"/>'
            "</tableColumns></table>"
        )
        headers = "".join(
            f'<c r="{address}" t="inlineStr"><is><t>{text}</t></is></c>'
            for address, text in (("A1", "Region"), ("B1", "# Units"))
        )
        self.workbook({"数据": sheet(cells=row(1, headers) + row(2, cell("E2", formula=formula, value="1")))})
        path = self.root / f"book{self._count}.xlsx"
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rIdT" '
                f'Type="{R}/table" Target="../tables/table1.xml"/></Relationships>',
            )
            archive.writestr("xl/tables/table1.xml", table)
        return OpenXmlPackage(path)

    def test_an_escaped_hash_names_a_column(self) -> None:
        for formula, answer in (
            ("SUM(Sales['# Units])", True),
            ("SUM(Sales[[#Data],['# Units]])", True),
            ("SUM(Sales[# Units])", False),
        ):
            with self.subTest(formula=formula):
                self.assertIs(
                    self.check(
                        self.book(formula), "excel_cell_formula_reference", sheet="数据", addresses="E2",
                        expected_reference="B2:B5",
                    ),
                    answer,
                )
        self.assertTrue(
            self.check(
                self.book("SUM(Sales[#Data])"), "excel_cell_formula_reference", sheet="数据", addresses="E2",
                expected_reference="A2:B5",
            )
        )
