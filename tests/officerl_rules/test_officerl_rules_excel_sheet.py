from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import sheet as sheet_rules
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


class ExcelSheetCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        body: str,
        *,
        sheet_name: str = "北京",
        defined_names: str = "",
        other_sheets: tuple[str, ...] = (),
        book_views: str = "",
        theme: str = "",
        table: str = "",
        styles: str = "",
    ) -> OpenXmlPackage:
        """A workbook whose first worksheet is whatever body states.

        ``other_sheets`` names empty worksheets after it, ``book_views`` is
        the body of the workbook's ``bookViews``, ``theme`` the theme part
        the workbook relates to, ``table`` a table part the first
        worksheet relates to, and ``styles`` the workbook's styles part.
        """
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        names = (sheet_name, *other_sheets)
        entries = "".join(
            f'<sheet name="{name}" sheetId="{index}" r:id="rId{index}"/>'
            for index, name in enumerate(names, start=1)
        )
        rels = "".join(
            f'<Relationship Id="rId{index}" Type="{WORKSHEET_TYPE}" '
            f'Target="worksheets/sheet{index}.xml"/>'
            for index in range(1, len(names) + 1)
        )
        if theme:
            rels += f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>'
        if styles:
            rels += f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>'
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">'
                f'{f"<bookViews>{book_views}</bookViews>" if book_views else ""}'
                f"<sheets>{entries}</sheets>"
                f'{f"<definedNames>{defined_names}</definedNames>" if defined_names else ""}'
                "</workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">{rels}</Relationships>',
            )
            for index, _ in enumerate(names, start=1):
                archive.writestr(
                    f"xl/worksheets/sheet{index}.xml",
                    f'<worksheet xmlns="{S}" xmlns:r="{R}">'
                    f'{body if index == 1 else "<sheetData/>"}</worksheet>',
                )
            if theme:
                archive.writestr("xl/theme/theme1.xml", theme)
            if styles:
                archive.writestr("xl/styles.xml", styles)
            if table:
                archive.writestr("xl/tables/table1.xml", table)
                archive.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    f'<Relationships xmlns="{RELATIONSHIPS}">'
                    f'<Relationship Id="rIdTable" Type="{R}/table" '
                    'Target="../tables/table1.xml"/></Relationships>',
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class FitToWidthTests(ExcelSheetCase):
    def book(self, properties: str, setup: str) -> OpenXmlPackage:
        return self.workbook(
            f"<sheetPr>{properties}</sheetPr><sheetData/>"
            f'{f"<pageSetup {setup}/>" if setup else ""}'
        )

    def test_scaling_to_one_page_wide_takes_both_settings(self) -> None:
        self.assertTrue(
            self.check(
                self.book('<pageSetUpPr fitToPage="1"/>', 'fitToWidth="1"'),
                "excel_fit_to_width",
                sheet="北京",
                expected_pages=1,
            )
        )

    def test_a_page_setup_stating_no_width_is_one_page_wide(self) -> None:
        book = self.book('<pageSetUpPr fitToPage="1"/>', 'fitToHeight="0"')
        self.assertTrue(
            self.check(book, "excel_fit_to_width", sheet="北京", expected_pages=1)
        )
        self.assertFalse(
            self.check(book, "excel_fit_to_width", sheet="北京", expected_pages=2)
        )

    def test_a_worksheet_not_set_up_to_scale_does_not_fit(self) -> None:
        self.assertFalse(
            self.check(
                self.book("", 'fitToWidth="1"'),
                "excel_fit_to_width",
                sheet="北京",
                expected_pages=1,
            )
        )

    def test_a_page_count_the_task_does_not_state_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book('<pageSetUpPr fitToPage="1"/>', 'fitToWidth="1"'),
                "excel_fit_to_width",
                sheet="北京",
                expected_pages=0,
            )
        )


def value_cell(reference: str, value: str = "1", *, hidden_row: bool = False) -> str:
    """One row holding one numeric cell, hidden or not."""
    row = int("".join(char for char in reference if char.isdigit()))
    hidden = ' hidden="1"' if hidden_row else ""
    return f'<row r="{row}"{hidden}><c r="{reference}"><v>{value}</v></c></row>'


class PageMarginTests(ExcelSheetCase):
    def book(self, margins: str) -> OpenXmlPackage:
        return self.workbook(f"<sheetData/>{margins}")

    def test_a_margin_is_compared_in_the_unit_the_task_states(self) -> None:
        book = self.book(
            '<pageMargins left="0.7874015748031497" right="0.5" top="1" bottom="1" '
            'header="0.3" footer="0.3"/>'
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_margin",
                sheet="北京",
                side="left",
                expected_margin=2.0,
                unit="centimeters",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_margin",
                sheet="北京",
                side="right",
                expected_margin=0.5,
                unit="inches",
            )
        )

    def test_each_side_is_read_off_its_own_attribute(self) -> None:
        book = self.book(
            '<pageMargins left="0.5" right="0.75" top="1" bottom="1.25" '
            'header="0.3" footer="0.3"/>'
        )
        self.assertFalse(
            self.check(
                book,
                "excel_page_margin",
                sheet="北京",
                side="top",
                expected_margin=1.25,
                unit="inches",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_margin",
                sheet="北京",
                side="bottom",
                expected_margin=1.25,
                unit="inches",
            )
        )

    def test_a_worksheet_with_no_page_margins_states_none(self) -> None:
        self.assertFalse(
            self.check(
                self.book(""),
                "excel_page_margin",
                sheet="北京",
                side="left",
                expected_margin=0.5,
                unit="inches",
            )
        )

    def test_the_header_margin_is_not_one_of_the_four_sides(self) -> None:
        self.assertFalse(
            self.check(
                self.book('<pageMargins left="0.5" header="0.3"/>'),
                "excel_page_margin",
                sheet="北京",
                side="header",
                expected_margin=0.3,
                unit="inches",
            )
        )


class PrintOptionTests(ExcelSheetCase):
    def test_each_option_is_read_off_its_own_attribute(self) -> None:
        book = self.workbook(
            '<sheetData/><printOptions gridLines="1" headings="0"/>'
        )
        for option, enabled in (("grid_lines", True), ("headings", False)):
            with self.subTest(option=option):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_print_option",
                        sheet="北京",
                        option=option,
                        expected_enabled=enabled,
                    )
                )

    def test_a_worksheet_with_no_print_options_has_them_all_off(self) -> None:
        book = self.workbook("<sheetData/>")
        self.assertTrue(
            self.check(
                book,
                "excel_print_option",
                sheet="北京",
                option="vertical_centered",
                expected_enabled=False,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_print_option",
                sheet="北京",
                option="vertical_centered",
                expected_enabled=True,
            )
        )

    def test_horizontal_centering_is_not_one_of_the_options(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook('<sheetData/><printOptions horizontalCentered="1"/>'),
                "excel_print_option",
                sheet="北京",
                option="horizontal_centered",
                expected_enabled=True,
            )
        )

class SheetViewTests(ExcelSheetCase):
    def book(self, view: str) -> OpenXmlPackage:
        return self.workbook(f"<sheetViews>{view}</sheetViews><sheetData/>")

    def test_each_option_is_read_off_its_own_attribute(self) -> None:
        book = self.book('<sheetView showRowColHeaders="0" showFormulas="1"/>')
        for option, visible in (("row_col_headers", False), ("formulas", True)):
            with self.subTest(option=option):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_sheet_view_option",
                        sheet="北京",
                        option=option,
                        expected_visible=visible,
                    )
                )

    def test_the_options_do_not_share_one_default(self) -> None:
        book = self.book("<sheetView/>")
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_view_option",
                sheet="北京",
                option="row_col_headers",
                expected_visible=True,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_view_option",
                sheet="北京",
                option="formulas",
                expected_visible=False,
            )
        )

    def test_the_view_kind_defaults_to_normal(self) -> None:
        self.assertTrue(
            self.check(
                self.book("<sheetView/>"),
                "excel_sheet_view_kind",
                sheet="北京",
                expected_view="normal",
            )
        )
        self.assertTrue(
            self.check(
                self.book('<sheetView view="pageBreakPreview"/>'),
                "excel_sheet_view_kind",
                sheet="北京",
                expected_view="pageBreakPreview",
            )
        )

    def test_the_zoom_defaults_to_a_hundred_percent(self) -> None:
        self.assertTrue(
            self.check(
                self.book("<sheetView/>"),
                "excel_sheet_zoom_scale",
                sheet="北京",
                expected_percent=100,
            )
        )
        book = self.book('<sheetView zoomScale="85"/>')
        self.assertTrue(
            self.check(book, "excel_sheet_zoom_scale", sheet="北京", expected_percent=85)
        )
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_zoom_scale",
                sheet="北京",
                expected_percent=100,
                scale_comparison="less_than",
            )
        )

    def test_a_view_of_a_window_that_does_not_open_is_not_read(self) -> None:
        # openpyxl appends a second view naming workbook window 1, which the
        # workbook does not have: neither application shows it.
        book = self.book(
            '<sheetView workbookViewId="0"/>'
            '<sheetView showGridLines="0" showRowColHeaders="0" zoomScale="85" '
            'view="pageBreakPreview" workbookViewId="1"/>'
        )
        for visible in (False, True):
            with self.subTest(visible=visible):
                self.assertEqual(
                    self.check(book, "excel_gridlines", sheet="北京", expected_visible=visible),
                    visible,
                )
                self.assertEqual(
                    self.check(
                        book,
                        "excel_sheet_view_option",
                        sheet="北京",
                        option="row_col_headers",
                        expected_visible=visible,
                    ),
                    visible,
                )
        self.assertFalse(
            self.check(book, "excel_sheet_zoom_scale", sheet="北京", expected_percent=85)
        )
        self.assertFalse(
            self.check(book, "excel_sheet_view_kind", sheet="北京", expected_view="pageBreakPreview")
        )
        self.assertTrue(
            self.check(book, "excel_sheet_view_kind", sheet="北京", expected_view="normal")
        )

    def test_views_excel_and_libreoffice_read_differently_answer_neither_way(self) -> None:
        # LibreOffice reads the first view, Excel the one of the first window.
        book = self.book(
            '<sheetView showGridLines="0" zoomScale="85" workbookViewId="1"/>'
            '<sheetView workbookViewId="0"/>'
        )
        for visible in (False, True):
            with self.subTest(visible=visible):
                self.assertFalse(
                    self.check(book, "excel_gridlines", sheet="北京", expected_visible=visible)
                )
        self.assertFalse(
            self.check(book, "excel_sheet_zoom_scale", sheet="北京", expected_percent=85)
        )
        self.assertFalse(
            self.check(
                book,
                "excel_sheet_zoom_scale",
                sheet="北京",
                expected_percent=85,
                scale_comparison="not_equals",
            )
        )


class PrintAreaTests(ExcelSheetCase):
    def book(self, defined_names: str) -> OpenXmlPackage:
        self._count += 1
        path = self.root / f"names{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="北京" sheetId="1" r:id="rId1"/>'
                '<sheet name="上海" sheetId="2" r:id="rId2"/>'
                f"</sheets><definedNames>{defined_names}</definedNames></workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{WORKSHEET_TYPE}" Target="worksheets/sheet2.xml"/>'
                "</Relationships>",
            )
            for index in (1, 2):
                archive.writestr(
                    f"xl/worksheets/sheet{index}.xml",
                    f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/></worksheet>',
                )
        return OpenXmlPackage(path)

    def test_the_print_area_is_scoped_to_its_own_sheet(self) -> None:
        book = self.book(
            '<definedName name="_xlnm.Print_Area" localSheetId="0">北京!$A$1:$F$20</definedName>'
        )
        self.assertTrue(
            self.check(book, "excel_print_area", sheet="北京", expected_range="A1:F20")
        )
        self.assertFalse(
            self.check(book, "excel_print_area", sheet="上海", expected_range="A1:F20")
        )

    def test_one_of_several_printed_ranges_answers(self) -> None:
        book = self.book(
            '<definedName name="_xlnm.Print_Area" localSheetId="0">'
            "北京!$A$1:$F$20,北京!$H$1:$J$5</definedName>"
        )
        self.assertTrue(
            self.check(book, "excel_print_area", sheet="北京", expected_range="H1:J5")
        )

    def test_print_titles_tell_rows_and_columns_apart(self) -> None:
        book = self.book(
            '<definedName name="_xlnm.Print_Titles" localSheetId="0">'
            "北京!$A:$B,北京!$1:$2</definedName>"
        )
        self.assertTrue(
            self.check(
                book, "excel_print_title_columns", sheet="北京", expected_columns="A:B"
            )
        )
        self.assertTrue(
            self.check(
                book, "excel_print_title_rows", sheet="北京", expected_rows="1:2"
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_print_title_columns", sheet="北京", expected_columns="1:2"
            )
        )

    def test_a_workbook_with_no_such_name_matches_nothing(self) -> None:
        book = self.book("")
        self.assertFalse(
            self.check(book, "excel_print_area", sheet="北京", expected_range="A1:F20")
        )

class PageBreakTests(ExcelSheetCase):
    def test_only_a_manual_page_break_is_read(self) -> None:
        book = self.workbook(
            '<sheetData/><rowBreaks count="2">'
            '<brk id="20" man="1" max="16383"/><brk id="40" max="16383"/>'
            "</rowBreaks>"
        )
        self.assertTrue(
            self.check(
                book, "excel_page_break", sheet="北京", axis="row", expected_position=21
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_break",
                sheet="北京",
                axis="row",
                expected_position=41,
                expected_present=False,
            )
        )

    def test_a_break_is_recorded_on_the_last_row_of_the_page_before(self) -> None:
        # What Excel, LibreOffice and openpyxl write for a page starting at row 18.
        book = self.workbook('<sheetData/><rowBreaks count="1"><brk id="17" man="1" max="16383"/></rowBreaks>')
        self.assertTrue(
            self.check(book, "excel_page_break", sheet="北京", axis="row", expected_position=18)
        )
        self.assertFalse(
            self.check(book, "excel_page_break", sheet="北京", axis="row", expected_position=17)
        )
        low = self.workbook('<sheetData/><rowBreaks count="1"><brk id="18" man="1" max="16383"/></rowBreaks>')
        self.assertFalse(
            self.check(low, "excel_page_break", sheet="北京", axis="row", expected_position=18)
        )

    def test_each_axis_has_its_own_list(self) -> None:
        book = self.workbook(
            '<sheetData/><colBreaks count="1"><brk id="5" man="1"/></colBreaks>'
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_break",
                sheet="北京",
                axis="column",
                expected_position=6,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_page_break",
                sheet="北京",
                axis="row",
                expected_position=6,
                expected_present=False,
            )
        )

class DefinedNameTests(ExcelSheetCase):
    def test_a_formula_bar_spelling_names_the_stored_range(self) -> None:
        doc = self.workbook(
            "<sheetData/>",
            sheet_name="Release Tracker",
            defined_names=(
                "<definedName name=\"ReleaseWindow\">'Release Tracker'!$E$6:$E$17</definedName>"
            ),
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_defined_name",
                expected_name="ReleaseWindow",
                expected_formula="='Release Tracker'!$E$6:$E$17",
            )
        )

    def test_a_longer_range_is_another_range(self) -> None:
        doc = self.workbook(
            "<sheetData/>",
            sheet_name="Release Tracker",
            defined_names=(
                "<definedName name=\"ReleaseWindow\">'Release Tracker'!$E$6:$E$170</definedName>"
            ),
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_defined_name",
                expected_name="ReleaseWindow",
                expected_formula="'Release Tracker'!$E$6:$E$17",
            )
        )


class HeaderFooterTests(ExcelSheetCase):
    def book(self, switches: str, parts: str) -> OpenXmlPackage:
        return self.workbook(
            f"<sheetData/><headerFooter{switches}><oddFooter/>{parts}</headerFooter>",
            sheet_name="Campaign Dashboard",
        )

    def test_a_first_page_footer_prints_only_when_the_first_page_differs(self) -> None:
        part = "<firstFooter>&amp;CCommunity Amplification Tracker</firstFooter>"
        stated = {"sheet": "Campaign Dashboard", "part": "footer", "expected_text": "Community Amplification Tracker"}
        self.assertFalse(self.check(self.book("", part), "excel_header_footer", **stated))
        self.assertTrue(
            self.check(self.book(' differentFirst="1"', part), "excel_header_footer", **stated)
        )

    def test_an_even_page_footer_prints_only_when_even_pages_differ(self) -> None:
        part = "<evenFooter>&amp;CCommunity Amplification Tracker</evenFooter>"
        stated = {"sheet": "Campaign Dashboard", "part": "footer", "expected_text": "Community Amplification Tracker"}
        self.assertFalse(self.check(self.book(' differentFirst="1"', part), "excel_header_footer", **stated))
        self.assertTrue(
            self.check(self.book(' differentOddEven="true"', part), "excel_header_footer", **stated)
        )

    def test_the_odd_footer_prints_on_every_page(self) -> None:
        doc = self.workbook(
            "<sheetData/><headerFooter><oddFooter>&amp;LPrivate family archive</oddFooter></headerFooter>"
        )
        self.assertTrue(
            self.check(doc, "excel_header_footer", sheet="北京", part="footer", expected_text="Private family archive")
        )

    def footer(self, stored: str) -> OpenXmlPackage:
        return self.workbook(f"<sheetData/><headerFooter><oddFooter>{stored}</oddFooter></headerFooter>")

    def test_a_section_ends_where_the_next_one_starts(self) -> None:
        doc = self.footer(
            "&amp;LInternal Planning Copy&amp;CRev 04 | Custom Molding Capability Review"
            "&amp;RPage &amp;P of &amp;N"
        )
        stated = {"sheet": "北京", "part": "footer"}
        self.assertTrue(
            self.check(doc, "excel_header_footer", **stated, expected_text="Custom Molding Capability Review")
        )
        self.assertTrue(self.check(doc, "excel_header_footer", **stated, expected_text="Page &P of &N"))
        # The left and centre sections print apart, so no phrase runs across them.
        self.assertFalse(
            self.check(doc, "excel_header_footer", **stated, expected_text="Internal Planning Copy Rev 04")
        )

    def test_formatting_codes_print_nothing(self) -> None:
        doc = self.footer(
            '&amp;C&amp;"Arial,Bold"&amp;14&amp;KFF0000Quarterly &amp;K04+000&amp;B&amp;UReview'
        )
        self.assertTrue(
            self.check(doc, "excel_header_footer", sheet="北京", part="footer", expected_text="Quarterly Review")
        )

    def test_an_ampersand_prints_only_when_doubled(self) -> None:
        stated = {"sheet": "北京", "part": "footer", "expected_text": "Rights & Poetics"}
        self.assertTrue(self.check(self.footer("&amp;CRights &amp;&amp; Poetics"), "excel_header_footer", **stated))
        # A lone & starts a code the applications do not know, and it prints nothing.
        self.assertFalse(self.check(self.footer("&amp;CRights &amp; Poetics"), "excel_header_footer", **stated))

    def test_a_section_started_again_carries_on(self) -> None:
        doc = self.footer("&amp;LDraft&amp;CPlan&amp;L for review")
        self.assertTrue(
            self.check(doc, "excel_header_footer", sheet="北京", part="footer", expected_text="Draft for review")
        )


class FrozenPaneTests(ExcelSheetCase):
    def book(self, pane: str) -> OpenXmlPackage:
        return self.workbook(
            f"<sheetViews><sheetView>{pane}</sheetView></sheetViews><sheetData/>",
            sheet_name="Coverage Log",
        )

    def test_a_top_left_cell_asks_for_the_rows_and_columns_it_implies(self) -> None:
        stated = {"sheet": "Coverage Log", "expected_state": "frozen", "expected_top_left_cell": "A6"}
        # The scroll position moved to A6 while the freeze stayed below row 1.
        scrolled = self.book('<pane ySplit="1" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>')
        self.assertFalse(self.check(scrolled, "excel_frozen_pane", **stated))
        frozen = self.book('<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>')
        self.assertTrue(self.check(frozen, "excel_frozen_pane", **stated))

    def test_an_omitted_split_freezes_nothing_on_that_axis(self) -> None:
        doc = self.book('<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/>')
        self.assertTrue(
            self.check(doc, "excel_frozen_pane", sheet="Coverage Log", expected_top_left_cell="B1")
        )
        self.assertFalse(
            self.check(doc, "excel_frozen_pane", sheet="Coverage Log", expected_top_left_cell="B2")
        )

    def test_a_stated_split_is_not_overridden_by_the_cell(self) -> None:
        doc = self.book('<pane xSplit="2" ySplit="1" topLeftCell="C4" state="frozen"/>')
        self.assertTrue(
            self.check(
                doc, "excel_frozen_pane", sheet="Coverage Log",
                expected_y_split=1, expected_top_left_cell="C4",
            )
        )

    def test_a_frozen_pane_scrolled_down_still_freezes_what_its_cell_implies(self) -> None:
        # Frozen above row 6, the lower pane scrolled on to row 20.
        doc = self.book('<pane ySplit="5" topLeftCell="A20" activePane="bottomLeft" state="frozen"/>')
        self.assertTrue(
            self.check(
                doc, "excel_frozen_pane", sheet="Coverage Log",
                expected_state="frozen", expected_top_left_cell="A6",
            )
        )

    def test_a_pane_without_a_state_is_split_and_a_frozen_split_is_frozen(self) -> None:
        split = self.book('<pane xSplit="2475" ySplit="1740" topLeftCell="C5" activePane="bottomRight"/>')
        self.assertTrue(self.check(split, "excel_frozen_pane", sheet="Coverage Log", expected_state="split"))
        self.assertFalse(self.check(split, "excel_frozen_pane", sheet="Coverage Log", expected_state="frozen"))
        frozen_split = self.book('<pane xSplit="1" ySplit="1" topLeftCell="B2" state="frozenSplit"/>')
        self.assertTrue(
            self.check(frozen_split, "excel_frozen_pane", sheet="Coverage Log", expected_state="frozen")
        )
        self.assertTrue(
            self.check(frozen_split, "excel_frozen_pane", sheet="Coverage Log", expected_top_left_cell="B2")
        )
        self.assertFalse(
            self.check(frozen_split, "excel_frozen_pane", sheet="Coverage Log", expected_state="split")
        )

    def test_a_pane_in_the_view_of_a_window_that_does_not_open_freezes_nothing(self) -> None:
        doc = self.workbook(
            '<sheetViews><sheetView workbookViewId="0"/>'
            '<sheetView workbookViewId="1"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView>'
            "</sheetViews><sheetData/>",
            sheet_name="Coverage Log",
        )
        self.assertFalse(
            self.check(doc, "excel_frozen_pane", sheet="Coverage Log", expected_top_left_cell="A2")
        )


class PrintScalingTests(ExcelSheetCase):
    def book(self, fit: str, setup: str) -> OpenXmlPackage:
        return self.workbook(
            f'<sheetPr><pageSetUpPr fitToPage="{fit}"/></sheetPr><sheetData/><pageSetup {setup}/>',
            sheet_name="Show Logistics",
        )

    def test_an_automatic_height_is_stored_as_zero_pages(self) -> None:
        # openpyxl's fitToHeight = 0, and Excel's Tall box cleared.
        self.assertTrue(
            self.check(
                self.book("1", 'fitToWidth="1" fitToHeight="0"'),
                "excel_page_setup_fit_to_height_absent",
                sheet="Show Logistics",
            )
        )

    def test_an_omitted_height_is_one_page_tall(self) -> None:
        self.assertFalse(
            self.check(
                self.book("1", 'orientation="landscape" fitToWidth="1"'),
                "excel_page_setup_fit_to_height_absent",
                sheet="Show Logistics",
            )
        )

    def test_page_counts_apply_only_while_fitting_to_pages(self) -> None:
        self.assertFalse(
            self.check(
                self.book("0", 'fitToWidth="1" fitToHeight="0"'),
                "excel_page_setup_fit_to_height_absent",
                sheet="Show Logistics",
            )
        )

    def test_a_scale_is_printed_only_while_not_fitting_to_pages(self) -> None:
        self.assertFalse(
            self.check(
                self.book("1", 'scale="90" fitToHeight="1" fitToWidth="1"'),
                "excel_page_setup_scale",
                sheet="Show Logistics",
                expected_scale=90,
            )
        )
        self.assertTrue(
            self.check(
                self.book("false", 'scale="90"'),
                "excel_page_setup_scale",
                sheet="Show Logistics",
                expected_scale=90,
            )
        )

    def test_a_scale_left_out_prints_at_one_hundred(self) -> None:
        # Excel writes no scale at 100%.
        for book in (
            self.book("0", 'orientation="portrait"'),
            self.workbook("<sheetData/>", sheet_name="Show Logistics"),
        ):
            with self.subTest():
                self.assertTrue(
                    self.check(
                        book, "excel_page_setup_scale", sheet="Show Logistics", expected_scale=100
                    )
                )
                self.assertFalse(
                    self.check(
                        book, "excel_page_setup_scale", sheet="Show Logistics", expected_scale=90
                    )
                )
        self.assertFalse(
            self.check(
                self.book("1", 'fitToWidth="1"'),
                "excel_page_setup_scale",
                sheet="Show Logistics",
                expected_scale=100,
            )
        )


class PageOrientationTests(ExcelSheetCase):
    def test_an_orientation_left_out_or_default_prints_portrait(self) -> None:
        for body in (
            "<sheetData/>",
            '<sheetData/><pageSetup paperSize="9"/>',
            '<sheetData/><pageSetup orientation="default"/>',
            '<sheetData/><pageSetup orientation="portrait"/>',
        ):
            with self.subTest(body=body):
                book = self.workbook(body)
                self.assertTrue(
                    self.check(
                        book, "excel_worksheet_page_orientation", sheet="北京",
                        expected_orientation="portrait",
                    )
                )
                self.assertFalse(
                    self.check(
                        book, "excel_worksheet_page_orientation", sheet="北京",
                        expected_orientation="landscape",
                    )
                )
        landscape = self.workbook('<sheetData/><pageSetup orientation="landscape"/>')
        self.assertTrue(
            self.check(
                landscape, "excel_worksheet_page_orientation", sheet="北京",
                expected_orientation="landscape",
            )
        )
        self.assertFalse(
            self.check(
                landscape, "excel_worksheet_page_orientation", sheet="北京",
                expected_orientation="portrait",
            )
        )


class PaperSizeTests(ExcelSheetCase):
    def test_a_page_setup_leaving_out_the_paper_prints_on_letter(self) -> None:
        # paperSize defaults to 1, Letter, which is how Excel and LibreOffice read it.
        book = self.workbook('<sheetData/><pageSetup orientation="portrait"/>')
        self.assertTrue(self.check(book, "excel_paper_size", sheet="北京", expected_paper_size=1))
        self.assertFalse(self.check(book, "excel_paper_size", sheet="北京", expected_paper_size=9))
        a4 = self.workbook('<sheetData/><pageSetup paperSize="9"/>')
        self.assertTrue(self.check(a4, "excel_paper_size", sheet="北京", expected_paper_size=9))
        self.assertFalse(self.check(a4, "excel_paper_size", sheet="北京", expected_paper_size=1))

    def test_a_worksheet_with_no_page_setup_states_no_paper(self) -> None:
        book = self.workbook("<sheetData/>")
        for size in (1, 9):
            with self.subTest(size=size):
                self.assertFalse(self.check(book, "excel_paper_size", sheet="北京", expected_paper_size=size))


class SortConditionTests(ExcelSheetCase):
    COSTS = (300, 900, 100, 700, 500)

    def book(self, costs: tuple[object, ...], state: str) -> OpenXmlPackage:
        """Rows 2 to 6 of columns A (a name) and H (a cost) under a header row, and one sort state."""
        rows = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>M{index}</t></is></c>'
            + (f'<c r="H{index}"><v>{cost}</v></c>' if cost is not None else "")
            + "</row>"
            for index, cost in enumerate(costs, start=2)
        )
        return self.workbook(
            '<sheetData><row r="1"><c r="H1" t="inlineStr"><is><t>Estimated trip cost</t></is></c></row>'
            f'{rows}</sheetData><autoFilter ref="A1:H6">{state}</autoFilter>',
            sheet_name="Match Planner",
        )

    STATE = '<sortState ref="A2:H6"><sortCondition descending="1" ref="H2:H6"/></sortState>'
    TWO_KEYS = (
        '<sortState ref="A2:H6"><sortCondition ref="A2:A6"/>'
        '<sortCondition descending="1" ref="H2:H6"/></sortState>'
    )

    def test_a_sort_state_over_unsorted_rows_is_not_a_sort(self) -> None:
        # openpyxl's add_sort_condition records the sort and moves no row.
        self.assertFalse(
            self.check(
                self.book(self.COSTS, self.STATE), "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="A2:H6", expected_descending=True,
            )
        )

    def test_rows_in_the_stated_order_are_sorted(self) -> None:
        ordered = tuple(sorted(self.COSTS, reverse=True))
        doc = self.book(ordered, self.STATE)
        self.assertTrue(
            self.check(
                doc, "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6|A2:H6", expected_descending=True,
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6|A2:H6", expected_descending=False,
            )
        )

    def test_a_statement_naming_no_key_column_is_unreadable(self) -> None:
        # Only a record names the key of a whole range, and a LibreOffice sort writes none.
        doc = self.book(tuple(sorted(self.COSTS, reverse=True)), self.STATE)
        for descending in (True, False):
            with self.subTest(descending=descending):
                self.assertFalse(
                    self.check(
                        doc, "excel_sheet_sort_condition",
                        sheet="Match Planner", expected_refs="A1:H6|A2:H6", expected_descending=descending,
                    )
                )

    def test_key_position_names_which_key_of_a_multi_level_sort(self) -> None:
        doc = self.book(self.COSTS, self.TWO_KEYS)  # the names M2..M6 already ascend, so the sort holds

        def keyed(refs: str, descending: bool, position: int) -> bool:
            return self.check(
                doc, "excel_sheet_sort_condition", sheet="Match Planner",
                expected_refs=refs, expected_descending=descending, key_position=position,
            )

        self.assertTrue(keyed("A2:A6", False, 1))
        self.assertTrue(keyed("H2:H6", True, 2))
        self.assertFalse(keyed("H2:H6", True, 1))
        self.assertFalse(keyed("A2:A6", False, 2))

    def test_blank_keys_sort_last_either_way(self) -> None:
        self.assertTrue(
            self.check(
                self.book((900, 500, 100, None, None), self.STATE), "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6", expected_descending=True,
            )
        )
        self.assertFalse(
            self.check(
                self.book((None, 900, 500, 100, None), self.STATE), "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6", expected_descending=True,
            )
        )

    def test_a_named_key_column_has_to_be_the_one_sorted_by(self) -> None:
        # Sorted by column A while the task names column H as the key.
        by_name = '<sortState ref="A1:H6"><sortCondition ref="A2:A6"/></sortState>'
        doc = self.book(self.COSTS, by_name)
        self.assertTrue(
            self.check(
                doc, "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="A2:A6|A1:H6", expected_descending=False,
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6|A1:H6", expected_descending=False,
            )
        )

    def test_a_condition_spanning_the_header_row_reads_the_same_column(self) -> None:
        state = '<sortState ref="A1:H6"><sortCondition descending="1" ref="H2:H6"/></sortState>'
        self.assertTrue(
            self.check(
                self.book(tuple(sorted(self.COSTS, reverse=True)), state), "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H6|A1:H6", expected_descending=True,
            )
        )

    def table_book(self, costs: tuple[object, ...], sheet_state: str, table_state: str) -> OpenXmlPackage:
        """The rows of :meth:`book` as table ``Costs`` over A1:H6, with a sort record on either side."""
        rows = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>M{index}</t></is></c>'
            f'<c r="H{index}"><v>{cost}</v></c></row>'
            for index, cost in enumerate(costs, start=2)
        )
        return self.workbook(
            f"<sheetData>{rows}</sheetData>{sheet_state}"
            '<tableParts count="1"><tablePart r:id="rIdTable"/></tableParts>',
            sheet_name="Match Planner",
            table=(
                f'<table xmlns="{S}" id="1" name="Costs" displayName="Costs" ref="A1:H6">'
                f'<autoFilter ref="A1:H6">{table_state}</autoFilter></table>'
            ),
        )

    def test_a_table_sort_is_read_off_the_table_part(self) -> None:
        # The names already ascend, so only the record says amount is the second key.
        for expected_refs in ("H2:H6", "H2:H6|A1:H6"):
            with self.subTest(expected_refs=expected_refs):
                self.assertTrue(
                    self.check(
                        self.table_book(self.COSTS, "", self.TWO_KEYS), "excel_sheet_sort_condition",
                        sheet="Match Planner", expected_refs=expected_refs, expected_descending=True,
                        key_position=2,
                    )
                )

    def test_a_worksheet_record_over_a_table_does_not_count(self) -> None:
        # Excel keeps a table's sort in the table part and discards a worksheet copy over it.
        state = self.TWO_KEYS
        for sheet_state in (state, f'<autoFilter ref="A1:H6">{state}</autoFilter>'):
            with self.subTest(sheet_state=sheet_state):
                self.assertFalse(
                    self.check(
                        self.table_book(self.COSTS, sheet_state, ""), "excel_sheet_sort_condition",
                        sheet="Match Planner", expected_refs="H2:H6", expected_descending=True,
                        key_position=2,
                    )
                )

    def test_a_constant_column_cannot_impersonate_the_first_sort_key(self) -> None:
        # A sort is stable: sorting by a column whose values are all the same
        # leaves the rows exactly as they were, so the column is no evidence of
        # a sort by it. Here column B is the real descending key and column A is
        # one repeated value; A must not pass as the first key, in either
        # direction, though B does.
        body = rows_of(
            ("Team", "Cost"),
            ("X", 900), ("X", 700), ("X", 500), ("X", 300), ("X", 100),
        )
        doc = self.workbook(body, sheet_name="Match Planner")
        for descending in (True, False):
            with self.subTest(descending=descending):
                self.assertFalse(
                    self.check(
                        doc, "excel_sheet_sort_condition", sheet="Match Planner",
                        expected_refs="A2:A6", expected_descending=descending, key_position=1,
                    )
                )
        self.assertTrue(
            self.check(
                doc, "excel_sheet_sort_condition", sheet="Match Planner",
                expected_refs="B2:B6", expected_descending=True, key_position=1,
            )
        )

    def sorted_check(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, **params: object) -> bool:
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_sheet_sort_condition")
        rule = RuleDefinition(
            "excel_sheet_sort_condition", {"sheet": "Match Planner", **params}, id="t", error_message="t"
        )
        return spec.evaluate(doc, rule, SeedContext(seed))

    def planner(self, *records: tuple[object, ...]) -> OpenXmlPackage:
        return self.workbook(rows_of(("Name", "Cost"), *records), sheet_name="Match Planner")

    START = (("M2", 300), ("M3", 900), ("M4", 100), ("M5", 700), ("M6", 500))

    def test_rows_in_key_order_are_sorted_without_a_record(self) -> None:
        # LibreOffice sorts a range, and openpyxl or pandas reorder rows, without writing a sortState.
        seed = self.planner(*self.START)
        ordered = self.planner(*sorted(self.START, key=lambda record: -record[1]))
        self.assertTrue(
            self.sorted_check(ordered, seed, expected_refs="B2:B6|A1:B6", expected_descending=True)
        )
        self.assertTrue(self.sorted_check(ordered, None, expected_refs="B2:B6", expected_descending=True))
        self.assertFalse(self.sorted_check(ordered, seed, expected_refs="B2:B6", expected_descending=False))
        self.assertFalse(self.sorted_check(seed, seed, expected_refs="B2:B6", expected_descending=True))
        # Without a key column the rows do not say which column they were sorted by.
        for descending in (True, False):
            self.assertFalse(self.sorted_check(ordered, seed, expected_refs="A1:B6", expected_descending=descending))

    def test_a_key_column_reordered_on_its_own_is_not_a_sort(self) -> None:
        # Moving whole rows keeps each name beside its cost; rewriting the costs leaves rows the seed never had.
        seed = self.planner(*self.START)
        rewritten = self.planner(("M2", 900), ("M3", 700), ("M4", 500), ("M5", 300), ("M6", 100))
        self.assertFalse(self.sorted_check(rewritten, seed, expected_refs="B2:B6", expected_descending=True))
        self.assertTrue(self.sorted_check(rewritten, None, expected_refs="B2:B6", expected_descending=True))

    def test_a_renamed_worksheet_is_matched_with_the_seed_sheet_of_its_old_name(self) -> None:
        # The task also renames Match Planner, so sheet offers both names; the seed answers only to the old one.
        seed = self.planner(*self.START)
        ordered = sorted(self.START, key=lambda record: -record[1])
        renamed = self.workbook(rows_of(("Name", "Cost"), *ordered), sheet_name="赛程")
        rewritten = self.workbook(
            rows_of(("Name", "Cost"), ("M2", 900), ("M3", 700), ("M4", 500), ("M5", 300), ("M6", 100)),
            sheet_name="赛程",
        )
        both = "Match Planner|赛程"
        self.assertTrue(self.sorted_check(renamed, seed, sheet=both, expected_refs="B2:B6", expected_descending=True))
        self.assertFalse(self.sorted_check(rewritten, seed, sheet=both, expected_refs="B2:B6", expected_descending=True))

    def test_chinese_text_sorts_in_pinyin_or_radical_stroke_order(self) -> None:
        # Pinyin is a Chinese locale's order; radical and stroke count, which these
        # characters' code points follow, is LibreOffice's order in any other locale.
        pinyin = ("北京", "广州", "杭州", "上海", "深圳")

        def book(names: tuple[str, ...], tail: str = "") -> OpenXmlPackage:
            data = rows_of(("城市", "序号"), *((name, pinyin.index(name)) for name in names))
            return self.workbook(data + tail, sheet_name="Match Planner")

        start = book(tuple(reversed(pinyin)))
        for order in (pinyin, tuple(sorted(pinyin))):
            with self.subTest(order=order):
                self.assertTrue(self.sorted_check(book(order), start, expected_refs="A2:A6", expected_descending=False))
        self.assertFalse(
            self.sorted_check(book(("上海", "北京", "深圳", "广州", "杭州")), start, expected_refs="A2:A6", expected_descending=False)
        )
        # A sort record is read in the same orders.
        recorded = book(pinyin, '<sortState ref="A2:B6"><sortCondition ref="A2:A6"/></sortState>')
        self.assertTrue(self.sorted_check(recorded, None, expected_refs="A2:A6|A2:B6", expected_descending=False))

    def test_a_later_key_orders_the_rows_an_earlier_one_leaves_tied(self) -> None:
        # Sorted by department, then by amount descending, with no record.
        start = self.workbook(
            rows_of(("Dept", "Amount"), ("B", 1), ("A", 5), ("B", 9), ("A", 2), ("B", 4)),
            sheet_name="Match Planner",
        )
        two_keys = self.workbook(
            rows_of(("Dept", "Amount"), ("A", 5), ("A", 2), ("B", 9), ("B", 4), ("B", 1)),
            sheet_name="Match Planner",
        )
        self.assertTrue(
            self.sorted_check(two_keys, start, expected_refs="B2:B6", expected_descending=True, key_position=2)
        )
        self.assertTrue(self.sorted_check(two_keys, start, expected_refs="A2:A6", expected_descending=False, key_position=1))
        self.assertTrue(self.sorted_check(two_keys, start, expected_refs="B2:B6", expected_descending=True))
        self.assertFalse(
            self.sorted_check(two_keys, start, expected_refs="B2:B6", expected_descending=True, key_position=1)
        )
        self.assertFalse(
            self.sorted_check(two_keys, start, expected_refs="B2:B6", expected_descending=False, key_position=2)
        )

    def test_a_key_saved_without_its_computed_value_leaves_the_sort_unconfirmed(self) -> None:
        doc = self.workbook(
            '<sheetData><row r="2"><c r="H2"><f>1+1</f></c></row><row r="3"><c r="H3"><v>1</v></c></row>'
            '</sheetData><sortState ref="H2:H3"><sortCondition descending="1" ref="H2:H3"/></sortState>',
            sheet_name="Match Planner",
        )
        self.assertFalse(
            self.check(
                doc, "excel_sheet_sort_condition",
                sheet="Match Planner", expected_refs="H2:H3", expected_descending=True,
            )
        )

    def test_a_seed_formula_saved_without_its_result_is_matched_on_the_other_cells(self) -> None:
        # The submission is read recalculated and the seed as openpyxl wrote it, its formulas
        # with an empty <v/>: the formula column is derived from the row and left out of the match.
        def ledger(records: tuple[tuple[str, int, int], ...], computed: bool) -> OpenXmlPackage:
            rows = '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c></row>' + "".join(
                f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{item}</t></is></c>'
                f'<c r="B{index}"><v>{quantity}</v></c><c r="C{index}"><v>{price}</v></c>'
                f'<c r="D{index}"><f>B{index}*C{index}</f>'
                + (f"<v>{quantity * price}</v>" if computed else "<v></v>")
                + "</c></row>"
                for index, (item, quantity, price) in enumerate(records, start=2)
            )
            return self.workbook(f"<sheetData>{rows}</sheetData>", sheet_name="Match Planner")

        start = (("Seeds", 10, 68), ("Compost", 8, 45), ("Fuel", 12, 30))
        seed = ledger(start, computed=False)
        by_quantity = tuple(sorted(start, key=lambda record: record[1]))
        for refs in ("B2:B4", "A1:D4|B2:B4"):
            with self.subTest(refs=refs):
                self.assertTrue(
                    self.sorted_check(ledger(by_quantity, computed=True), seed, expected_refs=refs, expected_descending=False)
                )
        # The quantities reordered on their own still leave rows the seed never had.
        moved = (("Seeds", 8, 68), ("Compost", 10, 45), ("Fuel", 12, 30))
        self.assertFalse(
            self.sorted_check(ledger(moved, computed=True), seed, expected_refs="A1:D4|B2:B4", expected_descending=False)
        )
        # With only formula cells to compare, nothing tells the rows apart.
        only_formulas = self.workbook(
            "<sheetData>" + "".join(f'<row r="{row}"><c r="A{row}"><f>ROW()</f><v></v></c></row>' for row in (2, 3)) + "</sheetData>",
            sheet_name="Match Planner",
        )
        computed = self.workbook(
            "<sheetData>" + "".join(f'<row r="{row}"><c r="A{row}"><f>ROW()</f><v>{row}</v></c></row>' for row in (2, 3)) + "</sheetData>",
            sheet_name="Match Planner",
        )
        self.assertFalse(self.sorted_check(computed, only_formulas, expected_refs="A2:A3", expected_descending=False))

    def test_the_sort_record_is_read_from_the_submission_as_saved(self) -> None:
        # The recalculated copy LibreOffice saves keys the condition on column H as column A;
        # the record the submission was saved with names column H. The names already ascend,
        # so only the record says amount is the second key.
        rewritten = (
            '<sortState ref="A2:H6"><sortCondition ref="A2:A6"/>'
            '<sortCondition descending="1" ref="A2:A6"/></sortState>'
        )
        submitted = self.book(self.COSTS, self.TWO_KEYS)
        recalculated = self.book(self.COSTS, rewritten)
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_sheet_sort_condition")
        context = SeedContext(None)
        context.result_path = Path(submitted.filename)
        for descending, verdict in ((True, True), (False, False)):
            with self.subTest(descending=descending):
                rule = RuleDefinition(
                    "excel_sheet_sort_condition",
                    {
                        "sheet": "Match Planner",
                        "expected_refs": "H2:H6",
                        "expected_descending": descending,
                        "key_position": 2,
                    },
                    id="t",
                    error_message="t",
                )
                self.assertIs(spec.evaluate(recalculated, rule, context), verdict)
        # Without the submitted file the given copy's record is read.
        self.assertFalse(
            self.sorted_check(recalculated, None, expected_refs="H2:H6", expected_descending=True, key_position=2)
        )


OFFICE_2013_THEME_ACCENTS = ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47")
FACET_THEME_ACCENTS = ("90C226", "54A021", "E6B91E", "E76618", "C42F1A", "918655")


def theme_part(name: str, accents: tuple[str, ...]) -> str:
    """A theme part naming itself and stating six accent colours."""
    slots = "".join(
        f'<a:accent{index}><a:srgbClr val="{value}"/></a:accent{index}>'
        for index, value in enumerate(accents, start=1)
    )
    return (
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        f'name="{name}"><a:themeElements><a:clrScheme name="{name}">{slots}'
        "</a:clrScheme></a:themeElements></a:theme>"
    )


class DefaultDimensionAndCalculationTests(ExcelSheetCase):
    def test_the_defaults_are_read_off_the_sheet_format(self) -> None:
        book = self.workbook(
            '<sheetFormatPr defaultRowHeight="18.75" defaultColWidth="9.5"/><sheetData/>'
        )
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_default_dimension",
                sheet="北京",
                dimension="row_height",
                expected_size=18.75,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_default_dimension",
                sheet="北京",
                dimension="column_width",
                expected_size=9.5,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_sheet_default_dimension",
                sheet="北京",
                dimension="row_height",
                expected_size=9.5,
            )
        )

    def test_a_default_row_height_is_compared_to_within_a_pixel(self) -> None:
        # LibreOffice writes a 22pt default back as the 21.75pt it draws.
        book = self.workbook('<sheetFormatPr defaultRowHeight="21.75"/><sheetData/>')
        self.assertTrue(
            self.check(
                book, "excel_sheet_default_dimension", sheet="北京",
                dimension="row_height", expected_size=22,
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_sheet_default_dimension", sheet="北京",
                dimension="row_height", expected_size=22.5,
            )
        )
        widths = self.workbook('<sheetFormatPr defaultColWidth="9.5"/><sheetData/>')
        self.assertFalse(
            self.check(
                widths, "excel_sheet_default_dimension", sheet="北京",
                dimension="column_width", expected_size=9.75,
            )
        )

    def test_a_default_width_is_compared_as_a_column_width_is(self) -> None:
        # LibreOffice, every column set to 1.46", the inch width nearest 19
        # characters, writes this default; 1.47" writes 19.07421875.
        widths = self.workbook('<sheetFormatPr defaultColWidth="18.94140625"/><sheetData/>')
        self.assertTrue(
            self.check(
                widths, "excel_sheet_default_dimension", sheet="北京",
                dimension="column_width", expected_size=19,
            )
        )
        self.assertFalse(
            self.check(
                widths, "excel_sheet_default_dimension", sheet="北京",
                dimension="column_width", expected_size=19.25,
            )
        )

    def test_a_sheet_stating_no_default_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook("<sheetData/>"),
                "excel_sheet_default_dimension",
                sheet="北京",
                dimension="row_height",
                expected_size=14.25,
            )
        )


class TabSelectedAndSpecialFilterTests(ExcelSheetCase):
    def test_the_sheet_that_opens_is_the_active_tab(self) -> None:
        # openpyxl's wb.active = Overview writes activeTab and no tabSelected.
        book = self.workbook(
            "<sheetViews><sheetView/></sheetViews><sheetData/>",
            sheet_name="Supplier Pipeline",
            other_sheets=("Overview",),
            book_views='<workbookView activeTab="1"/>',
        )
        self.assertTrue(self.check(book, "excel_sheet_tab_selected", sheet="Overview"))
        self.assertTrue(
            self.check(
                book, "excel_sheet_tab_selected", sheet="Supplier Pipeline", expected_selected=False
            )
        )

    def test_a_workbook_stating_no_active_tab_opens_on_its_first_sheet(self) -> None:
        book = self.workbook(
            '<sheetViews><sheetView tabSelected="1"/></sheetViews><sheetData/>',
            other_sheets=("Overview",),
        )
        self.assertTrue(self.check(book, "excel_sheet_tab_selected", sheet="北京"))
        self.assertFalse(self.check(book, "excel_sheet_tab_selected", sheet="Overview"))

    def test_a_tab_marked_selected_while_another_is_active_does_not_open(self) -> None:
        book = self.workbook(
            '<sheetViews><sheetView tabSelected="1"/></sheetViews><sheetData/>',
            sheet_name="Overview",
            other_sheets=("Supplier Pipeline",),
            book_views='<workbookView activeTab="1"/>',
        )
        self.assertFalse(self.check(book, "excel_sheet_tab_selected", sheet="Overview"))

    def test_a_special_filter_is_found_by_its_element(self) -> None:
        book = self.workbook(
            f'<sheetData>{filter_rows("B", ("1", "2", "3", "4", "5", "6"), (2,))}</sheetData><autoFilter ref="B1:D20">'
            '<filterColumn colId="0"><top10 val="5" percent="0"/></filterColumn>'
            '<filterColumn colId="2"><colorFilter dxfId="1"/></filterColumn>'
            "</autoFilter>"
        )
        self.assertTrue(
            self.check(
                book, "excel_auto_filter_special", sheet="北京", filter_kind="top10"
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_auto_filter_special",
                sheet="北京",
                filter_kind="color",
                column="D",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_auto_filter_special",
                sheet="北京",
                filter_kind="color",
                column="B",
            )
        )

    def test_a_special_filter_that_hid_no_row_was_never_applied(self) -> None:
        criterion = '<autoFilter ref="A1:C6"><filterColumn colId="2"><top10 val="2"/></filterColumn></autoFilter>'
        values = ("1", "2", "3", "4", "5")
        applied = self.workbook(f"<sheetData>{filter_rows('C', values, (2, 3, 4))}</sheetData>{criterion}")
        recorded = self.workbook(f"<sheetData>{filter_rows('C', values, ())}</sheetData>{criterion}")
        for book, expected in ((applied, True), (recorded, False)):
            with self.subTest(expected=expected):
                self.assertIs(
                    self.check(book, "excel_auto_filter_special", sheet="北京", column="C", filter_kind="top10"),
                    expected,
                )

    def test_a_rank_or_average_filter_has_to_hide_the_rows_it_drops(self) -> None:
        # Column C of rows 2 to 7; the top two are 60 and 50 (rows 6 and 7).
        values = ("10", "20", "30", "40", "60", "50")

        def book(criterion: str, hidden: tuple[int, ...]) -> OpenXmlPackage:
            return self.workbook(
                f"<sheetData>{filter_rows('C', values, hidden)}</sheetData>"
                f'<autoFilter ref="A1:C7"><filterColumn colId="2">{criterion}</filterColumn></autoFilter>'
            )

        for criterion, kind, hidden, expected in (
            ('<top10 val="2"/>', "top10", (2, 3, 4, 5), True),
            ('<top10 val="2"/>', "top10", (6, 7), False),
            ('<top10 val="2"/>', "top10", (2,), False),
            ('<top10 val="2"/>', "top10", (2, 3, 4, 5, 6), False),
            ('<top10 top="0" val="2"/>', "top10", (4, 5, 6, 7), True),
            ('<top10 top="0" val="2"/>', "top10", (2, 3, 4, 5), False),
            ('<top10 percent="1" val="50"/>', "top10", (2, 3, 4), True),
            ('<top10 percent="1" val="50"/>', "top10", (2, 3), False),
            ('<dynamicFilter type="aboveAverage"/>', "dynamic", (2, 3, 4), True),
            ('<dynamicFilter type="aboveAverage"/>', "dynamic", (5, 6, 7), False),
            ('<dynamicFilter type="belowAverage"/>', "dynamic", (5, 6, 7), True),
            ('<dynamicFilter type="thisMonth"/>', "dynamic", (5,), True),
            ('<dynamicFilter type="thisMonth"/>', "dynamic", (), False),
        ):
            with self.subTest(criterion=criterion, hidden=hidden):
                self.assertIs(
                    self.check(
                        book(criterion, hidden), "excel_auto_filter_special",
                        sheet="北京", column="C", filter_kind=kind,
                    ),
                    expected,
                )

    def test_a_rank_filter_keeping_every_row_filters_nothing(self) -> None:
        values = ("10", "20", "30", "40", "60", "50")
        for criterion in ('<top10 val="100"/>', '<top10 percent="1" val="100"/>', '<top10 top="0" val="6"/>'):
            with self.subTest(criterion=criterion):
                book = self.workbook(
                    f"<sheetData>{filter_rows('C', values, ())}</sheetData>"
                    f'<autoFilter ref="A1:C7"><filterColumn colId="2">{criterion}</filterColumn></autoFilter>'
                )
                self.assertFalse(
                    self.check(book, "excel_auto_filter_special", sheet="北京", column="C", filter_kind="top10")
                )

    def test_a_stated_count_is_judged_by_the_rows_it_keeps(self) -> None:
        # Column C of rows 2 to 7; the top two are 60 and 50 (rows 6 and 7), the bottom two 10 and 20.
        values = ("10", "20", "30", "40", "60", "50")

        def book(criterion: str, hidden: tuple[int, ...]) -> OpenXmlPackage:
            return self.workbook(
                f"<sheetData>{filter_rows('C', values, hidden)}</sheetData>"
                f'<autoFilter ref="A1:C7"><filterColumn colId="2">{criterion}</filterColumn></autoFilter>'
            )

        top_two = (2, 3, 4, 5)
        for criterion, hidden, stated, expected in (
            ('<top10 val="2"/>', top_two, {"expected_count": 2}, True),
            ('<top10 val="2"/>', top_two, {"expected_count": 2, "expected_top": True}, True),
            ('<top10 val="2"/>', top_two, {"expected_count": 2, "expected_top": False}, False),
            ('<top10 val="2"/>', top_two, {"expected_count": 3}, False),
            # A third of six rows is the same two rows.
            ('<top10 percent="1" val="33.4"/>', top_two, {"expected_count": 2}, True),
            ('<top10 val="2"/>', top_two, {"expected_percent": 33.4}, True),
            # A top 3 with its third row hidden by hand is not the top 2.
            ('<top10 val="3"/>', top_two, {"expected_count": 2}, False),
            ('<top10 top="0" val="2"/>', (4, 5, 6, 7), {"expected_count": 2, "expected_top": False}, True),
            ('<top10 val="2"/>', top_two, {"expected_count": 2, "expected_percent": 33.4}, False),
            ('<top10 val="2"/>', top_two, {"expected_count": 0}, False),
            ('<top10 val="2"/>', top_two, {"expected_count": 2.5}, False),
            ('<top10 val="2"/>', top_two, {"expected_percent": 120}, False),
        ):
            with self.subTest(criterion=criterion, stated=stated):
                self.assertIs(
                    self.check(
                        book(criterion, hidden), "excel_auto_filter_special",
                        sheet="北京", column="C", filter_kind="top10", **stated,
                    ),
                    expected,
                )
        # A count is a top or bottom filter's alone.
        self.assertFalse(
            self.check(
                book('<dynamicFilter type="aboveAverage"/>', (2, 3, 4)), "excel_auto_filter_special",
                sheet="北京", column="C", filter_kind="dynamic", expected_count=3,
            )
        )

    def test_a_percentage_between_whole_counts_may_keep_either(self) -> None:
        # 25 percent of six rows is one and a half: the top one or the top two.
        values = ("10", "20", "30", "40", "60", "50")
        criterion = '<filterColumn colId="2"><top10 percent="1" val="25"/></filterColumn>'
        for hidden, expected in (((2, 3, 4, 5, 7), True), ((2, 3, 4, 5), True), ((2, 3, 4), False)):
            with self.subTest(hidden=hidden):
                book = self.workbook(
                    f"<sheetData>{filter_rows('C', values, hidden)}</sheetData>"
                    f'<autoFilter ref="A1:C7">{criterion}</autoFilter>'
                )
                self.assertIs(
                    self.check(
                        book, "excel_auto_filter_special", sheet="北京", column="C", filter_kind="top10"
                    ),
                    expected,
                )

    def test_a_special_filter_on_a_table_is_read_off_the_table_part(self) -> None:
        table = (
            f'<table xmlns="{S}" id="1" name="T" displayName="T" ref="A1:C6"><autoFilter ref="A1:C6">'
            '<filterColumn colId="2"><top10 val="2"/></filterColumn></autoFilter></table>'
        )
        book = self.workbook(
            f"<sheetData>{filter_rows('C', ('1', '2', '3', '4', '5'), (2, 3, 4))}</sheetData>"
            '<tableParts count="1"><tablePart r:id="rIdTable"/></tableParts>',
            table=table,
        )
        self.assertTrue(
            self.check(book, "excel_auto_filter_special", sheet="北京", column="C", filter_kind="top10")
        )
        self.assertFalse(
            self.check(book, "excel_auto_filter_special", sheet="北京", column="D", filter_kind="top10")
        )

    def test_a_worksheet_with_no_filter_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook("<sheetData/>"),
                "excel_auto_filter_special",
                sheet="北京",
                filter_kind="top10",
            )
        )


def rows_of(*records: tuple[object, ...], start: int = 1) -> str:
    """A sheetData holding one row per record, texts inline and numbers as numbers."""
    body = []
    for offset, record in enumerate(records):
        number = start + offset
        cells = []
        for column, value in zip("ABCDEF", record):
            if value is None:
                continue
            if isinstance(value, str):
                cells.append(f'<c r="{column}{number}" t="inlineStr"><is><t>{value}</t></is></c>')
            else:
                cells.append(f'<c r="{column}{number}"><v>{value}</v></c>')
        body.append(f'<row r="{number}">{"".join(cells)}</row>')
    return f"<sheetData>{''.join(body)}</sheetData>"


class SeedContext:
    """What the scorer is given about the task: here only the file the submission started from."""

    result_path = None

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> None:
        return None


class RowsUniqueTests(ExcelSheetCase):
    HEADER = ("Name", "Dept", "Score")
    SEED = (HEADER, ("Li", "HR", 80), ("Wang", "IT", 91), ("li", "hr", 80.0), ("Zhao", "HR", 70), ("Wang", "IT", 91))
    LEFT = (HEADER, ("Li", "HR", 80), ("Wang", "IT", 91), ("Zhao", "HR", 70))

    def unique(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, **params: object) -> bool:
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_rows_unique")
        rule = RuleDefinition("excel_rows_unique", {"sheet": "北京", **params}, id="t", error_message="t")
        return spec.evaluate(doc, rule, SeedContext(seed))

    def test_what_remove_duplicates_leaves_passes(self) -> None:
        seed = self.workbook(rows_of(*self.SEED))
        self.assertTrue(self.unique(self.workbook(rows_of(*self.LEFT)), seed))
        # The numbers as another writer stores them are the same numbers.
        left = rows_of(*self.LEFT).replace("<v>80</v>", "<v>80.0000000000001</v>")
        self.assertTrue(self.unique(self.workbook(left), seed))

    def test_the_seed_itself_and_no_seed_fail(self) -> None:
        seed = self.workbook(rows_of(*self.SEED))
        self.assertFalse(self.unique(seed, seed))
        self.assertFalse(self.unique(self.workbook(rows_of(*self.LEFT)), None))

    def test_deleting_rows_that_were_not_repeats_fails(self) -> None:
        seed = self.workbook(rows_of(*self.SEED))
        self.assertFalse(self.unique(self.workbook(rows_of(self.HEADER, ("Li", "HR", 80))), seed))
        self.assertFalse(self.unique(self.workbook(rows_of(*self.LEFT[:3])), seed))

    def test_overwriting_a_repeat_or_inventing_rows_fails(self) -> None:
        seed = self.workbook(rows_of(*self.SEED))
        edited = (*self.SEED[:3], ("li2", "hr", 80), self.SEED[4], ("Wang2", "IT", 91))
        self.assertFalse(self.unique(self.workbook(rows_of(*edited)), seed))
        invented = (self.HEADER, ("A", "X", 1), ("B", "Y", 2), ("C", "Z", 3))
        self.assertFalse(self.unique(self.workbook(rows_of(*invented)), seed))

    def test_an_empty_row_cutting_the_block_short_fails(self) -> None:
        seed = self.workbook(rows_of(*self.SEED))
        gap = (*self.SEED[:3], (None,), *self.SEED[3:])
        self.assertFalse(self.unique(self.workbook(rows_of(*gap)), seed))
        self.assertFalse(self.unique(self.workbook(rows_of(*gap)), seed, data_range="A1:C7"))
        spaced = (*self.LEFT[:2], (None,), *self.LEFT[2:])
        self.assertFalse(self.unique(self.workbook(rows_of(*spaced)), seed))

    def test_deleting_whole_rows_moves_up_what_stood_below(self) -> None:
        below = rows_of(("Note",), start=8).replace("<sheetData>", "").replace("</sheetData>", "")
        seed = self.workbook(rows_of(*self.SEED).replace("</sheetData>", below + "</sheetData>"))
        moved = rows_of(("Note",), start=6).replace("<sheetData>", "").replace("</sheetData>", "")
        self.assertTrue(self.unique(self.workbook(rows_of(*self.LEFT).replace("</sheetData>", moved + "</sheetData>")), seed))
        self.assertTrue(self.unique(self.workbook(rows_of(*self.LEFT).replace("</sheetData>", below + "</sheetData>")), seed))
        wrong = rows_of(("Other",), start=6).replace("<sheetData>", "").replace("</sheetData>", "")
        self.assertFalse(self.unique(self.workbook(rows_of(*self.LEFT).replace("</sheetData>", wrong + "</sheetData>")), seed))

    def test_key_columns_decide_which_rows_are_repeats(self) -> None:
        seed = self.workbook(rows_of(self.HEADER, ("Li", "HR", 80), ("Wang", "HR", 91), ("Zhao", "IT", 91)))
        self.assertTrue(self.unique(self.workbook(rows_of(self.HEADER, ("Li", "HR", 80), ("Zhao", "IT", 91))), seed, key_columns="Dept"))
        self.assertTrue(self.unique(self.workbook(rows_of(self.HEADER, ("Li", "HR", 80), ("Wang", "HR", 91))), seed, key_columns=["C"]))
        self.assertFalse(self.unique(self.workbook(rows_of(self.HEADER, ("Li", "HR", 80))), seed, key_columns="Dept"))
        self.assertFalse(self.unique(seed, seed, key_columns="Salary"))

    def test_a_header_further_down_is_found_by_its_row(self) -> None:
        seed = self.workbook(rows_of(("Report",), (None,), self.HEADER, ("Li", "HR", 80), ("Li", "HR", 80)))
        left = self.workbook(rows_of(("Report",), (None,), self.HEADER, ("Li", "HR", 80)))
        self.assertTrue(self.unique(left, seed, header_row=3))
        self.assertTrue(self.unique(left, seed, header_row=3, data_range="A3:C5"))
        self.assertFalse(self.unique(left, seed, header_row=2))
        self.assertFalse(self.unique(left, seed, header_row=0))

    def test_a_missing_sheet_or_a_block_with_no_data_answers_nothing(self) -> None:
        seed = self.workbook(rows_of(self.HEADER))
        self.assertFalse(self.unique(seed, seed))
        doc = self.workbook(rows_of(*self.LEFT))
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_rows_unique")
        rule = RuleDefinition("excel_rows_unique", {"sheet": "缺失"}, id="t", error_message="t")
        self.assertFalse(spec.evaluate(doc, rule, SeedContext(self.workbook(rows_of(*self.SEED)))))

    def test_a_seed_formula_saved_without_its_result_is_left_out_of_the_comparison(self) -> None:
        # The submission is read recalculated; the seed's formula column, as openpyxl writes it, holds
        # an empty <v/> and is derived from the row's other cells.
        def ledger(records: tuple[tuple[str, int], ...], computed: bool) -> OpenXmlPackage:
            rows = (
                '<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c>'
                '<c r="B1" t="inlineStr"><is><t>Score</t></is></c>'
                '<c r="C1" t="inlineStr"><is><t>Double</t></is></c></row>'
            ) + "".join(
                f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{name}</t></is></c>'
                f'<c r="B{index}"><v>{score}</v></c><c r="C{index}"><f>B{index}*2</f>'
                + (f"<v>{score * 2}</v>" if computed else "<v></v>")
                + "</c></row>"
                for index, (name, score) in enumerate(records, start=2)
            )
            return self.workbook(f"<sheetData>{rows}</sheetData>")

        seed = ledger((("Li", 80), ("Wang", 91), ("Li", 80)), computed=False)
        left = ledger((("Li", 80), ("Wang", 91)), computed=True)
        self.assertTrue(self.unique(left, seed, key_columns="Name"))
        self.assertTrue(self.unique(left, seed))
        self.assertFalse(self.unique(ledger((("Li", 80), ("Li", 80)), computed=True), seed, key_columns="Name"))
        # A stated key whose seed values are unknown cannot be judged.
        self.assertFalse(self.unique(left, seed, key_columns="Double"))

    def test_the_rule_reads_the_recalculated_copy(self) -> None:
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_rows_unique")
        self.assertTrue(spec.recalculated)


def outlined(number: int, *, level: int | None = None, hidden: bool = False) -> str:
    """One row carrying whatever outline state a case needs."""
    state = f' outlineLevel="{level}"' if level is not None else ""
    state += ' hidden="1"' if hidden else ""
    return f'<row r="{number}"{state}><c r="A{number}"><v>1</v></c></row>'


class OutlineLevelTests(ExcelSheetCase):
    def level(self, doc: OpenXmlPackage, kind: str, expected: int) -> bool:
        return self.check(doc, "excel_outline_level", sheet="北京", element_kind=kind, expected_level=expected)

    def test_a_row_or_column_states_its_outline_level(self) -> None:
        doc = self.workbook(
            '<cols><col min="2" max="3" width="9" outlineLevel="2"/></cols>'
            f"<sheetData>{outlined(2, level=1)}{outlined(3)}</sheetData>"
        )
        self.assertTrue(self.level(doc, "row", 1))
        self.assertFalse(self.level(doc, "row", 2))
        self.assertTrue(self.level(doc, "column", 2))
        self.assertFalse(self.level(doc, "column", 1))

    def test_a_column_override_inside_an_earlier_span_outlines_nothing(self) -> None:
        """openpyxl grouping D inside a C:D span appends a <col> LibreOffice ignores."""
        for columns, answer in (
            ('<col min="3" max="4" width="24"/><col min="4" max="4" width="13" hidden="1" outlineLevel="1"/>', False),
            ('<col min="3" max="4" width="24"/><col min="4" max="5" width="13" outlineLevel="1"/>', True),
            ('<col min="4" max="4" width="13" outlineLevel="1"/><col min="3" max="4" width="24"/>', True),
        ):
            doc = self.workbook(f"<cols>{columns}</cols><sheetData/>")
            with self.subTest(columns=columns):
                self.assertIs(self.level(doc, "column", 1), answer)


class SubtotalFunctionTests(ExcelSheetCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook(
            f'<sheetData><row r="5"><c r="C5"><f>{formula}</f></c></row></sheetData>'
        )

    def test_the_aggregate_is_read_off_the_first_argument(self) -> None:
        for name, number in (("sum", 9), ("average", 1), ("count", 2), ("max", 4)):
            with self.subTest(name=name):
                doc = self.book(f"SUBTOTAL({number},C2:C4)")
                self.assertTrue(
                    self.check(
                        doc,
                        "excel_subtotal_function",
                        sheet="北京",
                        addresses="C5",
                        expected_function=name,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_subtotal_function",
                        sheet="北京",
                        addresses="C5",
                        expected_function="min",
                    )
                )

    def test_the_hidden_row_variant_names_the_same_aggregate(self) -> None:
        self.assertTrue(
            self.check(
                self.book("SUBTOTAL(109,C2:C4)"),
                "excel_subtotal_function",
                sheet="北京",
                addresses="C5",
                expected_function="sum",
            )
        )

    def test_a_plain_sum_is_not_a_subtotal(self) -> None:
        self.assertFalse(
            self.check(
                self.book("SUM(C2:C4)"),
                "excel_subtotal_function",
                sheet="北京",
                addresses="C5",
                expected_function="sum",
            )
        )

    def test_an_aggregate_the_rule_cannot_read_fails_both_ways(self) -> None:
        self.assertFalse(
            self.check(
                self.book("SUBTOTAL(9,C2:C4)"),
                "excel_subtotal_function",
                sheet="北京",
                addresses="C5",
                expected_function="__not_an_aggregate__",
            )
        )


class SubtotalSummaryPositionTests(ExcelSheetCase):
    def book(self, properties: str) -> OpenXmlPackage:
        return self.workbook(f"{properties}<sheetData/>")

    def test_each_direction_is_read_off_its_own_attribute(self) -> None:
        doc = self.book('<sheetPr><outlinePr summaryBelow="0" summaryRight="1"/></sheetPr>')
        self.assertFalse(
            self.check(
                doc,
                "excel_subtotal_summary_position",
                sheet="北京",
                direction="below",
                expected_after=True,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_subtotal_summary_position",
                sheet="北京",
                direction="right",
                expected_after=True,
            )
        )

    def test_a_worksheet_stating_nothing_summarises_below(self) -> None:
        self.assertTrue(
            self.check(
                self.book(""),
                "excel_subtotal_summary_position",
                sheet="北京",
                direction="below",
                expected_after=True,
            )
        )

    def test_a_direction_the_rule_cannot_read_fails_both_ways(self) -> None:
        doc = self.book("")
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_subtotal_summary_position",
                        sheet="北京",
                        direction="__not_a_direction__",
                        expected_after=expected,
                    )
                )


class OutlineGroupTests(ExcelSheetCase):
    def book(self) -> OpenXmlPackage:
        rows = (
            outlined(1)
            + outlined(2, level=1)
            + outlined(3, level=1)
            + outlined(4, level=1)
            + outlined(5)
        )
        return self.workbook(f"<sheetData>{rows}</sheetData>")

    def test_the_grouped_rows_are_named_by_their_span(self) -> None:
        self.assertTrue(
            self.check(
                self.book(), "excel_outline_group", sheet="北京", rows="2:4",
                expected_level=1,
            )
        )

    def test_a_group_spilling_past_the_named_rows_is_not_accepted(self) -> None:
        self.assertFalse(
            self.check(
                self.book(), "excel_outline_group", sheet="北京", rows="2:3",
                expected_level=1,
            )
        )

    def test_turning_exactly_off_asks_only_that_the_named_rows_are_grouped(self) -> None:
        self.assertTrue(
            self.check(
                self.book(), "excel_outline_group", sheet="北京", rows="2:3",
                expected_level=1, exactly=False,
            )
        )

    def test_rows_may_be_listed_one_by_one(self) -> None:
        self.assertTrue(
            self.check(
                self.book(), "excel_outline_group", sheet="北京", rows="2|3|4",
                expected_level=1,
            )
        )

    def test_a_rule_naming_no_row_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(), "excel_outline_group", sheet="北京", rows="",
                expected_level=1,
            )
        )


class OutlineCollapsedTests(ExcelSheetCase):
    def book(self, *, hide_details: bool) -> OpenXmlPackage:
        rows = (
            outlined(1)
            + outlined(2, level=1, hidden=hide_details)
            + outlined(3, level=1, hidden=hide_details)
            + outlined(4)
        )
        return self.workbook(f"<sheetData>{rows}</sheetData>")

    def test_every_deeper_row_has_to_be_hidden(self) -> None:
        self.assertTrue(
            self.check(
                self.book(hide_details=True),
                "excel_outline_collapsed",
                sheet="北京",
                expected_level=0,
            )
        )
        self.assertFalse(
            self.check(
                self.book(hide_details=False),
                "excel_outline_collapsed",
                sheet="北京",
                expected_level=0,
            )
        )

    def test_a_level_nothing_sits_below_has_nothing_to_collapse(self) -> None:
        self.assertFalse(
            self.check(
                self.book(hide_details=True),
                "excel_outline_collapsed",
                sheet="北京",
                expected_level=1,
            )
        )

    def test_a_shallower_row_hidden_as_well_is_not_a_collapsed_outline(self) -> None:
        rows = outlined(1, hidden=True) + outlined(2, level=1, hidden=True)
        self.assertFalse(
            self.check(
                self.workbook(f"<sheetData>{rows}</sheetData>"),
                "excel_outline_collapsed",
                sheet="北京",
                expected_level=0,
            )
        )


def filled(*ranges: tuple[str, int, int]) -> str:
    """A sheetData holding a value in every cell of each (columns, first row, last row) block."""
    cells: dict[int, list[str]] = {}
    for columns, first, last in ranges:
        for row in range(first, last + 1):
            cells.setdefault(row, []).extend(
                f'<c r="{column}{row}" t="inlineStr"><is><t>{column}{row}</t></is></c>'
                for column in columns
            )
    return "<sheetData>" + "".join(
        f'<row r="{row}">{"".join(sorted(items, key=len))}</row>' for row, items in sorted(cells.items())
    ) + "</sheetData>"


class AutoFilterRangeTests(ExcelSheetCase):
    def test_the_range_is_read_off_the_filter(self) -> None:
        doc = self.workbook('<sheetData/><autoFilter ref="A1:C9"/>')
        self.assertTrue(
            self.check(doc, "excel_auto_filter_range", sheet="北京", expected_ref="A1:C9")
        )
        self.assertFalse(
            self.check(doc, "excel_auto_filter_range", sheet="北京", expected_ref="A1:D9")
        )

    def test_a_worksheet_with_no_filter_satisfies_the_negation(self) -> None:
        doc = self.workbook("<sheetData/>")
        self.assertTrue(
            self.check(
                doc, "excel_auto_filter_range", sheet="北京", expected_present=False
            )
        )
        self.assertFalse(
            self.check(doc, "excel_auto_filter_range", sheet="北京")
        )

    def test_asking_for_no_filter_over_a_range_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook("<sheetData/>"),
                "excel_auto_filter_range",
                sheet="北京",
                expected_ref="A1:C9",
                expected_present=False,
            )
        )


def filter_rows(column: str, values: tuple[str, ...], hidden: tuple[int, ...]) -> str:
    """Rows 2 onwards holding one value each in ``column``, the rows in ``hidden`` hidden."""
    rows = []
    for index, value in enumerate(values, start=2):
        state = ' hidden="1"' if index in hidden else ""
        stored = (
            f"<v>{value}</v>"
            if value.replace(".", "", 1).isdigit()
            else f"<is><t>{value}</t></is>"
        )
        kind = "" if stored.startswith("<v>") else ' t="inlineStr"'
        rows.append(f'<row r="{index}"{state}><c r="{column}{index}"{kind}>{stored}</c></row>')
    return "".join(rows)


class AutoFilterCustomTests(ExcelSheetCase):
    VALUES = ("500", "1500", "7000", "甲", "乙")
    """Column C of rows 2 to 6, under a header in row 1."""

    def book(self, criteria: str, *, hidden: tuple[int, ...], joined: str = "") -> OpenXmlPackage:
        return self.workbook(
            '<sheetData><row r="1"><c r="C1" t="inlineStr"><is><t>金额</t></is></c></row>'
            f"{filter_rows('C', self.VALUES, hidden)}</sheetData>"
            f'<autoFilter ref="A1:C6"><filterColumn colId="2">'
            f"<customFilters{joined}>{criteria}</customFilters>"
            "</filterColumn></autoFilter>"
        )

    def test_the_comparison_and_the_value_are_read_together(self) -> None:
        doc = self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 5, 6))
        self.assertTrue(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="1000",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="lessThan", expected_value="1000",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="500",
            )
        )

    def test_the_sheet_may_be_omitted_or_offered_in_several_spellings(self) -> None:
        doc = self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 5, 6))
        for sheet in ("", "Sheet1|北京"):
            with self.subTest(sheet=sheet):
                self.assertTrue(
                    self.check(
                        doc, "excel_auto_filter_custom", sheet=sheet, column="C",
                        expected_operator="greaterThan", expected_value="1000",
                    )
                )
        self.assertFalse(
            self.check(
                doc, "excel_auto_filter_custom", sheet="Sheet1", column="C",
                expected_operator="greaterThan", expected_value="1000",
            )
        )

    def test_a_value_is_not_found_inside_a_longer_number(self) -> None:
        doc = self.book('<customFilter operator="greaterThan" val="800"/>', hidden=(2, 5, 6))
        self.assertFalse(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="80",
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="800.0",
            )
        )

    def test_a_criterion_stored_but_never_applied_filters_nothing(self) -> None:
        # What openpyxl's CustomFilter writes: the criterion, and every row still showing.
        self.assertFalse(
            self.check(
                self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=()),
                "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="1000",
            )
        )
        # Hiding every row is not the filter either.
        self.assertFalse(
            self.check(
                self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 3, 4, 5, 6)),
                "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="greaterThan", expected_value="1000",
            )
        )

    def test_a_criterion_stating_no_comparison_is_an_equality(self) -> None:
        self.assertTrue(
            self.check(
                self.book('<customFilter val="甲"/>', hidden=(2, 3, 4, 6)),
                "excel_auto_filter_custom",
                sheet="北京",
                column="C",
                expected_operator="equal",
                expected_value="甲",
            )
        )

    def test_an_equality_reads_wildcards(self) -> None:
        self.assertTrue(
            self.check(
                self.book('<customFilter val="1*"/>', hidden=(2, 4, 5, 6)),
                "excel_auto_filter_custom", sheet="北京", column="C",
                expected_operator="equal", expected_value="1*",
            )
        )

    def test_the_column_is_resolved_against_the_filter_range(self) -> None:
        doc = self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 5, 6))
        self.assertFalse(
            self.check(
                doc, "excel_auto_filter_custom", sheet="北京", column="A",
                expected_operator="greaterThan", expected_value="1000",
            )
        )

    def test_the_two_criteria_are_joined_by_and_or_by_or(self) -> None:
        criteria = (
            '<customFilter operator="greaterThan" val="1000"/>'
            '<customFilter operator="lessThan" val="5000"/>'
        )
        both = self.book(criteria, joined=' and="1"', hidden=(2, 4, 5, 6))
        either = self.book(criteria, hidden=(5, 6))
        self.assertTrue(
            self.check(
                both, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_value="1000", expected_both=True,
            )
        )
        self.assertFalse(
            self.check(
                either, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_value="1000", expected_both=True,
            )
        )
        self.assertTrue(
            self.check(
                either, "excel_auto_filter_custom", sheet="北京", column="C",
                expected_value="1000", expected_both=False,
            )
        )

    def test_a_second_criterion_has_to_change_no_row(self) -> None:
        # Column C holds 500, 1500, 7000 and two texts; "greater than 1000" keeps rows 3 and 4.
        stated = {"sheet": "北京", "column": "C", "expected_operator": "greaterThan", "expected_value": "1000"}
        for criteria, joined, hidden, expected in (
            # Or'd with a catch-all: every row passes and nothing is filtered.
            ('<customFilter operator="greaterThan" val="1000"/><customFilter operator="greaterThan" val="-999999"/>', "", (5, 6), False),
            # And'ed with a narrowing one: 7000 is hidden although the task keeps it.
            ('<customFilter operator="greaterThan" val="1000"/><customFilter operator="lessThan" val="1600"/>', ' and="1"', (2, 4, 5, 6), False),
            # The stated criterion written twice is the same filter.
            ('<customFilter operator="greaterThan" val="1000"/><customFilter operator="greaterThan" val="1000"/>', ' and="1"', (2, 5, 6), True),
            # What LibreOffice writes for one criterion.
            ('<customFilter operator="greaterThan" val="1000"/>', ' and="true"', (2, 5, 6), True),
        ):
            with self.subTest(criteria=criteria, joined=joined):
                self.assertIs(
                    self.check(self.book(criteria, joined=joined, hidden=hidden), "excel_auto_filter_custom", **stated),
                    expected,
                )

    def test_a_single_criterion_is_joined_neither_by_and_nor_by_or(self) -> None:
        doc = self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 5, 6))
        for joined in (True, False):
            with self.subTest(expected_both=joined):
                self.assertFalse(
                    self.check(
                        doc, "excel_auto_filter_custom", sheet="北京", column="C",
                        expected_operator="greaterThan", expected_value="1000", expected_both=joined,
                    )
                )

    def test_a_rule_stating_neither_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book('<customFilter operator="greaterThan" val="1000"/>', hidden=(2, 5, 6)),
                "excel_auto_filter_custom",
                sheet="北京",
                column="C",
            )
        )


class AutoFilterColumnTests(ExcelSheetCase):
    VALUES = ("Cleared", "Pending", "Cleared", "Rejected")

    def book(self, hidden: tuple[int, ...], *, other_column: str = "") -> OpenXmlPackage:
        return self.workbook(
            '<sheetData><row r="1"><c r="G1" t="inlineStr"><is><t>Status</t></is></c></row>'
            f"{filter_rows('G', self.VALUES, hidden)}</sheetData>"
            '<autoFilter ref="A1:G5"><filterColumn colId="6"><filters><filter val="Cleared"/>'
            f"</filters></filterColumn>{other_column}</autoFilter>",
            sheet_name="Ride Log",
        )

    def test_the_rows_the_values_exclude_are_hidden(self) -> None:
        self.assertTrue(
            self.check(
                self.book((3, 5)), "excel_auto_filter_column",
                sheet="Ride Log", column="G", expected_values=["Cleared"],
            )
        )

    def test_values_stored_without_hiding_a_row_filter_nothing(self) -> None:
        # What openpyxl's add_filter_column writes.
        self.assertFalse(
            self.check(
                self.book(()), "excel_auto_filter_column",
                sheet="Ride Log", column="G", expected_values=["Cleared"],
            )
        )
        self.assertFalse(
            self.check(
                self.book((2, 3, 4, 5)), "excel_auto_filter_column",
                sheet="Ride Log", column="G", expected_values=["Cleared"],
            )
        )

    def test_another_filtered_column_may_hide_a_kept_row(self) -> None:
        self.assertTrue(
            self.check(
                self.book(
                    (2, 3, 5),
                    other_column='<filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn>',
                ),
                "excel_auto_filter_column",
                sheet="Ride Log", column="G", expected_values=["Cleared"],
            )
        )

    def test_the_kept_values_are_a_set(self) -> None:
        book = self.workbook(
            '<sheetData><row r="1"><c r="G1" t="inlineStr"><is><t>Status</t></is></c></row>'
            f"{filter_rows('G', self.VALUES, (5,))}</sheetData>"
            '<autoFilter ref="A1:G5"><filterColumn colId="6"><filters><filter val="Pending"/>'
            '<filter val="Cleared"/></filters></filterColumn></autoFilter>',
            sheet_name="Ride Log",
        )
        for expected in (["Cleared", "Pending"], ["Pending", "Cleared"]):
            with self.subTest(expected=expected):
                self.assertTrue(
                    self.check(book, "excel_auto_filter_column", sheet="Ride Log", column="G", expected_values=expected)
                )
        self.assertFalse(
            self.check(book, "excel_auto_filter_column", sheet="Ride Log", column="G", expected_values=["Cleared"])
        )

    def test_a_number_is_kept_by_the_text_it_displays(self) -> None:
        # Excel stores a ticked number as the cell displays it.
        styles = (
            f'<styleSheet xmlns="{S}"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>'
            '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164"/></cellXfs></styleSheet>'
        )

        def book(hidden: tuple[int, ...]) -> OpenXmlPackage:
            rows = "".join(
                f'<row r="{index}" hidden="{int(index in hidden)}">'
                f'<c r="A{index}" s="1"><v>{value}</v></c></row>'
                for index, value in enumerate((1500, 700, 1499.6, 2500), start=2)
            )
            return self.workbook(
                f'<sheetData>{rows}</sheetData><autoFilter ref="A1:A5"><filterColumn colId="0">'
                '<filters><filter val="1,500"/></filters></filterColumn></autoFilter>',
                styles=styles,
            )

        self.assertTrue(self.check(book((3, 5)), "excel_auto_filter_column", sheet="北京", column="A", expected_values=["1500"]))
        # 1499.6 displays as 1,500 too, so the filter keeps it and hiding it is not this filter.
        self.assertFalse(
            self.check(book((3, 4, 5)), "excel_auto_filter_column", sheet="北京", column="A", expected_values=["1500"])
        )

    def test_a_date_is_kept_by_the_date_group_excel_stores(self) -> None:
        # 2024-01-15, 2024-01-16, 2024-02-01 and 2023-01-15 under yyyy-mm-dd.
        styles = (
            f'<styleSheet xmlns="{S}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
            '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164"/></cellXfs></styleSheet>'
        )
        day = '<dateGroupItem year="2024" month="1" day="{}" dateTimeGrouping="day"/>'

        def book(groups: str, hidden: tuple[int, ...]) -> OpenXmlPackage:
            rows = "".join(
                f'<row r="{index}" hidden="{int(index in hidden)}">'
                f'<c r="A{index}" s="1"><v>{value}</v></c></row>'
                for index, value in enumerate((45306, 45307, 45323, 44941), start=2)
            )
            return self.workbook(
                f'<sheetData>{rows}</sheetData><autoFilter ref="A1:A5"><filterColumn colId="0">'
                f"<filters>{groups}</filters></filterColumn></autoFilter>",
                styles=styles,
            )

        def keeps(doc: OpenXmlPackage, *values: str) -> bool:
            return self.check(doc, "excel_auto_filter_column", sheet="北京", column="A", expected_values=list(values))

        one_day = book(day.format(15), (3, 4, 5))
        self.assertTrue(keeps(one_day, "2024-01-15"))
        self.assertTrue(keeps(one_day, "2024/1/15"))
        self.assertTrue(keeps(one_day, "2024年1月15日"))
        self.assertFalse(keeps(one_day, "2024-01-16"))
        self.assertFalse(keeps(book(day.format(15), ()), "2024-01-15"))
        # LibreOffice saves a month Excel kept whole as each of its days ticked.
        whole_month = book('<dateGroupItem year="2024" month="1" dateTimeGrouping="month"/>', (4, 5))
        each_day = book(day.format(15) + day.format(16), (4, 5))
        for doc in (whole_month, each_day):
            self.assertTrue(keeps(doc, "2024-01"))
            self.assertTrue(keeps(doc, "2024-01-15", "2024-01-16"))
            self.assertFalse(keeps(doc, "2024-01-15"))
        self.assertFalse(keeps(book('<dateGroupItem year="2024" dateTimeGrouping="month"/>', (4, 5)), "2024-01"))

    def test_a_logical_value_is_kept_as_it_shows(self) -> None:
        rows = "".join(
            f'<row r="{index}" hidden="{int(not flag)}"><c r="A{index}" t="b"><v>{flag}</v></c></row>'
            for index, flag in enumerate((1, 0, 1), start=2)
        )
        book = self.workbook(
            f'<sheetData>{rows}</sheetData><autoFilter ref="A1:A4"><filterColumn colId="0">'
            '<filters><filter val="TRUE"/></filters></filterColumn></autoFilter>',
        )
        self.assertTrue(self.check(book, "excel_auto_filter_column", sheet="北京", column="A", expected_values=["TRUE"]))
        self.assertFalse(self.check(book, "excel_auto_filter_column", sheet="北京", column="A", expected_values=["FALSE"]))

    def test_a_filter_on_a_table_is_read_off_the_table_part(self) -> None:
        table = (
            f'<table xmlns="{S}" id="1" name="T" displayName="T" ref="F1:G5"><autoFilter ref="F1:G5">'
            '<filterColumn colId="1"><filters><filter val="Cleared"/></filters></filterColumn></autoFilter></table>'
        )
        book = self.workbook(
            '<sheetData><row r="1"><c r="G1" t="inlineStr"><is><t>Status</t></is></c></row>'
            f"{filter_rows('G', self.VALUES, (3, 5))}</sheetData>"
            '<tableParts count="1"><tablePart r:id="rIdTable"/></tableParts>',
            sheet_name="Ride Log",
            table=table,
        )
        self.assertTrue(
            self.check(book, "excel_auto_filter_column", sheet="Ride Log", column="G", expected_values=["Cleared"])
        )
        self.assertFalse(
            self.check(book, "excel_auto_filter_column", sheet="Ride Log", column="H", expected_values=["Cleared"])
        )


class FilterVisibleRowsTests(ExcelSheetCase):
    def book(self) -> OpenXmlPackage:
        rows = (
            outlined(1)
            + outlined(2)
            + outlined(3, hidden=True)
            + outlined(4)
            + outlined(5, hidden=True)
        )
        return self.workbook(f"<sheetData>{rows}</sheetData>")

    def test_exactly_the_named_rows_have_to_be_showing(self) -> None:
        self.assertTrue(
            self.check(
                self.book(), "excel_filter_visible_rows", sheet="北京",
                over="1:5", rows="1|2|4",
            )
        )
        self.assertFalse(
            self.check(
                self.book(), "excel_filter_visible_rows", sheet="北京",
                over="1:5", rows="1|2",
            )
        )
        self.assertFalse(
            self.check(
                self.book(), "excel_filter_visible_rows", sheet="北京",
                over="1:5", rows="1|2|3|4",
            )
        )

    def test_the_span_bounds_what_is_looked_at(self) -> None:
        self.assertTrue(
            self.check(
                self.book(), "excel_filter_visible_rows", sheet="北京",
                over="1:4", rows="1|2|4",
            )
        )

    def test_a_row_outside_the_span_cannot_be_named(self) -> None:
        self.assertFalse(
            self.check(
                self.book(), "excel_filter_visible_rows", sheet="北京",
                over="1:4", rows="1|2|9",
            )
        )

    def test_a_row_nothing_was_written_to_reads_as_showing(self) -> None:
        self.assertTrue(
            self.check(
                self.workbook(f"<sheetData>{outlined(1)}{outlined(3, hidden=True)}</sheetData>"),
                "excel_filter_visible_rows",
                sheet="北京",
                over="1:3",
                rows="1|2",
            )
        )


class SortCollationTests(ExcelSheetCase):
    """Rows are judged sorted in the orders Excel and LibreOffice sort text in."""

    def check_sorted(self, names: tuple[str, ...], seed_names: tuple[str, ...]) -> bool:
        def book(order: tuple[str, ...]) -> OpenXmlPackage:
            return self.workbook(
                rows_of(("Name", "Score"), *((name, seed_names.index(name)) for name in order)),
                sheet_name="Roster",
            )

        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_sheet_sort_condition")
        rule = RuleDefinition(
            "excel_sheet_sort_condition",
            {"sheet": "Roster", "expected_refs": "A2:A9|A1:B9", "expected_descending": False},
            id="t",
            error_message="t",
        )
        return spec.evaluate(book(names), rule, SeedContext(book(seed_names)))

    def test_an_accented_name_sorts_among_its_plain_letter(self) -> None:
        # As LibreOffice's Sort dialog leaves them: Émile with the E names, not after Zoe.
        seed = ("Zoe Park", "Émile Roux", "Oakley Hart", "Liam Brien", "Smithers Ann", "Kay Jones", "Adams Bo", "Eva Strom")
        sorted_names = ("Adams Bo", "Émile Roux", "Eva Strom", "Kay Jones", "Liam Brien", "Oakley Hart", "Smithers Ann", "Zoe Park")
        self.assertTrue(self.check_sorted(sorted_names, seed))
        accent_last = ("Adams Bo", "Eva Strom", "Kay Jones", "Liam Brien", "Oakley Hart", "Smithers Ann", "Zoe Park", "Émile Roux")
        self.assertFalse(self.check_sorted(accent_last, seed))

    def test_chinese_sorts_by_pinyin_on_either_side_of_latin_text(self) -> None:
        # 璐 (lu) is a GB2312 level-2 character, whose code sits after 张 (zhang).
        seed = ("张三", "Apple", "璐璐", "安安", "李四")
        self.assertTrue(self.check_sorted(("安安", "李四", "璐璐", "张三", "Apple"), seed))
        self.assertTrue(self.check_sorted(("Apple", "安安", "李四", "璐璐", "张三"), seed))
        self.assertFalse(self.check_sorted(("安安", "李四", "张三", "璐璐", "Apple"), seed))


class FormulaColumnRowMatchingTests(ExcelSheetCase):
    """A seed column of formulas is left out of telling the rows apart, its value moving with the row's place."""

    @staticmethod
    def numbered(records: tuple[tuple[str, int], ...]) -> str:
        # Column A numbers the rows with =ROW()-1, cached as LibreOffice saves it.
        header = '<row r="1"><c r="A1" t="inlineStr"><is><t>No.</t></is></c><c r="B1" t="inlineStr"><is><t>Name</t></is></c><c r="C1" t="inlineStr"><is><t>Score</t></is></c></row>'
        return "<sheetData>" + header + "".join(
            f'<row r="{index}"><c r="A{index}"><f>ROW()-1</f><v>{index - 1}</v></c>'
            f'<c r="B{index}" t="inlineStr"><is><t>{name}</t></is></c><c r="C{index}"><v>{score}</v></c></row>'
            for index, (name, score) in enumerate(records, start=2)
        ) + "</sheetData>"

    def test_a_sort_renumbering_a_row_number_column_is_still_the_rows_rearranged(self) -> None:
        start = (("P1", 71), ("P2", 93), ("P3", 65), ("P4", 88))
        seed = self.workbook(self.numbered(start), sheet_name="Roster")
        ordered = self.workbook(self.numbered(tuple(sorted(start, key=lambda record: -record[1]))), sheet_name="Roster")
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_sheet_sort_condition")
        rule = RuleDefinition(
            "excel_sheet_sort_condition",
            {"sheet": "Roster", "expected_refs": "C2:C5", "expected_descending": True},
            id="t",
            error_message="t",
        )
        self.assertTrue(spec.evaluate(ordered, rule, SeedContext(seed)))
        # The scores moved without their names are still not a sort.
        moved = self.workbook(self.numbered((("P1", 93), ("P2", 88), ("P3", 71), ("P4", 65))), sheet_name="Roster")
        self.assertFalse(spec.evaluate(moved, rule, SeedContext(seed)))

    def test_removing_duplicates_under_a_row_number_column_passes(self) -> None:
        seed = self.workbook(self.numbered((("Ann", 1), ("Bob", 2), ("Ann", 1), ("Cy", 3))))
        left = self.workbook(self.numbered((("Ann", 1), ("Bob", 2), ("Cy", 3))))
        spec = next(spec for spec in sheet_rules.RULE_SPECS if spec.name == "excel_rows_unique")
        for keys in ({"key_columns": "Name|Score"}, {}):
            with self.subTest(keys=keys):
                rule = RuleDefinition("excel_rows_unique", {"sheet": "北京", **keys}, id="t", error_message="t")
                self.assertTrue(spec.evaluate(left, rule, SeedContext(seed)))
        wrong = self.workbook(self.numbered((("Ann", 1), ("Cy", 3), ("Bob", 2))))
        rule = RuleDefinition("excel_rows_unique", {"sheet": "北京", "key_columns": "Name"}, id="t", error_message="t")
        self.assertFalse(spec.evaluate(wrong, rule, SeedContext(seed)))


class SheetNegationTests(ExcelSheetCase):
    """With sheet omitted, a negation has to hold on every worksheet, not on an untouched second one."""

    def test_a_filter_left_on_one_worksheet_is_not_turned_off(self) -> None:
        doc = self.workbook(rows_of(("Name",), ("Li",)) + '<autoFilter ref="A1:A2"/>', other_sheets=("备注",))
        self.assertFalse(self.check(doc, "excel_auto_filter_range", expected_present=False))
        self.assertTrue(self.check(doc, "excel_auto_filter_range", expected_ref="A1:A2"))
        cleared = self.workbook(rows_of(("Name",), ("Li",)), other_sheets=("备注",))
        self.assertTrue(self.check(cleared, "excel_auto_filter_range", expected_present=False))

    def test_summaries_put_back_below_have_to_be_below_on_every_worksheet(self) -> None:
        doc = self.workbook('<sheetPr><outlinePr summaryBelow="0"/></sheetPr><sheetData/>', other_sheets=("备注",))
        self.assertFalse(self.check(doc, "excel_subtotal_summary_position", direction="below", expected_after=True))
        self.assertTrue(self.check(doc, "excel_subtotal_summary_position", direction="below", expected_after=False))
