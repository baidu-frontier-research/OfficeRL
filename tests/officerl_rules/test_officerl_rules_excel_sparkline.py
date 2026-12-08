from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import sparkline as sparkline_rules
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


SPARKLINE_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"


def sparkline_groups(*groups: str, uri: str = SPARKLINE_URI, xm: str = XM) -> str:
    """The extension list Excel writes a worksheet's sparklines into."""
    return (
        f'<extLst><ext xmlns:x14="{X14}" uri="{uri}">'
        f'<x14:sparklineGroups xmlns:xm="{xm}">{"".join(groups)}'
        "</x14:sparklineGroups></ext></extLst>"
    )


def sparkline(formula: str = "月报!B2:G2", target: str = "H2") -> str:
    """One sparkline: the data it draws and the cell it is drawn in."""
    return (
        f"<x14:sparkline><xm:f>{formula}</xm:f><xm:sqref>{target}</xm:sqref>"
        "</x14:sparkline>"
    )


def group(
    *,
    kind: str = "",
    source: str = "B2:G2",
    target: str = "H2",
    attributes: str = "",
    lines: str = "",
) -> str:
    """One sparkline group holding one sparkline, or the sparklines ``lines`` states."""
    stated = f' type="{kind}"' if kind else ""
    body = lines or sparkline(f"月报!{source}", target)
    return (
        f"<x14:sparklineGroup{stated}{attributes}><x14:sparklines>{body}"
        "</x14:sparklines></x14:sparklineGroup>"
    )


class ExcelSparklineCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        body: str,
        *,
        sheet_name: str = "月报",
        theme: str = "",
        other_sheets: tuple[str, ...] = (),
    ) -> OpenXmlPackage:
        """A workbook whose first worksheet is whatever body states, and the theme it relates to.

        ``other_sheets`` names further, empty worksheets a sparkline can draw from.
        """
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        names = (sheet_name, *other_sheets)
        entries = "".join(
            f'<sheet name="{name}" sheetId="{index}" r:id="rId{index + 10}"/>'
            for index, name in enumerate(names, start=1)
        )
        sheet_relationships = "".join(
            f'<Relationship Id="rId{index + 10}" Type="{WORKSHEET_TYPE}" '
            f'Target="worksheets/sheet{index}.xml"/>'
            for index, _ in enumerate(names, start=1)
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>{entries}</sheets></workbook>',
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">{sheet_relationships}'
                f'{f"""<Relationship Id="rId2" Type="{R}/theme" Target="theme/theme1.xml"/>""" if theme else ""}'
                "</Relationships>",
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}">{body}</worksheet>',
            )
            for index, _ in enumerate(other_sheets, start=2):
                archive.writestr(
                    f"xl/worksheets/sheet{index}.xml",
                    f'<worksheet xmlns="{S}"><sheetData/></worksheet>',
                )
            if theme:
                archive.writestr("xl/theme/theme1.xml", theme)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in sparkline_rules.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SparklineTypeTests(ExcelSparklineCase):
    def test_each_type_is_read_off_the_group(self) -> None:
        for kind in ("column", "stacked"):
            with self.subTest(kind=kind):
                self.assertTrue(
                    self.check(
                        self.workbook(f"<sheetData/>{sparkline_groups(group(kind=kind))}"),
                        "excel_sparkline_type",
                        sheet="月报",
                        expected_type=kind,
                    )
                )

    def test_a_group_stating_no_type_draws_a_line(self) -> None:
        book = self.workbook(f"<sheetData/>{sparkline_groups(group())}")
        self.assertTrue(
            self.check(book, "excel_sparkline_type", sheet="月报", expected_type="line")
        )
        self.assertFalse(
            self.check(book, "excel_sparkline_type", sheet="月报", expected_type="column")
        )

    def test_any_one_group_on_the_worksheet_satisfies_the_rule(self) -> None:
        book = self.workbook(
            "<sheetData/>"
            + sparkline_groups(group(kind="line"), group(kind="stacked"))
        )
        self.assertTrue(
            self.check(book, "excel_sparkline_type", sheet="月报", expected_type="stacked")
        )

    def test_a_line_is_asked_of_every_group(self) -> None:
        """A line is what a group draws with no other type chosen, so another group's columns answer against it."""
        book = self.workbook("<sheetData/>" + sparkline_groups(group(), group(kind="column", target="H3")))
        self.assertFalse(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="line"))
        self.assertTrue(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="column"))
        lines = self.workbook("<sheetData/>" + sparkline_groups(group(), group(kind="line", target="H3")))
        self.assertTrue(self.check(lines, "excel_sparkline_type", sheet="月报", expected_type="line"))

    def test_a_group_fixing_an_axis_end_it_does_not_state_answers_neither_way(self) -> None:
        # LibreOffice neither draws nor saves such a group.
        for attributes in (' minAxisType="custom"', ' maxAxisType="custom" manualMin="0"'):
            with self.subTest(attributes=attributes):
                untold = group(kind="column", attributes=attributes)
                book = self.workbook(f"<sheetData/>{sparkline_groups(untold)}")
                self.assertFalse(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="column"))
                self.assertFalse(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="line"))
                self.assertFalse(
                    self.check(book, "excel_sparkline_reference", sheet="月报", source_range="B2:G2", target_cell="H2")
                )
                lines = self.workbook(f"<sheetData/>{sparkline_groups(group(target='H3'), untold)}")
                self.assertFalse(self.check(lines, "excel_sparkline_type", sheet="月报", expected_type="line"))
        stated = group(kind="column", attributes=' minAxisType="custom" manualMin="0"')
        book = self.workbook(f"<sheetData/>{sparkline_groups(stated)}")
        self.assertTrue(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="column"))

    def test_a_worksheet_with_no_sparkline_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook("<sheetData/>"),
                "excel_sparkline_type",
                sheet="月报",
                expected_type="line",
            )
        )

    def test_a_group_added_beside_the_seeds_does_not_answer_for_it(self) -> None:
        """Where the seed drew sparklines, the groups asked are those drawing in the seed's sparkline cells."""
        seed = self.workbook(f"<sheetData/>{sparkline_groups(group(kind='line'))}")

        def answers(*groups: str, kind: str) -> bool:
            book = self.workbook(f"<sheetData/>{sparkline_groups(*groups)}")
            with seed_in_view(lambda: seed):
                return self.check(book, "excel_sparkline_type", sheet="月报", expected_type=kind)

        far = group(kind="stacked", target="AZ300")
        self.assertFalse(answers(group(kind="line"), far, kind="stacked"))
        self.assertFalse(answers(far, kind="stacked"))
        self.assertTrue(answers(group(kind="stacked"), kind="stacked"))
        # The seed's group spread over more cells is still the group asked.
        lines = sparkline("月报!B2:G2", "H2") + sparkline("月报!B3:G3", "H3")
        self.assertTrue(answers(group(kind="column", lines=lines), kind="column"))
        self.assertFalse(answers(group(kind="column", target="H9"), kind="column"))
        self.assertFalse(answers(group(kind="line", target="H9"), kind="line"))
        self.assertTrue(answers(group(kind="line"), kind="line"))
        with seed_in_view(lambda: None):
            book = self.workbook(f"<sheetData/>{sparkline_groups(group(kind='line'), far)}")
            self.assertTrue(self.check(book, "excel_sparkline_type", sheet="月报", expected_type="stacked"))

    def test_every_seed_group_is_asked_for_a_column_or_win_loss_sparkline(self) -> None:
        seed = self.workbook(f"<sheetData/>{sparkline_groups(group(), group(target='H3'))}")
        for groups, answer in (
            ((group(kind="column"), group(target="H3")), False),
            ((group(kind="column"), group(kind="column", target="H3")), True),
            ((group(kind="column"), group(kind="column", target="H3"), group(kind="column", target="H4")), False),
        ):
            with self.subTest(groups=groups):
                book = self.workbook(f"<sheetData/>{sparkline_groups(*groups)}")
                with seed_in_view(lambda: seed):
                    self.assertEqual(
                        self.check(book, "excel_sparkline_type", sheet="月报", expected_type="column"), answer
                    )

    def test_a_type_outside_the_three_is_not_guessed_at(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook(f"<sheetData/>{sparkline_groups(group(kind='column'))}"),
                "excel_sparkline_type",
                sheet="月报",
                expected_type="winloss",
            )
        )


THEME = (
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
    "<a:themeElements><a:clrScheme name=\"Office\">"
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    "</a:clrScheme></a:themeElements></a:theme>"
)


def coloured_group(color: str) -> str:
    """One sparkline group whose series colour is the stated x14 colour element."""
    return (
        f"<x14:sparklineGroup>{color}<x14:sparklines>{sparkline()}"
        "</x14:sparklines></x14:sparklineGroup>"
    )


class SparklineExtensionTests(ExcelSparklineCase):
    """Only the groups Excel and LibreOffice load are read."""

    def type_of(self, body: str) -> bool:
        return self.check(
            self.workbook(f"<sheetData/>{body}"),
            "excel_sparkline_type",
            sheet="月报",
            expected_type="column",
        )

    def test_the_sparkline_extension_uri_is_compared_without_case(self) -> None:
        self.assertTrue(self.type_of(sparkline_groups(group(kind="column"))))
        self.assertTrue(
            self.type_of(
                sparkline_groups(group(kind="column"), uri=SPARKLINE_URI.upper())
            )
        )

    def test_a_group_under_another_extension_uri_is_not_loaded(self) -> None:
        self.assertFalse(
            self.type_of(
                sparkline_groups(
                    group(kind="column"),
                    uri="{05C60535-1F16-4fd9-ABF4-5D4A8D0E5B7A}",
                )
            )
        )

    def test_an_extension_outside_the_worksheet_namespace_is_not_loaded(self) -> None:
        self.assertFalse(
            self.type_of(
                f'<extLst><x14:ext xmlns:x14="{X14}" uri="{SPARKLINE_URI}">'
                f'<x14:sparklineGroups xmlns:xm="{XM}">{group(kind="column")}'
                "</x14:sparklineGroups></x14:ext></extLst>"
            )
        )

    def test_data_and_cell_outside_the_xm_namespace_draw_nothing(self) -> None:
        self.assertFalse(self.type_of(sparkline_groups(group(kind="column"), xm=S)))
        self.assertFalse(
            self.type_of(
                sparkline_groups(
                    group(
                        kind="column",
                        lines="<x14:sparkline><x14:f>月报!B2:G2</x14:f>"
                        "<x14:sqref>H2</x14:sqref></x14:sparkline>",
                    )
                )
            )
        )


class SparklineReferenceTests(ExcelSparklineCase):
    def reference(
        self,
        formula: str,
        *,
        source: str = "B2:G2",
        target: str = "H2",
        sheet_name: str = "月报",
        other_sheets: tuple[str, ...] = (),
    ) -> bool:
        doc = self.workbook(
            f"<sheetData/>{sparkline_groups(group(lines=sparkline(formula, 'H2')))}",
            sheet_name=sheet_name,
            other_sheets=other_sheets,
        )
        return self.check(
            doc,
            "excel_sparkline_reference",
            sheet=sheet_name,
            source_range=source,
            target_cell=target,
        )

    def test_the_source_and_cell_are_read_off_one_sparkline(self) -> None:
        self.assertTrue(self.reference("月报!$B$2:$G$2"))
        self.assertFalse(self.reference("月报!B2:G2", target="J2"))
        self.assertFalse(self.reference("月报!B2:F2"))

    def test_a_formula_has_to_name_its_sheet(self) -> None:
        # LibreOffice reads a bare range against the first worksheet, whichever sheet holds the sparkline.
        self.assertFalse(self.reference("B2:G2"))
        self.assertFalse(self.reference("B2:G2", sheet_name="趋势", other_sheets=("月报",)))

    def test_a_sheet_name_that_needs_quotes_has_to_have_them(self) -> None:
        self.assertTrue(self.reference("'Check-ins'!C6:C11", source="C6:C11", sheet_name="Check-ins"))
        self.assertFalse(self.reference("Check-ins!C6:C11", source="C6:C11", sheet_name="Check-ins"))

    def test_the_source_has_to_be_on_the_stated_sheet(self) -> None:
        self.assertFalse(self.reference("Nowhere!B2:G2"))
        self.assertFalse(self.reference("数据!B2:G2", other_sheets=("数据",)))
        self.assertTrue(
            self.reference("数据!B2:G2", source="数据!B2:G2", other_sheets=("数据",))
        )
        self.assertTrue(
            self.reference(
                "'Weekly Metrics'!B2:G2",
                source="Weekly Metrics!B2:G2",
                other_sheets=("Weekly Metrics",),
            )
        )


if __name__ == "__main__":
    unittest.main()
