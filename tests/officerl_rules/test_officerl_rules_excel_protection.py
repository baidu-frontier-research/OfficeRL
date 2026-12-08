from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import protection
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


class ExcelProtectionCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(self, body: str, *, sheet_name: str = "工资表") -> OpenXmlPackage:
        """A workbook whose one worksheet is whatever body states."""
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                f'<sheet name="{sheet_name}" sheetId="1" r:id="rId1"/>'
                "</sheets></workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" '
                'Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{R}/styles" Target="styles.xml"/>'
                "</Relationships>",
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}">{body}</worksheet>',
            )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in protection.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class WorkbookProtectionTests(ExcelProtectionCase):
    def book(self, protection: str) -> OpenXmlPackage:
        self._count += 1
        path = self.root / f"wb{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">{protection}<sheets>'
                '<sheet name="工资表" sheetId="1" r:id="rId1"/>'
                "</sheets></workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" '
                'Target="worksheets/sheet1.xml"/></Relationships>',
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/></worksheet>',
            )
        return OpenXmlPackage(path)

    def test_sheet_protection_is_a_different_question(self) -> None:
        book = self.book('<workbookProtection lockStructure="1"/>')
        self.assertFalse(
            self.check(book, "excel_sheet_protection_present", sheet="工资表")
        )

class ProtectionPasswordTests(ExcelProtectionCase):
    def test_a_password_hash_says_one_was_set(self) -> None:
        book = self.workbook(
            '<sheetData/><sheetProtection sheet="1" password="CC1A"/>'
        )
        self.assertTrue(
            self.check(book, "excel_sheet_protection_password", sheet="工资表")
        )
        self.assertFalse(
            self.check(
                book,
                "excel_sheet_protection_password",
                sheet="工资表",
                expected_present=False,
            )
        )

    def test_the_newer_hash_attribute_counts_too(self) -> None:
        book = self.workbook(
            '<sheetData/><sheetProtection sheet="1" '
            'algorithmName="SHA-512" hashValue="abc=" saltValue="xyz=" spinCount="100000"/>'
        )
        self.assertTrue(
            self.check(book, "excel_sheet_protection_password", sheet="工资表")
        )

    def test_protection_without_a_password_satisfies_the_negation(self) -> None:
        book = self.workbook('<sheetData/><sheetProtection sheet="1"/>')
        self.assertTrue(
            self.check(
                book,
                "excel_sheet_protection_password",
                sheet="工资表",
                expected_present=False,
            )
        )

    def test_an_unprotected_sheet_matches_nothing(self) -> None:
        book = self.workbook("<sheetData/>")
        for expected in (True, False):
            with self.subTest(expected_present=expected):
                self.assertFalse(
                    self.check(
                        book,
                        "excel_sheet_protection_password",
                        sheet="工资表",
                        expected_present=expected,
                    )
                )


class SheetProtectedTests(ExcelProtectionCase):
    """A sheetProtection element protects the sheet only with ``sheet`` set."""

    UNSET = '<sheetData/><sheetProtection password="DAA7" sort="0" formatCells="1"/>'

    def test_protection_without_the_sheet_switch_protects_nothing(self) -> None:
        book = self.workbook(self.UNSET, sheet_name="Valuation Summary")
        self.assertFalse(self.check(book, "excel_sheet_protection_present", sheet="Valuation Summary"))
        self.assertFalse(
            self.check(book, "excel_sheet_protection_password", sheet="Valuation Summary", expected_present=True)
        )

    def test_the_switch_in_either_spelling_protects_the_sheet(self) -> None:
        for value in ("1", "true"):
            with self.subTest(sheet=value):
                book = self.workbook(f'<sheetData/><sheetProtection sheet="{value}"/>')
                self.assertTrue(self.check(book, "excel_sheet_protection_present", sheet="工资表"))

    def test_cells_are_locked_only_on_a_protected_sheet(self) -> None:
        cells = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
        unprotected = self.workbook(cells, sheet_name="Valuation Summary")
        self.assertFalse(
            self.check(
                unprotected, "excel_cell_array_locked", sheet="Valuation Summary",
                address_range="A1", expected_locked=True,
            )
        )
        switch_off = self.workbook(
            cells + '<sheetProtection password="DAA7"/>', sheet_name="Valuation Summary"
        )
        self.assertFalse(
            self.check(
                switch_off, "excel_cell_array_locked", sheet="Valuation Summary",
                address_range="A1", expected_locked=True,
            )
        )
        protected = self.workbook(cells + '<sheetProtection sheet="1"/>', sheet_name="Valuation Summary")
        self.assertTrue(
            self.check(
                protected, "excel_cell_array_locked", sheet="Valuation Summary",
                address_range="A1", expected_locked=True,
            )
        )


class SheetProtectionRemovedTests(ExcelProtectionCase):
    """``excel_sheet_protection_present`` negated: the worksheet is no longer protected."""

    def test_an_unprotected_sheet_answers_the_negation(self) -> None:
        for body in ("<sheetData/>", '<sheetData/><sheetProtection sheet="0" objects="1"/>'):
            with self.subTest(body=body):
                doc = self.workbook(body)
                self.assertTrue(
                    self.check(doc, "excel_sheet_protection_present", sheet="工资表", expected_present=False)
                )
                self.assertFalse(self.check(doc, "excel_sheet_protection_present", sheet="工资表"))

    def test_a_protected_sheet_fails_the_negation(self) -> None:
        doc = self.workbook('<sheetData/><sheetProtection sheet="1"/>')
        self.assertFalse(
            self.check(doc, "excel_sheet_protection_present", sheet="工资表", expected_present=False)
        )
        self.assertTrue(self.check(doc, "excel_sheet_protection_present", sheet="工资表"))

    def test_a_missing_sheet_answers_neither_form(self) -> None:
        doc = self.workbook("<sheetData/>")
        for expected in (True, False):
            self.assertFalse(
                self.check(doc, "excel_sheet_protection_present", sheet="缺失", expected_present=expected)
            )


class CellFormulaHiddenTests(ExcelProtectionCase):
    CELLS = (
        '<sheetData><row r="1"><c r="A1" s="1"><f>B1*2</f><v>4</v></c>'
        '<c r="B1" s="0"><v>2</v></c><c r="C1" s="2"><f>B1+1</f><v>3</v></c></row></sheetData>'
    )

    def book(self, protection: str, *, cell_xfs: str, style_xfs: str = "<xf/>") -> OpenXmlPackage:
        doc = self.workbook(self.CELLS + protection)
        path = Path(doc.filename)
        doc.close()
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr(
                "xl/styles.xml",
                f'<styleSheet xmlns="{S}"><cellStyleXfs>{style_xfs}</cellStyleXfs>'
                f"<cellXfs>{cell_xfs}</cellXfs></styleSheet>",
            )
        return OpenXmlPackage(path)

    def hidden(self, doc: OpenXmlPackage, cells: str, **params: object) -> bool:
        return self.check(doc, "excel_cell_formula_hidden", sheet="工资表", address_range=cells, **params)

    XFS = '<xf/><xf applyProtection="1"><protection hidden="1"/></xf><xf xfId="1"/>'

    def test_a_hidden_formula_on_a_protected_sheet_is_hidden(self) -> None:
        doc = self.book('<sheetProtection sheet="1"/>', cell_xfs=self.XFS)
        self.assertTrue(self.hidden(doc, "A1"))
        self.assertFalse(self.hidden(doc, "B1"))
        self.assertTrue(self.hidden(doc, "B1", expected_hidden=False))
        self.assertFalse(self.hidden(doc, "A1:B1"))

    def test_the_flag_does_nothing_until_the_sheet_is_protected(self) -> None:
        doc = self.book("", cell_xfs=self.XFS)
        self.assertFalse(self.hidden(doc, "A1"))
        self.assertTrue(self.hidden(doc, "A1", expected_hidden=False))

    def test_a_cell_format_stating_no_protection_is_not_hidden_whatever_its_style_says(self) -> None:
        # Excel and LibreOffice draw a cell format without protection as locked and not
        # hidden; the cell style it is based on does not lend it its flags.
        doc = self.book(
            '<sheetProtection sheet="1"/>',
            cell_xfs=self.XFS,
            style_xfs='<xf/><xf applyProtection="1"><protection locked="1" hidden="1"/></xf>',
        )
        self.assertFalse(self.hidden(doc, "C1"))
        self.assertTrue(self.hidden(doc, "C1", expected_hidden=False))
        self.assertFalse(self.hidden(doc, "A1|C1"))
        own = self.book(
            '<sheetProtection sheet="1"/>',
            cell_xfs='<xf/><xf/><xf xfId="1"><protection hidden="1"/></xf>',
            style_xfs='<xf/><xf><protection hidden="0"/></xf>',
        )
        self.assertTrue(self.hidden(own, "C1"))

    def test_a_cell_the_sheet_does_not_write_has_the_default_format(self) -> None:
        doc = self.book('<sheetProtection sheet="1"/>', cell_xfs=self.XFS)
        self.assertTrue(self.hidden(doc, "Z9", expected_hidden=False))
        self.assertFalse(self.hidden(doc, "Z9", expected_hidden=True))

    def test_a_missing_sheet_answers_neither_form(self) -> None:
        doc = self.book('<sheetProtection sheet="1"/>', cell_xfs=self.XFS)
        for expected in (True, False):
            self.assertFalse(
                self.check(
                    doc, "excel_cell_formula_hidden", sheet="缺失", address_range="A1",
                    expected_hidden=expected,
                )
            )


class RowAndColumnFormatTests(ExcelProtectionCase):
    """A cell the worksheet does not write takes its row's, else its column's, format."""

    STYLES = (
        f'<styleSheet xmlns="{S}"><cellXfs><xf/>'
        '<xf applyProtection="1"><protection locked="0"/></xf>'
        '<xf applyProtection="1"><protection locked="0" hidden="1"/></xf>'
        "</cellXfs></styleSheet>"
    )

    def book(self, body: str) -> OpenXmlPackage:
        doc = self.workbook(body + '<sheetProtection sheet="1"/>')
        path = Path(doc.filename)
        doc.close()
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr("xl/styles.xml", self.STYLES)
        return OpenXmlPackage(path)

    def locked(self, doc: OpenXmlPackage, cells: str, expected: bool) -> bool:
        return self.check(
            doc, "excel_cell_array_locked", sheet="工资表", address_range=cells, expected_locked=expected,
        )

    def test_an_unlocked_column_unlocks_its_empty_cells(self) -> None:
        doc = self.book('<cols><col min="2" max="3" style="1"/></cols><sheetData/>')
        self.assertTrue(self.locked(doc, "B2:C40", False))
        self.assertTrue(self.locked(doc, "A2", True))

    def test_a_row_format_wins_over_the_column_only_with_custom_format(self) -> None:
        doc = self.book(
            '<cols><col min="2" max="2" style="1"/></cols><sheetData>'
            '<row r="3" s="0" customFormat="1"/><row r="4" s="0"/></sheetData>'
        )
        self.assertTrue(self.locked(doc, "B3", True))
        self.assertTrue(self.locked(doc, "B4", False))

    def test_a_written_cell_keeps_its_own_format(self) -> None:
        doc = self.book(
            '<cols><col min="2" max="2" style="1"/></cols>'
            '<sheetData><row r="5"><c r="B5" s="0"/></row></sheetData>'
        )
        self.assertTrue(self.locked(doc, "B5", True))
        self.assertTrue(
            self.check(doc, "excel_cell_formula_hidden", sheet="工资表", address_range="B6", expected_hidden=False)
        )


if __name__ == "__main__":
    unittest.main()
