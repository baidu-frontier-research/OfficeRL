from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import data_validation
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


def validation(sqref: str, **attributes: str) -> str:
    """One data validation over a range, stating whatever the test needs.

    Its error alert is on, as Excel's and LibreOffice's dialogs tick it,
    unless the test states otherwise.
    """
    attributes = {"showErrorMessage": "1", **attributes}
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    return f'<dataValidation sqref="{sqref}"{stated}/>'


class ExcelDataValidationCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        validations: str,
        *,
        sheet_name: str = "报名表",
        other_sheets: dict[str, str] | None = None,
        defined_names: str = "",
        extension: str = "",
        date1904: bool = False,
    ) -> OpenXmlPackage:
        """A workbook whose first worksheet carries the stated validations.

        ``other_sheets`` maps further worksheets to their ``sheetData`` body,
        ``extension`` is the first worksheet's ``extLst`` body, and
        ``date1904`` counts the workbook's dates from 1904.
        """
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        names = [sheet_name, *(other_sheets or {})]
        properties = '<workbookPr date1904="1"/>' if date1904 else ""
        entries = "".join(
            f'<sheet name="{name}" sheetId="{index}" r:id="rId{index}"/>'
            for index, name in enumerate(names, start=1)
        )
        rels = "".join(
            f'<Relationship Id="rId{index}" Type="{WORKSHEET_TYPE}" '
            f'Target="worksheets/sheet{index}.xml"/>'
            for index in range(1, len(names) + 1)
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">'
                f'{properties}<sheets>{entries}</sheets>'
                f'{f"<definedNames>{defined_names}</definedNames>" if defined_names else ""}'
                "</workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">{rels}</Relationships>',
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/>'
                f'{f"<dataValidations>{validations}</dataValidations>" if validations else ""}'
                f'{f"<extLst>{extension}</extLst>" if extension else ""}</worksheet>',
            )
            for index, name in enumerate(names[1:], start=2):
                archive.writestr(
                    f"xl/worksheets/sheet{index}.xml",
                    f'<worksheet xmlns="{S}"><sheetData>{other_sheets[name]}</sheetData></worksheet>',
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in data_validation.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class DataValidationKindTests(ExcelDataValidationCase):
    def test_a_validation_stating_no_operator_compares_between(self) -> None:
        # What openpyxl's DataValidation(type="decimal", formula1="0", formula2="100") writes.
        book = self.workbook(
            '<dataValidation showErrorMessage="1" type="decimal" sqref="C6:C25"><formula1>0</formula1>'
            "<formula2>100</formula2></dataValidation>"
        )
        self.assertTrue(
            self.check(
                book, "excel_data_validation_kind", sheet="报名表", address="C6:C25",
                expected_type="decimal", expected_operator="between",
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_data_validation_kind", sheet="报名表", address="C6:C25",
                expected_type="decimal", expected_operator="notBetween",
            )
        )

    def test_a_validation_that_restricts_nothing_or_hides_its_list_does_not_answer(self) -> None:
        # openpyxl's DataValidation leaves showErrorMessage off; showDropDown="1" hides the arrow.
        # A list still offers its drop-down with the alert off, so it answers then.
        for attributes, expected in (
            ({}, True),
            ({"showErrorMessage": "0"}, True),
            ({"showErrorMessage": "false"}, True),
            ({"showDropDown": "1"}, False),
            ({"showDropDown": "1", "showErrorMessage": "0"}, False),
            ({"showDropDown": "false"}, True),
        ):
            with self.subTest(attributes=attributes):
                book = self.workbook(
                    validation("C6:C25", type="list", **attributes).replace(
                        "/>", '><formula1>"Yes,No"</formula1></dataValidation>'
                    )
                )
                for name, stated in (
                    ("excel_data_validation_kind", {"expected_type": "list"}),
                    ("excel_data_validation_formula", {"expected_formula": '"Yes,No"'}),
                    ("excel_data_validation_formula", {"expected_formula": "Yes"}),
                ):
                    self.assertEqual(
                        self.check(book, name, sheet="报名表", address="C6:C25", **stated), expected
                    )
        # The drop-down switch belongs to a list; a whole-number validation ignores it.
        book = self.workbook(validation("C6:C25", type="whole", showDropDown="1"))
        self.assertTrue(
            self.check(book, "excel_data_validation_kind", sheet="报名表", address="C6:C25", expected_type="whole")
        )
        # A whole-number validation with its alert off accepts any entry: it restricts nothing.
        for alert, expected in (("0", False), ("1", True)):
            with self.subTest(alert=alert):
                book = self.workbook(
                    validation("C6:C25", type="whole", operator="between", showErrorMessage=alert).replace(
                        "/>", "><formula1>1</formula1><formula2>10</formula2></dataValidation>"
                    )
                )
                for name, stated in (
                    ("excel_data_validation_kind", {"expected_type": "whole"}),
                    ("excel_data_validation_formula", {"expected_formula": "1"}),
                ):
                    self.assertEqual(
                        self.check(book, name, sheet="报名表", address="C6:C25", **stated), expected
                    )


class DataValidationSelectionTests(ExcelDataValidationCase):
    def kind(self, book: OpenXmlPackage, **params: object) -> bool:
        return self.check(book, "excel_data_validation_kind", expected_type="whole", **params)

    def test_a_range_is_the_validated_cells_however_the_areas_are_listed(self) -> None:
        for stored in (
            validation("A1:A10 C1:C10", type="whole"),
            validation("C1:C10 A1:A10", type="whole"),
            validation("A1:A10", type="whole") + validation("C1:C10", type="whole"),
            validation("A1:A5 A6:A10 C1:C10", type="whole"),
        ):
            with self.subTest(stored=stored):
                book = self.workbook(stored)
                self.assertTrue(self.kind(book, sheet="报名表", address="A1:A10 C1:C10"))
                self.assertTrue(self.kind(book, sheet="报名表", address="C1:C10,A1:A10"))

    def test_a_range_is_not_met_by_another_range(self) -> None:
        book = self.workbook(validation("A1:A20", type="whole") + validation("B1:B10", type="list"))
        self.assertFalse(self.kind(book, sheet="报名表", address="A1:A10"))
        self.assertFalse(self.kind(book, sheet="报名表", address="A1:A30"))
        self.assertFalse(self.kind(book, sheet="报名表", address="A1:B10"))
        self.assertTrue(self.kind(book, sheet="报名表", address="A5"))

    def test_a_validation_elsewhere_on_the_sheet_is_not_about_the_range(self) -> None:
        book = self.workbook(validation("A1:A10 H1:H5", type="whole"))
        self.assertTrue(self.kind(book, sheet="报名表", address="A1:A10"))

    def test_the_sheet_is_read_by_any_name_offered_or_every_sheet_without_one(self) -> None:
        book = self.workbook(validation("A1:A10", type="whole"), sheet_name="Registration")
        self.assertTrue(self.kind(book, sheet="报名表|Registration", address="A1:A10"))
        self.assertTrue(self.kind(book, address="A1:A10"))
        self.assertFalse(self.kind(book, sheet="报名表", address="A1:A10"))

    def test_a_cell_validations_disagree_on_is_validated_neither_way(self) -> None:
        # A cell keeps one validation: LibreOffice keeps the last one listed, and which one Excel
        # keeps is not known.
        listed = validation("A1:A10", type="list", allowBlank="1")
        whole = validation("A1:A10", type="whole", allowBlank="0")
        book = self.workbook(listed + whole)
        for params in ({"address": "A1:A10"}, {"address": "A5"}, {}):
            for expected_type in ("list", "whole"):
                with self.subTest(params=params, expected_type=expected_type):
                    self.assertFalse(
                        self.check(
                            book, "excel_data_validation_kind", sheet="报名表", expected_type=expected_type, **params
                        )
                    )
        for allow_blank in (True, False):
            with self.subTest(allow_blank=allow_blank):
                self.assertFalse(
                    self.check(
                        book, "excel_data_validation_allow_blank", sheet="报名表", address="A1:A10",
                        expected_allow_blank=allow_blank,
                    )
                )
        # Validations agreeing on what is asked leave it decided, and the cells only one of them
        # covers are that one's.
        prompted = validation("A1:A10", type="whole", showInputMessage="1", prompt="请输入")
        self.assertTrue(self.kind(self.workbook(whole + prompted), sheet="报名表", address="A1:A10"))
        partly = self.workbook(listed + validation("A8:A10", type="whole"))
        self.assertFalse(self.kind(partly, sheet="报名表", address="A8:A10"))
        self.assertFalse(self.kind(partly, sheet="报名表"))
        list_kind = dict(sheet="报名表", expected_type="list")
        self.assertTrue(self.check(partly, "excel_data_validation_kind", address="A3", **list_kind))
        self.assertFalse(self.check(partly, "excel_data_validation_kind", address="A9", **list_kind))
        self.assertTrue(self.check(partly, "excel_data_validation_kind", **list_kind))


class DataValidationErrorTests(ExcelDataValidationCase):
    def test_an_alert_that_is_switched_off_is_never_shown(self) -> None:
        stated = {
            "sheet": "报名表", "address": "H4:H30",
            "expected_message": "Choose a listed case status.", "expected_style": "stop",
        }
        # openpyxl's default: the message is stored and showErrorMessage is 0.
        silent = self.workbook(
            validation("H4:H30", type="list", showErrorMessage="0", errorStyle="stop",
                       error="Choose a listed case status.")
        )
        self.assertFalse(self.check(silent, "excel_data_validation_error", **stated))
        shown = self.workbook(
            validation("H4:H30", type="list", showErrorMessage="1",
                       error="Choose a listed case status.")
        )
        self.assertTrue(self.check(shown, "excel_data_validation_error", **stated))


class DataValidationPromptTests(ExcelDataValidationCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            validation(
                "B2:B20",
                type="list",
                showInputMessage="1",
                promptTitle="性别",
                prompt="请从下拉列表中选择",
            )
            + validation(
                "C2:C20",
                type="whole",
                promptTitle="年龄",
                prompt="请输入 18 到 60 之间的整数",
            )
        )

    def test_the_message_and_the_title_are_both_asserted(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_data_validation_prompt",
                sheet="报名表",
                address="B2",
                expected_message="请从下拉列表中选择",
                expected_title="性别",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_data_validation_prompt",
                sheet="报名表",
                address="B2",
                expected_message="请从下拉列表中选择",
                expected_title="年龄",
            )
        )

    def test_a_message_stored_but_switched_off_is_not_shown(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_data_validation_prompt",
                sheet="报名表",
                address="C2",
                expected_message="请输入 18 到 60 之间的整数",
            )
        )

    def test_the_title_alone_can_be_asked_about(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_data_validation_prompt",
                sheet="报名表",
                address="B2",
                expected_title="性别",
            )
        )

    def test_text_is_compared_with_whitespace_and_case_ignored(self) -> None:
        self.assertTrue(
            self.check(
                self.workbook(
                    validation(
                        "A1",
                        showInputMessage="true",
                        prompt="Enter A Code",
                    )
                ),
                "excel_data_validation_prompt",
                sheet="报名表",
                address="A1",
                expected_message="enter acode",
            )
        )

    def test_a_rule_stating_neither_message_nor_title_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_data_validation_prompt",
                sheet="报名表",
                address="B2",
            )
        )

    def test_a_validation_on_another_range_is_not_read(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_data_validation_prompt",
                sheet="报名表",
                address="Z9",
                expected_message="请从下拉列表中选择",
            )
        )

class DataValidationAllowBlankTests(ExcelDataValidationCase):
    def test_the_setting_is_read_off_its_own_attribute(self) -> None:
        book = self.workbook(
            validation("B2:B20", type="list", allowBlank="1")
            + validation("C2:C20", type="whole", allowBlank="0")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_data_validation_allow_blank",
                sheet="报名表",
                address="B2",
                expected_allow_blank=True,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_data_validation_allow_blank",
                sheet="报名表",
                address="C2",
                expected_allow_blank=False,
            )
        )

    def test_a_validation_stating_nothing_does_not_ignore_blanks(self) -> None:
        book = self.workbook(validation("D2:D20", type="whole"))
        self.assertTrue(
            self.check(
                book,
                "excel_data_validation_allow_blank",
                sheet="报名表",
                address="D2",
                expected_allow_blank=False,
            )
        )

    def test_an_address_with_no_validation_matches_nothing(self) -> None:
        book = self.workbook(validation("B2:B20", type="list", allowBlank="1"))
        for expected in (True, False):
            with self.subTest(expected_allow_blank=expected):
                self.assertFalse(
                    self.check(
                        book,
                        "excel_data_validation_allow_blank",
                        sheet="报名表",
                        address="Z9",
                        expected_allow_blank=expected,
                    )
                )


    def test_not_ignoring_blanks_without_an_address_is_asked_of_every_validation(self) -> None:
        book = self.workbook(
            validation("B2:B20", type="list", allowBlank="1") + validation("C2:C20", type="whole", allowBlank="0")
        )
        self.assertTrue(
            self.check(book, "excel_data_validation_allow_blank", sheet="报名表", expected_allow_blank=True)
        )
        self.assertFalse(
            self.check(book, "excel_data_validation_allow_blank", sheet="报名表", expected_allow_blank=False)
        )
        strict = self.workbook(validation("C2:C20", type="whole", allowBlank="0") + validation("D2:D20", type="whole"))
        self.assertTrue(
            self.check(strict, "excel_data_validation_allow_blank", sheet="报名表", expected_allow_blank=False)
        )
        empty = self.workbook("")
        self.assertFalse(
            self.check(empty, "excel_data_validation_allow_blank", sheet="报名表", expected_allow_blank=False)
        )

class DataValidationFormulaTests(ExcelDataValidationCase):
    def book(self, formula: str) -> OpenXmlPackage:
        return self.workbook(
            f'<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>{formula}</formula1>'
            "</dataValidation>"
        )

    def test_a_longer_source_range_is_not_the_range_asked_for(self) -> None:
        self.assertFalse(
            self.check(
                self.book("Lists!$A$2:$A$80"),
                "excel_data_validation_formula",
                sheet="报名表",
                address="C7:C20",
                formula_index=1,
                expected_formula="Lists!$A$2:$A$8",
            )
        )
        self.assertTrue(
            self.check(
                self.book("Lists!$A$2:$A$8"),
                "excel_data_validation_formula",
                sheet="报名表",
                address="C7:C20",
                formula_index=1,
                expected_formula="Lists!$A$2:$A$8",
            )
        )

    def test_a_formula_bar_spelling_is_the_stored_formula(self) -> None:
        for stored, stated in (
            ("Lists!$A$2:$A$6", "='Lists'!$A$2:$A$6"),
            ("ProductList", "=ProductList"),
            ('"Active,On hold,Closed"', '"Active,On hold,Closed"'),
        ):
            with self.subTest(stated=stated):
                self.assertTrue(
                    self.check(
                        self.book(stored), "excel_data_validation_formula", sheet="报名表",
                        address="C7:C20", expected_formula=stated,
                    )
                )

    def test_a_source_naming_no_sheet_is_on_the_validations_own_sheet(self) -> None:
        """Excel stores a same-sheet source without the sheet's name."""
        for stored, stated, expected in (
            ("$A$2:$A$4", "报名表!$A$2:$A$4", True),
            ("报名表!$A$2:$A$4", "$A$2:$A$4", True),
            ("$A$2:$A$4", "='报名表'!$A$2:$A$4", True),
            ("$A$2:$A$4", "Lists!$A$2:$A$4", False),
            ("Lists!$A$2:$A$4", "$A$2:$A$4", False),
        ):
            with self.subTest(stored=stored, stated=stated):
                self.assertEqual(
                    self.check(
                        self.book(stored), "excel_data_validation_formula", sheet="报名表",
                        address="C7:C20", expected_formula=stated,
                    ),
                    expected,
                )

    def test_a_relative_reference_moves_with_each_validated_cell(self) -> None:
        """Each cell reads the formula moved to it, so anchoring matters where it moves a reference."""

        def custom(sqref: str, formula: str) -> OpenXmlPackage:
            return self.workbook(
                f'<dataValidation showErrorMessage="1" type="custom" sqref="{sqref}"><formula1>{formula}</formula1></dataValidation>'
            )

        for sqref, stored, address, stated, expected in (
            ("A1:A10", "COUNTIF(A1:A10,A1)=1", "A1:A10", "COUNTIF($A$1:$A$10,A1)=1", False),
            ("A1:A10", "COUNTIF($A$1:$A$10,A1)=1", "A1:A10", "COUNTIF($A$1:$A$10,$A$1)=1", False),
            ("A1:A10", "COUNTIF($A$1:$A$10,A1)=1", "A1:A10", "=countif( $A$1:$A$10, A1 )=1", True),
            # Down one column the column's anchor moves nothing.
            ("A1:A10", "COUNTIF(A$1:A$10,A1)=1", "A1:A10", "COUNTIF($A$1:$A$10,$A1)=1", True),
            ("A1:B10", "COUNTIF(A$1:A$10,A1)=1", "A1:B10", "COUNTIF($A$1:$A$10,A1)=1", False),
            # A single cell reads one formula however it is anchored, written for that cell.
            ("A1:A10", "COUNTIF(A1:A10,A1)=1", "A4", "COUNTIF($A$4:$A$13,$A$4)=1", True),
            ("A1:A10", "COUNTIF($A$1:$A$10,A1)=1", "A4", "COUNTIF($A$1:$A$10,A1)=1", False),
        ):
            with self.subTest(stored=stored, address=address, stated=stated):
                self.assertEqual(
                    self.check(
                        custom(sqref, stored), "excel_data_validation_formula", sheet="报名表",
                        address=address, expected_formula=stated,
                    ),
                    expected,
                )
        choices = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{value}</t></is></c></row>'
            for index, value in enumerate(("Red", "Green", "Blue"), start=1)
        )
        for stored, expected in (("Lists!A1:A3", False), ("Lists!$A$1:$A$3", True), ("'Lists'!A$1:A$3", True)):
            with self.subTest(stored=stored):
                book = self.workbook(
                    f'<dataValidation showErrorMessage="1" type="list" sqref="C1:C10"><formula1>{stored}</formula1></dataValidation>',
                    other_sheets={"Lists": choices},
                )
                for stated in ("Lists!$A$1:$A$3", '"Red,Green,Blue"'):
                    self.assertEqual(
                        self.check(
                            book, "excel_data_validation_formula", sheet="报名表",
                            address="C1:C10", expected_formula=stated,
                        ),
                        expected,
                    )

    def test_a_list_of_choices_is_compared_whole(self) -> None:
        book = self.book('"Open,In progress,Complete,Not applicable,Waived"')
        self.assertFalse(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                expected_formula="Open,In progress,Complete,Not applicable",
            )
        )
        self.assertTrue(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                expected_formula="Open, In progress, Complete, Not applicable, Waived",
            )
        )

    def test_a_source_range_holding_the_choices_is_the_same_list(self) -> None:
        choices = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{value}</t></is></c></row>'
            for index, value in enumerate(("Active", "On hold", "Closed"), start=2)
        )
        book = self.workbook(
            '<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>StatusList</formula1></dataValidation>',
            other_sheets={"Lists": choices},
            defined_names='<definedName name="StatusList">Lists!$A$2:$A$4</definedName>',
        )
        self.assertTrue(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                expected_formula='"Active,On hold,Closed"',
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                expected_formula='"Active,Closed"',
            )
        )

    def test_a_whole_column_source_offers_the_cells_the_sheet_stores_in_it(self) -> None:
        # Written out of order, with a blank cell and a value in the next column.
        choices = (
            '<row r="3"><c r="A3" t="inlineStr"><is><t>Blue</t></is></c></row>'
            '<row r="1"><c r="A1" t="inlineStr"><is><t>Red</t></is></c>'
            '<c r="B1" t="inlineStr"><is><t>Other</t></is></c></row>'
            '<row r="2"><c r="A2" t="inlineStr"><is><t>Green</t></is></c></row><row r="5"><c r="A5"/></row>'
        )
        for source in ("Lists!$A:$A", "Lists!A:A"):
            book = self.workbook(
                f'<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>{source}</formula1>'
                "</dataValidation>",
                other_sheets={"Lists": choices},
            )
            for stated, expected in (
                ('"Red,Green,Blue"', True),
                ("Green", True),
                ("Other", False),
                ('"Red,Blue,Green"', False),
            ):
                with self.subTest(source=source, stated=stated):
                    self.assertEqual(
                        self.check(
                            book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                            expected_formula=stated,
                        ),
                        expected,
                    )

    def test_a_name_spelled_in_any_script_is_resolved(self) -> None:
        choices = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{value}</t></is></c></row>'
            for index, value in enumerate(("销售部", "技术部", "财务部"), start=1)
        )
        book = self.workbook(
            '<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>部门列表</formula1>'
            "</dataValidation>",
            other_sheets={"Lists": choices},
            defined_names='<definedName name="部门列表">Lists!$A$1:$A$3</definedName>',
        )
        for stated, expected in (
            ("部门列表", True),
            ("Lists!$A$1:$A$3", True),
            ("销售部,技术部,财务部", True),
            ("技术部", True),
            ("Lists!$A$1:$A$4", False),
            ("市场部", False),
        ):
            with self.subTest(stated=stated):
                self.assertEqual(
                    self.check(
                        book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                        expected_formula=stated,
                    ),
                    expected,
                )

    def test_one_plain_choice_asks_that_the_list_offer_it(self) -> None:
        stated = {"sheet": "报名表", "address": "C7:C20", "expected_formula": "Offer"}
        for stored, expected in (
            ('"New,Onsite,Decision,Declined,Offer"', True),
            ('"New,Onsite,Offer pending"', False),
            ('"New,Onsite,Decision"', False),
        ):
            with self.subTest(stored=stored):
                self.assertEqual(
                    self.check(self.book(stored), "excel_data_validation_formula", **stated), expected
                )
        choices = "".join(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{value}</t></is></c></row>'
            for index, value in enumerate(("Screen", "Offer"), start=2)
        )
        ranged = self.workbook(
            '<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>Lists!$A$2:$A$3</formula1></dataValidation>',
            other_sheets={"Lists": choices},
        )
        self.assertTrue(self.check(ranged, "excel_data_validation_formula", **stated))
        # The same text in a validation that is not a drop-down offers nothing.
        self.assertFalse(
            self.check(
                self.workbook(
                    '<dataValidation showErrorMessage="1" type="custom" sqref="C7:C20"><formula1>"Offer,Hold"</formula1></dataValidation>'
                ),
                "excel_data_validation_formula",
                **stated,
            )
        )

    def test_a_quoted_or_named_single_choice_is_still_the_whole_formula(self) -> None:
        book = self.book('"Offer,Hold"')
        for expected_formula in ('"Offer"', "=Offer"):
            with self.subTest(expected_formula=expected_formula):
                self.assertFalse(
                    self.check(
                        book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                        expected_formula=expected_formula,
                    )
                )
        named = self.workbook(
            '<dataValidation showErrorMessage="1" type="list" sqref="C7:C20"><formula1>"StatusList,Other"</formula1></dataValidation>',
            other_sheets={"Lists": ""},
            defined_names='<definedName name="StatusList">Lists!$A$2:$A$4</definedName>',
        )
        self.assertFalse(
            self.check(
                named, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                expected_formula="StatusList",
            )
        )

    def test_a_numeric_bound_is_compared_by_the_number_it_comes_to(self) -> None:
        # The dialogs store a typed date or time as its serial; a formula states it as a call.
        def bound(kind: str, formula: str) -> OpenXmlPackage:
            return self.workbook(
                f'<dataValidation showErrorMessage="1" type="{kind}" operator="greaterThanOrEqual" sqref="C7:C20">'
                f"<formula1>{formula}</formula1></dataValidation>"
            )

        for kind, stored, stated in (
            ("date", "45292", "DATE(2024,1,1)"),
            ("date", "DATE(2024,1,1)", "45292"),
            ("date", "DATE(2024,1,1)", "=DATEVALUE(\"2024-01-01\")"),
            ("date", "45292.375", "DATE(2024,1,1)+TIME(9,0,0)"),
            ("time", "0.375", "TIME(9,0,0)"),
            ("decimal", "1.5", "1.50"),
            ("whole", "100", "1E2"),
        ):
            with self.subTest(stored=stored, stated=stated):
                self.assertTrue(
                    self.check(
                        bound(kind, stored), "excel_data_validation_formula", sheet="报名表",
                        address="C7:C20", expected_formula=stated,
                    )
                )
        for kind, stored, stated in (
            ("date", "45293", "DATE(2024,1,1)"),
            ("date", "2024-1-1", "DATE(2024,1,1)"),
            ("date", "B1", "45292"),
            ("list", "45292", "DATE(2024,1,1)"),
        ):
            with self.subTest(stored=stored, stated=stated):
                self.assertFalse(
                    self.check(
                        bound(kind, stored), "excel_data_validation_formula", sheet="报名表",
                        address="C7:C20", expected_formula=stated,
                    )
                )

    def test_a_date_bound_is_counted_in_the_workbook_s_date_system(self) -> None:
        # Excel's dialog stores 2024-01-01 as 43830 in a workbook counting from 1904, 45292 otherwise.
        for date1904, stored, other in ((True, "43830", "45292"), (False, "45292", "43830")):
            book = self.workbook(
                '<dataValidation showErrorMessage="1" type="date" operator="between" sqref="C7:C20">'
                f"<formula1>{stored}</formula1><formula2>DATE(2024,12,31)</formula2></dataValidation>",
                date1904=date1904,
            )
            for formula_index, stated, expected in (
                (1, "DATE(2024,1,1)", True),
                (1, 'DATEVALUE("2024-01-01")', True),
                (1, stored, True),
                (1, other, False),
                (2, "45657" if not date1904 else "44195", True),
            ):
                with self.subTest(date1904=date1904, stated=stated):
                    self.assertEqual(
                        self.check(
                            book, "excel_data_validation_formula", sheet="报名表", address="C7:C20",
                            formula_index=formula_index, expected_formula=stated,
                        ),
                        expected,
                    )

    def test_the_sign_of_an_exponent_does_not_split_a_bound(self) -> None:
        book = self.workbook(
            '<dataValidation showErrorMessage="1" type="decimal" operator="lessThanOrEqual" sqref="C7:C20">'
            "<formula1>100.5</formula1></dataValidation>"
        )
        for stated in ("1E+2+0.5", "1.005e+2", "0.5+1E+2"):
            with self.subTest(stated=stated):
                self.assertTrue(
                    self.check(
                        book, "excel_data_validation_formula", sheet="报名表",
                        address="C7:C20", expected_formula=stated,
                    )
                )
        self.assertFalse(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表",
                address="C7:C20", expected_formula="1E+2",
            )
        )

    def test_a_validation_in_the_extension_list_is_read(self) -> None:
        # Excel's form for a list whose source is on another sheet.
        extension = (
            '<ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            'uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" '
            'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            '<x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Lists!$A$2:$A$6</xm:f>'
            "</x14:formula1><xm:sqref>D5:D15</xm:sqref></x14:dataValidation></x14:dataValidations></ext>"
        )
        book = self.workbook("", extension=extension)
        self.assertTrue(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="D5:D15",
                expected_formula="Lists!$A$2:$A$6",
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_data_validation_formula", sheet="报名表", address="D5:D16",
                expected_formula="Lists!$A$2:$A$6",
            )
        )


if __name__ == "__main__":
    unittest.main()
