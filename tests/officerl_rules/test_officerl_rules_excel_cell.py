from __future__ import annotations

import datetime as dt
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import excel_dom
from officerl_rules.excel_rules import cell as cell_rules
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


def cell(reference: str, *, value: str = "", kind: str = "", style: int | None = None) -> str:
    """One worksheet cell, optionally typed and optionally styled."""
    attributes = f' t="{kind}"' if kind else ""
    attributes += f' s="{style}"' if style is not None else ""
    body = f"<v>{value}</v>" if value != "" else ""
    if kind == "inlineStr":
        body = f"<is><t>{value}</t></is>"
    return f'<c r="{reference}"{attributes}>{body}</c>'


def row(index: int, cells: str, **attributes: str) -> str:
    """One worksheet row, with whatever height and visibility it states."""
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    return f'<row r="{index}"{stated}>{cells}</row>'


def sheet(
    cells: str = "",
    *,
    columns: str = "",
    properties: str = "",
    merges: str = "",
    hyperlinks: str = "",
) -> str:
    """One worksheet: its properties, its columns, its cells and its links."""
    return (
        f"{properties}"
        f'{f"<cols>{columns}</cols>" if columns else ""}'
        f"<sheetData>{cells}</sheetData>"
        f'{f"<mergeCells>{merges}</mergeCells>" if merges else ""}'
        f'{f"<hyperlinks>{hyperlinks}</hyperlinks>" if hyperlinks else ""}'
    )


def column(first: int, last: int, **attributes: str) -> str:
    """One span of columns and what it states about them."""
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    return f'<col min="{first}" max="{last}"{stated}/>'


def alignment(**attributes: str) -> str:
    """One cell format that states nothing but an alignment."""
    stated = " ".join(f'{name}="{value}"' for name, value in attributes.items())
    return f"<xf><alignment {stated}/></xf>"


def hyperlink(reference: str, **attributes: str) -> str:
    """One hyperlink the worksheet records over a cell or a range."""
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    return f'<hyperlink ref="{reference}"{stated}/>'


def styles(
    *,
    fonts: str = "<font/>",
    borders: str = "<border/>",
    cell_xfs: str = "<xf/>",
) -> str:
    """A styles part holding only the tables the cell rules read."""
    return (
        f'<styleSheet xmlns="{S}">'
        f"<fonts>{fonts}</fonts>"
        f'<fills><fill><patternFill patternType="none"/></fill></fills>'
        f"<borders>{borders}</borders>"
        f"<cellXfs>{cell_xfs}</cellXfs>"
        "</styleSheet>"
    )


class ExcelCellCase(unittest.TestCase):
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
        sheet_relationships: dict[str, str] | None = None,
        workbook_properties: str = "",
    ) -> OpenXmlPackage:
        """Build a workbook out of worksheet bodies and one styles part.

        ``sheet_relationships`` gives a worksheet, by name, the body of its
        relationships part; ``workbook_properties`` is markup put before the
        workbook's sheet list, such as its ``workbookPr``.
        """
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
        rels += f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>'
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">'
                f"{workbook_properties}<sheets>{entries}</sheets></workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">{rels}</Relationships>',
            )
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
                if name in (sheet_relationships or {}):
                    archive.writestr(
                        f"xl/worksheets/_rels/sheet{index}.xml.rels",
                        f'<Relationships xmlns="{RELATIONSHIPS}">'
                        f"{sheet_relationships[name]}</Relationships>",
                    )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class CellTextTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "名单": sheet(
                    row(1, cell("A1", value="0", kind="s") + cell("B1", value="1", kind="s"))
                    + row(2, cell("A2", value="2", kind="s")),
                ),
                "备份": sheet(row(1, cell("A1", value="3", kind="s"))),
            },
            shared_strings="<si><t>男</t></si><si><t> 女 </t></si>"
            "<si><t>研发 部</t></si><si><t>男</t></si>",
        )

    def test_one_cell_holds_the_expected_text(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="A1",
                expected_texts=["男"],
            )
        )

    def test_whitespace_and_case_are_ignored(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="B1",
                expected_texts=["女"],
            )
        )

    def test_one_expectation_applies_to_every_address(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="A1|A2",
                expected_texts=["男|研发部"],
            )
        )

    def test_expectations_are_read_in_the_order_the_addresses_are_named(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A1|A2",
                expected_texts=["男", "研发部"],
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A1|A2",
                expected_texts=["研发部", "男"],
            )
        )

    def test_a_list_that_matches_neither_one_nor_every_address_states_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="A1|A2",
                expected_texts=["男", "研发部", "女"],
            )
        )

    def test_containment_finds_the_text_inside_a_longer_value(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A2",
                expected_texts=["研发"],
                match="contains",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A2",
                expected_texts=["研发"],
            )
        )

    def test_a_negated_relation_holds_against_every_stated_value(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A1",
                expected_texts=["女|研发部"],
                match="not_equals",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_text",
                sheet="名单",
                addresses="A1",
                expected_texts=["女|男"],
                match="not_equals",
            )
        )

    def test_a_cell_that_is_not_there_holds_no_text(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="Z9",
                expected_texts=["男"],
            )
        )

    def test_a_logical_value_reads_as_the_true_or_false_it_shows(self) -> None:
        # A recalculated =A1=0 is stored t="b" with 1, and shows TRUE.
        doc = self.workbook(
            {
                "名单": sheet(
                    row(
                        1,
                        cell("A1", value="0")
                        + '<c r="B1" t="b"><f>A1=0</f><v>1</v></c>'
                        + cell("C1", value="0", kind="b")
                        + cell("D1", value="1"),
                    )
                ),
            },
        )
        for address, shown in (("B1", "TRUE"), ("C1", "FALSE")):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(doc, "excel_cell_text", sheet="名单", addresses=address, expected_texts=[shown])
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_text", sheet="名单", addresses=address,
                        expected_texts=[shown], match="not_equals",
                    )
                )
        self.assertFalse(
            self.check(doc, "excel_cell_text", sheet="名单", addresses="B1", expected_texts=["1"])
        )
        self.assertFalse(
            self.check(doc, "excel_cell_text", sheet="名单", addresses="D1", expected_texts=["TRUE"])
        )

    def test_one_worksheet_of_several_satisfying_the_rule_is_enough(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="备份|名单",
                addresses="A1",
                expected_texts=["男"],
            )
        )

    def test_a_worksheet_that_is_not_in_the_workbook_selects_none(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="不存在",
                addresses="A1",
                expected_texts=["男"],
            )
        )

    def test_a_rule_naming_no_cell_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_text",
                sheet="名单",
                addresses="",
                expected_texts=["男"],
            )
        )


class CellNumberTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "统计": sheet(
                    row(
                        1,
                        cell("A1", value="2100")
                        + cell("B1", value="96.204")
                        + cell("C1", value="0.125")
                        + cell("D1", value="1", kind="s"),
                    )
                ),
            },
            shared_strings="<si><t>合计</t></si>",
        )

    def test_a_number_is_compared_at_the_stated_precision(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_number",
                sheet="统计",
                addresses="B1",
                expected_numbers=["96.20"],
                precision=2,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_number",
                sheet="统计",
                addresses="B1",
                expected_numbers=["96.20"],
                precision=3,
            )
        )

    def test_a_thousands_separator_is_dropped(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_number",
                sheet="统计",
                addresses="A1",
                expected_numbers=["2,100"],
                precision=2,
            )
        )

    def test_a_half_rounds_away_from_zero(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_number",
                sheet="统计",
                addresses="C1",
                expected_numbers=["0.13"],
                precision=2,
            )
        )

    def test_alternative_spellings_of_one_number_all_match(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_number",
                sheet="统计",
                addresses="A1",
                expected_numbers=["2100|2100.00"],
                precision=2,
            )
        )

    def test_a_cell_holding_text_holds_no_number(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_number",
                sheet="统计",
                addresses="D1",
                expected_numbers=["1"],
                precision=0,
            )
        )

    def test_a_number_typed_as_text_holds_no_number(self) -> None:
        doc = self.workbook(
            {
                "统计": sheet(
                    row(1, cell("A1", value="0", kind="s") + cell("B1", value="0.82", kind="inlineStr"))
                    + row(2, cell("A2", value="0.82"))
                ),
            },
            shared_strings="<si><t>0.82</t></si>",
        )
        for address in ("A1", "B1"):
            with self.subTest(address=address):
                self.assertFalse(
                    self.check(
                        doc,
                        "excel_cell_number",
                        sheet="统计",
                        addresses=address,
                        expected_numbers=["0.82"],
                        precision=2,
                    )
                )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_number",
                sheet="统计",
                addresses="A2",
                expected_numbers=["0.82"],
                precision=2,
            )
        )

    def test_zero_stated_as_a_number_is_an_expectation(self) -> None:
        doc = self.workbook({"统计": sheet(row(1, cell("A1", value="0") + cell("B1", value="5")))})
        self.assertTrue(
            self.check(
                doc, "excel_cell_number", sheet="统计", addresses="A1|B1", expected_numbers=[0, 5], precision=0
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_number", sheet="统计", addresses="B1|B1", expected_numbers=[0, 5], precision=0
            )
        )

    def test_a_logical_cell_holds_no_number(self) -> None:
        doc = self.workbook({"统计": sheet(row(1, cell("A1", value="1", kind="b")))})
        self.assertFalse(
            self.check(
                doc, "excel_cell_number", sheet="统计", addresses="A1", expected_numbers=["1"], precision=0
            )
        )

    def test_a_precision_past_a_stored_value_states_none(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_number",
                sheet="统计",
                addresses="A1",
                expected_numbers=["2100"],
                precision=16,
            )
        )


class CellDateTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {"日程": sheet(row(1, cell("A1", value="46252") + cell("B1", value="46259")))},
        )

    def test_a_stored_serial_is_rendered_with_the_stated_format(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_date",
                sheet="日程",
                addresses="A1|B1",
                expected_dates=["2026-08-18", "2026-08-25"],
                date_format="yyyy-MM-dd",
            )
        )

    def test_another_format_renders_the_same_date_differently(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_date",
                sheet="日程",
                addresses="A1",
                expected_dates=["2026年8月18日"],
                date_format="yyyy年M月d日",
            )
        )

    def test_a_rule_stating_no_format_states_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_date",
                sheet="日程",
                addresses="A1",
                expected_dates=["2026-08-18"],
                date_format="",
            )
        )

    def test_the_format_is_read_the_way_excel_reads_a_date_format(self) -> None:
        # 46252.6 is 2026-08-18 14:24.
        doc = self.workbook({"日程": sheet(row(1, cell("A1", value="46252.6")))})
        for pattern, expected in (
            ("yyyy-mm-dd", "2026-08-18"),
            ("YYYY-MM-DD", "2026-08-18"),
            ('yyyy"年"m"月"d"日"', "2026年8月18日"),
            ("yy/m/d", "26/8/18"),
            ("yyyy-mm-dd hh:mm", "2026-08-18 14:24"),
            ("HH:MM", "14:24"),
            ("h:mm AM/PM", "2:24 PM"),
            ("上午/下午h:mm", "下午2:24"),
        ):
            with self.subTest(pattern=pattern):
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses="A1",
                        expected_dates=[expected], date_format=pattern,
                    )
                )

    def test_the_section_a_date_is_shown_with_is_read_without_its_brackets(self) -> None:
        # 46252 is 2026-08-18.
        for pattern, expected in (
            ("yyyy/m/d;@", "2026/8/18"),
            ('[$-804]yyyy"年"m"月"d"日"', "2026年8月18日"),
            ("[$-409]m/d/yyyy", "8/18/2026"),
            ("[$-zh-CN]yyyy-m-d", "2026-8-18"),
            ("[Red]yyyy-mm-dd;[Blue]@", "2026-08-18"),
            ('[DBNum1][$-804]yyyy"年"m"月"d"日"', "二〇二六年八月十八日"),
            ("[$-1E000804]yyyy\\年mm\\月dd\\日", "二〇二六年八月十八日"),
        ):
            with self.subTest(pattern=pattern):
                self.assertTrue(
                    self.check(
                        self.book(), "excel_cell_date", sheet="日程", addresses="A1",
                        expected_dates=[expected], date_format=pattern,
                    )
                )

    def test_a_bracketed_part_that_cannot_be_read_compares_nothing(self) -> None:
        for pattern in (
            "[DBNum2][$-804]yyyy-m-d",
            "[$-F800]yyyy-m-d",
            "[$-x-sysdate]yyyy-m-d",
            "[$-1010409]yyyy-m-d",
            "[>=1]yyyy-m-d",
            "[yyyy-m-d",
        ):
            with self.subTest(pattern=pattern):
                self.assertFalse(
                    self.check(
                        self.book(), "excel_cell_date", sheet="日程", addresses="A1",
                        expected_dates=["2026-8-18"], date_format=pattern,
                    )
                )

    def test_chinese_numerals_count_every_field_but_the_year(self) -> None:
        for serial, expected in (("45306", "二〇二四年一月十五日"), ("45657", "二〇二四年十二月三十一日"), ("45677", "二〇二五年一月二十日")):
            with self.subTest(serial=serial):
                self.assertTrue(
                    excel_dom.excel_date_serial_matches(serial, expected, '[DBNum1][$-804]yyyy"年"m"月"d"日"')
                )
        self.assertTrue(excel_dom.excel_date_serial_matches("45306.83716", "二十:五:三十一", "[DBNum1]h:mm:ss"))

    def test_a_format_naming_a_month_by_name_compares_nothing(self) -> None:
        for expected in ("Aug 18", "8 18"):
            self.assertFalse(
                self.check(
                    self.book(), "excel_cell_date", sheet="日程", addresses="A1",
                    expected_dates=[expected], date_format="mmm d",
                )
            )

    def test_a_1904_workbook_counts_its_dates_from_1904(self) -> None:
        # 2026-08-18 is 46252 counted from 1899-12-30 and 44790 from 1904-01-01.
        for flag in ("1", "true"):
            with self.subTest(date1904=flag):
                doc = self.workbook(
                    {"日程": sheet(row(1, cell("A1", value="44790") + cell("B1", value="46252")))},
                    workbook_properties=f'<workbookPr date1904="{flag}"/>',
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses="A1",
                        expected_dates=["2026-08-18"], date_format="yyyy-mm-dd",
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses="B1",
                        expected_dates=["2026-08-18"], date_format="yyyy-mm-dd",
                    )
                )

    def test_a_date_before_march_1900_counts_from_the_day_before_the_epoch(self) -> None:
        # Excel's 1900 has a 29 February at serial 60, so 1900-01-15 is 15 and 1900-03-01 is 61.
        doc = self.workbook(
            {"日程": sheet(row(1, "".join(cell(f"{column}1", value=serial) for column, serial in zip("ABCD", ("15", "59", "61", "60")))))},
        )
        for address, expected in (("A1", "1900-01-15"), ("B1", "1900-02-28"), ("C1", "1900-03-01")):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses=address,
                        expected_dates=[expected], date_format="yyyy-mm-dd",
                    )
                )
        # A day before 1900 is a negative serial LibreOffice counts from 1899-12-30.
        self.assertEqual(excel_dom.excel_serial_of_date(dt.date(1776, 7, 6)), -45101)
        self.assertEqual(excel_dom.excel_serial_of_date(dt.date(1899, 12, 29)), -1)
        for expected in ("1900-02-28", "1900-03-01"):
            with self.subTest(leap_day=expected):
                self.assertFalse(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses="D1",
                        expected_dates=[expected], date_format="yyyy-mm-dd",
                    )
                )
        self.assertTrue(cell_rules.answer_matches("15", "1900-01-15", 2))
        self.assertTrue(cell_rules.answer_matches("61", "1900-03-01", 2))
        self.assertFalse(cell_rules.answer_matches("16", "1900-01-15", 2))

    def test_the_wrong_date_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_date",
                sheet="日程",
                addresses="A1",
                expected_dates=["2026-08-19"],
                date_format="yyyy-MM-dd",
            )
        )

    def test_text_spelling_a_serial_or_a_logical_value_holds_no_date(self) -> None:
        """The text "46252" shows those digits and TRUE shows TRUE, neither the date the serial would be."""
        doc = self.workbook(
            {
                "日程": sheet(
                    row(
                        1,
                        cell("A1", value="0", kind="s")
                        + cell("B1", value="46252", kind="str")
                        + cell("C1", value="46252", kind="inlineStr")
                        + cell("D1", value="1", kind="b")
                        + cell("E1", value="46252"),
                    )
                )
            },
            shared_strings="<si><t>46252</t></si>",
        )
        for address, expected, answer in (
            ("A1", "2026-08-18", False),
            ("B1", "2026-08-18", False),
            ("C1", "2026-08-18", False),
            ("D1", "1900-01-01", False),
            ("E1", "2026-08-18", True),
        ):
            with self.subTest(address=address):
                self.assertIs(
                    self.check(
                        doc, "excel_cell_date", sheet="日程", addresses=address,
                        expected_dates=[expected], date_format="yyyy-mm-dd",
                    ),
                    answer,
                )


class CellPresenceTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "档案": sheet(
                    row(1, cell("A1", value="0", kind="s") + cell("B1"))
                    + row(2, cell("A2", value="7")),
                ),
            },
            shared_strings="<si><t>王</t></si>",
        )

    def test_every_named_cell_has_to_hold_a_value(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_not_empty", sheet="档案", addresses="A1:A2")
        )
        self.assertFalse(
            self.check(book, "excel_cell_not_empty", sheet="档案", addresses="A1:B1")
        )

    def test_emptiness_can_be_asked_for_instead(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_not_empty",
                sheet="档案",
                addresses="B1|C1",
                expected_not_empty=False,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_not_empty",
                sheet="档案",
                addresses="A1",
                expected_not_empty=False,
            )
        )

    def test_an_address_that_names_no_cell_answers_neither_way(self) -> None:
        """A sheet prefix or two cells in one part name no cell, so a negation cannot pass on an empty phantom."""
        book = self.book()
        for stated in ("档案!A1", "A1 A2", "A1,A2", "A1；A2", "A1|档案!B1"):
            for expected in (True, False):
                with self.subTest(addresses=stated, expected_not_empty=expected):
                    self.assertFalse(
                        self.check(
                            book, "excel_cell_not_empty", sheet="档案",
                            addresses=stated, expected_not_empty=expected,
                        )
                    )
            for match in ("equals", "not_equals"):
                with self.subTest(addresses=stated, match=match):
                    self.assertFalse(
                        self.check(
                            book, "excel_cell_text", sheet="档案",
                            addresses=stated, expected_texts=["王"], match=match,
                        )
                    )


class AlignmentTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "标题": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=1)
                        + cell("B1", value="1", style=2)
                        + cell("C1", value="1", style=0)
                        + cell("D1", value="1", style=3),
                    )
                ),
            },
            style_part=styles(
                cell_xfs="<xf/>"
                + alignment(horizontal="center", vertical="center")
                + alignment(horizontal="centerContinuous")
                + alignment(textRotation="255", wrapText="1"),
            ),
        )

    def test_a_horizontal_alignment_is_read_off_its_own_axis(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="A1",
                expected_alignment="center",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="A1",
                expected_alignment="right",
            )
        )

    def test_centring_across_columns_is_not_asked_about(self) -> None:
        # LibreOffice saves Excel's centre-across-selection as plain centring.
        book = self.book()
        self.assertFalse(
            self.check(
                book,
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="B1",
                expected_alignment="centerContinuous",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="B1",
                expected_alignment="center",
            )
        )

    def test_a_cell_stating_no_alignment_keeps_the_format_default(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="C1",
                expected_alignment="general",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_vertical_alignment",
                sheet="标题",
                addresses="C1",
                expected_alignment="bottom",
            )
        )

    def test_a_vertical_alignment_is_read_off_its_own_axis(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_vertical_alignment",
                sheet="标题",
                addresses="A1",
                expected_alignment="center",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_vertical_alignment",
                sheet="标题",
                addresses="B1",
                expected_alignment="center",
            )
        )

    def test_an_alignment_may_be_stated_in_any_casing(self) -> None:
        book = self.book()
        for rule, stated in (
            ("excel_cell_horizontal_alignment", "Center"),
            ("excel_cell_vertical_alignment", "CENTER"),
        ):
            self.assertTrue(
                self.check(book, rule, sheet="标题", addresses="A1", expected_alignment=stated),
                stated,
            )

    def test_an_alignment_the_format_does_not_record_states_nothing(self) -> None:
        book = self.book()
        for stated in ("居中", "centre"):
            self.assertFalse(
                self.check(
                    book,
                    "excel_cell_horizontal_alignment",
                    sheet="标题",
                    addresses="A1",
                    expected_alignment=stated,
                ),
                stated,
            )

    def test_every_named_cell_has_to_be_aligned(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_horizontal_alignment",
                sheet="标题",
                addresses="A1|C1",
                expected_alignment="center",
            )
        )

    def test_stacked_text_is_the_rotation_excel_writes_for_it(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_text_rotation",
                sheet="标题",
                addresses="D1",
                expected_rotation=255,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_text_rotation",
                sheet="标题",
                addresses="A1",
                expected_rotation=0,
            )
        )

    def test_wrapping_is_read_off_the_cell_format(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_word_wrap", sheet="标题", addresses="D1")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_word_wrap",
                sheet="标题",
                addresses="A1",
                expected_wrap=False,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_word_wrap",
                sheet="标题",
                addresses="D1",
                expected_wrap="true",
            )
        )


class StyledCellsAlignmentTests(ExcelCellCase):
    """A formatted cell is one whose format draws it differently from the default."""

    # The way LibreOffice saves: every cell states s, the default format writes
    # every alignment setting out, and a second format drawing exactly what the
    # default draws sits at its own index.
    DEFAULT = (
        '<xf numFmtId="164" fontId="0" xfId="0" applyFont="false">'
        '<alignment horizontal="general" vertical="bottom" textRotation="0" wrapText="false" indent="0"/>'
        '<protection locked="true" hidden="false"/></xf>'
    )

    def book(self, *styles_of_b1_to_d1: int) -> OpenXmlPackage:
        cells = cell("A1", value="1", style=0) + "".join(
            cell(f"{column}1", value="1", style=index)
            for column, index in zip("BCD", styles_of_b1_to_d1)
        )
        return self.workbook(
            {"表": sheet(row(1, cells))},
            style_part=f'<styleSheet xmlns="{S}"><numFmts><numFmt numFmtId="164" formatCode="General"/></numFmts>'
            '<fonts><font><sz val="11"/></font><font><b val="true"/><sz val="11"/></font></fonts>'
            '<fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders>'
            f"<cellXfs>{self.DEFAULT}"
            '<xf numFmtId="164" fontId="1" applyFont="true"><alignment horizontal="center" vertical="bottom"/></xf>'
            '<xf numFmtId="0" fontId="0" xfId="0" applyAlignment="true"><alignment horizontal="general"/>'
            '<protection locked="1"/></xf>'
            '<xf numFmtId="164" fontId="1" applyFont="true"><alignment horizontal="general"/></xf>'
            "</cellXfs></styleSheet>",
        )

    def check_center(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "excel_sheet_styled_cells_alignment", sheet="表", expected_alignment="center")

    def test_cells_at_the_default_format_are_not_formatted_whatever_s_says(self) -> None:
        self.assertTrue(self.check_center(self.book(1, 2)))

    def test_every_formatted_cell_has_to_carry_the_alignment(self) -> None:
        self.assertFalse(self.check_center(self.book(1, 3)))
        self.assertTrue(
            self.check(self.book(3), "excel_sheet_styled_cells_alignment", sheet="表", expected_alignment="General")
        )

    def test_a_sheet_with_no_formatted_cell_answers_nothing(self) -> None:
        for alignment in ("general", "center"):
            with self.subTest(alignment=alignment):
                self.assertFalse(
                    self.check(
                        self.book(2), "excel_sheet_styled_cells_alignment", sheet="表", expected_alignment=alignment
                    )
                )


class MergedRangeTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {"总览": sheet(merges='<mergeCell ref="A1:H1"/><mergeCell ref="A2:B2"/>')},
        )

    def test_a_merged_range_is_compared_as_a_reference(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_merged_range", sheet="总览", expected_ranges="a1:h1")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_merged_range",
                sheet="总览",
                expected_ranges="$A$1:$H$1",
            )
        )

    def test_every_stated_range_has_to_be_merged(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_merged_range",
                sheet="总览",
                expected_ranges="A1:H1|A2:B2",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_merged_range",
                sheet="总览",
                expected_ranges="A1:H1|A3:B3",
            )
        )

    def test_a_rule_naming_no_range_asserts_nothing(self) -> None:
        book = self.book()
        self.assertFalse(
            self.check(book, "excel_merged_range", sheet="总览", expected_ranges="")
        )
        self.assertFalse(self.check(book, "excel_merged_range", sheet="总览"))


class FontTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "工资条": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=0)
                        + cell("B1", value="1", style=1)
                        + cell("C1", value="1", style=2),
                    )
                ),
            },
            style_part=styles(
                fonts='<font><name val="宋体"/><sz val="11"/></font>'
                '<font><name val="Microsoft YaHei"/><sz val="14"/><b/></font>'
                '<font><name val="宋体"/><sz val="11"/><b val="0"/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/><xf fontId="2"/>',
            ),
        )

    def test_a_typeface_is_recognised_by_either_of_its_names(self) -> None:
        book = self.book()
        for stated in ("Microsoft YaHei", "微软雅黑"):
            self.assertTrue(
                self.check(
                    book,
                    "excel_cell_font_name",
                    sheet="工资条",
                    addresses="B1",
                    expected_fonts=stated,
                ),
                stated,
            )

    def test_a_negated_typeface_asks_for_none_of_the_stated_ones(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_font_name",
                sheet="工资条",
                addresses="B1",
                expected_fonts="宋体",
                match="not_equals",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_font_name",
                sheet="工资条",
                addresses="A1",
                expected_fonts="宋体",
                match="not_equals",
            )
        )

    def test_a_font_size_is_compared_in_points(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_font_size",
                sheet="工资条",
                addresses="B1",
                expected_size=14,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_font_size",
                sheet="工资条",
                addresses="B1",
                expected_size=11,
                size_comparison="greater_than",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_font_size",
                sheet="工资条",
                addresses="A1",
                expected_size=14,
            )
        )

    def test_bold_is_turned_on_by_the_element_being_there(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_font_bold", sheet="工资条", addresses="B1")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_font_bold",
                sheet="工资条",
                addresses="A1",
                expected_bold=False,
            )
        )

    def test_a_cleared_value_turns_an_inherited_bold_back_off(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_bold",
                sheet="工资条",
                addresses="C1",
                expected_bold=False,
            )
        )

    def test_a_cell_the_sheet_does_not_write_has_the_default_format(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_font_bold", sheet="工资条", addresses="Z9", expected_bold=False)
        )
        self.assertFalse(self.check(book, "excel_cell_font_bold", sheet="工资条", addresses="Z9"))
        self.assertTrue(
            self.check(book, "excel_cell_font_name", sheet="工资条", addresses="Z9", expected_fonts="宋体")
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_font_name",
                sheet="工资条",
                addresses="Z9",
                expected_fonts="宋体",
                match="not_equals",
            )
        )

    def test_an_empty_cell_takes_its_row_or_column_format(self) -> None:
        book = self.workbook(
            {
                "工资条": sheet(
                    row(3, "", s="1", customFormat="1") + row(4, "", s="1"),
                    columns=column(2, 2, style="1"),
                ),
            },
            style_part=styles(
                fonts='<font><name val="宋体"/></font><font><name val="宋体"/><b/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/>',
            ),
        )
        for address, bold in (("B9", True), ("C9", False), ("C3", True), ("C4", False)):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(book, "excel_cell_font_bold", sheet="工资条", addresses=address, expected_bold=bold)
                )

    def test_a_missing_sheet_satisfies_neither_form(self) -> None:
        book = self.book()
        for wanted in (True, False):
            self.assertFalse(
                self.check(book, "excel_cell_font_bold", sheet="缺失", addresses="A1", expected_bold=wanted),
                wanted,
            )

    def test_a_font_naming_no_typeface_has_to_hold_in_both_applications(self) -> None:
        # Excel takes the typeface from the default font, 宋体 here; LibreOffice draws Cambria.
        book = self.workbook(
            {"工资条": sheet(row(1, cell("A1", value="1", style=1)))},
            style_part=styles(
                fonts='<font><name val="宋体"/></font><font><sz val="11"/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/>',
            ),
        )
        for stated in ("宋体", "Cambria"):
            for match in ("equals", "not_equals"):
                with self.subTest(stated=stated, match=match):
                    self.assertFalse(
                        self.check(
                            book, "excel_cell_font_name", sheet="工资条", addresses="A1",
                            expected_fonts=stated, match=match,
                        )
                    )
        self.assertTrue(
            self.check(
                book, "excel_cell_font_name", sheet="工资条", addresses="A1",
                expected_fonts="Arial", match="not_equals",
            )
        )
        agreeing = self.workbook(
            {"工资条": sheet(row(1, cell("A1", value="1", style=1)))},
            style_part=styles(
                fonts='<font><name val="Cambria"/></font><font><b/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/>',
            ),
        )
        self.assertTrue(
            self.check(agreeing, "excel_cell_font_name", sheet="工资条", addresses="A1", expected_fonts="Cambria")
        )

    def test_a_font_stating_no_size_has_to_hold_at_both_applications_sizes(self) -> None:
        # openpyxl writes Font(bold=True) as <font><b/></font>. Excel takes the size from the
        # default font; LibreOffice draws 11 points whatever the default is.
        def book(default_size: str) -> OpenXmlPackage:
            return self.workbook(
                {"工资条": sheet(row(1, cell("A1", value="1", style=1)))},
                style_part=styles(
                    fonts=f'<font><name val="Calibri"/><sz val="{default_size}"/></font><font><b/></font>',
                    cell_xfs='<xf fontId="0"/><xf fontId="1"/>',
                ),
            )

        eleven = book("11")
        self.assertTrue(self.check(eleven, "excel_cell_font_size", sheet="工资条", addresses="A1", expected_size=11))
        self.assertTrue(
            self.check(
                eleven, "excel_cell_font_size", sheet="工资条", addresses="A1",
                expected_size=14, size_comparison="not_equals",
            )
        )
        fourteen = book("14")
        for size in (11, 14):
            for comparison in ("equals", "not_equals"):
                with self.subTest(size=size, comparison=comparison):
                    self.assertFalse(
                        self.check(
                            fourteen, "excel_cell_font_size", sheet="工资条", addresses="A1",
                            expected_size=size, size_comparison=comparison,
                        )
                    )
        self.assertTrue(
            self.check(
                fourteen, "excel_cell_font_size", sheet="工资条", addresses="A1",
                expected_size=11, size_comparison="greater_or_equal",
            )
        )

    def test_overlapping_column_formats_follow_the_first_span(self) -> None:
        # openpyxl appends a one-column override after the span it edits; LibreOffice keeps the
        # first <col> covering a column, so D shows the C:D span's bold, not the override's italic.
        book = self.workbook(
            {"工资条": sheet(columns=column(3, 4, style="1") + column(4, 4, style="2"))},
            style_part=styles(
                fonts='<font><name val="宋体"/></font><font><name val="宋体"/><b/></font>'
                '<font><name val="宋体"/><i/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/><xf fontId="2"/>',
            ),
        )
        for address in ("C10", "D10"):
            with self.subTest(address=address):
                self.assertTrue(self.check(book, "excel_cell_font_bold", sheet="工资条", addresses=address))
                self.assertFalse(
                    self.check(book, "excel_cell_font_style", sheet="工资条", addresses=address, style="italic")
                )


class RichTextFontTests(ExcelCellCase):
    """A rich-text cell is drawn in its runs' fonts, which override the cell's style."""

    STYLES = styles(
        fonts='<font><name val="Calibri"/><sz val="11"/></font>'
        '<font><name val="Microsoft YaHei"/><sz val="20"/><b/></font>',
        cell_xfs='<xf fontId="0"/><xf fontId="1"/>',
    )

    def book(self, runs: str) -> OpenXmlPackage:
        return self.workbook(
            {"Review": sheet(row(1, f'<c r="A1" s="1" t="inlineStr"><is>{runs}</is></c>'))},
            style_part=self.STYLES,
        )

    def test_a_run_pinning_its_own_font_overrides_the_cell_style(self) -> None:
        doc = self.book(
            '<r><rPr><rFont val="Arial"/><sz val="11"/><b val="0"/></rPr><t>Quarterly review</t></r>'
        )
        self.assertFalse(
            self.check(doc, "excel_cell_font_name", sheet="Review", addresses="A1", expected_fonts="Microsoft YaHei")
        )
        self.assertFalse(
            self.check(doc, "excel_cell_font_size", sheet="Review", addresses="A1", expected_size=20)
        )
        self.assertFalse(self.check(doc, "excel_cell_font_bold", sheet="Review", addresses="A1"))
        self.assertTrue(
            self.check(doc, "excel_cell_font_name", sheet="Review", addresses="A1", expected_fonts="Arial")
        )

    def test_every_run_has_to_hold(self) -> None:
        doc = self.book(
            '<r><rPr><b/><sz val="20"/></rPr><t>Quarterly </t></r>'
            '<r><rPr><sz val="20"/></rPr><t>review</t></r>'
        )
        self.assertFalse(self.check(doc, "excel_cell_font_bold", sheet="Review", addresses="A1"))
        self.assertTrue(
            self.check(doc, "excel_cell_font_size", sheet="Review", addresses="A1", expected_size=20)
        )

    def test_runs_stating_nothing_keep_the_cell_style(self) -> None:
        doc = self.book("<r><t>Quarterly </t></r><r><t>review</t></r>")
        self.assertTrue(self.check(doc, "excel_cell_font_bold", sheet="Review", addresses="A1"))
        self.assertTrue(
            self.check(doc, "excel_cell_font_name", sheet="Review", addresses="A1", expected_fonts="微软雅黑")
        )


class BorderTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "销售记录": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=1)
                        + cell("B1", value="1", style=2)
                        + cell("C1", value="1", style=0),
                    )
                ),
            },
            style_part=styles(
                borders="<border/>"
                '<border><bottom style="thin"><color rgb="FF000000"/></bottom></border>'
                "<border><top><color rgb=\"FF000000\"/></top></border>",
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )

    def test_a_side_naming_a_line_style_is_bordered(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_border",
                sheet="销售记录",
                addresses="A1",
                border_side="bottom",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_border",
                sheet="销售记录",
                addresses="A1",
                border_side="top",
            )
        )

    def test_a_side_styled_none_is_not_bordered(self) -> None:
        doc = self.workbook(
            {"销售记录": sheet(row(1, cell("A1", value="1", style=1)))},
            style_part=styles(
                borders='<border/><border><bottom style="none"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        self.assertFalse(
            self.check(
                doc, "excel_cell_border", sheet="销售记录", addresses="A1", border_side="bottom"
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_border",
                sheet="销售记录",
                addresses="A1",
                border_side="bottom",
                expected_present=False,
            )
        )

    def test_a_side_carrying_only_a_colour_is_not_bordered(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_border",
                sheet="销售记录",
                addresses="B1",
                border_side="top",
                expected_present=False,
            )
        )

    def test_all_asks_for_every_side_as_all_borders_draws_them(self) -> None:
        # A1 has only its bottom edge drawn: not All Borders, and not borderless either.
        book = self.book()
        for wanted in (True, False):
            self.assertFalse(
                self.check(
                    book,
                    "excel_cell_border",
                    sheet="销售记录",
                    addresses="A1",
                    border_side="all",
                    expected_present=wanted,
                ),
                wanted,
            )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_border",
                sheet="销售记录",
                addresses="C1",
                border_side="all",
                expected_present=False,
            )
        )
        self.assertFalse(
            self.check(book, "excel_cell_border", sheet="销售记录", addresses="C1", border_side="all")
        )

    def test_all_borders_over_a_range_count_the_edges_neighbours_share(self) -> None:
        # Excel's All Borders on B2:C3 as LibreOffice saves it: each cell states its own four sides,
        # or, as some writers leave it, only its top and left with the block's rim closing the rest.
        def grid(cell_xfs: str, borders: str) -> OpenXmlPackage:
            return self.workbook(
                {
                    "Grid": sheet(
                        row(2, cell("B2", value="1", style=1) + cell("C2", value="1", style=2))
                        + row(3, cell("B3", value="1", style=3) + cell("C3", value="1", style=4))
                    ),
                },
                style_part=styles(borders=borders, cell_xfs=cell_xfs),
            )

        box = '<left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/>'
        full = grid(
            '<xf borderId="0"/>' + '<xf borderId="1"/>' * 4,
            f"<border/><border>{box}</border>",
        )
        shared = grid(
            '<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/><xf borderId="3"/><xf borderId="4"/>',
            "<border/>"
            '<border><left style="thin"/><top style="thin"/></border>'
            '<border><left style="thin"/><top style="thin"/><right style="thin"/></border>'
            '<border><left style="thin"/><top style="thin"/><bottom style="thin"/></border>'
            f"<border>{box}</border>",
        )
        for doc in (full, shared):
            self.assertTrue(self.check(doc, "excel_cell_border", sheet="Grid", addresses="B2:C3", border_side="all"))
        # Outside Borders alone leaves the inner edges undrawn.
        rim = grid(
            '<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/><xf borderId="3"/><xf borderId="4"/>',
            "<border/>"
            '<border><left style="thin"/><top style="thin"/></border>'
            '<border><right style="thin"/><top style="thin"/></border>'
            '<border><left style="thin"/><bottom style="thin"/></border>'
            '<border><right style="thin"/><bottom style="thin"/></border>',
        )
        self.assertTrue(self.check(rim, "excel_cell_border", sheet="Grid", addresses="B2:C3", border_side="outline"))
        for wanted in (True, False):
            self.assertFalse(
                self.check(
                    rim, "excel_cell_border", sheet="Grid", addresses="B2:C3",
                    border_side="all", expected_present=wanted,
                ),
                wanted,
            )

    def test_a_line_drawn_by_the_neighbour_borders_the_shared_edge(self) -> None:
        doc = self.workbook(
            {"销售记录": sheet(row(3, cell("B3", value="1", style=0)) + row(4, cell("B4", value="1", style=1)))},
            style_part=styles(
                borders='<border/><border><top style="thin"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        self.assertTrue(
            self.check(doc, "excel_cell_border", sheet="销售记录", addresses="B3", border_side="bottom")
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_border",
                sheet="销售记录",
                addresses="B3",
                border_side="bottom",
                expected_present=False,
            )
        )

    def test_an_outline_needs_every_edge_around_the_cell(self) -> None:
        doc = self.workbook(
            {
                "Start Here": sheet(
                    row(9, cell("B9", value="1", style=1) + cell("D9", value="1", style=2))
                ),
            },
            style_part=styles(
                borders='<border/><border><bottom style="thin"/></border>'
                '<border><left style="thin"/><right style="thin"/><top style="thin"/>'
                '<bottom style="medium"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )
        self.assertFalse(
            self.check(doc, "excel_cell_border", sheet="Start Here", addresses="B9", border_side="outline")
        )
        self.assertFalse(
            self.check(doc, "excel_cell_border", sheet="Start Here", addresses="B9", border_side="all")
        )
        self.assertTrue(
            self.check(doc, "excel_cell_border", sheet="Start Here", addresses="D9", border_side="outline")
        )
        self.assertTrue(
            self.check(doc, "excel_cell_border", sheet="Start Here", addresses="D9", border_side="all")
        )

    def test_an_outline_around_a_range_is_its_rim(self) -> None:
        # What Excel's Outside Borders writes: each corner cell gets its two outer edges.
        doc = self.workbook(
            {
                "Dashboard": sheet(
                    row(2, cell("B2", value="1", style=1) + cell("C2", value="1", style=2))
                    + row(3, cell("B3", value="1", style=3) + cell("C3", value="1", style=4))
                ),
            },
            style_part=styles(
                borders="<border/>"
                '<border><left style="thin"/><top style="thin"/></border>'
                '<border><right style="thin"/><top style="thin"/></border>'
                '<border><left style="thin"/><bottom style="thin"/></border>'
                '<border><right style="thin"/><bottom style="thin"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>'
                '<xf borderId="3"/><xf borderId="4"/>',
            ),
        )
        self.assertTrue(
            self.check(doc, "excel_cell_border", sheet="Dashboard", addresses="B2:C3", border_side="outline")
        )
        # One cell of the block is not boxed on its own.
        self.assertFalse(
            self.check(doc, "excel_cell_border", sheet="Dashboard", addresses="B2", border_side="outline")
        )
        self.assertFalse(
            self.check(doc, "excel_cell_border", sheet="Dashboard", addresses="B2:C4", border_side="outline")
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_border",
                sheet="Dashboard",
                addresses="E2:F3",
                border_side="outline",
                expected_present=False,
            )
        )

    def test_a_cell_the_sheet_does_not_write_has_the_default_format(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book, "excel_cell_border", sheet="销售记录", addresses="Z9",
                border_side="bottom", expected_present=False,
            )
        )
        self.assertTrue(
            self.check(book, "excel_cell_border", sheet="销售记录", addresses="A2", border_side="top")
        )

    def test_a_missing_sheet_satisfies_neither_form(self) -> None:
        book = self.book()
        for wanted in (True, False):
            self.assertFalse(
                self.check(
                    book,
                    "excel_cell_border",
                    sheet="缺失",
                    addresses="A1",
                    border_side="bottom",
                    expected_present=wanted,
                ),
                wanted,
            )

    def test_a_side_the_format_does_not_name_states_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_border",
                sheet="销售记录",
                addresses="A1",
                border_side="外边框",
            )
        )


class LargeRangeTests(ExcelCellCase):
    """A whole data table is read cell by cell; a reference far past any table names no cells."""

    def table(self, rows: int, columns: int) -> OpenXmlPackage:
        """A table of bold cells, each boxed on all four sides."""
        body = "".join(
            row(
                index,
                "".join(
                    cell(excel_dom.excel_address_from_coordinates(column, index), value="1", style=1)
                    for column in range(1, columns + 1)
                ),
            )
            for index in range(1, rows + 1)
        )
        return self.workbook(
            {"Data": sheet(body)},
            style_part=styles(
                fonts='<font><name val="宋体"/></font><font><name val="宋体"/><b/></font>',
                borders="<border/><border>"
                '<left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border>',
                cell_xfs='<xf fontId="0"/><xf fontId="1" borderId="1"/>',
            ),
        )

    def test_a_table_of_hundreds_of_cells_is_read_cell_by_cell(self) -> None:
        doc = self.table(60, 10)
        self.assertTrue(self.check(doc, "excel_cell_font_bold", sheet="Data", addresses="A1:J60"))
        self.assertFalse(self.check(doc, "excel_cell_font_bold", sheet="Data", addresses="A1:J60", expected_bold=False))
        self.assertTrue(self.check(doc, "excel_cell_border", sheet="Data", addresses="A1:J60", border_side="all"))
        self.assertTrue(self.check(doc, "excel_cell_border", sheet="Data", addresses="A1:J60", border_side="outline"))
        self.assertFalse(self.check(doc, "excel_cell_font_bold", sheet="Data", addresses="A1:J61"))

    def test_a_reference_past_any_table_names_no_cells_either_way(self) -> None:
        doc = self.table(3, 3)
        for addresses in ("A1:A1048576", "A1|A1:A1048576", "A1|A1:B"):
            for wanted in (True, False):
                with self.subTest(addresses=addresses, wanted=wanted):
                    self.assertFalse(
                        self.check(doc, "excel_cell_font_bold", sheet="Data", addresses=addresses, expected_bold=wanted)
                    )

    def test_an_outline_walks_only_the_rim(self) -> None:
        # The block inside E10:AD5009 is far more cells than a rule visits one by one; its rim is not.
        doc = self.table(3, 3)
        self.assertTrue(
            self.check(
                doc, "excel_cell_border", sheet="Data", addresses="E10:AD5009",
                border_side="outline", expected_present=False,
            )
        )
        self.assertFalse(self.check(doc, "excel_cell_border", sheet="Data", addresses="E10:AD5009", border_side="outline"))
        self.assertTrue(self.check(doc, "excel_cell_border", sheet="Data", addresses="A1:C3|B2", border_side="outline"))
        for wanted in (True, False):
            self.assertFalse(
                self.check(
                    doc, "excel_cell_border", sheet="Data", addresses="A1:XFD1048576",
                    border_side="outline", expected_present=wanted,
                ),
                wanted,
            )


class HyperlinkTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "首页": sheet(
                    row(
                        4,
                        cell("B4", value="查看安全检查", kind="inlineStr")
                        + cell("D4", value="联系人", kind="inlineStr"),
                    ),
                    hyperlinks=hyperlink("B4", location="'安全检查'!A1", display="查看安全检查")
                    + hyperlink("D4:E4", location="联系人!A1"),
                ),
            },
        )

    def test_a_location_is_compared_with_whitespace_removed(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_hyperlink_location",
                sheet="首页",
                addresses="B4",
                expected_locations="'安全检查'!A1",
            )
        )

    def test_a_location_one_row_further_down_is_another_cell(self) -> None:
        doc = self.workbook(
            {"首页": sheet(hyperlinks=hyperlink("B4", location="'安全检查'!A10"))}
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_hyperlink_location",
                sheet="首页",
                addresses="B4",
                expected_locations="'安全检查'!A1",
            )
        )

    def test_the_displayed_text_is_its_own_assertion(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_hyperlink_display",
                sheet="首页",
                addresses="B4",
                expected_texts="查看安全检查",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_hyperlink_display",
                sheet="首页",
                addresses="D4",
                expected_texts="查看安全检查",
            )
        )

    def test_a_location_written_as_a_hash_target_is_the_same_jump(self) -> None:
        # openpyxl's cell.hyperlink = "#'Farrier Visits'!A1" writes the place as the target.
        def book(target: str) -> OpenXmlPackage:
            return self.workbook(
                {"Dashboard": sheet(hyperlinks=hyperlink("B4", **{"r:id": "rId1"}))},
                sheet_relationships={
                    "Dashboard": '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                    f'officeDocument/2006/relationships/hyperlink" Target="{target}" '
                    'TargetMode="External"/>'
                },
            )

        stated = {"sheet": "Dashboard", "addresses": "B4", "expected_locations": "'Farrier Visits'!A1"}
        self.assertTrue(
            self.check(book("#&apos;Farrier Visits&apos;!A1"), "excel_cell_hyperlink_location", **stated)
        )
        self.assertFalse(
            self.check(book("#&apos;Farrier Visits&apos;!A10"), "excel_cell_hyperlink_location", **stated)
        )
        self.assertFalse(
            self.check(book("https://example.org/A1"), "excel_cell_hyperlink_location", **stated)
        )

    def test_a_link_libreoffice_saves_to_this_workbook_goes_to_its_location(self) -> None:
        # LibreOffice saves a link to a place in its own workbook as a link to the
        # workbook's file, the place percent-encoded beside it.
        def book(target: str) -> OpenXmlPackage:
            return self.workbook(
                {
                    "Dashboard": sheet(
                        hyperlinks=hyperlink("B4", **{"r:id": "rId1", "location": "&apos;Farrier%20Visits&apos;!A1"})
                    )
                },
                sheet_relationships={
                    "Dashboard": '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                    f'officeDocument/2006/relationships/hyperlink" Target="{target}" '
                    'TargetMode="External"/>'
                },
            )

        stated = {"sheet": "Dashboard", "addresses": "B4"}
        own = book(f"book{self._count + 1}.xlsx")
        self.assertTrue(
            self.check(own, "excel_cell_hyperlink_location", expected_locations="'Farrier Visits'!A1", **stated)
        )
        self.assertFalse(
            self.check(own, "excel_cell_hyperlink_location", expected_locations="'Farrier Visits'!A2", **stated)
        )
        # The same place in another workbook is not a place in this one.
        other = book("Archive.xlsx")
        self.assertFalse(
            self.check(other, "excel_cell_hyperlink_location", expected_locations="'Farrier Visits'!A1", **stated)
        )

    def test_a_linked_cell_shows_its_own_value_not_the_display_attribute(self) -> None:
        url = "https://catalogue.example.org/rec/42"
        stated = {"sheet": "Reading Map", "addresses": "B8", "expected_texts": "View catalogue record"}
        # The openpyxl idiom: the cell holds the text and the link states no display.
        shown = self.workbook(
            {
                "Reading Map": sheet(
                    row(8, cell("B8", value="View catalogue record", kind="inlineStr")),
                    hyperlinks=hyperlink("B8", location="Sheet2!A1"),
                )
            }
        )
        self.assertTrue(self.check(shown, "excel_cell_hyperlink_display", **stated))
        # Only the display attribute says so; the cell still shows its address.
        attribute_only = self.workbook(
            {
                "Reading Map": sheet(
                    row(8, cell("B8", value=url, kind="inlineStr")),
                    hyperlinks=hyperlink("B8", location="Sheet2!A1", display="View catalogue record"),
                )
            }
        )
        self.assertFalse(self.check(attribute_only, "excel_cell_hyperlink_display", **stated))

    def test_a_hyperlink_formula_shows_its_computed_text(self) -> None:
        doc = self.workbook(
            {
                "Reading Map": sheet(
                    row(
                        8,
                        '<c r="B8" t="str"><f>HYPERLINK("https://example.org","View catalogue record")</f>'
                        "<v>View catalogue record</v></c>"
                        + cell("C8", value="View catalogue record", kind="inlineStr"),
                    )
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_cell_hyperlink_display",
                sheet="Reading Map",
                addresses="B8",
                expected_texts="View catalogue record",
            )
        )
        # The same text with no link under it is not a link showing it.
        self.assertFalse(
            self.check(
                doc,
                "excel_cell_hyperlink_display",
                sheet="Reading Map",
                addresses="C8",
                expected_texts="View catalogue record",
            )
        )
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_cell_hyperlink_display")
        self.assertTrue(spec.recalculated)

    def test_a_hyperlink_formula_goes_where_its_first_argument_says(self) -> None:
        def book(formula: str) -> OpenXmlPackage:
            return self.workbook(
                {
                    "Index": sheet(
                        row(1, f'<c r="A1" t="str"><f>{formula}</f><v>Go</v></c>')
                    )
                }
            )

        stated = {"sheet": "Index", "addresses": "A1"}
        for formula, location, expected in (
            ('HYPERLINK("#Sheet2!A1","Go")', "Sheet2!A1", True),
            ('HYPERLINK("#Sheet2!A1","Go")', "Sheet2", True),
            ('HYPERLINK("#Sheet2!A1")', "Sheet2!$A$1", True),
            # LibreOffice's own spelling of the place.
            ('HYPERLINK("#Sheet2.A1","Go")', "Sheet2!A1", True),
            ("HYPERLINK(\"#'Price List'!B5\",\"Go\")", "'Price List'!B5", True),
            ('HYPERLINK("#Sheet2!A10","Go")', "Sheet2!A1", False),
            ('HYPERLINK("https://example.org/Sheet2!A1","Go")', "Sheet2!A1", False),
            ('HYPERLINK("#"&amp;"Sheet2!A1","Go")', "Sheet2!A1", False),
            ('IF(B1,HYPERLINK("#Sheet2!A1","Go"),"")', "Sheet2!A1", False),
        ):
            with self.subTest(formula=formula, location=location):
                self.assertEqual(
                    self.check(
                        book(formula),
                        "excel_cell_hyperlink_location",
                        expected_locations=location,
                        **stated,
                    ),
                    expected,
                )

    def test_a_cell_inside_a_linked_range_carries_the_link(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_hyperlink_location",
                sheet="首页",
                addresses="E4",
                expected_locations="联系人",
            )
        )

    def test_a_sheet_with_a_bare_bang_names_the_whole_sheet(self) -> None:
        def book(location: str) -> OpenXmlPackage:
            return self.workbook(
                {"Campaign Board": sheet(hyperlinks=hyperlink("G2", location=location))}
            )

        for stated, location, expected in (
            ("'Poster Bank'!", "'Poster Bank'!A1", True),
            ("'Poster Bank'!", "'Poster Archive'!A1", False),
            ("'Q1'!", "Q1!C3", True),
            ("'Q1'!", "Q10!C3", False),
        ):
            with self.subTest(stated=stated, location=location):
                self.assertEqual(
                    self.check(
                        book(location),
                        "excel_cell_hyperlink_location",
                        sheet="Campaign Board",
                        addresses="G2",
                        expected_locations=stated,
                    ),
                    expected,
                )

    def test_a_place_naming_no_sheet_is_on_the_links_own_sheet(self) -> None:
        stated = {"sheet": "Data", "addresses": "A1|A2|A3"}
        book = self.workbook(
            {
                "Data": sheet(
                    row(1, '<c r="A1"/>')
                    + row(2, '<c r="A2"/>')
                    + row(3, '<c r="A3" t="str"><f>HYPERLINK("#B30","Go")</f><v>Go</v></c>'),
                    hyperlinks=hyperlink("A1", location="B30") + hyperlink("A2", **{"r:id": "rId1"}),
                )
            },
            sheet_relationships={
                "Data": '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                'officeDocument/2006/relationships/hyperlink" Target="#$B$30" TargetMode="External"/>'
            },
        )
        for location, expected in (
            ("Data!B30", True),
            ("B30", True),
            ("Data", True),
            ("Summary!B30", False),
            ("Data!B3", False),
        ):
            with self.subTest(location=location):
                self.assertEqual(
                    self.check(book, "excel_cell_hyperlink_location", expected_locations=location, **stated),
                    expected,
                )
        # A defined name is not on the link's sheet, nor on any other.
        named = self.workbook({"Data": sheet(hyperlinks=hyperlink("A1", location="Totals"))})
        self.assertTrue(
            self.check(named, "excel_cell_hyperlink_location", sheet="Data", addresses="A1", expected_locations="Totals")
        )
        self.assertFalse(
            self.check(named, "excel_cell_hyperlink_location", sheet="Data", addresses="A1", expected_locations="Data!Totals")
        )

    def test_a_sheet_named_like_a_cell_is_the_sheet(self) -> None:
        book = self.workbook(
            {
                "Data": sheet(hyperlinks=hyperlink("A1", location="'Q1'!A1")),
                "Q1": sheet(row(1, '<c r="A1"/>')),
            }
        )
        stated = {"sheet": "Data", "addresses": "A1"}
        self.assertTrue(self.check(book, "excel_cell_hyperlink_location", expected_locations="Q1", **stated))
        self.assertFalse(self.check(book, "excel_cell_hyperlink_location", expected_locations="Data", **stated))

    def test_a_cell_with_no_link_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_hyperlink_location",
                sheet="首页",
                addresses="A1",
                expected_locations="联系人",
            )
        )


class ColumnWidthToleranceTests(ExcelCellCase):
    """LibreOffice stores the nearest width it can set, a fraction of a character off."""

    def book(self, width: str) -> OpenXmlPackage:
        return self.workbook({"表": sheet(columns=column(2, 2, width=width))})

    def width(self, doc: OpenXmlPackage, expected: float, comparison: str = "equals") -> bool:
        return self.check(
            doc, "excel_column_width", sheet="表", columns="B",
            expected_width=expected, width_comparison=comparison,
        )

    def test_a_width_within_a_tenth_of_a_character_is_the_width_asked_for(self) -> None:
        for stored in ("32.95", "33.05", "33.08", "32.92"):
            with self.subTest(stored=stored):
                self.assertTrue(self.width(self.book(stored), 33))
                self.assertTrue(self.width(self.book(stored), 33, "greater_or_equal"))
                self.assertTrue(self.width(self.book(stored), 33, "less_or_equal"))
                self.assertTrue(
                    self.check(self.book(stored), "excel_any_column_width", sheet="表", expected_width=33)
                )

    def test_a_clearly_different_width_fails(self) -> None:
        for stored in ("32.8", "33.2", "34"):
            with self.subTest(stored=stored):
                self.assertFalse(self.width(self.book(stored), 33))
                self.assertTrue(self.width(self.book(stored), 33, "not_equals"))
        self.assertFalse(self.width(self.book("32.8"), 33, "greater_or_equal"))
        self.assertFalse(self.width(self.book("33"), 33, "greater_than"))


class ColumnTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "销售情况表": sheet(
                    columns=column(1, 2, width="14.625")
                    + column(3, 3, width="8.5", hidden="1")
                    + column(7, 7, width="31.37"),
                ),
            },
        )

    def test_a_column_is_named_by_letter_or_by_number(self) -> None:
        book = self.book()
        for stated in ("A", "1"):
            self.assertTrue(
                self.check(
                    book,
                    "excel_column_width",
                    sheet="销售情况表",
                    columns=stated,
                    expected_width=14.625,
                ),
                stated,
            )

    def test_every_named_column_has_to_meet_the_comparison(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="销售情况表",
                columns="A:B",
                expected_width=14.625,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_column_width",
                sheet="销售情况表",
                columns="A:C",
                expected_width=14.625,
            )
        )

    def test_a_column_the_worksheet_says_nothing_about_has_no_width(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_column_width",
                sheet="销售情况表",
                columns="E",
                expected_width=14.625,
                width_comparison="greater_or_equal",
            )
        )

    def test_a_range_of_widths_is_two_comparisons(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="销售情况表",
                columns="G",
                expected_width=30.84,
                width_comparison="greater_or_equal",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="销售情况表",
                columns="G",
                expected_width=31.89,
                width_comparison="less_or_equal",
            )
        )

    def test_any_column_answers_a_task_that_names_none(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_any_column_width",
                sheet="销售情况表",
                expected_width=31.37,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_any_column_width",
                sheet="销售情况表",
                expected_width=40,
                width_comparison="greater_than",
            )
        )

    def test_a_hidden_column_is_read_off_its_span(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_columns_hidden", sheet="销售情况表", columns="C")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_columns_hidden",
                sheet="销售情况表",
                columns="A:B",
                expected_hidden=False,
            )
        )
        self.assertFalse(
            self.check(book, "excel_columns_hidden", sheet="销售情况表", columns="C:D")
        )

    def test_a_later_overlapping_override_is_dropped_as_libreoffice_drops_it(self) -> None:
        """openpyxl appends the override instead of splitting the span it edits.

        LibreOffice keeps the first ``<col>`` covering a column and drops the
        later overlap, so widening D to 36 after a C:D span of 24 leaves D at
        24 on screen -- verified by resaving this exact markup through
        LibreOffice. Reporting 36 would reward an edit the environment ignores.
        """
        book = self.workbook(
            {
                "Voyage Ledger": sheet(
                    columns=column(3, 4, width="24") + column(4, 4, width="36"),
                ),
            },
        )
        self.assertFalse(
            self.check(
                book,
                "excel_column_width",
                sheet="Voyage Ledger",
                columns="D",
                expected_width=36,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="Voyage Ledger",
                columns="D",
                expected_width=24,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="Voyage Ledger",
                columns="C",
                expected_width=24,
            )
        )

    def test_any_column_width_skips_an_override_libreoffice_drops(self) -> None:
        """A width counts only from a <col> that governs some column: one inside earlier spans shows nowhere."""
        for columns, answer in (
            (column(3, 4, width="24") + column(4, 4, width="36"), False),
            (column(3, 3, width="24") + column(4, 4, width="24") + column(3, 4, width="36"), False),
            (column(3, 4, width="24") + column(4, 5, width="36"), True),
            (column(4, 4, width="36") + column(3, 4, width="24"), True),
        ):
            book = self.workbook({"Voyage Ledger": sheet(columns=columns)})
            with self.subTest(columns=columns):
                self.assertIs(
                    self.check(
                        book, "excel_any_column_width", sheet="Voyage Ledger",
                        expected_width=30, width_comparison="greater_or_equal",
                    ),
                    answer,
                )

    def test_the_first_col_covering_a_column_is_the_one_libreoffice_shows(self) -> None:
        """When the one-column override is written first, it is the first span
        covering D, so LibreOffice shows D at 36 and C at 24."""
        book = self.workbook(
            {
                "Voyage Ledger": sheet(
                    columns=column(4, 4, width="36") + column(3, 4, width="24"),
                ),
            },
        )
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="Voyage Ledger",
                columns="D",
                expected_width=36,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_column_width",
                sheet="Voyage Ledger",
                columns="C",
                expected_width=24,
            )
        )

    def test_a_later_hidden_override_is_dropped_too(self) -> None:
        """LibreOffice keeps the first span, which hides both C and D; the
        appended "show D" override is dropped, so D stays hidden."""
        book = self.workbook(
            {
                "Voyage Ledger": sheet(
                    columns=column(3, 4, hidden="1") + column(4, 4, hidden="0"),
                ),
            },
        )
        self.assertFalse(
            self.check(
                book,
                "excel_columns_hidden",
                sheet="Voyage Ledger",
                columns="D",
                expected_hidden=False,
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_columns_hidden",
                sheet="Voyage Ledger",
                columns="D",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_columns_hidden",
                sheet="Voyage Ledger",
                columns="C",
            )
        )

    def test_a_column_outside_the_worksheet_leaves_the_parameter_empty(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_column_width",
                sheet="销售情况表",
                columns="A|20000",
                expected_width=14.625,
            )
        )

    def test_columns_run_together_name_no_column_either_way(self) -> None:
        # "C,G" is not column CG: a rule that cannot tell which columns it means fails both ways.
        book = self.book()
        for stated in ("C,G", "C、G", "C G", "C1", "$C$1"):
            with self.subTest(stated=stated):
                self.assertEqual(cell_rules.column_numbers(RuleDefinition("x", {"columns": stated}, "t", "t"), "columns"), [])
                for hidden in (True, False):
                    self.assertFalse(
                        self.check(book, "excel_columns_hidden", sheet="销售情况表", columns=stated, expected_hidden=hidden)
                    )
                self.assertFalse(
                    self.check(
                        book, "excel_column_width", sheet="销售情况表", columns=stated,
                        expected_width=99, width_comparison="not_equals",
                    )
                )
        self.assertEqual(
            cell_rules.column_numbers(RuleDefinition("x", {"columns": "C|$G|7|a:b"}, "t", "t"), "columns"),
            [3, 7, 7, 1, 2],
        )


class RowTests(ExcelCellCase):
    def book(self, properties: str = "") -> OpenXmlPackage:
        return self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="40", customHeight="1")
                    + row(2, "", ht="20", customHeight="1")
                    + row(3, "")
                    + row(4, "", hidden="1")
                    + row(5, "", hidden="0"),
                    properties=properties,
                ),
            },
        )

    def test_a_row_height_is_compared_in_points(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_row_height", sheet="工资条", rows="1", expected_height=40)
        )
        self.assertTrue(
            self.check(
                book,
                "excel_row_height",
                sheet="工资条",
                rows="1|2",
                expected_height=15,
                height_comparison="greater_than",
            )
        )

    def test_a_height_stored_as_the_whole_pixels_it_draws_is_the_same_height(self) -> None:
        # Rows are drawn whole 96-dpi pixels tall; LibreOffice writes 28pt back as 27.75pt.
        book = self.workbook(
            {"工资条": sheet(row(1, "", ht="27.75", customHeight="1"))}
        )
        self.assertTrue(
            self.check(book, "excel_row_height", sheet="工资条", rows="1", expected_height=28)
        )
        self.assertTrue(
            self.check(
                book, "excel_row_height", sheet="工资条", rows="1",
                expected_height=28, height_comparison="greater_or_equal",
            )
        )
        self.assertFalse(
            self.check(book, "excel_row_height", sheet="工资条", rows="1", expected_height=28.5)
        )
        self.assertFalse(
            self.check(
                book, "excel_row_height", sheet="工资条", rows="1",
                expected_height=27.75, height_comparison="greater_than",
            )
        )
        self.assertFalse(
            self.check(
                book, "excel_row_height", sheet="工资条", rows="1",
                expected_height=28, height_comparison="not_equals",
            )
        )

    def test_a_ratio_allows_each_row_its_pixel(self) -> None:
        # 33pt over 22pt is 1.5; LibreOffice stores 22pt as 21.75pt.
        for source_height in ("22", "21.75"):
            with self.subTest(source=source_height):
                book = self.workbook(
                    {
                        "工资条": sheet(
                            row(1, "", ht="33", customHeight="1")
                            + row(2, "", ht=source_height, customHeight="1")
                        )
                    }
                )
                self.assertTrue(
                    self.check(
                        book, "excel_row_height_ratio", sheet="工资条",
                        source_row=2, target_row=1, factor=1.5,
                    )
                )
        book = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="31.5", customHeight="1")
                    + row(2, "", ht="22", customHeight="1")
                )
            }
        )
        self.assertFalse(
            self.check(
                book, "excel_row_height_ratio", sheet="工资条",
                source_row=2, target_row=1, factor=1.5,
            )
        )

    def test_a_ratio_reads_a_row_left_at_the_default_at_that_height(self) -> None:
        # openpyxl writes no ht for a row left at the sheet default.
        for properties, title_height in (
            ('<sheetFormatPr defaultRowHeight="15"/>', "22.5"),
            ("", "22.5"),
            ('<sheetFormatPr defaultRowHeight="12.8"/>', "19.2"),
        ):
            with self.subTest(properties=properties):
                book = self.workbook(
                    {
                        "工资条": sheet(
                            row(1, "", ht=title_height, customHeight="1") + row(2, ""),
                            properties=properties,
                        )
                    }
                )
                self.assertTrue(
                    self.check(
                        book, "excel_row_height_ratio", sheet="工资条",
                        source_row=2, target_row=1, factor=1.5,
                    )
                )
                self.assertFalse(
                    self.check(
                        book, "excel_row_height_ratio", sheet="工资条",
                        source_row=2, target_row=1, factor=2,
                    )
                )

    def test_a_row_with_no_height_of_its_own_has_none_to_compare(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_row_height",
                sheet="工资条",
                rows="3",
                expected_height=15,
                height_comparison="greater_or_equal",
            )
        )

    def test_a_ratio_relates_two_rows_without_naming_a_height(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_row_height_ratio",
                sheet="工资条",
                source_row=2,
                target_row=1,
                factor=2.0,
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_row_height_ratio",
                sheet="工资条",
                source_row=2,
                target_row=1,
                factor=1.5,
            )
        )

    def test_a_hidden_row_is_read_off_its_own_setting(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_rows_hidden", sheet="工资条", rows="4")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_rows_hidden",
                sheet="工资条",
                rows="1|5",
                expected_hidden=False,
            )
        )

    def test_a_sheet_defaulting_its_rows_to_no_height_hides_them(self) -> None:
        book = self.book('<sheetFormatPr zeroHeight="1"/>')
        self.assertTrue(
            self.check(book, "excel_rows_hidden", sheet="工资条", rows="9")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_rows_hidden",
                sheet="工资条",
                rows="5",
                expected_hidden=False,
            )
        )

    def test_a_listed_row_is_shown_on_a_sheet_defaulting_its_rows_to_no_height(self) -> None:
        # Excel writes such a sheet with its visible rows listed and saying
        # nothing about being hidden; only the rows it leaves out are hidden.
        book = self.book('<sheetFormatPr zeroHeight="1"/>')
        self.assertTrue(
            self.check(
                book,
                "excel_rows_hidden",
                sheet="工资条",
                rows="1:3",
                expected_hidden=False,
            )
        )
        self.assertFalse(
            self.check(book, "excel_rows_hidden", sheet="工资条", rows="3")
        )
        self.assertTrue(
            self.check(book, "excel_rows_hidden", sheet="工资条", rows="4|6")
        )

    def test_a_row_span_names_every_row_in_it(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_rows_hidden",
                sheet="工资条",
                rows="1:3|5",
                expected_hidden=False,
            )
        )

    def test_a_custom_height_is_its_own_assertion(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_rows_custom_height", sheet="工资条", rows="1|2")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_rows_custom_height",
                sheet="工资条",
                rows="3",
                expected_custom=False,
            )
        )

    def test_a_row_marked_custom_at_the_sheet_default_keeps_the_default(self) -> None:
        # LibreOffice marks a row it left alone, one whose only text is a wrapped merged cell,
        # as custom at the default height.
        properties = '<sheetFormatPr defaultRowHeight="15"/>'
        book = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="15", customHeight="true")
                    + row(2, "", ht="15.5", customHeight="true")
                    + row(3, "", ht="30", customHeight="true")
                    + row(4, "", customHeight="1"),
                    properties=properties,
                )
            }
        )
        self.assertFalse(self.check(book, "excel_rows_custom_height", sheet="工资条", rows="1"))
        self.assertTrue(
            self.check(book, "excel_rows_custom_height", sheet="工资条", rows="1|2|4", expected_custom=False)
        )
        self.assertTrue(self.check(book, "excel_rows_custom_height", sheet="工资条", rows="3"))
        # A default the worksheet marks as set by hand is itself a height the rows were given.
        standard = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="30", customHeight="1"),
                    properties='<sheetFormatPr defaultRowHeight="30" customHeight="1"/>',
                )
            }
        )
        self.assertTrue(self.check(standard, "excel_rows_custom_height", sheet="工资条", rows="1"))

    def test_a_fitted_height_openpyxl_marks_custom_is_still_the_seeds(self) -> None:
        """LibreOffice stores a fitted row as ht="22.05" customHeight="false"; openpyxl rewrites it customHeight="1"."""
        properties = '<sheetFormatPr defaultRowHeight="15"/>'
        seed = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="22.05", customHeight="false") + row(2, "", ht="108.95", customHeight="false"),
                    properties=properties,
                )
            }
        )
        resaved = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="22.05", customHeight="1") + row(2, "", ht="108.95", customHeight="1"),
                    properties=properties,
                )
            }
        )
        raised = self.workbook(
            {
                "工资条": sheet(
                    row(1, "", ht="40", customHeight="1") + row(2, "", ht="108.95", customHeight="1"),
                    properties=properties,
                )
            }
        )
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_rows_custom_height")

        def custom(doc: OpenXmlPackage, rows: str, expected: bool = True) -> bool:
            params = {"sheet": "工资条", "rows": rows, "expected_custom": expected}
            return spec.evaluate(doc, RuleDefinition(spec.name, params, id="t", error_message="t"), SeedContext(seed))

        self.assertFalse(custom(resaved, "1"))
        self.assertTrue(custom(resaved, "1:2", expected=False))
        self.assertTrue(custom(raised, "1"))
        self.assertFalse(custom(raised, "2"))
        # Without the seed the mark decides, as before.
        self.assertTrue(self.check(resaved, "excel_rows_custom_height", sheet="工资条", rows="1"))

    def test_a_row_outside_the_worksheet_leaves_the_parameter_empty(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_rows_hidden",
                sheet="工资条",
                rows="4|1048577",
            )
        )

class FontStyleTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "工资条": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=0)
                        + cell("B1", value="注1", kind="inlineStr", style=1)
                        + cell("C1", value="1", style=2)
                        + cell("D1", value="1", style=3)
                        + cell("E1", value="1", style=1)
                        + '<c r="F1" t="str" s="1"><f>"注"&amp;1</f><v>注1</v></c>',
                    )
                ),
            },
            style_part=styles(
                fonts="<font><i/><u/><strike/></font>"
                '<font><u val="double"/><vertAlign val="superscript"/></font>'
                '<font><i val="0"/><u val="singleAccounting"/></font>'
                "<font><sz val=\"11\"/></font>",
                cell_xfs='<xf fontId="0"/><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/>',
            ),
        )

    def test_each_toggle_is_turned_on_by_its_element_being_there(self) -> None:
        book = self.book()
        for style in ("italic", "underline", "strikethrough"):
            with self.subTest(style=style):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_cell_font_style",
                        sheet="工资条",
                        addresses="A1",
                        style=style,
                    )
                )

    def test_a_cleared_value_turns_an_inherited_toggle_back_off(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_style",
                sheet="工资条",
                addresses="C1",
                style="italic",
                expected_present=False,
            )
        )

    def test_an_underline_turned_off_by_name_draws_no_line(self) -> None:
        doc = self.workbook(
            {"Song Library": sheet(row(5, cell("F5", value="1", style=0)))},
            style_part=styles(fonts='<font><name val="Calibri"/><u val="none"/></font>'),
        )
        stated = {"sheet": "Song Library", "addresses": "F5", "style": "underline"}
        self.assertTrue(self.check(doc, "excel_cell_font_style", expected_present=False, **stated))
        self.assertFalse(self.check(doc, "excel_cell_font_style", expected_present=True, **stated))

    def test_a_cell_with_no_such_toggle_satisfies_the_negation(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_style",
                sheet="工资条",
                addresses="D1",
                style="strikethrough",
                expected_present=False,
            )
        )

    def test_every_listed_cell_has_to_carry_the_toggle(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_font_style",
                sheet="工资条",
                addresses="A1|D1",
                style="italic",
            )
        )

    def test_a_rule_naming_no_cell_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_font_style",
                sheet="工资条",
                addresses="",
                style="italic",
            )
        )

    def test_an_underline_stating_no_line_is_a_single_one(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_underline_kind",
                sheet="工资条",
                addresses="A1",
                expected_kind="single",
            )
        )

    def test_each_underline_is_read_off_its_own_value(self) -> None:
        book = self.book()
        for address, kind in (("B1", "double"), ("C1", "singleAccounting")):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_cell_font_underline_kind",
                        sheet="工资条",
                        addresses=address,
                        expected_kind=kind,
                    )
                )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_font_underline_kind",
                sheet="工资条",
                addresses="B1",
                expected_kind="single",
            )
        )

    def test_a_cell_with_no_underline_matches_no_line(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_font_underline_kind",
                sheet="工资条",
                addresses="D1",
                expected_kind="single",
            )
        )

    def test_a_superscript_is_read_off_its_own_value(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_vertical_alignment",
                sheet="工资条",
                addresses="B1",
                expected_alignment="superscript",
            )
        )

    def test_a_raised_cell_that_is_not_typed_text_is_read_neither_way(self) -> None:
        # LibreOffice draws a superscript number, or a formula's text, on the baseline and saves it without one.
        for address in ("E1", "F1"):
            for expected in ("superscript", "baseline"):
                with self.subTest(address=address, expected=expected):
                    self.assertFalse(
                        self.check(
                            self.book(),
                            "excel_cell_font_vertical_alignment",
                            sheet="工资条",
                            addresses=address,
                            expected_alignment=expected,
                        )
                    )

    def test_a_font_stating_no_vertical_alignment_sits_on_the_baseline(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_vertical_alignment",
                sheet="工资条",
                addresses="D1",
                expected_alignment="baseline",
            )
        )

    def test_a_cell_the_sheet_does_not_write_sits_on_the_default_baseline(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_font_vertical_alignment",
                sheet="工资条",
                addresses="Z9",
                expected_alignment="baseline",
            )
        )

    def test_a_cell_of_a_missing_sheet_is_not_baseline(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_font_vertical_alignment",
                sheet="缺失",
                addresses="A1",
                expected_alignment="baseline",
            )
        )


class BorderStyleTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "销售记录": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=1)
                        + cell("B1", value="1", style=2)
                        + cell("C1", value="1", style=3)
                        + cell("D1", value="1", style=4),
                    )
                ),
            },
            style_part=styles(
                borders='<border/><border><left style="double"/><right style="double"/>'
                '<top style="double"/><bottom style="double"/></border>'
                '<border><bottom style="thin"/></border>'
                '<border diagonalUp="1" diagonalDown="1">'
                '<diagonal style="thin"/></border>'
                '<border diagonalDown="1"><diagonal/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>'
                '<xf borderId="3"/><xf borderId="4"/>',
            ),
        )

    def test_one_side_is_read_off_its_own_line(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_border_style",
                sheet="销售记录",
                addresses="B1",
                border_side="bottom",
                expected_style="thin",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_border_style",
                sheet="销售记录",
                addresses="B1",
                border_side="bottom",
                expected_style="double",
            )
        )

    def test_all_asks_about_every_edge_rather_than_any_of_them(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_border_style",
                sheet="销售记录",
                addresses="A1",
                border_side="all",
                expected_style="double",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_border_style",
                sheet="销售记录",
                addresses="B1",
                border_side="all",
                expected_style="thin",
            )
        )

    def test_a_side_with_no_line_matches_no_style(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_border_style",
                sheet="销售记录",
                addresses="B1",
                border_side="top",
                expected_style="thin",
            )
        )

    def test_a_line_the_neighbour_draws_is_the_style_of_the_shared_edge(self) -> None:
        doc = self.workbook(
            {"销售记录": sheet(row(2, cell("B2", value="1", style=1)) + row(3, cell("B3", value="1", style=0)))},
            style_part=styles(
                borders='<border/><border><bottom style="double"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        rule = dict(sheet="销售记录", addresses="B3", border_side="top")
        self.assertTrue(self.check(doc, "excel_cell_border_style", expected_style="double", **rule))
        self.assertFalse(self.check(doc, "excel_cell_border_style", expected_style="thin", **rule))

    def test_an_edge_drawn_two_ways_shows_the_wider_line(self) -> None:
        doc = self.workbook(
            {"销售记录": sheet(row(2, cell("B2", value="1", style=1)) + row(3, cell("B3", value="1", style=2)))},
            style_part=styles(
                borders='<border/><border><bottom style="double"/></border><border><top style="thin"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )
        for style, shown in (("double", True), ("thin", False)):
            with self.subTest(style=style):
                self.assertEqual(
                    self.check(
                        doc, "excel_cell_border_style", sheet="销售记录", addresses="B3",
                        border_side="top", expected_style=style,
                    ),
                    shown,
                )

    def test_an_edge_drawn_two_ways_of_one_width_shows_the_right_or_lower_cells_line(self) -> None:
        """LibreOffice draws the line of the cell to the right or below where two lines of one width meet."""

        def book(upper: str, lower: str) -> OpenXmlPackage:
            return self.workbook(
                {"销售记录": sheet(row(2, cell("B2", value="1", style=1)) + row(3, cell("B3", value="1", style=2)))},
                style_part=styles(
                    borders=(
                        f'<border/><border><bottom style="{upper}"/></border>'
                        f'<border><top style="{lower}"/></border>'
                    ),
                    cell_xfs='<xf borderId="0"/><xf borderId="1"/><xf borderId="2"/>',
                ),
            )

        for upper, lower in (("dashed", "thin"), ("thin", "dashed")):
            doc = book(upper, lower)
            for address, side in (("B3", "top"), ("B2", "bottom")):
                for style, shown in ((lower, True), (upper, False)):
                    with self.subTest(upper=upper, address=address, style=style):
                        self.assertEqual(
                            self.check(
                                doc, "excel_cell_border_style", sheet="销售记录", addresses=address,
                                border_side=side, expected_style=style,
                            ),
                            shown,
                        )

    def test_a_diagonal_needs_both_its_line_and_its_direction(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_cell_diagonal_border",
                sheet="销售记录",
                addresses="C1",
                direction="both",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_cell_diagonal_border",
                sheet="销售记录",
                addresses="D1",
                direction="down",
            )
        )

    def test_a_diagonal_styled_none_draws_no_line(self) -> None:
        doc = self.workbook(
            {"销售记录": sheet(row(1, cell("A1", value="1", style=1)))},
            style_part=styles(
                borders='<border/><border diagonalUp="1"><diagonal style="none"/></border>',
                cell_xfs='<xf borderId="0"/><xf borderId="1"/>',
            ),
        )
        self.assertFalse(
            self.check(doc, "excel_cell_diagonal_border", sheet="销售记录", addresses="A1", direction="up")
        )

    def test_a_direction_that_was_not_set_is_not_drawn(self) -> None:
        self.assertFalse(
            self.check(
                self.book(),
                "excel_cell_diagonal_border",
                sheet="销售记录",
                addresses="B1",
                direction="up",
            )
        )

class IndentAndShrinkTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "标题": sheet(
                    row(
                        1,
                        cell("A1", value="1", style=0)
                        + cell("B1", value="1", style=1)
                        + cell("C1", value="1", style=2),
                    )
                ),
            },
            style_part=styles(
                cell_xfs=alignment(horizontal="left", indent="2", shrinkToFit="1")
                + alignment(horizontal="left")
                + "<xf/>",
            ),
        )

    def aligned(self, **attributes: str) -> OpenXmlPackage:
        """A workbook whose A1 is drawn with one alignment."""
        return self.workbook(
            {"标题": sheet(row(1, cell("A1", value="1", style=1)))},
            style_part=styles(cell_xfs="<xf/>" + alignment(**attributes)),
        )

    def test_the_indent_is_read_in_characters(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=2)
        )
        self.assertFalse(
            self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=1)
        )

    def test_a_cell_stating_no_indent_is_not_indented(self) -> None:
        book = self.book()
        for address in ("B1", "C1"):
            with self.subTest(address=address):
                self.assertTrue(
                    self.check(
                        book,
                        "excel_cell_indent",
                        sheet="标题",
                        addresses=address,
                        expected_indent=0,
                    )
                )

    def test_shrink_to_fit_is_read_off_its_own_attribute(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="A1")
        )
        self.assertTrue(
            self.check(
                book,
                "excel_cell_shrink_to_fit",
                sheet="标题",
                addresses="B1",
                expected_shrink=False,
            )
        )

    def test_a_cell_the_sheet_does_not_write_has_the_default_format(self) -> None:
        # The first format here shrinks and indents, so every empty cell does.
        book = self.book()
        self.assertTrue(self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="Z9"))
        self.assertTrue(self.check(book, "excel_cell_indent", sheet="标题", addresses="Z9", expected_indent=2))

    def test_a_cell_of_a_missing_sheet_satisfies_neither(self) -> None:
        book = self.book()
        for expected in (True, False):
            with self.subTest(expected_shrink=expected):
                self.assertFalse(
                    self.check(
                        book,
                        "excel_cell_shrink_to_fit",
                        sheet="缺失",
                        addresses="A1",
                        expected_shrink=expected,
                    )
                )

    def test_a_rule_naming_no_cell_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(self.book(), "excel_cell_indent", sheet="标题", addresses="", expected_indent=0)
        )

    def test_an_indent_counts_only_under_left_alignment(self) -> None:
        # A level under general (openpyxl's Alignment(indent=2)), centring, filling or
        # justifying moves nothing in either application, so it is no indent.
        for horizontal in ("", "general", "center", "fill", "justify", "centerContinuous"):
            stated = {"horizontal": horizontal} if horizontal else {}
            book = self.aligned(indent="2", **stated)
            with self.subTest(horizontal=horizontal):
                self.assertFalse(self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=2))
                self.assertTrue(self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=0))
        book = self.aligned(horizontal="left", indent="2")
        self.assertTrue(self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=2))
        self.assertFalse(self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=0))

    def test_an_indent_excel_alone_draws_is_read_neither_way(self) -> None:
        # Excel indents right-aligned and distributed contents; LibreOffice does not.
        for horizontal in ("right", "distributed"):
            book = self.aligned(horizontal=horizontal, indent="2")
            with self.subTest(horizontal=horizontal):
                for expected in (2, 0):
                    self.assertFalse(
                        self.check(book, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=expected)
                    )
            unindented = self.aligned(horizontal=horizontal)
            self.assertTrue(
                self.check(unindented, "excel_cell_indent", sheet="标题", addresses="A1", expected_indent=0)
            )

    def test_shrinking_overridden_by_another_layout_is_not_shrinking(self) -> None:
        # Wrapping, filling, justifying and distributing leave no single line to shrink.
        for overriding in ({"wrapText": "1"}, {"wrapText": "true"}, {"horizontal": "fill"},
                           {"horizontal": "justify"}, {"horizontal": "distributed"}):
            book = self.aligned(shrinkToFit="1", **overriding)
            with self.subTest(**overriding):
                self.assertFalse(self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="A1"))
                self.assertTrue(
                    self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="A1", expected_shrink=False)
                )
        for kept in ({"horizontal": "center"}, {"horizontal": "right"}, {"vertical": "top"}, {"textRotation": "90"}):
            book = self.aligned(shrinkToFit="1", **kept)
            with self.subTest(**kept):
                self.assertTrue(self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="A1"))

    def test_shrinking_the_applications_may_draw_differently_is_read_neither_way(self) -> None:
        for disputed in ({"vertical": "justify"}, {"vertical": "distributed"}, {"textRotation": "255"}):
            book = self.aligned(shrinkToFit="1", **disputed)
            with self.subTest(**disputed):
                for expected in (True, False):
                    self.assertFalse(
                        self.check(book, "excel_cell_shrink_to_fit", sheet="标题", addresses="A1", expected_shrink=expected)
                    )

class FontSchemeAndTooltipTests(ExcelCellCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            {
                "目录": sheet(
                    row(
                        1,
                        cell("A1", value="报表", kind="inlineStr", style=0)
                        + cell("B1", value="1", style=1)
                        + cell("C1", value="1", style=2),
                    ),
                    hyperlinks=hyperlink("A1", tooltip="打开月度报表", display="报表")
                    + hyperlink("B1", display="无提示"),
                ),
            },
            style_part=styles(
                fonts='<font><name val="等线"/><scheme val="minor"/></font>'
                '<font><name val="等线 Light"/><scheme val="major"/></font>'
                '<font><name val="宋体"/></font>',
                cell_xfs='<xf fontId="0"/><xf fontId="1"/><xf fontId="2"/>',
            ),
        )

    def test_the_display_is_what_the_cell_shows(self) -> None:
        self.assertTrue(
            self.check(
                self.book(),
                "excel_cell_hyperlink_display",
                sheet="目录",
                addresses="A1",
                expected_texts="报表",
            )
        )


class AnswerComparisonTests(unittest.TestCase):
    """How one stored value is compared with one stated answer, the same for every answer rule."""

    def test_a_number_matches_within_half_a_unit_of_the_stated_places(self) -> None:
        self.assertTrue(cell_rules.answer_matches("3.14159", 3.14, 2))
        self.assertFalse(cell_rules.answer_matches("3.14159", 3.15, 2))
        self.assertTrue(cell_rules.answer_matches("3.14159", 3, 0))
        self.assertFalse(cell_rules.answer_matches("3.14159", 3.14, 3))

    def test_text_reading_as_a_number_is_that_number(self) -> None:
        self.assertTrue(cell_rules.answer_matches(" 12 ", 12, 2))

    def test_text_is_exact_apart_from_whitespace_around_the_stated_text(self) -> None:
        self.assertTrue(cell_rules.answer_matches("Conditional support", "Conditional support ", 2))
        self.assertFalse(cell_rules.answer_matches("Conditional support", "conditional support", 2))
        self.assertFalse(cell_rules.answer_matches("Conditional support", 0, 2))

    def test_stored_text_keeping_stray_spaces_is_not_the_answer(self) -> None:
        for stored in ("  Alice ", "Alice ", " Alice", "Alice\t"):
            with self.subTest(stored=stored):
                self.assertFalse(cell_rules.answer_matches(stored, "Alice", 2))
        self.assertFalse(cell_rules.answer_matches(" ", None, 2))
        # An answer stated with its own spaces is that answer; one stated padded is the trimmed text.
        self.assertTrue(cell_rules.answer_matches(" jfk ", " jfk ", 2))
        self.assertTrue(cell_rules.answer_matches("jfk", " jfk ", 2))
        self.assertFalse(cell_rules.answer_matches("jfk ", " jfk ", 2))

    def test_a_date_matches_the_serial_of_that_day(self) -> None:
        self.assertTrue(cell_rules.answer_matches("45292", "2024-01-01", 2))
        self.assertTrue(cell_rules.answer_matches("45292.75", "2024-01-01", 2))
        self.assertFalse(cell_rules.answer_matches("45292", "2024-01-02", 2))
        # A cell typed d holds its date as ISO text, which both applications read as that day.
        self.assertTrue(cell_rules.answer_matches("2024-01-01", "2024-01-01", 2, "d"))
        self.assertTrue(cell_rules.answer_matches("2024-01-01T18:00:00", "2024-01-01", 2, "d"))

    def test_text_spelling_a_date_is_not_a_date(self) -> None:
        # openpyxl's ws["B2"] = "2024-03-15" stores text, which neither sorts nor adds as a date.
        for kind in ("s", "str", "inlineStr", "n"):
            with self.subTest(kind=kind):
                self.assertFalse(cell_rules.answer_matches("2024-01-01", "2024-01-01", 2, kind))
        self.assertFalse(cell_rules.answer_matches("45292", "2024-01-01", 2, "str"))
        # A rule taking no dates reads the stated value as the text it is.
        self.assertTrue(cell_rules.answer_matches("2024-01-01", "2024-01-01", 2, "s", dates=False))

    def test_a_logical_answer_matches_a_logical_cell(self) -> None:
        self.assertTrue(cell_rules.answer_matches("1", True, 2, "b"))
        self.assertFalse(cell_rules.answer_matches("1", False, 2, "b"))

    def test_a_number_is_not_a_logical_value_either_way(self) -> None:
        # A cell storing 1 shows 1, and one storing TRUE shows TRUE.
        self.assertFalse(cell_rules.answer_matches("1", True, 2, "n"))
        self.assertFalse(cell_rules.answer_matches("0", False, 2))
        self.assertFalse(cell_rules.answer_matches("1", 1, 2, "b"))

    def test_an_empty_answer_matches_only_an_empty_cell(self) -> None:
        self.assertTrue(cell_rules.answer_matches("", None, 2))
        self.assertTrue(cell_rules.answer_matches("", "", 2))
        self.assertFalse(cell_rules.answer_matches("3", None, 2))
        self.assertFalse(cell_rules.answer_matches("", 0, 2))


class AnswerRuleTests(ExcelCellCase):
    """Each ``excel_answer_*`` rule reads the stored answers and takes only its own kind and size of answer."""

    TEXTS = ["Conditional support", "Hold", "Release", "Review", "Ready"]
    NUMBERS = [3.14, 12, 7, 0.5, 100]
    DATES = ["2024-01-01", "2024-01-02", "2024-01-03", "2024-01-04", "2024-01-05"]
    FLAGS = [True, False, True, False, True]
    DATE_STYLES = styles(
        cell_xfs='<xf/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="20"/><xf numFmtId="165"/>'
    ).replace("<fonts>", '<numFmts><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;;@"/>'
              '<numFmt numFmtId="165" formatCode="0.00"/></numFmts><fonts>')
    """Formats 0 (General), 14 (the short date), a custom date, 20 (h:mm) and a number format."""

    def answers(self, kind: str, **params: object) -> bool:
        return self.check(self.book, f"excel_answer_{kind}", **params)

    def setUp(self) -> None:
        super().setUp()
        numbers = ["3.14159", "12", "7", "0.5", "100"]
        rows = "".join(
            row(
                index,
                cell(f"A{index}", value=numbers[index - 1])
                + cell(f"B{index}", value=str(index - 1), kind="s")
                + cell(f"C{index}", value=str(45291 + index), style=1)
                + cell(f"D{index}", value=str(index % 2), kind="b"),
            )
            for index in range(1, 6)
        )
        self.book = self.workbook(
            {"Summary": sheet(rows + row(6, '<c r="A6"><f>SUM(A1:A2)</f></c>'))},
            shared_strings="".join(f"<si><t>{text}</t></si>" for text in self.TEXTS),
            style_part=self.DATE_STYLES,
        )

    def test_every_answer_rule_is_recalculated_and_bound_to_its_kind(self) -> None:
        specs = {spec.name: spec for spec in cell_rules.RULE_SPECS if spec.name.startswith("excel_answer_")}
        self.assertEqual({name.removeprefix("excel_answer_") for name in specs}, set(cell_rules.ANSWER_KINDS))
        for name, spec in specs.items():
            self.assertTrue(spec.recalculated)
            self.assertEqual(spec.adapter, cell_rules.RuleAdapter.RULE_RECALCULATED)
            self.assertEqual(spec.bound_arguments, (name.removeprefix("excel_answer_"),))

    def test_an_aggregate_takes_two_or_more_numbers(self) -> None:
        self.assertTrue(self.answers("aggregate", sheet="Summary", addresses="A1:A2", expected_values=[3.14, 12]))
        self.assertTrue(self.answers("aggregate", sheet="Summary", addresses="A1|A5", expected_values=[3.14, 100]))
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="A1", expected_values=[3.14]))
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="B1:B2", expected_values=self.TEXTS[:2]))

    def test_a_per_record_rule_needs_five_records(self) -> None:
        per_record_text = (
            "lookup", "lookup_pick", "lookup_band", "text_split", "text_pattern", "text_join", "text_clean",
            "row_rule", "reconcile_status", "reconcile_diff",
        )
        for kind in per_record_text:
            with self.subTest(kind=kind):
                self.assertTrue(self.answers(kind, sheet="Summary", addresses="B1:B5", expected_values=self.TEXTS))
                self.assertFalse(self.answers(kind, sheet="Summary", addresses="B1:B4", expected_values=self.TEXTS[:4]))
        for kind in ("row_calc", "relative", "reconcile_count"):
            with self.subTest(kind=kind):
                self.assertTrue(self.answers(kind, sheet="Summary", addresses="A1:A5", expected_values=self.NUMBERS))
                self.assertFalse(self.answers(kind, sheet="Summary", addresses="A1:A4", expected_values=self.NUMBERS[:4]))

    def test_each_rule_takes_only_its_own_kind_of_value(self) -> None:
        self.assertFalse(self.answers("text_split", sheet="Summary", addresses="A1:A5", expected_values=self.NUMBERS))
        self.assertFalse(self.answers("row_calc", sheet="Summary", addresses="B1:B5", expected_values=self.TEXTS))
        self.assertFalse(self.answers("reconcile_count", sheet="Summary", addresses="B1:B5", expected_values=self.TEXTS))
        self.assertTrue(self.answers("reconcile_status", sheet="Summary", addresses="D1:D5", expected_values=self.FLAGS))
        self.assertFalse(self.answers("lookup", sheet="Summary", addresses="D1:D5", expected_values=self.FLAGS))

    def test_a_block_rows_were_removed_from_ends_in_the_rows_the_removal_vacated(self) -> None:
        rows = "".join(
            row(index, cell(f"A{index}", value=str(index * 10)) + cell(f"B{index}", value=str(index - 1), kind="s"))
            for index in range(1, 4)
        )
        doc = self.workbook(
            {"Summary": sheet(rows)},
            shared_strings="".join(f"<si><t>{text}</t></si>" for text in self.TEXTS),
        )
        kept = [10, "Conditional support", 20, "Hold", 30, "Release"]

        def removed(expected: list[object]) -> bool:
            return self.check(
                doc, "excel_answer_rows_removed", sheet="Summary", addresses="A1:B5", expected_values=expected
            )

        self.assertTrue(removed(kept + [None] * 4))
        # A record left standing where the removal should have vacated a row fails.
        self.assertFalse(removed(kept[:4] + [None] * 6))
        # A block whose foot is not stated empty, or that states nothing but empty cells, asks nothing.
        self.assertFalse(removed(kept + [None, None, 40, "Review"]))
        self.assertFalse(removed([None] * 10))

    def test_rows_inserted_take_a_block_of_five_rows(self) -> None:
        interleaved = [value for pair in zip(self.NUMBERS, self.TEXTS) for value in pair]
        self.assertTrue(self.answers("rows_inserted", sheet="Summary", addresses="A1:B5", expected_values=interleaved))
        self.assertFalse(
            self.answers("rows_inserted", sheet="Summary", addresses="A1:B4", expected_values=interleaved[:8])
        )

    def test_a_filled_column_states_no_empty_cell(self) -> None:
        self.assertTrue(self.answers("fill_down", sheet="Summary", addresses="B1:B5", expected_values=self.TEXTS))
        self.assertFalse(
            self.answers("fill_down", sheet="Summary", addresses="B1:B5", expected_values=[*self.TEXTS[:4], None])
        )

    def test_a_date_rule_takes_dates_and_an_interval_rule_numbers(self) -> None:
        for kind in ("date_add", "date_add_workdays", "date_boundary"):
            with self.subTest(kind=kind):
                self.assertTrue(self.answers(kind, sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3]))
                self.assertFalse(self.answers(kind, sheet="Summary", addresses="C1:C3", expected_values=[45292, 45293, 45294]))
                self.assertFalse(self.answers(kind, sheet="Summary", addresses="C1:C2", expected_values=self.DATES[:2]))
        for kind in ("date_days_between", "date_workdays_between", "date_tenure"):
            with self.subTest(kind=kind):
                self.assertTrue(self.answers(kind, sheet="Summary", addresses="A1:A3", expected_values=self.NUMBERS[:3]))
                self.assertFalse(self.answers(kind, sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3]))

    def test_a_date_answer_is_counted_in_the_workbook_date_system(self) -> None:
        # 2024-01-01 is 45292 counted from 1899-12-30 and 43830 from 1904-01-01.
        doc = self.workbook(
            {"Summary": sheet("".join(row(index, cell(f"C{index}", value=str(43829 + index), style=1)) for index in range(1, 4)))},
            workbook_properties='<workbookPr date1904="1"/>',
            style_part=self.DATE_STYLES,
        )
        self.assertTrue(
            self.check(doc, "excel_answer_date_add", sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3])
        )
        self.assertFalse(
            self.check(
                doc, "excel_answer_date_add", sheet="Summary", addresses="C1:C3",
                expected_values=["2019-12-31", "2020-01-01", "2020-01-02"],
            )
        )
        self.assertTrue(cell_rules.answer_matches("43830", "2024-01-01", 2, "n", True))
        self.assertFalse(cell_rules.answer_matches("45292", "2024-01-01", 2, "n", True))

    def test_a_date_answer_typed_as_text_is_not_the_date(self) -> None:
        doc = self.workbook(
            {"Summary": sheet("".join(row(index, cell(f"C{index}", value=self.DATES[index - 1], kind="inlineStr")) for index in range(1, 4)))}
        )
        self.assertFalse(
            self.check(doc, "excel_answer_date_add", sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3])
        )
        self.assertTrue(self.answers("date_add", sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3]))

    def dated(self, style: int) -> OpenXmlPackage:
        """C1:C3 holding the serials of 2024-01-01 to 2024-01-03 in one format."""
        return self.workbook(
            {"Summary": sheet("".join(row(index, cell(f"C{index}", value=str(45291 + index), style=style)) for index in range(1, 4)))},
            style_part=self.DATE_STYLES,
        )

    def test_a_date_answer_has_to_be_shown_as_a_date(self) -> None:
        # In General, a time format or a number format the cell shows 45292, not the day.
        for style, shown in ((1, True), (2, True), (0, False), (3, False), (4, False)):
            with self.subTest(style=style):
                self.assertEqual(
                    self.check(self.dated(style), "excel_answer_date_add", sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3]),
                    shown,
                )
        # An ISO-typed cell is drawn with its format too: in General both applications show the serial.
        iso = self.workbook(
            {"Summary": sheet("".join(row(index, f'<c r="C{index}" t="d"><v>{self.DATES[index - 1]}</v></c>') for index in range(1, 4)))},
            style_part=self.DATE_STYLES,
        )
        self.assertFalse(self.check(iso, "excel_answer_date_add", sheet="Summary", addresses="C1:C3", expected_values=self.DATES[:3]))

    def test_a_date_answer_has_to_be_a_date_in_the_submission_and_in_the_recalculated_copy(self) -> None:
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_answer_date_add")
        rule = RuleDefinition(
            spec.name, {"sheet": "Summary", "addresses": "C1:C3", "expected_values": self.DATES[:3]}, id="t", error_message="t"
        )
        # LibreOffice dates a General cell adding days to a date, and saves the format into its copy;
        # Excel draws the submission's General.
        self.assertFalse(spec.evaluate(self.dated(0), rule, None, self.dated(1)))
        self.assertTrue(spec.evaluate(self.dated(1), rule, None, self.dated(1)))
        # The values are the recalculated copy's.
        unwritten = self.workbook(
            {"Summary": sheet("".join(row(index, f'<c r="C{index}" s="1"><f>A{index}+30</f></c>') for index in range(1, 4)))},
            style_part=self.DATE_STYLES,
        )
        self.assertFalse(spec.evaluate(unwritten, rule, None, None))
        self.assertTrue(spec.evaluate(unwritten, rule, None, self.dated(1)))

    def test_a_ranking_needs_three_places(self) -> None:
        self.assertTrue(self.answers("ranking", sheet="Summary", addresses="B1:B3", expected_values=self.TEXTS[:3]))
        self.assertFalse(self.answers("ranking", sheet="Summary", addresses="B1:B2", expected_values=self.TEXTS[:2]))

    def test_a_block_rule_needs_its_rows_and_columns(self) -> None:
        def block(rows: int) -> list[object]:
            return [value for pair in zip(self.NUMBERS[:rows], self.TEXTS[:rows]) for value in pair]

        self.assertTrue(self.answers("summary_table", sheet="Summary", addresses="A1:B3", expected_values=block(3)))
        self.assertFalse(self.answers("summary_table", sheet="Summary", addresses="A1:B2", expected_values=block(2)))
        self.assertTrue(self.answers("reshape", sheet="Summary", addresses="A1:B5", expected_values=block(5)))
        self.assertFalse(self.answers("reshape", sheet="Summary", addresses="A1:B4", expected_values=block(4)))
        self.assertTrue(self.answers("row_extract", sheet="Summary", addresses="B1:B3", expected_values=self.TEXTS[:3]))
        self.assertFalse(self.answers("row_extract", sheet="Summary", addresses="B1:B2", expected_values=self.TEXTS[:2]))
        self.assertTrue(self.answers("distinct_values", sheet="Summary", addresses="B1:B3", expected_values=self.TEXTS[:3]))
        self.assertFalse(self.answers("distinct_values", sheet="Summary", addresses="B1:B2", expected_values=self.TEXTS[:2]))
        self.assertFalse(self.answers("distinct_values", sheet="Summary", addresses="D1:D3", expected_values=self.FLAGS[:3]))
        # One row is not a table, and a single column is not a reshaped block.
        self.assertFalse(self.answers("row_extract", sheet="Summary", addresses="A1:C1", expected_values=[3.14, "Conditional support", "2024-01-01"]))
        self.assertFalse(self.answers("reshape", sheet="Summary", addresses="B1:B5", expected_values=self.TEXTS))

    def test_numbers_one_and_zero_are_not_logical_answers(self) -> None:
        doc = self.workbook(
            {"Checks": sheet("".join(row(index, cell(f"C{index}", value=str(index % 2))) for index in range(2, 7)))}
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_answer_row_rule",
                sheet="Checks",
                addresses="C2:C6",
                expected_values=[False, True, False, True, False],
            )
        )

    def test_a_range_is_read_row_by_row(self) -> None:
        column_major = [*self.NUMBERS[:3], *self.TEXTS[:3]]
        self.assertFalse(self.answers("summary_table", sheet="Summary", addresses="A1:B3", expected_values=column_major))

    def test_a_formula_without_its_computed_result_holds_no_answer(self) -> None:
        # What an openpyxl save leaves behind; the recalculated copy is what answers it.
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="A5:A6", expected_values=[100, 15.14]))

    def test_a_malformed_statement_asserts_nothing(self) -> None:
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="A1:A2", expected_values=[3.14]))
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="A1:A2", expected_values=[{"value": 3.14}, 12]))
        self.assertFalse(self.answers("aggregate", sheet="Summary", addresses="A1:A2", expected_values=[3.14, 12], precision=-1))
        self.assertFalse(self.answers("aggregate", sheet="Missing", addresses="A1:A2", expected_values=[3.14, 12]))


class UnmergedRangeTests(ExcelCellCase):
    """``excel_merged_range`` negated: no merged area overlaps the ranges any more."""

    def book(self, merges: str) -> OpenXmlPackage:
        return self.workbook({"总览": sheet(merges=merges), "其他": sheet()})

    def unmerged(self, doc: OpenXmlPackage, ranges: str, **params: object) -> bool:
        return self.check(
            doc, "excel_merged_range", expected_ranges=ranges, expected_merged=False, **params
        )

    def test_a_range_no_merge_reaches_is_unmerged(self) -> None:
        doc = self.book('<mergeCell ref="A2:B2"/>')
        self.assertTrue(self.unmerged(doc, "A1:H1", sheet="总览"))
        self.assertFalse(self.check(doc, "excel_merged_range", sheet="总览", expected_ranges="A1:H1"))

    def test_the_same_merge_left_in_place_is_not_unmerged(self) -> None:
        doc = self.book('<mergeCell ref="A1:H1"/>')
        self.assertFalse(self.unmerged(doc, "$A$1:$H$1", sheet="总览"))

    def test_a_larger_or_crossing_merge_still_shows_merged_cells(self) -> None:
        self.assertFalse(self.unmerged(self.book('<mergeCell ref="A1:H3"/>'), "A1:H1", sheet="总览"))
        self.assertFalse(self.unmerged(self.book('<mergeCell ref="G1:J1"/>'), "A1:H1", sheet="总览"))
        self.assertTrue(self.unmerged(self.book('<mergeCell ref="I1:J1"/>'), "A1:H1", sheet="总览"))

    def test_every_range_and_every_selected_sheet_is_judged(self) -> None:
        doc = self.book('<mergeCell ref="C5:D5"/>')
        self.assertFalse(self.unmerged(doc, "A1:H1|C5:D6", sheet="总览"))
        self.assertFalse(self.unmerged(doc, "C5:D5"))
        self.assertTrue(self.unmerged(doc, "C5:D5", sheet="其他"))

    def test_an_unreadable_range_or_a_missing_sheet_answers_neither_form(self) -> None:
        doc = self.book("")
        self.assertFalse(self.unmerged(doc, "Sheet1!A1:B2", sheet="总览"))
        self.assertFalse(self.unmerged(doc, "A1:B2", sheet="缺失"))


class SeedContext:
    """What the scorer is given about the task: here only the file the submission started from."""

    result_path = None

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> None:
        return None


class UnmergedTextKeptTests(ExcelCellCase):
    """Given the seed, unmerging keeps the text the merged cell showed."""

    TITLE = row(1, cell("A1", value="季度报告", kind="inlineStr")) + row(3, cell("C3", value="45123.5416666667"))

    def unmerged(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, ranges: str = "A1:D1") -> bool:
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_merged_range")
        rule = RuleDefinition(
            spec.name, {"sheet": "总览", "expected_ranges": ranges, "expected_merged": False}, id="t", error_message="t"
        )
        return spec.evaluate(doc, rule, SeedContext(seed))

    def seed(self) -> OpenXmlPackage:
        return self.workbook({"总览": sheet(self.TITLE, merges='<mergeCell ref="A1:D1"/><mergeCell ref="C3:D4"/>')})

    def test_the_top_left_cell_keeps_its_value(self) -> None:
        kept = self.workbook({"总览": sheet(self.TITLE.replace("45123.5416666667", "45123.541666666664"))})
        self.assertTrue(self.unmerged(kept, self.seed()))
        self.assertTrue(self.unmerged(kept, self.seed(), ranges="A1:D1|C3:D4"))

    def test_clearing_the_text_or_the_sheet_does_not_unmerge(self) -> None:
        self.assertFalse(self.unmerged(self.workbook({"总览": sheet()}), self.seed()))
        without_title = self.workbook({"总览": sheet(row(3, cell("C3", value="45123.5416666667")))})
        self.assertFalse(self.unmerged(without_title, self.seed()))
        # The seed's merge over the range is what is held, wherever the range starts inside it.
        self.assertFalse(self.unmerged(self.workbook({"总览": sheet(row(1, cell("A1", value="季度报告", kind="inlineStr")))}), self.seed(), ranges="D4"))
        self.assertTrue(self.unmerged(without_title, self.seed(), ranges="C3:D4"))

    def test_without_the_seed_only_the_merges_are_read(self) -> None:
        self.assertTrue(self.unmerged(self.workbook({"总览": sheet()}), None))

    def test_a_renamed_worksheet_is_held_against_the_seed_sheet_of_its_old_name(self) -> None:
        # The task also renames 总览, so sheet offers both names; the seed answers only to the old one.
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_merged_range")
        rule = RuleDefinition(
            spec.name, {"sheet": "总览|汇总", "expected_ranges": "C3:D4", "expected_merged": False}, id="t", error_message="t"
        )
        kept = self.workbook({"汇总": sheet(self.TITLE)})
        self.assertTrue(spec.evaluate(kept, rule, SeedContext(self.seed())))
        cleared = self.workbook({"汇总": sheet(row(1, cell("A1", value="季度报告", kind="inlineStr")))})
        self.assertFalse(spec.evaluate(cleared, rule, SeedContext(self.seed())))


class CellTextExactTests(ExcelCellCase):
    """Case, spaces and line breaks are part of the text this rule compares."""

    def exact(self, doc: OpenXmlPackage, texts: object, addresses: str = "A1") -> bool:
        return self.check(
            doc, "excel_cell_text_exact", sheet="名单", addresses=addresses, expected_texts=texts
        )

    def inline_book(self, *texts: str) -> OpenXmlPackage:
        cells = "".join(
            f'<c r="{column}1" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'
            for column, text in zip("ABC", texts)
        )
        return self.workbook({"名单": sheet(row(1, cells))})

    def test_trimmed_text_is_told_apart_from_padded_text(self) -> None:
        padded = self.inline_book("  Zhang  San ")
        self.assertFalse(self.exact(padded, ["Zhang San"]))
        self.assertTrue(self.exact(padded, ["  Zhang  San "]))
        # The loose rule cannot tell the two apart, which is why this one exists.
        self.assertTrue(
            self.check(padded, "excel_cell_text", sheet="名单", addresses="A1", expected_texts=["Zhang San"])
        )
        self.assertTrue(self.exact(self.inline_book("Zhang San"), "Zhang San"))

    def test_letter_case_counts(self) -> None:
        doc = self.inline_book("BEIJING")
        self.assertTrue(self.exact(doc, ["BEIJING"]))
        self.assertFalse(self.exact(doc, ["Beijing"]))

    def test_a_line_break_counts_however_it_is_stored(self) -> None:
        for stored in ("Line one\nLine two", "Line one_x000D_\nLine two", "Line one\r\nLine two"):
            with self.subTest(stored=stored):
                doc = self.workbook(
                    {"名单": sheet(row(1, '<c r="A1" t="s"><v>0</v></c>'))},
                    shared_strings=f'<si><t xml:space="preserve">{stored}</t></si>',
                )
                self.assertTrue(self.exact(doc, ["Line one\nLine two"]))
                self.assertFalse(self.exact(doc, ["Line one Line two"]))

    def test_an_escaped_underscore_stays_literal(self) -> None:
        doc = self.workbook(
            {"名单": sheet(row(1, '<c r="A1" t="s"><v>0</v></c>'))},
            shared_strings="<si><t>code_x005F_x000D_</t></si>",
        )
        self.assertTrue(self.exact(doc, ["code_x000D_"]))

    def test_the_stored_text_is_read_with_its_escapes_decoded(self) -> None:
        # LibreOffice writes a typed or computed "_x0041_" as _x005F_x0041_.
        doc = self.workbook(
            {
                "名单": sheet(
                    row(
                        1,
                        '<c r="A1" t="s"><v>0</v></c>'
                        '<c r="B1" t="inlineStr"><is><t>code_x005F_x0041_</t></is></c>'
                        '<c r="C1" t="str"><f>"code_x0041_"</f><v>code_x005F_x0041_</v></c>'
                        '<c r="D1" t="str"><f>"x"</f><v>Tab_x0009_here</v></c>',
                    )
                )
            },
            shared_strings="<si><t>code_x005F_x0041_</t></si>",
        )
        for address in ("A1", "B1", "C1"):
            with self.subTest(address=address):
                self.assertEqual(doc.excel_cell_raw_text("名单", address), "code_x0041_")
                self.assertTrue(
                    self.check(doc, "excel_cell_text", sheet="名单", addresses=address, expected_texts=["code_x0041_"])
                )
        self.assertEqual(doc.excel_cell_raw_text("名单", "D1"), "Tab\there")

    def test_rich_text_runs_join_and_the_phonetic_guide_is_left_out(self) -> None:
        doc = self.workbook(
            {"名单": sheet(row(1, '<c r="A1" t="s"><v>0</v></c>'))},
            shared_strings=(
                '<si><r><rPr><b/></rPr><t>Total </t></r><r><t>Sales</t></r>'
                '<rPh sb="0" eb="1"><t>ソウ</t></rPh></si>'
            ),
        )
        self.assertTrue(self.exact(doc, ["Total Sales"]))

    def test_a_formula_text_result_is_read_from_its_value(self) -> None:
        doc = self.workbook(
            {"名单": sheet(row(1, '<c r="A1" t="str"><f>UPPER(B1)</f><v>ABC</v></c>'))}
        )
        self.assertTrue(self.exact(doc, ["ABC"]))

    def test_a_number_is_not_text(self) -> None:
        doc = self.workbook({"名单": sheet(row(1, cell("A1", value="42")))})
        self.assertFalse(self.exact(doc, ["42"]))

    def test_one_text_per_cell_or_one_for_every_cell(self) -> None:
        doc = self.inline_book("north", "south")
        self.assertTrue(self.exact(doc, ["north", "south"], addresses="A1:B1"))
        self.assertFalse(self.exact(doc, ["south", "north"], addresses="A1:B1"))
        self.assertFalse(self.exact(doc, ["north"], addresses="A1:B1"))
        self.assertFalse(self.exact(doc, ["north", "south", "east"], addresses="A1:B1"))
        self.assertFalse(self.exact(doc, [""]))
        self.assertFalse(self.exact(doc, [3]))

    def test_the_worksheet_has_to_be_named(self) -> None:
        # Read on every worksheet, a new sheet holding the text would answer for the edited one.
        cells = '<c r="A1" t="inlineStr"><is><t>BEIJING</t></is></c>'
        doc = self.workbook({"名单": sheet(row(1, cell("A1", value="1"))), "备注": sheet(row(1, cells))})
        self.assertFalse(self.check(doc, "excel_cell_text_exact", addresses="A1", expected_texts=["BEIJING"]))
        self.assertTrue(
            self.check(doc, "excel_cell_text_exact", sheet="备注", addresses="A1", expected_texts=["BEIJING"])
        )

    def test_the_rule_reads_the_recalculated_copy(self) -> None:
        spec = next(spec for spec in cell_rules.RULE_SPECS if spec.name == "excel_cell_text_exact")
        self.assertTrue(spec.recalculated)


class LibreOfficeContractTests(unittest.TestCase):
    """Every Excel task is scored on a file LibreOffice saved."""

    def contracts(self, name: str) -> dict[str, dict]:
        path = Path(__file__).resolve().parents[2] / f"taskgen/core/rule_contracts/contracts/excel/{name}"
        return {contract["name"]: contract for contract in json.loads(path.read_text())["contracts"]}

    def test_what_libreoffice_cannot_save_is_not_generated(self) -> None:
        # LibreOffice saves centerContinuous as center.
        for file, rule in (
            ("cell_layout.json", "excel_cell_horizontal_alignment"),
            ("sheet_alignment.json", "excel_sheet_styled_cells_alignment"),
        ):
            enum = self.contracts(file)[rule]["params_schema"]["properties"]["expected_alignment"]["enum"]
            self.assertNotIn("centerContinuous", enum)
            self.assertLessEqual(set(enum), set(cell_rules.HORIZONTAL_ALIGNMENTS))


class MergedCellDrawingTests(ExcelCellCase):
    """A merge draws its top-left cell over the cells it covers, which show nothing of their own."""

    # The way LibreOffice saves a boxed, bold title merged over A1:D1: the
    # covered cells carry the pieces of the box and no alignment.
    STYLES = styles(
        fonts='<font/><font><b/></font>',
        borders='<border/><border><left style="thin"/><top style="thin"/><bottom style="thin"/></border>'
        '<border><top style="thin"/><bottom style="thin"/></border>',
        cell_xfs='<xf/><xf fontId="1" borderId="1"><alignment horizontal="center"/></xf><xf borderId="2"/>'
        '<xf fontId="1"><alignment horizontal="center"/></xf>',
    )

    def book(self, merged: bool) -> OpenXmlPackage:
        title = row(1, cell("A1", value="Report", kind="inlineStr", style=1) + "".join(cell(f"{c}1", style=2) for c in "BCD"))
        header = row(2, "".join(cell(f"{c}2", value=c, kind="inlineStr", style=3) for c in "ABCD"))
        return self.workbook(
            {"Report": sheet(title + header, merges='<mergeCell ref="A1:D1"/>' if merged else "")},
            style_part=self.STYLES,
        )

    def test_covered_cells_are_not_formatted_cells_of_their_own(self) -> None:
        self.assertTrue(
            self.check(self.book(True), "excel_sheet_styled_cells_alignment", sheet="Report", expected_alignment="center")
        )
        self.assertFalse(
            self.check(self.book(False), "excel_sheet_styled_cells_alignment", sheet="Report", expected_alignment="center")
        )

    def test_a_covered_cell_is_read_as_the_merges_top_left_cell(self) -> None:
        for name, params in (
            ("excel_cell_horizontal_alignment", {"expected_alignment": "center"}),
            ("excel_cell_font_bold", {}),
        ):
            for addresses in ("A1:D1", "C1"):
                with self.subTest(rule=name, addresses=addresses):
                    self.assertTrue(self.check(self.book(True), name, sheet="Report", addresses=addresses, **params))
                    self.assertFalse(self.check(self.book(False), name, sheet="Report", addresses=addresses, **params))
        # A covered cell's edge is the merged cell's: the box LibreOffice saved has a left edge and no right one.
        self.assertTrue(
            self.check(self.book(True), "excel_cell_border", sheet="Report", addresses="A1:D1", border_side="top")
        )
        self.assertTrue(
            self.check(self.book(True), "excel_cell_border", sheet="Report", addresses="B1:D1", border_side="left")
        )
        self.assertTrue(
            self.check(
                self.book(True), "excel_cell_border", sheet="Report", addresses="C1", border_side="right", expected_present=False
            )
        )


class MergedBorderTests(ExcelCellCase):
    """The border of a merged cell is read along the merge's outside, where Excel and LibreOffice draw it.

    Excel draws each piece of a merged cell's edge with the side of the cell
    the merge covers there; LibreOffice draws the left and top edges with
    the top-left cell's sides, the right edge with the top-right cell's and
    the bottom edge with the bottom-left cell's. The lines between the cells
    a merge covers are drawn by neither.
    """

    RED = "".join(f'<{side} style="medium"><color rgb="FFFF0000"/></{side}>' for side in cell_rules.EDGE_NEIGHBOURS)
    STYLES = styles(
        borders=f'<border/><border>{RED}</border>'
        '<border><right style="thin"/></border><border><left style="thin"/></border>',
        cell_xfs='<xf/><xf borderId="1"/><xf borderId="2"/><xf borderId="3"/>',
    )

    def book(self, styled: dict[str, int], *, merged: bool = True) -> OpenXmlPackage:
        """B2:C3, merged, with the listed cells given formats; the rest of A1:D4 written unformatted."""
        rows = "".join(
            row(index, "".join(cell(f"{c}{index}", style=styled.get(f"{c}{index}", 0)) for c in "ABCD"))
            for index in range(1, 5)
        )
        return self.workbook(
            {"Data": sheet(rows, merges='<mergeCell ref="B2:C3"/>' if merged else "")}, style_part=self.STYLES
        )

    def border(self, doc: OpenXmlPackage, side: str, *, addresses: str = "B2", present: bool = True) -> bool:
        return self.check(
            doc, "excel_cell_border", sheet="Data", addresses=addresses, border_side=side, expected_present=present
        )

    def test_a_border_on_the_top_left_cell_alone_does_not_box_the_merge(self) -> None:
        # openpyxl's ws["B2"].border over an existing merge: Excel boxes the corner, LibreOffice draws left and top.
        doc = self.book({"B2": 1})
        for side in ("all", "outline", "left", "top", "right", "bottom"):
            with self.subTest(side=side):
                self.assertFalse(self.border(doc, side, addresses="B2:C3" if side == "outline" else "B2"))
        # Drawn along part of their length in Excel and whole in LibreOffice, the left and top edges are not
        # undrawn either; the right and bottom edges are drawn by neither, so taking them off holds.
        self.assertFalse(self.border(doc, "left", present=False))
        self.assertTrue(self.border(doc, "right", present=False))
        self.assertTrue(self.border(doc, "bottom", present=False))
        medium = {"sheet": "Data", "expected_style": "medium"}
        self.assertFalse(self.check(doc, "excel_cell_border_style", addresses="B2", border_side="bottom", **medium))
        self.assertIsNone(cell_rules.edge_line(doc, "Data", "B2", "top"))

    def test_a_merge_boxed_along_its_outside_is_bordered_from_every_cell_it_covers(self) -> None:
        doc = self.book({address: 1 for address in ("B2", "C2", "B3", "C3")})
        for side in ("all", "left", "top", "right", "bottom"):
            for addresses in ("B2", "C3", "B2:C3"):
                with self.subTest(side=side, addresses=addresses):
                    self.assertTrue(self.border(doc, side, addresses=addresses))
                    self.assertFalse(self.border(doc, side, addresses=addresses, present=False))
        self.assertTrue(self.border(doc, "outline", addresses="B2:C3"))
        medium = {"sheet": "Data", "expected_style": "medium"}
        self.assertTrue(self.check(doc, "excel_cell_border_style", addresses="C2", border_side="all", **medium))
        self.assertEqual(cell_rules.edge_line(doc, "Data", "B2", "bottom").get("style"), "medium")

    def test_a_covered_cell_inside_the_merge_borders_nothing(self) -> None:
        # LibreOffice writes the merged cell's border into each cell it covers, so C2 carries a left side
        # between B2 and C2, inside the merge; with the right side taken off, the merge has none.
        doc = self.book({"B2": 1, "C2": 3, "B3": 1, "C3": 3})
        self.assertTrue(self.border(doc, "right", present=False))
        self.assertFalse(self.border(doc, "right"))
        unmerged = self.book({"B2": 1, "C2": 3, "B3": 1, "C3": 3}, merged=False)
        self.assertTrue(self.border(unmerged, "right"))

    def test_one_corner_cell_draws_the_edge_in_libreoffice_alone(self) -> None:
        # The top-right cell's right side: LibreOffice draws the whole edge, Excel the top piece only.
        doc = self.book({"C2": 2})
        self.assertFalse(self.border(doc, "right"))
        self.assertFalse(self.border(doc, "right", present=False))
        self.assertIsNone(cell_rules.edge_drawn(doc, "Data", "C3", "right"))
        both = self.book({"C2": 2, "C3": 2})
        self.assertTrue(self.border(both, "right"))

    def test_the_cells_outside_the_merge_draw_its_edge_piece_by_piece(self) -> None:
        doc = self.book({"D2": 3, "D3": 3})
        self.assertTrue(self.border(doc, "right"))
        self.assertTrue(self.border(doc, "left", addresses="D3"))
        half = self.book({"D3": 3})
        self.assertFalse(self.border(half, "right"))
        self.assertFalse(self.border(half, "right", present=False))
        # D3's own left edge is one piece, drawn by D3 in both applications.
        self.assertTrue(self.border(half, "left", addresses="D3"))


class SeedKeptNegationTests(ExcelCellCase):
    """Given the seed, a format is not taken off by taking away what it formats."""

    STYLES = styles(
        fonts="<font/><font><i/></font>",
        borders='<border/><border><bottom style="thin"/></border>',
        cell_xfs='<xf/><xf fontId="1" borderId="1"><alignment horizontal="center" wrapText="1"/></xf>',
    )
    NOTE = "Separate corroborated observations"

    def book(self, rows: str, *, columns: str = "") -> OpenXmlPackage:
        return self.workbook({"Read Me": sheet(rows, columns=columns)}, style_part=self.STYLES)

    def seed(self) -> OpenXmlPackage:
        return self.book(
            row(9, cell("B9", value=self.NOTE, kind="inlineStr", style=1) + cell("C9", value="7"))
            + row(10, cell("B10", value="Next step", kind="inlineStr") + cell("C10", value="8"))
            + row(14, cell("A14", value="archived", kind="inlineStr"), hidden="1")
            + row(15, cell("A15", value="kept", kind="inlineStr")),
            columns=column(3, 3, hidden="1"),
        )

    NEGATIONS = (
        ("excel_cell_font_style", {"addresses": "B9", "style": "italic", "expected_present": False}),
        ("excel_cell_horizontal_alignment", {"addresses": "B9", "expected_alignment": "general"}),
        ("excel_cell_word_wrap", {"addresses": "B9", "expected_wrap": False}),
        ("excel_cell_border", {"addresses": "B9", "border_side": "bottom", "expected_present": False}),
    )

    def judged(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        with seed_in_view(lambda: seed):
            return self.check(doc, name, sheet="Read Me", **params)

    def test_a_format_taken_off_the_text_it_formatted_passes(self) -> None:
        undone = self.book(
            row(9, cell("B9", value=self.NOTE, kind="inlineStr") + cell("C9", value="7"))
            + row(10, cell("B10", value="Next step", kind="inlineStr") + cell("C10", value="8"))
            + row(14, cell("A14", value="archived", kind="inlineStr"))
            + row(15, cell("A15", value="kept", kind="inlineStr"))
        )
        for name, params in self.NEGATIONS:
            with self.subTest(rule=name):
                self.assertTrue(self.judged(undone, self.seed(), name, **params))
                self.assertFalse(self.judged(self.seed(), self.seed(), name, **params))
        self.assertTrue(self.judged(undone, self.seed(), "excel_rows_hidden", rows="14", expected_hidden=False))
        self.assertTrue(self.judged(undone, self.seed(), "excel_columns_hidden", columns="C", expected_hidden=False))

    def test_clearing_the_cell_or_deleting_its_row_takes_nothing_off(self) -> None:
        cleared = self.book(
            row(10, cell("B10", value="Next step", kind="inlineStr") + cell("C10", value="8"))
            + row(15, cell("A15", value="kept", kind="inlineStr"))
        )
        # Row 9 deleted: the row below moves up into it, and row 15 into row 14.
        deleted = self.book(
            row(9, cell("B9", value="Next step", kind="inlineStr") + cell("C9", value="8"))
            + row(14, cell("A14", value="kept", kind="inlineStr"))
        )
        for doc in (cleared, deleted):
            for name, params in self.NEGATIONS:
                with self.subTest(rule=name, doc=doc.filename):
                    self.assertFalse(self.judged(doc, self.seed(), name, **params))
                    # Without the seed there is nothing to hold the cell to.
                    self.assertTrue(self.judged(doc, None, name, **params))
        self.assertFalse(self.judged(deleted, self.seed(), "excel_rows_hidden", rows="14", expected_hidden=False))
        # Column C deleted: what it held is gone, though no column is hidden any more.
        no_column = self.book(
            row(9, cell("B9", value=self.NOTE, kind="inlineStr", style=1))
            + row(10, cell("B10", value="Next step", kind="inlineStr"))
        )
        unhidden = {"columns": "C", "expected_hidden": False}
        self.assertFalse(self.judged(no_column, self.seed(), "excel_columns_hidden", **unhidden))
        self.assertTrue(self.judged(no_column, None, "excel_columns_hidden", **unhidden))


class DiagonalBorderStyleTests(ExcelCellCase):
    def test_a_diagonal_line_with_no_direction_has_no_style(self) -> None:
        doc = self.workbook(
            {"表": sheet(row(1, cell("A1", value="1", style=1) + cell("B1", value="1", style=2)))},
            style_part=styles(
                borders='<border/><border><diagonal style="dashed"/></border>'
                '<border diagonalUp="1"><diagonal style="dashed"/></border>',
                cell_xfs='<xf/><xf borderId="1"/><xf borderId="2"/>',
            ),
        )
        rule = {"sheet": "表", "border_side": "diagonal", "expected_style": "dashed"}
        self.assertFalse(self.check(doc, "excel_cell_border_style", addresses="A1", **rule))
        self.assertTrue(self.check(doc, "excel_cell_border_style", addresses="B1", **rule))


class OmittedSheetNegationTests(ExcelCellCase):
    """With sheet omitted, a negation is judged on every worksheet, so an untouched one does not answer it."""

    def book(self, data_cells: str, *, columns: str = "") -> OpenXmlPackage:
        return self.workbook(
            {
                "Data": sheet(row(1, data_cells), columns=columns),
                "Notes": sheet(row(1, cell("A1", value="note", kind="inlineStr"))),
            },
            style_part=styles(
                fonts="<font/><font><b/></font>",
                borders='<border/><border><left style="thin"/></border>',
                cell_xfs='<xf/><xf fontId="1"/><xf borderId="1"/>',
            ),
        )

    def test_a_negation_left_undone_on_the_changed_worksheet_fails(self) -> None:
        doc = self.book(
            cell("A1", value="Header", kind="inlineStr", style=1)
            + cell("B1", value="x", kind="inlineStr", style=2)
            + cell("D1", value="DRAFT", kind="inlineStr"),
            columns=column(3, 3, hidden="1"),
        )
        for name, params in (
            ("excel_cell_font_bold", {"addresses": "A1", "expected_bold": False}),
            ("excel_cell_border", {"addresses": "B1", "border_side": "left", "expected_present": False}),
            ("excel_columns_hidden", {"columns": "C", "expected_hidden": False}),
            ("excel_cell_text", {"addresses": "D1", "expected_texts": ["DRAFT"], "match": "not_equals"}),
            ("excel_cell_horizontal_alignment", {"addresses": "A1", "expected_alignment": "general"}),
        ):
            with self.subTest(rule=name):
                expected = name == "excel_cell_horizontal_alignment"
                self.assertIs(self.check(doc, name, **params), expected)
        # The assertions themselves are still answered by the one worksheet that has them.
        self.assertTrue(self.check(doc, "excel_cell_font_bold", addresses="A1"))
        self.assertTrue(self.check(doc, "excel_columns_hidden", columns="C"))

    def test_a_negation_done_on_the_changed_worksheet_passes(self) -> None:
        doc = self.book(cell("A1", value="Header", kind="inlineStr") + cell("B1", value="x", kind="inlineStr"))
        self.assertTrue(self.check(doc, "excel_cell_font_bold", addresses="A1", expected_bold=False))
        self.assertTrue(
            self.check(doc, "excel_cell_border", addresses="B1", border_side="left", expected_present=False)
        )
        self.assertTrue(self.check(doc, "excel_columns_hidden", columns="C", expected_hidden=False))
        self.assertTrue(
            self.check(doc, "excel_cell_text", addresses="D1", expected_texts=["DRAFT"], match="not_equals")
        )


if __name__ == "__main__":
    unittest.main()
