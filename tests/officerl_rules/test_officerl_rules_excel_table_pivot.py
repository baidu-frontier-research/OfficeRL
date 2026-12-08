from __future__ import annotations

import re
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import table_pivot
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


def data_field(name: str, *, field: int = 0, subtotal: str = "") -> str:
    """One pivot value field, stating a function only when it is not a sum."""
    stated = f' subtotal="{subtotal}"' if subtotal else ""
    return f'<dataField name="{name}" fld="{field}"{stated}/>'


class ExcelPivotCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        *pivots: str,
        sheet_name: str = "汇总",
        cache_fields: tuple[str, ...] = ("销售额", "单价", "订单号"),
    ) -> OpenXmlPackage:
        """A workbook whose one worksheet shows one pivot table per stated
        dataFields block, every pivot summarising one cache of ``cache_fields``.

        The stored output captions the value fields as a refresh writes them,
        across A3:B6 in their order."""
        self._count += 1
        captions = [name for fields in pivots for name in re.findall(r'name="([^"]*)"', fields)]
        cells = [inline(f"{'AB'[place % 2]}{3 + place // 2}", caption) for place, caption in enumerate(captions)]
        output = "".join(
            f'<row r="{3 + line}">{"".join(cells[2 * line : 2 * line + 2])}</row>'
            for line in range((len(cells) + 1) // 2)
        )
        path = self.root / f"book{self._count}.xlsx"
        cache_type = f"{R}/pivotCacheDefinition"
        fields = "".join(f'<cacheField name="{name}"/>' for name in cache_fields)
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/pivotCache/pivotCacheDefinition1.xml",
                f'<pivotCacheDefinition xmlns="{S}"><cacheFields>{fields}</cacheFields>'
                "</pivotCacheDefinition>",
            )
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                + "".join(
                    f'<Relationship Id="rIdPivot{index}" Type="{R}/pivotTable" '
                    f'Target="../pivotTables/pivotTable{index}.xml"/>'
                    for index in range(1, len(pivots) + 1)
                )
                + "</Relationships>",
            )
            for index in range(1, len(pivots) + 1):
                archive.writestr(
                    f"xl/pivotTables/_rels/pivotTable{index}.xml.rels",
                    f'<Relationships xmlns="{RELATIONSHIPS}">'
                    f'<Relationship Id="rIdCache" Type="{cache_type}" '
                    'Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>',
                )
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
                'Target="worksheets/sheet1.xml"/></Relationships>',
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData>{output}</sheetData></worksheet>',
            )
            for index, fields in enumerate(pivots, start=1):
                archive.writestr(
                    f"xl/pivotTables/pivotTable{index}.xml",
                    f'<pivotTableDefinition xmlns="{S}" name="数据透视表{index}">'
                    '<location ref="A3:B6"/>'
                    f"<dataFields>{fields}</dataFields></pivotTableDefinition>",
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in table_pivot.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


DATES = '<sharedItems containsDate="1"><d v="2026-01-04T00:00:00"/><d v="2026-02-10T00:00:00"/></sharedItems>'
NUMBERS = '<sharedItems containsNumber="1"><n v="3"/><n v="17"/></sharedItems>'
TEXTS = '<sharedItems><s v="North"/><s v="South"/></sharedItems>'
MONTHS = (
    '<groupItems count="4"><s v="&lt;1/4/2026"/><s v="Jan"/><s v="Feb"/>'
    '<s v="&gt;2/11/2026"/></groupItems>'
)


class TableTotalRowTests(ExcelPivotCase):
    def book(self, table: str, rows: str = "") -> OpenXmlPackage:
        import zipfile
        self._count += 1
        path = self.root / f"totals{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="明细" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rId1" Type="{WORKSHEET_TYPE}" '
                'Target="worksheets/sheet1.xml"/></Relationships>',
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData>{rows}</sheetData></worksheet>',
            )
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}">'
                f'<Relationship Id="rIdTable" Type="{R}/table" '
                'Target="../tables/table1.xml"/></Relationships>',
            )
            archive.writestr("xl/tables/table1.xml", table)
        return OpenXmlPackage(path)

    def deck(self, totals: str = '1', total_cells: str | None = None) -> OpenXmlPackage:
        """A two-column table over A1:B10 whose last row is the totals row
        Excel writes: a label under 产品 and a SUBTOTAL under 金额."""
        if total_cells is None:
            total_cells = (
                '<c r="A10" t="inlineStr"><is><t>汇总</t></is></c>'
                '<c r="B10"><f>SUBTOTAL(109,明细表[金额])</f><v>90</v></c>'
            )
        return self.book(
            f'<table xmlns="{S}" id="1" name="明细表" displayName="明细表" '
            f'ref="A1:B10" totalsRowCount="{totals}"><tableColumns count="2">'
            '<tableColumn id="1" name="产品" totalsRowLabel="汇总"/>'
            '<tableColumn id="2" name="金额" totalsRowFunction="sum"/>'
            "</tableColumns></table>",
            rows=f'<row r="10">{total_cells}</row>',
        )

    def test_the_row_and_the_function_are_both_read(self) -> None:
        book = self.deck()
        self.assertTrue(self.check(book, "excel_table_total_row", sheet="明细"))
        self.assertTrue(
            self.check(
                book,
                "excel_table_total_row",
                sheet="明细",
                column_name="金额",
                expected_function="sum",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_table_total_row",
                sheet="明细",
                column_name="金额",
                expected_function="average",
            )
        )

    def test_a_column_with_no_function_shows_nothing(self) -> None:
        self.assertTrue(
            self.check(
                self.deck(),
                "excel_table_total_row",
                sheet="明细",
                column_name="产品",
                expected_function="none",
            )
        )

    def test_a_subtotal_over_the_wrong_column_is_not_the_total(self) -> None:
        """SUBTOTAL(109, …) must reference this column, not just carry the aggregate code."""
        right = self.deck(
            total_cells='<c r="A10" t="inlineStr"><is><t>汇总</t></is></c>'
            '<c r="B10"><f>SUBTOTAL(109,B2:B9)</f><v>90</v></c>'
        )
        self.assertTrue(
            self.check(
                right, "excel_table_total_row", sheet="明细",
                column_name="金额", expected_function="sum",
            )
        )
        wrong = self.deck(
            total_cells='<c r="A10" t="inlineStr"><is><t>汇总</t></is></c>'
            '<c r="B10"><f>SUBTOTAL(109,A2:A9)</f><v>90</v></c>'
        )
        self.assertFalse(
            self.check(
                wrong, "excel_table_total_row", sheet="明细",
                column_name="金额", expected_function="sum",
            )
        )

    def test_a_table_with_no_totals_row_satisfies_the_negation(self) -> None:
        book = self.deck(totals="0")
        self.assertTrue(
            self.check(
                book, "excel_table_total_row", sheet="明细", expected_present=False
            )
        )
        self.assertFalse(self.check(book, "excel_table_total_row", sheet="明细"))

    def test_the_record_alone_does_not_compute_a_total(self) -> None:
        book = self.deck(total_cells="")
        self.assertTrue(self.check(book, "excel_table_total_row", sheet="明细"))
        self.assertFalse(
            self.check(
                book, "excel_table_total_row", sheet="明细", column_name="金额",
                expected_function="sum",
            )
        )

    def test_the_plain_function_over_the_column_body_shows_the_same_total(self) -> None:
        """While no row is hidden, SUM of the column's data cells is the SUBTOTAL result."""
        for formula, function, answer in (
            ("SUM(B2:B9)", "sum", True),
            ("SUM($B$2:$B$9)", "sum", True),
            ("=SUM(明细!B2:B9)", "sum", True),
            ("SUM(明细表[金额])", "sum", True),
            ("SUM(明细表[[#Data],[金额]])", "sum", True),
            ("SUM([金额])", "sum", True),
            ("AVERAGE(B2:B9)", "average", True),
            ("_xlfn.STDEV.S(B2:B9)", "stdDev", True),
            ("COUNTA(B2:B9)", "count", True),
            ("COUNT(B2:B9)", "count", False),
            ("SUM(B2:B9)", "average", False),
            ("SUM(B2:B8)", "sum", False),
            ("SUM(B1:B9)", "sum", False),
            ("SUM(B2:B10)", "sum", False),
            ("SUM(A2:A9)", "sum", False),
            ("SUM(其他!B2:B9)", "sum", False),
            ("SUM(明细表[产品])", "sum", False),
            ("SUM(其他表[金额])", "sum", False),
            ("SUM(明细表[#All])", "sum", False),
            ("SUM(B2:B9)+1", "sum", False),
            ("SUM(B2:B9,B2)", "sum", False),
            ("2*SUM(B2:B9)", "sum", False),
        ):
            with self.subTest(formula=formula, function=function):
                book = self.deck(total_cells=f'<c r="B10"><f>{formula}</f><v>90</v></c>')
                self.assertEqual(
                    self.check(
                        book, "excel_table_total_row", sheet="明细", column_name="金额",
                        expected_function=function,
                    ),
                    answer,
                )
        constant = self.deck(total_cells='<c r="B10"><v>90</v></c>')
        self.assertFalse(
            self.check(
                constant, "excel_table_total_row", sheet="明细", column_name="金额",
                expected_function="sum",
            )
        )

    def test_a_structured_reference_names_its_column_in_any_letter_case(self) -> None:
        table = (
            f'<table xmlns="{S}" id="1" name="Sales" displayName="Sales" '
            'ref="A1:B10" totalsRowCount="1"><tableColumns count="2">'
            '<tableColumn id="1" name="Region"/><tableColumn id="2" name="Revenue" totalsRowFunction="sum"/>'
            "</tableColumns></table>"
        )
        for formula, answer in (
            ("SUBTOTAL(109,Sales[Revenue])", True),
            ("SUBTOTAL(109,sales[revenue])", True),
            ("SUBTOTAL(109,Sales[[#Data],[REVENUE]])", True),
            ("SUM(Sales[revenue])", True),
            ("SUBTOTAL(109,Sales[region])", False),
            ("SUBTOTAL(109,Sales[Rev enue])", False),
        ):
            with self.subTest(formula=formula):
                book = self.book(table, rows=f'<row r="10"><c r="B10"><f>{formula}</f></c></row>')
                self.assertEqual(
                    self.check(
                        book, "excel_table_total_row", sheet="明细", column_name="Revenue",
                        expected_function="sum",
                    ),
                    answer,
                )

    def test_a_hidden_row_parts_the_plain_function_from_the_totals_row(self) -> None:
        table = (
            f'<table xmlns="{S}" id="1" name="明细表" displayName="明细表" '
            'ref="A1:B10" totalsRowCount="1"><tableColumns count="2">'
            '<tableColumn id="1" name="产品"/><tableColumn id="2" name="金额" totalsRowFunction="sum"/>'
            "</tableColumns></table>"
        )
        for formula, answer in (("SUM(B2:B9)", False), ("SUBTOTAL(109,明细表[金额])", True)):
            with self.subTest(formula=formula):
                book = self.book(
                    table,
                    rows=f'<row r="4" hidden="1"/><row r="10"><c r="B10"><f>{formula}</f></c></row>',
                )
                self.assertEqual(
                    self.check(
                        book, "excel_table_total_row", sheet="明细", column_name="金额",
                        expected_function="sum",
                    ),
                    answer,
                )

    def test_the_totals_cell_is_read_for_its_aggregate(self) -> None:
        book = self.deck(total_cells='<c r="B10"><f>SUBTOTAL(101,[金额])</f></c>')
        for function, answer in (("average", True), ("sum", False), ("custom", True)):
            with self.subTest(expected_function=function):
                self.assertEqual(
                    self.check(
                        book, "excel_table_total_row", sheet="明细", column_name="金额",
                        expected_function=function,
                    ),
                    answer,
                )

    def test_a_column_goes_by_the_text_its_header_cell_shows(self) -> None:
        """openpyxl renames the header cell and leaves tableColumn@name; LibreOffice computes Sales[Revenue]."""
        table = (
            f'<table xmlns="{S}" id="1" name="Sales" displayName="Sales" '
            'ref="A1:B10" totalsRowCount="1"><tableColumns count="2">'
            '<tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount" totalsRowFunction="sum"/>'
            "</tableColumns></table>"
        )
        header = '<row r="1">' + inline("A1", "Region") + inline("B1", "Revenue") + "</row>"
        for formula, column, answer in (
            ("SUBTOTAL(109,Sales[Revenue])", "Revenue", True),
            ("SUBTOTAL(109,Sales[Amount])", "Revenue", True),
            ("SUBTOTAL(109,Sales[Revenue])", "Amount", True),
            ("SUBTOTAL(109,Sales[Region])", "Revenue", False),
            ("SUBTOTAL(109,Sales[Revenue])", "Turnover", False),
        ):
            with self.subTest(formula=formula, column=column):
                book = self.book(table, rows=header + f'<row r="10"><c r="B10"><f>{formula}</f></c></row>')
                self.assertIs(
                    self.check(
                        book, "excel_table_total_row", sheet="明细", column_name=column, expected_function="sum"
                    ),
                    answer,
                )
        hidden = self.book(table.replace('totalsRowCount="1"', 'totalsRowCount="0"'), rows=header)
        self.assertTrue(
            self.check(hidden, "excel_table_total_row", sheet="明细", column_name="Revenue", expected_present=False)
        )


def inline(reference: str, text: str, style: int | None = None) -> str:
    """One cell showing a text of its own."""
    stated = f' s="{style}"' if style is not None else ""
    return f'<c r="{reference}"{stated} t="inlineStr"><is><t>{text}</t></is></c>'


def number(reference: str, value: str, style: int | None = None) -> str:
    stated = f' s="{style}"' if style is not None else ""
    return f'<c r="{reference}"{stated}><v>{value}</v></c>'


def relationships(*entries: tuple[str, str, str]) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">' + "".join(
        f'<Relationship Id="{identifier}" Type="{kind}" Target="{target}"/>'
        for identifier, kind, target in entries
    ) + "</Relationships>"


class ExcelPackageCase(ExcelPivotCase):
    """Workbooks assembled from their parts, one worksheet named 汇总 and,
    when stated, a source worksheet named 数据."""

    def package(
        self,
        rows: str = "",
        *,
        parts: dict[str, str] | None = None,
        sheet_relationships: tuple[tuple[str, str, str], ...] = (),
        workbook_relationships: tuple[tuple[str, str, str], ...] = (),
        source_rows: str = "",
        styles: str = "",
        sheet_extra: str = "",
        workbook_extra: str = "",
    ) -> OpenXmlPackage:
        self._count += 1
        path = self.root / f"package{self._count}.xlsx"
        sheets = '<sheet name="汇总" sheetId="1" r:id="rId1"/>'
        entries = [("rId1", WORKSHEET_TYPE, "worksheets/sheet1.xml")]
        if source_rows:
            sheets += '<sheet name="数据" sheetId="2" r:id="rId2"/>'
            entries.append(("rId2", WORKSHEET_TYPE, "worksheets/sheet2.xml"))
        entries.extend(workbook_relationships)
        if styles:
            entries.append(("rIdStyles", f"{R}/styles", "styles.xml"))
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>{sheets}</sheets>{workbook_extra}</workbook>',
            )
            archive.writestr("xl/_rels/workbook.xml.rels", relationships(*entries))
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData>{rows}</sheetData>'
                f"{sheet_extra}</worksheet>",
            )
            if source_rows:
                archive.writestr(
                    "xl/worksheets/sheet2.xml",
                    f'<worksheet xmlns="{S}"><sheetData>{source_rows}</sheetData></worksheet>',
                )
            if sheet_relationships:
                archive.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    relationships(*sheet_relationships),
                )
            if styles:
                archive.writestr("xl/styles.xml", styles)
            for member, body in (parts or {}).items():
                archive.writestr(member, body)
        return OpenXmlPackage(path)


TABLE_RELATIONSHIP = ("rIdTable", f"{R}/table", "../tables/table1.xml")


class TableHeaderEffectTests(ExcelPackageCase):
    HEADERS = ["Milestone", "Target window", "Status"]

    def table(self, names: list[str], *, attributes: str = "") -> str:
        columns = "".join(
            f'<tableColumn id="{index}" name="{name}"/>'
            for index, name in enumerate(names, start=1)
        )
        return (
            f'<table xmlns="{S}" id="1" name="Table1" displayName="Table1" ref="A4:C10"'
            f' {attributes}><tableColumns count="3">{columns}</tableColumns></table>'
        )

    def test_renaming_only_the_table_record_leaves_the_grid_headers(self) -> None:
        cells = "".join(
            inline(f"{column}4", text)
            for column, text in zip("ABC", ["Item", "Window", "State"])
        )
        doc = self.package(
            f'<row r="4">{cells}</row>',
            parts={"xl/tables/table1.xml": self.table(self.HEADERS)},
            sheet_relationships=(TABLE_RELATIONSHIP,),
        )
        self.assertFalse(
            self.check(doc, "excel_table_headers", sheet="汇总", expected_headers=self.HEADERS)
        )

    def test_header_cells_renamed_with_openpyxl_are_the_headers(self) -> None:
        import openpyxl
        from openpyxl.worksheet.table import Table

        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "汇总"
        for column, text in enumerate(["Item", "Window", "State"], start=1):
            worksheet.cell(row=4, column=column, value=text)
        for row in range(5, 11):
            for column in range(1, 4):
                worksheet.cell(row=row, column=column, value=row * column)
        worksheet.add_table(Table(displayName="Table1", ref="A4:C10"))
        first = self.root / "table0.xlsx"
        workbook.save(first)
        workbook = openpyxl.load_workbook(first)
        for column, text in enumerate(self.HEADERS, start=1):
            workbook["汇总"].cell(row=4, column=column, value=text)
        second = self.root / "table1.xlsx"
        workbook.save(second)
        self.assertTrue(
            self.check(
                OpenXmlPackage(second), "excel_table_headers", sheet="汇总",
                expected_headers=self.HEADERS,
            )
        )

    def test_a_table_showing_no_header_row_is_read_off_its_record(self) -> None:
        doc = self.package(
            parts={"xl/tables/table1.xml": self.table(self.HEADERS, attributes='headerRowCount="0"')},
            sheet_relationships=(TABLE_RELATIONSHIP,),
        )
        self.assertTrue(
            self.check(doc, "excel_table_headers", sheet="汇总", expected_headers=self.HEADERS)
        )


CACHE_TYPE = f"{R}/pivotCacheDefinition"
RECORDS_TYPE = f"{R}/pivotCacheRecords"
PIVOT_RELATIONSHIP = ("rIdPivot", f"{R}/pivotTable", "../pivotTables/pivotTable1.xml")
CACHE = (
    f'<pivotCacheDefinition xmlns="{S}" recordCount="3">'
    '<cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="数据"/></cacheSource>'
    '<cacheFields count="3"><cacheField name="Region"><sharedItems count="2">'
    '<s v="East"/><s v="West"/></sharedItems></cacheField>'
    '<cacheField name="Concrete"><sharedItems containsNumber="1"/></cacheField>'
    '<cacheField name="Labour Hours"><sharedItems containsNumber="1"/></cacheField>'
    "</cacheFields></pivotCacheDefinition>"
)
SOURCE_ROWS = (
    '<row r="1">' + inline("A1", "Region") + inline("B1", "Concrete") + inline("C1", "Labour Hours") + "</row>"
    '<row r="2">' + inline("A2", "East") + number("B2", "4") + number("C2", "5") + "</row>"
    '<row r="3">' + inline("A3", "West") + number("B3", "3") + number("C3", "7") + "</row>"
    '<row r="4">' + inline("A4", "East") + number("B4", "2") + number("C4", "1") + "</row>"
)
FIELDS = (
    '<pivotFields count="3"><pivotField axis="axisRow" showAll="0">'
    '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
    '<pivotField dataField="1" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
    '<rowFields count="1"><field x="0"/></rowFields>'
    '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
    '<colItems count="1"><i/></colItems>'
)
OUTPUT_ROWS = (
    '<row r="3">' + inline("A3", "Row Labels") + inline("B3", "Sum of Labour Hours") + "</row>"
    '<row r="4">' + inline("A4", "East") + number("B4", "6") + "</row>"
    '<row r="5">' + inline("A5", "West") + number("B5", "7") + "</row>"
    '<row r="6">' + inline("A6", "Grand Total") + number("B6", "13") + "</row>"
)
LABOUR = '<dataFields count="1"><dataField name="Sum of Labour Hours" fld="2"/></dataFields>'
LOCATION = '<location ref="A3:B6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
"""Where OUTPUT_ROWS sits: a header row, then the values from column B on."""


def output_rows(*captions: str) -> str:
    """OUTPUT_ROWS with the value fields captioned as given, from column B on."""
    columns = "BCDE"
    return (
        '<row r="3">' + inline("A3", "Row Labels")
        + "".join(inline(f"{columns[place]}3", caption) for place, caption in enumerate(captions)) + "</row>"
        + "".join(
            f'<row r="{line}">' + inline(f"A{line}", label)
            + "".join(number(f"{columns[place]}{line}", "1") for place in range(len(captions))) + "</row>"
            for line, label in ((4, "East"), (5, "West"), (6, "Grand Total"))
        )
    )

RECORDS = (
    '<r><x v="0"/><n v="4"/><n v="5"/></r><r><x v="1"/><n v="3"/><n v="7"/></r>'
    '<r><x v="0"/><n v="2"/><n v="1"/></r>'
)
"""The cache records of SOURCE_ROWS: East, West, East."""
LIBREOFFICE_APP = {
    "docProps/app.xml": (
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>LibreOffice/26.2.6.3$Linux_X86_64 LibreOffice_project/8221e31</Application></Properties>"
    )
}
"""The extended properties a LibreOffice save writes, as ``extra_parts``."""
REFRESHED_CACHE = CACHE.replace('recordCount="3"', 'recordCount="3" refreshOnLoad="1"')
EAST_ONLY_LAYOUT = ('<i><x/></i><i><x v="1"/></i>', '<i><x/></i>')
"""FIELDS' row lines rewritten to lay out East alone."""


class PivotEffectCase(ExcelPackageCase):
    def pivot(
        self,
        body: str,
        *,
        attributes: str = "",
        rows: str = OUTPUT_ROWS,
        cache: str = CACHE,
        source_rows: str = SOURCE_ROWS,
        styles: str = "",
        records: str = "",
        extra_parts: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        """A pivot table over ``cache``, which keeps ``records`` as its cache records when stated."""
        stored = {
            "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": relationships(
                ("rIdRecords", RECORDS_TYPE, "pivotCacheRecords1.xml")
            ),
            "xl/pivotCache/pivotCacheRecords1.xml": f'<pivotCacheRecords xmlns="{S}">{records}</pivotCacheRecords>',
        } if records else {}
        return self.package(
            rows,
            parts={
                "xl/pivotTables/pivotTable1.xml": (
                    f'<pivotTableDefinition xmlns="{S}" name="PivotTable1" cacheId="1" {attributes}>'
                    f"{body}</pivotTableDefinition>"
                ),
                "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships(
                    ("rIdCache", CACHE_TYPE, "../pivotCache/pivotCacheDefinition1.xml")
                ),
                "xl/pivotCache/pivotCacheDefinition1.xml": cache,
                **stored,
                **(extra_parts or {}),
            },
            sheet_relationships=(PIVOT_RELATIONSHIP,),
            workbook_relationships=(
                ("rIdCache", CACHE_TYPE, "pivotCache/pivotCacheDefinition1.xml"),
            ),
            source_rows=source_rows,
            styles=styles,
        )


class PivotOptionDefaultTests(PivotEffectCase):
    def test_an_omitted_option_is_at_its_schema_default(self) -> None:
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR + '<pivotTableStyleInfo name="PivotStyleLight16"/>')
        for option, default in (
            ("column_grand_totals", True),
            ("show_drill", True),
            ("show_headers", True),
            ("merge_items", False),
            ("show_row_stripes", False),
        ):
            with self.subTest(option=option):
                self.assertTrue(
                    self.check(
                        doc, "excel_pivot_boolean_option", sheet="汇总", option=option,
                        expected_enabled=default,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_pivot_boolean_option", sheet="汇总", option=option,
                        expected_enabled=not default,
                    )
                )

    def test_an_option_libreoffice_never_writes_answers_neither_setting_in_its_workbook(self) -> None:
        # The row lines left unlisted, the layout says nothing of the Grand Total row either.
        body = '<location ref="A3:B6"/>' + re.sub("<rowItems.*</rowItems>", "", FIELDS) + LABOUR
        saved_by_libreoffice = self.pivot(body, extra_parts=LIBREOFFICE_APP)
        for option in ("show_headers", "merge_items", "column_grand_totals"):
            for enabled in (True, False):
                with self.subTest(option=option, enabled=enabled):
                    self.assertFalse(
                        self.check(
                            saved_by_libreoffice, "excel_pivot_boolean_option", sheet="汇总", option=option,
                            expected_enabled=enabled,
                        )
                    )
        # A stated attribute, an option LibreOffice does write, and a grand total the layout drops still read.
        stated = self.pivot(body, attributes='showHeaders="0"', extra_parts=LIBREOFFICE_APP)
        laid_out = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR, extra_parts=LIBREOFFICE_APP)
        for doc, option, shown in (
            (stated, "show_headers", False),
            (saved_by_libreoffice, "show_drill", True),
            (laid_out, "column_grand_totals", True),
        ):
            for enabled in (True, False):
                with self.subTest(option=option, enabled=enabled):
                    self.assertIs(
                        self.check(
                            doc, "excel_pivot_boolean_option", sheet="汇总", option=option,
                            expected_enabled=enabled,
                        ),
                        enabled == shown,
                    )

    def test_an_option_the_rule_does_not_offer_answers_neither_setting(self) -> None:
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR, attributes='preserveFormatting="1"')
        for enabled in (True, False):
            self.assertFalse(
                self.check(
                    doc, "excel_pivot_boolean_option", sheet="汇总", option="preserve_formatting",
                    expected_enabled=enabled,
                )
            )

    def test_a_grand_total_along_an_axis_holding_no_field_answers_neither_setting(self) -> None:
        # FIELDS holds no column field, so no Grand Total column shows whatever rowGrandTotals says.
        for attributes in ("", 'rowGrandTotals="1"', 'rowGrandTotals="0"'):
            doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR, attributes=attributes)
            for enabled in (True, False):
                with self.subTest(attributes=attributes, enabled=enabled):
                    self.assertFalse(
                        self.check(
                            doc, "excel_pivot_boolean_option", sheet="汇总", option="row_grand_totals",
                            expected_enabled=enabled,
                        )
                    )

    def test_stripes_show_only_through_a_style_drawing_them(self) -> None:
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        for info in ('<pivotTableStyleInfo showRowStripes="1"/>', ""):
            doc = self.pivot(body + info)
            for expected in (True, False):
                with self.subTest(info=info, expected=expected):
                    self.assertFalse(
                        self.check(
                            doc, "excel_pivot_boolean_option", sheet="汇总", option="show_row_stripes",
                            expected_enabled=expected,
                        )
                    )
        styled = self.pivot(body + '<pivotTableStyleInfo name="PivotStyleMedium9" showRowStripes="1"/>')
        self.assertTrue(
            self.check(
                styled, "excel_pivot_boolean_option", sheet="汇总", option="show_row_stripes",
                expected_enabled=True,
            )
        )

    def test_a_stated_option_overrides_its_default(self) -> None:
        doc = self.pivot(
            '<location ref="A3:B5"/>' + FIELDS.replace('<i t="grand"><x/></i>', "") + LABOUR,
            attributes='colGrandTotals="0"',
        )
        self.assertTrue(
            self.check(
                doc, "excel_pivot_boolean_option", sheet="汇总", option="column_grand_totals",
                expected_enabled=False,
            )
        )

    def test_a_grand_total_dropped_from_the_layout_is_off(self) -> None:
        # LibreOffice switches a grand total off by leaving its line out, stating no attribute.
        no_grand_row = FIELDS.replace('<i t="grand"><x/></i>', "")
        for fields, expected in ((no_grand_row, False), (FIELDS, True)):
            doc = self.pivot('<location ref="A3:B6"/>' + fields + LABOUR)
            with self.subTest(expected=expected):
                for enabled in (True, False):
                    self.assertEqual(
                        self.check(
                            doc, "excel_pivot_boolean_option", sheet="汇总", option="column_grand_totals",
                            expected_enabled=enabled,
                        ),
                        enabled == expected,
                    )
        # A column axis holding a field shows the grand totals for rows as the column list's grand line:
        # the Grand Total column at the right.
        column_fields = (
            '<pivotFields count="3"><pivotField axis="axisRow" showAll="0">'
            '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
            '<pivotField axis="axisCol" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
            '<rowFields count="1"><field x="0"/></rowFields>'
            '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
            '<colFields count="1"><field x="1"/></colFields>'
        )
        for items, expected in (
            ('<colItems count="2"><i><x/></i><i><x v="1"/></i></colItems>', False),
            ('<colItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></colItems>', True),
        ):
            doc = self.pivot('<location ref="A3:D6"/>' + column_fields + items + LABOUR)
            with self.subTest(column_expected=expected):
                self.assertTrue(
                    self.check(
                        doc, "excel_pivot_boolean_option", sheet="汇总", option="row_grand_totals",
                        expected_enabled=expected,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "excel_pivot_boolean_option", sheet="汇总", option="row_grand_totals",
                        expected_enabled=not expected,
                    )
                )

    def test_an_attribute_the_layout_contradicts_answers_neither_setting(self) -> None:
        # Excel shows the laid-out grand total; LibreOffice lays the table out again without it.
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        doc = self.pivot(body, attributes='colGrandTotals="0"')
        for enabled in (True, False):
            self.assertFalse(
                self.check(
                    doc, "excel_pivot_boolean_option", sheet="汇总", option="column_grand_totals",
                    expected_enabled=enabled,
                )
            )
        # A cache refreshed on load has Excel lay the table out from the attribute as well.
        refreshed = self.pivot(
            body, attributes='colGrandTotals="0"', cache=CACHE.replace('recordCount="3"', 'recordCount="3" refreshOnLoad="1"')
        )
        self.assertTrue(
            self.check(
                refreshed, "excel_pivot_boolean_option", sheet="汇总", option="column_grand_totals",
                expected_enabled=False,
            )
        )

    def test_grand_totals_for_rows_are_the_grand_total_column(self) -> None:
        # Excel's "Show grand totals for rows" off: rowGrandTotals="0", the column list loses its
        # grand line (the Grand Total column) and the Grand Total row at the bottom stays.
        matrix = (
            '<location ref="A3:C6"/>'
            '<pivotFields count="3"><pivotField axis="axisRow" showAll="0">'
            '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
            '<pivotField axis="axisCol" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
            '<rowFields count="1"><field x="0"/></rowFields>'
            '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
            '<colFields count="1"><field x="1"/></colFields>'
            '<colItems count="2"><i><x/></i><i><x v="1"/></i></colItems>'
            + LABOUR
        )
        doc = self.pivot(matrix, attributes='rowGrandTotals="0"')
        for option, shown in (("row_grand_totals", False), ("column_grand_totals", True)):
            for enabled in (True, False):
                with self.subTest(option=option, enabled=enabled):
                    self.assertIs(
                        self.check(
                            doc, "excel_pivot_boolean_option", sheet="汇总", option=option,
                            expected_enabled=enabled,
                        ),
                        enabled == shown,
                    )


class PivotLayoutEffectTests(PivotEffectCase):
    def test_a_location_the_output_does_not_fill_is_not_where_the_pivot_is(self) -> None:
        doc = self.pivot('<location ref="A12:B18"/>' + FIELDS + LABOUR)
        self.assertFalse(
            self.check(doc, "excel_pivot_location", sheet="汇总", expected_range="A12:B18")
        )
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR)
        self.assertTrue(
            self.check(doc, "excel_pivot_location", sheet="汇总", expected_range="A3:B6")
        )

    def test_blank_lines_after_items_are_empty_rows_of_the_table(self) -> None:
        # Insert Blank Line After Each Item: Excel writes <i t="blank">, LibreOffice <i r="1"/>.
        rows = (
            '<row r="3">' + inline("A3", "Row Labels") + inline("B3", "Sum of Labour Hours") + "</row>"
            '<row r="4">' + inline("A4", "East") + number("B4", "6") + "</row>"
            '<row r="6">' + inline("A6", "West") + number("B6", "7") + "</row>"
            '<row r="8">' + inline("A8", "Grand Total") + number("B8", "13") + "</row>"
        )
        for blank in ('<i t="blank"><x/></i>', '<i r="1"/>'):
            items = (
                f'<rowItems count="5"><i><x/></i>{blank}<i><x v="1"/></i>{blank}<i t="grand"><x/></i></rowItems>'
            )
            fields = FIELDS.replace(
                '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>', items
            )
            doc = self.pivot('<location ref="A3:B8"/>' + fields + LABOUR, rows=rows)
            with self.subTest(blank=blank):
                self.assertTrue(self.check(doc, "excel_pivot_location", sheet="汇总", expected_range="A3:B8"))
        # Without blank lines in the layout an empty row is not part of the table.
        doc = self.pivot('<location ref="A3:B8"/>' + FIELDS + LABOUR, rows=rows)
        self.assertFalse(self.check(doc, "excel_pivot_location", sheet="汇总", expected_range="A3:B8"))


    def test_a_listed_field_its_entry_does_not_place_is_not_shown(self) -> None:
        doc = self.pivot(LOCATION + FIELDS.replace('axis="axisRow" ', "") + LABOUR)
        self.assertFalse(
            self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Region")
        )
        doc = self.pivot(LOCATION + FIELDS + LABOUR)
        self.assertTrue(
            self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Region")
        )


class PivotValueFieldIdentityTests(PivotEffectCase):
    def test_relabelled_captions_over_one_field_are_not_two_fields(self) -> None:
        relabelled = self.pivot(
            '<location ref="A3:B6"/>' + FIELDS
            + '<dataFields count="2"><dataField name="Concrete " fld="1"/>'
            '<dataField name="Labour Hours " fld="1"/></dataFields>'
        )
        self.assertFalse(
            self.check(
                relabelled, "excel_pivot_data_fields", sheet="汇总",
                expected_names=["Concrete", "Labour Hours"],
            )
        )
        honest = self.pivot(
            '<location ref="A3:C6"/>' + FIELDS
            + '<dataFields count="2"><dataField name="Sum of Concrete" fld="1"/>'
            '<dataField name="Sum of Labour Hours" fld="2"/></dataFields>',
            rows=output_rows("Sum of Concrete", "Sum of Labour Hours"),
        )
        for names in (["Concrete", "Labour Hours"], ["Sum of Concrete", "Sum of Labour Hours"]):
            with self.subTest(expected_names=names):
                self.assertTrue(
                    self.check(honest, "excel_pivot_data_fields", sheet="汇总", expected_names=names)
                )

    def test_a_value_field_in_the_data_container_is_what_its_caption_names(self) -> None:
        """A count, or a sum of another column, relabelled with the caption asked for does not answer it."""
        for value_field, expected_name, answer in (
            ('<dataField name="Sum of Labour Hours" fld="2"/>', "Sum of Labour Hours", True),
            ('<dataField name="Sum of Labour Hours" fld="2"/>', "Labour Hours", True),
            ('<dataField name="Sum of Labour Hours" fld="2" subtotal="count"/>', "Sum of Labour Hours", False),
            ('<dataField name="Count of Labour Hours" fld="2" subtotal="count"/>', "Count of Labour Hours", True),
            ('<dataField name="Sum of Labour Hours" fld="1"/>', "Sum of Labour Hours", False),
            ('<dataField name="Sum of Labour Hours" fld="1"/>', "Concrete", True),
            ('<dataField name="Hours worked" fld="2"/>', "Hours worked", True),
        ):
            caption = re.search(r'name="([^"]*)"', value_field).group(1)
            doc = self.pivot(
                '<location ref="A3:B6"/>' + FIELDS + f'<dataFields count="1">{value_field}</dataFields>',
                rows=output_rows(caption),
            )
            with self.subTest(value_field=value_field, expected_name=expected_name):
                self.assertIs(
                    self.check(doc, "excel_pivot_field", sheet="汇总", container="data", expected_name=expected_name),
                    answer,
                )

    def test_a_listed_value_field_counts_without_its_entry_marking_it(self) -> None:
        """openpyxl leaves pivotField@dataField off; LibreOffice shows the field and writes the mark when it saves."""
        unmarked = FIELDS.replace('<pivotField dataField="1" showAll="0"/>', '<pivotField showAll="0"/>')
        doc = self.pivot('<location ref="A3:B6"/>' + unmarked + LABOUR)
        self.assertTrue(
            self.check(doc, "excel_pivot_field", sheet="汇总", container="data", expected_name="Sum of Labour Hours")
        )
        self.assertTrue(
            self.check(doc, "excel_pivot_data_fields", sheet="汇总", expected_names=["Sum of Labour Hours"])
        )
        self.assertFalse(
            self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Labour Hours")
        )


class PivotValueFieldFunctionTests(ExcelPivotCase):
    """A default caption names the field's function, which lives in its subtotal."""

    def test_a_caption_naming_a_function_asks_for_that_function(self) -> None:
        # The cache's first field is 销售额; a value field summing it is captioned
        # "求和项:销售额" and one averaging it "平均值项:销售额", the caption Excel
        # builds from the subtotal. Relabelling a sum "平均值项:销售额" draws a sum,
        # not an average (the subtotal stays "sum"), so it does not answer a task
        # naming the field "平均值项:销售额".
        summing = self.workbook(data_field("平均值项:销售额", field=0))
        self.assertFalse(
            self.check(summing, "excel_pivot_data_fields", sheet="汇总", expected_names=["平均值项:销售额"])
        )
        english = self.workbook(data_field("Average of 销售额", field=0))
        self.assertFalse(
            self.check(english, "excel_pivot_data_fields", sheet="汇总", expected_names=["Average of 销售额"])
        )
        averaging = self.workbook(data_field("平均值项:销售额", field=0, subtotal="average"))
        self.assertTrue(
            self.check(averaging, "excel_pivot_data_fields", sheet="汇总", expected_names=["平均值项:销售额"])
        )

    def test_a_caption_naming_no_function_leaves_it_free(self) -> None:
        # Naming the field only by its source field asks nothing of its function,
        # so a sum of 销售额 answers it.
        summing = self.workbook(data_field("平均值项:销售额", field=0))
        self.assertTrue(
            self.check(summing, "excel_pivot_data_fields", sheet="汇总", expected_names=["销售额"])
        )

    def test_a_sum_caption_matches_the_default_subtotal(self) -> None:
        summing = self.workbook(data_field("求和项:销售额", field=0))
        self.assertTrue(
            self.check(summing, "excel_pivot_data_fields", sheet="汇总", expected_names=["求和项:销售额"])
        )
        english = self.workbook(data_field("Sum of 销售额", field=0))
        self.assertTrue(
            self.check(english, "excel_pivot_data_fields", sheet="汇总", expected_names=["Sum of 销售额"])
        )


class PivotSourceEffectTests(PivotEffectCase):
    def test_a_source_the_cache_was_not_filled_from_is_not_the_source(self) -> None:
        stale = self.pivot(
            '<location ref="A3:B6"/>' + FIELDS + LABOUR,
            cache=CACHE.replace('ref="A1:C4"', 'ref="A1:C9"'),
        )
        self.assertFalse(
            self.check(stale, "excel_pivot_source", sheet="汇总", expected_range="A1:C9")
        )
        fresh = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR)
        self.assertTrue(
            self.check(fresh, "excel_pivot_source", sheet="汇总", expected_range="A1:C4")
        )

    def test_a_cache_refreshed_on_open_reads_its_new_source(self) -> None:
        doc = self.pivot(
            '<location ref="A3:B6"/>' + FIELDS + LABOUR,
            cache=CACHE.replace('ref="A1:C4"', 'ref="A1:C9"').replace(
                'recordCount="3"', 'recordCount="3" refreshOnLoad="1"'
            ),
        )
        self.assertTrue(
            self.check(doc, "excel_pivot_source", sheet="汇总", expected_range="A1:C9")
        )

    def test_a_range_stated_with_its_sheet_names_the_sheet_too(self) -> None:
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR)
        for expected, answer in (("数据!A1:C4", True), ("'数据'!$A$1:$C$4", True), ("汇总!A1:C4", False)):
            with self.subTest(expected=expected):
                self.assertIs(self.check(doc, "excel_pivot_source", sheet="汇总", expected_range=expected), answer)
        for expected, answer in (("汇总!A3:B6", True), ("数据!A3:B6", False)):
            with self.subTest(expected=expected):
                self.assertIs(self.check(doc, "excel_pivot_location", sheet="汇总", expected_range=expected), answer)

    def test_a_source_named_by_a_defined_name_reads_its_range(self) -> None:
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        cache = CACHE.replace('<worksheetSource ref="A1:C4" sheet="数据"/>', '<worksheetSource name="Sales"/>')
        doc = self.package(
            OUTPUT_ROWS,
            parts={
                "xl/pivotTables/pivotTable1.xml": f'<pivotTableDefinition xmlns="{S}" name="P" cacheId="1">{body}</pivotTableDefinition>',
                "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships(
                    ("rIdCache", CACHE_TYPE, "../pivotCache/pivotCacheDefinition1.xml")
                ),
                "xl/pivotCache/pivotCacheDefinition1.xml": cache,
            },
            sheet_relationships=(PIVOT_RELATIONSHIP,),
            source_rows=SOURCE_ROWS,
            workbook_extra='<definedNames><definedName name="Sales">数据!$A$1:$C$4</definedName></definedNames>',
        )
        self.assertTrue(self.check(doc, "excel_pivot_source", sheet="汇总", expected_range="A1:C4"))
        self.assertFalse(self.check(doc, "excel_pivot_source", sheet="汇总", expected_range="A1:C5"))

    def test_a_table_source_reads_the_table_without_its_totals_row(self) -> None:
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        cache = CACHE.replace('<worksheetSource ref="A1:C4" sheet="数据"/>', '<worksheetSource name="Log"/>')
        totals = '<row r="5">' + inline("A5", "Total") + number("C5", "13") + "</row>"
        table = (
            f'<table xmlns="{S}" id="1" name="Log" displayName="Log" ref="A1:C5" totalsRowCount="1">'
            '<tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Concrete"/>'
            '<tableColumn id="3" name="Labour Hours" totalsRowFunction="sum"/></tableColumns></table>'
        )
        doc = self.package(
            SOURCE_ROWS + totals,
            parts={
                "xl/pivotTables/pivotTable1.xml": f'<pivotTableDefinition xmlns="{S}" name="P" cacheId="1">{body}</pivotTableDefinition>',
                "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships(
                    ("rIdCache", CACHE_TYPE, "../pivotCache/pivotCacheDefinition1.xml")
                ),
                "xl/pivotCache/pivotCacheDefinition1.xml": cache,
                "xl/tables/table1.xml": table,
            },
            sheet_relationships=(PIVOT_RELATIONSHIP, TABLE_RELATIONSHIP),
        )
        self.assertTrue(self.check(doc, "excel_pivot_source", sheet="汇总", expected_range="A1:C4"))
        self.assertFalse(self.check(doc, "excel_pivot_source", sheet="汇总", expected_range="A1:C5"))
        # A table is named by its displayName; an internal name nobody sees names nothing.
        renamed = self.package(
            SOURCE_ROWS + totals,
            parts={
                "xl/pivotTables/pivotTable1.xml": f'<pivotTableDefinition xmlns="{S}" name="P" cacheId="1">{body}</pivotTableDefinition>',
                "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships(
                    ("rIdCache", CACHE_TYPE, "../pivotCache/pivotCacheDefinition1.xml")
                ),
                "xl/pivotCache/pivotCacheDefinition1.xml": cache,
                "xl/tables/table1.xml": table.replace('displayName="Log"', 'displayName="Table1"'),
            },
            sheet_relationships=(PIVOT_RELATIONSHIP, TABLE_RELATIONSHIP),
        )
        self.assertFalse(self.check(renamed, "excel_pivot_source", sheet="汇总", expected_range="A1:C4"))


class PivotLocationSizeTests(PivotEffectCase):
    """A location is the size the pivot's own definition lays out."""

    def test_a_range_larger_than_the_layout_is_not_the_location(self) -> None:
        rows = OUTPUT_ROWS + '<row r="7">' + inline("A7", "Notes") + inline("B7", "x") + "</row>"
        doc = self.pivot('<location ref="A3:B7"/>' + FIELDS + LABOUR, rows=rows)
        self.assertFalse(
            self.check(doc, "excel_pivot_location", sheet="汇总", expected_range="A3:B7")
        )

    def test_a_column_field_adds_a_header_row(self) -> None:
        fields = (
            '<pivotFields count="3"><pivotField axis="axisRow" showAll="0"/>'
            '<pivotField axis="axisCol" showAll="0"/><pivotField dataField="1" showAll="0"/>'
            "</pivotFields>"
            '<rowFields count="1"><field x="0"/></rowFields>'
            '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
            '<colFields count="1"><field x="1"/></colFields>'
            '<colItems count="2"><i><x/></i><i t="grand"><x/></i></colItems>'
        )
        filled = "".join(
            f'<row r="{row}">' + "".join(inline(f"{column}{row}", "v") for column in "ABC") + "</row>"
            for row in range(3, 9)
        )
        for ref, answer in (("A3:C7", True), ("A3:C8", False), ("A3:C6", False)):
            with self.subTest(ref=ref):
                doc = self.pivot(f'<location ref="{ref}"/>' + fields + LABOUR, rows=filled)
                self.assertEqual(
                    self.check(doc, "excel_pivot_location", sheet="汇总", expected_range=ref),
                    answer,
                )

    def test_values_as_the_only_column_level_take_one_or_two_header_rows(self) -> None:
        """Excel writes one header row above two value fields, LibreOffice two."""
        fields = (
            FIELDS.replace("<colItems count=\"1\"><i/></colItems>", "")
            + '<colFields count="1"><field x="-2"/></colFields>'
            '<colItems count="2"><i><x/></i><i i="1"><x v="1"/></i></colItems>'
        )
        two_values = (
            '<dataFields count="2"><dataField name="Sum of Concrete" fld="1"/>'
            '<dataField name="Sum of Labour Hours" fld="2"/></dataFields>'
        )
        filled = "".join(
            f'<row r="{row}">' + "".join(inline(f"{column}{row}", "v") for column in "ABC") + "</row>"
            for row in range(3, 9)
        )
        for ref, answer in (("A3:C6", True), ("A3:C7", True), ("A3:C8", False)):
            with self.subTest(ref=ref):
                doc = self.pivot(f'<location ref="{ref}"/>' + fields + two_values, rows=filled)
                self.assertEqual(
                    self.check(doc, "excel_pivot_location", sheet="汇总", expected_range=ref),
                    answer,
                )

    def test_row_fields_in_tabular_form_take_a_column_each(self) -> None:
        cache = CACHE.replace(
            '<cacheField name="Concrete">',
            '<cacheField name="Site"><sharedItems count="1"><s v="North"/></sharedItems></cacheField>'
            '<cacheField name="Concrete">',
        ).replace('<cacheFields count="3">', '<cacheFields count="4">')
        filled = "".join(
            f'<row r="{row}">' + "".join(inline(f"{column}{row}", "v") for column in "ABC") + "</row>"
            for row in range(3, 7)
        )
        for form, ref in (('compact="0" outline="0" ', "A3:C6"), ("", "A3:B6")):
            fields = (
                f'<pivotFields count="4"><pivotField axis="axisRow" {form}showAll="0"/>'
                '<pivotField axis="axisRow" showAll="0"/><pivotField showAll="0"/>'
                '<pivotField dataField="1" showAll="0"/></pivotFields>'
                '<rowFields count="2"><field x="0"/><field x="1"/></rowFields>'
                '<rowItems count="3"><i><x/><x/></i><i><x v="1"/><x/></i><i t="grand"><x/></i></rowItems>'
                '<colItems count="1"><i/></colItems>'
            )
            with self.subTest(form=form):
                doc = self.pivot(
                    f'<location ref="{ref}"/>' + fields
                    + '<dataFields count="1"><dataField name="Sum of Labour Hours" fld="3"/></dataFields>',
                    rows=filled,
                    cache=cache,
                )
                self.assertTrue(
                    self.check(doc, "excel_pivot_location", sheet="汇总", expected_range=ref)
                )


class PivotOffGridTests(PivotEffectCase):
    def test_a_pivot_located_off_the_grid_shows_nothing(self) -> None:
        for ref in ("XFD1:XFE2", "A1048576:B1048577", "not a range"):
            with self.subTest(ref=ref):
                doc = self.pivot(f'<location ref="{ref}"/>' + FIELDS + LABOUR)
                self.assertFalse(self.check(doc, "excel_pivot_present", sheet="汇总"))
                self.assertFalse(
                    self.check(
                        doc, "excel_pivot_data_fields", sheet="汇总",
                        expected_names=["Labour Hours"],
                    )
                )
        doc = self.pivot('<location ref="XFC1:XFD2"/>' + FIELDS + LABOUR)
        self.assertTrue(self.check(doc, "excel_pivot_present", sheet="汇总"))


class PivotResultShownTests(PivotEffectCase):
    """Excel shows the output a pivot's last refresh stored, LibreOffice the pivot it rebuilds on open."""

    def shown(
        self, doc: OpenXmlPackage, rebuilt: OpenXmlPackage | None, expected: str, comparison: str = "equals"
    ) -> bool:
        from officerl_rules.engine import evaluate_rule

        rule = RuleDefinition(
            "excel_pivot_result_text",
            {"sheet": "汇总", "expected_text": expected, "text_comparison": comparison},
            id="t", error_message="t",
        )
        return evaluate_rule("Excel", doc, rule, SeedContext(None), rebuilt).passed

    def test_the_stored_output_and_the_rebuilt_one_have_to_agree(self) -> None:
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        stored = self.pivot(body)
        # Excel writes a number with 17 significant digits, LibreOffice with 15: one value.
        printed = self.pivot(body, rows=OUTPUT_ROWS.replace(number("B6", "13"), number("B6", "13.000000000000002")))
        for doc, rebuilt in ((stored, stored), (printed, stored)):
            self.assertTrue(self.shown(doc, rebuilt, "13"))
            self.assertFalse(self.shown(doc, rebuilt, "13", "not_equals"))
        # The definition edited, the stored output left as it was: Excel shows 13, LibreOffice 20.
        moved = self.pivot(body, rows=OUTPUT_ROWS.replace(number("B6", "13"), number("B6", "20")))
        for expected, comparison in (("13", "equals"), ("20", "equals"), ("13", "not_equals"), ("20", "not_equals")):
            with self.subTest(expected=expected, comparison=comparison):
                self.assertFalse(self.shown(stored, moved, expected, comparison))
        # A cache refreshed on load is laid out anew by Excel too.
        refreshing = self.pivot(body, cache=REFRESHED_CACHE)
        self.assertTrue(self.shown(refreshing, moved, "20"))
        self.assertFalse(self.shown(refreshing, moved, "13"))
        # Without a recalculated copy the stored output is read alone.
        self.assertTrue(self.shown(stored, None, "13"))


class SeedContext:
    """What the scorer is given about the task: here only the file the submission started from."""

    result_path = None

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> None:
        return None


TABLE_ROWS = (
    '<row r="4">' + inline("A4", "Item") + inline("B4", "Qty") + "</row>"
    '<row r="5">' + inline("A5", "Bolt") + number("B5", "12") + "</row>"
    '<row r="6">' + inline("A6", "Nut") + number("B6", "30") + "</row>"
)


def table_part(style: str = "TableStyleMedium2", **flags: str) -> str:
    stated = "".join(f' {name}="{value}"' for name, value in flags.items())
    info = f'<tableStyleInfo name="{style}"{stated}/>' if style else f"<tableStyleInfo{stated}/>"
    return (
        f'<table xmlns="{S}" id="1" name="Stock" displayName="Stock" ref="A4:B6">'
        '<autoFilter ref="A4:B6"/><tableColumns count="2"><tableColumn id="1" name="Item"/>'
        f'<tableColumn id="2" name="Qty"/></tableColumns>{info}</table>'
    )


class TableConvertedToRangeTests(ExcelPackageCase):
    """``excel_table_present`` negated: the table is gone and its cells are left as they were."""

    def seed(self) -> OpenXmlPackage:
        return self.package(
            TABLE_ROWS, parts={"xl/tables/table1.xml": table_part()}, sheet_relationships=(TABLE_RELATIONSHIP,)
        )

    def converted(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, sheet: str = "汇总") -> bool:
        spec = next(spec for spec in table_pivot.RULE_SPECS if spec.name == "excel_table_present")
        rule = RuleDefinition(
            "excel_table_present", {"sheet": sheet, "expected_present": False}, id="t", error_message="t"
        )
        return spec.evaluate(doc, rule, SeedContext(seed))

    def test_a_table_converted_to_a_range_keeps_its_cells(self) -> None:
        seed = self.seed()
        self.assertTrue(self.converted(self.package(TABLE_ROWS), seed))
        self.assertFalse(self.check(self.package(TABLE_ROWS), "excel_table_present", sheet="汇总"))

    def test_a_table_left_in_place_is_not_converted(self) -> None:
        self.assertFalse(self.converted(self.seed(), self.seed()))
        self.assertTrue(self.check(self.seed(), "excel_table_present", sheet="汇总"))

    def test_a_table_deleted_with_its_data_is_not_converted(self) -> None:
        self.assertFalse(self.converted(self.package(""), self.seed()))
        edited = TABLE_ROWS.replace(number("B6", "30"), number("B6", "31"))
        self.assertFalse(self.converted(self.package(edited), self.seed()))

    def test_a_number_reprinted_or_a_formula_column_recalculated_is_kept(self) -> None:
        # The seed as LibreOffice wrote it: a date-time serial in fifteen digits and a
        # formula column with its cached result.
        rows = (
            '<row r="4">' + inline("A4", "Item") + inline("B4", "Qty") + "</row>"
            '<row r="5">' + number("A5", "45123.5416666667") + '<c r="B5"><f>A5*3</f><v>0.3</v></c></row>'
            '<row r="6">' + inline("A6", "Nut") + number("B6", "30") + "</row>"
        )
        seed = self.package(rows, parts={"xl/tables/table1.xml": table_part()}, sheet_relationships=(TABLE_RELATIONSHIP,))
        # openpyxl reprints the serial in seventeen digits and blanks the cached result.
        openpyxl_form = rows.replace("45123.5416666667", "45123.541666666664").replace("<v>0.3</v>", "<v></v>")
        self.assertTrue(self.converted(self.package(openpyxl_form), seed))
        # The recalculated copy recomputes the column onto a neighbouring double.
        recalculated = rows.replace("<v>0.3</v>", "<v>0.30000000000000004</v>")
        self.assertTrue(self.converted(self.package(recalculated), seed))
        # A value changed beyond the last digits is not the value the table held.
        self.assertFalse(self.converted(self.package(rows.replace("<v>0.3</v>", "<v>0.31</v>").replace("<f>A5*3</f>", "")), seed))
        self.assertFalse(self.converted(self.package(rows.replace("45123.5416666667", "45123.6")), seed))
        spec = next(spec for spec in table_pivot.RULE_SPECS if spec.name == "excel_table_present")
        self.assertTrue(spec.recalculated)

    def test_nothing_to_convert_or_no_seed_answers_nothing(self) -> None:
        plain = self.package(TABLE_ROWS)
        self.assertFalse(self.converted(plain, plain))
        self.assertFalse(self.converted(plain, None))
        self.assertFalse(self.converted(plain, self.seed(), sheet="缺失"))


class TableRangeTests(ExcelPackageCase):
    def book(self, table: str) -> OpenXmlPackage:
        return self.package(TABLE_ROWS, parts={"xl/tables/table1.xml": table}, sheet_relationships=(TABLE_RELATIONSHIP,))

    def test_a_table_range_stated_with_its_sheet_names_the_sheet_too(self) -> None:
        doc = self.book(table_part())
        for expected, answer in (("A4:B6", True), ("汇总!$A$4:$B$6", True), ("数据!A4:B6", False), ("A4:B7", False)):
            with self.subTest(expected=expected):
                self.assertIs(self.check(doc, "excel_table_range", sheet="汇总", expected_range=expected), answer)

    def test_a_table_goes_by_its_display_name(self) -> None:
        # Renaming only the internal name leaves the Table Name box and structured references on the old one.
        doc = self.book(table_part().replace('name="Stock" displayName="Stock"', 'name="Inventory" displayName="Stock"'))
        for name, answer in (("Stock", True), ("stock", True), ("Inventory", False)):
            with self.subTest(name=name):
                self.assertIs(self.check(doc, "excel_table_name", sheet="汇总", expected_name=name), answer)
                self.assertIs(
                    self.check(doc, "excel_table_range", sheet="汇总", expected_range="A4:B6", table_name=name), answer
                )


class TableNegationScopeTests(ExcelPackageCase):
    """An option switched off is asked of every table on the sheet, not of any one."""

    def two_tables(self, sales: str, other: str) -> OpenXmlPackage:
        rows = (
            '<row r="1">' + inline("A1", "Item") + inline("B1", "Amount") + inline("E1", "X") + inline("F1", "Y") + "</row>"
            '<row r="2">' + inline("A2", "a") + number("B2", "1") + number("E2", "1") + number("F2", "2") + "</row>"
            '<row r="3">' + inline("A3", "b") + number("B3", "2") + "</row>"
            '<row r="4">' + inline("A4", "Total") + '<c r="B4"><f>SUBTOTAL(109,Sales[Amount])</f><v>3</v></c></row>'
        )
        return self.package(
            rows,
            parts={"xl/tables/table1.xml": sales, "xl/tables/table2.xml": other},
            sheet_relationships=(
                TABLE_RELATIONSHIP,
                ("rIdTable2", f"{R}/table", "../tables/table2.xml"),
            ),
        )

    @staticmethod
    def table(name: str, ref: str, columns: tuple[str, str], *, totals: str = "", **flags: str) -> str:
        stated = "".join(f' {flag}="{value}"' for flag, value in flags.items())
        listed = "".join(
            f'<tableColumn id="{index}" name="{column}"/>' for index, column in enumerate(columns, start=1)
        )
        return (
            f'<table xmlns="{S}" id="1" name="{name}" displayName="{name}" ref="{ref}"{totals}>'
            f'<tableColumns count="2">{listed}</tableColumns>'
            f'<tableStyleInfo name="TableStyleMedium9"{stated}/></table>'
        )

    def test_a_totals_row_left_on_another_table_is_still_shown(self) -> None:
        sales = self.table("Sales", "A1:B4", ("Item", "Amount"), totals=' totalsRowCount="1"')
        other = self.table("Other", "E1:F2", ("X", "Y"))
        doc = self.two_tables(sales, other)
        self.assertTrue(self.check(doc, "excel_table_total_row", sheet="汇总", column_name="Amount", expected_function="sum"))
        self.assertFalse(self.check(doc, "excel_table_total_row", sheet="汇总", expected_present=False))
        self.assertFalse(self.check(doc, "excel_table_total_row", sheet="汇总", column_name="Amount", expected_present=False))
        # Naming a column asks about the tables carrying it.
        self.assertTrue(self.check(doc, "excel_table_total_row", sheet="汇总", column_name="Y", expected_present=False))
        self.assertFalse(self.check(doc, "excel_table_total_row", sheet="汇总", column_name="Z", expected_present=False))
        neither = self.two_tables(self.table("Sales", "A1:B3", ("Item", "Amount")), other)
        self.assertTrue(self.check(neither, "excel_table_total_row", sheet="汇总", expected_present=False))


LAYOUT_CACHE = (
    f'<pivotCacheDefinition xmlns="{S}" recordCount="4">'
    '<cacheSource type="worksheet"><worksheetSource ref="A1:D5" sheet="数据"/></cacheSource>'
    '<cacheFields count="5">'
    '<cacheField name="Region"><sharedItems count="3"><s v="East"/><s v="West"/><m/></sharedItems></cacheField>'
    '<cacheField name="Product"><sharedItems count="2"><s v="Bolt"/><s v="Nut"/></sharedItems></cacheField>'
    '<cacheField name="Amount"><sharedItems containsNumber="1"/></cacheField>'
    '<cacheField name="Year"><sharedItems containsNumber="1" count="2"><n v="2023"/><n v="2024"/>'
    "</sharedItems></cacheField>"
    '<cacheField name="Margin" formula="Amount*0.1" databaseField="0"/>'
    "</cacheFields></pivotCacheDefinition>"
)


def pivot_field(axis: str = "", items: str = "", **attributes: str) -> str:
    placed = f' axis="{axis}"' if axis else ""
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    listed = f"<items>{items}</items>" if items else ""
    return f"<pivotField{placed} showAll=\"0\"{stated}>{listed}</pivotField>"


def items(*entries: str, default: bool = True) -> str:
    return "".join(entries) + ('<item t="default"/>' if default else "")


class PivotLayoutCase(PivotEffectCase):
    def layout(
        self,
        region: str = "",
        product: str = "",
        *,
        rows: tuple[int, ...] = (0, 1),
        year: str = "",
        pages: str = "",
        data: str = '<dataFields count="1"><dataField name="Sum of Amount" fld="2"/></dataFields>',
        table_extension: str = "",
        margin: str = "",
    ) -> OpenXmlPackage:
        fields = (
            (region or pivot_field("axisRow", items('<item x="0"/>', '<item x="1"/>', '<item x="2"/>')))
            + (product or pivot_field("axisRow", items('<item x="0"/>', '<item x="1"/>')))
            + pivot_field(dataField="1")
            + (year or pivot_field())
            + (margin or pivot_field(dataField="1"))
        )
        row_fields = "".join(f'<field x="{index}"/>' for index in rows)
        body = (
            '<location ref="A3:C10" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
            f'<pivotFields count="5">{fields}</pivotFields>'
            f'<rowFields count="{len(rows)}">{row_fields}</rowFields>'
            f"{pages}{data}{table_extension}"
        )
        return self.pivot(body, rows="", cache=LAYOUT_CACHE)

    def target(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in table_pivot.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, {"sheet": "汇总", **params}, id="t", error_message="t")
        return spec.target(doc, rule)


class PivotFieldItemsTests(PivotLayoutCase):
    def region(self, *hidden: int) -> str:
        flag = ' h="1"'
        entries = [f'<item x="{index}"{flag if index in hidden else ""}/>' for index in range(3)]
        return pivot_field("axisRow", items(*entries))

    def visible(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "excel_pivot_field_items", sheet="汇总", field="Region", **params)

    def test_the_items_left_ticked_are_the_visible_ones(self) -> None:
        doc = self.layout(self.region(2))
        self.assertTrue(self.visible(doc, expected_visible=["East", "West"]))
        self.assertTrue(self.visible(doc, expected_visible="West|East"))
        self.assertFalse(self.visible(doc, expected_visible=["East"]))
        self.assertTrue(self.visible(doc, expected_hidden=["(blank)"]))
        self.assertFalse(self.visible(doc, expected_hidden=["West"]))
        self.assertTrue(self.visible(doc, expected_visible=["East", "West"], expected_hidden=["(blank)"]))

    def test_the_hidden_items_are_exactly_the_named_ones(self) -> None:
        doc = self.layout(self.region(1, 2))
        self.assertFalse(self.visible(doc, expected_hidden=["West"]))
        self.assertFalse(self.visible(doc, expected_hidden=["(blank)"]))
        self.assertTrue(self.visible(doc, expected_hidden=["West", "(blank)"]))
        self.assertTrue(self.visible(doc, expected_hidden="(blank)|West"))
        self.assertFalse(self.visible(self.layout(self.region()), expected_hidden=["West"]))

    def test_an_item_caption_is_the_label_the_table_shows(self) -> None:
        region = pivot_field("axisRow", items('<item x="0" n="Eastern"/>', '<item x="1" h="1"/>', '<item x="2"/>'))
        doc = self.layout(region)
        self.assertTrue(self.visible(doc, expected_visible=["Eastern", "(blank)"]))
        self.assertTrue(self.visible(doc, expected_hidden=["West"]))

    def test_a_number_item_is_named_as_a_number(self) -> None:
        year = pivot_field("axisRow", items('<item x="0" h="1"/>', '<item x="1"/>'))
        doc = self.layout(year=year, rows=(0, 3))
        self.assertTrue(
            self.check(doc, "excel_pivot_field_items", sheet="汇总", field="Year", expected_visible=["2024.0"])
        )

    def test_a_field_on_no_axis_lists_nothing(self) -> None:
        doc = self.layout()
        self.assertFalse(self.target(doc, "excel_pivot_field_items", field="Amount"))
        self.assertFalse(
            self.check(doc, "excel_pivot_field_items", sheet="汇总", field="Amount", expected_hidden=["x"])
        )
        self.assertFalse(self.visible(doc))

    def test_items_the_stored_layout_contradicts_show_no_selection(self) -> None:
        # Hiding West in its entry alone: Excel shows the laid-out West, LibreOffice drops it.
        hidden = FIELDS.replace('<item x="1"/>', '<item x="1" h="1"/>')
        for fields, cache, answer in (
            (hidden, CACHE, False),
            (hidden.replace(*EAST_ONLY_LAYOUT), CACHE, True),
            (hidden, REFRESHED_CACHE, True),
        ):
            doc = self.pivot('<location ref="A3:B6"/>' + fields + LABOUR, cache=cache)
            with self.subTest(fields=fields, cache=cache):
                self.assertIs(self.visible(doc, expected_hidden=["West"]), answer)
                self.assertFalse(self.visible(doc, expected_visible=["East", "West"]))
        # Unhiding West in its entry alone: the layout still leaves out West, which the
        # records show holding data.
        unhidden = '<location ref="A3:B6"/>' + FIELDS.replace(*EAST_ONLY_LAYOUT) + LABOUR
        self.assertFalse(self.visible(self.pivot(unhidden, records=RECORDS), expected_visible=["East", "West"]))
        laid_out = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        self.assertTrue(self.visible(self.pivot(laid_out, records=RECORDS), expected_visible=["East", "West"]))
        # Without records the layout cannot tell an item with no data from one left out.
        self.assertTrue(self.visible(self.pivot(unhidden), expected_visible=["East", "West"]))


class PivotCaptionFunctionTests(ExcelPivotCase):
    """Every default caption Excel or LibreOffice writes names the value field's function."""

    def answers(self, caption: str, subtotal: str) -> bool:
        doc = self.workbook(data_field(caption, field=0, subtotal=subtotal))
        return self.check(doc, "excel_pivot_data_fields", sheet="汇总", expected_names=[caption])

    def test_a_libreoffice_caption_names_the_function(self) -> None:
        for caption, subtotal, answer in (
            ("Sum - 销售额", "", True),
            ("Sum - 销售额", "average", False),
            ("Average - 销售额", "average", True),
            ("Count - 销售额", "count", True),
            ("Count - 销售额", "countNums", True),
            ("Max - 销售额", "min", False),
            ("StDev - 销售额", "stdDev", True),
            ("StDev - 销售额", "stdDevp", True),
            ("StDev - 销售额", "var", False),
            ("Var - 销售额", "varp", True),
            ("求和 - 销售额", "", True),
            ("求和 - 销售额", "average", False),
            ("平均值 - 销售额", "average", True),
            # A median saves with no subtotal, which reads back as a sum.
            ("Median - 销售额", "", False),
        ):
            with self.subTest(caption=caption, subtotal=subtotal):
                self.assertIs(self.answers(caption, subtotal), answer)

    def test_excel_names_each_deviation_and_variance_apart(self) -> None:
        for caption, subtotal, answer in (
            ("StdDev of 销售额", "stdDev", True),
            ("StdDev of 销售额", "stdDevp", False),
            ("StdDevp of 销售额", "stdDevp", True),
            ("Var of 销售额", "varp", False),
            ("Varp of 销售额", "varp", True),
            ("方差项:销售额", "var", True),
            ("方差项:销售额", "", False),
            ("总体方差项:销售额", "varp", True),
        ):
            with self.subTest(caption=caption, subtotal=subtotal):
                self.assertIs(self.answers(caption, subtotal), answer)

    def test_a_label_of_the_students_own_names_no_function(self) -> None:
        for caption in ("Q1 - 销售额", "Share of 销售额"):
            with self.subTest(caption=caption):
                self.assertIs(self.answers(caption, "average"), True)


class PivotWholeColumnSourceTests(PivotEffectCase):
    """A source of whole columns reads its records down to the last row holding a value."""

    WHOLE_COLUMNS = CACHE.replace('ref="A1:C4"', 'ref="A:C"')

    def source(self, expected: str, *, cache: str = WHOLE_COLUMNS, source_rows: str = SOURCE_ROWS) -> bool:
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR, cache=cache, source_rows=source_rows)
        return self.check(doc, "excel_pivot_source", sheet="汇总", expected_range=expected)

    def test_whole_columns_are_one_source_however_they_are_spelled(self) -> None:
        for expected, answer in (
            ("数据!A:C", True),
            ("A:C", True),
            ("'数据'!$A:$C", True),
            ("数据!A1:C1048576", True),
            ("数据!A1:C4", False),
            ("数据!A:D", False),
            ("汇总!A:C", False),
        ):
            with self.subTest(expected=expected):
                self.assertIs(self.source(expected), answer)
        self.assertTrue(self.source("数据!A:C", cache=CACHE.replace('ref="A1:C4"', 'ref="A1:C1048576"')))

    def test_the_records_end_at_the_last_row_holding_a_value(self) -> None:
        # A row added after the last refresh is not in the cache, so the cache is stale.
        added = SOURCE_ROWS + '<row r="5">' + inline("A5", "West") + number("B5", "1") + number("C5", "2") + "</row>"
        self.assertFalse(self.source("数据!A:C", source_rows=added))
        # A formatted cell holding nothing is no record, and neither is a value beyond the columns.
        styled = SOURCE_ROWS + '<row r="9"><c r="A9" s="0"/>' + number("E9", "5") + "</row>"
        self.assertTrue(self.source("数据!A:C", source_rows=styled))


if __name__ == "__main__":
    unittest.main()


class PivotStoredOutputTests(PivotEffectCase):
    """Excel shows the cells the last refresh stored; a definition edited without one shows in LibreOffice alone."""

    AVERAGE = (
        '<dataFields count="1"><dataField name="Average of Labour Hours" fld="2" subtotal="average"/></dataFields>'
    )

    def test_a_value_field_edited_without_a_refresh_answers_neither(self) -> None:
        for rows, cache, answer in (
            (OUTPUT_ROWS, CACHE, False),
            (OUTPUT_ROWS, REFRESHED_CACHE, True),
            (output_rows("Average of Labour Hours"), CACHE, True),
            ("", CACHE, False),
        ):
            doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + self.AVERAGE, rows=rows, cache=cache)
            with self.subTest(rows=rows[:60], refreshed=cache is REFRESHED_CACHE):
                self.assertIs(
                    self.check(
                        doc, "excel_pivot_data_fields", sheet="汇总", expected_names=["Average of Labour Hours"]
                    ),
                    answer,
                )
                self.assertIs(
                    self.check(
                        doc, "excel_pivot_field", sheet="汇总", container="data",
                        expected_name="Average of Labour Hours",
                    ),
                    answer,
                )

    def test_value_fields_reordered_without_a_refresh_answer_neither(self) -> None:
        reordered = (
            '<location ref="A3:C6"/>' + FIELDS + '<dataFields count="2"><dataField name="Sum of Labour Hours" fld="2"/>'
            '<dataField name="Sum of Concrete" fld="1"/></dataFields>'
        )
        expected = ["Sum of Labour Hours", "Sum of Concrete"]
        stale = self.pivot(reordered, rows=output_rows("Sum of Concrete", "Sum of Labour Hours"))
        self.assertFalse(self.check(stale, "excel_pivot_data_fields", sheet="汇总", expected_names=expected))
        refreshed = self.pivot(reordered, rows=output_rows(*expected))
        self.assertTrue(self.check(refreshed, "excel_pivot_data_fields", sheet="汇总", expected_names=expected))

    def test_a_row_field_placed_without_a_refresh_answers_neither(self) -> None:
        other_rows = OUTPUT_ROWS.replace(">East<", ">North<").replace(">West<", ">South<")
        unlisted = re.sub(r"<items.*?</items>", "", FIELDS, count=1)
        for fields, rows, cache, answer in (
            (FIELDS, OUTPUT_ROWS, CACHE, True),
            (FIELDS, other_rows, CACHE, False),
            (FIELDS, other_rows, REFRESHED_CACHE, True),
            # A field openpyxl places lists no items; its cache's shared items are what a refresh lays out.
            (unlisted, OUTPUT_ROWS, CACHE, True),
            (unlisted, other_rows, CACHE, False),
        ):
            doc = self.pivot(LOCATION + fields + LABOUR, rows=rows, cache=cache)
            with self.subTest(listed=fields is FIELDS, stale=rows is other_rows, refreshed=cache is REFRESHED_CACHE):
                self.assertIs(
                    self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Region"), answer
                )

    def test_a_page_field_shows_in_the_filter_area_above_the_table(self) -> None:
        paged = (
            '<location ref="A3:B4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"'
            ' rowPageCount="1" colPageCount="1"/>'
            '<pivotFields count="3"><pivotField axis="axisPage" showAll="0">'
            '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
            '<pivotField dataField="1" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
            '<pageFields count="1"><pageField fld="0" hier="-1"/></pageFields>' + LABOUR
        )
        table = (
            '<row r="3">' + inline("A3", "Sum of Labour Hours") + '</row><row r="4">' + number("A4", "13") + "</row>"
        )
        filter_area = '<row r="1">' + inline("A1", "Region") + inline("B1", "(All)") + "</row>"
        shown = self.pivot(paged, rows=filter_area + table)
        self.assertTrue(self.check(shown, "excel_pivot_field", sheet="汇总", container="page", expected_name="Region"))
        stale = self.pivot(paged, rows=table)
        self.assertFalse(self.check(stale, "excel_pivot_field", sheet="汇总", container="page", expected_name="Region"))


CROSS_CACHE = (
    f'<pivotCacheDefinition xmlns="{S}" recordCount="4">'
    '<cacheSource type="worksheet"><worksheetSource ref="A1:D5" sheet="数据"/></cacheSource>'
    '<cacheFields count="4">'
    '<cacheField name="Region"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField>'
    '<cacheField name="Product"><sharedItems count="2"><s v="Bolt"/><s v="Nut"/></sharedItems></cacheField>'
    '<cacheField name="Amount"><sharedItems containsNumber="1"/></cacheField>'
    '<cacheField name="Year"><sharedItems containsNumber="1" count="2"><n v="2023"/><n v="2024"/>'
    "</sharedItems></cacheField>"
    "</cacheFields></pivotCacheDefinition>"
)
TWO_ITEMS = items('<item x="0"/>', '<item x="1"/>')


def cross_output(top: int, row_labels: tuple[str, ...], column_labels: tuple[str, ...]) -> str:
    """The cells Excel's compact layout writes for one row and one column field, from row ``top``."""
    columns = "BCDEF"
    header = '<row r="{0}">'.format(top) + inline(f"A{top}", "Sum of Amount") + inline(f"B{top}", "Column Labels") + "</row>"
    labels = (
        f'<row r="{top + 1}">' + inline(f"A{top + 1}", "Row Labels")
        + "".join(inline(f"{columns[place]}{top + 1}", label) for place, label in enumerate((*column_labels, "Grand Total")))
        + "</row>"
    )
    body = "".join(
        f'<row r="{top + 2 + line}">' + inline(f"A{top + 2 + line}", label)
        + "".join(number(f"{columns[place]}{top + 2 + line}", "1") for place in range(len(column_labels) + 1))
        + "</row>"
        for line, label in enumerate((*row_labels, "Grand Total"))
    )
    return header + labels + body


class PivotAxisPlacementTests(PivotEffectCase):
    """A row or column field has to show its labels on the axis the definition puts it on, in the stored output."""

    def cross(self, rows: str, *, swapped: bool = False, location: str = "", cache: str = CROSS_CACHE) -> OpenXmlPackage:
        """Region on the rows and Product on the columns, or the other way round when ``swapped``."""
        region, product = ("axisCol", "axisRow") if swapped else ("axisRow", "axisCol")
        body = (
            (location or '<location ref="A3:D7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>')
            + '<pivotFields count="4">'
            + pivot_field(region, TWO_ITEMS) + pivot_field(product, TWO_ITEMS)
            + pivot_field(dataField="1") + pivot_field()
            + "</pivotFields>"
            + f'<rowFields count="1"><field x="{1 if swapped else 0}"/></rowFields>'
            + f'<colFields count="1"><field x="{0 if swapped else 1}"/></colFields>'
            + '<dataFields count="1"><dataField name="Sum of Amount" fld="2"/></dataFields>'
        )
        return self.pivot(body, rows=rows, cache=cache)

    def placed(self, doc: OpenXmlPackage, container: str, name: str) -> bool:
        return self.check(doc, "excel_pivot_field", sheet="汇总", container=container, expected_name=name)

    def test_fields_swapped_between_the_axes_without_a_refresh_answer_neither(self) -> None:
        """openpyxl moves the fields in the definition; the stored cells, which Excel shows, keep the old axes."""
        laid_out = cross_output(3, ("East", "West"), ("Bolt", "Nut"))
        self.assertTrue(self.placed(self.cross(laid_out), "row", "Region"))
        self.assertTrue(self.placed(self.cross(laid_out), "column", "Product"))
        stale = self.cross(laid_out, swapped=True)
        self.assertFalse(self.placed(stale, "row", "Product"))
        self.assertFalse(self.placed(stale, "column", "Region"))
        refreshed = self.cross(cross_output(3, ("Bolt", "Nut"), ("East", "West")), swapped=True)
        self.assertTrue(self.placed(refreshed, "row", "Product"))
        self.assertTrue(self.placed(refreshed, "column", "Region"))
        on_load = self.cross(laid_out, swapped=True, cache=CROSS_CACHE.replace('recordCount="4"', 'recordCount="4" refreshOnLoad="1"'))
        self.assertTrue(self.placed(on_load, "column", "Region"))

    def test_a_row_field_moved_to_the_columns_without_a_refresh_answers_neither(self) -> None:
        body = (
            LOCATION + FIELDS.replace('axis="axisRow"', 'axis="axisCol"')
            .replace("<rowFields", "<colFields").replace("</rowFields>", "</colFields>")
            + LABOUR
        )
        doc = self.pivot(body)
        self.assertFalse(self.check(doc, "excel_pivot_field", sheet="汇总", container="column", expected_name="Region"))

    def test_a_location_not_saying_where_its_values_start_answers_nothing(self) -> None:
        doc = self.pivot('<location ref="A3:B6"/>' + FIELDS + LABOUR)
        self.assertFalse(self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Region"))

    def test_a_location_written_from_the_filter_row_counts_its_values_below_the_filter(self) -> None:
        """A location some writers start at the report filter: the table, and its values, begin below it."""
        body_location = (
            '<location ref="A1:D7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"'
            ' rowPageCount="1" colPageCount="1"/>'
        )
        filter_area = '<row r="1">' + inline("A1", "Year") + inline("B1", "(All)") + "</row>"
        rows = filter_area + cross_output(3, ("East", "West"), ("Bolt", "Nut"))
        body = (
            body_location + '<pivotFields count="4">'
            + pivot_field("axisRow", TWO_ITEMS) + pivot_field("axisCol", TWO_ITEMS)
            + pivot_field(dataField="1") + pivot_field("axisPage", TWO_ITEMS)
            + "</pivotFields>"
            + '<rowFields count="1"><field x="0"/></rowFields><colFields count="1"><field x="1"/></colFields>'
            + '<pageFields count="1"><pageField fld="3" hier="-1"/></pageFields>'
            + '<dataFields count="1"><dataField name="Sum of Amount" fld="2"/></dataFields>'
        )
        doc = self.pivot(body, rows=rows, cache=CROSS_CACHE)
        self.assertTrue(self.placed(doc, "column", "Product"))
        self.assertTrue(self.placed(doc, "row", "Region"))
        self.assertFalse(self.placed(doc, "column", "Region"))

    def test_a_field_grouped_by_month_shows_the_groups_with_data(self) -> None:
        """A month grouping lists every month and two bounds; a refresh lays out only the months holding data."""
        cache = (
            f'<pivotCacheDefinition xmlns="{S}" recordCount="2">'
            '<cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="数据"/></cacheSource>'
            '<cacheFields count="2"><cacheField name="Date" numFmtId="14">' + DATES
            + '<fieldGroup base="0"><rangePr groupBy="months" startDate="2026-01-04T00:00:00"'
            ' endDate="2026-02-11T00:00:00"/>'
            '<groupItems count="5"><s v="&lt;1/4/2026"/><s v="Jan"/><s v="Feb"/><s v="Mar"/>'
            '<s v="&gt;2/11/2026"/></groupItems></fieldGroup></cacheField>'
            '<cacheField name="Amount"><sharedItems containsNumber="1"/></cacheField>'
            "</cacheFields></pivotCacheDefinition>"
        )
        months = items(*(f'<item x="{index}"/>' for index in range(5)))
        body = (
            '<location ref="A3:B6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
            + '<pivotFields count="2">' + pivot_field("axisRow", months, numFmtId="14")
            + pivot_field(dataField="1") + "</pivotFields>"
            + '<rowFields count="1"><field x="0"/></rowFields>'
            + '<dataFields count="1"><dataField name="Sum of Amount" fld="1"/></dataFields>'
        )
        shown = (
            '<row r="3">' + inline("A3", "Row Labels") + inline("B3", "Sum of Amount") + "</row>"
            '<row r="4">' + inline("A4", "Jan") + number("B4", "4") + "</row>"
            '<row r="5">' + inline("A5", "Feb") + number("B5", "3") + "</row>"
            '<row r="6">' + inline("A6", "Grand Total") + number("B6", "7") + "</row>"
        )
        doc = self.pivot(body, rows=shown, cache=cache)
        self.assertTrue(self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Date"))
        across = (
            '<row r="3">' + inline("A3", "Sum of Amount") + inline("B3", "Jan") + inline("C3", "Feb") + "</row>"
            '<row r="4">' + number("A4", "4") + number("B4", "3") + number("C4", "7") + "</row>"
            '<row r="5">' + inline("A5", "x") + "</row><row r=\"6\">" + inline("A6", "y") + "</row>"
        )
        stale = self.pivot(body, rows=across, cache=cache)
        self.assertFalse(self.check(stale, "excel_pivot_field", sheet="汇总", container="row", expected_name="Date"))

    def test_an_output_of_any_size_is_read(self) -> None:
        """A pivot over thousands of records writes an output larger than any cell-by-cell cap."""
        count = 6000
        records = "".join(f'<s v="Order {index}"/>' for index in range(count))
        cache = (
            f'<pivotCacheDefinition xmlns="{S}" recordCount="{count}">'
            f'<cacheSource type="worksheet"><worksheetSource ref="A1:B{count + 1}" sheet="数据"/></cacheSource>'
            f'<cacheFields count="2"><cacheField name="Order"><sharedItems count="{count}">{records}</sharedItems>'
            '</cacheField><cacheField name="Amount"><sharedItems containsNumber="1"/></cacheField>'
            "</cacheFields></pivotCacheDefinition>"
        )
        last = 4 + count
        body = (
            f'<location ref="A3:C{last}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
            '<pivotFields count="2">' + pivot_field("axisRow") + pivot_field(dataField="1") + "</pivotFields>"
            '<rowFields count="1"><field x="0"/></rowFields>'
            '<dataFields count="1"><dataField name="Sum of Amount" fld="1"/></dataFields>'
        )
        rows = (
            '<row r="3">' + inline("A3", "Row Labels") + inline("B3", "Sum of Amount") + inline("C3", "Note") + "</row>"
            + "".join(
                f'<row r="{4 + index}">' + inline(f"A{4 + index}", f"Order {index}") + number(f"B{4 + index}", "1")
                + inline(f"C{4 + index}", "-") + "</row>"
                for index in range(count)
            )
            + f'<row r="{last}">' + inline(f"A{last}", "Grand Total") + number(f"B{last}", str(count))
            + inline(f"C{last}", "-") + "</row>"
        )
        doc = self.pivot(body, rows=rows, cache=cache)
        self.assertTrue(self.check(doc, "excel_pivot_field", sheet="汇总", container="row", expected_name="Order"))
        self.assertTrue(self.check(doc, "excel_pivot_data_fields", sheet="汇总", expected_names=["Sum of Amount"]))


class PivotOptionOffEverywhereTests(ExcelPackageCase):
    def test_an_option_switched_off_has_to_be_off_on_every_pivot_of_the_sheet(self) -> None:
        body = '<location ref="A3:B6"/>' + FIELDS + LABOUR
        parts = {
            "xl/pivotCache/pivotCacheDefinition1.xml": CACHE,
            "xl/pivotTables/pivotTable1.xml": (
                f'<pivotTableDefinition xmlns="{S}" name="PivotTable1" cacheId="1" showDrill="0">'
                f"{body}</pivotTableDefinition>"
            ),
            "xl/pivotTables/pivotTable2.xml": (
                f'<pivotTableDefinition xmlns="{S}" name="PivotTable2" cacheId="1">{body}</pivotTableDefinition>'
            ),
        }
        for index in (1, 2):
            parts[f"xl/pivotTables/_rels/pivotTable{index}.xml.rels"] = relationships(
                ("rIdCache", CACHE_TYPE, "../pivotCache/pivotCacheDefinition1.xml")
            )
        doc = self.package(
            OUTPUT_ROWS,
            parts=parts,
            sheet_relationships=(
                PIVOT_RELATIONSHIP,
                ("rIdPivot2", f"{R}/pivotTable", "../pivotTables/pivotTable2.xml"),
            ),
            workbook_relationships=(("rIdCache", CACHE_TYPE, "pivotCache/pivotCacheDefinition1.xml"),),
            source_rows=SOURCE_ROWS,
        )
        self.assertFalse(
            self.check(doc, "excel_pivot_boolean_option", sheet="汇总", option="show_drill", expected_enabled=False)
        )
        self.assertTrue(
            self.check(doc, "excel_pivot_boolean_option", sheet="汇总", option="show_drill", expected_enabled=True)
        )


class MalformedTableHeaderTests(ExcelPackageCase):
    def test_headers_that_are_not_a_list_answer_nothing(self) -> None:
        doc = self.package()
        for stated in (None, 1.5, "Milestone"):
            with self.subTest(stated=stated):
                self.assertFalse(self.check(doc, "excel_table_headers", sheet="汇总", expected_headers=stated))
                self.assertFalse(self.check(doc, "excel_pivot_data_fields", sheet="汇总", expected_names=stated))
