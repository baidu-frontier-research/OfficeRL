from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from jsonschema import Draft202012Validator

from officerl_rules.excel_rules import (
    RULE_REGISTRY,
    cell,
    data_validation,
    drawing_misc,
    excel_dom,
    protection,
    sheet,
    sparkline,
    table_pivot,
)
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"


def relationship(identifier: str, kind: str, target: str, mode: str = "") -> str:
    external = f' TargetMode="{mode}"' if mode else ""
    return (
        f'<Relationship Id="{identifier}" Type="{kind}" '
        f'Target="{target}"{external}/>'
    )


def relationships(*entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{"".join(entries)}</Relationships>'


class ExcelStructuredRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def workbook(
        self,
        sheets: dict[str, str],
        *,
        sheet_relationships: dict[str, tuple[str, ...]] | None = None,
        parts: dict[str, str] | None = None,
        part_relationships: dict[str, tuple[str, ...]] | None = None,
        styles: str = "",
        workbook_extra: str = "",
        extra_workbook_relationships: tuple[str, ...] = (),
    ) -> OpenXmlPackage:
        """Build a workbook whose rIds deliberately differ from part suffixes.

        ``extra_workbook_relationships`` adds entries to the workbook part's own
        relationships after its worksheets.
        """
        self._count += 1
        path = Path(self._temporary.name) / f"book{self._count}.xlsx"
        names = list(sheets)
        records = []
        workbook_relationships = []
        paths: dict[str, str] = {}
        for index, name in enumerate(names, start=1):
            identifier = f"rId{index * 9 + 2}"
            sheet_path = f"xl/worksheets/custom{index * 7}.xml"
            paths[name] = sheet_path
            records.append(
                f'<sheet name="{name}" sheetId="{index}" r:id="{identifier}"/>'
            )
            workbook_relationships.append(
                relationship(
                    identifier,
                    WORKSHEET_TYPE,
                    f"worksheets/{sheet_path.rsplit('/', 1)[-1]}",
                )
            )
        if styles:
            workbook_relationships.append(relationship("rIdStyles", f"{R}/styles", "styles.xml"))
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                f'{"".join(records)}</sheets>{workbook_extra}</workbook>',
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                relationships(*workbook_relationships, *extra_workbook_relationships),
            )
            for name, body in sheets.items():
                sheet_path = paths[name]
                archive.writestr(
                    sheet_path,
                    f'<worksheet xmlns="{S}" xmlns:r="{R}">{body}</worksheet>',
                )
                entries = (sheet_relationships or {}).get(name, ())
                if entries:
                    directory, filename = sheet_path.rsplit("/", 1)
                    archive.writestr(
                        f"{directory}/_rels/{filename}.rels",
                        relationships(*entries),
                    )
            if styles:
                archive.writestr("xl/styles.xml", styles)
            for member, body in (parts or {}).items():
                archive.writestr(member, body)
            for source, entries in (part_relationships or {}).items():
                directory, filename = source.rsplit("/", 1)
                archive.writestr(
                    f"{directory}/_rels/{filename}.rels",
                    relationships(*entries),
                )
        return OpenXmlPackage(path)

    def check(self, module, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in module.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SparklineAndValidationTests(ExcelStructuredRuleCase):
    def test_sparkline_source_and_target_are_paired_structurally(self) -> None:
        body = (
            "<sheetData/><extLst>"
            '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" '
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
            '<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            '<x14:sparklineGroup high="1"><x14:colorSeries rgb="FF0F766E"/>'
            "<x14:sparklines><x14:sparkline><xm:f>英雄任务板!C5:H5</xm:f>"
            "<xm:sqref>I5</xm:sqref></x14:sparkline></x14:sparklines>"
            "</x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"
        )
        with self.workbook({"英雄任务板": body}) as doc:
            self.assertTrue(
                self.check(
                    sparkline,
                    doc,
                    "excel_sparkline_reference",
                    sheet="英雄任务板",
                    source_range="C5:H5",
                    target_cell="I5",
                )
            )
            self.assertFalse(
                self.check(
                    sparkline,
                    doc,
                    "excel_sparkline_reference",
                    sheet="英雄任务板",
                    source_range="C5:H5",
                    target_cell="J5",
                )
            )

    def test_validation_properties_are_read_from_the_selected_element(self) -> None:
        body = (
            '<sheetData/><dataValidations count="2"><dataValidation '
            'sqref="E6:E20" type="whole" operator="between" '
            'showErrorMessage="1" error="请输入0至100的整数">'
            "<formula1>0</formula1><formula2>100</formula2>"
            '</dataValidation><dataValidation sqref="F6:F20" type="list" '
            'showDropDown="1"><formula1>允许值</formula1></dataValidation>'
            "</dataValidations>"
        )
        with self.workbook({"议题与报名": body}) as doc:
            self.assertTrue(
                self.check(
                    data_validation,
                    doc,
                    "excel_data_validation_kind",
                    sheet="议题与报名",
                    address="E6:E20",
                    expected_type="whole",
                    expected_operator="between",
                )
            )
            self.assertFalse(
                self.check(
                    data_validation,
                    doc,
                    "excel_data_validation_kind",
                    sheet="议题与报名",
                    address="E6:E19",
                    expected_type="whole",
                )
            )
            self.assertTrue(
                self.check(
                    data_validation,
                    doc,
                    "excel_data_validation_formula",
                    sheet="议题与报名",
                    address="E6:E20",
                    formula_index=2,
                    expected_formula="100",
                )
            )
            self.assertTrue(
                self.check(
                    data_validation,
                    doc,
                    "excel_data_validation_error",
                    sheet="议题与报名",
                    address="E6:E20",
                    expected_message="0至100",
                    expected_style="stop",
                )
            )


class ProtectionAndSheetTests(ExcelStructuredRuleCase):
    def test_a_one_sheet_rule_reads_the_first_name_offered_that_the_workbook_has(self) -> None:
        body = (
            '<sheetPr/><sheetViews><sheetView workbookViewId="0" zoomScale="85">'
            '<pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>'
            '<sheetData/><sheetProtection sheet="1"/><pageSetup orientation="landscape"/>'
        )
        cases = (
            (sheet, "excel_worksheet_page_orientation", {"expected_orientation": "landscape"}),
            (sheet, "excel_sheet_zoom_scale", {"expected_percent": 85}),
            (sheet, "excel_frozen_pane", {"expected_top_left_cell": "A2"}),
            (protection, "excel_sheet_protection_present", {}),
        )
        with self.workbook({"Registration": body}) as doc:
            for module, name, params in cases:
                with self.subTest(rule=name):
                    self.assertTrue(self.check(module, doc, name, sheet="报名表|Registration", **params))
                    self.assertFalse(self.check(module, doc, name, sheet="报名表", **params))

    def test_protection_presence_and_cell_locks_are_separate(self) -> None:
        body = (
            '<sheetProtection sheet="1"/><protectedRanges>'
            '<protectedRange name="Input" sqref="F2:F51"/>'
            "</protectedRanges><sheetData/>"
        )
        with self.workbook({"19年末": body}) as doc:
            self.assertTrue(
                self.check(
                    protection,
                    doc,
                    "excel_sheet_protection_present",
                    sheet="19年末",
                )
            )
            self.assertFalse(
                self.check(
                    protection,
                    doc,
                    "excel_cell_array_locked",
                    sheet="19年末",
                    address_range="A1:A2049",
                    expected_locked=True,
                )
            )

    def test_sheet_resolution_uses_relationship_targets_and_exact_enums(self) -> None:
        body = '<sheetData/><pageSetup orientation="landscape" scale="85"/>'
        with self.workbook({"方案摘要": body}) as doc:
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_page_setup_scale",
                    sheet="方案摘要",
                    expected_scale=85,
                )
            )
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_worksheet_page_orientation",
                    sheet="方案摘要",
                    expected_orientation="landscape",
                )
            )
            self.assertFalse(
                self.check(
                    sheet,
                    doc,
                    "excel_worksheet_page_orientation",
                    sheet="方案摘要",
                    expected_orientation="land",
                )
            )

    def test_frozen_pane_checks_only_properties_the_rule_states(self) -> None:
        body = (
            "<sheetViews><sheetView>"
            '<pane xSplit="2" ySplit="1" topLeftCell="C2" state="frozen"/>'
            "</sheetView></sheetViews><sheetData/>"
        )
        with self.workbook({"交流事件": body}) as doc:
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_frozen_pane",
                    sheet="交流事件",
                    expected_top_left_cell="C2",
                )
            )
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_frozen_pane",
                    sheet="交流事件",
                    expected_state="frozen",
                    expected_x_split=2,
                    expected_y_split=1,
                )
            )
            self.assertFalse(
                self.check(
                    sheet,
                    doc,
                    "excel_frozen_pane",
                    sheet="交流事件",
                    expected_state="split",
                    expected_top_left_cell="C2",
                )
            )
            self.assertFalse(
                self.check(
                    sheet,
                    doc,
                    "excel_frozen_pane",
                    sheet="交流事件",
                )
            )

    def test_print_title_rows_are_an_exact_row_range(self) -> None:
        defined_names = (
            '<definedNames><definedName name="_xlnm.Print_Titles" '
            'localSheetId="0">\'报告\'!$1:$10</definedName></definedNames>'
        )
        with self.workbook(
            {"报告": "<sheetData/>"},
            workbook_extra=defined_names,
        ) as doc:
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_print_title_rows",
                    sheet="报告",
                    expected_rows="$1:$10",
                )
            )
            self.assertFalse(
                self.check(
                    sheet,
                    doc,
                    "excel_print_title_rows",
                    sheet="报告",
                    expected_rows="$1:$1",
                )
            )

    def test_auto_filter_column_is_relative_to_its_filter_range(self) -> None:
        body = (
            '<sheetData>'
            '<row r="1"><c r="D1" t="inlineStr"><is><t>状态</t></is></c></row>'
            '<row r="2"><c r="D2" t="inlineStr"><is><t>Open</t></is></c></row>'
            '<row r="3" hidden="1"><c r="D3" t="inlineStr"><is><t>Closed</t></is></c></row>'
            '<row r="4"><c r="D4" t="inlineStr"><is><t>Open</t></is></c></row>'
            '</sheetData><autoFilter ref="C1:E4"><filterColumn colId="1">'
            '<filters><filter val="Open"/></filters>'
            "</filterColumn></autoFilter>"
        )
        with self.workbook({"筛选": body}) as doc:
            self.assertTrue(
                self.check(
                    sheet,
                    doc,
                    "excel_auto_filter_column",
                    sheet="筛选",
                    column="D",
                    expected_values=["Open"],
                )
            )
            self.assertFalse(
                self.check(
                    sheet,
                    doc,
                    "excel_auto_filter_column",
                    sheet="筛选",
                    column="B",
                    expected_values=["Open"],
                )
            )


class DrawingMetadataTests(ExcelStructuredRuleCase):

    def test_note_text_and_vml_presentation_follow_direct_relationships(self) -> None:
        comments_type = f"{R}/comments"
        vml_type = f"{R}/vmlDrawing"
        comments = (
            f'<comments xmlns="{S}"><authors><author>A</author></authors>'
            '<commentList><comment ref="A1" authorId="0"><text><r>'
            "<t>需要复核</t></r></text></comment></commentList></comments>"
        )
        vml = (
            '<xml xmlns:v="urn:schemas-microsoft-com:vml" '
            'xmlns:x="urn:schemas-microsoft-com:office:excel">'
            '<v:shape fillcolor="#70AD47" style="visibility:visible">'
            "<x:ClientData><x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/>"
            "</x:ClientData></v:shape>"
            '<v:shape fillcolor="#FF0000" style="visibility:visible">'
            "<x:ClientData><x:Row>1</x:Row><x:Column>1</x:Column><x:Visible/>"
            "</x:ClientData></v:shape></xml>"
        )
        with self.workbook(
            {"批注": '<sheetData/><legacyDrawing r:id="rVml"/>'},
            sheet_relationships={
                "批注": (
                    relationship("rComments", comments_type, "../comments3.xml"),
                    relationship("rVml", vml_type, "../drawings/note8.vml"),
                )
            },
            parts={
                "xl/comments3.xml": comments,
                "xl/drawings/note8.vml": vml,
            },
        ) as doc:
            self.assertTrue(
                self.check(
                    drawing_misc,
                    doc,
                    "excel_note",
                    sheet="批注",
                    expected_text="复核",
                    expected_color="70AD47",
                    expected_visible=True,
                )
            )
            self.assertFalse(
                self.check(
                    drawing_misc,
                    doc,
                    "excel_note",
                    sheet="批注",
                    expected_text="复核",
                    expected_color="FF0000",
                )
            )
            self.assertTrue(
                self.check(drawing_misc, doc, "excel_note", sheet="批注", address="A1", expected_text="复核")
            )
            self.assertTrue(
                self.check(drawing_misc, doc, "excel_note", sheet="批注", address="$A$1", expected_text="复核")
            )
            self.assertFalse(
                self.check(drawing_misc, doc, "excel_note", sheet="批注", address="B2", expected_text="复核")
            )


class TableAndPivotTests(ExcelStructuredRuleCase):
    def workbook_with_table_and_pivot(self) -> OpenXmlPackage:
        table_type = f"{R}/table"
        pivot_type = f"{R}/pivotTable"
        cache_type = f"{R}/pivotCacheDefinition"
        sheet_rels = {
            "数据": (
                relationship("rTable", table_type, "../tables/table9.xml"),
                relationship("rPivot", pivot_type, "../pivotTables/pivot9.xml"),
            )
        }
        parts = {
            "xl/tables/table9.xml": (
                f'<table xmlns="{S}" name="贷款跟踪表" displayName="贷款跟踪表" '
                'ref="A5:H15"><autoFilter ref="A5:H15"/>'
                '<tableColumns><tableColumn id="1" name="编号"/>'
                '<tableColumn id="2" name="金额"/></tableColumns>'
                '<tableStyleInfo name="TableStyleLight2" showRowStripes="1"/>'
                "</table>"
            ),
            "xl/pivotTables/pivot9.xml": (
                f'<pivotTableDefinition xmlns="{S}" name="贷款分析" '
                'displayName="贷款分析"><location ref="J3:K6"/>'
                '<pivotFields><pivotField axis="axisRow"/></pivotFields>'
                '<rowFields><field x="0"/></rowFields>'
                '<pivotTableStyleInfo name="PivotStyleLight16"/>'
                "</pivotTableDefinition>"
            ),
            "xl/pivotCache/cache42.xml": (
                f'<pivotCacheDefinition xmlns="{S}" recordCount="30"><cacheSource>'
                '<worksheetSource ref="A1:B31" sheet="数据"/></cacheSource>'
                '<cacheFields><cacheField name="贷款产品"/><cacheField name="金额"/>'
                "</cacheFields></pivotCacheDefinition>"
            ),
            "xl/pivotTables/unrelated.xml": (
                f'<pivotTableDefinition xmlns="{S}" name="无关透视"/>'
            ),
        }
        source_header = (
            '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>贷款产品</t></is></c>'
            '<c r="B1" t="inlineStr"><is><t>金额</t></is></c></row></sheetData>'
        )
        return self.workbook(
            {"数据": source_header, "空白": "<sheetData/>"},
            sheet_relationships=sheet_rels,
            parts=parts,
            part_relationships={
                "xl/pivotTables/pivot9.xml": (
                    relationship(
                        "rCache",
                        cache_type,
                        "../pivotCache/cache42.xml",
                    ),
                )
            },
        )

    def test_table_name_and_range_stay_bound_to_one_table(self) -> None:
        with self.workbook_with_table_and_pivot() as doc:
            self.assertTrue(
                self.check(
                    table_pivot,
                    doc,
                    "excel_table_range",
                    sheet="数据",
                    expected_range="A5:H15",
                    table_name="贷款跟踪表",
                )
            )
            self.assertFalse(
                self.check(
                    table_pivot,
                    doc,
                    "excel_table_range",
                    sheet="数据",
                    expected_range="A5:H15",
                    table_name="另一张表",
                )
            )
            self.assertFalse(
                self.check(
                    table_pivot,
                    doc,
                    "excel_table_present",
                    sheet="空白",
                )
            )

    def test_pivot_parts_and_cache_are_followed_through_relationships(self) -> None:
        with self.workbook_with_table_and_pivot() as doc:
            self.assertTrue(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_present",
                    sheet="数据",
                )
            )
            self.assertTrue(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_field",
                    sheet="数据",
                    container="row",
                    expected_name="贷款产品",
                )
            )
            self.assertTrue(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_source",
                    sheet="数据",
                    expected_range="A1:B31",
                )
            )
            self.assertFalse(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_present",
                    sheet="空白",
                )
            )

    def test_pivot_result_compares_the_stored_value_not_a_partial_display_guess(self) -> None:
        pivot_type = f"{R}/pivotTable"
        worksheet = (
            '<sheetData><row r="2"><c r="B2" s="1">'
            "<v>45678</v></c></row></sheetData>"
        )
        styles = (
            f'<styleSheet xmlns="{S}"><numFmts count="1">'
            '<numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>'
            '</numFmts><cellXfs count="2"><xf numFmtId="0"/>'
            '<xf numFmtId="164"/></cellXfs></styleSheet>'
        )
        with self.workbook(
            {"透视": worksheet},
            sheet_relationships={
                "透视": (
                    relationship(
                        "rPivot",
                        pivot_type,
                        "../pivotTables/pivot1.xml",
                    ),
                )
            },
            parts={
                "xl/pivotTables/pivot1.xml": (
                    f'<pivotTableDefinition xmlns="{S}">'
                    '<location ref="A1:B2"/>'
                    "</pivotTableDefinition>"
                )
            },
            styles=styles,
        ) as doc:
            self.assertTrue(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_result_text",
                    sheet="透视",
                    expected_text="45678",
                )
            )
            self.assertFalse(
                self.check(
                    table_pivot,
                    doc,
                    "excel_pivot_result_text",
                    sheet="透视",
                    expected_text="2025-01-21",
                )
            )


class WorkbookFormatAndAlignmentTests(ExcelStructuredRuleCase):

    def test_whole_sheet_alignment_checks_only_explicitly_styled_cells(self) -> None:
        styles = (
            f'<styleSheet xmlns="{S}"><cellXfs><xf/>'
            '<xf><alignment horizontal="center"/></xf>'
            '<xf><alignment horizontal="right"/></xf>'
            "</cellXfs></styleSheet>"
        )
        centered = '<sheetData><row r="1"><c r="A1" s="1"/></row></sheetData>'
        mixed = (
            '<sheetData><row r="1"><c r="A1" s="1"/>'
            '<c r="B1" s="2"/></row></sheetData>'
        )
        with self.workbook({"居中": centered, "混合": mixed}, styles=styles) as doc:
            self.assertTrue(
                self.check(
                    cell,
                    doc,
                    "excel_sheet_styled_cells_alignment",
                    sheet="居中",
                    expected_alignment="center",
                )
            )
            self.assertFalse(
                self.check(
                    cell,
                    doc,
                    "excel_sheet_styled_cells_alignment",
                    sheet="混合",
                    expected_alignment="center",
                )
            )


class ExcelContractAndMigrationTests(unittest.TestCase):
    def test_excel_alternatives_use_only_the_documented_separator(self) -> None:
        self.assertEqual(excel_dom.excel_alternatives("alpha^beta|gamma"), ["alpha^beta", "gamma"])

    def test_all_excel_contracts_follow_schema_and_match_live_rules(self) -> None:
        root = Path(__file__).resolve().parents[2]
        schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        validator = Draft202012Validator(schema)
        for path in sorted(
            (root / "taskgen/core/rule_contracts/contracts/excel").glob("*.json")
        ):
            with self.subTest(path=path.name):
                self.assertEqual(
                    list(validator.iter_errors(json.loads(path.read_text()))),
                    [],
                )

        load_rule_contract_catalog.cache_clear()
        contracts = load_rule_contract_catalog().list("Excel")
        self.assertEqual(set(RULE_REGISTRY), {contract.name for contract in contracts})
        self.assertEqual(
            len(rule_implementation_source_bundle(contracts)["rules"]),
            len(contracts),
        )

if __name__ == "__main__":
    unittest.main()
