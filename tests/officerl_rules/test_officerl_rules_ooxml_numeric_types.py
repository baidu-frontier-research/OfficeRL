import io
import json
import zipfile
from decimal import Decimal
from pathlib import Path
from unittest.mock import Mock

import docx
import pytest
from docx.shared import Cm

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import (
    Compare,
    DML_COORDINATE_MAX,
    OpenXmlPackage,
    compare_number,
    dml_chart_gap_amount_value,
    dml_chart_marker_size_value,
    dml_coordinate_value,
    dml_percentage_value,
    dml_positive_coordinate_value,
    dml_positive_fixed_percentage_value,
    dml_positive_percentage_value,
    dml_text_column_count_value,
    dml_text_font_size_value,
    excel_serial_from_iso,
    excel_shift_formula_references,
    finite_float_text,
    presentation_time_value,
    presentation_slide_size_coordinate_value,
    word_half_points_measure_value,
    word_signed_twips_measure_value,
    word_text_scale_value,
    word_twips_measure_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from officerl_rules.rules_common import compare_text


def test_xsd_integer_parsers_keep_their_declared_ranges() -> None:
    assert xsd_int_value("2147483647") == 2147483647
    assert xsd_int_value("2147483648") is None
    assert xsd_unsigned_int_value("4294967295") == 4294967295
    assert xsd_unsigned_int_value("-1") is None
    assert presentation_time_value("4294967295") == 4294967295
    assert presentation_time_value("-1") is None
    assert presentation_time_value("indefinite") is None


def test_finite_float_parser_uses_strict_ascii_decimal_text() -> None:
    assert finite_float_text("+12.5e-1") == 1.25
    assert finite_float_text("1_000") is None
    assert finite_float_text("１２.５") is None
    assert finite_float_text("\N{NO-BREAK SPACE}1.5") is None
    assert finite_float_text("NaN") is None
    assert finite_float_text("1e10000") is None


@pytest.mark.parametrize(
    ("actual", "comparison", "expected_result"),
    [
        # Within the tolerance of the bound: the value equals it, so it meets
        # both inclusive bounds and neither strict one.
        (1.04, Compare.EQUALS, True),
        (1.04, Compare.NOT_EQUALS, False),
        (1.04, Compare.GREATER_THAN, False),
        (1.04, Compare.GREATER_OR_EQUAL, True),
        (1.04, Compare.LESS_THAN, False),
        (1.04, Compare.LESS_OR_EQUAL, True),
        (0.96, Compare.GREATER_OR_EQUAL, True),
        (0.96, Compare.LESS_THAN, False),
        # Beyond the tolerance the bound decides as written.
        (1.2, Compare.GREATER_THAN, True),
        (1.2, Compare.LESS_OR_EQUAL, False),
        (0.8, Compare.LESS_THAN, True),
        (0.8, Compare.GREATER_OR_EQUAL, False),
    ],
)
def test_compare_number_admits_the_tolerance_at_every_bound(
    actual: float,
    comparison: Compare,
    expected_result: bool,
) -> None:
    assert compare_number(actual, 1.0, comparison, 0.05) is expected_result
    assert compare_number(actual, 1.0, comparison.value, 0.05) is expected_result


def test_a_length_set_to_exactly_the_bound_meets_it_as_word_stores_it(tmp_path: Path) -> None:
    # python-docx and LibreOffice store a 2.5 cm margin as 1417 twips, 2.4991 cm.
    document = docx.Document()
    document.add_paragraph("Body text")
    document.sections[0].left_margin = Cm(2.5)
    document.save(tmp_path / "margin.docx")
    verdicts = {}
    with OpenXmlPackage(tmp_path / "margin.docx") as doc:
        for comparison in ("equals", "greater_or_equal", "less_or_equal", "greater_than", "less_than"):
            rule = RuleDefinition(
                "word_page_margin",
                {"side": "left", "expected": 2.5, "unit": "centimeters", "comparison": comparison},
                id="t",
                error_message="t",
            )
            verdicts[comparison] = evaluate_rule("Word", doc, rule, ScoreContext(tmp_path, {})).passed
    assert verdicts == {
        "equals": True,
        "greater_or_equal": True,
        "less_or_equal": True,
        "greater_than": False,
        "less_than": False,
    }


@pytest.mark.parametrize(
    "comparison",
    [Compare.CONTAINS, Compare.NOT_CONTAINS],
)
def test_compare_number_rejects_text_relations(comparison: Compare) -> None:
    with pytest.raises(ValueError, match="unsupported numeric comparison"):
        compare_number(12, 2, comparison, 0.0)


def test_compare_text_rejects_numeric_relations() -> None:
    with pytest.raises(ValueError, match="unsupported text comparison"):
        compare_text("12", "2", Compare.GREATER_THAN)


def test_package_text_decoding_is_strict_and_supports_opc_xml_encodings() -> None:
    package = object.__new__(OpenXmlPackage)
    package.names = {"part.xml"}
    package._lower_names = {"part.xml": "part.xml"}
    package.zip = Mock()

    package.zip.read.return_value = "<?xml version='1.0'?><x>值</x>".encode(
        "utf-16-le"
    )
    assert "值" in package.read_text("part.xml")

    package.zip.read.return_value = b"\x80"
    with pytest.raises(UnicodeDecodeError):
        package.read_text("part.xml")


def test_excel_sheet_path_uses_case_insensitive_exact_names() -> None:
    package = object.__new__(OpenXmlPackage)
    package._sheet_paths = {"Data Sheet": "xl/worksheets/sheet1.xml"}

    assert package.excel_sheet_path("data sheet") == "xl/worksheets/sheet1.xml"
    assert package.excel_sheet_path(" Data Sheet ") is None
    assert package.excel_sheet_path("Data Sheet|Other") is None


def test_drawingml_coordinate_types_use_their_own_value_spaces() -> None:
    assert dml_coordinate_value("-360000") == -360000
    assert dml_coordinate_value("2.54cm") == 914400
    assert dml_coordinate_value(str(DML_COORDINATE_MAX + 1)) is None
    assert dml_positive_coordinate_value("0") == 0
    assert dml_positive_coordinate_value("-1") is None
    assert dml_positive_coordinate_value("1cm") is None


def test_drawingml_derived_integer_types_enforce_schema_facets() -> None:
    assert dml_text_font_size_value("100") == 100
    assert dml_text_font_size_value("99") is None
    assert dml_text_column_count_value("16") == 16
    assert dml_text_column_count_value("17") is None
    assert dml_chart_marker_size_value("2") == 2
    assert dml_chart_marker_size_value("73") is None
    assert dml_chart_gap_amount_value("150") == 150
    assert dml_chart_gap_amount_value("150%") == 150
    assert dml_chart_gap_amount_value("+150%") is None


def test_percentage_and_measure_unions_normalize_to_scorer_units() -> None:
    assert dml_percentage_value("-50000") == Decimal(-50000)
    assert dml_percentage_value("2147483647") == Decimal(2147483647)
    assert dml_percentage_value("2147483648") is None
    assert dml_positive_percentage_value("200000") == Decimal(200000)
    assert dml_positive_percentage_value("-1") is None
    assert dml_positive_fixed_percentage_value("50000") == Decimal(50000)
    assert dml_positive_fixed_percentage_value("50%") == Decimal(50000)
    assert dml_positive_fixed_percentage_value("200000") is None
    assert dml_positive_fixed_percentage_value("101%") is None
    assert word_twips_measure_value("1440") == Decimal(1440)
    assert word_twips_measure_value("1in") == Decimal(1440)
    assert word_twips_measure_value("-1") is None
    assert word_signed_twips_measure_value("-30") == Decimal(-30)
    assert word_signed_twips_measure_value("-1.5pt") == Decimal(-30)
    assert word_signed_twips_measure_value("wide") is None
    assert word_half_points_measure_value("24") == Decimal(24)
    assert word_half_points_measure_value("12pt") == Decimal(24)
    assert word_half_points_measure_value("-12pt") is None
    assert word_text_scale_value("125") == 125
    assert word_text_scale_value("125%") == 125


def test_presentation_slide_size_has_its_schema_bounds() -> None:
    assert presentation_slide_size_coordinate_value("914400") == 914400
    assert presentation_slide_size_coordinate_value("914399") is None


def test_numeric_rule_selectors_have_strict_integer_contracts() -> None:
    selector_names = {
        "slide",
        "slide_suffix",
        "table_index",
        "row_index",
        "col_index",
        "section_index",
        "drawing_index",
    }
    contracts_root = Path("taskgen/core/rule_contracts/contracts")
    for path in contracts_root.rglob("*.json"):
        for contract in json.loads(path.read_text("utf-8")).get("contracts", []):
            properties = contract["params_schema"]["properties"]
            for name in selector_names & properties.keys():
                assert properties[name]["type"] == "integer", (
                    path,
                    contract["name"],
                    name,
                )


SPREADSHEET_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
WORD_MAIN = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PACKAGE_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def package_bytes(parts: dict[str, str]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, text in parts.items():
            archive.writestr(name, text)
    return buffer.getvalue()


def workbook_package(sheet_data: str, **extra_parts: str) -> OpenXmlPackage:
    workbook_rels = (
        f'<Relationship Id="rId1" Type="{OFFICE_RELS}/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        f'<Relationship Id="rIdStyles" Type="{OFFICE_RELS}/styles" Target="styles.xml"/>'
        + extra_parts.pop("workbook_rels", "")
    )
    return OpenXmlPackage(package_bytes({
        "xl/workbook.xml": (
            f'<workbook xmlns="{SPREADSHEET_MAIN}" xmlns:r="{OFFICE_RELS}">'
            '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{PACKAGE_RELS}">{workbook_rels}</Relationships>'
        ),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{SPREADSHEET_MAIN}"><sheetData>{sheet_data}</sheetData></worksheet>'
        ),
        **extra_parts,
    }))


def word_package(body: str) -> OpenXmlPackage:
    return OpenXmlPackage(package_bytes({
        "word/document.xml": f'<w:document xmlns:w="{WORD_MAIN}"><w:body>{body}</w:body></w:document>',
    }))


def word_table(text: str) -> str:
    return f"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"


def test_a_shared_formula_child_reads_as_the_master_shifted_to_its_own_cell() -> None:
    # Excel's fill-down of C5 over C5:C8 stores the text once, on the master.
    doc = workbook_package(
        '<row r="5"><c r="C5"><f t="shared" ref="C5:C8" si="0">B5*2+$A$1</f><v>2</v></c></row>'
        '<row r="6"><c r="C6"><f t="shared" si="0"/><v>4</v></c></row>'
        '<row r="8"><c r="C8"><f t="shared" si="0"/><v>8</v></c></row>'
        '<row r="9"><c r="D9"><f t="shared" si="1"/><v>8</v></c></row>'
    )

    assert doc.excel_formula_text("Data", "C5") == "B5*2+$A$1"
    assert doc.excel_formula_text("Data", "C6") == "B6*2+$A$1"
    assert doc.excel_formula_text("Data", "C8") == "B8*2+$A$1"
    assert doc.excel_shared_formula_text("Data", "0") == "B5*2+$A$1"
    assert doc.excel_formula_text("Data", "D9") == ""


def test_a_shared_formula_filled_right_moves_only_its_unanchored_columns() -> None:
    doc = workbook_package(
        '<row r="2"><c r="B2"><f t="shared" ref="B2:D2" si="3">SUM(B$4:B$9)*$A2</f></c>'
        '<c r="D2"><f t="shared" si="3"/></c></row>'
    )

    assert doc.excel_formula_text("Data", "D2") == "SUM(D$4:D$9)*$A2"


def test_formula_references_shift_without_touching_literals_names_or_functions() -> None:
    assert excel_shift_formula_references(
        "\"A1\"&'Q1 Data'!A1&Q1!B2&LOG10(C3)&Tax_A1", 0, 1
    ) == "\"A1\"&'Q1 Data'!A2&Q1!B3&LOG10(C4)&Tax_A1"
    assert excel_shift_formula_references("SUM(B:B)+ROWS(5:5)", 1, 2) == "SUM(C:C)+ROWS(7:7)"
    assert excel_shift_formula_references("Sales[[#This Row],[Q1]]*C2", 0, 1) == (
        "Sales[[#This Row],[Q1]]*C3"
    )
    assert excel_shift_formula_references("A1+$B$1", 0, -1) == "#REF!+$B$1"


def test_an_anchored_whole_row_stays_where_a_shared_formula_is_filled() -> None:
    # The ``$`` of ``$1`` anchors the row: there is no column before it to anchor.
    assert excel_shift_formula_references("MATCH(A2,$1:$1,0)", 0, 1) == "MATCH(A3,$1:$1,0)"
    assert excel_shift_formula_references("SUM($2:4)+$A:B", 1, 1) == "SUM($2:5)+$A:C"
    doc = workbook_package(
        '<row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">MATCH(A2,$1:$1,0)</f></c></row>'
        '<row r="4"><c r="B4"><f t="shared" si="0"/></c></row>'
    )

    assert doc.excel_formula_text("Data", "B4") == "MATCH(A4,$1:$1,0)"


def test_a_table_inside_a_block_content_control_is_a_body_table() -> None:
    doc = word_package(
        "<w:p/>"
        f"<w:sdt><w:sdtPr/><w:sdtContent>{word_table('Wrapped')}</w:sdtContent></w:sdt>"
        + word_table("Second")
        + "<w:p/>"
    )

    assert len(doc.word_tables()) == 2
    assert "".join(doc.word_tables()[0].itertext()) == "Wrapped"
    assert "".join(doc.word_tables()[1].itertext()) == "Second"


def test_a_table_nested_in_a_cell_is_not_a_body_table() -> None:
    nested = (
        "<w:tbl><w:tr><w:tc>"
        + word_table("Inner")
        + "<w:p/></w:tc></w:tr></w:tbl>"
    )
    doc = word_package(nested)

    assert len(doc.word_tables()) == 1


def test_the_workbook_theme_is_the_related_one_not_the_first_in_the_package() -> None:
    theme = (
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="{name}"/>'
    )
    doc = workbook_package(
        "",
        workbook_rels=(
            f'<Relationship Id="rId2" Type="{OFFICE_RELS}/theme" Target="theme/theme2.xml"/>'
        ),
        **{
            "xl/theme/theme1.xml": theme.format(name="Orphan"),
            "xl/theme/theme2.xml": theme.format(name="Live"),
        },
    )

    assert doc.related_part_paths("xl/workbook.xml", "theme") == ["xl/theme/theme2.xml"]
    assert doc.excel_theme_root().attrib["name"] == "Live"


def test_the_workbook_indexed_palette_is_read_in_index_order() -> None:
    doc = workbook_package(
        "",
        **{
            "xl/styles.xml": (
                f'<styleSheet xmlns="{SPREADSHEET_MAIN}"><colors><indexedColors>'
                '<rgbColor rgb="FF112233"/><rgbColor rgb="FF445566"/>'
                "</indexedColors></colors></styleSheet>"
            ),
        },
    )

    assert doc.excel_indexed_palette() == ["FF112233", "FF445566"]
    assert workbook_package("").excel_indexed_palette() == []


def test_builtin_number_format_ids_read_as_the_codes_excel_shows() -> None:
    # openpyxl stores these codes as the built-in ids 14, 37 and 40 rather than as numFmts.
    doc = workbook_package("")

    assert doc.excel_number_format_codes()[14] == "m/d/yyyy"
    assert doc.excel_number_format_codes()[37] == "#,##0_);(#,##0)"
    assert doc.excel_number_format_codes()[40] == "#,##0.00_);[Red](#,##0.00)"


def test_cjk_builtin_number_format_ids_read_as_the_codes_chinese_excel_shows() -> None:
    # Chinese Excel writes its own date and time formats by these ids, with no numFmts entry.
    styles = (
        f'<styleSheet xmlns="{SPREADSHEET_MAIN}">{{numFmts}}<cellXfs count="3"><xf numFmtId="0"/>'
        '<xf numFmtId="31" applyNumberFormat="1"/><xf numFmtId="58" applyNumberFormat="1"/>'
        "</cellXfs></styleSheet>"
    )
    cells = '<row r="1"><c r="A1" s="1"><v>45306</v></c><c r="B1" s="2"><v>45306</v></c></row>'
    doc = workbook_package(cells, **{"xl/styles.xml": styles.format(numFmts="")})

    assert doc.excel_cell_number_format("Data", "A1") == 'yyyy"年"m"月"d"日"'
    assert doc.excel_cell_number_format("Data", "B1") == 'm"月"d"日"'
    assert doc.excel_number_format_codes()[34] == '上午/下午h"时"mm"分"'

    declared = '<numFmts count="1"><numFmt numFmtId="31" formatCode="0.00"/></numFmts>'
    doc = workbook_package(cells, **{"xl/styles.xml": styles.format(numFmts=declared)})
    assert doc.excel_cell_number_format("Data", "A1") == "0.00"


def test_rows_and_cells_without_a_reference_sit_where_their_order_puts_them() -> None:
    # row@r and c@r are optional; Excel and LibreOffice show this sheet as Hello, 42 / 7, 8, 9.
    doc = workbook_package(
        '<row><c t="inlineStr"><is><t>Hello</t></is></c><c><v>42</v></c></row>'
        '<row r="4"><c><v>7</v></c><c r="C4"><v>8</v></c><c><v>9</v></c></row>'
        "<row><c><v>10</v></c></row>"
    )

    assert doc.excel_cell_raw_text("Data", "A1") == "Hello"
    assert doc.excel_cell_raw_text("Data", "B1") == "42"
    assert [doc.excel_cell_raw_text("Data", address) for address in ("A4", "C4", "D4")] == ["7", "8", "9"]
    assert doc.excel_cell_raw_text("Data", "B4") == ""
    assert doc.excel_cell_raw_text("Data", "A5") == "10"
    rows = doc.excel_sheet_root("Data").iter(f"{{{SPREADSHEET_MAIN}}}row")
    assert [row.get("r") for row in rows] == ["1", "4", "5"]


def test_two_tables_with_nothing_between_them_are_one_table() -> None:
    # Word draws them as one and LibreOffice saves them as one, its rows those of both.
    doc = word_package(word_table("A") + word_table("B") + "<w:p/>" + word_table("C"))

    tables = doc.word_tables()
    assert len(tables) == 2
    assert "".join(tables[0].itertext()) == "AB"
    assert len([row for row in tables[0] if row.tag == f"{{{WORD_MAIN}}}tr"]) == 2
    assert "".join(tables[1].itertext()) == "C"


def test_a_relationship_outside_the_package_relationships_namespace_is_not_read() -> None:
    doc = workbook_package(
        "",
        workbook_rels=(
            '<Relationship xmlns="urn:example" Id="rId9" '
            f'Type="{OFFICE_RELS}/theme" Target="theme/theme1.xml"/>'
        ),
        **{"xl/theme/theme1.xml": '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'},
    )

    assert "rId1" in doc.rels("xl/workbook.xml")
    assert "rId9" not in doc.rels("xl/workbook.xml")


def test_word_headers_and_footers_are_the_parts_the_document_relates_to() -> None:
    header = f'<w:hdr xmlns:w="{WORD_MAIN}"><w:p/></w:hdr>'
    doc = OpenXmlPackage(package_bytes({
        "word/document.xml": f'<w:document xmlns:w="{WORD_MAIN}"><w:body/></w:document>',
        "word/_rels/document.xml.rels": (
            f'<Relationships xmlns="{PACKAGE_RELS}">'
            f'<Relationship Id="rId1" Type="{OFFICE_RELS}/header" Target="pageTop.xml"/>'
            f'<Relationship Id="rId2" Type="{OFFICE_RELS}/footer" Target="footer1.xml"/></Relationships>'
        ),
        "word/pageTop.xml": header,
        "word/footer1.xml": header.replace("hdr", "ftr"),
        "word/header9.xml": header,
    }))

    assert doc.word_headers_footers() == ["word/footer1.xml", "word/pageTop.xml"]


PRESENTATION_MAIN = "http://schemas.openxmlformats.org/presentationml/2006/main"
DRAWING_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"


def deck_with_slide(shapes: str) -> OpenXmlPackage:
    return OpenXmlPackage(package_bytes({
        "ppt/presentation.xml": (
            f'<p:presentation xmlns:p="{PRESENTATION_MAIN}" xmlns:r="{OFFICE_RELS}">'
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>'
        ),
        "ppt/_rels/presentation.xml.rels": (
            f'<Relationships xmlns="{PACKAGE_RELS}">'
            f'<Relationship Id="rId1" Type="{OFFICE_RELS}/slide" Target="slides/slide1.xml"/></Relationships>'
        ),
        "ppt/slides/slide1.xml": (
            f'<p:sld xmlns:p="{PRESENTATION_MAIN}" xmlns:a="{DRAWING_MAIN}" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:x="urn:not-understood"><p:cSld><p:spTree>'
            f"{shapes}</p:spTree></p:cSld></p:sld>"
        ),
    }))


def text_shape(text: str, hidden: bool = False) -> str:
    flag = ' hidden="1"' if hidden else ""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"{flag}/></p:nvSpPr><p:txBody>'
        f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"
    )


def test_slide_text_is_read_per_drawn_shape() -> None:
    doc = deck_with_slide(
        text_shape("Harvest field")
        + text_shape("Notes and sources")
        + text_shape("Hidden note", hidden=True)
        + '<mc:AlternateContent><mc:Choice Requires="x">'
        + text_shape("Choice text")
        + "</mc:Choice><mc:Fallback>"
        + text_shape("Fallback text")
        + "</mc:Fallback></mc:AlternateContent>"
    )

    assert doc.ppt_slide_shape_texts(1) == ["Harvest field", "Notes and sources", "Fallback text"]


STRICT = "http://purl.oclc.org/ooxml"


def strict_rels(*relationships: tuple[str, str, str]) -> str:
    return f'<Relationships xmlns="{PACKAGE_RELS}">' + "".join(
        f'<Relationship Id="{rid}" Type="{STRICT}/officeDocument/relationships/{kind}" Target="{target}"/>'
        for rid, kind, target in relationships
    ) + "</Relationships>"


def test_a_strict_workbook_reads_as_its_transitional_twin() -> None:
    # Excel's "Strict Open XML" save: Strict namespaces and relationship types, dates as ISO text.
    doc = OpenXmlPackage(package_bytes({
        "_rels/.rels": strict_rels(("rId1", "officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": (
            f'<workbook xmlns="{STRICT}/spreadsheetml/main" xmlns:r="{STRICT}/officeDocument/relationships" '
            'conformance="strict"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": strict_rels(
            ("rId1", "worksheet", "worksheets/sheet1.xml"), ("rId2", "styles", "styles.xml")
        ),
        "xl/styles.xml": (
            f'<styleSheet xmlns="{STRICT}/spreadsheetml/main"><cellXfs count="2"><xf numFmtId="0"/>'
            '<xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>'
        ),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{STRICT}/spreadsheetml/main"><sheetData><row r="1">'
            '<c r="A1" s="1" t="d"><v>2023-01-15T00:00:00</v></c><c r="B1"><f>A1+1</f><v>44942</v></c>'
            "</row></sheetData></worksheet>"
        ),
    }))

    assert doc.excel_sheet_names() == ["Data"]
    assert doc.related_part_paths("xl/workbook.xml", "styles") == ["xl/styles.xml"]
    assert doc.excel_cell_raw_text("Data", "A1") == "44941"
    assert doc.excel_cell_number_format("Data", "A1") == "m/d/yyyy"
    assert doc.excel_formula_text("Data", "B1") == "A1+1"


def test_a_strict_document_finds_its_headers_and_graphic_frames() -> None:
    doc = OpenXmlPackage(package_bytes({
        "word/document.xml": (
            f'<w:document xmlns:w="{STRICT}/wordprocessingml/main" xmlns:a="{STRICT}/drawingml/main" '
            'w:conformance="strict"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p>'
            f'<a:graphic><a:graphicData uri="{STRICT}/drawingml/chart"/></a:graphic></w:body></w:document>'
        ),
        "word/_rels/document.xml.rels": strict_rels(("rId1", "header", "header1.xml")),
        "word/header1.xml": f'<w:hdr xmlns:w="{STRICT}/wordprocessingml/main"><w:p/></w:hdr>',
    }))

    assert doc.word_document().tag == f"{{{WORD_MAIN}}}document"
    assert doc.word_headers_footers() == ["word/header1.xml"]
    assert doc.rels("word/document.xml")["rId1"]["type"] == f"{OFFICE_RELS}/header"
    graphic = doc.word_document().find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}graphicData")
    assert graphic.get("uri") == "http://schemas.openxmlformats.org/drawingml/2006/chart"


def test_an_iso_date_reads_as_the_serial_excel_stores() -> None:
    assert excel_serial_from_iso("2023-01-15T00:00:00") == "44941"
    assert excel_serial_from_iso("2023-01-15T12:00:00") == "44941.5"
    assert excel_serial_from_iso("1900-02-28") == "59"
    assert excel_serial_from_iso("1900-03-01") == "61"
    assert excel_serial_from_iso("2023-01-15", date1904=True) == "43479"
    assert excel_serial_from_iso("18:00:00") == "0.75"
    assert excel_serial_from_iso("not a date") is None
