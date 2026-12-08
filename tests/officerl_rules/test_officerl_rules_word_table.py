from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import table
from officerl_rules.word_rules.word_dom import word_holds_as_shown
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle
from taskgen.core.schema import validate_json_instance

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
THEME_REL = f"{R}/theme"
THEME = (
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">'
    '<a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
WORD_2013_SETTINGS = (
    f'<w:settings xmlns:w="{W}"><w:compat><w:compatSetting w:name="compatibilityMode" '
    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
)
"""Settings of a document laid out as Word 2013 and later lay it out."""


def paragraph(text: str = "", *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


def cell(
    text: str = "",
    *,
    properties: str = "",
    paragraph_properties: str = "",
    runs: str = "",
) -> str:
    tcpr = f"<w:tcPr>{properties}</w:tcPr>" if properties else ""
    return f"<w:tc>{tcpr}{paragraph(text, properties=paragraph_properties, runs=runs)}</w:tc>"


def row(*cells: str, properties: str = "") -> str:
    trpr = f"<w:trPr>{properties}</w:trPr>" if properties else ""
    return f"<w:tr>{trpr}{''.join(cells)}</w:tr>"


def word_table(*rows: str, properties: str = "", grid: str = "") -> str:
    tblpr = f"<w:tblPr>{properties}</w:tblPr>" if properties else ""
    tblgrid = f"<w:tblGrid>{grid}</w:tblGrid>" if grid else ""
    return f"<w:tbl>{tblpr}{tblgrid}{''.join(rows)}</w:tbl>"


class TableRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        styles: str = "",
        numbering: str = "",
        theme: bool = False,
        settings: str = "",
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"table{self._count}.docx"
        written = {
            "styles": "styles.xml",
            "numbering": "numbering.xml" if numbering else "",
            "settings": "settings.xml" if settings else "",
            "theme": "theme/theme1.xml" if theme else "",
        }
        relationships = "".join(
            f'<Relationship Id="rId{kind}" Type="{R}/{kind}" Target="{target}"/>'
            for kind, target in written.items()
            if target
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
            )
            if theme:
                archive.writestr("word/theme/theme1.xml", THEME)
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f"{relationships}</Relationships>",
            )
            archive.writestr(
                "word/styles.xml",
                styles or f'<w:styles xmlns:w="{W}"/>',
            )
            if numbering:
                archive.writestr("word/numbering.xml", numbering)
            if settings:
                archive.writestr("word/settings.xml", settings)
        return OpenXmlPackage(path)

    def check(
        self,
        doc: OpenXmlPackage,
        name: str,
        *,
        seed: OpenXmlPackage | None = None,
        **params: object,
    ) -> bool:
        spec = next(spec for spec in table.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(
            self._temporary.name,
            {},
            seed=None if seed is None else Path(seed.filename).read_bytes(),
        )
        # As the engine does: a Word rule holds as Word and as LibreOffice show styled table text.
        return word_holds_as_shown(doc, lambda: spec.evaluate(doc, rule, context))


class StructureAndFormatTests(TableRuleCase):
    def test_table_percentage_width_uses_the_pct_encoding_resolution(self) -> None:
        body = word_table(
            row(cell("A")),
            properties='<w:tblW w:w="2500" w:type="pct"/>',
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_width",
                    table_index=1,
                    expected_width=50,
                    unit="percent",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_width",
                    table_index=1,
                    expected_width=49.98,
                    unit="percent",
                )
            )

    def test_table_dimensions_and_row_properties(self) -> None:
        body = word_table(
            row(
                cell("A"),
                cell("B"),
                properties='<w:trHeight w:val="567"/>',
            ),
            row(cell("1"), cell("2")),
            grid='<w:gridCol w:w="1134"/><w:gridCol w:w="1134"/>',
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_exists",
                    table_index=1,
                    expected_rows=2,
                    expected_columns=2,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_row_height",
                    table_index=1,
                    row_index=1,
                    expected_height_cm=1,
                )
            )
            self.assertTrue(
                self.check(doc, "word_table_equal_columns", table_index=1)
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_column_width",
                    table_index=1,
                    column_index=2,
                    expected_width_cm=2,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_column_width",
                    table_index=1,
                    column_index=2,
                    expected_width_cm=2.04,
                )
            )

    def test_table_style_is_bound_to_selected_table(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}">'
            '<w:style w:type="table" w:styleId="Plain"><w:name w:val="Plain"/></w:style>'
            '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/></w:style>'
            "</w:styles>"
        )
        body = word_table(
            row(cell("one")),
            properties='<w:tblStyle w:val="Plain"/>',
        ) + "<w:p/>" + word_table(
            row(cell("two")),
            properties='<w:tblStyle w:val="Grid"/>',
        )
        with self.document(body, styles=styles) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_style",
                    table_index=1,
                    expected_style="Grid",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_style",
                    table_index=2,
                    expected_style="Grid",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_style_presence",
                    table_index=3,
                    expected_present=False,
                )
            )

    def test_table_look_uses_positive_banding_semantics(self) -> None:
        body = word_table(
            row(cell("A")),
            properties='<w:tblLook w:firstRow="1" w:noHBand="1"/>',
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_look",
                    table_index=1,
                    option="first_row",
                    expected_enabled=True,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_look",
                    table_index=1,
                    option="horizontal_banding",
                    expected_enabled=False,
                )
            )

    def test_table_and_cell_borders_are_independent_properties(self) -> None:
        table_borders = (
            '<w:tblBorders><w:top w:val="double" w:sz="8" w:color="FF0000"/>'
            '<w:bottom w:val="double" w:sz="8" w:color="FF0000"/></w:tblBorders>'
        )
        cell_border = (
            '<w:tcBorders><w:left w:val="single" w:sz="4" '
            'w:color="00FF00"/></w:tcBorders>'
        )
        body = word_table(
            row(cell("A", properties=cell_border)),
            properties=table_borders,
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_style",
                    table_index=1,
                    side="top",
                    expected_style="double",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_width",
                    table_index=1,
                    side="top",
                    expected_points=1,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_border_color",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    side="left",
                    expected_color="00FF00",
                )
            )

    def test_table_outer_border_accepts_boundary_cell_encoding(self) -> None:
        top_border = (
            '<w:tcBorders><w:top w:val="single" w:sz="12" '
            'w:color="526579"/></w:tcBorders>'
        )
        body = word_table(
            row(
                cell("A", properties=top_border),
                cell("B", properties=top_border),
            ),
            row(cell("C"), cell("D")),
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_style",
                    table_index=1,
                    side="top",
                    expected_style="single",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_width",
                    table_index=1,
                    side="top",
                    expected_points=1.5,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_color",
                    table_index=1,
                    side="top",
                    expected_color="526579",
                )
            )

        mismatched = body.replace('w:color="526579"', 'w:color="FF0000"', 1)
        with self.document(mismatched) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_border_color",
                    table_index=1,
                    side="top",
                    expected_color="526579",
                )
            )

    def test_inside_border_accepts_either_adjacent_cell_edge(self) -> None:
        bottom_border = (
            '<w:tcBorders><w:bottom w:val="single" w:sz="4" '
            'w:color="000000"/></w:tcBorders>'
        )
        body = word_table(
            row(
                cell("A", properties=bottom_border),
                cell("B", properties=bottom_border),
            ),
            row(cell("C"), cell("D")),
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_style",
                    table_index=1,
                    side="inside_horizontal",
                    expected_style="single",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_border_width",
                    table_index=1,
                    side="inside_horizontal",
                    expected_points=0.5,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_border_style",
                    table_index=1,
                    side="inside_horizontal",
                    expected_style="none",
                )
            )

    def test_caption_is_bound_to_adjacent_table(self) -> None:
        body = (
            word_table(row(cell("first")))
            + paragraph("ordinary text")
            + word_table(row(cell("second")))
            + paragraph("Table 2 Results")
        )
        with self.document(body) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_caption",
                    table_index=1,
                    expected_caption="Table 2 Results",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_caption",
                    table_index=2,
                    expected_caption="Table 2 Results",
                )
            )

    def test_numeric_table_sort(self) -> None:
        seed = self.document(
            word_table(row(cell("Value")), row(cell("30")), row(cell("2")), row(cell("10")))
        )
        body = word_table(
            row(cell("Value")),
            row(cell("2")),
            row(cell("10")),
            row(cell("30")),
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_sort",
                    seed=seed,
                    table_index=1,
                    column_index=1,
                    direction="ascending",
                )
            )


class CellSemanticsTests(TableRuleCase):

    def test_split_text_requires_every_contributing_run(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Arial"/><w:sz w:val="24"/>'
            '<w:b/></w:rPr><w:t>甲乙</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Arial"/><w:sz w:val="24"/>'
            '<w:b/></w:rPr><w:t>丙丁</w:t></w:r>'
        )
        body = word_table(row(cell(runs=runs)))
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_text_font",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    text="甲乙丙丁",
                    expected_font="Arial",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_text_font_size",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    text="甲乙丙丁",
                    expected_points=12,
                )
            )

        mixed = runs.replace(
            '<w:rFonts w:ascii="Arial" w:eastAsia="Arial"/><w:sz w:val="24"/'
            '><w:b/></w:rPr><w:t>丙丁',
            '<w:rFonts w:ascii="Courier New" w:eastAsia="Courier New"/><w:sz '
            'w:val="20"/></w:rPr><w:t>丙丁',
        )
        with self.document(word_table(row(cell(runs=mixed)))) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_text_font",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    text="甲乙丙丁",
                    expected_font="Arial",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_text_font_size",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    text="甲乙丙丁",
                    expected_points=12,
                )
            )

    def test_cell_fill_presence_requires_a_direct_non_auto_fill(self) -> None:
        body = word_table(
            row(
                cell("Filled", properties='<w:shd w:val="clear" w:fill="D9EAD3"/>'),
                cell("Auto", properties='<w:shd w:val="clear" w:fill="auto"/>'),
                cell("Plain"),
            )
        )
        with self.document(body) as doc:
            common = {"table_index": 1, "row_index": 1}
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_fill_presence",
                    **common,
                    column_index=1,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_fill_presence",
                    **common,
                    column_index=2,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_fill_presence",
                    **common,
                    column_index=3,
                    expected_present=False,
                )
            )

    def test_whole_cell_formatting_rejects_one_mismatched_run(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="22"/>'
            '<w:b/></w:rPr><w:t>A</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Courier New"/><w:sz w:val="24"/>'
            '</w:rPr><w:t>B</w:t></w:r>'
        )
        with self.document(word_table(row(cell(runs=runs)))) as doc:
            common = {"table_index": 1, "row_index": 1, "column_index": 1}
            self.assertFalse(
                self.check(doc, "word_table_cell_font", **common, expected_font="Arial")
            )
            self.assertFalse(
                self.check(doc, "word_table_cell_font_size", **common, expected_points=11)
            )
            self.assertFalse(self.check(doc, "word_table_cell_bold", **common))

    def test_a_text_box_in_the_cell_is_not_the_cells_text(self) -> None:
        """Cell formatting does not reach a text box anchored in the cell, in either of its copies."""
        box = '<w:p><w:r><w:t>Box note</w:t></w:r></w:p>'
        text_box = (
            '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
            'xmlns:v="urn:schemas-microsoft-com:vml"><mc:Choice Requires="wps"><w:drawing>'
            f"<wps:wsp><wps:txbx><w:txbxContent>{box}</w:txbxContent></wps:txbx></wps:wsp>"
            "</w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect><v:textbox>"
            f"<w:txbxContent>{box}</w:txbxContent></v:textbox></v:rect></w:pict></mc:Fallback>"
            "</mc:AlternateContent></w:r>"
        )
        runs = '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>Name</w:t></w:r>' + text_box
        with self.document(
            word_table(row(cell(runs=runs, paragraph_properties='<w:jc w:val="center"/>')))
        ) as doc:
            common = {"table_index": 1, "row_index": 1, "column_index": 1}
            self.assertTrue(self.check(doc, "word_table_cell_bold", **common))
            self.assertTrue(self.check(doc, "word_table_cell_font_size", **common, expected_points=14))
            self.assertTrue(
                self.check(doc, "word_table_cell_horizontal_alignment", **common, expected_alignment="center")
            )

    def test_cell_alignment_resolves_paragraph_style(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" '
            'w:styleId="Centered"><w:name w:val="Centered"/><w:pPr>'
            '<w:jc w:val="center"/></w:pPr></w:style></w:styles>'
        )
        body = word_table(
            row(cell("Styled", paragraph_properties='<w:pStyle w:val="Centered"/>'))
        )
        with self.document(body, styles=styles) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_horizontal_alignment",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    expected_alignment="center",
                )
            )

    def test_field_code_does_not_scan_visible_text_or_raw_markup(self) -> None:
        visible_only = word_table(row(cell("IF this is only visible text")))
        with self.document(visible_only) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_field_code",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    expected_code="IF",
                )
            )
        field = word_table(
            row(
                '<w:tc><w:p><w:fldSimple w:instr=" IF 1 = 1 TRUE FALSE ">'
                '<w:r><w:t>TRUE</w:t></w:r></w:fldSimple></w:p></w:tc>'
            )
        )
        with self.document(field) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_field_code",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    expected_code="IF",
                )
            )

    def test_merge_states_are_explicit(self) -> None:
        body = word_table(
            row(
                cell("start", properties='<w:gridSpan w:val="2"/>'),
                cell("top", properties='<w:vMerge w:val="restart"/>'),
            ),
            row(
                cell("a"),
                cell("b"),
                cell("continue", properties="<w:vMerge/>"),
            ),
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_grid_span",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    expected_span=2,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_vertical_merge",
                    table_index=1,
                    row_index=2,
                    column_index=3,
                    expected_state="continue",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_vertical_merge",
                    table_index=1,
                    row_index=1,
                    column_index=2,
                    expected_state="restart",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_merge_presence",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_merged_cell_exists",
                    merge_direction="horizontal",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_merged_cell_exists",
                    table_index=1,
                    merge_direction="vertical",
                )
            )

    def test_a_grid_span_that_overruns_the_table_columns_is_no_merge(self) -> None:
        grid = '<w:gridCol w:w="1134"/><w:gridCol w:w="1134"/>'
        # A span added beside cells that were never removed pushes the row past
        # the two-column grid, so the cell stays one column wide and Word shows
        # no merge there.
        overrun = word_table(
            row(cell("A", properties='<w:gridSpan w:val="2"/>'), cell("B")),
            row(cell("X"), cell("Y")),
            grid=grid,
        )
        with self.document(overrun) as doc:
            common = {"table_index": 1, "row_index": 1, "column_index": 1}
            self.assertFalse(self.check(doc, "word_table_cell_merge_presence", **common))
            self.assertFalse(
                self.check(doc, "word_table_merged_cell_exists", table_index=1, merge_direction="horizontal")
            )
        # Deleting the neighbour lets the span cover both columns: a real merge.
        merged = word_table(
            row(cell("A", properties='<w:gridSpan w:val="2"/>')),
            row(cell("X"), cell("Y")),
            grid=grid,
        )
        with self.document(merged) as doc:
            common = {"table_index": 1, "row_index": 1, "column_index": 1}
            self.assertTrue(self.check(doc, "word_table_cell_merge_presence", **common))
            self.assertTrue(
                self.check(doc, "word_table_merged_cell_exists", table_index=1, merge_direction="horizontal")
            )

    def test_missing_selector_never_satisfies_a_negative_property(self) -> None:
        with self.document(word_table(row(cell("A")))) as doc:
            common = {"table_index": 2, "row_index": 1, "column_index": 1}
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_grid_span",
                    **common,
                    expected_span=1,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_vertical_merge",
                    **common,
                    expected_state="none",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_numbering_present",
                    **common,
                    expected_present=False,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_merge_presence",
                    **common,
                    expected_present=False,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_cell_border_style",
                    **common,
                    side="left",
                    expected_style="none",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_table_border_style",
                    table_index=2,
                    side="left",
                    expected_style="none",
                )
            )

    def test_margin_falls_back_to_table_default(self) -> None:
        body = word_table(
            row(cell("A")),
            properties=(
                '<w:tblCellMar><w:left w:w="170" w:type="dxa"/>'
                '</w:tblCellMar>'
            ),
        )
        with self.document(body) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_table_cell_margin",
                    table_index=1,
                    row_index=1,
                    column_index=1,
                    side="left",
                    expected_cm=0.3,
                )
            )


class ContractTests(unittest.TestCase):
    def test_table_contracts_match_the_live_registry(self) -> None:
        catalog = load_rule_contract_catalog()
        live = {spec.name: spec for spec in table.RULE_SPECS}
        table_contracts = tuple(
            contract
            for contract in catalog.list("Word")
            if contract.implementation.source_file
            == "officerl_rules/word_rules/table.py"
        )
        contracts = {contract.name: contract for contract in table_contracts}
        self.assertEqual(len(live), 49)
        self.assertEqual(set(live), set(contracts))
        for name, spec in live.items():
            with self.subTest(name=name):
                contract = contracts[name]
                self.assertLessEqual(len(contract.params_schema["properties"]), 5)
                self.assertEqual(
                    contract.implementation.function,
                    spec.check_func.__name__,
                )
        self.assertEqual(
            len(rule_implementation_source_bundle(table_contracts)["rules"]),
            len(table_contracts),
        )

    def test_table_contract_fragments_follow_catalog_schema(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        validator = Draft202012Validator(schema)
        paths = (root / "taskgen/core/rule_contracts/contracts/word").glob(
            "table_*.json"
        )
        for path in sorted(paths):
            with self.subTest(path=path.name):
                self.assertEqual(
                    list(validator.iter_errors(json.loads(path.read_text()))),
                    [],
                )

class RowCantSplitTests(TableRuleCase):
    def doc(self) -> OpenXmlPackage:
        return self.document(
            word_table(
                row(cell("表头"), properties="<w:cantSplit/>"),
                row(cell("允许")),
                row(cell("显式允许"), properties='<w:cantSplit w:val="0"/>'),
            )
        )

    def test_the_flag_marks_the_row_that_may_not_break(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(doc, "word_table_row_cant_split", table_index=1, row_index=1)
        )
        self.assertFalse(
            self.check(doc, "word_table_row_cant_split", table_index=1, row_index=2)
        )

    def test_a_row_stating_nothing_may_break(self) -> None:
        doc = self.doc()
        for row_index in (2, 3):
            with self.subTest(row_index=row_index):
                self.assertTrue(
                    self.check(
                        doc,
                        "word_table_row_cant_split",
                        table_index=1,
                        row_index=row_index,
                        expected_present=False,
                    )
                )

    def test_a_row_outside_the_table_asserts_nothing(self) -> None:
        doc = self.doc()
        for expected in (True, False):
            with self.subTest(expected_present=expected):
                self.assertFalse(
                    self.check(
                        doc,
                        "word_table_row_cant_split",
                        table_index=1,
                        row_index=9,
                        expected_present=expected,
                    )
                )


class TableIndentTests(TableRuleCase):
    def test_the_indent_is_read_in_centimetres(self) -> None:
        doc = self.document(
            word_table(
                row(cell("甲")),
                properties='<w:tblInd w:w="1134" w:type="dxa"/>',
            ),
            settings=WORD_2013_SETTINGS,
        )
        self.assertTrue(
            self.check(
                doc, "word_table_indent", table_index=1, expected_indent_cm=2.0
            )
        )
        self.assertFalse(
            self.check(
                doc, "word_table_indent", table_index=1, expected_indent_cm=1.0
            )
        )

    def test_a_table_with_no_indent_sits_at_the_margin(self) -> None:
        doc = self.document(word_table(row(cell("甲"))))
        self.assertTrue(
            self.check(
                doc, "word_table_indent", table_index=1, expected_indent_cm=0
            )
        )
        self.assertFalse(
            self.check(
                doc, "word_table_indent", table_index=1, expected_indent_cm=2.0
            )
        )

    def test_an_indent_stored_in_another_unit_is_not_converted(self) -> None:
        doc = self.document(
            word_table(
                row(cell("甲")),
                properties='<w:tblInd w:w="500" w:type="pct"/>',
            )
        )
        self.assertFalse(
            self.check(
                doc, "word_table_indent", table_index=1, expected_indent_cm=0
            )
        )

    def test_the_comparison_can_be_a_bound(self) -> None:
        doc = self.document(
            word_table(
                row(cell("甲")),
                properties='<w:tblInd w:w="1134" w:type="dxa"/>',
            ),
            settings=WORD_2013_SETTINGS,
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_indent",
                table_index=1,
                expected_indent_cm=1.0,
                indent_comparison="greater_than",
            )
        )


class CellExistsTests(TableRuleCase):
    def test_a_present_cell_satisfies_the_positive_assertion(self) -> None:
        doc = self.document(word_table(row(cell("a"), cell("b"))))
        self.assertTrue(
            self.check(doc, "word_table_cell_exists", table_index=1, row_index=1, column_index=1)
        )

    def test_a_cell_merged_away_satisfies_the_negation_with_the_table_standing(self) -> None:
        # The second row has one physical cell (the first spans both columns),
        # so column 2 of row 2 is absent while the table is still there.
        doc = self.document(
            word_table(
                row(cell("a"), cell("b")),
                row(cell("c", properties='<w:gridSpan w:val="2"/>')),
            )
        )
        self.assertTrue(
            self.check(
                doc, "word_table_cell_exists", table_index=1, row_index=2, column_index=2, expected_exists=False
            )
        )

    def test_deleting_the_whole_table_does_not_satisfy_the_negation(self) -> None:
        # Removing the entire table is not merging a cell out of it: a missing
        # table is a missing table, so the negation must not pass.
        doc = self.document(paragraph("just a paragraph, no table"))
        self.assertFalse(
            self.check(
                doc, "word_table_cell_exists", table_index=1, row_index=1, column_index=3, expected_exists=False
            )
        )


class CellTextDirectionTests(TableRuleCase):
    def doc(self) -> OpenXmlPackage:
        return self.document(
            word_table(
                row(
                    cell("竖排", properties='<w:textDirection w:val="tbRlV"/>'),
                    cell("横排"),
                    cell("显式横排", properties='<w:textDirection w:val="lrTb"/>'),
                )
            )
        )

    def test_a_rotated_direction_reads_as_vertical(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_text_direction",
                table_index=1,
                row_index=1,
                column_index=1,
                expected_direction="vertical",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_table_cell_text_direction",
                table_index=1,
                row_index=1,
                column_index=1,
                expected_direction="horizontal",
            )
        )

    def test_a_cell_stating_no_direction_writes_across(self) -> None:
        doc = self.doc()
        for column in (2, 3):
            with self.subTest(column_index=column):
                self.assertTrue(
                    self.check(
                        doc,
                        "word_table_cell_text_direction",
                        table_index=1,
                        row_index=1,
                        column_index=column,
                        expected_direction="horizontal",
                    )
                )

    def test_an_illegal_direction_value_writes_across(self) -> None:
        # LibreOffice saves a cell written w:textDirection w:val="vert" (a
        # DrawingML spelling outside ST_TextDirection) back as "lrTb" and
        # shows the text across, so the illegal value cannot pass "vertical".
        doc = self.document(
            word_table(row(cell("斜", properties='<w:textDirection w:val="vert"/>')))
        )
        self.assertFalse(
            self.check(
                doc,
                "word_table_cell_text_direction",
                table_index=1,
                row_index=1,
                column_index=1,
                expected_direction="vertical",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_text_direction",
                table_index=1,
                row_index=1,
                column_index=1,
                expected_direction="horizontal",
            )
        )

    def test_a_direction_libreoffice_writes_across_is_untold(self) -> None:
        # Word writes a tbLrV or lrV cell downwards, LibreOffice across.
        for value in ("tbLrV", "lrV"):
            doc = self.document(word_table(row(cell("竖", properties=f'<w:textDirection w:val="{value}"/>'))))
            for direction in ("vertical", "horizontal"):
                with self.subTest(value=value, direction=direction):
                    self.assertFalse(
                        self.check(
                            doc,
                            "word_table_cell_text_direction",
                            table_index=1,
                            row_index=1,
                            column_index=1,
                            expected_direction=direction,
                        )
                    )

    def test_a_cell_outside_the_table_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.doc(),
                "word_table_cell_text_direction",
                table_index=1,
                row_index=1,
                column_index=9,
                expected_direction="horizontal",
            )
        )


class CaptionPositionTests(TableRuleCase):
    def doc(self, before: str, after: str) -> OpenXmlPackage:
        body = ""
        if before:
            body += paragraph(before)
        body += word_table(row(cell("甲")))
        if after:
            body += paragraph(after)
        return self.document(body)

    def test_a_caption_above_is_the_paragraph_before_the_table(self) -> None:
        doc = self.doc("表 1 销售汇总", "")
        self.assertTrue(
            self.check(
                doc,
                "word_table_caption_position",
                table_index=1,
                expected_caption="表 1 销售汇总",
                expected_position="above",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_table_caption_position",
                table_index=1,
                expected_caption="表 1 销售汇总",
                expected_position="below",
            )
        )

    def test_a_caption_below_is_the_paragraph_after_it(self) -> None:
        doc = self.doc("", "表 1 销售汇总")
        self.assertTrue(
            self.check(
                doc,
                "word_table_caption_position",
                table_index=1,
                expected_caption="表 1 销售汇总",
                expected_position="below",
            )
        )

    def test_only_the_immediately_adjacent_block_is_read(self) -> None:
        doc = self.document(
            paragraph("表 1 销售汇总")
            + paragraph("")
            + word_table(row(cell("甲")))
        )
        self.assertFalse(
            self.check(
                doc,
                "word_table_caption_position",
                table_index=1,
                expected_caption="表 1 销售汇总",
                expected_position="above",
            )
        )

    def test_markup_between_the_blocks_that_draws_nothing_is_passed_over(self) -> None:
        doc = self.document(
            paragraph("表 1 销售汇总")
            + '<w:bookmarkStart w:id="0" w:name="_Ref1"/><w:proofErr w:type="spellStart"/>'
            + word_table(row(cell("甲")))
            + '<w:bookmarkEnd w:id="0"/><w:permStart w:id="1" w:edGrp="everyone"/>'
            + paragraph("表 2 成本汇总")
        )
        for position, caption in (("above", "表 1 销售汇总"), ("below", "表 2 成本汇总")):
            with self.subTest(position=position):
                self.assertTrue(
                    self.check(
                        doc, "word_table_caption_position", table_index=1,
                        expected_caption=caption, expected_position=position,
                    )
                )
                self.assertTrue(
                    self.check(doc, "word_table_caption", table_index=1, expected_caption=caption)
                )

    def test_a_table_in_a_content_control_has_the_caption_beside_the_control(self) -> None:
        doc = self.document(
            paragraph("表 1 销售汇总")
            + "<w:sdt><w:sdtPr/><w:sdtContent>"
            + word_table(row(cell("甲")))
            + "</w:sdtContent></w:sdt>"
        )
        self.assertTrue(
            self.check(
                doc, "word_table_caption_position", table_index=1,
                expected_caption="表 1 销售汇总", expected_position="above",
            )
        )
        self.assertTrue(self.check(doc, "word_table_caption", table_index=1, expected_caption="表 1 销售汇总"))


def borders(tag: str, value: str, size: int = 4, color: str = "auto", *, sides=None) -> str:
    names = sides or ("top", "left", "bottom", "right", "insideH", "insideV")
    inner = "".join(
        f'<w:{name} w:val="{value}" w:sz="{size}" w:color="{color}"/>' for name in names
    )
    return f"<w:{tag}>{inner}</w:{tag}>"


TABLE_GRID_STYLES = (
    f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="TableGrid">'
    '<w:name w:val="Table Grid"/>'
    f'<w:tblPr>{borders("tblBorders", "single")}</w:tblPr></w:style></w:styles>'
)


class TableStyleReferenceTests(TableRuleCase):
    def test_an_id_styles_xml_does_not_define_is_no_style(self) -> None:
        for style_id in ("LightShadingAccent1", "Anything"):
            with self.subTest(style_id=style_id):
                doc = self.document(
                    word_table(
                        row(cell("A")),
                        properties=f'<w:tblStyle w:val="{style_id}"/>',
                    )
                )
                self.assertFalse(
                    self.check(doc, "word_table_style_presence", table_index=1)
                )
                self.assertTrue(
                    self.check(
                        doc,
                        "word_table_style_presence",
                        table_index=1,
                        expected_present=False,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "word_table_style",
                        table_index=1,
                        expected_style=style_id,
                    )
                )

    def test_a_style_negation_without_an_index_covers_every_table(self) -> None:
        styles = TABLE_GRID_STYLES.replace(
            "</w:styles>",
            '<w:style w:type="table" w:styleId="Plain"><w:name w:val="Plain"/></w:style></w:styles>',
        )

        def tables(*style_ids: str) -> str:
            return "".join(
                word_table(row(cell("A")), properties=f'<w:tblStyle w:val="{style_id}"/>') + paragraph("between")
                for style_id in style_ids
            )

        negation = dict(expected_style="Table Grid", style_comparison="not_equals")
        with self.document(tables("TableGrid", "Plain"), styles=styles) as doc:
            self.assertFalse(self.check(doc, "word_table_style", **negation))
            self.assertTrue(self.check(doc, "word_table_style", table_index=2, **negation))
            self.assertTrue(self.check(doc, "word_table_style", expected_style="Table Grid"))
        with self.document(tables("Plain", "Plain"), styles=styles) as doc:
            self.assertTrue(self.check(doc, "word_table_style", **negation))
        with self.document(paragraph("no table"), styles=styles) as doc:
            self.assertFalse(self.check(doc, "word_table_style", **negation))

    def test_a_defined_style_matches_by_id_and_name(self) -> None:
        doc = self.document(
            word_table(row(cell("A")), properties='<w:tblStyle w:val="TableGrid"/>'),
            styles=TABLE_GRID_STYLES,
        )
        self.assertTrue(self.check(doc, "word_table_style_presence", table_index=1))
        for expected in ("TableGrid", "Table Grid"):
            with self.subTest(expected=expected):
                self.assertTrue(
                    self.check(
                        doc, "word_table_style", table_index=1, expected_style=expected
                    )
                )


class TableBorderResolutionTests(TableRuleCase):
    ROWS = (row(cell("A"), cell("B")), row(cell("1"), cell("2")))

    def test_a_table_style_draws_the_borders_it_defines(self) -> None:
        doc = self.document(
            word_table(*self.ROWS, properties='<w:tblStyle w:val="TableGrid"/>'),
            styles=TABLE_GRID_STYLES,
        )
        common = {"table_index": 1, "side": "all"}
        self.assertTrue(
            self.check(doc, "word_table_border_style", **common, expected_style="single")
        )
        self.assertFalse(
            self.check(doc, "word_table_border_style", **common, expected_style="none")
        )
        self.assertTrue(
            self.check(doc, "word_table_border_width", **common, expected_points=0.5)
        )
        self.assertTrue(
            self.check(doc, "word_table_border_color", **common, expected_color="#000000")
        )

    def test_cell_borders_override_the_table_borders_they_sit_on(self) -> None:
        nil = borders("tcBorders", "nil", sides=("top", "left", "bottom", "right"))
        rows = (
            row(cell("A", properties=nil), cell("B", properties=nil)),
            row(cell("1", properties=nil), cell("2", properties=nil)),
        )
        doc = self.document(
            word_table(*rows, properties=borders("tblBorders", "single", 12, "2F75B5"))
        )
        common = {"table_index": 1, "side": "all"}
        self.assertFalse(
            self.check(doc, "word_table_border_style", **common, expected_style="single")
        )
        self.assertTrue(
            self.check(doc, "word_table_border_style", **common, expected_style="none")
        )
        self.assertFalse(
            self.check(doc, "word_table_border_width", **common, expected_points=1.5)
        )
        self.assertFalse(
            self.check(doc, "word_table_border_color", **common, expected_color="#2F75B5")
        )

    def test_a_conditional_format_draws_under_its_own_row(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Header">'
            '<w:name w:val="Header"/><w:tblStylePr w:type="firstRow"><w:tcPr>'
            '<w:tcBorders><w:bottom w:val="double" w:sz="6" w:color="000000"/></w:tcBorders>'
            "</w:tcPr></w:tblStylePr></w:style></w:styles>"
        )
        properties = '<w:tblStyle w:val="Header"/><w:tblLook w:firstRow="1" w:noHBand="1"/>'
        doc = self.document(word_table(*self.ROWS, properties=properties), styles=styles)
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_border_style",
                table_index=1,
                row_index=1,
                column_index=1,
                side="bottom",
                expected_style="double",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_border_style",
                table_index=1,
                side="inside_horizontal",
                expected_style="double",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_border_style",
                table_index=1,
                side="bottom",
                expected_style="none",
            )
        )

    def test_a_cell_side_under_a_drawn_inside_line_is_not_borderless(self) -> None:
        doc = self.document(
            word_table(
                *self.ROWS,
                properties=(
                    '<w:tblBorders><w:insideH w:val="single" w:sz="12" '
                    'w:color="000000"/></w:tblBorders>'
                ),
            )
        )
        common = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "bottom"}
        self.assertFalse(
            self.check(doc, "word_table_cell_border_style", **common, expected_style="none")
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_border_style", **common, expected_style="single")
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_border_width", **common, expected_points=1.5)
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_border_style",
                table_index=1,
                row_index=1,
                column_index=1,
                side="top",
                expected_style="none",
            )
        )

    def test_a_border_colour_that_is_not_its_theme_colours_cache_is_no_one_colour(self) -> None:
        # Word paints the theme colour (C55A11), LibreOffice the plain w:color.
        stale = (
            '<w:tcBorders><w:right w:val="single" w:sz="8" w:color="2F75B5" '
            'w:themeColor="accent2" w:themeShade="BF"/></w:tcBorders>'
        )
        doc = self.document(
            word_table(row(cell("a"), cell("b", properties=stale))),
            theme=True,
        )
        common = {"table_index": 1, "row_index": 1, "column_index": 2, "side": "right"}
        for color in ("#2F75B5", "#C55A11"):
            self.assertFalse(
                self.check(doc, "word_table_cell_border_color", **common, expected_color=color)
            )
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **common, expected_style="single"))
        cached = stale.replace("2F75B5", "C55A11")
        doc = self.document(
            word_table(row(cell("a"), cell("b", properties=cached))),
            theme=True,
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_border_color", **common, expected_color="#C55A11")
        )

    def test_a_theme_colour_asked_for_by_name_is_read_as_its_theme_hex(self) -> None:
        themed = (
            '<w:tcBorders><w:right w:val="single" w:sz="8" w:color="ED7D31" '
            'w:themeColor="accent2"/></w:tcBorders>'
        )
        doc = self.document(
            word_table(row(cell("a"), cell("b", properties=themed))),
            theme=True,
        )
        common = {"table_index": 1, "row_index": 1, "column_index": 2, "side": "right"}
        self.assertTrue(
            self.check(doc, "word_table_cell_border_color", **common, expected_color="accent2")
        )
        self.assertFalse(
            self.check(doc, "word_table_cell_border_color", **common, expected_color="accent1")
        )

    def test_a_cell_width_not_in_twips_is_no_length(self) -> None:
        for kind in ("pct", "auto"):
            with self.subTest(kind=kind):
                doc = self.document(
                    word_table(
                        row(cell("a", properties=f'<w:tcW w:w="2835" w:type="{kind}"/>'))
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "word_table_cell_width",
                        table_index=1,
                        row_index=1,
                        column_index=1,
                        expected_width_cm=5.0,
                    )
                )
        doc = self.document(word_table(row(cell("a", properties='<w:tcW w:w="2835"/>'))))
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_width",
                table_index=1,
                row_index=1,
                column_index=1,
                expected_width_cm=5.0,
            )
        )

    def test_an_automatic_border_colour_is_black(self) -> None:
        doc = self.document(
            word_table(row(cell("a")), properties=borders("tblBorders", "single"))
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_border_color",
                table_index=1,
                side="outside",
                expected_color="#000000",
            )
        )


class ColumnWidthTests(TableRuleCase):
    @staticmethod
    def width(twips: int) -> str:
        return f'<w:tcW w:w="{twips}" w:type="dxa"/>'

    def table(self, widths: tuple[int, ...], grid: tuple[int, ...]) -> str:
        cells = [cell(str(index), properties=self.width(value)) for index, value in enumerate(widths)]
        return word_table(
            row(*cells),
            row(*cells),
            grid="".join(f'<w:gridCol w:w="{value}"/>' for value in grid),
        )

    def column_is(self, doc: OpenXmlPackage, column_index: int, twips: int) -> bool:
        return self.check(
            doc, "word_table_column_width", table_index=1, column_index=column_index, expected_width_cm=twips / 567
        )

    def cell_is(self, doc: OpenXmlPackage, column_index: int, twips: int) -> bool:
        return self.check(
            doc, "word_table_cell_width", table_index=1, row_index=1, column_index=column_index, expected_width_cm=twips / 567
        )

    def test_a_width_the_cells_and_the_grid_disagree_on_cannot_be_told(self) -> None:
        # Word lays the column out at the cells' tcW, LibreOffice at the grid's width, and saves the grid's.
        disagreeing = self.document(self.table((2000, 2000, 1701), (2000, 2000, 1994)))
        for twips in (1701, 1994):
            self.assertFalse(self.column_is(disagreeing, 3, twips))
            self.assertFalse(self.cell_is(disagreeing, 3, twips))
        self.assertTrue(self.column_is(disagreeing, 1, 2000))
        self.assertTrue(self.cell_is(disagreeing, 1, 2000))
        agreeing = self.document(self.table((2000, 2000, 3685), (2000, 2000, 3685)))
        self.assertTrue(self.column_is(agreeing, 3, 3685))
        self.assertTrue(self.cell_is(agreeing, 3, 3685))

    def test_a_column_keeps_its_width_across_libreoffice_saves(self) -> None:
        # LibreOffice saves a 6.5 cm column a twip narrower each time: 3685, then 3684, then 3683.
        twice_saved = self.document(self.table((2000, 3683), (2000, 3683)))
        self.assertTrue(
            self.check(twice_saved, "word_table_column_width", table_index=1, column_index=2, expected_width_cm=6.5)
        )
        narrower = self.document(self.table((2000, 3681), (2000, 3681)))
        self.assertFalse(
            self.check(narrower, "word_table_column_width", table_index=1, column_index=2, expected_width_cm=6.5)
        )
        # The cells and the grid still have to agree within two twips.
        disagreeing = self.document(self.table((2000, 3685), (2000, 3682)))
        self.assertFalse(
            self.check(disagreeing, "word_table_column_width", table_index=1, column_index=2, expected_width_cm=6.5)
        )

    def test_the_grid_stands_in_for_a_cell_width_not_in_twips(self) -> None:
        doc = self.document(
            word_table(
                row(cell("a", properties='<w:tcW w:w="0" w:type="auto"/>'), cell("b")),
                grid='<w:gridCol w:w="2835"/><w:gridCol w:w="1417"/>',
            )
        )
        self.assertTrue(self.cell_is(doc, 1, 2835))
        self.assertTrue(self.cell_is(doc, 2, 1417))

    def test_equal_columns_reads_the_laid_out_widths(self) -> None:
        unequal = self.document(self.table((1000, 5000), (1000, 5000)))
        self.assertFalse(self.check(unequal, "word_table_equal_columns", table_index=1))
        equal = self.document(self.table((3000, 3000), (3000, 3000)))
        self.assertTrue(self.check(equal, "word_table_equal_columns", table_index=1))
        untold = self.document(self.table((3000, 3000), (1000, 5000)))
        self.assertFalse(self.check(untold, "word_table_equal_columns", table_index=1))


class TableSortTests(TableRuleCase):
    HEADER = row(cell("Name"), cell("Score"))

    def scores(self, *pairs: tuple[str, str]) -> OpenXmlPackage:
        return self.document(
            word_table(self.HEADER, *(row(cell(name), cell(score)) for name, score in pairs))
        )

    def sorted_by_score(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None) -> bool:
        return self.check(
            doc,
            "word_table_sort",
            seed=seed,
            table_index=1,
            column_index=2,
            direction="descending",
        )

    def test_the_rows_move_together(self) -> None:
        seed = self.scores(("Ann", "30"), ("Bob", "90"), ("Cy", "60"))
        column_only = self.scores(("Ann", "90"), ("Bob", "60"), ("Cy", "30"))
        self.assertFalse(self.sorted_by_score(column_only, seed))
        sorted_rows = self.scores(("Bob", "90"), ("Cy", "60"), ("Ann", "30"))
        self.assertTrue(self.sorted_by_score(sorted_rows, seed))
        self.assertFalse(self.sorted_by_score(sorted_rows, None))

    def by_column(self, doc: OpenXmlPackage, seed: OpenXmlPackage, column: int, direction: str = "ascending") -> bool:
        return self.check(doc, "word_table_sort", seed=seed, table_index=1, column_index=column, direction=direction)

    def test_chinese_text_sorts_by_pinyin_and_dates_by_date(self) -> None:
        seed = self.scores(("张三", "2024年3月5日"), ("李四", "2023/12/1"), ("阿明", "2024-01-20"))
        by_pinyin = self.scores(("阿明", "2024-01-20"), ("李四", "2023/12/1"), ("张三", "2024年3月5日"))
        self.assertTrue(self.by_column(by_pinyin, seed, 1))
        # 张 李 阿 is LibreOffice's radical-and-stroke order outside a Chinese locale; 李 张 阿 is no order at all.
        self.assertTrue(self.by_column(seed, seed, 1))
        mixed = self.scores(("李四", "2023/12/1"), ("张三", "2024年3月5日"), ("阿明", "2024-01-20"))
        self.assertFalse(self.by_column(mixed, seed, 1))
        by_date = self.scores(("李四", "2023/12/1"), ("阿明", "2024-01-20"), ("张三", "2024年3月5日"))
        self.assertTrue(self.by_column(by_date, seed, 2))
        self.assertFalse(self.by_column(by_pinyin, seed, 2))

    def test_text_sorts_in_the_applications_collations(self) -> None:
        # 璐 is a level-2 hanzi, which GB18030 byte order puts after 张 although its pinyin (lu) comes before zhang.
        seed = self.scores(("张三", "1"), ("璐璐", "2"), ("李四", "3"))
        by_pinyin = self.scores(("李四", "3"), ("璐璐", "2"), ("张三", "1"))
        self.assertTrue(self.by_column(by_pinyin, seed, 1))
        self.assertFalse(self.by_column(self.scores(("李四", "3"), ("张三", "1"), ("璐璐", "2")), seed, 1))
        # An accented letter sorts among its plain letters, not after z.
        latin_seed = self.scores(("Zoe", "1"), ("Émile", "2"), ("Adam", "3"))
        self.assertTrue(self.by_column(self.scores(("Adam", "3"), ("Émile", "2"), ("Zoe", "1")), latin_seed, 1))
        self.assertFalse(self.by_column(self.scores(("Adam", "3"), ("Zoe", "1"), ("Émile", "2")), latin_seed, 1))

    def test_rows_are_keyed_by_the_text_they_show(self) -> None:
        def link(letter: str) -> str:
            return (
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://example.com/{letter}" </w:instrText></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{letter}</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            )

        deleted = '<w:del w:id="1" w:author="a"><w:r><w:delText>Yves</w:delText></w:r></w:del>'
        seed = self.document(
            word_table(
                self.HEADER,
                row(cell("Ann"), cell(runs=link("A"))),
                row(cell(runs=deleted + "<w:r><w:t>Bob</w:t></w:r>"), cell(runs=link("B"))),
            )
        )
        # LibreOffice rewrites the field as w:hyperlink and keeps the deletion out of the text shown.
        rewritten = self.document(
            word_table(
                self.HEADER,
                row(cell("Bob"), cell(runs='<w:hyperlink r:id="rId9"><w:r><w:t>B</w:t></w:r></w:hyperlink>')),
                row(cell("Ann"), cell(runs='<w:hyperlink r:id="rId8"><w:r><w:t>A</w:t></w:r></w:hyperlink>')),
            ).replace("<w:tbl>", '<w:tbl xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">', 1)
        )
        self.assertTrue(self.by_column(rewritten, seed, 2, "descending"))
        self.assertTrue(self.by_column(rewritten, seed, 1, "descending"))

    def test_a_dropped_row_is_not_a_sort(self) -> None:
        seed = self.scores(("Ann", "30"), ("Bob", "90"), ("Cy", "60"))
        dropped = self.scores(("Bob", "90"), ("Ann", "30"))
        self.assertFalse(self.sorted_by_score(dropped, seed))

    def test_formatted_numbers_sort_by_value(self) -> None:
        seed = self.scores(("Cy", "80"), ("Ann", "1,200"), ("Bob", "950"))
        numeric = self.scores(("Ann", "1,200"), ("Bob", "950"), ("Cy", "80"))
        self.assertTrue(self.sorted_by_score(numeric, seed))
        textual = self.scores(("Bob", "950"), ("Cy", "80"), ("Ann", "1,200"))
        self.assertFalse(self.sorted_by_score(textual, seed))
        money = self.scores(("Ann", "$1,200"), ("Bob", "$950.50"), ("Cy", "12%"))
        self.assertTrue(
            self.sorted_by_score(money, self.scores(("Cy", "12%"), ("Bob", "$950.50"), ("Ann", "$1,200")))
        )

    def test_a_space_sorts_before_any_letter(self) -> None:
        seed = self.scores(("Lin Bo", "1"), ("Newark", "2"), ("Li Na", "3"), ("New York", "4"), ("Lim Ah", "5"))
        spaced = self.scores(("Li Na", "3"), ("Lim Ah", "5"), ("Lin Bo", "1"), ("New York", "4"), ("Newark", "2"))
        self.assertTrue(self.by_column(spaced, seed, 1))
        squeezed = self.scores(("Lim Ah", "5"), ("Li Na", "3"), ("Lin Bo", "1"), ("Newark", "2"), ("New York", "4"))
        self.assertFalse(self.by_column(squeezed, seed, 1))

    def test_numbers_with_one_unit_sort_by_the_number(self) -> None:
        seed = self.scores(("A", "10 kg"), ("B", "9 kg"), ("C", "100 kg"), ("D", "25kg"))
        numeric = self.scores(("B", "9 kg"), ("A", "10 kg"), ("D", "25kg"), ("C", "100 kg"))
        self.assertTrue(self.by_column(numeric, seed, 2))
        textual = self.scores(("A", "10 kg"), ("C", "100 kg"), ("D", "25kg"), ("B", "9 kg"))
        self.assertFalse(self.by_column(textual, seed, 2))
        mixed_seed = self.scores(("A", "10 kg"), ("B", "9 g"))
        self.assertFalse(self.by_column(self.scores(("B", "9 g"), ("A", "10 kg")), mixed_seed, 2))
        self.assertTrue(self.by_column(mixed_seed, mixed_seed, 2))

    def test_times_and_year_last_dates_sort_by_when(self) -> None:
        seed = self.scores(("A", "14:00"), ("B", "9:00"), ("C", "10:30"))
        self.assertTrue(self.by_column(self.scores(("B", "9:00"), ("C", "10:30"), ("A", "14:00")), seed, 2))
        self.assertFalse(self.by_column(self.scores(("C", "10:30"), ("A", "14:00"), ("B", "9:00")), seed, 2))
        us_seed = self.scores(("A", "01/15/2024"), ("B", "12/01/2022"), ("C", "02/03/2023"))
        chronological = self.scores(("B", "12/01/2022"), ("C", "02/03/2023"), ("A", "01/15/2024"))
        self.assertTrue(self.by_column(chronological, us_seed, 2))
        self.assertFalse(self.by_column(self.scores(("A", "01/15/2024"), ("C", "02/03/2023"), ("B", "12/01/2022")), us_seed, 2))
        # Every value reads month first and day first, so an order by either reading is a sort by date.
        either_seed = self.scores(("A", "03.04.2024"), ("B", "05.02.2024"))
        self.assertTrue(self.by_column(self.scores(("A", "03.04.2024"), ("B", "05.02.2024")), either_seed, 2))
        self.assertTrue(self.by_column(self.scores(("B", "05.02.2024"), ("A", "03.04.2024")), either_seed, 2))
        named_seed = self.scores(("A", "April 1, 2024"), ("B", "March 5, 2023"), ("C", "January 9, 2024"))
        by_date = self.scores(("B", "March 5, 2023"), ("C", "January 9, 2024"), ("A", "April 1, 2024"))
        self.assertTrue(self.by_column(by_date, named_seed, 2))
        by_text = self.scores(("A", "April 1, 2024"), ("C", "January 9, 2024"), ("B", "March 5, 2023"))
        self.assertFalse(self.by_column(by_text, named_seed, 2))


class TableFillTests(TableRuleCase):
    def fill(self, shading: str, *, theme: bool = False) -> OpenXmlPackage:
        return self.document(
            word_table(row(cell("Head", properties=shading), cell("B"))),
            theme=theme,
        )

    def test_a_fill_that_is_not_its_theme_colours_cache_cannot_be_told(self) -> None:
        # Word paints the theme fill (E2EFD9), LibreOffice the plain w:fill.
        stale = '<w:shd w:val="clear" w:color="auto" w:fill="2F75B5" w:themeFill="accent6" w:themeFillTint="33"/>'
        doc = self.fill(stale, theme=True)
        common = {"table_index": 1, "row_index": 1, "column_index": 1}
        for color in ("#2F75B5", "#E2EFD9"):
            self.assertFalse(
                self.check(doc, "word_table_cell_fill", **common, expected_color=color)
            )
        doc = self.fill(stale.replace("2F75B5", "E2EFD9"), theme=True)
        self.assertTrue(
            self.check(doc, "word_table_cell_fill", **common, expected_color="#E2EFD9")
        )

    def test_a_solid_pattern_paints_the_pattern_colour(self) -> None:
        doc = self.fill('<w:shd w:val="solid" w:color="auto" w:fill="2F75B5"/>')
        common = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertFalse(
            self.check(doc, "word_table_cell_fill", **common, expected_color="#2F75B5")
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_fill", **common, expected_color="#000000")
        )
        solid_table = self.document(
            word_table(
                row(cell("A"), cell("B")),
                properties='<w:shd w:val="solid" w:color="000000" w:fill="D9EAF7"/>',
            )
        )
        self.assertFalse(
            self.check(solid_table, "word_table_fill", table_index=1, expected_color="#D9EAF7")
        )

    def test_a_shading_pattern_shows_both_its_colours_and_nil_shows_none(self) -> None:
        common = {"table_index": 1, "row_index": 1, "column_index": 1}
        patterned = self.fill('<w:shd w:val="pct25" w:color="C00000" w:fill="D9EAF7"/>')
        for color in ("#D9EAF7", "#C00000"):
            with self.subTest(color=color):
                self.assertTrue(
                    self.check(patterned, "word_table_cell_fill", **common, expected_color=color)
                )
        clear = self.fill('<w:shd w:val="clear" w:color="C00000" w:fill="auto"/>')
        self.assertFalse(
            self.check(clear, "word_table_cell_fill", **common, expected_color="#C00000")
        )
        removed = self.fill('<w:shd w:val="nil" w:color="auto" w:fill="D9EAF7"/>')
        self.assertFalse(
            self.check(removed, "word_table_cell_fill", **common, expected_color="#D9EAF7")
        )
        self.assertTrue(
            self.check(removed, "word_table_cell_fill_presence", **common, expected_present=False)
        )

    def test_a_shading_without_a_pattern_is_drawn_clear(self) -> None:
        common = {"table_index": 1, "row_index": 1, "column_index": 1}
        unstated = self.fill('<w:shd w:fill="2F75B5"/>')
        self.assertTrue(
            self.check(unstated, "word_table_cell_fill", **common, expected_color="#2F75B5")
        )
        for pattern in ('w:val=""', 'w:val="speckled"'):
            with self.subTest(pattern=pattern):
                invalid = self.fill(f'<w:shd {pattern} w:fill="2F75B5"/>')
                self.assertFalse(
                    self.check(invalid, "word_table_cell_fill", **common, expected_color="#2F75B5")
                )
                self.assertTrue(
                    self.check(invalid, "word_table_cell_fill_presence", **common, expected_present=False)
                )
        column_kept = self.document(
            word_table(
                row(cell("A", properties='<w:shd w:fill="E7EEF5"/>'), cell("B")),
                properties='<w:shd w:fill="2F75B5"/>',
            )
        )
        self.assertFalse(
            self.check(column_kept, "word_table_fill", table_index=1, expected_color="#2F75B5")
        )

    def test_a_table_shaded_cell_by_cell_is_filled(self) -> None:
        shading = '<w:shd w:val="clear" w:color="auto" w:fill="D9EAF7"/>'
        every_cell = self.document(
            word_table(
                row(cell("A", properties=shading), cell("B", properties=shading)),
                row(cell("1", properties=shading), cell("2", properties=shading)),
            )
        )
        self.assertTrue(
            self.check(every_cell, "word_table_fill", table_index=1, expected_color="#D9EAF7")
        )
        one_cell = self.document(
            word_table(
                row(cell("A", properties=shading), cell("B")),
                row(cell("1", properties=shading), cell("2", properties=shading)),
            )
        )
        self.assertFalse(
            self.check(one_cell, "word_table_fill", table_index=1, expected_color="#D9EAF7")
        )

    def test_shading_stated_for_the_table_cannot_be_told(self) -> None:
        # Word paints it behind the cells; LibreOffice draws no fill from it and drops it when it saves.
        shading = '<w:shd w:val="clear" w:color="auto" w:fill="D9EAF7"/>'
        cell_two = {"table_index": 1, "row_index": 1, "column_index": 2}
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Shaded">'
            f'<w:name w:val="Shaded"/><w:tblPr>{shading}</w:tblPr></w:style></w:styles>'
        )
        for name, body, style_part in (
            ("table", word_table(row(cell("A"), cell("B")), properties=shading), ""),
            ("row exceptions", word_table(f"<w:tr><w:tblPrEx>{shading}</w:tblPrEx>{cell('A')}{cell('B')}</w:tr>"), ""),
            ("table style", word_table(row(cell("A"), cell("B")), properties='<w:tblStyle w:val="Shaded"/>'), styles),
        ):
            with self.subTest(source=name):
                doc = self.document(body, styles=style_part)
                self.assertFalse(self.check(doc, "word_table_fill", table_index=1, expected_color="#D9EAF7"))
                self.assertFalse(self.check(doc, "word_table_cell_fill", **cell_two, expected_color="#D9EAF7"))
                for present in (True, False):
                    self.assertFalse(
                        self.check(doc, "word_table_cell_fill_presence", **cell_two, expected_present=present)
                    )
        covered = self.document(
            word_table(row(cell("A", properties=shading), cell("B")), properties='<w:shd w:val="clear" w:fill="2F75B5"/>')
        )
        self.assertTrue(
            self.check(covered, "word_table_cell_fill", table_index=1, row_index=1, column_index=1, expected_color="#D9EAF7")
        )

    def test_a_table_style_fills_its_header_row(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Banded">'
            '<w:name w:val="Banded"/><w:tblStylePr w:type="firstRow"><w:tcPr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr>'
            "</w:tblStylePr></w:style></w:styles>"
        )
        doc = self.document(
            word_table(
                row(cell("Head"), cell("Er")),
                row(cell("1"), cell("2")),
                properties='<w:tblStyle w:val="Banded"/><w:tblLook w:firstRow="1"/>',
            ),
            styles=styles,
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_fill",
                table_index=1,
                row_index=1,
                column_index=2,
                expected_color="#4472C4",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_fill_presence",
                table_index=1,
                row_index=2,
                column_index=1,
                expected_present=False,
            )
        )


class CellIndentUnitTests(TableRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>'
    )

    def indent(self, ind: str, side: str, expected_cm: float, *, styles: str = "") -> bool:
        doc = self.document(
            word_table(row(cell("x"), cell("备注说明", paragraph_properties=ind))),
            styles=styles,
        )
        return self.check(
            doc,
            "word_table_cell_indent",
            table_index=1,
            row_index=1,
            column_index=2,
            side=side,
            expected_cm=expected_cm,
        )

    def test_a_character_indent_overrides_the_twips_beside_it(self) -> None:
        stale_left = '<w:ind w:leftChars="200" w:left="482"/>'
        self.assertFalse(self.indent(stale_left, "left", 0.85))
        self.assertTrue(self.indent(stale_left, "left", 0.71))
        self.assertTrue(self.indent(stale_left, "left", 0.85, styles=self.STYLES))
        first_line = '<w:ind w:firstLineChars="200" w:firstLine="0"/>'
        self.assertFalse(self.indent(first_line, "first_line", 0.0))
        self.assertTrue(self.indent(first_line, "first_line", 0.85, styles=self.STYLES))

    def test_a_zero_character_indent_leaves_the_twips_in_force(self) -> None:
        self.assertTrue(self.indent('<w:ind w:leftChars="0" w:left="482"/>', "left", 0.85))

    def test_a_direct_hanging_indent_suppresses_the_style_first_line(self) -> None:
        # The style indents the first line (567 twips, 1 cm); the cell paragraph's
        # own hanging indent (284 twips, 0.5 cm) overrides that one slot, so Word
        # shows a hanging indent and not the style's first-line indent.
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="CellBody">'
            '<w:name w:val="Cell Body"/><w:pPr><w:ind w:firstLine="567"/></w:pPr>'
            "</w:style></w:styles>"
        )
        doc = self.document(
            word_table(
                row(
                    cell("x"),
                    cell("备注说明", paragraph_properties='<w:pStyle w:val="CellBody"/><w:ind w:hanging="284"/>'),
                )
            ),
            styles=styles,
        )
        common = {"table_index": 1, "row_index": 1, "column_index": 2}
        self.assertTrue(self.check(doc, "word_table_cell_indent", **common, side="hanging", expected_cm=0.5))
        self.assertTrue(self.check(doc, "word_table_cell_indent", **common, side="first_line", expected_cm=-0.5))
        self.assertFalse(self.check(doc, "word_table_cell_indent", **common, side="first_line", expected_cm=1.0))


class VerticalMergeTests(TableRuleCase):
    def test_a_restart_with_nothing_continuing_it_merges_nothing(self) -> None:
        doc = self.document(
            word_table(
                row(cell("Region", properties='<w:vMerge w:val="restart"/>'), cell("Q1")),
                row(cell("North"), cell("Q2")),
            )
        )
        common = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertFalse(self.check(doc, "word_table_cell_merge_presence", **common))
        self.assertFalse(
            self.check(doc, "word_table_cell_vertical_merge", **common, expected_state="restart")
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_vertical_merge", **common, expected_state="none")
        )
        self.assertFalse(
            self.check(doc, "word_table_merged_cell_exists", table_index=1, merge_direction="vertical")
        )

    def test_a_restart_and_its_continuation_merge(self) -> None:
        doc = self.document(
            word_table(
                row(cell("Region", properties='<w:vMerge w:val="restart"/>'), cell("Q1")),
                row(cell(properties="<w:vMerge/>"), cell("Q2")),
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_table_cell_merge_presence",
                table_index=1,
                row_index=2,
                column_index=1,
            )
        )
        self.assertTrue(
            self.check(doc, "word_table_merged_cell_exists", table_index=1, merge_direction="vertical")
        )


class CellFieldCodeTests(TableRuleCase):
    @staticmethod
    def field(instruction: str) -> str:
        return (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )

    def holds(self, instruction: str, expected: str) -> bool:
        doc = self.document(word_table(row(cell(runs=self.field(instruction)))))
        return self.check(
            doc,
            "word_table_cell_field_code",
            table_index=1,
            row_index=1,
            column_index=1,
            expected_code=expected,
        )

    def test_a_name_inside_a_longer_field_name_is_not_that_field(self) -> None:
        for instruction in ("NUMPAGES", "PAGEREF _Toc1 \\h", "SECTIONPAGES"):
            with self.subTest(instruction=instruction):
                self.assertFalse(self.holds(instruction, "PAGE"))
        self.assertTrue(self.holds("PAGE \\* MERGEFORMAT", "PAGE"))

    def test_expressions_match_whatever_their_spacing(self) -> None:
        self.assertTrue(self.holds("= SUM(ABOVE)", "=SUM(ABOVE)"))
        self.assertTrue(self.holds("=SUM(ABOVE)", "SUM(ABOVE)"))
        self.assertTrue(self.holds('=SUM(ABOVE) \\# "0.00"', "=SUM(ABOVE)"))
        self.assertFalse(self.holds("=SUM(LEFT)", "SUM(ABOVE)"))

    def test_a_longer_formula_is_another_formula(self) -> None:
        for instruction in ("=SUM(ABOVE)*2", "=SUM(ABOVE)+SUM(LEFT)"):
            with self.subTest(instruction=instruction):
                self.assertFalse(self.holds(instruction, "=SUM(ABOVE)"))

    def test_a_stated_switch_has_to_be_carried(self) -> None:
        self.assertTrue(self.holds('DATE \\@ "yyyy-MM-dd"', 'DATE \\@ "yyyy-MM-dd"'))
        self.assertFalse(self.holds('DATE \\@ "yyyy"', 'DATE \\@ "yyyy-MM-dd"'))

    def test_a_label_the_instruction_carries_is_one_of_its_arguments(self) -> None:
        self.assertTrue(self.holds("SEQ Record \\* ARABIC", "Record"))
        self.assertTrue(self.holds("SEQ Record \\* ARABIC", "record"))
        self.assertTrue(self.holds("SEQ Record \\* ARABIC", "SEQ Record"))
        self.assertTrue(self.holds('MERGEFIELD "First Name"', "First Name"))
        self.assertFalse(self.holds("SEQ Records \\* ARABIC", "Record"))
        self.assertFalse(self.holds("SEQ Record \\* ARABIC", "ARABIC"))
        self.assertFalse(self.holds("SEQ Record \\* ARABIC", "Rec"))
        for instruction in ("REF PAGE \\h", "SEQ PAGE", "PAGEREF PAGE"):
            with self.subTest(instruction=instruction):
                self.assertFalse(self.holds(instruction, "PAGE"))


class LegacyTableEncodingTests(TableRuleCase):
    def test_the_hex_table_look_is_read_where_no_switch_is_named(self) -> None:
        doc = self.document(
            word_table(row(cell("A")), properties='<w:tblLook w:val="0020"/>')
        )
        self.assertTrue(
            self.check(doc, "word_table_look", table_index=1, option="first_row")
        )
        self.assertFalse(
            self.check(doc, "word_table_look", table_index=1, option="last_row")
        )
        # A switch spelled so that Word and LibreOffice read it apart cannot be read either way.
        for spelling in ("yes", "TRUE", " 1"):
            invalid = self.document(
                word_table(row(cell("A")), properties=f'<w:tblLook w:firstRow="{spelling}"/>')
            )
            for expected in (True, False):
                with self.subTest(spelling=spelling, expected_enabled=expected):
                    rule = RuleDefinition(
                        "word_table_look",
                        {"table_index": 1, "option": "first_row", "expected_enabled": expected},
                        id="test",
                        error_message="test",
                    )
                    result = evaluate_rule("Word", invalid, rule, ScoreContext(self._temporary.name, {}))
                    self.assertFalse(result.passed)
                    self.assertEqual(result.error_code, "unreadable")
        spelled = self.document(word_table(row(cell("A")), properties='<w:tblLook w:firstRow="True" w:lastRow="off"/>'))
        self.assertTrue(self.check(spelled, "word_table_look", table_index=1, option="first_row"))
        self.assertFalse(self.check(spelled, "word_table_look", table_index=1, option="last_row"))

    def test_a_percentage_width_may_carry_its_sign(self) -> None:
        doc = self.document(
            word_table(row(cell("A")), properties='<w:tblW w:w="100%" w:type="pct"/>')
        )
        self.assertTrue(
            self.check(doc, "word_table_width", table_index=1, expected_width=100, unit="percent")
        )

    def test_an_automatic_row_height_states_no_height(self) -> None:
        doc = self.document(
            word_table(
                row(cell("A"), properties='<w:trHeight w:val="680" w:hRule="auto"/>'),
                row(cell("B"), properties='<w:trHeight w:val="680"/>'),
            )
        )
        self.assertFalse(
            self.check(doc, "word_table_row_height", table_index=1, row_index=1, expected_height_cm=1.2)
        )
        self.assertTrue(
            self.check(doc, "word_table_row_height", table_index=1, row_index=2, expected_height_cm=1.2)
        )


class LibreOfficeResaveTests(TableRuleCase):
    """Encodings LibreOffice writes for a correct result, and the markup that only looks like one."""

    def floating(self, position: str) -> OpenXmlPackage:
        return self.document(
            word_table(row(cell("A")), properties=f"<w:tblpPr {position}/>")
            + paragraph("after")
        )

    def floats(self, doc: OpenXmlPackage, **params: object) -> bool:
        wanted = {
            "horizontal_alignment": "center",
            "horizontal_anchor": "page",
            "vertical_alignment": "top",
            "vertical_anchor": "paragraph",
        }
        wanted.update(params)
        return self.check(doc, "word_table_floating_position", table_index=1, **wanted)

    def test_floating_anchors_are_read_in_their_schema_spelling(self) -> None:
        invalid = self.floating(
            'w:tblpXSpec="center" w:horzAnchor="page" w:tblpYSpec="top" w:vertAnchor="paragraph"'
        )
        self.assertFalse(self.floats(invalid))
        resaved = self.floating(
            'w:tblpXSpec="center" w:horzAnchor="page" w:tblpYSpec="top" w:vertAnchor="text"'
        )
        self.assertTrue(self.floats(resaved))
        self.assertFalse(self.floats(resaved, vertical_anchor="margin"))
        column = self.floating(
            'w:tblpXSpec="right" w:horzAnchor="text" w:tblpYSpec="bottom" w:vertAnchor="page"'
        )
        self.assertTrue(
            self.floats(
                column,
                horizontal_alignment="right",
                horizontal_anchor="column",
                vertical_alignment="bottom",
                vertical_anchor="page",
            )
        )
        capitalised = self.floating(
            'w:tblpXSpec="center" w:horzAnchor="Page" w:tblpYSpec="top" w:vertAnchor="text"'
        )
        self.assertFalse(self.floats(capitalised))

    def test_an_omitted_anchor_is_its_schema_default(self) -> None:
        doc = self.floating('w:tblpXSpec="left" w:tblpYSpec="center"')
        self.assertTrue(
            self.floats(
                doc,
                horizontal_alignment="left",
                horizontal_anchor="column",
                vertical_alignment="center",
                vertical_anchor="margin",
            )
        )
        self.assertFalse(self.floats(doc, horizontal_alignment="left", vertical_alignment="center"))
        numeric = self.floating('w:tblpX="1440" w:horzAnchor="page" w:tblpYSpec="top" w:vertAnchor="text"')
        self.assertFalse(self.floats(numeric, horizontal_alignment="left"))

    def spanned(self, *rows: str, grid: int) -> bool:
        doc = self.document(
            word_table(*rows, grid='<w:gridCol w:w="1300"/>' * grid) + paragraph("after")
        )
        return self.check(
            doc,
            "word_table_cell_grid_span",
            table_index=1,
            row_index=1,
            column_index=1,
            expected_span=2,
        )

    def test_a_span_beside_cells_never_removed_merges_nothing(self) -> None:
        body_row = row(*(cell(str(index)) for index in range(5)))
        pushed = row(cell("merged", properties='<w:gridSpan w:val="2"/>'), *(cell(str(index)) for index in range(4)))
        self.assertFalse(self.spanned(pushed, body_row, grid=5))
        merged = row(cell("merged", properties='<w:gridSpan w:val="2"/>'), *(cell(str(index)) for index in range(3)))
        self.assertTrue(self.spanned(merged, body_row, grid=5))

    def test_a_span_over_a_boundary_no_row_draws_merges_nothing(self) -> None:
        spanned = row(cell("merged", properties='<w:gridSpan w:val="2"/>'), cell("b"))
        self.assertFalse(self.spanned(spanned, spanned, grid=3))
        self.assertTrue(self.spanned(spanned, row(cell("a"), cell("b"), cell("c")), grid=3))

    def test_a_sliver_grid_column_adds_no_column_and_spanning_it_merges_nothing(self) -> None:
        # LibreOffice saves rows whose cell widths differ by a twip or two with sliver grid
        # columns between them and widens the cells beside each sliver with w:gridSpan.
        grid = "".join(
            f'<w:gridCol w:w="{width}"/>' for width in (1037, 1554, 1, 1510, 2, 978, 1, 2965, 2161)
        )

        def spans(*values: int) -> list[str]:
            return [
                cell(f"c{index}", properties=f'<w:gridSpan w:val="{value}"/>' if value > 1 else "")
                for index, value in enumerate(values, 1)
            ]

        header = row(*spans(2, 2, 2, 3))
        body = row(*spans(1, 2, 2, 2, 1, 1))
        with self.document(word_table(header, body, body, grid=grid) + paragraph("after")) as doc:
            def span(row_index: int, column_index: int, expected: int) -> bool:
                return self.check(
                    doc, "word_table_cell_grid_span", table_index=1,
                    row_index=row_index, column_index=column_index, expected_span=expected,
                )

            self.assertTrue(span(2, 2, 1))
            self.assertFalse(span(2, 2, 2))
            self.assertFalse(
                self.check(doc, "word_table_cell_merge_presence", table_index=1, row_index=2, column_index=3)
            )
            # The header's first cell spans a boundary the body rows draw: a real merge.
            self.assertTrue(span(1, 1, 2))
            self.assertTrue(span(1, 2, 1))
            self.assertTrue(span(1, 4, 2))
            self.assertFalse(span(1, 4, 3))
            self.assertTrue(self.check(doc, "word_table_exists", table_index=1, expected_columns=6))
            self.assertFalse(self.check(doc, "word_table_exists", table_index=1, expected_columns=9))
        with self.document(word_table(body, body, grid=grid) + paragraph("after")) as doc:
            self.assertTrue(
                self.check(doc, "word_table_merged_cell_exists", table_index=1, expected_present=False)
            )
            self.assertFalse(
                self.check(doc, "word_table_merged_cell_exists", table_index=1, merge_direction="horizontal")
            )

    def test_a_centred_table_is_not_indented(self) -> None:
        centred = self.document(
            word_table(
                row(cell("A")),
                properties='<w:jc w:val="center"/><w:tblInd w:w="680" w:type="dxa"/>',
            )
        )
        self.assertFalse(
            self.check(centred, "word_table_indent", table_index=1, expected_indent_cm=1.2)
        )
        self.assertTrue(
            self.check(centred, "word_table_indent", table_index=1, expected_indent_cm=0)
        )
        resaved = self.document(
            word_table(
                row(cell("A")),
                properties='<w:jc w:val="center"/><w:tblInd w:w="0" w:type="dxa"/>',
            )
        )
        self.assertTrue(
            self.check(resaved, "word_table_indent", table_index=1, expected_indent_cm=0)
        )
        left = self.document(
            word_table(
                row(cell("A")),
                properties='<w:jc w:val="left"/><w:tblInd w:w="680" w:type="dxa"/>',
            ),
            settings=WORD_2013_SETTINGS,
        )
        self.assertTrue(
            self.check(left, "word_table_indent", table_index=1, expected_indent_cm=1.2)
        )

    def test_a_table_centred_only_by_its_style_has_no_indent_to_tell(self) -> None:
        # Word centres the table and ignores w:tblInd; LibreOffice ignores the
        # style's w:jc and indents the table by w:tblInd.
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Centred">'
            '<w:tblPr><w:jc w:val="center"/></w:tblPr></w:style></w:styles>'
        )
        doc = self.document(
            word_table(
                row(cell("A")),
                properties='<w:tblStyle w:val="Centred"/><w:tblInd w:w="680" w:type="dxa"/>',
            ),
            styles=styles,
        )
        for indent in (1.2, 0):
            self.assertFalse(
                self.check(doc, "word_table_indent", table_index=1, expected_indent_cm=indent)
            )
        # Centred by the table's own w:jc, both ignore the indent.
        own = self.document(
            word_table(
                row(cell("A")),
                properties='<w:tblStyle w:val="Centred"/><w:jc w:val="center"/><w:tblInd w:w="680" w:type="dxa"/>',
            ),
            styles=styles,
        )
        self.assertTrue(self.check(own, "word_table_indent", table_index=1, expected_indent_cm=0))
        self.assertFalse(self.check(own, "word_table_indent", table_index=1, expected_indent_cm=1.2))

    def test_alt_text_is_not_a_caption(self) -> None:
        caption = "LISTENING DESK - ISSUE 07"
        metadata = self.document(
            paragraph("The records below")
            + word_table(row(cell("A")), properties=f'<w:tblCaption w:val="{caption}"/>')
            + paragraph("THE THREAD")
        )
        self.assertFalse(
            self.check(metadata, "word_table_caption", table_index=1, expected_caption=caption)
        )
        hidden = self.document(
            paragraph(runs=f"<w:r><w:rPr><w:vanish/></w:rPr><w:t>{caption}</w:t></w:r>")
            + word_table(row(cell("A")))
        )
        self.assertFalse(
            self.check(hidden, "word_table_caption", table_index=1, expected_caption=caption)
        )
        visible = self.document(paragraph(caption) + word_table(row(cell("A"))))
        self.assertTrue(
            self.check(visible, "word_table_caption", table_index=1, expected_caption=caption)
        )


TEXT_FORMAT_STYLES = (
    f'<w:styles xmlns:w="{W}">'
    '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/>'
    '<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:sz w:val="18"/></w:rPr>'
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:sz w:val="24"/></w:rPr></w:tblStylePr></w:style>'
    "</w:styles>"
)


def sized(text: str, rpr: str) -> str:
    return f"<w:r><w:rPr>{rpr}</w:rPr><w:t>{text}</w:t></w:r>"


class TableTextFormatTests(TableRuleCase):
    """word_table_text_format: all the text of one table has one size, alignment and font."""

    def test_the_table_style_formats_every_cell(self) -> None:
        body = word_table(
            row(cell("甲"), cell("乙")),
            row(cell("丙"), cell(runs=sized("丁", '<w:sz w:val="18"/>'))),
            properties='<w:tblStyle w:val="Grid"/><w:tblLook w:firstRow="0"/>',
        )
        with self.document(body, styles=TEXT_FORMAT_STYLES) as doc:
            self.assertTrue(
                self.check(
                    doc, "word_table_text_format", table_index=1,
                    font_size=9, alignment="center", east_asia_font="黑体",
                )
            )
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=10.5))
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, alignment="left"))

    def test_a_conditional_format_or_a_cell_left_out_fails(self) -> None:
        header = word_table(
            row(cell("Head")),
            row(cell("Body")),
            properties='<w:tblStyle w:val="Grid"/><w:tblLook w:firstRow="1"/>',
        )
        with self.document(header, styles=TEXT_FORMAT_STYLES) as doc:
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=9))
        direct = '<w:sz w:val="28"/>'
        partial = word_table(
            row(cell(runs=sized("A", direct)), cell(runs=sized("B", direct))),
            row(cell(runs=sized("C", direct)), cell("D")),
        )
        with self.document(partial, styles=TEXT_FORMAT_STYLES) as doc:
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=14))
        whole = word_table(
            row(cell(runs=sized("A", direct), paragraph_properties='<w:jc w:val="right"/>')),
            row(cell(runs=sized("C", direct), paragraph_properties='<w:jc w:val="end"/>')),
        )
        with self.document(whole, styles=TEXT_FORMAT_STYLES) as doc:
            self.assertTrue(self.check(doc, "word_table_text_format", table_index=1, font_size=14, alignment="right"))

    def test_nested_tables_are_their_own_and_selectors_must_resolve(self) -> None:
        nested = word_table(row(cell("Inner", runs=sized("x", '<w:sz w:val="40"/>'))))
        body = word_table(
            row(cell(runs=sized("Outer", '<w:sz w:val="28"/>')), f"<w:tc>{nested}<w:p/></w:tc>"),
        )
        with self.document(body, styles=TEXT_FORMAT_STYLES) as doc:
            self.assertTrue(self.check(doc, "word_table_text_format", table_index=1, font_size=14))
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=2, font_size=14))
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1))
            spec = next(spec for spec in table.RULE_SPECS if spec.name == "word_table_text_format")
            rule = RuleDefinition("r", {"table_index": 1, "font_size": 14}, id="t", error_message="t")
            self.assertTrue(spec.target(doc, rule))
            rule = RuleDefinition("r", {"table_index": 3, "font_size": 14}, id="t", error_message="t")
            self.assertFalse(spec.target(doc, rule))

    def test_hidden_runs_are_not_asked_and_an_unsized_run_shows_ten_points(self) -> None:
        hidden = word_table(
            row(cell(runs=sized("AB", '<w:sz w:val="24"/>') + sized("CD", '<w:vanish/><w:sz w:val="40"/>'))),
        )
        with self.document(hidden) as doc:
            self.assertTrue(self.check(doc, "word_table_text_format", table_index=1, font_size=12))
        shown = word_table(row(cell(runs=sized("AB", '<w:sz w:val="24"/>') + sized("CD", '<w:sz w:val="40"/>'))))
        with self.document(shown) as doc:
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=12))
        all_hidden = word_table(row(cell(runs=sized("AB", '<w:vanish/><w:sz w:val="24"/>'))))
        with self.document(all_hidden) as doc:
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=12))
        with self.document(word_table(row(cell("A"), cell("B")))) as doc:
            self.assertTrue(self.check(doc, "word_table_text_format", table_index=1, font_size=10))
            self.assertFalse(self.check(doc, "word_table_text_format", table_index=1, font_size=10.5))


class TableRemovalAndRowHeightRuleTests(TableRuleCase):
    """word_table_exists negation and word_table_row_height's height_rule."""

    def test_a_table_that_is_gone_passes_the_negation(self) -> None:
        two_by_two = word_table(row(cell("A"), cell("B")), row(cell("C"), cell("D")))
        with self.document(paragraph("Intro") + two_by_two) as doc:
            self.assertFalse(self.check(doc, "word_table_exists", expected_present=False))
            # An index moves as tables are deleted, so the negation does not take one.
            self.assertFalse(self.check(doc, "word_table_exists", table_index=2, expected_present=False))
            # A dimension is met by resizing the table instead of deleting it, so the negation takes none.
            self.assertFalse(self.check(doc, "word_table_exists", expected_rows=3, expected_present=False))
            self.assertFalse(
                self.check(doc, "word_table_exists", expected_rows=2, expected_columns=2, expected_present=False)
            )
        three_by_two = word_table(row(cell("A"), cell("B")), row(cell("C"), cell("D")), row(cell("E"), cell("F")))
        with self.document(paragraph("Intro") + three_by_two) as doc:
            self.assertFalse(
                self.check(doc, "word_table_exists", expected_rows=2, expected_columns=2, expected_present=False)
            )
            self.assertFalse(self.check(doc, "word_table_exists", expected_columns=2, expected_present=False))
        with self.document(paragraph("Intro")) as doc:
            self.assertTrue(self.check(doc, "word_table_exists", expected_present=False))
            self.assertFalse(self.check(doc, "word_table_exists"))
        nested_only = f"<w:sdt><w:sdtContent>{two_by_two}</w:sdtContent></w:sdt>"
        with self.document(nested_only) as doc:
            self.assertFalse(self.check(doc, "word_table_exists", expected_present=False))

    def test_columns_are_logical_grid_columns(self) -> None:
        merged_header = word_table(
            row(cell("Title", properties='<w:gridSpan w:val="3"/>')),
            row(cell("A"), cell("B", properties='<w:gridSpan w:val="2"/>')),
        )
        with self.document(merged_header) as doc:
            self.assertTrue(self.check(doc, "word_table_exists", table_index=1, expected_columns=3))
            self.assertFalse(self.check(doc, "word_table_exists", table_index=1, expected_columns=2))

    def test_height_rule_reads_hrule_with_an_omitted_rule_as_at_least(self) -> None:
        body = word_table(
            row(cell("Exact"), properties='<w:trHeight w:val="567" w:hRule="exact"/>'),
            row(cell("Minimum"), properties='<w:trHeight w:val="567"/>'),
            row(cell("Stated"), properties='<w:trHeight w:val="567" w:hRule="atLeast"/>'),
            row(cell("Auto"), properties='<w:trHeight w:val="567" w:hRule="auto"/>'),
        )
        with self.document(body) as doc:
            def height(row_index: int, rule: str) -> bool:
                return self.check(
                    doc, "word_table_row_height", table_index=1, row_index=row_index,
                    expected_height_cm=1.0, height_rule=rule,
                )

            self.assertTrue(height(1, "exact"))
            self.assertFalse(height(1, "at_least"))
            self.assertTrue(height(2, "at_least"))
            self.assertFalse(height(2, "exact"))
            self.assertTrue(height(3, "at_least"))
            self.assertFalse(height(4, "at_least"))
            self.assertFalse(height(4, "exact"))
            self.assertFalse(height(1, "auto"))


class TableStyleDefaultsTests(TableRuleCase):
    """Table properties a table style or the application default supplies."""

    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>'
        '<w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
        '<w:style w:type="table" w:styleId="Centered"><w:name w:val="Centered"/><w:basedOn w:val="TableNormal"/>'
        '<w:tblPr><w:jc w:val="center"/></w:tblPr></w:style>'
        "</w:styles>"
    )

    def test_a_table_centred_only_by_its_style_cannot_be_told(self) -> None:
        # Word centres the table; LibreOffice ignores the style's w:jc, draws it at the margin and saves jc left.
        body = word_table(row(cell("A")), properties='<w:tblStyle w:val="Centered"/>') + paragraph()
        with self.document(body, styles=self.STYLES) as doc:
            for alignment in ("center", "left", "right"):
                self.assertFalse(self.check(doc, "word_table_alignment", table_index=1, expected_alignment=alignment))
        # The table's own w:jc is read by both.
        own = word_table(row(cell("A")), properties='<w:tblStyle w:val="Centered"/><w:jc w:val="center"/>') + paragraph()
        with self.document(own, styles=self.STYLES) as doc:
            self.assertTrue(self.check(doc, "word_table_alignment", table_index=1, expected_alignment="center"))
            self.assertFalse(self.check(doc, "word_table_alignment", table_index=1, expected_alignment="left"))
        # A style placing the table at the margin agrees with LibreOffice's reading.
        left = self.STYLES.replace('<w:jc w:val="center"/>', '<w:jc w:val="left"/>')
        with self.document(body, styles=left) as doc:
            self.assertTrue(self.check(doc, "word_table_alignment", table_index=1, expected_alignment="left"))
            self.assertFalse(self.check(doc, "word_table_alignment", table_index=1, expected_alignment="center"))

    def test_a_cell_margin_resolves_through_aliases_and_the_table_style(self) -> None:
        body = word_table(
            row(cell("A", properties='<w:tcMar><w:start w:w="567" w:type="dxa"/></w:tcMar>'), cell("B")),
            properties='<w:tblStyle w:val="Centered"/>',
        ) + paragraph()
        margin = dict(table_index=1, row_index=1, side="left")
        with self.document(body, styles=self.STYLES) as doc:
            self.assertTrue(self.check(doc, "word_table_cell_margin", column_index=1, expected_cm=1.0, **margin))
            self.assertTrue(self.check(doc, "word_table_cell_margin", column_index=2, expected_cm=0.19, **margin))
        with self.document(word_table(row(cell("A"))) + paragraph()) as doc:
            self.assertTrue(self.check(doc, "word_table_cell_margin", column_index=1, expected_cm=0.19, **margin))
            self.assertTrue(
                self.check(doc, "word_table_cell_margin", table_index=1, row_index=1, column_index=1, side="top", expected_cm=0)
            )

    def test_a_cell_that_is_not_there_holds_no_text_to_compare(self) -> None:
        with self.document(paragraph("无表格")) as doc:
            for comparison in ("not_contains", "not_equals"):
                with self.subTest(comparison=comparison):
                    self.assertFalse(
                        self.check(
                            doc,
                            "word_table_cell_text",
                            table_index=1,
                            row_index=2,
                            column_index=3,
                            expected_text="旧值",
                            text_comparison=comparison,
                        )
                    )
        with self.document(word_table(row(cell("新值"))) + paragraph()) as doc:
            self.assertTrue(
                self.check(
                    doc, "word_table_cell_text", table_index=1, row_index=1, column_index=1,
                    expected_text="旧值", text_comparison="not_contains",
                )
            )

    def test_an_emptied_cell_neither_contains_nor_equals_the_text(self) -> None:
        body = word_table(row(cell("Owner"), cell("Status")), row(cell("Lena"), cell())) + paragraph()
        at = dict(table_index=1, row_index=2, column_index=2, expected_text="TBD")
        with self.document(body) as doc:
            for comparison, verdict in (
                ("not_contains", True), ("not_equals", True), ("contains", False), ("equals", False),
            ):
                with self.subTest(comparison=comparison):
                    self.assertEqual(self.check(doc, "word_table_cell_text", text_comparison=comparison, **at), verdict)
            # A task that names no text has nothing to compare.
            self.assertFalse(
                self.check(
                    doc, "word_table_cell_text", table_index=1, row_index=2, column_index=2,
                    expected_text=" ", text_comparison="not_contains",
                )
            )

    def test_table_text_is_the_text_the_cells_show(self) -> None:
        # Deleted, hidden, field-instruction and text-box text is not what the cell shows.
        runs = (
            '<w:del w:id="1" w:author="a"><w:r><w:delText>旧值</w:delText></w:r></w:del>'
            '<w:ins w:id="2" w:author="a"><w:r><w:t>新值</w:t></w:r></w:ins>'
            '<w:r><w:rPr><w:vanish/></w:rPr><w:t>隐藏</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>'
            "<w:txbxContent><w:p><w:r><w:t>框内</w:t></w:r></w:p></w:txbxContent>"
            "</v:textbox></v:shape></w:pict></w:r>"
        )
        nested = word_table(row(cell("内表")))
        body = word_table(row(cell(runs=runs), f"<w:tc>{nested}<w:p/></w:tc>")) + paragraph()
        at = dict(table_index=1, row_index=1, column_index=1)
        with self.document(body) as doc:
            self.assertTrue(self.check(doc, "word_table_cell_text", expected_text="新值1", text_comparison="equals", **at))
            for hidden in ("旧值", "隐藏", "PAGE", "框内"):
                with self.subTest(hidden=hidden):
                    self.assertTrue(
                        self.check(doc, "word_table_cell_text", expected_text=hidden, text_comparison="not_contains", **at)
                    )
                    self.assertFalse(self.check(doc, "word_table_contains_text", table_index=1, expected_text=hidden))
            # A table nested in a cell shows its text there.
            self.assertTrue(
                self.check(doc, "word_table_cell_text", table_index=1, row_index=1, column_index=2, expected_text="内表")
            )
            self.assertTrue(self.check(doc, "word_table_contains_text", table_index=1, expected_text="内表"))

    def test_a_table_run_is_asked_only_for_the_slots_its_characters_use(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial"/></w:rPr><w:t>2024</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="黑体"/></w:rPr><w:t>年度</w:t></w:r>'
        )
        body = word_table(row(cell(runs=runs))) + paragraph()
        with self.document(body) as doc:
            params = dict(table_index=1, row_index=1, column_index=1)
            self.assertTrue(self.check(doc, "word_table_cell_font", expected_font="黑体", **params))
            self.assertTrue(self.check(doc, "word_table_cell_text_font", text="2024年度", expected_font="黑体", **params))
            # Latin text is asked for the face it is drawn in.
            self.assertTrue(self.check(doc, "word_table_cell_text_font", text="2024", expected_font="Arial", **params))
            self.assertFalse(self.check(doc, "word_table_cell_text_font", text="2024", expected_font="黑体", **params))
            self.assertTrue(self.check(doc, "word_table_text_format", table_index=1, east_asia_font="黑体"))

    def test_a_mixed_run_is_asked_only_for_the_slots_of_the_selected_text(self) -> None:
        mixed = (
            '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/></w:rPr>'
            "<w:t>本课程使用Python语言</w:t></w:r>"
        )
        with self.document(word_table(row(cell(runs=mixed))) + paragraph()) as doc:
            params = dict(table_index=1, row_index=1, column_index=1, text="Python")
            self.assertTrue(self.check(doc, "word_table_cell_text_font", expected_font="Times New Roman", **params))
            self.assertFalse(self.check(doc, "word_table_cell_text_font", expected_font="宋体", **params))


if __name__ == "__main__":
    unittest.main()


class WrappedAndDeletedRowTests(TableRuleCase):
    SDT_OPEN = '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent>'
    SDT_CLOSE = "</w:sdtContent></w:sdt>"

    def test_rows_and_cells_in_a_content_control_count(self) -> None:
        wrapped_row = self.document(
            word_table(
                row(cell("R0C0"), cell("R0C1")),
                self.SDT_OPEN + row(cell("R1C0"), cell("R1C1"), properties='<w:trHeight w:val="1134"/>') + self.SDT_CLOSE,
                row(cell("R2C0"), cell("R2C1")),
            )
        )
        self.assertTrue(self.check(wrapped_row, "word_table_exists", table_index=1, expected_rows=3))
        self.assertTrue(self.check(wrapped_row, "word_table_row_height", table_index=1, row_index=2, expected_height_cm=2))
        self.assertTrue(
            self.check(
                wrapped_row, "word_table_cell_text", table_index=1, row_index=2, column_index=1,
                expected_text="R1C0", text_comparison="equals",
            )
        )
        wrapped_cell = self.document(word_table(row(self.SDT_OPEN + cell("R0C0") + self.SDT_CLOSE, cell("R0C1"))))
        self.assertTrue(self.check(wrapped_cell, "word_table_row_cell_count", table_index=1, row_index=1, expected_count=2))
        self.assertTrue(
            self.check(
                wrapped_cell, "word_table_cell_text", table_index=1, row_index=1, column_index=1,
                expected_text="R0C0", text_comparison="equals",
            )
        )

    def test_a_row_whose_deletion_is_tracked_is_gone(self) -> None:
        deleted = '<w:del w:id="9" w:author="a" w:date="2024-01-01T00:00:00Z"/>'
        doc = self.document(
            word_table(
                row(cell("R0C0"), cell("R0C1")),
                row(cell("R1C0"), cell("R1C1"), properties=deleted),
                row(cell("R2C0"), cell("R2C1")),
            )
        )
        self.assertTrue(self.check(doc, "word_table_exists", table_index=1, expected_rows=2))
        self.assertFalse(self.check(doc, "word_table_exists", table_index=1, expected_rows=3))
        self.assertTrue(
            self.check(
                doc, "word_table_cell_text", table_index=1, row_index=2, column_index=1,
                expected_text="R2C0", text_comparison="equals",
            )
        )


class TableUniversalMeasureTests(TableRuleCase):
    def test_widths_indent_and_height_read_universal_measures(self) -> None:
        doc = self.document(
            word_table(
                row(
                    cell("A", properties='<w:tcW w:w="3cm" w:type="dxa"/>'),
                    cell("B", properties='<w:tcW w:w="3cm" w:type="dxa"/>'),
                    properties='<w:trHeight w:val="1cm" w:hRule="exact"/>',
                ),
                properties='<w:tblW w:w="6cm" w:type="dxa"/><w:tblInd w:w="1cm" w:type="dxa"/>',
                grid='<w:gridCol w:w="3cm"/><w:gridCol w:w="3cm"/>',
            ),
            settings=WORD_2013_SETTINGS,
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_width", table_index=1, row_index=1, column_index=1, expected_width_cm=3)
        )
        self.assertTrue(self.check(doc, "word_table_column_width", table_index=1, column_index=1, expected_width_cm=3))
        self.assertTrue(self.check(doc, "word_table_indent", table_index=1, expected_indent_cm=1))
        self.assertTrue(
            self.check(doc, "word_table_row_height", table_index=1, row_index=1, expected_height_cm=1, height_rule="exact")
        )
        self.assertTrue(self.check(doc, "word_table_width", table_index=1, unit="centimeters", expected_width=6))


HEADER_STYLE = (
    f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="HdrStyle"><w:name w:val="HdrStyle"/>'
    '<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/></w:tcPr>'
    "</w:tblStylePr></w:style></w:styles>"
)


class RepeatedHeaderRowTests(TableRuleCase):
    def test_every_repeated_header_row_takes_the_first_row_format(self) -> None:
        header = "<w:tblHeader/>"
        doc = self.document(
            word_table(
                row(cell("H0"), properties=header),
                row(cell("H1"), properties=header),
                row(cell("B0")),
                row(cell("B1"), properties=header),
                properties='<w:tblStyle w:val="HdrStyle"/><w:tblLook w:val="0020" w:firstRow="1" w:noHBand="1" w:noVBand="1"/>',
            ),
            styles=HEADER_STYLE,
        )

        def green(row_index: int) -> bool:
            return self.check(
                doc, "word_table_cell_fill", table_index=1, row_index=row_index, column_index=1, expected_color="00FF00"
            )

        self.assertTrue(green(1))
        self.assertTrue(green(2))
        self.assertFalse(green(3))
        # A row marked further down is not repeated and is no header.
        self.assertFalse(green(4))


class ConflictingInnerBorderTests(TableRuleCase):
    def test_the_wider_of_two_facing_edges_is_the_line_drawn(self) -> None:
        doc = self.document(
            word_table(
                row(
                    cell("A", properties='<w:tcBorders><w:right w:val="single" w:sz="4" w:color="FF0000"/></w:tcBorders>'),
                    cell("B", properties='<w:tcBorders><w:left w:val="single" w:sz="24" w:color="0000FF"/></w:tcBorders>'),
                )
            )
        )
        common = {"table_index": 1, "side": "inside_vertical"}
        self.assertTrue(self.check(doc, "word_table_border_width", **common, expected_points=3))
        self.assertFalse(self.check(doc, "word_table_border_width", **common, expected_points=0.5))
        self.assertTrue(self.check(doc, "word_table_border_color", **common, expected_color="0000FF"))
        self.assertFalse(self.check(doc, "word_table_border_color", **common, expected_color="FF0000"))
        cell_side = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "right"}
        self.assertTrue(self.check(doc, "word_table_cell_border_width", **cell_side, expected_points=3))
        self.assertFalse(self.check(doc, "word_table_cell_border_width", **cell_side, expected_points=0.5))

    def test_a_double_line_outweighs_a_slightly_wider_single_one(self) -> None:
        # Word weighs width by style (double counts three times); LibreOffice draws the double line.
        doc = self.document(
            word_table(
                row(cell("A", properties='<w:tcBorders><w:bottom w:val="single" w:sz="9"/></w:tcBorders>')),
                row(cell("B", properties='<w:tcBorders><w:top w:val="double" w:sz="8"/></w:tcBorders>')),
            )
        )
        side = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "top"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **side, expected_style="double"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **side, expected_style="single"))

    @staticmethod
    def facing(first: str, second: str, *, vertical: bool = True) -> str:
        """Two cells meeting, the upper or left one's edge ``first``, the other's ``second``."""
        near, far = ("right", "left") if vertical else ("bottom", "top")
        cells = (
            cell("A", properties=f"<w:tcBorders><w:{near} {first}/></w:tcBorders>"),
            cell("B", properties=f"<w:tcBorders><w:{far} {second}/></w:tcBorders>"),
        )
        return word_table(row(*cells)) if vertical else word_table(row(cells[0]), row(cells[1]))

    def colours(self, doc: OpenXmlPackage, side: str, *colours: str) -> list[bool]:
        return [
            self.check(doc, "word_table_border_color", table_index=1, side=side, expected_color=colour)
            for colour in colours
        ]

    def test_edges_of_one_weight_show_the_line_both_applications_pick(self) -> None:
        # Word draws the darker of two equal edges, LibreOffice the lower or right-hand one.
        red, black = ('w:val="single" w:sz="24" w:color="{}"'.format(value) for value in ("FF0000", "000000"))
        for vertical, side in ((True, "inside_vertical"), (False, "inside_horizontal")):
            with self.subTest(side=side):
                agreed = self.document(self.facing(red, black, vertical=vertical))
                self.assertEqual(self.colours(agreed, side, "000000", "FF0000"), [True, False])
                # Word draws the black edge, LibreOffice the red one: no one colour shows, while both
                # draw a single line.
                disputed = self.document(self.facing(black, red, vertical=vertical))
                self.assertEqual(self.colours(disputed, side, "000000", "FF0000"), [False, False])
                self.assertTrue(self.check(disputed, "word_table_border_style", table_index=1, side=side, expected_style="single"))
                self.assertFalse(self.check(disputed, "word_table_border_style", table_index=1, side=side, expected_style="none"))
        # The same line read from either cell.
        disputed = self.document(self.facing(black, red))
        for column_index, side in ((1, "right"), (2, "left")):
            selected = {"table_index": 1, "row_index": 1, "column_index": column_index, "side": side}
            for colour in ("000000", "FF0000"):
                self.assertFalse(self.check(disputed, "word_table_cell_border_color", **selected, expected_color=colour))
        agreed = self.document(self.facing(red, black))
        for column_index, side in ((1, "right"), (2, "left")):
            selected = {"table_index": 1, "row_index": 1, "column_index": column_index, "side": side}
            self.assertTrue(self.check(agreed, "word_table_cell_border_color", **selected, expected_color="000000"))

    def test_a_style_number_outweighing_a_wider_line_shows_no_one_line(self) -> None:
        # Word weighs a dotted half point (4 x 4) over a single point (1 x 8); LibreOffice draws the solid line.
        dotted, single = 'w:val="dotted" w:sz="4" w:color="FF0000"', 'w:val="single" w:sz="8" w:color="000000"'
        for first, second in ((dotted, single), (single, dotted)):
            with self.subTest(first=first):
                doc = self.document(self.facing(first, second))
                self.assertEqual(self.colours(doc, "inside_vertical", "000000", "FF0000"), [False, False])
                for style in ("dotted", "single"):
                    self.assertFalse(
                        self.check(doc, "word_table_border_style", table_index=1, side="inside_vertical", expected_style=style)
                    )
        # Edges of one weight in different styles leave Word's pick unknown.
        doc = self.document(self.facing('w:val="double" w:sz="4"', 'w:val="single" w:sz="12"'))
        for style in ("double", "single"):
            self.assertFalse(
                self.check(doc, "word_table_border_style", table_index=1, side="inside_vertical", expected_style=style)
            )
        # Edges that look the same are that line, whichever is picked.
        same = 'w:val="single" w:sz="8" w:color="0000FF"'
        doc = self.document(self.facing(same, same))
        self.assertEqual(self.colours(doc, "inside_vertical", "0000FF"), [True])

    def test_libreoffice_draws_a_solid_line_over_a_wider_dashed_one(self) -> None:
        # The lower rows' top edges red and dashed beside the Table Grid's black half point: Word draws
        # the heavier dashed line, LibreOffice the solid one whatever their widths.
        dashed = '<w:tcBorders><w:top w:val="dashed" w:sz="12" w:color="FF0000"/></w:tcBorders>'
        doc = self.document(
            word_table(
                row(cell("A"), cell("B")),
                row(cell("C", properties=dashed), cell("D", properties=dashed)),
                properties='<w:tblStyle w:val="TableGrid"/>',
            ),
            styles=TABLE_GRID_STYLES,
        )
        self.assertEqual(self.colours(doc, "inside_horizontal", "000000", "FF0000"), [False, False])
        for style in ("dashed", "single"):
            self.assertFalse(
                self.check(doc, "word_table_border_style", table_index=1, side="inside_horizontal", expected_style=style)
            )
            self.assertFalse(
                self.check(
                    doc, "word_table_cell_border_style", table_index=1, row_index=2, column_index=1, side="top", expected_style=style
                )
            )

    def test_a_style_libreoffice_ranks_higher_wins_at_one_width(self) -> None:
        # A dash-dot or double line outweighs a single one of its width in Word and is drawn over it in LibreOffice.
        for style in ("dotDash", "double"):
            for first, second in ((f'w:val="{style}" w:sz="4" w:color="FF0000"', 'w:val="single" w:sz="4"'),
                                  ('w:val="single" w:sz="4"', f'w:val="{style}" w:sz="4" w:color="FF0000"')):
                with self.subTest(style=style, first=first):
                    doc = self.document(self.facing(first, second, vertical=False))
                    self.assertEqual(self.colours(doc, "inside_horizontal", "FF0000", "000000"), [True, False])
        # A double line far narrower than the single one: LibreOffice's pick is not known.
        doc = self.document(self.facing('w:val="double" w:sz="2" w:color="FF0000"', 'w:val="single" w:sz="24"', vertical=False))
        self.assertEqual(self.colours(doc, "inside_horizontal", "FF0000", "000000"), [False, False])

    def test_one_cell_recoloured_beside_the_table_grid_keeps_the_grid_line(self) -> None:
        # The left cells' right edge red, the table's inside line black of the same width:
        # Word draws the darker black, LibreOffice the right-hand cell's black edge.
        grid = '<w:tblBorders><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>'
        red = '<w:tcBorders><w:right w:val="single" w:sz="4" w:color="FF0000"/></w:tcBorders>'
        doc = self.document(
            word_table(
                row(cell("A", properties=red), cell("B")), row(cell("C", properties=red), cell("D")), properties=grid
            )
        )
        self.assertEqual(self.colours(doc, "inside_vertical", "000000", "FF0000"), [True, False])


class CompoundBorderWidthTests(TableRuleCase):
    def test_a_double_border_reads_as_word_or_libreoffice_shows_it(self) -> None:
        # LibreOffice's 1.5 pt Double saves w:sz 4: each line is half a point, the border 1.5 points.
        double = '<w:tblBorders>' + "".join(
            f'<w:{side} w:val="double" w:sz="4" w:color="000000"/>' for side in ("top", "left", "bottom", "right")
        ) + "</w:tblBorders>"
        doc = self.document(word_table(row(cell("A"), cell("B")), row(cell("C"), cell("D")), properties=double))
        outside = {"table_index": 1, "side": "outside"}
        cell_side = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "bottom"}
        for expected, shown in ((1.5, True), (0.5, True), (1, False)):
            with self.subTest(expected=expected):
                self.assertEqual(self.check(doc, "word_table_border_width", **outside, expected_points=expected), shown)
                self.assertEqual(
                    self.check(doc, "word_table_cell_border_width", **cell_side, expected_points=expected), shown
                )


class LegacyLayoutIndentTests(TableRuleCase):
    INDENTED = '<w:tblInd w:w="675" w:type="dxa"/>'

    def test_before_word_2013_the_indent_reads_as_word_or_libreoffice_shows_it(self) -> None:
        # LibreOffice saves a table indented 1 cm in compatibilityMode 12 with tblInd 1 cm plus its 108-twip margin;
        # Word's Table Properties shows the tblInd itself.
        legacy = self.document(word_table(row(cell("A")), properties=self.INDENTED))
        self.assertTrue(self.check(legacy, "word_table_indent", table_index=1, expected_indent_cm=(675 - 108) / 567))
        self.assertTrue(self.check(legacy, "word_table_indent", table_index=1, expected_indent_cm=675 / 567))
        self.assertFalse(self.check(legacy, "word_table_indent", table_index=1, expected_indent_cm=(675 - 54) / 567))
        current = self.document(word_table(row(cell("A")), properties=self.INDENTED), settings=WORD_2013_SETTINGS)
        self.assertTrue(self.check(current, "word_table_indent", table_index=1, expected_indent_cm=675 / 567))
        self.assertFalse(self.check(current, "word_table_indent", table_index=1, expected_indent_cm=(675 - 108) / 567))

    def test_the_first_cells_own_margin_is_the_one_taken_off(self) -> None:
        doc = self.document(
            word_table(
                row(cell("A", properties='<w:tcMar><w:left w:w="300" w:type="dxa"/></w:tcMar>')),
                properties=self.INDENTED + '<w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar>',
            )
        )
        self.assertTrue(self.check(doc, "word_table_indent", table_index=1, expected_indent_cm=(675 - 300) / 567))

    def test_a_table_stating_no_indent_still_sits_at_the_margin(self) -> None:
        stated = self.document(word_table(row(cell("A")), properties='<w:tblInd w:w="0" w:type="dxa"/>'))
        self.assertTrue(self.check(stated, "word_table_indent", table_index=1, expected_indent_cm=0))
        self.assertFalse(self.check(stated, "word_table_indent", table_index=1, expected_indent_cm=0.5))
        unstated = self.document(word_table(row(cell("A"))))
        self.assertTrue(self.check(unstated, "word_table_indent", table_index=1, expected_indent_cm=0))


class DefaultTableLookTests(TableRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Banded"><w:name w:val="Banded"/>'
        '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>'
        '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="0000FF"/></w:tcPr></w:tblStylePr>'
        "</w:style></w:styles>"
    )

    def test_a_table_stating_no_look_shows_the_look_of_a_new_table(self) -> None:
        doc = self.document(
            word_table(
                row(cell("H"), cell("H")),
                row(cell("1"), cell("1")),
                row(cell("2"), cell("2")),
                properties='<w:tblStyle w:val="Banded"/>',
            ),
            styles=self.STYLES,
        )
        for option, enabled in (
            ("first_row", True),
            ("first_column", True),
            ("horizontal_banding", True),
            ("last_row", False),
        ):
            with self.subTest(option=option):
                self.assertTrue(
                    self.check(doc, "word_table_look", table_index=1, option=option, expected_enabled=enabled)
                )
                self.assertFalse(
                    self.check(doc, "word_table_look", table_index=1, option=option, expected_enabled=not enabled)
                )
        self.assertTrue(self.check(doc, "word_table_cell_bold", table_index=1, row_index=1, column_index=1))
        self.assertTrue(
            self.check(
                doc, "word_table_cell_fill", table_index=1, row_index=2, column_index=2, expected_color="0000FF"
            )
        )
        self.assertFalse(
            self.check(
                doc, "word_table_cell_fill", table_index=1, row_index=1, column_index=2, expected_color="0000FF"
            )
        )


class HiddenCellRunTests(TableRuleCase):
    def test_a_hidden_run_is_not_asked_about(self) -> None:
        runs = (
            '<w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Visible</w:t></w:r>'
            '<w:r><w:rPr><w:vanish/><w:sz w:val="16"/></w:rPr><w:t>hidden</w:t></w:r>'
        )
        doc = self.document(word_table(row(cell(runs=runs))))
        selected = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertTrue(self.check(doc, "word_table_cell_font_size", **selected, expected_points=12))
        self.assertFalse(self.check(doc, "word_table_cell_font_size", **selected, expected_points=8))
        self.assertTrue(self.check(doc, "word_table_cell_bold", **selected))
        self.assertFalse(self.check(doc, "word_table_cell_text_font_size", **selected, text="hidden", expected_points=8))


class ConditionalBorderPrecedenceTests(TableRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Header"><w:name w:val="Header"/>'
        '<w:tcPr><w:tcBorders><w:top w:val="dotted" w:sz="4" w:color="000000"/></w:tcBorders></w:tcPr>'
        '<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders>'
        '<w:bottom w:val="double" w:sz="12" w:color="FF0000"/></w:tcBorders></w:tcPr></w:tblStylePr>'
        "</w:style></w:styles>"
    )
    LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'

    def test_a_header_row_line_shows_over_the_tables_inside_line(self) -> None:
        # LibreOffice draws the style's header-row bottom over the direct insideH, and the direct top over the style's.
        doc = self.document(
            word_table(
                row(cell("H1"), cell("H2")),
                row(cell("1"), cell("2")),
                row(cell("3"), cell("4")),
                properties='<w:tblStyle w:val="Header"/>' + borders("tblBorders", "single", 4, "000000") + self.LOOK,
            ),
            styles=self.STYLES,
        )
        header_bottom = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **header_bottom, expected_style="double"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **header_bottom, expected_style="single"))
        body_bottom = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **body_bottom, expected_style="single"))
        self.assertTrue(self.check(doc, "word_table_border_style", table_index=1, side="top", expected_style="single"))


class ConditionalRankingTests(TableRuleCase):
    """Word lets the first column's format win over the header row's, and row bands over
    column bands; LibreOffice the other way round. A cell where both apply and they differ
    cannot be told."""

    @staticmethod
    def region(kind: str, fill: str, line: str, align: str) -> str:
        sides = "".join(
            f'<w:{side} w:val="{line}" w:sz="8" w:color="000000"/>' for side in ("top", "bottom", "insideH")
        )
        return (
            f'<w:tblStylePr w:type="{kind}"><w:tcPr><w:tcBorders>{sides}'
            f'</w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/><w:vAlign w:val="{align}"/></w:tcPr></w:tblStylePr>'
        )

    def styled(self, *regions: str) -> OpenXmlPackage:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Ranked"><w:name w:val="Ranked"/>'
            f'<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>{"".join(regions)}</w:style></w:styles>'
        )
        look = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'
        return self.document(
            word_table(
                *(row(*(cell(f"{r}{c}") for c in range(3))) for r in range(3)),
                properties=f'<w:tblStyle w:val="Ranked"/>{look}',
            ),
            styles=styles,
        )

    def cell_is(self, doc: OpenXmlPackage, row_index: int, column_index: int, fill: str, bottom: str, align: str) -> bool:
        selected = {"table_index": 1, "row_index": row_index, "column_index": column_index}
        return (
            self.check(doc, "word_table_cell_fill", **selected, expected_color=fill)
            and self.check(doc, "word_table_cell_fill_presence", **selected, expected_present=True)
            and self.check(doc, "word_table_cell_border_style", **selected, side="bottom", expected_style=bottom)
            and self.check(doc, "word_table_cell_vertical_alignment", **selected, expected_alignment=align)
        )

    def cell_is_untold(
        self, doc: OpenXmlPackage, row_index: int, column_index: int, sides: tuple[str, ...] = ("bottom",)
    ) -> bool:
        selected = {"table_index": 1, "row_index": row_index, "column_index": column_index}
        return not any(
            (
                *(self.check(doc, "word_table_cell_fill", **selected, expected_color=fill) for fill in ("FF0000", "0000FF")),
                *(self.check(doc, "word_table_cell_fill_presence", **selected, expected_present=wanted) for wanted in (True, False)),
                *(
                    self.check(doc, "word_table_cell_border_style", **selected, side=side, expected_style=style)
                    for side in sides
                    for style in ("single", "double", "none")
                ),
                *(
                    self.check(doc, "word_table_cell_vertical_alignment", **selected, expected_alignment=align)
                    for align in ("top", "center", "bottom")
                ),
            )
        )

    def test_the_header_row_and_first_column_corner_cannot_be_told(self) -> None:
        doc = self.styled(self.region("firstRow", "FF0000", "single", "center"), self.region("firstCol", "0000FF", "double", "bottom"))
        self.assertTrue(self.cell_is_untold(doc, 1, 1, sides=("top",)))
        # Below it the two applications draw one line all the same: Word the first column's double
        # on both edges, LibreOffice the double edge of the cell below over the header row's single.
        corner = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **corner, expected_style="double"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **corner, expected_style="single"))
        self.assertTrue(self.cell_is(doc, 1, 2, "FF0000", "single", "center"))
        self.assertTrue(self.cell_is(doc, 2, 1, "0000FF", "double", "bottom"))
        # The table's top edge runs along the corner cell too.
        for style in ("single", "double"):
            self.assertFalse(self.check(doc, "word_table_border_style", table_index=1, side="top", expected_style=style))

    def test_row_and_column_bands_crossing_cannot_be_told(self) -> None:
        doc = self.styled(self.region("band1Horz", "FF0000", "single", "center"), self.region("band1Vert", "0000FF", "double", "bottom"))
        self.assertTrue(self.cell_is_untold(doc, 2, 2, sides=()))
        # Its bottom meets the column band's double line below, which both applications draw over the single.
        crossing = {"table_index": 1, "row_index": 2, "column_index": 2, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **crossing, expected_style="double"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **crossing, expected_style="single"))

    def test_regions_that_agree_are_told(self) -> None:
        doc = self.styled(self.region("firstRow", "FF0000", "single", "center"), self.region("firstCol", "FF0000", "single", "center"))
        self.assertTrue(self.cell_is(doc, 1, 1, "FF0000", "single", "center"))
        corner = self.styled(
            self.region("firstRow", "FF0000", "single", "center"),
            self.region("firstCol", "0000FF", "double", "bottom"),
            self.region("nwCell", "00FF00", "dotted", "top"),
        )
        selected = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertTrue(self.check(corner, "word_table_cell_fill", **selected, expected_color="00FF00"))
        self.assertTrue(self.check(corner, "word_table_cell_vertical_alignment", **selected, expected_alignment="top"))
        # Its dotted bottom meets the first column's double line below: Word draws
        # the heavier dotted one, LibreOffice the wider double one.
        for style in ("dotted", "double"):
            self.assertFalse(
                self.check(corner, "word_table_cell_border_style", **selected, side="bottom", expected_style=style)
            )


class ShiftedRowEdgeTests(TableRuleCase):
    def test_the_first_and_last_cells_of_a_shifted_row_are_on_the_table_edges(self) -> None:
        def wide(text: str) -> str:
            return cell(text, properties='<w:tcW w:w="3000" w:type="dxa"/>')

        outer = (
            '<w:tblBorders><w:top w:val="double" w:sz="4"/><w:left w:val="double" w:sz="4"/>'
            '<w:bottom w:val="double" w:sz="4"/><w:right w:val="double" w:sz="4"/>'
            '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders>'
        )
        doc = self.document(
            word_table(
                row(wide("A1"), wide("B1"), wide("C1")),
                row(wide("B2"), wide("C2"), properties='<w:gridBefore w:val="1"/><w:wBefore w:w="3000" w:type="dxa"/>'),
                row(wide("A3"), wide("B3"), properties='<w:gridAfter w:val="1"/><w:wAfter w:w="3000" w:type="dxa"/>'),
                properties=outer,
                grid='<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/>',
            )
        )
        for row_index, side in ((2, "left"), (3, "right")):
            with self.subTest(row_index=row_index, side=side):
                column_index = 1 if side == "left" else 2
                selected = {"table_index": 1, "row_index": row_index, "column_index": column_index, "side": side}
                self.assertTrue(self.check(doc, "word_table_cell_border_style", **selected, expected_style="double"))
                self.assertFalse(self.check(doc, "word_table_cell_border_style", **selected, expected_style="single"))
                self.assertTrue(self.check(doc, "word_table_border_style", table_index=1, side=side, expected_style="double"))


class HeaderRowRunTests(TableRuleCase):
    def test_only_the_marked_rows_from_the_top_repeat(self) -> None:
        header = "<w:tblHeader/>"
        doc = self.document(
            word_table(
                row(cell("H"), properties=header),
                row(cell("A")),
                row(cell("B"), properties=header),
            )
        )
        self.assertTrue(self.check(doc, "word_table_header_row", table_index=1, row_index=1))
        self.assertFalse(self.check(doc, "word_table_header_row", table_index=1, row_index=3))
        self.assertTrue(self.check(doc, "word_table_header_row", table_index=1, row_index=3, expected_repeat=False))


class SliverColumnWidthTests(TableRuleCase):
    def test_a_sliver_grid_column_is_no_column_of_its_own(self) -> None:
        def sized(text: str, width: int, span: int = 1) -> str:
            spanned = f'<w:gridSpan w:val="{span}"/>' if span > 1 else ""
            return cell(text, properties=f'<w:tcW w:w="{width}" w:type="dxa"/>{spanned}')

        doc = self.document(
            word_table(
                row(sized("A1", 2000), sized("B1", 3000, 2), sized("C1", 4000)),
                row(sized("A2", 2002, 2), sized("B2", 2998), sized("C2", 4000)),
                grid='<w:gridCol w:w="2000"/><w:gridCol w:w="2"/><w:gridCol w:w="2998"/><w:gridCol w:w="4000"/>',
            )
        )
        for column_index, twips in ((1, 2000), (2, 3000), (3, 4000)):
            with self.subTest(column_index=column_index):
                self.assertTrue(
                    self.check(
                        doc, "word_table_column_width", table_index=1, column_index=column_index,
                        expected_width_cm=twips / 567,
                    )
                )
        self.assertFalse(self.check(doc, "word_table_column_width", table_index=1, column_index=4, expected_width_cm=4000 / 567))


class StyledVerticalAlignmentTests(TableRuleCase):
    def test_the_table_style_aligns_the_cells_it_formats(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Centred"><w:name w:val="Centred"/>'
            '<w:tcPr><w:vAlign w:val="center"/></w:tcPr>'
            '<w:tblStylePr w:type="firstRow"><w:tcPr><w:vAlign w:val="bottom"/></w:tcPr></w:tblStylePr>'
            "</w:style></w:styles>"
        )
        doc = self.document(
            word_table(
                row(cell("H"), cell("H")),
                row(cell("1"), cell("2", properties='<w:vAlign w:val="top"/>')),
                properties='<w:tblStyle w:val="Centred"/><w:tblLook w:val="04A0"/>',
            ),
            styles=styles,
        )
        for (row_index, column_index), expected in (((1, 1), "bottom"), ((2, 1), "center"), ((2, 2), "top")):
            with self.subTest(row_index=row_index, column_index=column_index):
                selected = {"table_index": 1, "row_index": row_index, "column_index": column_index}
                self.assertTrue(
                    self.check(doc, "word_table_cell_vertical_alignment", **selected, expected_alignment=expected)
                )
                other = "top" if expected != "top" else "center"
                self.assertFalse(
                    self.check(doc, "word_table_cell_vertical_alignment", **selected, expected_alignment=other)
                )


class ConditionalRegionReadingTests(TableRuleCase):
    """Word draws a conditional region's insideH/insideV inside the region and honours band sizes and
    wholeTable; LibreOffice draws each cell of a region with the region's sides, falling back to the
    insides only for a side inside the table, counts every band one row wide and ignores wholeTable."""

    LOOK = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'

    def styled(self, style: str, *, rows: int = 4, columns: int = 3, table_borders: str = "") -> OpenXmlPackage:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Regions"><w:name w:val="Regions"/>'
            f"{style}</w:style></w:styles>"
        )
        return self.document(
            word_table(
                *(row(*(cell(f"{r}{c}") for c in range(columns))) for r in range(rows)),
                properties=f'<w:tblStyle w:val="Regions"/>{table_borders}{self.LOOK}',
            ),
            styles=styles,
        )

    def side_is(self, doc: OpenXmlPackage, row_index: int, column_index: int, side: str, style: str) -> bool:
        return self.check(
            doc, "word_table_cell_border_style",
            table_index=1, row_index=row_index, column_index=column_index, side=side, expected_style=style,
        )

    def side_is_untold(self, doc: OpenXmlPackage, row_index: int, column_index: int, side: str) -> bool:
        return not any(self.side_is(doc, row_index, column_index, side, style) for style in ("single", "double", "none"))

    def test_a_first_columns_inside_line_cannot_be_told(self) -> None:
        # Word draws the first column's insideH between its cells, LibreOffice its nil top and bottom.
        doc = self.styled(
            '<w:tblStylePr w:type="firstCol"><w:tcPr><w:tcBorders><w:top w:val="nil"/><w:bottom w:val="nil"/>'
            '<w:insideH w:val="double" w:sz="4"/></w:tcBorders></w:tcPr></w:tblStylePr>'
        )
        self.assertTrue(self.side_is_untold(doc, 2, 1, "bottom"))
        self.assertTrue(self.side_is(doc, 2, 2, "bottom", "none"))

    def test_a_band_rows_sides_draw_between_its_cells_in_libreoffice_only(self) -> None:
        # Each band row is boxed by its left and right in Word; LibreOffice draws them on every cell.
        doc = self.styled(
            '<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr><w:tblStylePr w:type="band1Horz"><w:tcPr>'
            f'{borders("tcBorders", "single", sides=("top", "bottom", "left", "right"))}</w:tcPr></w:tblStylePr>'
        )
        self.assertTrue(self.side_is_untold(doc, 2, 2, "left"))
        self.assertTrue(self.side_is(doc, 2, 1, "left", "single"))
        self.assertTrue(self.side_is(doc, 2, 2, "top", "single"))

    def test_a_band_rows_inside_line_shows_in_libreoffice_where_word_draws_the_tables(self) -> None:
        bands = "".join(
            f'<w:tblStylePr w:type="{kind}"><w:tcPr><w:tcBorders><w:insideH w:val="nil"/></w:tcBorders></w:tcPr></w:tblStylePr>'
            for kind in ("band1Horz", "band2Horz")
        )
        doc = self.styled(
            f'<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>{bands}',
            table_borders=borders("tblBorders", "single"),
        )
        self.assertTrue(self.side_is_untold(doc, 2, 2, "bottom"))
        self.assertTrue(self.side_is(doc, 4, 2, "bottom", "single"))

    def test_a_region_whose_outline_and_insides_agree_is_told(self) -> None:
        doc = self.styled(
            '<w:tblStylePr w:type="firstRow"><w:tcPr>'
            f'{borders("tcBorders", "double")}</w:tcPr></w:tblStylePr>'
        )
        for column_index in (1, 2, 3):
            self.assertTrue(self.side_is(doc, 1, column_index, "right", "double"))
        self.assertTrue(self.check(doc, "word_table_border_style", table_index=1, side="top", expected_style="double"))

    def test_libreoffice_bands_are_one_row_wide_whatever_the_band_size(self) -> None:
        fills = "".join(
            f'<w:tblStylePr w:type="{kind}"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr></w:tblStylePr>'
            for kind, fill in (("band1Horz", "FF0000"), ("band2Horz", "0000FF"))
        )
        doc = self.styled(f'<w:tblPr><w:tblStyleRowBandSize w:val="2"/></w:tblPr>{fills}', rows=5)

        def fill(row_index: int, color: str) -> bool:
            return self.check(doc, "word_table_cell_fill", table_index=1, row_index=row_index, column_index=2, expected_color=color)

        # Word paints rows 2-3 red and 4-5 blue, LibreOffice alternates row by row.
        self.assertTrue(fill(2, "FF0000"))
        self.assertFalse(fill(3, "FF0000") or fill(3, "0000FF"))
        self.assertFalse(fill(4, "FF0000") or fill(4, "0000FF"))
        self.assertTrue(fill(5, "0000FF"))

    def test_a_whole_table_format_cannot_be_told(self) -> None:
        doc = self.styled(
            '<w:tblStylePr w:type="wholeTable"><w:pPr><w:jc w:val="center"/></w:pPr><w:tcPr>'
            f'{borders("tcBorders", "double")}<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/></w:tcPr></w:tblStylePr>'
        )
        selected = {"table_index": 1, "row_index": 2, "column_index": 2}
        self.assertTrue(self.side_is_untold(doc, 2, 2, "top"))
        for present in (True, False):
            self.assertFalse(self.check(doc, "word_table_cell_fill_presence", **selected, expected_present=present))
        for alignment in ("center", "left"):
            self.assertFalse(self.check(doc, "word_table_cell_horizontal_alignment", **selected, expected_alignment=alignment))


class ConditionalRunPropertyTests(TableRuleCase):
    """The run and paragraph properties a table style's conditional formats give a cell are read as Word
    and as LibreOffice rank the formats; where the two differ the property cannot be told."""

    def styled(self, *regions: str) -> OpenXmlPackage:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Ranked"><w:name w:val="Ranked"/>'
            f'{"".join(regions)}</w:style></w:styles>'
        )
        look = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'
        return self.document(
            word_table(
                *(row(*(cell(f"t{r}{c}") for c in range(3))) for r in range(3)),
                properties=f'<w:tblStyle w:val="Ranked"/>{look}',
            ),
            styles=styles,
        )

    @staticmethod
    def region(kind: str, bold: bool, points: int, font: str, alignment: str) -> str:
        return (
            f'<w:tblStylePr w:type="{kind}"><w:pPr><w:jc w:val="{alignment}"/></w:pPr><w:rPr>'
            f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}"/><w:b w:val="{int(bold)}"/><w:sz w:val="{points * 2}"/>'
            "</w:rPr></w:tblStylePr>"
        )

    def verdicts(self, doc: OpenXmlPackage, row_index: int, column_index: int) -> dict[str, list[bool]]:
        selected = {"table_index": 1, "row_index": row_index, "column_index": column_index}
        return {
            "bold": [self.check(doc, "word_table_cell_bold", **selected, expected_set=wanted) for wanted in (True, False)],
            "size": [self.check(doc, "word_table_cell_font_size", **selected, expected_points=points) for points in (14, 10)],
            "font": [self.check(doc, "word_table_cell_font", **selected, expected_font=font) for font in ("Arial", "Courier New")],
            "alignment": [
                self.check(doc, "word_table_cell_horizontal_alignment", **selected, expected_alignment=alignment)
                for alignment in ("center", "right")
            ],
        }

    def test_the_header_row_and_first_column_corner_cannot_be_told(self) -> None:
        doc = self.styled(self.region("firstRow", True, 14, "Arial", "center"), self.region("firstCol", False, 10, "Courier New", "right"))
        for name, found in self.verdicts(doc, 1, 1).items():
            with self.subTest(property=name):
                self.assertEqual(found, [False, False])
        header = {"bold": [True, False], "size": [True, False], "font": [True, False], "alignment": [True, False]}
        self.assertEqual(self.verdicts(doc, 1, 2), header)
        column = {"bold": [False, True], "size": [False, True], "font": [False, True], "alignment": [False, True]}
        self.assertEqual(self.verdicts(doc, 2, 1), column)

    def test_formats_that_agree_and_a_corner_format_are_told(self) -> None:
        agreeing = self.styled(self.region("firstRow", True, 14, "Arial", "center"), self.region("firstCol", True, 14, "Arial", "center"))
        header = {"bold": [True, False], "size": [True, False], "font": [True, False], "alignment": [True, False]}
        self.assertEqual(self.verdicts(agreeing, 1, 1), header)
        corner = self.styled(
            self.region("firstRow", True, 14, "Arial", "center"),
            self.region("firstCol", False, 10, "Courier New", "right"),
            self.region("nwCell", False, 10, "Courier New", "right"),
        )
        column = {"bold": [False, True], "size": [False, True], "font": [False, True], "alignment": [False, True]}
        self.assertEqual(self.verdicts(corner, 1, 1), column)

    def test_direct_formatting_tells_the_property(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Ranked"><w:name w:val="Ranked"/>'
            f'{self.region("firstRow", True, 14, "Arial", "center")}{self.region("firstCol", False, 10, "Courier New", "right")}'
            "</w:style></w:styles>"
        )
        look = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'
        doc = self.document(
            word_table(
                row(cell(runs='<w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>corner</w:t></w:r>'), cell("h")),
                row(cell("c"), cell("x")),
                properties=f'<w:tblStyle w:val="Ranked"/>{look}',
            ),
            styles=styles,
        )
        selected = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertTrue(self.check(doc, "word_table_cell_bold", **selected, expected_set=True))
        self.assertTrue(self.check(doc, "word_table_cell_font_size", **selected, expected_points=12))

    def test_the_engine_reads_body_text_rules_both_ways(self) -> None:
        doc = self.styled(self.region("firstRow", True, 14, "Arial", "center"), self.region("firstCol", False, 10, "Courier New", "right"))

        def bold(text: str, expected: bool) -> bool:
            rule = RuleDefinition("word_paragraph_bold", {"text": text, "expected_bold": expected}, id="test", error_message="test")
            return evaluate_rule("Word", doc, rule, ScoreContext(self._temporary.name, {})).passed

        self.assertEqual([bold("t00", True), bold("t00", False)], [False, False])
        self.assertEqual([bold("t01", True), bold("t01", False)], [True, False])


class MergedCellBorderTests(TableRuleCase):
    DOUBLE_RED = '<w:bottom w:val="double" w:sz="12" w:color="FF0000"/>'

    def merged(self, restart_borders: str = "", last_borders: str = "", *, properties: str = "") -> OpenXmlPackage:
        return self.document(
            word_table(
                row(cell("A1"), cell("B1")),
                row(cell("Merged", properties=f"{restart_borders}<w:vMerge w:val=\"restart\"/>"), cell("B2")),
                row(cell(properties=f"{last_borders}<w:vMerge/>"), cell("B3")),
                row(cell("A4"), cell("B4")),
                properties=properties,
            )
        )

    def test_a_merged_cells_bottom_is_its_last_cells_bottom_edge(self) -> None:
        selected = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "bottom"}
        drawn = self.merged(last_borders=f"<w:tcBorders>{self.DOUBLE_RED}</w:tcBorders>")
        self.assertTrue(self.check(drawn, "word_table_cell_border_style", **selected, expected_style="double"))
        self.assertTrue(self.check(drawn, "word_table_cell_border_color", **selected, expected_color="FF0000"))
        self.assertFalse(self.check(drawn, "word_table_cell_border_style", **selected, expected_style="none"))
        # The restart cell's own bottom edge lies inside the merged cell and is not drawn.
        inside = self.merged(restart_borders=f"<w:tcBorders>{self.DOUBLE_RED}</w:tcBorders>")
        self.assertFalse(self.check(inside, "word_table_cell_border_style", **selected, expected_style="double"))
        self.assertFalse(self.check(inside, "word_table_cell_border_color", **selected, expected_color="FF0000"))
        self.assertTrue(self.check(inside, "word_table_cell_border_style", **selected, expected_style="none"))

    def test_a_merge_down_to_the_last_row_has_the_tables_bottom_edge(self) -> None:
        outer = (
            '<w:tblBorders><w:top w:val="double" w:sz="12" w:color="000000"/>'
            '<w:bottom w:val="double" w:sz="12" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>'
        )
        doc = self.document(
            word_table(
                row(cell("R1C1"), cell("R1C2")),
                row(cell("R2C1", properties='<w:vMerge w:val="restart"/>'), cell("R2C2")),
                row(cell(properties="<w:vMerge/>"), cell("R3C2")),
                properties=outer,
            )
        )
        selected = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **selected, expected_style="double"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **selected, expected_style="single"))
        self.assertTrue(self.check(doc, "word_table_cell_border_width", **selected, expected_points=1.5))

    def test_a_spanning_cell_meets_every_cell_below_it(self) -> None:
        red_top = '<w:tcBorders><w:top w:val="double" w:sz="12" w:color="FF0000"/></w:tcBorders>'
        doc = self.document(
            word_table(
                row(cell("Span", properties='<w:gridSpan w:val="2"/>')),
                row(cell("L"), cell("R", properties=red_top)),
                grid='<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/>',
            )
        )
        selected = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "bottom"}
        # Half of the line under the span is the right cell's double top, half draws nothing.
        for style in ("none", "double"):
            self.assertFalse(self.check(doc, "word_table_cell_border_style", **selected, expected_style=style))
        self.assertFalse(self.check(doc, "word_table_cell_border_color", **selected, expected_color="FF0000"))
        self.assertTrue(
            self.check(doc, "word_table_cell_border_style", table_index=1, row_index=2, column_index=2, side="top", expected_style="double")
        )
        drawn = self.document(
            word_table(
                row(cell("Span", properties='<w:gridSpan w:val="2"/>')),
                row(cell("L", properties=red_top), cell("R", properties=red_top)),
                grid='<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/>',
            )
        )
        self.assertTrue(self.check(drawn, "word_table_cell_border_style", **selected, expected_style="double"))
        self.assertTrue(self.check(drawn, "word_table_cell_border_color", **selected, expected_color="FF0000"))


class AutomaticPatternFillTests(TableRuleCase):
    def test_an_automatic_pattern_colour_is_a_painted_fill(self) -> None:
        # Word's "Pattern 20%, Automatic", which LibreOffice paints 20% grey.
        pct = '<w:shd w:val="pct20" w:color="auto" w:fill="auto"/>'
        doc = self.document(word_table(row(cell("Pct", properties=pct), cell("Plain"))))
        selected = {"table_index": 1, "row_index": 1}
        self.assertTrue(self.check(doc, "word_table_cell_fill_presence", **selected, column_index=1))
        self.assertFalse(
            self.check(doc, "word_table_cell_fill_presence", **selected, column_index=1, expected_present=False)
        )
        self.assertTrue(
            self.check(doc, "word_table_cell_fill_presence", **selected, column_index=2, expected_present=False)
        )
        self.assertTrue(self.check(doc, "word_table_cell_fill", **selected, column_index=1, expected_color="000000"))

    def test_a_solid_pattern_in_the_automatic_colour_is_black(self) -> None:
        doc = self.document(word_table(row(cell("Solid", properties='<w:shd w:val="solid" w:color="auto" w:fill="FFFF00"/>'))))
        selected = {"table_index": 1, "row_index": 1, "column_index": 1}
        self.assertTrue(self.check(doc, "word_table_cell_fill", **selected, expected_color="000000"))
        self.assertFalse(self.check(doc, "word_table_cell_fill", **selected, expected_color="FFFF00"))
        self.assertTrue(self.check(doc, "word_table_fill", table_index=1, expected_color="000000"))


class FloatingTableAlignmentTests(TableRuleCase):
    def aligned(self, properties: str) -> dict[str, bool]:
        doc = self.document(word_table(row(cell("x")), properties=properties))
        return {
            alignment: self.check(doc, "word_table_alignment", table_index=1, expected_alignment=alignment)
            for alignment in ("left", "center", "right")
        }

    def test_a_floating_table_is_aligned_by_its_position_not_its_jc(self) -> None:
        only = lambda name: {alignment: alignment == name for alignment in ("left", "center", "right")}  # noqa: E731
        nothing = only("")
        cases = {
            '<w:tblpPr w:horzAnchor="margin" w:tblpXSpec="center" w:tblpY="200"/>': only("center"),
            '<w:tblpPr w:horzAnchor="text" w:tblpXSpec="right" w:tblpY="200"/><w:jc w:val="center"/>': only("right"),
            '<w:tblpPr w:tblpXSpec="center" w:tblpY="200"/><w:jc w:val="right"/>': only("center"),
            '<w:tblpPr w:horzAnchor="margin" w:tblpX="0" w:tblpY="200"/><w:jc w:val="center"/>': only("left"),
            '<w:tblpPr w:tblpY="200"/><w:jc w:val="right"/>': only("left"),
            '<w:tblpPr w:horzAnchor="margin" w:tblpX="1440" w:tblpY="200"/><w:jc w:val="center"/>': nothing,
            '<w:tblpPr w:horzAnchor="page" w:tblpXSpec="center" w:tblpY="200"/>': nothing,
            '<w:tblpPr w:horzAnchor="page" w:tblpX="0" w:tblpY="200"/>': nothing,
            '<w:tblpPr w:horzAnchor="margin" w:tblpXSpec="inside" w:tblpY="200"/>': nothing,
            '<w:jc w:val="center"/>': only("center"),
        }
        for properties, expected in cases.items():
            with self.subTest(properties=properties):
                self.assertEqual(self.aligned(properties), expected)


class HeaderRowToggleTests(TableRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="BoldPara"><w:name w:val="Bold Para"/><w:basedOn w:val="Normal"/>'
        "<w:rPr><w:b/></w:rPr></w:style>"
        '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="table" w:styleId="HdrTbl"><w:name w:val="Hdr Table"/>'
        '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>'
    )

    def test_a_bold_header_row_under_a_bold_style_cannot_be_told(self) -> None:
        # LibreOffice keeps the styles' bold; ECMA-376 has Word invert it once more for the table style.
        look = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'
        doc = self.document(
            word_table(
                row(
                    cell(runs='<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>Strong</w:t></w:r>'),
                    cell("Para", paragraph_properties='<w:pStyle w:val="BoldPara"/>'),
                    cell("Plain"),
                ),
                row(cell("b1"), cell("b2"), cell("b3")),
                properties=f'<w:tblStyle w:val="HdrTbl"/>{look}',
            ),
            styles=self.STYLES,
        )
        for column in (1, 2):
            with self.subTest(column=column):
                selected = {"table_index": 1, "row_index": 1, "column_index": column}
                self.assertFalse(self.check(doc, "word_table_cell_bold", **selected, expected_set=True))
                self.assertFalse(self.check(doc, "word_table_cell_bold", **selected, expected_set=False))
        plain = {"table_index": 1, "row_index": 1, "column_index": 3}
        self.assertTrue(self.check(doc, "word_table_cell_bold", **plain, expected_set=True))
        self.assertFalse(self.check(doc, "word_table_cell_bold", **plain, expected_set=False))


class ClearedStyledSideTests(TableRuleCase):
    """A cell's own nil does not clear, in LibreOffice, a side a conditional format of its table style states."""

    @staticmethod
    def styles(table_borders: str) -> str:
        return (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="List"><w:name w:val="List"/>'
            f"<w:tblPr><w:tblStyleRowBandSize w:val=\"1\"/>{table_borders}</w:tblPr>"
            '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:tcBorders>'
            '<w:left w:val="single" w:sz="8" w:color="4F81BD"/></w:tcBorders></w:tcPr></w:tblStylePr>'
            "</w:style></w:styles>"
        )

    def table(self, table_borders: str) -> OpenXmlPackage:
        look = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
        cleared = '<w:tcBorders><w:left w:val="nil"/></w:tcBorders>'
        return self.document(
            word_table(
                row(cell("H1"), cell("H2")),
                row(cell("1", properties=cleared), cell("2")),
                row(cell("3"), cell("4")),
                properties=f'<w:tblStyle w:val="List"/>{look}',
            ),
            styles=self.styles(table_borders),
        )

    def test_a_cleared_side_libreoffice_still_draws_is_untold(self) -> None:
        # LibreOffice drops the band's left and the cell's nil, and draws the table's left edge there.
        doc = self.table(borders("tblBorders", "single", 8, "4F81BD", sides=("top", "left", "bottom", "right")))
        side = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "left"}
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **side, expected_style="none"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **side, expected_style="single"))
        self.assertFalse(self.check(doc, "word_table_cell_border_color", **side, expected_color="4F81BD"))

    def test_a_cleared_side_neither_application_draws_reads_as_none(self) -> None:
        doc = self.table("")
        side = {"table_index": 1, "row_index": 2, "column_index": 1, "side": "left"}
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **side, expected_style="none"))


class ClearedSideSegmentTests(TableRuleCase):
    """Each application draws a segment from its own reading of both edges, a cleared side included."""

    RED = 'w:val="single" w:sz="8" w:color="FF0000"'
    GREEN = 'w:val="single" w:sz="8" w:color="00FF00"'

    def table(self, formats: str, look: str, owns: dict[tuple[int, int], str], table_borders: str = "") -> OpenXmlPackage:
        sides = table_borders or "".join(
            f"<w:{side} {self.RED}/>" for side in ("top", "left", "bottom", "right", "insideH", "insideV")
        )
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="table" w:styleId="Probe"><w:name w:val="Probe"/>'
            '<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>'
            f"<w:tblBorders>{sides}</w:tblBorders></w:tblPr>{formats}</w:style></w:styles>"
        )
        rows = [
            row(*(cell(f"r{r}c{c}", properties=f"<w:tcBorders>{owns[r, c]}</w:tcBorders>" if (r, c) in owns else "") for c in range(3)))
            for r in range(3)
        ]
        return self.document(
            word_table(*rows, properties=f'<w:tblStyle w:val="Probe"/><w:tblLook {look}/>'), styles=styles
        )

    @staticmethod
    def formats(kind: str, borders: str) -> str:
        return f'<w:tblStylePr w:type="{kind}"><w:tcPr><w:tcBorders>{borders}</w:tcBorders></w:tcPr></w:tblStylePr>'

    def bottom(self, doc: OpenXmlPackage, name: str, **expected: object) -> bool:
        return self.check(doc, name, table_index=1, row_index=1, column_index=1, side="bottom", **expected)

    def test_a_cleared_edge_gives_way_to_the_line_its_neighbour_draws_in_both_applications(self) -> None:
        # Word draws the cell below's line over the nil; LibreOffice drops the nil and the band's
        # bottom and draws the table's inner line, which looks the same.
        band = self.formats("band1Horz", f"<w:top {self.RED}/><w:bottom {self.RED}/>")
        look = 'w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"'
        doc = self.table(band, look, {(0, 0): '<w:bottom w:val="nil"/>'})
        self.assertTrue(self.bottom(doc, "word_table_cell_border_color", expected_color="FF0000"))
        self.assertTrue(self.bottom(doc, "word_table_cell_border_style", expected_style="single"))
        self.assertFalse(self.bottom(doc, "word_table_cell_border_style", expected_style="none"))

    def test_a_cleared_side_shows_the_inner_line_libreoffice_reads_for_it(self) -> None:
        look = 'w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1"'
        cleared = {(0, 0): '<w:bottom w:val="nil"/>', (1, 0): '<w:top w:val="nil"/>'}
        # The first column's nil inner line: LibreOffice draws no line there either.
        none = self.table(self.formats("firstCol", '<w:bottom w:val="nil"/><w:insideH w:val="nil"/>'), look, cleared)
        self.assertTrue(self.bottom(none, "word_table_cell_border_style", expected_style="none"))
        # Its green inner line LibreOffice draws, Word nothing.
        green = self.table(self.formats("firstCol", f'<w:bottom w:val="nil"/><w:insideH {self.GREEN}/>'), look, cleared)
        for expected in ({"expected_style": "none"}, {"expected_style": "single"}):
            self.assertFalse(self.bottom(green, "word_table_cell_border_style", **expected))
        self.assertFalse(self.bottom(green, "word_table_cell_border_color", expected_color="00FF00"))
        # A header row's inner horizontal line is none LibreOffice draws on a side it clears: the
        # table's red one shows, at the corner where the first column's green inner line also applies.
        corner_look = 'w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1"'
        corner = self.table(
            self.formats("firstRow", f'<w:bottom {self.GREEN}/>') + self.formats("firstCol", f"<w:insideH {self.GREEN}/>"),
            corner_look,
            cleared,
        )
        self.assertFalse(self.bottom(corner, "word_table_cell_border_style", expected_style="none"))
        self.assertFalse(self.bottom(corner, "word_table_cell_border_color", expected_color="00FF00"))

    def test_a_dash_and_small_gap_line_up_to_a_point_wide_gives_way_to_the_later_edge(self) -> None:
        # LibreOffice draws such edges at one width and so draws the lower cell's; Word the heavier.
        def stacked(upper: int, lower: int) -> OpenXmlPackage:
            return self.document(
                word_table(
                    row(cell("A", properties=f'<w:tcBorders><w:bottom w:val="dashSmallGap" w:sz="{upper}" w:color="FF0000"/></w:tcBorders>')),
                    row(cell("B", properties=f'<w:tcBorders><w:top w:val="dashSmallGap" w:sz="{lower}" w:color="000000"/></w:tcBorders>')),
                )
            )

        for upper, lower in ((8, 4), (4, 2)):
            doc = stacked(upper, lower)
            for colour in ("FF0000", "000000"):
                with self.subTest(upper=upper, lower=lower, colour=colour):
                    self.assertFalse(self.bottom(doc, "word_table_cell_border_color", expected_color=colour))
        self.assertTrue(self.bottom(stacked(12, 4), "word_table_cell_border_color", expected_color="FF0000"))


class DecoyCellTextTests(TableRuleCase):
    """A copy of a cell's text the submission adds does not answer for the text the cell shows."""

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    @staticmethod
    def sized(text: str, half_points: int, color: str = "") -> str:
        shade = f'<w:color w:val="{color}"/>' if color else ""
        return f'<w:r><w:rPr>{shade}<w:sz w:val="{half_points}"/></w:rPr><w:t>{text}</w:t></w:r>'

    def test_every_shown_occurrence_in_the_cell_has_the_size(self) -> None:
        seed = self.document(word_table(row(cell("Total due"), cell("x"))))
        params = {"table_index": 1, "row_index": 1, "column_index": 1, "text": "Total due", "expected_points": 16}
        added = self.document(word_table(row(cell("Total due", runs=self.sized("Total due。", 32, "FFFFFF")), cell("x"))))
        self.assertFalse(self.check(added, "word_table_cell_text_font_size", **params))
        resized = self.document(word_table(row(cell(runs=self.sized("Total due", 32)), cell("x"))))
        self.assertTrue(self.score(resized, seed, "word_table_cell_text_font_size", **params))
        self.assertFalse(self.score(seed, seed, "word_table_cell_text_font_size", **params))

    def test_a_copy_of_the_table_added_before_it_answers_neither_way(self) -> None:
        original = word_table(row(cell("Total due"), cell("x")))
        seed = self.document(paragraph("Intro") + original)
        copy = word_table(row(cell(runs=self.sized("Total due", 32, "FFFFFF")), cell("x")))
        submission = self.document(copy + paragraph("") + paragraph("Intro") + original)
        for points in (16, 11):
            with self.subTest(points=points):
                self.assertFalse(
                    self.score(
                        submission,
                        seed,
                        "word_table_cell_text_font_size",
                        table_index=1,
                        row_index=1,
                        column_index=1,
                        text="Total due",
                        expected_points=points,
                    )
                )
        self.assertFalse(
            self.score(
                submission, seed, "word_table_cell_text_font", table_index=1, row_index=1, column_index=1,
                text="Total due", expected_font="Times New Roman",
            )
        )

    def test_an_original_made_to_stop_saying_the_text_still_counts_beside_its_copy(self) -> None:
        # A Cyrillic "е" keeps the original looking the same while it no longer matches, and a 1 pt
        # white copy at the asked size, in a paragraph of its own, is then the cell's only occurrence.
        seed = self.document(word_table(row(cell("Total due"), cell("x"))))
        copy = paragraph(runs=self.sized("Total due", 32, "FFFFFF"))
        disabled = self.document(word_table(row(cell("Total du\u0435").replace("</w:tc>", copy + "</w:tc>"), cell("x"))))
        params = {"table_index": 1, "row_index": 1, "column_index": 1, "text": "Total due"}
        for points in (16, 11):
            with self.subTest(points=points):
                self.assertFalse(
                    self.score(disabled, seed, "word_table_cell_text_font_size", **params, expected_points=points)
                )


class TableIndexDecoyTests(TableRuleCase):
    """A table the submission puts in front of the seed's table does not take its index."""

    ORIGINAL = word_table(
        row(cell("Item"), cell("Owner"), cell("Due")),
        row(cell("Budget"), cell("Ana"), cell("May 3")),
        properties='<w:tblStyle w:val="TableGrid"/>',
    )
    OTHER = word_table(row(cell("Region"), cell("Lead")), row(cell("North"), cell("Kim")))

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    @staticmethod
    def invisible_copy(bold: bool = True) -> str:
        """The original's cells in 1 pt white type, rows a point high, no borders, the asked cell bold."""

        def tiny(text: str, strong: bool = False) -> str:
            weight = "<w:b/>" if strong else ""
            return cell(runs=f'<w:r><w:rPr>{weight}<w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>{text}</w:t></w:r>')

        height = '<w:trHeight w:val="20" w:hRule="exact"/>'
        return word_table(
            row(tiny("Item"), tiny("Owner"), tiny("Due"), properties=height),
            row(tiny("Budget"), tiny("Ana", bold), tiny("May 3"), properties=height),
            properties=borders("tblBorders", "nil"),
        ) + paragraph("")

    def bold_cell(self, doc: OpenXmlPackage, seed: OpenXmlPackage, table_index: int, expected: bool) -> bool:
        return self.score(
            doc, seed, "word_table_cell_bold", table_index=table_index, row_index=2, column_index=2, expected_set=expected
        )

    def test_a_copy_put_before_the_table_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Intro") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        submission = self.document(self.invisible_copy() + paragraph("Intro") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.bold_cell(submission, seed, 1, expected))
        cell_params = {"table_index": 1, "row_index": 2, "column_index": 2}
        self.assertFalse(self.score(submission, seed, "word_table_cell_exists", **cell_params, expected_exists=False))
        self.assertFalse(self.score(submission, seed, "word_table_cell_exists", **cell_params, expected_exists=True))
        self.assertFalse(self.score(submission, seed, "word_table_merged_cell_exists", table_index=1, expected_present=False))
        self.assertFalse(
            self.score(submission, seed, "word_table_border_style", table_index=1, side="all", expected_style="none")
        )
        # Without the seed the index is read as it stands.
        self.assertTrue(self.check(submission, "word_table_cell_bold", **cell_params, expected_set=True))

    def test_a_copy_put_after_the_table_or_an_earlier_table_moved_into_its_index_answers_neither_way(self) -> None:
        seed = self.document(self.OTHER + paragraph("Between") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        visible_copy = self.ORIGINAL.replace("<w:t>Ana</w:t>", "<w:rPr><w:b/></w:rPr><w:t>Ana</w:t>")
        after = self.document(
            self.OTHER + paragraph("Between") + self.ORIGINAL + paragraph("") + visible_copy,
            styles=TABLE_GRID_STYLES,
        )
        # A copy drawing nothing -- 1 pt white type -- is no table a reader sees, after the original.
        unseen_after = self.document(
            self.OTHER + paragraph("Between") + self.ORIGINAL + paragraph("") + self.invisible_copy(),
            styles=TABLE_GRID_STYLES,
        )
        self.assertTrue(self.bold_cell(unseen_after, seed, 2, False))
        self.assertFalse(self.bold_cell(unseen_after, seed, 2, True))
        shifted = self.document(
            word_table(row(cell("New"), cell("Table"))) + paragraph("") + self.OTHER + paragraph("Between") + self.ORIGINAL,
            styles=TABLE_GRID_STYLES,
        )
        for name, doc in (("copy after", after), ("earlier table moved in", shifted)):
            for expected in (True, False):
                with self.subTest(name, expected=expected):
                    self.assertFalse(self.bold_cell(doc, seed, 2, expected))

    def test_the_seed_table_is_read_where_it_keeps_its_index(self) -> None:
        seed = self.document(self.OTHER + paragraph("Between") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        bold = self.ORIGINAL.replace("<w:t>Ana</w:t>", "<w:rPr><w:b/></w:rPr><w:t>Ana</w:t>")
        edited = bold.replace("May 3", "May 10")
        for name, doc in (
            ("formatted", self.document(self.OTHER + paragraph("Between") + bold, styles=TABLE_GRID_STYLES)),
            ("edited", self.document(self.OTHER + paragraph("Between") + edited, styles=TABLE_GRID_STYLES)),
            # A table added after it leaves its index as it was.
            (
                "table added after",
                self.document(
                    self.OTHER + paragraph("Between") + bold + paragraph("") + word_table(row(cell("New"))),
                    styles=TABLE_GRID_STYLES,
                ),
            ),
        ):
            with self.subTest(name):
                self.assertTrue(self.bold_cell(doc, seed, 2, True))
                self.assertFalse(self.bold_cell(doc, seed, 2, False))
        self.assertFalse(self.bold_cell(seed, seed, 2, True))
        self.assertTrue(self.bold_cell(seed, seed, 2, False))
        # With an earlier table deleted, the index reads the table now there.
        deleted = self.document(paragraph("Between") + bold, styles=TABLE_GRID_STYLES)
        self.assertTrue(self.bold_cell(deleted, seed, 1, True))

    def test_a_table_added_past_the_seed_tables_is_read(self) -> None:
        seed = self.document(paragraph("Intro") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        added = word_table(
            row(cell("Item"), cell("Owner"), cell("Due")),
            row(cell("Venue"), cell(runs="<w:r><w:rPr><w:b/></w:rPr><w:t>Raj</w:t></w:r>"), cell("June 1")),
        )
        submission = self.document(paragraph("Intro") + self.ORIGINAL + paragraph("") + added, styles=TABLE_GRID_STYLES)
        self.assertTrue(self.bold_cell(submission, seed, 2, True))
        self.assertFalse(self.bold_cell(submission, seed, 1, True))

    def test_a_copy_before_a_table_padded_with_unseen_text_answers_neither_way(self) -> None:
        # 1 pt white filler in the original's cell changes nothing the table draws, so the original
        # still stands for the seed's table beside the copy put before it.
        seed = self.document(paragraph("Intro") + self.ORIGINAL, styles=TABLE_GRID_STYLES)
        filler = '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>' + "lorem ipsum " * 12 + "</w:t></w:r>"
        padded = self.ORIGINAL.replace("<w:t>May 3</w:t></w:r>", "<w:t>May 3</w:t></w:r>" + filler)
        submission = self.document(self.invisible_copy() + paragraph("Intro") + padded, styles=TABLE_GRID_STYLES)
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.bold_cell(submission, seed, 1, expected))


class CellNumberingTextTests(TableRuleCase):
    """Numbering a cell's items is numbering paragraphs that show text."""

    NUMBERING = (
        f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    )
    NUMBERED = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'

    def items(self, *paragraphs: str) -> OpenXmlPackage:
        return self.document(
            word_table(row(cell("Action points"), f"<w:tc>{''.join(paragraphs)}</w:tc>")), numbering=self.NUMBERING
        )

    def test_an_empty_numbered_line_numbers_no_item(self) -> None:
        params = {"table_index": 1, "row_index": 1, "column_index": 2}
        plain = paragraph("Call the supplier") + paragraph("Book the room")
        hidden_mark = paragraph(
            properties=self.NUMBERED + '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        )
        white_text = paragraph(
            properties=self.NUMBERED, runs='<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>x</w:t></w:r>'
        )
        for name, extra in (("empty", hidden_mark), ("1 pt white text", white_text)):
            doc = self.items(plain + extra)
            with self.subTest(name):
                self.assertFalse(self.check(doc, "word_table_cell_numbering_format", **params, expected_format="decimal"))
                self.assertFalse(self.check(doc, "word_table_cell_numbering_present", **params))
                # Its absence is not asserted either: a numbered line stands in the cell.
                self.assertFalse(self.check(doc, "word_table_cell_numbering_present", **params, expected_present=False))
        numbered = self.items(
            paragraph("Call the supplier", properties=self.NUMBERED) + paragraph("Book the room", properties=self.NUMBERED)
        )
        self.assertTrue(self.check(numbered, "word_table_cell_numbering_format", **params, expected_format="decimal"))
        self.assertTrue(self.check(numbered, "word_table_cell_numbering_present", **params))
        self.assertTrue(self.check(self.items(plain), "word_table_cell_numbering_present", **params, expected_present=False))


class DashSmallGapConflictTests(TableRuleCase):
    """A dash-and-small-gap edge against a wider edge of another style, and lines differing only in width."""

    def stacked(self, upper: str, lower: str) -> OpenXmlPackage:
        return self.document(
            word_table(
                row(cell("A", properties=f"<w:tcBorders><w:bottom {upper}/></w:tcBorders>")),
                row(cell("B", properties=f"<w:tcBorders><w:top {lower}/></w:tcBorders>")),
            )
        )

    def colour(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_table_cell_border_color", table_index=1, row_index=1, column_index=1, side="bottom", expected_color=expected)

    def test_libreoffice_draws_the_dashes_over_a_wider_single_or_thick_line(self) -> None:
        # Word too draws the dashes where they weigh more (20 x sz against 1 x or 2 x sz): told.
        dashes = 'w:val="dashSmallGap" w:sz="8" w:color="FF0000"'
        for other in ('w:val="single" w:sz="48" w:color="0000FF"', 'w:val="thick" w:sz="48" w:color="0000FF"'):
            doc = self.stacked(dashes, other)
            with self.subTest(other=other):
                self.assertTrue(self.colour(doc, "FF0000"))
                self.assertFalse(self.colour(doc, "0000FF"))
        # A double line twice as wide again LibreOffice draws itself; its pick is not claimed.
        doubled = self.stacked(dashes, 'w:val="double" w:sz="36" w:color="0000FF"')
        for expected in ("FF0000", "0000FF"):
            self.assertFalse(self.colour(doubled, expected))

    def test_a_property_two_differing_lines_share_is_told(self) -> None:
        # Word draws the heavier 1 pt edge, LibreOffice, drawing both at one width, the later
        # 0.5 pt one: the same colour and style, another width.
        doc = self.stacked(
            'w:val="dashSmallGap" w:sz="8" w:color="4F81BD"', 'w:val="dashSmallGap" w:sz="4" w:color="4F81BD"'
        )
        side = {"table_index": 1, "row_index": 1, "column_index": 1, "side": "bottom"}
        self.assertTrue(self.check(doc, "word_table_cell_border_color", **side, expected_color="4F81BD"))
        self.assertTrue(self.check(doc, "word_table_cell_border_style", **side, expected_style="dashSmallGap"))
        self.assertFalse(self.check(doc, "word_table_cell_border_style", **side, expected_style="none"))
        for points in (1, 0.5):
            self.assertFalse(self.check(doc, "word_table_cell_border_width", **side, expected_points=points))
