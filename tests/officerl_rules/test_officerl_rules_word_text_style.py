from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

import docx
from docx.enum.style import WD_STYLE_TYPE

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import text_style
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle
from taskgen.core.schema import validate_json_instance

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
V = "urn:schemas-microsoft-com:vml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NAMESPACES = (
    f'xmlns:w="{W}" xmlns:r="{R}" xmlns:a="{A}" '
    f'xmlns:wp="{WP}" xmlns:wps="{WPS}" xmlns:pic="{PIC}" xmlns:v="{V}" '
    f'xmlns:mc="{MC}" xmlns:wpg="{WPG}"'
)


def paragraph(text: str = "", *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


class TextStyleRuleCase(unittest.TestCase):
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
        settings: str = "",
        relationships: str = "",
        parts: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        written = {"styles": True, "numbering": bool(numbering), "settings": bool(settings)}
        relationships += "".join(
            f'<Relationship Id="rId{kind}" Type="{R}/{kind}" Target="{kind}.xml"/>'
            for kind, present in written.items()
            if present or f"word/{kind}.xml" in (parts or {})
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>",
            )
            archive.writestr(
                "word/styles.xml",
                styles or f'<w:styles xmlns:w="{W}"/>',
            )
            if numbering:
                archive.writestr("word/numbering.xml", numbering)
            if settings:
                archive.writestr("word/settings.xml", settings)
            archive.writestr(
                "word/_rels/document.xml.rels",
                (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/'
                    'package/2006/relationships">'
                )
                + relationships
                + "</Relationships>",
            )
            for part_path, content in (parts or {}).items():
                archive.writestr(part_path, content)
        return OpenXmlPackage(path)

    def library_document(self, document: docx.document.Document) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"library{self._count}.docx"
        document.save(path)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class VisibleTextTests(TextStyleRuleCase):
    def test_font_slots_do_not_borrow_from_each_other(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Calibri"/>'
            '</w:rPr><w:t>Slot text</w:t></w:r>'
        )
        with self.document(paragraph(runs=runs)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_font",
                    text="Slot text",
                    font_kind="ascii",
                    expected_font="Arial",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_font",
                    text="Slot text",
                    font_kind="ascii",
                    expected_font="Calibri",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_font",
                    text="Slot text",
                    font_kind="east_asia",
                    expected_font="Arial",
                )
            )

    def test_split_text_uses_every_contributing_run(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/>'
            '<w:color w:val="C00000"/><w:b/></w:rPr><w:t>Alpha</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/>'
            '<w:color w:val="C00000"/><w:b/></w:rPr><w:t>Beta</w:t></w:r>'
        )
        with self.document(paragraph(runs=runs)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_font",
                    text="AlphaBeta",
                    font_kind="ascii",
                    expected_font="Arial",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_font_size",
                    text="AlphaBeta",
                    expected_size=12,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_font_size",
                    text="AlphaBeta",
                    expected_size=11.5,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_color",
                    text="AlphaBeta",
                    expected_color="C00000",
                )
            )
            self.assertTrue(
                self.check(doc, "word_text_format", text="AlphaBeta", format="bold")
            )

        mixed = runs.replace(
            '<w:rFonts w:ascii="Arial"/><w:sz w:val="24"/>'
            '<w:color w:val="C00000"/><w:b/></w:rPr><w:t>Beta',
            '<w:rFonts w:ascii="Courier New"/><w:sz w:val="24"/>'
            '<w:color w:val="C00000"/><w:b/></w:rPr><w:t>Beta',
        )
        with self.document(paragraph(runs=mixed)) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_font",
                    text="AlphaBeta",
                    font_kind="ascii",
                    expected_font="Arial",
                )
            )

    def test_text_effect_reads_structural_run_properties(self) -> None:
        runs = (
            "<w:r><w:rPr><w:shadow/></w:rPr><w:t>Effect</w:t></w:r>"
        )
        with self.document(paragraph(runs=runs)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_effect",
                    text="Effect",
                    effect="shadow",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_effect",
                    text="Effect",
                    effect="reflection",
                    expected_present=False,
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_effect",
                    text="Effect",
                    effect="glow",
                )
            )

    def test_background_accepts_character_or_paragraph_shading(self) -> None:
        split = (
            '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Alpha</w:t></w:r>'
            '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Beta</w:t></w:r>'
        )
        shaded = paragraph(
            "Paragraph color",
            properties='<w:shd w:val="clear" w:fill="00FF00"/>',
        )
        with self.document(paragraph(runs=split) + shaded) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_background_color",
                    text="AlphaBeta",
                    expected_color="yellow",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_text_background_color",
                    text="Paragraph color",
                    expected_color="00FF00",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_text_background_color",
                    text="AlphaBeta",
                    expected_color="blue",
                )
            )

    def test_missing_text_cannot_fall_through_to_the_default_style(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" '
            'w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>'
            "</w:styles>"
        )
        with self.document(paragraph("Present"), styles=styles) as doc:
            self.assertFalse(
                self.check(
                    doc,
                    "word_paragraph_style",
                    text="Absent",
                    expected_style="Normal",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_paragraph_style_relation",
                    text="Absent",
                    relation="based_on",
                    expected_style="none",
                )
            )


class StyleReferenceTests(TextStyleRuleCase):
    """A document's w:pStyle names a style by its id, exactly as written."""

    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/></w:style>'
        "</w:styles>"
    )

    def test_a_reference_by_name_alias_or_other_case_is_shown_in_the_default_style(self) -> None:
        for reference in ("Heading1", "heading 1", "标题1"):
            with self.subTest(reference=reference), self.document(
                paragraph("P_H1", properties=f'<w:pStyle w:val="{reference}"/>'), styles=self.STYLES
            ) as doc:
                self.assertFalse(self.check(doc, "word_paragraph_style", text="P_H1", expected_style="标题 1"))
                self.assertTrue(self.check(doc, "word_paragraph_style", text="P_H1", expected_style="Normal"))
        with self.document(paragraph("P_H1", properties='<w:pStyle w:val="1"/>'), styles=self.STYLES) as doc:
            self.assertTrue(self.check(doc, "word_paragraph_style", text="P_H1", expected_style="标题 1"))
            self.assertTrue(self.check(doc, "word_paragraph_style", text="P_H1", expected_style="heading 1"))

    def test_a_numeric_style_id_names_a_heading_only_through_its_name(self) -> None:
        # Chinese Word saves "heading 1" with the id "1"; LibreOffice drops the
        # non-ASCII letters of a custom style's id, so "样式1" is saved as "1" too.
        def styles(name: str) -> str:
            return (
                f'<w:styles xmlns:w="{W}">'
                '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
                f'<w:style w:type="paragraph" w:styleId="1"><w:name w:val="{name}"/><w:basedOn w:val="a"/></w:style>'
                '<w:style w:type="paragraph" w:styleId="EventBody"><w:name w:val="Event Body"/>'
                '<w:basedOn w:val="1"/></w:style>'
                "</w:styles>"
            )

        body = paragraph("P_H1", properties='<w:pStyle w:val="1"/>') + paragraph(
            "P_Body", properties='<w:pStyle w:val="EventBody"/>'
        )
        for name, heading in (("heading 1", True), ("样式1", False)):
            with self.subTest(name=name), self.document(body, styles=styles(name)) as doc:
                for expected in ("Heading 1", "标题 1"):
                    self.assertEqual(
                        self.check(doc, "word_paragraph_style", text="P_H1", expected_style=expected), heading
                    )
                    self.assertEqual(
                        self.check(
                            doc,
                            "word_paragraph_style_relation",
                            text="P_Body",
                            relation="based_on",
                            expected_style=expected,
                        ),
                        heading,
                    )
                    self.assertEqual(
                        self.check(
                            doc,
                            "word_style_relation",
                            style_type="paragraph",
                            style_name="Event Body",
                            relation="based_on",
                            expected_style=expected,
                        ),
                        heading,
                    )
                    self.assertEqual(
                        self.check(doc, "word_style_presence", style_type="paragraph", style_name=expected), heading
                    )
                self.assertTrue(self.check(doc, "word_paragraph_style", text="P_H1", expected_style=name))


class NamedStyleTests(TextStyleRuleCase):
    def style_document(self) -> OpenXmlPackage:
        styles = (
            f'<w:styles xmlns:w="{W}">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/>'
            '<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:styleId="Normal" w:default="1">'
            '<w:name w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="Base">'
            '<w:name w:val="Base Style"/><w:aliases w:val="Foundation, 基础"/>'
            '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
            '<w:pPr><w:keepNext/><w:jc w:val="center"/><w:snapToGrid/>'
            '<w:outlineLvl w:val="1"/><w:numPr><w:ilvl w:val="0"/>'
            '<w:numId w:val="1"/></w:numPr><w:shd w:val="pct10" w:fill="D9EAF7"/>'
            '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="2" '
            'w:color="4472C4"/></w:pBdr>'
            '</w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体"/>'
            '<w:sz w:val="24"/><w:color w:val="C00000"/><w:b/></w:rPr></w:style>'
            "</w:styles>"
        )
        numbering = (
            f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0">'
            '<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'
            '<w:lvlJc w:val="right"/></w:lvl></w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
        )
        return self.document(
            paragraph("Styled text", properties='<w:pStyle w:val="Base"/>'),
            styles=styles,
            numbering=numbering,
        )

    def test_named_style_properties_resolve_structurally(self) -> None:
        with self.style_document() as doc:
            common = {"style_type": "paragraph", "style_name": "Base Style"}
            self.assertTrue(self.check(doc, "word_style_presence", **common))
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_relation",
                    **common,
                    relation="based_on",
                    expected_style="Normal",
                )
            )
            self.assertTrue(
                self.check(doc, "word_style_font", **common, expected_font="宋体")
            )
            self.assertTrue(
                self.check(doc, "word_style_font_size", **common, expected_size=12)
            )
            self.assertTrue(
                self.check(doc, "word_style_font_color", **common, expected_color="C00000")
            )
            self.assertTrue(
                self.check(doc, "word_style_format", **common, format="bold")
            )
            self.assertTrue(self.check(doc, "word_style_keep_next", **common))
            self.assertTrue(
                self.check(doc, "word_style_alignment", **common, expected_alignment="center")
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_outline_level",
                    **common,
                    expected_level="Heading 2",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_numbering_text",
                    **common,
                    expected_level_text="%1.",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_shading",
                    **common,
                    fill_color="D9EAF7",
                    pattern="10%",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_paragraph_border_presence",
                    **common,
                    side="bottom",
                    expected_present=True,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_paragraph_border_presence",
                    **common,
                    side="top",
                    expected_present=False,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_paragraph_border_style",
                    **common,
                    side="bottom",
                    expected_style="single",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_paragraph_border_width",
                    **common,
                    side="bottom",
                    expected_points=1,
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_paragraph_border_color",
                    **common,
                    side="bottom",
                    expected_color="4472C4",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_style_text",
                    **common,
                    text="Styled text",
                    expected_present=True,
                )
            )

    def test_missing_style_never_uses_document_defaults(self) -> None:
        with self.style_document() as doc:
            missing = {"style_type": "paragraph", "style_name": "Missing"}
            self.assertFalse(
                self.check(doc, "word_style_font", **missing, expected_font="Calibri")
            )
            self.assertFalse(
                self.check(doc, "word_style_font_size", **missing, expected_size=11)
            )
            self.assertFalse(
                self.check(doc, "word_style_keep_next", **missing, expected_present=False)
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_style_relation",
                    **missing,
                    relation="based_on",
                    expected_style="none",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_style_paragraph_border_style",
                    **missing,
                    side="bottom",
                    expected_style="none",
                )
            )


class DocumentAndDrawingTests(TextStyleRuleCase):
    def test_textbox_selector_requires_textbox_structure_and_metadata(self) -> None:
        real_textbox = (
            '<w:r><w:pict><v:shape id="Named box"><v:textbox><w:txbxContent>'
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr>'
            '<w:t>Box text</w:t></w:r></w:p></w:txbxContent></v:textbox>'
            '</v:shape></w:pict></w:r>'
        )
        ordinary_shape = (
            '<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Named box"/>'
            '<a:graphic><a:graphicData><wps:wsp><wps:txBody><a:p><a:r>'
            '<a:t>Shape text</a:t></a:r></a:p></wps:txBody></wps:wsp>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
        )
        with self.document(paragraph(runs=real_textbox + ordinary_shape)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_textbox_text_font",
                    textbox_name="Named box",
                    text="Box text",
                    font_kind="ascii",
                    expected_font="Arial",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_textbox_text_font",
                    textbox_name="Named box",
                    text="Shape text",
                    font_kind="ascii",
                    expected_font="Arial",
                )
            )

    def test_a_text_box_name_is_matched_whole(self) -> None:
        def box(name: str, text: str) -> str:
            return (
                f'<w:r><w:pict><v:shape id="{name}"><v:textbox><w:txbxContent>'
                f'<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
                "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
            )

        def bold(doc: OpenXmlPackage, name: str, state: bool) -> bool:
            return self.check(
                doc, "word_textbox_text_format", textbox_name=name, text="Note", format="bold", expected_state=state
            )

        with self.document(paragraph(runs=box("Text Box 1", "Note one") + box("Text Box 10", "Note ten"))) as doc:
            self.assertTrue(bold(doc, "text box 1", True))
            self.assertFalse(bold(doc, "Text Box", True))
        # With Text Box 1 deleted, Text Box 10 does not answer for it, either way.
        with self.document(paragraph(runs=box("Text Box 10", "Note ten"))) as doc:
            self.assertFalse(bold(doc, "Text Box 1", True))
            self.assertFalse(bold(doc, "Text Box 1", False))
            self.assertTrue(bold(doc, "Text Box 10", True))

    def test_a_predefined_vml_shape_is_named_by_its_id_and_alt_text(self) -> None:
        # Word keeps a VML shape's Selection Pane name in id, on v:roundrect or v:oval as on v:shape.
        for tag in ("roundrect", "rect", "oval"):
            box = (
                f'<w:r><w:pict><v:{tag} id="OldCallout" alt="Callout note"><v:textbox><w:txbxContent>'
                '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr>'
                f"<w:t>OLD NOTE</w:t></w:r></w:p></w:txbxContent></v:textbox></v:{tag}></w:pict></w:r>"
            )
            with self.subTest(tag=tag), self.document(paragraph(runs=box)) as doc:
                for name, verdict in (("OldCallout", True), ("Callout note", True), ("Other box", False)):
                    self.assertEqual(
                        self.check(
                            doc,
                            "word_textbox_text_font",
                            textbox_name=name,
                            text="OLD NOTE",
                            font_kind="ascii",
                            expected_font="Arial",
                        ),
                        verdict,
                    )

    def test_drawing_dash_uses_drawingml_and_vml_properties(self) -> None:
        drawingml = (
            '<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp>'
            '<wps:spPr><a:prstGeom prst="roundRect"/><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/>'
            '</a:ln></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline>'
            "</w:drawing></w:r>"
        )
        vml = '<w:r><w:pict><v:roundrect><v:stroke dashstyle="dot"/></v:roundrect></w:pict></w:r>'
        with self.document(paragraph("Shapes", runs=drawingml + vml)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_drawing_line_dash",
                    geometry="roundRect",
                    expected_dash_style="dash",
                )
            )
            self.assertTrue(
                self.check(
                    doc,
                    "word_drawing_line_dash",
                    geometry="roundRect",
                    expected_dash_style="dot",
                )
            )

    def test_a_vml_shape_of_the_rounded_rectangle_type_is_a_rounded_rectangle(self) -> None:
        office = 'xmlns:o="urn:schemas-microsoft-com:office:office"'
        defined = (
            f'<w:r><w:pict><v:shapetype {office} id="_x0000_t2" o:spt="2" coordsize="21600,21600"/>'
            '<v:shape type="#_x0000_t2"><v:stroke dashstyle="dot"/></v:shape></w:pict></w:r>'
        )
        named = '<w:r><w:pict><v:shape type="#_x0000_t2"><v:stroke dashstyle="dash"/></v:shape></w:pict></w:r>'
        rectangle = '<w:r><w:pict><v:shape type="#_x0000_t1"/></w:pict></w:r>'
        with self.document(paragraph("Shapes", runs=defined + named + rectangle)) as doc:
            for dash, verdict in (("dot", True), ("dash", True), ("solid", False)):
                with self.subTest(dash):
                    self.assertEqual(
                        self.check(doc, "word_drawing_line_dash", geometry="roundRect", expected_dash_style=dash),
                        verdict,
                    )

    def test_drawing_dash_ignores_fallback_and_unrelated_style_attributes(self) -> None:
        choice = (
            '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
            '<wp:inline><a:graphic><a:graphicData><wps:wsp><wps:spPr>'
            '<a:prstGeom prst="roundRect"/><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/>'
            '</a:ln></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline>'
            '</w:drawing></mc:Choice><mc:Fallback><w:pict><v:roundrect>'
            '<v:stroke dashstyle="dot"/></v:roundrect></w:pict></mc:Fallback>'
            '</mc:AlternateContent></w:r>'
        )
        unrelated_style = (
            '<w:r><w:pict><v:roundrect><v:stroke style="dash"/>'
            '</v:roundrect></w:pict></w:r>'
        )
        with self.document(paragraph("Shapes", runs=choice + unrelated_style)) as doc:
            self.assertTrue(
                self.check(
                    doc,
                    "word_drawing_line_dash",
                    geometry="roundRect",
                    expected_dash_style="dash",
                )
            )
            self.assertFalse(
                self.check(
                    doc,
                    "word_drawing_line_dash",
                    geometry="roundRect",
                    expected_dash_style="dot",
                )
            )


class ContractAndMigrationTests(unittest.TestCase):
    def test_contracts_are_split_bounded_and_bound_to_live_rules(self) -> None:
        from jsonschema import Draft202012Validator

        contract_dir = Path("taskgen/core/rule_contracts/contracts/word")
        paths = sorted(contract_dir.glob("text_style_*.json"))
        self.assertEqual(len(paths), 4)
        self.assertFalse((contract_dir / "text_style.json").exists())

        fragments = [json.loads(path.read_text("utf-8")) for path in paths]
        schema = json.loads(
            Path("taskgen/core/rule_contracts/catalog.schema.json").read_text("utf-8")
        )
        validator = Draft202012Validator(schema)
        self.assertTrue(all(not list(validator.iter_errors(data)) for data in fragments))
        names = {
            contract["name"]
            for fragment in fragments
            for contract in fragment["contracts"]
        }
        contracts_by_name = {
            contract["name"]: contract
            for fragment in fragments
            for contract in fragment["contracts"]
        }
        self.assertEqual(len(names), 38)
        self.assertEqual(names, {spec.name for spec in text_style.RULE_SPECS})
        self.assertNotIn(
            "occurrences",
            contracts_by_name["word_text_color"]["params_schema"]["properties"],
        )
        self.assertNotIn(
            "occurrences",
            contracts_by_name["word_paragraph_style"]["params_schema"]["properties"],
        )
        self.assertNotIn("style_token", json.dumps(fragments))
        self.assertTrue(
            all(
                len(contract["params_schema"]["properties"]) <= 5
                for fragment in fragments
                for contract in fragment["contracts"]
            )
        )

        contracts = tuple(
            contract
            for contract in load_rule_contract_catalog().list("Word")
            if contract.implementation.source_file
            == "officerl_rules/word_rules/text_style.py"
        )
        self.assertEqual(len(contracts), len(text_style.RULE_SPECS))
        self.assertEqual(
            len(rule_implementation_source_bundle(contracts)["rules"]),
            len(contracts),
        )

class RightToLeftStyleAlignmentTests(TextStyleRuleCase):
    def test_a_right_to_left_style_swaps_left_and_right(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}">'
            '<w:style w:type="paragraph" w:styleId="Arabic"><w:name w:val="Arabic"/><w:pPr><w:bidi/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="ArabicEnd"><w:name w:val="Arabic End"/><w:basedOn w:val="Arabic"/>'
            '<w:pPr><w:jc w:val="right"/></w:pPr></w:style>'
            "</w:styles>"
        )
        doc = self.document(paragraph("x"), styles=styles)
        params = dict(style_type="paragraph")
        self.assertTrue(self.check(doc, "word_style_alignment", style_name="Arabic", expected_alignment="right", **params))
        self.assertFalse(self.check(doc, "word_style_alignment", style_name="Arabic", expected_alignment="left", **params))
        self.assertTrue(self.check(doc, "word_style_alignment", style_name="Arabic End", expected_alignment="left", **params))


class ExtendedTextFormatTests(TextStyleRuleCase):
    def doc(self) -> OpenXmlPackage:
        runs = (
            "<w:r><w:rPr><w:strike/></w:rPr><w:t>删除线</w:t></w:r>"
            "<w:r><w:rPr><w:dstrike/></w:rPr><w:t>双删除线</w:t></w:r>"
            "<w:r><w:rPr><w:caps/></w:rPr><w:t>allcaps</w:t></w:r>"
            "<w:r><w:rPr><w:smallCaps/></w:rPr><w:t>smallcaps</w:t></w:r>"
            "<w:r><w:t>普通</w:t></w:r>"
        )
        return self.document(paragraph(runs=runs))

    def test_each_new_format_is_read_off_its_own_element(self) -> None:
        doc = self.doc()
        for text, wanted in (
            ("删除线", "strikethrough"),
            ("双删除线", "double_strikethrough"),
            ("allcaps", "all_caps"),
            ("smallcaps", "small_caps"),
        ):
            with self.subTest(format=wanted):
                self.assertTrue(
                    self.check(doc, "word_text_format", text=text, format=wanted)
                )

    def test_one_format_does_not_answer_for_another(self) -> None:
        doc = self.doc()
        self.assertFalse(
            self.check(doc, "word_text_format", text="删除线", format="double_strikethrough")
        )
        self.assertFalse(
            self.check(doc, "word_text_format", text="allcaps", format="small_caps")
        )

    def test_a_run_stating_none_of_them_satisfies_the_negation(self) -> None:
        doc = self.doc()
        for wanted in ("strikethrough", "all_caps", "underline"):
            with self.subTest(format=wanted):
                self.assertTrue(
                    self.check(
                        doc,
                        "word_text_format",
                        text="普通",
                        format=wanted,
                        expected_state=False,
                    )
                )

    def test_a_format_outside_the_enum_asserts_nothing(self) -> None:
        doc = self.doc()
        self.assertFalse(
            self.check(doc, "word_text_format", text="删除线", format="strike")
        )
        self.assertFalse(
            self.check(
                doc,
                "word_text_format",
                text="删除线",
                format="strike",
                expected_state=False,
            )
        )

    def test_a_style_toggle_still_reaches_the_run(self) -> None:
        styles = (
            f"<w:styles {NAMESPACES}>"
            '<w:style w:type="character" w:styleId="Struck"><w:name w:val="划掉"/>'
            "<w:rPr><w:strike/></w:rPr></w:style></w:styles>"
        )
        doc = self.document(
            paragraph(
                runs='<w:r><w:rPr><w:rStyle w:val="Struck"/></w:rPr><w:t>继承划掉</w:t></w:r>'
            ),
            styles=styles,
        )
        self.assertTrue(
            self.check(doc, "word_text_format", text="继承划掉", format="strikethrough")
        )

class StyleNextStyleTests(TextStyleRuleCase):
    def styles_part(self) -> str:
        return (
            f'<w:styles xmlns:w="{W}">'
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
            '<w:next w:val="BodyText"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="正文文本"/>'
            "</w:style></w:styles>"
        )

    def test_the_successor_is_read_by_id_or_by_name(self) -> None:
        doc = self.document(paragraph("标题"), styles=self.styles_part())
        for stated in ("BodyText", "正文文本"):
            with self.subTest(expected=stated):
                self.assertTrue(
                    self.check(
                        doc,
                        "word_style_next_style",
                        style_name="heading 1",
                        expected_next_style=stated,
                    )
                )
        self.assertFalse(
            self.check(
                doc,
                "word_style_next_style",
                style_name="heading 1",
                expected_next_style="Heading1",
            )
        )

    def test_a_style_stating_no_successor_keeps_itself(self) -> None:
        doc = self.document(paragraph("正文"), styles=self.styles_part())
        self.assertTrue(
            self.check(
                doc,
                "word_style_next_style",
                style_name="正文文本",
                expected_next_style="BodyText",
            )
        )

    def test_the_relation_rule_reads_the_same_successor(self) -> None:
        doc = self.document(paragraph("正文"), styles=self.styles_part())

        def next_style(name: str, expected: str) -> bool:
            return self.check(
                doc, "word_style_relation", style_type="paragraph", style_name=name,
                relation="next", expected_style=expected,
            )

        self.assertTrue(next_style("正文文本", "BodyText"))
        self.assertTrue(next_style("正文文本", "正文文本"))
        self.assertFalse(next_style("正文文本", "none"))
        self.assertTrue(next_style("heading 1", "正文文本"))
        self.assertFalse(next_style("heading 1", "heading 1"))

    def test_a_style_that_does_not_exist_asserts_nothing(self) -> None:
        doc = self.document(paragraph("正文"), styles=self.styles_part())
        self.assertFalse(
            self.check(
                doc,
                "word_style_next_style",
                style_name="不存在",
                expected_next_style="BodyText",
            )
        )


class HighlightValueTests(TextStyleRuleCase):
    def highlighted(self, runs: str, properties: str = "") -> OpenXmlPackage:
        return self.document(paragraph(properties=properties, runs=runs))

    def test_a_hex_is_not_a_highlight_colour(self) -> None:
        with self.highlighted('<w:r><w:rPr><w:highlight w:val="EDEDED"/></w:rPr><w:t>red flags</w:t></w:r>') as doc:
            for comparison in ("equals", "not_equals"):
                with self.subTest(comparison=comparison):
                    self.assertFalse(
                        self.check(
                            doc, "word_text_background_color", text="red flags",
                            expected_color="#EDEDED", color_comparison=comparison,
                        )
                    )

    def test_a_highlight_name_paints_its_colour(self) -> None:
        with self.highlighted('<w:r><w:rPr><w:highlight w:val="darkYellow"/></w:rPr><w:t>red flags</w:t></w:r>') as doc:
            for expected in ("808000", "darkYellow"):
                with self.subTest(expected=expected):
                    self.assertTrue(
                        self.check(doc, "word_text_background_color", text="red flags", expected_color=expected)
                    )

    def test_the_topmost_background_is_what_shows(self) -> None:
        runs = (
            '<w:r><w:rPr><w:highlight w:val="yellow"/><w:shd w:val="clear" w:fill="FF0000"/></w:rPr><w:t>covered</w:t></w:r>'
            '<w:r><w:rPr><w:highlight w:val="none"/></w:rPr><w:t>see through</w:t></w:r>'
        )
        with self.highlighted(runs, properties='<w:shd w:val="clear" w:fill="00FF00"/>') as doc:
            self.assertTrue(self.check(doc, "word_text_background_color", text="covered", expected_color="yellow"))
            self.assertFalse(self.check(doc, "word_text_background_color", text="covered", expected_color="FF0000"))
            self.assertTrue(self.check(doc, "word_text_background_color", text="see through", expected_color="00FF00"))

    def test_every_run_of_the_text_has_to_show_it(self) -> None:
        runs = (
            "<w:r><w:t>Alpha</w:t></w:r>"
            '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Beta</w:t></w:r>'
        )
        with self.highlighted(runs) as doc:
            self.assertFalse(self.check(doc, "word_text_background_color", text="AlphaBeta", expected_color="yellow"))
            self.assertTrue(self.check(doc, "word_text_background_color", text="Beta", expected_color="yellow"))

    def test_a_shading_pattern_colour_or_nil_is_not_a_background(self) -> None:
        for shading in (
            '<w:shd w:val="clear" w:color="FFF2CC" w:fill="auto"/>',
            '<w:shd w:val="nil" w:color="auto" w:fill="FFF2CC"/>',
        ):
            with self.subTest(shading=shading):
                runs = f"<w:r><w:rPr>{shading}</w:rPr><w:t>red flags</w:t></w:r>"
                with self.highlighted(runs) as doc:
                    self.assertFalse(
                        self.check(doc, "word_text_background_color", text="red flags", expected_color="FFF2CC")
                    )


class StylePaintTests(TextStyleRuleCase):
    def test_a_style_shading_paints_its_fill_not_its_pattern_colour(self) -> None:
        for shading, painted in (
            ('<w:shd w:val="clear" w:color="D9EAF7" w:fill="auto"/>', False),
            ('<w:shd w:val="nil" w:color="auto" w:fill="D9EAF7"/>', False),
            ('<w:shd w:val="clear" w:color="auto" w:fill="D9EAF7"/>', True),
        ):
            styles = (
                f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Heading1">'
                f'<w:name w:val="heading 1"/><w:pPr>{shading}</w:pPr></w:style></w:styles>'
            )
            with self.subTest(shading=shading), self.document(paragraph("H"), styles=styles) as doc:
                self.assertEqual(
                    self.check(
                        doc, "word_style_shading", style_type="paragraph",
                        style_name="Heading 1", fill_color="D9EAF7",
                    ),
                    painted,
                )

    def test_a_stale_value_beside_a_theme_colour_shows_no_one_colour(self) -> None:
        # Word paints the theme colour (365F91), LibreOffice the stale w:val.
        source = docx.Document()
        source.add_heading("Catch the bus", 1)
        path = Path(self._temporary.name) / "stale.docx"
        source.save(path)
        edited = Path(self._temporary.name) / "stale-edited.docx"
        with zipfile.ZipFile(path) as original, zipfile.ZipFile(edited, "w") as archive:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == "word/styles.xml":
                    data = data.replace(
                        b'<w:color w:val="365F91" w:themeColor="accent1"',
                        b'<w:color w:val="2F5597" w:themeColor="accent1"',
                    )
                archive.writestr(item, data)
        common = {"style_type": "paragraph", "style_name": "Heading 1"}
        with OpenXmlPackage(edited) as doc:
            for color in ("2F5597", "365F91"):
                for comparison in ("equals", "not_equals"):
                    self.assertFalse(
                        self.check(doc, "word_style_font_color", **common, expected_color=color, color_comparison=comparison)
                    )
                    self.assertFalse(
                        self.check(doc, "word_text_color", text="Catch the bus", expected_color=color, color_comparison=comparison)
                    )
        document = docx.Document()
        document.add_heading("Catch the bus", 1)
        document.styles["Heading 1"].font.color.rgb = docx.shared.RGBColor(0x2F, 0x55, 0x97)
        with self.library_document(document) as doc:
            self.assertTrue(self.check(doc, "word_style_font_color", **common, expected_color="2F5597"))
            self.assertTrue(self.check(doc, "word_text_color", text="Catch the bus", expected_color="2F5597"))

    def test_a_background_asked_for_by_theme_name_is_read_as_its_theme_hex(self) -> None:
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
            '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
            "</a:clrScheme></a:themeElements></a:theme>"
        )
        shaded = (
            '<w:p><w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4" '
            'w:themeFill="accent1"/></w:rPr><w:t>Shaded words</w:t></w:r></w:p>'
        )
        with self.document(
            shaded,
            relationships=(
                f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>'
            ),
            parts={"word/theme/theme1.xml": theme},
        ) as doc:
            params = {"text": "Shaded words"}
            self.assertTrue(self.check(doc, "word_text_background_color", **params, expected_color="accent1"))
            self.assertTrue(self.check(doc, "word_text_background_color", **params, expected_color="4472C4"))
            self.assertFalse(self.check(doc, "word_text_background_color", **params, expected_color="FFFFFF"))
        # Word paints the theme fill, LibreOffice the stale w:fill: no one colour shows.
        with self.document(
            shaded.replace('w:fill="4472C4"', 'w:fill="FFFFFF"'),
            relationships=(
                f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>'
            ),
            parts={"word/theme/theme1.xml": theme},
        ) as doc:
            for color in ("4472C4", "FFFFFF"):
                for comparison in ("equals", "not_equals"):
                    self.assertFalse(
                        self.check(
                            doc,
                            "word_text_background_color",
                            **params,
                            expected_color=color,
                            color_comparison=comparison,
                        )
                    )

    def test_a_text_box_run_with_a_stale_theme_colour_shows_no_one_colour(self) -> None:
        """Word paints ``w:themeColor``, LibreOffice the ``w:val`` stored beside it."""
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
            '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
            "</a:clrScheme></a:themeElements></a:theme>"
        )
        box = (
            '<w:p><w:r><w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp>'
            '<wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>'
            '<w:p><w:r><w:rPr><w:color w:val="FF0000" w:themeColor="accent1"/></w:rPr>'
            "<w:t>Box text</w:t></w:r></w:p></w:txbxContent></wps:txbx>"
            "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
        )
        with self.document(
            box,
            relationships=(
                f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>'
            ),
            parts={"word/theme/theme1.xml": theme},
        ) as doc:
            params = {"geometry": "rect", "text": "Box text"}
            self.assertFalse(self.check(doc, "word_drawing_text_fill_color", **params, expected_color="4472C4"))
            self.assertFalse(self.check(doc, "word_drawing_text_fill_color", **params, expected_color="FF0000"))
        with self.document(
            box.replace('w:val="FF0000"', 'w:val="4472C4"'),
            relationships=(
                f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>'
            ),
            parts={"word/theme/theme1.xml": theme},
        ) as doc:
            self.assertTrue(self.check(doc, "word_drawing_text_fill_color", **params, expected_color="4472C4"))
            self.assertFalse(self.check(doc, "word_drawing_text_fill_color", **params, expected_color="FF0000"))
            # A theme colour asked for by name is read as the hex the theme gives it.
            for name in ("accent1", "Accent 1"):
                self.assertTrue(self.check(doc, "word_drawing_text_fill_color", **params, expected_color=name))
            self.assertFalse(self.check(doc, "word_drawing_text_fill_color", **params, expected_color="dark1"))


class StyleResolutionTests(TextStyleRuleCase):
    def test_a_style_based_on_a_bold_heading_and_set_bold_reads_bold(self) -> None:
        document = docx.Document()
        document.add_heading("Executive summary", 1)
        style = document.styles.add_style("Key Heading", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = document.styles["Heading 1"]
        style.font.bold = True
        document.add_paragraph("Key point heading", style="Key Heading")
        with self.library_document(document) as doc:
            for name in ("Heading 1", "Key Heading"):
                with self.subTest(style=name):
                    self.assertTrue(
                        self.check(
                            doc, "word_style_format", style_type="paragraph",
                            style_name=name, format="bold",
                        )
                    )

    def test_a_theme_font_is_the_font_the_style_shows(self) -> None:
        document = docx.Document()
        document.add_heading("Bracing Pattern", 1)
        document.styles["Heading 1"].font.name = "Arial"
        with self.library_document(document) as doc:
            scheme = doc.xml("word/theme/theme1.xml").find(f".//{{{A}}}fontScheme")
            major = scheme.find(f"{{{A}}}majorFont/{{{A}}}latin").get("typeface")
            minor = scheme.find(f"{{{A}}}minorFont/{{{A}}}latin").get("typeface")
            heading = {"style_type": "paragraph", "style_name": "Heading 1", "font_kind": "ascii"}
            self.assertFalse(self.check(doc, "word_style_font", **heading, expected_font="Arial"))
            self.assertTrue(self.check(doc, "word_style_font", **heading, expected_font=major))
            self.assertTrue(
                self.check(
                    doc, "word_style_font", style_type="paragraph", style_name="Normal",
                    font_kind="ascii", expected_font=minor,
                )
            )

    def test_a_style_nothing_sizes_or_names_a_font_for_shows_the_defaults(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Quote">'
            '<w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style></w:styles>'
        )
        doc = self.document(
            '<w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr><w:r><w:t>Quoted text</w:t></w:r></w:p>', styles=styles
        )
        quote = {"style_type": "paragraph", "style_name": "Quote"}
        self.assertTrue(self.check(doc, "word_style_font_size", **quote, expected_size=10))
        self.assertFalse(self.check(doc, "word_style_font_size", **quote, expected_size=12))
        self.assertTrue(self.check(doc, "word_style_font", **quote, font_kind="ascii", expected_font="Times New Roman"))
        self.assertTrue(self.check(doc, "word_style_font", **quote, font_kind="east_asia", expected_font="宋体"))
        self.assertFalse(self.check(doc, "word_style_font", **quote, font_kind="ascii", expected_font="Calibri"))


class NumberingLevelTests(TextStyleRuleCase):
    NUMBERING = (
        f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0">'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'
        '<w:lvlJc w:val="center"/><w:pPr><w:jc w:val="right"/><w:ind w:left="420" w:hanging="420"/></w:pPr></w:lvl>'
        '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>'
        '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    )
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:styleId="ExecList"><w:name w:val="Executive Action List"/>'
        '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="RiskItem"><w:name w:val="Risk Item"/>'
        '<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>'
    )

    def doc(self) -> OpenXmlPackage:
        return self.document(
            paragraph("Trace the petition trail", properties='<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'),
            styles=self.STYLES,
            numbering=self.NUMBERING,
        )

    def test_level_text_is_compared_whole(self) -> None:
        with self.doc() as doc:
            self.assertFalse(
                self.check(doc, "word_paragraph_numbering_text", text="Trace the petition trail", expected_level_text="1.")
            )
            self.assertTrue(
                self.check(doc, "word_paragraph_numbering_text", text="Trace the petition trail", expected_level_text="%1.%2.")
            )
            self.assertFalse(
                self.check(
                    doc, "word_style_numbering_text", style_type="paragraph",
                    style_name="Risk Item", expected_level_text="%1.",
                )
            )

    def level_document(self, level: str) -> OpenXmlPackage:
        numbering = (
            f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0">{level}</w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
        )
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Step"><w:name w:val="Step"/>'
            '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        return self.document(
            paragraph("Check the gauge", properties='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
            styles=styles,
            numbering=numbering,
        )

    def test_a_label_without_placeholder_is_the_label_shown(self) -> None:
        def level(text: str, number_format: str = "decimal", start: str = '<w:start w:val="1"/>', extra: str = "") -> str:
            return f'<w:lvl w:ilvl="0">{start}<w:numFmt w:val="{number_format}"/>{extra}<w:lvlText w:val="{text}"/></w:lvl>'

        cases = (
            (level("%1."), "1.", True),
            (level("%1."), "%1.", True),
            (level("%1."), "%1", False),
            (level("%1.", "upperLetter"), "A.", True),
            (level("%1.", "upperLetter"), "1.", False),
            (level("%1.", "lowerRoman", '<w:start w:val="4"/>'), "iv.", True),
            (level("%1.", "decimal", '<w:start w:val="3"/>'), "1.", False),
            (level("%1.", "decimal", ""), "0.", True),
            (level("%1.", "upperRoman", extra="<w:isLgl/>"), "1.", True),
            (level("第%1章", "chineseCounting"), "第一章", True),
            (level("1."), "1.", False),
            (level("%1)"), "1.", False),
            (level("Part %1.", "upperRoman"), "Part", True),
            (level("Part %1.", "upperRoman"), "Part I.", True),
            (level("Partial %1."), "Part", False),
            (level("Appendix %1", "upperLetter"), "A", False),
            (level("%1.", "upperLetter"), ".", True),
            (level("%1)", "upperLetter"), ".", False),
            (level("☐", "bullet"), "☐", True),
            (level("•", "bullet"), "☐", False),
            (level("第%1章", "ideographDigital"), "第一章", True),
            (level("第%1章", "ideographDigital", '<w:start w:val="10"/>'), "第十章", False),
            (level("第%1章", "chineseLegalSimplified"), "第壹章", True),
            (level("第%1章", "chineseLegalSimplified", '<w:start w:val="12"/>'), "第壹拾贰章", True),
            (level("第%1章", "ideographLegalTraditional", '<w:start w:val="3"/>'), "第參章", True),
            (level("第%1章", "taiwaneseCounting", '<w:start w:val="11"/>'), "第十一章", True),
            (level("第%1章", "decimalEnclosedCircleChinese"), "第①章", True),
            (level("第%1章", "ideographEnclosedCircle"), "第①章", True),
            (level("第%1章", "ideographEnclosedCircle"), "第㊀章", True),
            (level("%1、", "ideographZodiac", '<w:start w:val="12"/>'), "亥、", True),
            (level("(%1)", "ideographParenthesized"), "(1)", False),
        )
        for level_xml, expected, passed in cases:
            with self.subTest(level=level_xml, expected=expected):
                with self.level_document(level_xml) as doc:
                    self.assertEqual(
                        self.check(doc, "word_paragraph_numbering_text", text="Check the gauge", expected_level_text=expected),
                        passed,
                    )
                    self.assertEqual(
                        self.check(doc, "word_style_numbering_text", style_type="paragraph", style_name="Step", expected_level_text=expected),
                        passed,
                    )

    def test_a_bullet_is_the_shape_its_font_draws(self) -> None:
        def bullet(text: str, font: str) -> str:
            return (
                f'<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="{text}"/>'
                f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:hint="default"/></w:rPr></w:lvl>'
            )

        cases = (
            (bullet("", "Symbol"), "•", True),
            (bullet("", "Symbol"), "●", True),
            (bullet("·", "Symbol"), "•", True),
            (bullet("", "Symbol"), "☐", False),
            (bullet("", "Arial"), "•", False),
            (bullet("", "Wingdings"), "☐", True),
            (bullet("", "Wingdings"), "□", True),
            (bullet("", "Wingdings"), "•", True),
            (bullet("", "Wingdings"), "■", True),
            (bullet("", "Wingdings"), "◆", True),
            (bullet("", "Wingdings"), "➢", True),
            (bullet("", "Wingdings"), "✓", True),
            (bullet("", "Wingdings"), "✔", True),
            (bullet("", "Wingdings"), "■", False),
            (bullet("R", "Wingdings 2"), "☑", True),
            (bullet("", "Wingdings 2"), "☐", True),
            (bullet("", "Wingdings 3"), "▶", True),
            (bullet("", "OpenSymbol"), "■", True),
            (bullet("●", "Arial"), "•", True),
        )
        for level_xml, expected, passed in cases:
            with self.subTest(level=level_xml, expected=expected):
                with self.level_document(level_xml) as doc:
                    self.assertEqual(
                        self.check(doc, "word_paragraph_numbering_text", text="Check the gauge", expected_level_text=expected),
                        passed,
                    )

    def test_a_label_is_read_only_where_its_own_placeholder_stands_alone(self) -> None:
        with self.doc() as doc:
            for expected, passed in (("1.1.", False), ("Trace", False), (".", True)):
                with self.subTest(expected=expected):
                    self.assertEqual(
                        self.check(doc, "word_paragraph_numbering_text", text="Trace the petition trail", expected_level_text=expected),
                        passed,
                    )


class SectionShapeFontTests(TextStyleRuleCase):
    def callout(self, runs: str) -> OpenXmlPackage:
        drawing = (
            '<w:r><w:drawing><wp:anchor><wp:extent cx="2000000" cy="600000"/><wp:docPr id="1" name="Callout"/>'
            f'<a:graphic><a:graphicData uri="{WPS}"><wps:wsp>'
            '<wps:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>'
            f"<w:p>{runs}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>"
            "</wp:anchor></w:drawing></w:r>"
        )
        return self.document(paragraph(runs=drawing) + "<w:sectPr/>")

    def check_font(self, doc: OpenXmlPackage, text: str, font: str) -> bool:
        return self.check(
            doc, "word_section_shape_text_font", section_index=1,
            geometry="roundRect", text=text, expected_font=font,
        )

    def test_the_slot_the_text_is_drawn_in_decides(self) -> None:
        wrong_slot = '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Arial"/></w:rPr><w:t>REWATCH NOTE</w:t></w:r>'
        with self.callout(wrong_slot) as doc:
            self.assertFalse(self.check_font(doc, "REWATCH NOTE", "Arial"))
            self.assertTrue(self.check_font(doc, "REWATCH NOTE", "Times New Roman"))
        chinese = '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="黑体"/></w:rPr><w:t>重看提示</w:t></w:r>'
        with self.callout(chinese) as doc:
            self.assertTrue(self.check_font(doc, "重看提示", "黑体"))
            self.assertFalse(self.check_font(doc, "重看提示", "Arial"))
        mixed = '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/></w:rPr><w:t>重看NOTE提示</w:t></w:r>'
        with self.callout(mixed) as doc:
            self.assertTrue(self.check_font(doc, "NOTE", "Arial"))
            self.assertFalse(self.check_font(doc, "NOTE", "黑体"))
            self.assertFalse(
                self.check(
                    doc, "word_textbox_text_font", text="NOTE", expected_font="黑体",
                )
            )
            self.assertTrue(
                self.check(
                    doc, "word_textbox_text_font", text="NOTE", expected_font="Arial",
                )
            )

    def test_every_run_of_the_text_has_to_show_the_font(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman"/></w:rPr><w:t>REWATCH NOTE</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>'
        )
        with self.callout(runs) as doc:
            self.assertFalse(self.check_font(doc, "REWATCH NOTE", "Arial"))
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>REWATCH</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t xml:space="preserve"> NOTE</w:t></w:r>'
        )
        with self.callout(runs) as doc:
            self.assertTrue(self.check_font(doc, "REWATCH NOTE", "Arial"))

    def test_the_section_index_counts_from_either_end_and_never_wraps(self) -> None:
        runs = '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>Sky note</w:t></w:r>'
        with self.callout(runs) as doc:
            for index, expected in ((1, True), (-1, True), (0, False), (2, False), (-2, False), (-5, False)):
                with self.subTest(section_index=index):
                    self.assertEqual(
                        self.check(doc, "word_section_shape_text_font", section_index=index, text="Sky note", expected_font="Arial"),
                        expected,
                    )


class StyleAliasThroughSeedTests(TextStyleRuleCase):
    """A style named by an alias LibreOffice dropped is found through the seed."""

    def styles(self, heading: str) -> str:
        return (
            f'<w:styles xmlns:w="{W}">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            f'<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>{heading}</w:style>'
            "</w:styles>"
        )

    def keep_next(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, **params: object) -> bool:
        from officerl_rules.engine import ScoreContext

        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == "word_style_keep_next")
        rule = RuleDefinition("word_style_keep_next", params, id="t", error_message="t")
        context = None if seed is None else ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return spec.evaluate(doc, rule, context)

    def test_an_alias_the_submission_lost_names_the_seed_style(self) -> None:
        seed = self.document(paragraph("Intro"), styles=self.styles('<w:aliases w:val="Field Cue Heading,Cue"/>'))
        saved = self.document(paragraph("Intro"), styles=self.styles("<w:pPr><w:keepNext/></w:pPr>"))
        params = {"style_type": "paragraph", "style_name": "Field Cue Heading"}
        self.assertTrue(self.keep_next(saved, seed, **params))
        self.assertTrue(self.keep_next(saved, seed, style_type="paragraph", style_name="Cue"))
        self.assertFalse(self.keep_next(saved, None, **params))
        self.assertFalse(self.keep_next(seed, seed, **params))
        self.assertFalse(self.keep_next(saved, seed, style_type="paragraph", style_name="Unknown Heading"))


class DrawnOutlineDashTests(TextStyleRuleCase):
    def shape(self, outline: str, style: str = "") -> OpenXmlPackage:
        drawing = (
            '<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp>'
            f'<wps:spPr><a:prstGeom prst="roundRect"/>{outline}</wps:spPr>{style}'
            "</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        return self.document(paragraph("Shapes", runs=drawing))

    def dash(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_drawing_line_dash", geometry="roundRect", expected_dash_style=expected)

    def test_an_outline_that_is_not_drawn_has_no_dash(self) -> None:
        for outline in (
            '<a:ln w="12700"><a:noFill/></a:ln>',
            '<a:ln w="12700"><a:noFill/><a:prstDash val="dash"/></a:ln>',
            '<a:ln w="12700"/>',
            "",
        ):
            with self.subTest(outline=outline):
                with self.shape(outline) as doc:
                    self.assertFalse(self.dash(doc, "solid"))
                    self.assertFalse(self.dash(doc, "dash"))

    def test_the_style_line_draws_an_outline_that_states_no_fill(self) -> None:
        style = '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></wps:style>'
        with self.shape("", style) as doc:
            self.assertTrue(self.dash(doc, "solid"))
        with self.shape('<a:ln><a:prstDash val="dot"/></a:ln>', style) as doc:
            self.assertTrue(self.dash(doc, "dot"))
            self.assertFalse(self.dash(doc, "solid"))
        with self.shape('<a:ln><a:noFill/></a:ln>', style) as doc:
            self.assertFalse(self.dash(doc, "solid"))

    def test_a_custom_dash_is_none_of_the_presets(self) -> None:
        outline = (
            '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
            '<a:custDash><a:ds d="300000" sp="100000"/></a:custDash></a:ln>'
        )
        with self.shape(outline) as doc:
            for preset in ("solid", "dash", "dot", "dashDot"):
                with self.subTest(preset=preset):
                    self.assertFalse(self.dash(doc, preset))

    def test_a_preset_matches_the_pattern_it_draws(self) -> None:
        cases = {
            "sysDash": "dash",
            "lgDash": "dash",
            "sysDot": "dot",
            "sysDashDot": "dashDot",
            "lgDashDot": "dashDot",
        }
        for preset, pattern in cases.items():
            outline = f'<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="{preset}"/></a:ln>'
            with self.subTest(preset=preset), self.shape(outline) as doc:
                for expected in ("solid", "dash", "dot", "dashDot"):
                    self.assertEqual(self.dash(doc, expected), expected == pattern, expected)

    def test_a_dash_dot_dot_is_not_a_dash_dot(self) -> None:
        for preset in ("sysDashDotDot", "lgDashDotDot"):
            outline = f'<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="{preset}"/></a:ln>'
            with self.subTest(preset=preset), self.shape(outline) as doc:
                for expected in ("solid", "dash", "dot", "dashDot"):
                    self.assertFalse(self.dash(doc, expected))

    def test_a_vml_stroke_turned_off_draws_nothing(self) -> None:
        for vml in (
            '<v:roundrect><v:stroke on="f" dashstyle="dash"/></v:roundrect>',
            '<v:roundrect stroked="f"><v:stroke dashstyle="dash"/></v:roundrect>',
        ):
            with self.subTest(vml=vml):
                with self.document(paragraph("Shapes", runs=f"<w:r><w:pict>{vml}</w:pict></w:r>")) as doc:
                    self.assertFalse(self.dash(doc, "dash"))


class VmlDashNameTests(TextStyleRuleCase):
    def stroked(self, dashstyle: str) -> OpenXmlPackage:
        vml = f'<w:r><w:pict><v:roundrect><v:stroke dashstyle="{dashstyle}"/></v:roundrect></w:pict></w:r>'
        return self.document(paragraph("Shapes", runs=vml))

    def check_dash(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_drawing_line_dash", geometry="roundRect", expected_dash_style=expected)

    def test_the_lower_case_vml_name_draws_the_preset(self) -> None:
        with self.stroked("dashdot") as doc:
            self.assertTrue(self.check_dash(doc, "dashDot"))
        with self.stroked("dash") as doc:
            self.assertTrue(self.check_dash(doc, "dash"))

    def test_another_spelling_is_no_named_dash(self) -> None:
        with self.stroked("dashDot") as doc:
            self.assertFalse(self.check_dash(doc, "dashDot"))
            self.assertFalse(self.check_dash(doc, "solid"))

    def test_a_longer_or_shorter_dash_draws_the_same_pattern(self) -> None:
        with self.stroked("longdash") as doc:
            self.assertTrue(self.check_dash(doc, "dash"))
        with self.stroked("shortdot") as doc:
            self.assertTrue(self.check_dash(doc, "dot"))
            self.assertFalse(self.check_dash(doc, "dash"))
        with self.stroked("longdashdotdot") as doc:
            self.assertFalse(self.check_dash(doc, "dashDot"))


BATCH_THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:fontScheme name="Office">'
    '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="宋体"/><a:cs typeface=""/></a:minorFont>'
    "</a:fontScheme></a:themeElements></a:theme>"
)
BATCH_THEME_REL = (
    '<Relationship Id="rIdTheme" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
    'Target="theme/theme1.xml"/>'
)


def batch_styles(normal_rpr: str = "", defaults: str = '<w:sz w:val="21"/>') -> str:
    """Styles with a default Normal style, a heading and a table style."""
    return (
        f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/>'
        f"<w:rPr>{normal_rpr}</w:rPr></w:style>"
        '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/>'
        '<w:rPr><w:rFonts w:eastAsia="黑体"/><w:sz w:val="32"/></w:rPr></w:style>'
        "</w:styles>"
    )


def run(text: str, rpr: str = "") -> str:
    return f"<w:r>{f'<w:rPr>{rpr}</w:rPr>' if rpr else ''}<w:t>{text}</w:t></w:r>"


class StyleParagraphsFontTests(TextStyleRuleCase):
    """word_style_paragraphs_font: every body paragraph of one style shows one font and size."""

    def body(self, normal_runs: tuple[str, str]) -> str:
        heading = '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr>' + run("第一章") + "</w:p>"
        cell = (
            "<w:tbl><w:tr><w:tc><w:p>" + run("表格文字", '<w:rFonts w:eastAsia="楷体"/><w:sz w:val="18"/>')
            + "</w:p></w:tc></w:tr></w:tbl>"
        )
        return (
            heading
            + f"<w:p>{normal_runs[0]}</w:p>"
            + "<w:p/>"
            + f'<w:p><w:pPr><w:pStyle w:val="Missing"/></w:pPr>{normal_runs[1]}</w:p>'
            + cell
        )

    def check_font(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "word_style_paragraphs_font", **params)

    def test_a_style_change_reaches_every_paragraph_of_the_default_style(self) -> None:
        doc = self.document(
            self.body((run("正文一"), run("正文二"))),
            styles=batch_styles('<w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/>'),
        )
        self.assertTrue(self.check_font(doc, east_asia_font="宋体", font_size=12))
        self.assertTrue(self.check_font(doc, style_name="正文", east_asia_font="SimSun"))
        self.assertFalse(self.check_font(doc, east_asia_font="黑体"))
        self.assertFalse(self.check_font(doc, font_size=10.5))
        self.assertTrue(self.check_font(doc, style_name="heading 1", east_asia_font="黑体", font_size=16))
        self.assertTrue(self.check_font(doc, style_name="标题 1", font_size=16))

    def test_direct_formatting_counts_and_one_run_left_out_fails(self) -> None:
        direct = '<w:rFonts w:eastAsia="仿宋"/><w:sz w:val="28"/>'
        formatted = self.document(
            self.body((run("正文一", direct) + run("续", direct), run("正文二", direct))),
            styles=batch_styles(),
        )
        self.assertTrue(self.check_font(formatted, east_asia_font="仿宋_GB2312", font_size=14))
        missed = self.document(
            self.body((run("正文一", direct) + run("续"), run("正文二", direct))),
            styles=batch_styles(),
        )
        self.assertFalse(self.check_font(missed, east_asia_font="仿宋"))
        self.assertFalse(self.check_font(missed, font_size=14))

    def test_a_theme_font_is_resolved_to_its_typeface(self) -> None:
        doc = self.document(
            self.body((run("正文一"), run("正文二"))),
            styles=batch_styles(defaults='<w:rFonts w:eastAsiaTheme="minorEastAsia"/><w:sz w:val="21"/>'),
            relationships=BATCH_THEME_REL,
            parts={"word/theme/theme1.xml": BATCH_THEME},
        )
        self.assertTrue(self.check_font(doc, east_asia_font="宋体", font_size=10.5))
        self.assertFalse(self.check_font(doc, east_asia_font="minorEastAsia"))

    def test_paragraphs_moved_out_of_the_style_are_still_read(self) -> None:
        from officerl_rules.engine import ScoreContext

        def seeded(doc: OpenXmlPackage, seed_path: Path, **params: object) -> bool:
            spec = next(spec for spec in text_style.RULE_SPECS if spec.name == "word_style_paragraphs_font")
            rule = RuleDefinition("word_style_paragraphs_font", params, id="t", error_message="t")
            context = ScoreContext(self._temporary.name, {}, seed=seed_path.read_bytes())
            return spec.evaluate(doc, rule, context)

        lookalike = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Body"><w:name w:val="Body"/><w:basedOn w:val="a"/></w:style>'
        styles = batch_styles().replace("</w:styles>", lookalike + "</w:styles>")
        seed = self.document(self.body((run("正文一"), run("正文二"))), styles=styles)
        seed_path = Path(self._temporary.name) / f"doc{self._count}.docx"
        heiti = '<w:rFonts w:eastAsia="黑体"/>'
        moved = self.document(
            self.body((run("正文一"), run("正文二", heiti))).replace("<w:p>" + run("正文一"), '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr>' + run("正文一")),
            styles=styles,
        )
        self.assertTrue(self.check_font(moved, east_asia_font="黑体"))
        self.assertFalse(seeded(moved, seed_path, east_asia_font="黑体"))
        restyled = self.document(
            self.body((run("正文一"), run("正文二"))).replace("<w:p>", '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr>'),
            styles=styles.replace('<w:basedOn w:val="a"/></w:style>', f'<w:basedOn w:val="a"/><w:rPr>{heiti}</w:rPr></w:style>'),
        )
        self.assertTrue(seeded(restyled, seed_path, east_asia_font="黑体"))
        self.assertFalse(seeded(seed, seed_path, east_asia_font="黑体"))

    def test_an_unresolvable_selector_or_an_empty_rule_fails(self) -> None:
        doc = self.document(
            self.body((run("正文一"), run("正文二"))),
            styles=batch_styles('<w:rFonts w:eastAsia="宋体"/>'),
        )
        self.assertFalse(self.check_font(doc, style_name="No Such Style", east_asia_font="宋体"))
        self.assertFalse(self.check_font(doc))
        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == "word_style_paragraphs_font")
        rule = RuleDefinition("word_style_paragraphs_font", {"font_size": 12}, id="t", error_message="t")
        self.assertTrue(spec.target(doc, rule))
        rule = RuleDefinition(
            "word_style_paragraphs_font", {"style_name": "heading 2", "font_size": 12}, id="t", error_message="t"
        )
        self.assertFalse(spec.target(doc, rule))


if __name__ == "__main__":
    unittest.main()


class UnreadableRunValueTests(TextStyleRuleCase):
    def test_a_colour_that_is_not_hex_satisfies_neither_form(self) -> None:
        with self.document(paragraph(runs='<w:r><w:rPr><w:color w:val="GG0000"/></w:rPr><w:t>Budget</w:t></w:r>')) as doc:
            for comparison in ("equals", "not_equals"):
                with self.subTest(comparison=comparison):
                    self.assertFalse(
                        self.check(doc, "word_text_color", text="Budget", expected_color="FF0000", color_comparison=comparison)
                    )

    def test_a_font_that_cannot_be_read_satisfies_neither_form(self) -> None:
        # Two w:rFonts in one rPr is not valid markup, so the run states no font.
        runs = '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:rFonts w:ascii="Calibri"/></w:rPr><w:t>Budget</w:t></w:r>'
        with self.document(paragraph(runs=runs)) as doc:
            for comparison in ("equals", "not_equals"):
                with self.subTest(comparison=comparison):
                    self.assertFalse(
                        self.check(
                            doc, "word_text_font", text="Budget", font_kind="ascii",
                            expected_font="Times New Roman", font_comparison=comparison,
                        )
                    )


class UnstatedFontSlotTests(TextStyleRuleCase):
    """With no slot stated, a font rule asks the East Asian font of East Asian text and the face of other text."""

    def test_no_slot_asks_the_slots_the_text_is_drawn_from(self) -> None:
        latin = '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>Executive takeaway</w:t></w:r>'
        mixed = (
            '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/></w:rPr>'
            "<w:t>Q3 季度回顾</w:t></w:r>"
        )
        doc = self.document(paragraph(runs=latin) + paragraph(runs=mixed))
        self.assertTrue(self.check(doc, "word_text_font", text="Executive takeaway", expected_font="Arial"))
        self.assertTrue(self.check(doc, "word_paragraph_font", text="Executive takeaway", expected_font="Arial"))
        # An East Asian font asked of Latin text shows nothing.
        self.assertFalse(
            self.check(doc, "word_paragraph_font", text="Executive takeaway", expected_font="Arial", font_kind="east_asia")
        )
        # Text showing East Asian characters is asked for its East Asian font.
        self.assertFalse(self.check(doc, "word_text_font", text="Q3 季度回顾", expected_font="Arial"))
        self.assertTrue(self.check(doc, "word_text_font", text="Q3 季度回顾", expected_font="黑体"))
        self.assertTrue(
            self.check(doc, "word_text_font", text="Q3 季度回顾", expected_font="Arial", font_kind="ascii")
        )

TOC_STYLES = (
    f'<w:styles xmlns:w="{W}">'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
    '<w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>'
    "</w:styles>"
)


class ListingAndTextBoxSelectionTests(TextStyleRuleCase):
    """Text selection reads the heading, not the table of contents listing it, and a text box once."""

    HEADING = paragraph("第一章 概述", properties='<w:pStyle w:val="Heading1"/>')

    def assert_heading_selected(self, doc: OpenXmlPackage) -> None:
        self.assertTrue(self.check(doc, "word_paragraph_style", text="第一章 概述", expected_style="Heading 1"))
        self.assertTrue(self.check(doc, "word_text_font", text="第一章 概述", expected_font="黑体"))
        self.assertTrue(self.check(doc, "word_paragraph_font_size", text="第一章 概述", expected_size=16))

    def test_a_cached_toc_entry_does_not_take_over_the_heading(self) -> None:
        toc = (
            '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
            '<w:sdtContent><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:hyperlink w:anchor="_Toc1"><w:r><w:t>第一章 概述</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>1</w:t></w:r>'
            '</w:hyperlink></w:p><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
        )
        self.assert_heading_selected(self.document(toc + self.HEADING + paragraph("正文"), styles=TOC_STYLES))

    def test_a_toc_entry_without_its_field_does_not_take_over_the_heading(self) -> None:
        styled = paragraph("第一章 概述", properties='<w:pStyle w:val="TOC1"/>')
        self.assert_heading_selected(self.document(styled + self.HEADING, styles=TOC_STYLES))
        # A bare link to a _Toc bookmark draws its text as it was, and is text like any other.
        linked = paragraph(runs='<w:hyperlink w:anchor="_Toc2"><w:r><w:t>第一章 概述</w:t></w:r></w:hyperlink>')
        doc = self.document(linked + self.HEADING, styles=TOC_STYLES)
        self.assertTrue(
            self.check(doc, "word_paragraph_style", text="第一章 概述", occurrence=2, expected_style="Heading 1")
        )

    def test_a_text_box_offered_twice_is_one_occurrence(self) -> None:
        box = f"<w:txbxContent>{paragraph('项目简介')}</w:txbxContent>"
        text_box = paragraph(runs=(
            '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="1" cy="1"/>'
            '<wp:docPr id="1" name="t"/><a:graphic><a:graphicData><wps:wsp><wps:txbx>'
            f"{box}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"
            f"</mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>{box}</v:textbox></v:shape></w:pict>"
            "</mc:Fallback></mc:AlternateContent></w:r>"
        ))
        heading = paragraph("项目简介", properties='<w:pStyle w:val="Heading1"/>')
        doc = self.document(text_box + heading, styles=TOC_STYLES)
        self.assertTrue(
            self.check(doc, "word_paragraph_style", text="项目简介", occurrence=2, expected_style="Heading 1")
        )


class TextBoxSeedNameTests(TextStyleRuleCase):
    """A box LibreOffice renamed is found again through the seed, by its text or its place."""

    BOLD = "<w:rPr><w:b/></w:rPr>"

    def vml_box(self, name: str, text: str, properties: str = "") -> str:
        content = f"<w:txbxContent><w:p><w:r>{properties}<w:t>{text}</w:t></w:r></w:p></w:txbxContent>"
        return paragraph(runs=f'<w:r><w:pict><v:shape id="{name}"><v:textbox>{content}</v:textbox></v:shape></w:pict></w:r>')

    def drawing_box(self, name: str, text: str, properties: str = "") -> str:
        content = f"<w:txbxContent><w:p><w:r>{properties}<w:t>{text}</w:t></w:r></w:p></w:txbxContent>"
        return paragraph(runs=(
            '<w:r><w:drawing><wp:anchor><wp:extent cx="1" cy="1"/>'
            f'<wp:docPr id="1" name="{name}"/><a:graphic><a:graphicData><wps:wsp><wps:txbx>'
            f"{content}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
        ))

    def bold(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, text: str, expected: bool = True) -> bool:
        from officerl_rules.engine import ScoreContext

        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == "word_textbox_text_format")
        params = dict(textbox_name="FieldNoteBox", text=text, format="bold", expected_state=expected)
        rule = RuleDefinition("word_textbox_text_format", params, id="t", error_message="t")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes()) if seed else None
        return spec.evaluate(doc, rule, context)

    def test_a_renamed_box_is_found_by_the_text_it_shows(self) -> None:
        seed = self.document(self.vml_box("FieldNoteBox", "Evidence status") + self.vml_box("OtherBox", "Other note"))
        saved = self.document(
            self.drawing_box("Frame1", "Evidence status", self.BOLD) + self.drawing_box("Frame2", "Other note", self.BOLD)
        )
        self.assertFalse(self.bold(saved, None, "Evidence status"))
        self.assertTrue(self.bold(saved, seed, "Evidence status"))
        self.assertFalse(self.bold(saved, seed, "Evidence status", expected=False))
        self.assertFalse(self.bold(saved, seed, "Other note"))

    def test_a_renamed_box_with_new_text_is_found_by_its_place(self) -> None:
        seed = self.document(self.vml_box("OtherBox", "Other note") + self.vml_box("FieldNoteBox", "Draft"))
        saved = self.document(
            self.drawing_box("Frame1", "Other note") + self.drawing_box("Frame2", "Evidence status", self.BOLD)
        )
        self.assertTrue(self.bold(saved, seed, "Evidence status"))
        added = self.document(
            self.drawing_box("Frame1", "Other note")
            + self.drawing_box("Frame2", "Evidence status", self.BOLD)
            + self.drawing_box("Frame3", "Extra")
        )
        self.assertFalse(self.bold(added, seed, "Evidence status"))


class UnstatedValueTests(TextStyleRuleCase):
    """Automatic colours, default fonts and the font slots a run's characters use."""

    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
        '<w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:color="auto"/><w:bottom w:val="single" w:sz="8" w:color="FF0000"/></w:pBdr></w:pPr>'
        '<w:rPr><w:color w:val="auto"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Heading1"/>'
        '<w:pPr><w:pBdr><w:bottom w:val="nil"/></w:pBdr></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/></w:style>'
        "</w:styles>"
    )

    def test_automatic_or_unstated_text_colour_is_black(self) -> None:
        doc = self.document(
            paragraph(runs='<w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>重要通知</w:t></w:r>') + paragraph("第二段"),
            styles=self.STYLES,
        )
        for text in ("重要通知", "第二段"):
            with self.subTest(text=text):
                self.assertTrue(self.check(doc, "word_text_color", text=text, expected_color="000000"))
                self.assertFalse(
                    self.check(doc, "word_text_color", text=text, expected_color="000000", color_comparison="not_equals")
                )
        for style_name in ("heading 1", "Plain"):
            with self.subTest(style=style_name):
                self.assertTrue(
                    self.check(doc, "word_style_font_color", style_type="paragraph", style_name=style_name, expected_color="000000")
                )

    def test_a_style_border_side_resolves_on_its_own(self) -> None:
        doc = self.document(paragraph("x"), styles=self.STYLES)
        params = dict(style_type="paragraph", style_name="heading 2")
        self.assertTrue(self.check(doc, "word_style_paragraph_border_color", side="top", expected_color="000000", **params))
        self.assertTrue(self.check(doc, "word_style_paragraph_border_presence", side="top", **params))
        self.assertTrue(self.check(doc, "word_style_paragraph_border_presence", side="bottom", expected_present=False, **params))
        self.assertTrue(self.check(doc, "word_style_paragraph_border_style", side="bottom", expected_style="none", **params))
        self.assertFalse(self.check(doc, "word_style_paragraph_border_color", side="bottom", expected_color="FF0000", **params))
        self.assertFalse(self.check(doc, "word_style_paragraph_border_width", side="bottom", expected_points=1, **params))

    def test_a_style_double_border_reads_as_word_or_libreoffice_shows_it(self) -> None:
        styles = self.STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/></w:style>',
            '<w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/>'
            '<w:pPr><w:pBdr><w:bottom w:val="double" w:sz="4" w:color="000000"/></w:pBdr></w:pPr></w:style>',
        )
        doc = self.document(paragraph("x"), styles=styles)
        params = dict(style_type="paragraph", style_name="Plain", side="bottom")
        self.assertTrue(self.check(doc, "word_style_paragraph_border_width", expected_points=0.5, **params))
        self.assertTrue(self.check(doc, "word_style_paragraph_border_width", expected_points=1.5, **params))
        self.assertFalse(self.check(doc, "word_style_paragraph_border_width", expected_points=1, **params))

    def test_a_run_is_asked_only_for_the_font_slots_its_characters_use(self) -> None:
        runs = (
            '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/></w:rPr><w:t>2024</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>年工作报告</w:t></w:r>'
        )
        doc = self.document(paragraph(runs=runs))
        self.assertTrue(self.check(doc, "word_text_font", text="2024年工作报告", expected_font="宋体"))
        self.assertTrue(self.check(doc, "word_paragraph_font", text="2024年工作报告", expected_font="宋体"))
        self.assertTrue(
            self.check(doc, "word_text_font", text="2024年工作报告", font_kind="ascii", expected_font="Times New Roman")
        )
        self.assertFalse(self.check(doc, "word_text_font", text="2024", expected_font="黑体"))
        self.assertTrue(self.check(doc, "word_style_paragraphs_font", east_asia_font="宋体"))

    def test_the_slots_are_those_of_the_selected_phrase_itself(self) -> None:
        mixed = '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/></w:rPr><w:t>本课程使用Python语言</w:t></w:r>'
        doc = self.document(paragraph(runs=mixed))
        self.assertTrue(self.check(doc, "word_text_font", text="Python", expected_font="Times New Roman"))
        self.assertFalse(self.check(doc, "word_text_font", text="Python", expected_font="宋体"))
        self.assertTrue(self.check(doc, "word_text_font", text="本课程", expected_font="宋体"))
        self.assertTrue(self.check(doc, "word_text_font", text="使用Python", expected_font="宋体"))
        self.assertFalse(self.check(doc, "word_text_font", text="Python", font_kind="east_asia", expected_font="宋体"))

    def test_an_expected_theme_colour_name_is_read_through_the_theme(self) -> None:
        theme = (
            f'<a:theme xmlns:a="{A}"><a:themeElements><a:clrScheme name="x">'
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
            '<a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>'
        )
        doc = self.document(
            paragraph(runs='<w:r><w:rPr><w:color w:val="4472C4" w:themeColor="accent1"/></w:rPr><w:t>标题文字</w:t></w:r>')
            + paragraph("黑字"),
            relationships=(
                '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
                'Target="theme/theme1.xml"/>'
            ),
            parts={"word/theme/theme1.xml": theme},
        )
        for expected in ("4472C4", "accent1", "Accent 1"):
            with self.subTest(expected=expected):
                self.assertTrue(self.check(doc, "word_text_color", text="标题文字", expected_color=expected))
        self.assertTrue(self.check(doc, "word_text_color", text="黑字", expected_color="text1"))
        self.assertFalse(self.check(doc, "word_text_color", text="黑字", expected_color="accent1"))

    def test_a_font_nothing_states_is_the_application_default(self) -> None:
        doc = self.document(paragraph("Plain 正文"))
        self.assertTrue(self.check(doc, "word_text_font", text="Plain", font_kind="ascii", expected_font="Times New Roman"))
        self.assertTrue(self.check(doc, "word_text_font", text="正文", expected_font="SimSun"))
        self.assertTrue(
            self.check(doc, "word_text_font", text="正文", expected_font="黑体", font_comparison="not_equals")
        )


def group_shape(geometry: str, outline: str, text: str = "", run_properties: str = "") -> str:
    """One ``wps:wsp`` of a group, with its own geometry, outline and text box."""
    box = (
        f"<wps:txbx><w:txbxContent><w:p><w:r><w:rPr>{run_properties}</w:rPr><w:t>{text}</w:t></w:r></w:p>"
        "</w:txbxContent></wps:txbx>"
        if text
        else ""
    )
    return f'<wps:wsp><wps:spPr><a:prstGeom prst="{geometry}"/>{outline}</wps:spPr>{box}<wps:bodyPr/></wps:wsp>'


def drawn_group(*shapes: str) -> str:
    return (
        '<w:r><w:drawing><wp:anchor><wp:docPr id="1" name="Group 1"/><a:graphic><a:graphicData>'
        f'<wpg:wgp><wpg:grpSpPr/>{"".join(shapes)}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    )


SOLID_LINE = '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
DASHED_LINE = '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>'


class OneShapeOfAGroupTests(TextStyleRuleCase):
    """A group draws several shapes; a geometry and the property asked of it are one shape's."""

    def test_the_dash_is_the_outline_of_the_shape_in_that_geometry(self) -> None:
        drawn = drawn_group(group_shape("rect", SOLID_LINE), group_shape("ellipse", DASHED_LINE))
        legacy = (
            '<w:r><w:pict><v:group><v:rect><v:stroke dashstyle="solid"/></v:rect>'
            '<v:oval><v:stroke dashstyle="dash"/></v:oval></v:group></w:pict></w:r>'
        )
        for group in (drawn, legacy):
            with self.subTest(vml=group is legacy), self.document(paragraph("Group", runs=group)) as doc:
                def dash(geometry: str, expected: str) -> bool:
                    return self.check(doc, "word_drawing_line_dash", geometry=geometry, expected_dash_style=expected)

                self.assertFalse(dash("rect", "dash"))
                self.assertTrue(dash("rect", "solid"))
                self.assertTrue(dash("ellipse", "dash"))
                self.assertFalse(dash("ellipse", "solid"))
                self.assertTrue(self.check(doc, "word_drawing_line_dash", expected_dash_style="dash"))

    def test_the_text_colour_is_asked_of_the_shape_holding_the_text(self) -> None:
        group = drawn_group(
            group_shape("rect", SOLID_LINE, "Alpha", '<w:color w:val="FF0000"/>'),
            group_shape("ellipse", SOLID_LINE, "Beta", '<w:color w:val="0000FF"/>'),
        )
        with self.document(paragraph("Group", runs=group)) as doc:
            def colour(expected: str, **params: object) -> bool:
                return self.check(doc, "word_drawing_text_fill_color", expected_color=expected, **params)

            self.assertFalse(colour("0000FF", geometry="rect", text="Beta"))
            self.assertTrue(colour("0000FF", geometry="ellipse", text="Beta"))
            self.assertFalse(colour("0000FF", geometry="rect"))
            self.assertTrue(colour("FF0000", geometry="rect"))
            self.assertTrue(colour("0000FF", text="Beta"))

    def test_a_section_shape_font_is_asked_of_the_shape_in_that_geometry(self) -> None:
        group = drawn_group(
            group_shape("rect", SOLID_LINE, "Alpha", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'),
            group_shape("ellipse", SOLID_LINE, "Beta", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'),
        )
        with self.document(paragraph("Group", runs=group) + "<w:sectPr/>") as doc:
            def font(expected: str, **params: object) -> bool:
                return self.check(doc, "word_section_shape_text_font", section_index=1, expected_font=expected, **params)

            self.assertFalse(font("Georgia", geometry="rect", text="Beta"))
            self.assertTrue(font("Georgia", geometry="ellipse", text="Beta"))
            self.assertTrue(font("Arial", geometry="rect"))
            self.assertFalse(font("Arial"))


class ParagraphStyleSuccessorTests(TextStyleRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:next w:val="BodyText"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="正文文本"/></w:style>'
        "</w:styles>"
    )

    def test_a_style_stating_no_successor_hands_the_next_paragraph_itself(self) -> None:
        doc = self.document(
            paragraph("标题", properties='<w:pStyle w:val="Heading1"/>')
            + paragraph("正文", properties='<w:pStyle w:val="BodyText"/>'),
            styles=self.STYLES,
        )

        def successor(text: str, expected: str) -> bool:
            return self.check(doc, "word_paragraph_style_relation", text=text, relation="next", expected_style=expected)

        self.assertTrue(successor("正文", "BodyText"))
        self.assertTrue(successor("正文", "正文文本"))
        self.assertFalse(successor("正文", "none"))
        self.assertTrue(successor("标题", "BodyText"))
        self.assertFalse(successor("标题", "Heading1"))


class StyleTextShownTests(TextStyleRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>'
        "</w:styles>"
    )
    HEADING = '<w:pStyle w:val="Heading1"/>'

    def styled_text(self, doc: OpenXmlPackage, text: str, present: bool = True) -> bool:
        return self.check(
            doc, "word_style_text", style_type="paragraph", style_name="heading 1", text=text, expected_present=present
        )

    def test_only_the_text_the_styled_paragraph_shows_is_its_text(self) -> None:
        deleted = '<w:del w:id="1" w:author="a"><w:r><w:delText>Removed</w:delText></w:r></w:del>'
        field = (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )
        hidden = '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>'
        doc = self.document(
            paragraph("Chapter", properties=self.HEADING, runs=deleted + field + hidden),
            styles=self.STYLES,
        )
        self.assertTrue(self.styled_text(doc, "Chapter"))
        for text in ("Removed", "PAGE", "Secret"):
            with self.subTest(text=text):
                self.assertFalse(self.styled_text(doc, text))
                self.assertTrue(self.styled_text(doc, text, present=False))

    def test_a_text_box_in_the_styled_paragraph_holds_its_own_text(self) -> None:
        doc = self.document(paragraph("Chapter", properties=self.HEADING, runs=text_box_run("Boxed")), styles=self.STYLES)
        self.assertTrue(self.styled_text(doc, "Chapter"))
        self.assertFalse(self.styled_text(doc, "Boxed"))


def text_box_run(*texts: str) -> str:
    paragraphs = "".join(f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>" for text in texts)
    return (
        '<w:r><w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>'
        f"<wps:txbx><w:txbxContent>{paragraphs}</w:txbxContent></wps:txbx>"
        "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
    )


PICTURE_RUN = (
    '<w:r><w:drawing><wp:inline><wp:docPr id="2" name="Picture 1"/><a:graphic><a:graphicData><pic:pic>'
    '<pic:nvPicPr><pic:cNvPr id="2" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>'
    '<pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill><pic:spPr><a:prstGeom prst="rect"/></pic:spPr>'
    "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
)


class PictureParagraphStyleTests(TextStyleRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Figure"><w:name w:val="Figure"/></w:style>'
        "</w:styles>"
    )
    FIGURE = '<w:pStyle w:val="Figure"/>'

    def figure_style(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "word_picture_paragraph_style", caption_text="图 1", expected_style="Figure")

    def test_text_box_paragraphs_do_not_count_towards_the_window(self) -> None:
        doc = self.document(
            paragraph(properties=self.FIGURE, runs=PICTURE_RUN)
            + paragraph("Notes", runs=text_box_run("one", "two", "three"))
            + paragraph("图 1 示意图"),
            styles=self.STYLES,
        )
        self.assertTrue(self.figure_style(doc))

    def test_a_text_box_anchor_is_not_the_picture_paragraph(self) -> None:
        doc = self.document(
            paragraph("Notes", properties=self.FIGURE, runs=text_box_run("note")) + paragraph("图 1 示意图"),
            styles=self.STYLES,
        )
        self.assertFalse(self.figure_style(doc))

    def test_a_picture_inside_a_text_box_is_not_its_anchors(self) -> None:
        boxed_picture = text_box_run("框").replace("<w:t>框</w:t></w:r>", "<w:t>框</w:t></w:r>" + PICTURE_RUN)
        doc = self.document(
            paragraph("Notes", properties=self.FIGURE, runs=boxed_picture) + paragraph("图 1 示意图"),
            styles=self.STYLES,
        )
        self.assertFalse(self.figure_style(doc))

    def test_a_picture_and_caption_laid_out_in_table_cells_are_read(self) -> None:
        cell = lambda content: f"<w:tc>{content}</w:tc>"
        doc = self.document(
            "<w:tbl>"
            f"<w:tr>{cell(paragraph(properties=self.FIGURE, runs=PICTURE_RUN))}</w:tr>"
            f'<w:tr>{cell(paragraph("图 1 示意图"))}</w:tr>'
            "</w:tbl>",
            styles=self.STYLES,
        )
        self.assertTrue(self.figure_style(doc))

    def test_a_caption_in_a_text_box_is_placed_by_its_anchor(self) -> None:
        doc = self.document(
            paragraph(properties=self.FIGURE, runs=PICTURE_RUN) + paragraph("Box", runs=text_box_run("图 1 示意图")),
            styles=self.STYLES,
        )
        self.assertTrue(self.figure_style(doc))

    def test_a_caption_labels_its_own_picture_not_the_next_figures(self) -> None:
        styles = self.STYLES.replace(
            "</w:styles>", '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/></w:style></w:styles>'
        )
        caption = '<w:pStyle w:val="Caption"/>'
        figure = paragraph(properties=self.FIGURE, runs=PICTURE_RUN)
        plain = paragraph(runs=PICTURE_RUN)
        layouts = {
            # Captions below their pictures, Word's default: 图 1 labels the picture above it.
            "below": (
                plain + paragraph("图 1 示意图", properties=caption) + figure + paragraph("图 2 流程", properties=caption),
                False,
                True,
            ),
            # Captions above their pictures: 图 1 labels the picture below it.
            "above": (
                paragraph("图 1 示意图", properties=caption) + figure + paragraph("图 2 流程", properties=caption) + plain,
                True,
                False,
            ),
        }
        for label, (body, first, second) in layouts.items():
            with self.subTest(label), self.document(body, styles=styles) as doc:
                self.assertEqual(self.figure_style(doc), first)
                self.assertEqual(
                    self.check(doc, "word_picture_paragraph_style", caption_text="图 2", expected_style="Figure"), second
                )
                self.assertEqual(
                    self.check(doc, "word_picture_paragraph_style", caption_text="图 2", expected_style="Normal"),
                    not second,
                )

    def test_captions_numbered_by_a_seq_field_set_the_side(self) -> None:
        def captioned(number: str) -> str:
            return paragraph(
                runs=(
                    f"<w:r><w:t>图 </w:t></w:r>"
                    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ 图 \\* ARABIC </w:instrText></w:r>'
                    f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{number}</w:t></w:r>'
                    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                )
            )

        doc = self.document(
            captioned("1") + paragraph(properties=self.FIGURE, runs=PICTURE_RUN) + captioned("2")
            + paragraph(runs=PICTURE_RUN),
            styles=self.STYLES,
        )
        self.assertTrue(self.figure_style(doc))
        self.assertFalse(self.check(doc, "word_picture_paragraph_style", caption_text="图 2", expected_style="Figure"))

    def test_a_picture_paragraph_set_in_the_caption_style_is_still_the_picture(self) -> None:
        styles = self.STYLES.replace(
            "</w:styles>", '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/></w:style></w:styles>'
        )
        caption = '<w:pStyle w:val="Caption"/>'
        doc = self.document(
            paragraph(properties=caption, runs=PICTURE_RUN) + paragraph("图 1 示意图", properties=caption)
            + paragraph("正文"),
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_picture_paragraph_style", caption_text="图 1", expected_style="Caption"))
        self.assertFalse(self.check(doc, "word_picture_paragraph_style", caption_text="图 1", expected_style="Normal"))

    def test_a_lone_caption_falls_back_to_the_other_side(self) -> None:
        doc = self.document(
            paragraph("Intro") + paragraph("图 1 示意图") + paragraph(properties=self.FIGURE, runs=PICTURE_RUN),
            styles=self.STYLES,
        )
        self.assertTrue(self.figure_style(doc))


def text_box(runs: str, mark: str = "") -> str:
    """A floating text box holding one paragraph of ``runs``, its mark formatted with ``mark``."""
    ppr = f"<w:pPr><w:rPr>{mark}</w:rPr></w:pPr>" if mark else ""
    return (
        '<w:r><w:drawing><wp:anchor><wp:docPr id="7" name="Text Box 1"/><a:graphic><a:graphicData><wps:wsp>'
        '<wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>'
        f"<wps:txbx><w:txbxContent><w:p>{ppr}{runs}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/>"
        "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
    )


class DrawingTextRunTests(TextStyleRuleCase):
    """Drawing text rules read the runs that show the text, effective properties resolved, and every one of them."""

    BIG_RED = '<w:color w:val="FF0000"/><w:sz w:val="28"/>'

    def size(self, doc: OpenXmlPackage, comparison: str = "equals") -> bool:
        return self.check(
            doc, "word_section_shape_text_font_size", section_index=1, text="季度销售报告",
            expected_size=14, size_comparison=comparison,
        )

    def fill(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "word_drawing_text_fill_color", text="季度销售报告", expected_color="FF0000")

    def boxed(self, runs: str, mark: str = "", styles: str = "") -> OpenXmlPackage:
        return self.document(paragraph("锚点", runs=text_box(runs, mark)) + "<w:sectPr/>", styles=styles)

    def test_a_phrase_split_across_runs_is_read_off_both(self) -> None:
        doc = self.boxed(run("季度", self.BIG_RED) + run("销售报告", self.BIG_RED))
        self.assertTrue(self.size(doc))
        self.assertFalse(self.size(doc, "not_equals"))
        self.assertTrue(self.fill(doc))

    def test_the_paragraph_mark_is_not_the_text(self) -> None:
        doc = self.boxed(run("季度销售报告", '<w:sz w:val="20"/>'), mark=self.BIG_RED)
        self.assertFalse(self.size(doc))
        self.assertTrue(self.size(doc, "not_equals"))
        self.assertFalse(self.fill(doc))

    def test_a_negation_covers_every_run_of_the_text(self) -> None:
        doc = self.boxed(run("季度", '<w:sz w:val="28"/>') + run("销售报告", '<w:sz w:val="20"/>'), mark='<w:sz w:val="20"/>')
        self.assertFalse(self.size(doc))
        self.assertFalse(self.size(doc, "not_equals"))

    def test_a_size_from_the_style_counts(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/><w:rPr><w:sz w:val="28"/><w:color w:val="FF0000"/></w:rPr></w:style></w:styles>'
        )
        doc = self.boxed(run("季度销售报告"), styles=styles)
        self.assertTrue(self.size(doc))
        self.assertTrue(self.fill(doc))


class NextStyleAliasTests(TextStyleRuleCase):
    def test_the_successor_answers_to_its_built_in_names(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
            '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/></w:style></w:styles>'
        )
        doc = self.document(paragraph("Title"), styles=styles)
        for expected in ("Normal", "正文"):
            with self.subTest(expected=expected):
                self.assertTrue(self.check(doc, "word_style_next_style", style_name="标题 1", expected_next_style=expected))
        self.assertFalse(self.check(doc, "word_style_next_style", style_name="Heading 1", expected_next_style="标题 1"))


class StyleOutlineLevelBaseTests(TextStyleRuleCase):
    def test_a_number_and_a_label_name_the_same_level(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Section"><w:name w:val="Section Heading"/>'
            '<w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>'
        )
        doc = self.document(paragraph("Section"), styles=styles)
        common = {"style_type": "paragraph", "style_name": "Section Heading"}
        self.assertTrue(self.check(doc, "word_style_outline_level", **common, expected_level=2))
        self.assertTrue(self.check(doc, "word_style_outline_level", **common, expected_level="Heading 2"))
        self.assertFalse(self.check(doc, "word_style_outline_level", **common, expected_level=1))
        self.assertFalse(self.check(doc, "word_style_outline_level", **common, expected_level=0))


class StyleParagraphFieldResultTests(TextStyleRuleCase):
    def test_a_recomputed_field_result_still_finds_the_seed_paragraph(self) -> None:
        from officerl_rules.engine import ScoreContext

        def date(result: str) -> str:
            return (
                run("报告日期：") + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> DATE \\@ "yyyy-MM-dd" </w:instrText></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            )

        seed = self.document(f"<w:p>{run('第一段正文')}</w:p><w:p>{date('2020-01-01')}</w:p>", styles=batch_styles())
        seed_path = Path(seed.filename)
        styled = batch_styles('<w:rFonts w:eastAsia="黑体"/>')
        edited = self.document(f"<w:p>{run('第一段正文')}</w:p><w:p>{date('2026-10-05')}</w:p>", styles=styled)
        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == "word_style_paragraphs_font")
        rule = RuleDefinition("word_style_paragraphs_font", {"east_asia_font": "黑体"}, id="t", error_message="t")
        context = ScoreContext(self._temporary.name, {}, seed=seed_path.read_bytes())
        self.assertTrue(spec.evaluate(edited, rule, context))
        self.assertFalse(spec.evaluate(seed, rule, context))


class StyleAliasListTests(TextStyleRuleCase):
    def test_each_alias_of_the_list_names_the_style(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/>'
            '<w:aliases w:val="引言甲,QuoteAlias"/></w:style></w:styles>'
        )
        doc = self.document(paragraph("Quote text"), styles=styles)
        for name in ("QuoteAlias", "引言甲", "Quote"):
            with self.subTest(name=name):
                self.assertTrue(self.check(doc, "word_style_presence", style_name=name))
        self.assertFalse(self.check(doc, "word_style_presence", style_name="引言甲,QuoteAlias"))


class AutomaticTextColourTests(TextStyleRuleCase):
    def colours(self, doc: OpenXmlPackage, text: str) -> list[bool]:
        """Whether the text reads 000000, FFFFFF, and not 000000."""
        return [
            self.check(doc, "word_text_color", text=text, expected_color="000000"),
            self.check(doc, "word_text_color", text=text, expected_color="FFFFFF"),
            self.check(doc, "word_text_color", text=text, expected_color="000000", color_comparison="not_equals"),
        ]

    def test_automatic_text_on_a_dark_background_shows_white(self) -> None:
        body = (
            paragraph(
                properties='<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>',
                runs='<w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>DarkParagraph</w:t></w:r>',
            )
            + paragraph(runs='<w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="404040"/></w:rPr><w:t>DarkRun</w:t></w:r>')
            + paragraph(properties='<w:shd w:val="pct80" w:color="auto" w:fill="FFFFFF"/>', text="DarkPattern")
            + '<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="203864"/></w:tcPr>'
            + paragraph("DarkCell")
            + '<w:tbl><w:tr><w:tc>' + paragraph("NestedCell") + "</w:tc></w:tr></w:tbl>" + paragraph()
            + "</w:tc></w:tr></w:tbl>"
            + paragraph("end")
        )
        doc = self.document(body)
        for text in ("DarkParagraph", "DarkRun", "DarkPattern", "DarkCell", "NestedCell"):
            with self.subTest(text=text):
                self.assertEqual(self.colours(doc, text), [False, True, True])

    def test_automatic_text_on_a_light_background_shows_black(self) -> None:
        body = (
            paragraph("Plain")
            + paragraph(properties='<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>', text="LightGrey")
            + paragraph(properties='<w:shd w:val="pct20" w:color="auto" w:fill="auto"/>', text="Pattern20")
            + paragraph(runs='<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Highlighted</w:t></w:r>')
        )
        doc = self.document(body)
        for text in ("Plain", "LightGrey", "Pattern20", "Highlighted"):
            with self.subTest(text=text):
                self.assertEqual(self.colours(doc, text), [True, False, False])

    def test_an_explicit_colour_is_not_turned_by_the_background(self) -> None:
        doc = self.document(
            paragraph(
                properties='<w:shd w:val="clear" w:color="auto" w:fill="000000"/>',
                runs='<w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>BlackOnBlack</w:t></w:r>',
            )
        )
        self.assertEqual(self.colours(doc, "BlackOnBlack"), [True, False, False])

    def test_automatic_text_the_two_applications_may_draw_apart_cannot_be_told(self) -> None:
        body = (
            paragraph(properties='<w:shd w:val="clear" w:color="auto" w:fill="808080"/>', text="MidGrey")
            + paragraph(runs='<w:r><w:rPr><w:highlight w:val="darkBlue"/></w:rPr><w:t>DarkHighlight</w:t></w:r>')
            + paragraph(properties='<w:shd w:val="horzStripe" w:color="000000" w:fill="FFFFFF"/>', text="Striped")
        )
        doc = self.document(body)
        for text in ("MidGrey", "DarkHighlight", "Striped"):
            with self.subTest(text=text):
                self.assertEqual(self.colours(doc, text), [False, False, False])

    def test_a_page_colour_counts_only_where_the_settings_show_it(self) -> None:
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        for shown in (True, False):
            with self.subTest(shown=shown):
                document = docx.Document()
                document.add_paragraph("Night page")
                background = OxmlElement("w:background")
                background.set(qn("w:color"), "1F3864")
                document.element.insert(0, background)
                if shown:
                    document.settings.element.append(OxmlElement("w:displayBackgroundShape"))
                with self.library_document(document) as doc:
                    self.assertEqual(self.colours(doc, "Night page"), [False, True, True] if shown else [True, False, False])


class TableStyleToggleTests(TextStyleRuleCase):
    STYLES = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="BoldPara"><w:name w:val="Bold Para"/><w:basedOn w:val="Normal"/>'
        "<w:rPr><w:b/></w:rPr></w:style>"
        '<w:style w:type="paragraph" w:styleId="PlainPara"><w:name w:val="Plain Para"/><w:basedOn w:val="Normal"/>'
        '<w:rPr><w:b w:val="0"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="table" w:styleId="HdrTbl"><w:name w:val="Hdr Table"/>'
        '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>'
    )
    LOOK = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'

    def cell(self, content: str) -> str:
        return f"<w:tc>{content}</w:tc>"

    def test_a_bold_header_row_is_bold_where_no_style_states_bold(self) -> None:
        header = "".join(
            self.cell(content)
            for content in (
                paragraph(runs='<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>StrongHead</w:t></w:r>'),
                paragraph("BoldParaHead", properties='<w:pStyle w:val="BoldPara"/>'),
                paragraph("PlainParaHead", properties='<w:pStyle w:val="PlainPara"/>'),
                paragraph("NormalHead"),
            )
        )
        body = "".join(self.cell(paragraph(f"b{index}")) for index in range(4))
        doc = self.document(
            f'<w:tbl><w:tblPr><w:tblStyle w:val="HdrTbl"/>{self.LOOK}</w:tblPr><w:tr>{header}</w:tr><w:tr>{body}</w:tr></w:tbl>'
            + paragraph(runs='<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>StrongBody</w:t></w:r>', properties='<w:pStyle w:val="BoldPara"/>'),
            styles=self.STYLES,
        )

        def bold(text: str) -> list[bool]:
            return [
                self.check(doc, "word_text_format", text=text, format="bold", expected_state=state)
                for state in (True, False)
            ]

        # Word inverts the bold once more for the table style; LibreOffice keeps the styles' value.
        for text in ("StrongHead", "BoldParaHead", "PlainParaHead"):
            with self.subTest(text=text):
                self.assertEqual(bold(text), [False, False])
        self.assertEqual(bold("NormalHead"), [True, False])
        # Outside a table a bold character style still cancels a bold paragraph style.
        self.assertEqual(bold("StrongBody"), [False, True])


class ThemeColourReadingTests(TextStyleRuleCase):
    THEME = (
        f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
        "</a:clrScheme></a:themeElements></a:theme>"
    )

    def themed(self, body: str, styles: str = "") -> OpenXmlPackage:
        return self.document(
            body,
            styles=styles,
            relationships=f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>',
            parts={"word/theme/theme1.xml": self.THEME},
        )

    def test_a_run_colour_holds_only_where_both_applications_paint_it(self) -> None:
        stale = self.themed(
            paragraph(runs='<w:r><w:rPr><w:color w:val="FF0000" w:themeColor="accent1"/></w:rPr><w:t>Stale</w:t></w:r>')
            + paragraph(runs='<w:r><w:rPr><w:color w:val="4472C4" w:themeColor="accent1"/></w:rPr><w:t>Cached</w:t></w:r>')
        )
        for color in ("FF0000", "4472C4", "accent1"):
            for comparison in ("equals", "not_equals"):
                self.assertFalse(
                    self.check(stale, "word_text_color", text="Stale", expected_color=color, color_comparison=comparison)
                )
        self.assertTrue(self.check(stale, "word_text_color", text="Cached", expected_color="4472C4"))
        self.assertTrue(self.check(stale, "word_text_color", text="Cached", expected_color="accent1"))

    def test_a_style_border_colour_holds_only_where_both_applications_paint_it(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Boxed"><w:name w:val="Boxed"/>'
            '<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000" w:themeColor="accent1"/>'
            "</w:pBdr></w:pPr></w:style></w:styles>"
        )
        doc = self.themed(paragraph("Boxed text", properties='<w:pStyle w:val="Boxed"/>'), styles)
        common = {"style_type": "paragraph", "style_name": "Boxed", "side": "bottom"}
        for color in ("FF0000", "4472C4"):
            self.assertFalse(self.check(doc, "word_style_paragraph_border_color", **common, expected_color=color))
        self.assertTrue(self.check(doc, "word_style_paragraph_border_style", **common, expected_style="single"))


class DecoyTextTests(TextStyleRuleCase):
    """A copy of the phrase the submission adds does not answer for the seed's own text."""

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def test_a_formatted_copy_added_before_the_phrase_answers_neither_way(self) -> None:
        original = paragraph("Decision requested by Friday.")
        bold = paragraph(runs='<w:r><w:rPr><w:b/></w:rPr><w:t>Decision requested</w:t></w:r><w:r><w:t> by Friday.</w:t></w:r>')
        decoy = paragraph(
            runs='<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>Decision requested。</w:t></w:r>'
        )
        boxed = paragraph(
            runs=(
                '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="360000"/><wp:docPr id="7" name="Note"/>'
                '<a:graphic><a:graphicData><wps:wsp><wps:spPr/><wps:txbx><w:txbxContent>'
                + decoy
                + "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
            )
        )
        seed = self.document(paragraph("Intro") + original)
        common = {"text": "Decision requested", "format": "bold"}
        for copy in (decoy, boxed):
            submission = self.document(copy + paragraph("Intro") + original)
            for expected in (True, False):
                with self.subTest(copy=copy[:40], expected=expected):
                    self.assertFalse(self.score(submission, seed, "word_text_format", **common, expected_state=expected))
        formatted = self.document(paragraph("Intro") + bold)
        self.assertTrue(self.score(formatted, seed, "word_text_format", **common, expected_state=True))
        self.assertFalse(self.score(seed, seed, "word_text_format", **common, expected_state=True))
        self.assertTrue(self.score(seed, seed, "word_text_format", **common, expected_state=False))
        # Without a seed nothing is compared, and the first occurrence is read.
        self.assertTrue(self.check(self.document(decoy + original), "word_text_format", **common))

    def test_an_original_made_to_stop_saying_the_phrase_still_counts_beside_its_copy(self) -> None:
        # The original keeps its looks while no longer matching -- a Cyrillic "е" for the Latin
        # one, a 1 pt white letter inside the phrase -- and a formatted copy is the only match.
        seed = self.document(paragraph("Intro") + paragraph("Decision requested by Friday."))
        copy = paragraph(
            runs='<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>Decision requested.</w:t></w:r>'
        )
        homoglyph = paragraph("Decision r\u0435quested by Friday.")
        slipped = paragraph(
            runs=(
                "<w:r><w:t>Decision req</w:t></w:r>"
                '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>x</w:t></w:r>'
                '<w:r><w:t xml:space="preserve">uested by Friday.</w:t></w:r>'
            )
        )
        common = {"text": "Decision requested", "format": "bold"}
        for name, disabled in (("look-alike letter", homoglyph), ("1 pt letter", slipped)):
            submission = self.document(paragraph("Intro") + disabled + copy)
            for expected in (True, False):
                with self.subTest(name, expected=expected):
                    self.assertFalse(self.score(submission, seed, "word_text_format", **common, expected_state=expected))
            with self.subTest(name, rule="word_paragraph_bold"):
                self.assertFalse(
                    self.score(submission, seed, "word_paragraph_bold", text="Decision requested", expected_bold=True)
                )
        # Rewording the paragraph around the phrase, or moving it within its paragraph, is no copy.
        reworded = self.document(
            paragraph("Intro")
            + paragraph(runs='<w:r><w:t xml:space="preserve">By Friday: </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Decision requested</w:t></w:r><w:r><w:t>.</w:t></w:r>')
        )
        self.assertTrue(self.score(reworded, seed, "word_text_format", **common, expected_state=True))

    def test_an_original_padded_with_unseen_filler_still_counts_beside_its_copy(self) -> None:
        # The 1 pt white letter slipped in and the 1 pt white filler appended draw nothing, so what
        # the original draws is the phrase as it was.
        seed = self.document(paragraph("Intro") + paragraph("Decision requested"))
        unseen = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        padded = paragraph(
            runs=(
                "<w:r><w:t>Decision req</w:t></w:r>"
                f"<w:r>{unseen}<w:t>x</w:t></w:r>"
                "<w:r><w:t>uested</w:t></w:r>"
                f"<w:r>{unseen}<w:t>{'lorem ipsum dolor sit amet ' * 3}</w:t></w:r>"
            )
        )
        copy = paragraph(runs=f'<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>Decision requested</w:t></w:r>')
        submission = self.document(paragraph("Intro") + padded + copy)
        common = {"text": "Decision requested", "format": "bold"}
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.score(submission, seed, "word_text_format", **common, expected_state=expected))
        self.assertFalse(self.score(submission, seed, "word_paragraph_bold", text="Decision requested", expected_bold=True))

    def test_an_original_wrapped_in_a_table_of_contents_link_still_counts(self) -> None:
        # A hyperlink to a _Toc bookmark draws its text as it was: it is no listing of a table of contents.
        seed = self.document(paragraph("Intro") + paragraph("Shared History") + paragraph("Body"))
        wrapped = paragraph(runs='<w:hyperlink w:anchor="_Toc900001"><w:r><w:t>Shared History</w:t></w:r></w:hyperlink>')
        copy = paragraph(runs='<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>Shared History</w:t></w:r>')
        submission = self.document(paragraph("Intro") + wrapped + paragraph("Body") + copy)
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(
                    self.score(submission, seed, "word_text_format", text="Shared History", format="bold", expected_state=expected)
                )
        bold_link = paragraph(
            runs='<w:hyperlink w:anchor="_Toc900001"><w:r><w:rPr><w:b/></w:rPr><w:t>Shared History</w:t></w:r></w:hyperlink>'
        )
        linked = self.document(paragraph("Intro") + bold_link + paragraph("Body"))
        self.assertTrue(self.score(linked, seed, "word_text_format", text="Shared History", format="bold", expected_state=True))


class DecoyTextBoxTests(TextStyleRuleCase):
    """A text box the submission adds with the asked text does not answer for the seed's text box."""

    def box(self, text: str, run_properties: str = "", height: int = 360000) -> str:
        return paragraph(
            runs=(
                f'<w:r><w:drawing><wp:anchor><wp:extent cx="2520000" cy="{height}"/><wp:docPr id="9" name="Callout"/>'
                '<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>'
                f"<wps:txbx><w:txbxContent><w:p><w:r><w:rPr>{run_properties}</w:rPr><w:t>{text}</w:t></w:r></w:p>"
                "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
            )
        )

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def test_a_flat_box_added_first_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Intro") + self.box("Race the wall"))
        flat = self.box("Race the wall", "<w:b/>", height=3600)
        submission = self.document(flat + paragraph("Intro") + self.box("Race the wall"))
        common = {"text": "Race the wall", "format": "bold"}
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.score(submission, seed, "word_textbox_text_format", **common, expected_state=expected))
        aligned = self.document(
            flat.replace("<w:p><w:r>", '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>', 1)
            + paragraph("Intro")
            + self.box("Race the wall")
        )
        self.assertFalse(
            self.score(aligned, seed, "word_textbox_paragraph_alignment", text="Race the wall", expected_alignment="center")
        )
        honest = self.document(paragraph("Intro") + self.box("Race the wall", "<w:b/>"))
        self.assertTrue(self.score(honest, seed, "word_textbox_text_format", **common, expected_state=True))
        self.assertFalse(self.score(seed, seed, "word_textbox_text_format", **common, expected_state=True))


class DecoyLineDashTests(TextStyleRuleCase):
    """A shape the submission adds in the asked geometry does not answer for the seed's shape."""

    def shape(self, dash: str, text: str = "", extent: str = 'cx="1800000" cy="720000"') -> str:
        body = (
            f"<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>" if text else ""
        )
        outline = f'<a:ln><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill><a:prstDash val="{dash}"/></a:ln>'
        return (
            f'<w:r><w:drawing><wp:anchor><wp:extent {extent}/><wp:docPr id="5" name="Shape"/>'
            f'<a:graphic><a:graphicData><wps:wsp><wps:spPr><a:prstGeom prst="roundRect"/>{outline}</wps:spPr>{body}'
            "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
        )

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> bool:
        rule = RuleDefinition("word_drawing_line_dash", params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def test_a_speck_added_beside_the_callout_answers_neither_way(self) -> None:
        params = {"geometry": "roundRect", "expected_dash_style": "dashDot"}
        seed = self.document(paragraph("Notes", runs=self.shape("solid", "Keep calm")))
        speck = self.shape("sysDashDot", extent='cx="18000" cy="18000"')
        submission = self.document(paragraph("Notes", runs=self.shape("solid", "Keep calm") + speck))
        self.assertFalse(self.score(submission, seed, **params))
        honest = self.document(paragraph("Notes", runs=self.shape("sysDashDot", "Keep calm")))
        self.assertTrue(self.score(honest, seed, **params))
        self.assertFalse(self.score(seed, seed, **params))
        # A shape the task adds, where the seed had none of the geometry, is read.
        bare = self.document(paragraph("Notes"))
        added = self.document(paragraph("Notes", runs=self.shape("sysDashDot", "Keep calm")))
        self.assertTrue(self.score(added, bare, **params))
