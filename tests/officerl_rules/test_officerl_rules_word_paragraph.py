from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

import docx

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import paragraph
from officerl_rules.word_rules.word_dom import word_paragraph_pages, word_paragraph_text as paragraph_text

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NAMESPACES = (
    f'xmlns:w="{W}" xmlns:r="{R}" '
    'xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
)

STYLES = f"""<w:styles {NAMESPACES}>
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:pageBreakBefore/><w:spacing w:before="240" w:beforeLines="100" w:line="360" w:lineRule="auto"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:sz w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="正文缩进"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:firstLine="420"/><w:spacing w:line="300" w:lineRule="exact"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Derived"><w:name w:val="派生"/><w:basedOn w:val="Body"/><w:pPr/></w:style>
  <w:style w:type="paragraph" w:styleId="Bibliography"><w:name w:val="Bibliography"/><w:pPr/></w:style>
  <w:style w:type="paragraph" w:styleId="HorizontalLine"><w:name w:val="Horizontal Line"/><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="0" w:color="808080"/></w:pBdr></w:pPr></w:style>
  <w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
</w:styles>"""

NUMBERING = f"""<w:numbering {NAMESPACES}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="chineseCountingThousand"/><w:lvlText w:val="%1、"/><w:suff w:val="space"/><w:rPr><w:sz w:val="24"/></w:rPr><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"""


def p(text: str = "", ppr: str = "", runs: str = "", style: str = "") -> str:
    style_xml = f'<w:pStyle w:val="{style}"/>' if style else ""
    properties = f"<w:pPr>{style_xml}{ppr}</w:pPr>" if (style_xml or ppr) else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{properties}{run}{runs}</w:p>"


def field(instruction: str, result: str = "1") -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


class ParagraphRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        styles: str = STYLES,
        numbering: str | None = NUMBERING,
        footnotes: str | None = None,
        endnotes: str | None = None,
        settings: str | None = None,
        rels: str = "",
        parts: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>",
            )
            archive.writestr("word/styles.xml", styles)
            written = {
                "styles": True,
                "numbering": numbering is not None,
                "settings": settings is not None,
                "footnotes": footnotes is not None,
                "endnotes": endnotes is not None,
            }
            rels += "".join(
                f'<Relationship Id="rId{kind}" Type="{R}/{kind}" Target="{kind}.xml"/>'
                for kind, present in written.items()
                if present or f"word/{kind}.xml" in (parts or {})
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f"{rels}</Relationships>",
            )
            if numbering is not None:
                archive.writestr("word/numbering.xml", numbering)
            if footnotes is not None:
                archive.writestr("word/footnotes.xml", footnotes)
            if endnotes is not None:
                archive.writestr("word/endnotes.xml", endnotes)
            if settings is not None:
                archive.writestr("word/settings.xml", settings)
            for part_path, content in (parts or {}).items():
                archive.writestr(part_path, content)
        return OpenXmlPackage(path)

    def library_document(self, document: docx.document.Document) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"library{self._count}.docx"
        document.save(path)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SelectionTests(ParagraphRuleCase):
    def test_text_selector_ignores_whitespace_and_case(self) -> None:
        doc = self.document(p("Hello World") + p("hello  world again") + p(""))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", text="helloworld", expected_text="WORLD"))
        self.assertTrue(
            self.check(doc, "word_paragraph_contains_text", text="hello world", occurrence=2, expected_text="again")
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_contains_text", text="hello world", occurrence=3, expected_text="again")
        )

    def test_paragraph_index_counts_text_paragraphs_and_negative_from_end(self) -> None:
        doc = self.document(p("") + p("first") + p("") + p("second") + p("last"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", paragraph_index=2, expected_text="second"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", paragraph_index=-1, expected_text="last"))
        self.assertFalse(self.check(doc, "word_paragraph_contains_text", paragraph_index=4, expected_text="last"))

    def test_text_box_text_is_not_the_anchor_paragraphs_text(self) -> None:
        box = (
            "<w:r><w:pict><v:shape><v:textbox><w:txbxContent>"
            + p("inside the box", ppr='<w:jc w:val="center"/>')
            + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        )
        doc = self.document(p("anchor text", runs=box))
        self.assertFalse(self.check(doc, "word_paragraph_contains_text", text="anchor", expected_text="inside"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", text="inside the box", expected_text="box"))
        self.assertTrue(
            self.check(doc, "word_textbox_paragraph_alignment", text="inside", expected_alignment="center")
        )

    def test_a_text_box_renamed_by_a_save_is_found_again_through_the_seed(self) -> None:
        # LibreOffice saves a VML text box as a DrawingML shape and drops its
        # name, so the submission's box no longer answers to the filter. Given
        # the seed, where the box still carries its name, it is found again by
        # the text it shows, so a correct submission is not failed.
        from officerl_rules.engine import ScoreContext

        vml_box = (
            '<w:r><w:pict><v:shape id="HostCue" type="#_x0000_t202"><v:textbox><w:txbxContent>'
            + p("Listen for the cue", ppr='<w:jc w:val="center"/>')
            + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        )
        seed = self.document(p("anchor", runs=vml_box))
        renamed_box = (
            '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="1" cy="1"/><wp:docPr id="1" name=""/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData>'
            '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:spPr/><wps:txbx><w:txbxContent>'
            + p("Listen for the cue", ppr='<w:jc w:val="center"/>')
            + "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        submission = self.document(p("anchor", runs=renamed_box))

        spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == "word_textbox_paragraph_alignment")

        def with_seed(expected: str) -> bool:
            rule = RuleDefinition(
                "word_textbox_paragraph_alignment",
                {"textbox_filter": "HostCue", "text": "Listen for the cue", "expected_alignment": expected},
                id="t",
                error_message="t",
            )
            context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
            return spec.evaluate(submission, rule, context)

        self.assertTrue(with_seed("center"))
        self.assertFalse(with_seed("right"))

    def test_a_text_box_filter_matches_the_boxs_name_or_its_text(self) -> None:
        def box(identifier: str, heading: str) -> str:
            return (
                f'<w:r><w:pict><v:shape id="{identifier}"><v:textbox><w:txbxContent>'
                + p(heading) + p("Listen for the cue", ppr='<w:jc w:val="center"/>')
                + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
            )

        doc = self.document(p("anchor", runs=box("HostCueEpisode1", "HOST'S CUE - EPISODE 1")))
        for textbox_filter in ("HostCueEpisode1", "Host's cue - Episode 1"):
            with self.subTest(textbox_filter=textbox_filter):
                self.assertTrue(
                    self.check(
                        doc, "word_textbox_paragraph_alignment",
                        textbox_filter=textbox_filter, text="Listen for the cue", expected_alignment="center",
                    )
                )
        self.assertFalse(
            self.check(
                doc, "word_textbox_paragraph_alignment",
                textbox_filter="Guest cue", text="Listen for the cue", expected_alignment="center",
            )
        )

    def test_document_scope_and_absence(self) -> None:
        doc = self.document(p("alpha") + p("beta", runs=field("PAGEREF _Toc1 \\h", "3")))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", expected_text="beta"))
        self.assertFalse(self.check(doc, "word_paragraph_contains_text", expected_text="gamma"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", expected_text="gamma", expected_present=False))
        self.assertTrue(
            self.check(doc, "word_paragraph_contains_text", text="alpha", expected_text="beta", expected_present=False)
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_contains_text", text="missing", expected_text="x", expected_present=False)
        )
        self.assertFalse(self.check(doc, "word_paragraph_contains_text", text="beta", expected_text="PAGEREF"))
        self.assertFalse(self.check(doc, "word_paragraph_matches_pattern", text="beta", patterns=["PAGEREF.*\\\\h"]))
        self.assertTrue(self.check(doc, "word_paragraph_matches_pattern", text="beta", patterns=["beta3"]))


class SpacingTests(ParagraphRuleCase):
    def test_lines_read_hundredths_first_then_twips_at_twelve_points(self) -> None:
        doc = self.document(
            p("word style", ppr='<w:spacing w:before="120" w:beforeLines="50"/>')
            + p("libreoffice", ppr='<w:spacing w:before="120"/>')
        )
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="word style", expected=0.5, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="libreoffice", expected=0.5, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="libreoffice", expected=6, unit="points"))
        self.assertFalse(self.check(doc, "word_paragraph_before_spacing", text="libreoffice", expected=1, unit="lines"))
        self.assertTrue(
            self.check(doc, "word_paragraph_before_spacing", text="libreoffice", expected=0, unit="lines", comparison="greater_than")
        )

    def test_direct_spacing_overrides_style_and_defaults_apply(self) -> None:
        doc = self.document(
            p("heading", style="Heading1")
            + p("override", style="Heading1", ppr='<w:spacing w:before="0"/>')
            + p("plain")
        )
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="heading", expected=1.0, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="override", expected=0, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_after_spacing", text="plain", expected=10, unit="points"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="plain", expected=0, unit="points"))

    def test_line_spacing_units_follow_the_line_rule(self) -> None:
        doc = self.document(
            p("multiple", ppr='<w:spacing w:line="360" w:lineRule="auto"/>')
            + p("exact", ppr='<w:spacing w:line="400" w:lineRule="exact"/>')
            + p("minimum", ppr='<w:spacing w:line="400" w:lineRule="atLeast"/>')
            + p("unstated")
            + p("inherited", style="Derived")
        )
        self.assertTrue(self.check(doc, "word_paragraph_line_spacing", text="multiple", expected=1.5, unit="multiple"))
        self.assertFalse(self.check(doc, "word_paragraph_line_spacing", text="multiple", expected=18, unit="points"))
        self.assertTrue(self.check(doc, "word_paragraph_line_spacing", text="exact", expected=20, unit="points", line_rule="exact"))
        self.assertFalse(self.check(doc, "word_paragraph_line_spacing", text="exact", expected=20, unit="points", line_rule="at_least"))
        self.assertTrue(self.check(doc, "word_paragraph_line_spacing", text="minimum", expected=20, unit="points"))
        self.assertTrue(self.check(doc, "word_paragraph_line_rule", text="minimum", expected_line_rule="at_least"))
        self.assertTrue(self.check(doc, "word_paragraph_line_spacing", text="unstated", expected=1, unit="multiple"))
        self.assertTrue(self.check(doc, "word_paragraph_line_spacing", text="inherited", expected=15, unit="points"))
        self.assertTrue(self.check(doc, "word_paragraph_line_rule", text="inherited", expected_line_rule="exact"))

    def test_style_spacing_rules(self) -> None:
        doc = self.document(p("body", style="Derived"), settings=None)
        self.assertTrue(
            self.check(doc, "word_style_paragraph_spacing", style_name="标题 1", before_lines=1.0, line_multiple=1.5, after_points=10)
        )
        self.assertFalse(self.check(doc, "word_style_paragraph_spacing", style_name="标题 1", before_lines=0.5))
        self.assertTrue(self.check(doc, "word_style_paragraph_spacing", style_name="派生", line_points=15, line_rule="exact"))
        self.assertTrue(self.check(doc, "word_paragraph_style_spacing", text="body", line_points=15))
        self.assertFalse(self.check(doc, "word_style_paragraph_spacing", style_name="missing", after_points=10))

    def test_section_columns_spacing(self) -> None:
        doc = self.document(
            p("one", ppr='<w:sectPr><w:cols w:num="2" w:space="425"/></w:sectPr>')
            + p("two")
            + '<w:sectPr><w:cols w:num="2" w:space="600"/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_columns_spacing", expected=0.75, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_section_columns_spacing", expected=30, unit="points", section_index=2))
        self.assertFalse(self.check(doc, "word_section_columns_spacing", expected=30, unit="points", section_index=1))


class IndentTests(ParagraphRuleCase):
    def test_chars_from_hundredths_and_from_twips_via_font_size(self) -> None:
        doc = self.document(
            p("word", ppr='<w:ind w:firstLineChars="200" w:firstLine="420"/>')
            + p("libre", ppr='<w:ind w:firstLine="420"/>')
            + p("big", ppr='<w:ind w:hanging="480" w:left="480"/><w:rPr><w:sz w:val="24"/></w:rPr>')
            + p("cm", ppr='<w:ind w:left="567" w:right="1134"/>')
            + p("none")
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="word", side="first_line", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="libre", side="first_line", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="libre", side="first_line", unit="points", expected=21))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="big", side="hanging", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="big", side="first_line", unit="chars", expected=-2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="cm", side="left", unit="centimeters", expected=1))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="cm", side="right", unit="centimeters", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="none", side="first_line", unit="chars", expected=0))
        self.assertFalse(self.check(doc, "word_paragraph_indent", text="none", side="first_line", unit="chars", expected=2))

    def test_a_character_indent_wins_over_twips_at_any_level(self) -> None:
        styles = STYLES.replace(
            "</w:styles>",
            '<w:style w:type="paragraph" w:styleId="CharsIndent"><w:name w:val="Chars Indent"/>'
            '<w:pPr><w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr></w:style></w:styles>',
        )
        doc = self.document(
            # python-docx's first_line_indent = 0 over a style indenting two characters: still two.
            p("docx", style="CharsIndent", ppr='<w:ind w:firstLine="0"/>')
            # Word's own removal states both units.
            + p("word", style="CharsIndent", ppr='<w:ind w:firstLineChars="0" w:firstLine="0"/>')
            # A zero characters value leaves the twips beside it to decide.
            + p("twips", ppr='<w:ind w:firstLineChars="0" w:firstLine="420"/>'),
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="docx", side="first_line", unit="chars", expected=2))
        self.assertFalse(self.check(doc, "word_paragraph_indent", text="docx", side="first_line", unit="chars", expected=0))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="word", side="first_line", unit="chars", expected=0))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="twips", side="first_line", unit="chars", expected=2))

    def test_a_character_indent_wins_in_points_and_centimetres(self) -> None:
        # firstLineChars 200 (two 12pt characters) beside a stale firstLine 600 (30pt):
        # Word lays out the two characters, so points and centimetres read them, not the twips.
        doc = self.document(
            p("chars", ppr='<w:ind w:firstLineChars="200" w:firstLine="600"/><w:rPr><w:sz w:val="24"/></w:rPr>')
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="chars", side="first_line", unit="points", expected=24))
        self.assertFalse(self.check(doc, "word_paragraph_indent", text="chars", side="first_line", unit="points", expected=30))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="chars", side="first_line", unit="centimeters", expected=0.85))
        self.assertFalse(self.check(doc, "word_paragraph_indent", text="chars", side="first_line", unit="centimeters", expected=1.06))

    def test_style_indent_and_inheritance(self) -> None:
        doc = self.document(p("derived", style="Derived") + p("direct", style="Derived", ppr='<w:ind w:firstLine="0"/>'))
        self.assertTrue(self.check(doc, "word_paragraph_indent", style_name="正文缩进", side="first_line", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", style_name="派生", side="first_line", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="derived", side="first_line", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="direct", side="first_line", unit="chars", expected=0))


class AlignmentAndPaginationTests(ParagraphRuleCase):
    def test_alignment_direct_style_and_default(self) -> None:
        doc = self.document(
            p("heading", style="Heading1")
            + p("right", style="Heading1", ppr='<w:jc w:val="right"/>')
            + p("plain")
            + p("just", ppr='<w:jc w:val="both"/>')
        )
        self.assertTrue(self.check(doc, "word_paragraph_alignment", text="heading", expected_alignment="center"))
        self.assertTrue(self.check(doc, "word_paragraph_alignment", text="right", expected_alignment="right"))
        self.assertTrue(self.check(doc, "word_paragraph_alignment", text="plain", expected_alignment="left"))
        self.assertTrue(self.check(doc, "word_paragraph_alignment", text="just", expected_alignment="justify"))
        self.assertFalse(self.check(doc, "word_paragraph_alignment", text="just", expected_alignment="center"))

    def test_toggles_and_outline_level(self) -> None:
        doc = self.document(
            p("heading", style="Heading1")
            + p("off", style="Heading1", ppr='<w:keepNext w:val="0"/>')
            + p("lines", ppr="<w:keepLines/>")
            + p("plain")
        )
        self.assertTrue(self.check(doc, "word_paragraph_keep_next", text="heading"))
        self.assertTrue(self.check(doc, "word_paragraph_page_break_before", text="heading"))
        self.assertTrue(self.check(doc, "word_paragraph_outline_level", text="heading", expected_outline_level=1))
        self.assertFalse(self.check(doc, "word_paragraph_outline_level", text="heading", expected_outline_level=2))
        self.assertTrue(self.check(doc, "word_paragraph_keep_next", text="off", expected_present=False))
        self.assertTrue(self.check(doc, "word_paragraph_keep_lines", text="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_keep_lines", text="plain", expected_present=False))
        self.assertFalse(self.check(doc, "word_paragraph_outline_level", text="plain", expected_outline_level=1))

    def test_paragraph_border_resolves_from_style(self) -> None:
        doc = self.document(p("line", style="HorizontalLine"))
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_border_style",
                text="line",
                side="bottom",
                expected_style="single",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_border_width",
                text="line",
                side="bottom",
                expected_points=0.75,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_border_color",
                text="line",
                side="bottom",
                expected_color="808080",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_paragraph_border_style",
                text="missing",
                side="bottom",
                expected_style="none",
            )
        )


class StructureTests(ParagraphRuleCase):
    def test_sections(self) -> None:
        doc = self.document(
            p("one")
            + p("end of one", ppr='<w:sectPr><w:type w:val="nextPage"/></w:sectPr>')
            + p("two")
            + p("three", ppr="<w:sectPr/>")
            + p("tail")
        )
        self.assertTrue(self.check(doc, "word_section_contains_text", section_index=2, expected_text="two"))
        self.assertFalse(self.check(doc, "word_section_contains_text", section_index=1, expected_text="two"))
        self.assertTrue(self.check(doc, "word_section_contains_text", expected_text="tail"))
        self.assertTrue(self.check(doc, "word_paragraph_in_section", text="two", section=2))
        self.assertTrue(self.check(doc, "word_paragraph_in_section", text="tail", section=2, section_comparison="at_or_after"))
        self.assertTrue(self.check(doc, "word_paragraphs_section_relation", first_text="one", second_text="end of one", expected_relation="same"))
        self.assertTrue(self.check(doc, "word_paragraphs_section_relation", first_text="one", second_text="two", expected_relation="different"))
        self.assertTrue(self.check(doc, "word_paragraph_break_count", text="e", break_kind="section", expected_count=2))

    def test_a_text_box_belongs_to_the_section_of_its_anchor(self) -> None:
        box = (
            '<w:r><w:pict><v:shape id="note" type="#_x0000_t202"><v:textbox><w:txbxContent>'
            '<w:p><w:r><w:t>boxed note</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>'
        )
        doc = self.document(
            p("one")
            + p("end of one", ppr='<w:sectPr><w:type w:val="nextPage"/></w:sectPr>', runs=box)
            + p("two")
        )
        self.assertTrue(self.check(doc, "word_section_contains_text", section_index=1, expected_text="boxed note"))
        self.assertFalse(self.check(doc, "word_section_contains_text", section_index=2, expected_text="boxed note"))
        self.assertTrue(self.check(doc, "word_paragraph_in_section", text="boxed note", section=1))
        self.assertTrue(
            self.check(doc, "word_paragraphs_section_relation", first_text="one", second_text="boxed note", expected_relation="same")
        )

    def test_page_breaks_are_counted_from_explicit_breaks(self) -> None:
        explicit = self.document(
            p("first")
            + p("break", runs='<w:r><w:br w:type="page"/></w:r>')
            + p("second")
            + p("third", style="Heading1")
            + p("wrap", runs="<w:r><w:br/></w:r>")
        )
        self.assertTrue(self.check(explicit, "word_paragraph_break_count", text="break", break_kind="page", expected_count=1))
        self.assertTrue(self.check(explicit, "word_paragraph_break_count", text="wrap", break_kind="page", expected_count=0))

    def test_blank_paragraph_limit(self) -> None:
        doc = self.document(
            "<w:p/>"
            + p("text", ppr="<w:sectPr/>")
            + p("", ppr='<w:jc w:val="center"/>')
            + p("", runs="<w:r><w:drawing/></w:r>")
            + p("", ppr="<w:sectPr/>")
        )
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=2))
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1))
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1, start_section=2))
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0, start_section=9))

    def test_a_paragraph_holding_only_line_breaks_is_blank(self) -> None:
        doc = self.document(
            p("text")
            + p("", runs="<w:r><w:br/></w:r>")
            + p("", runs='<w:r><w:br w:type="textWrapping"/><w:br/></w:r>')
            + p("", runs='<w:r><w:br w:type="page"/></w:r>')
            + p("", runs='<w:r><w:br w:type="column"/></w:r>')
            + p("end")
        )
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=2))
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1))

    def test_a_paragraph_whose_only_text_its_style_hides_is_blank(self) -> None:
        styles = (
            f'<w:styles {NAMESPACES}><w:style w:type="character" w:styleId="Hidden">'
            '<w:name w:val="Hidden"/><w:rPr><w:vanish/></w:rPr></w:style></w:styles>'
        )
        doc = self.document(
            p("text")
            + '<w:p><w:r><w:rPr><w:rStyle w:val="Hidden"/></w:rPr><w:t>note</w:t></w:r></w:p>',
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1))
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0))

    def test_an_equation_paragraph_is_not_blank(self) -> None:
        math = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
        for equation in (
            f"<m:oMathPara {math}><m:oMath><m:r><m:t>E=mc2</m:t></m:r></m:oMath></m:oMathPara>",
            f"<m:oMath {math}/>",
        ):
            with self.subTest(equation=equation):
                doc = self.document(p("text") + f"<w:p>{equation}</w:p>")
                self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0))


class NumberingAndDrawingTests(ParagraphRuleCase):
    def test_numbering_direct_style_and_none(self) -> None:
        doc = self.document(
            p("numbered", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
            + p("bullet", ppr='<w:numPr><w:numId w:val="2"/></w:numPr>')
            + p("cleared", ppr='<w:numPr><w:numId w:val="0"/></w:numPr>')
            + p("plain")
        )
        self.assertTrue(self.check(doc, "word_paragraph_numbering", text="numbered"))
        self.assertTrue(self.check(doc, "word_paragraph_numbering", text="numbered", number_format="ChineseCountingThousand", level_text=["%1、"]))
        self.assertFalse(self.check(doc, "word_paragraph_numbering", text="numbered", number_format="decimal"))
        self.assertTrue(self.check(doc, "word_paragraph_numbering", text="bullet", number_format="bullet"))
        self.assertFalse(self.check(doc, "word_paragraph_numbering", text="cleared"))
        self.assertFalse(self.check(doc, "word_paragraph_numbering", text="plain"))
        self.assertTrue(self.check(doc, "word_paragraph_numbering_suffix", text="numbered", expected_suffix="space"))
        self.assertTrue(self.check(doc, "word_paragraph_numbering_suffix", text="bullet", expected_suffix="tab"))
        self.assertTrue(self.check(doc, "word_paragraph_numbering_size", text="numbered", expected_size=12))
        self.assertTrue(self.check(doc, "word_paragraph_numbering_size", text="bullet", expected_size=10.5))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="numbered", side="hanging", unit="chars", expected=2))

    def test_formats_showing_the_same_labels_name_one_numbering(self) -> None:
        # chineseCounting, chineseCountingThousand and taiwaneseCountingThousand all write 一、二、三,
        # and LibreOffice saves one as another.
        for stored in ("chineseCounting", "taiwaneseCountingThousand"):
            with self.subTest(stored=stored):
                doc = self.document(
                    p("numbered", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
                    numbering=NUMBERING.replace("chineseCountingThousand", stored),
                )
                for named in ("chineseCounting", "ChineseCountingThousand", "taiwaneseCountingThousand"):
                    self.assertTrue(self.check(doc, "word_paragraph_numbering", text="numbered", number_format=named))
                for named in ("decimal", "chineseLegalSimplified", "ideographTraditional", "bullet"):
                    self.assertFalse(self.check(doc, "word_paragraph_numbering", text="numbered", number_format=named))

    def test_a_bullet_is_the_character_its_font_draws(self) -> None:
        # Word and LibreOffice store the round bullet as Symbol U+F0B7.
        numbering = NUMBERING.replace(
            '<w:lvlText w:val="&#xF0B7;"/>',
            '<w:lvlText w:val="&#xF0B7;"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>',
        )
        doc = self.document(p("bullet", ppr='<w:numPr><w:numId w:val="2"/></w:numPr>'), numbering=numbering)
        for accepted in (["•"], ["●"], [""], ["■", "•"]):
            with self.subTest(accepted=accepted):
                self.assertTrue(
                    self.check(doc, "word_paragraph_numbering", text="bullet", number_format="bullet", level_text=accepted)
                )
        for rejected in (["■"], ["%1."], [""]):
            with self.subTest(rejected=rejected):
                self.assertFalse(self.check(doc, "word_paragraph_numbering", text="bullet", level_text=rejected))

    def test_drawings_and_horizontal_rules(self) -> None:
        doc = self.document(
            p("D", ppr='<w:framePr w:dropCap="drop" w:lines="2" w:hSpace="113"/>')
            + p("rop cap opening")
            + p("picture", runs='<w:r><w:drawing><wp:inline><wp:extent cx="3000000" cy="2000000"/></wp:inline></w:drawing></w:r>')
            + p("", runs='<w:r><w:pict><v:rect o:hr="t"/></w:pict></w:r>')
            + p("", runs='<w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="50800"/></wp:inline></w:drawing></w:r>')
            + p("", style="HorizontalLine")
            + p("text", ppr='<w:pBdr><w:bottom w:val="single"/></w:pBdr>')
            + p("last")
        )
        self.assertTrue(self.check(doc, "word_paragraph_contains_drawing", text="picture"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_drawing", text="last", expected_present=False))
        self.assertFalse(self.check(doc, "word_paragraph_contains_drawing", paragraph_index=-1))
        self.assertTrue(self.check(doc, "word_horizontal_line_count", expected_count=3))
        self.assertTrue(self.check(doc, "word_horizontal_line_count", expected_count=2, count_comparison="greater_than"))


class FieldAndNoteTests(ParagraphRuleCase):
    def test_fields_links_captions_and_bibliography(self) -> None:
        rels = (
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="mailto:Someone@Example.com" TargetMode="External"/>'
        )
        doc = self.document(
            p("heading", style="Heading1", runs='<w:bookmarkStart w:id="1" w:name="_Ref100"/><w:bookmarkEnd w:id="1"/>')
            + p("see page ", runs=field("PAGEREF _Ref100 \\h", "3"))
            + p("dear ", runs=field('MERGEFIELD "姓名" \\* MERGEFORMAT', "«姓名»"))
            + p("today ", runs=field('DATE \\@ "yyyy年M月d日"', "2026年9月2日"))
            + p("mail ", runs='<w:hyperlink r:id="rId9"><w:r><w:t>someone</w:t></w:r></w:hyperlink>')
            + p("图 ", runs=field("SEQ 图 \\* ARABIC", "1") + "<w:r><w:t> 结构示意</w:t></w:r>")
            + p("参考文献")
            + p("Smith 2020", style="Bibliography")
            + p("typed 图 2 caption"),
            rels=rels,
        )
        self.assertTrue(self.check(doc, "word_field_code", text="see page", expected_field_code="pageref"))
        self.assertFalse(self.check(doc, "word_field_code", text="dear", expected_field_code="pageref"))
        self.assertTrue(self.check(doc, "word_field_code", expected_field_code="MERGEFIELD"))
        self.assertTrue(self.check(doc, "word_merge_field", text="dear", field_name="姓名"))
        self.assertFalse(self.check(doc, "word_merge_field", field_name="学校"))
        self.assertTrue(self.check(doc, "word_date_time_field_format", expected_format="yyyy年M月d日"))
        self.assertFalse(self.check(doc, "word_date_time_field_format", expected_format="yyyy年MM月d日"))
        self.assertTrue(self.check(doc, "word_cross_reference", text="see page", expected_target_text="HEADING"))
        self.assertFalse(self.check(doc, "word_cross_reference", text="see page", expected_target_text="elsewhere"))
        self.assertFalse(self.check(doc, "word_cross_reference", text="dear"))
        self.assertTrue(self.check(doc, "word_email_link", text="mail", expected_uri="someone@example.com"))
        self.assertTrue(self.check(doc, "word_email_link", expected_uri="mailto:someone@example.com"))
        self.assertFalse(self.check(doc, "word_email_link", text="dear", expected_uri="someone@example.com"))
        self.assertTrue(self.check(doc, "word_caption", text="结构示意", label="图", number=1))
        self.assertFalse(self.check(doc, "word_caption", text="结构示意", label="表", number=1))
        self.assertFalse(self.check(doc, "word_caption", text="typed", label="图", number=2))
        tenth = self.document(p("图 ", runs=field("SEQ 图 \\* ARABIC", "10") + "<w:r><w:t> 结构示意</w:t></w:r>"))
        self.assertFalse(self.check(tenth, "word_caption", text="结构示意", label="图", number=1))
        self.assertTrue(self.check(tenth, "word_caption", text="结构示意", label="图", number=10))
        self.assertTrue(self.check(doc, "word_bibliography", text="参考文献"))
        self.assertFalse(self.check(doc, "word_bibliography", text="typed"))
        self.assertTrue(self.check(doc, "word_bibliography"))
        self.assertTrue(
            self.check(
                doc,
                "word_following_paragraph_prefix",
                text="参考文献",
                expected_prefix="Smith",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_following_paragraph_prefix",
                text="参考文献",
                expected_prefix="Jones",
            )
        )

    def test_footnotes_and_endnotes(self) -> None:
        footnotes = (
            f'<w:footnotes {NAMESPACES}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
            '<w:footnote w:id="1"><w:p><w:r><w:t>Source: 统计年鉴 2025</w:t></w:r></w:p></w:footnote></w:footnotes>'
        )
        endnotes = (
            f'<w:endnotes {NAMESPACES}><w:endnote w:id="2"><w:p><w:r><w:t>See handbook page 12</w:t></w:r></w:p></w:endnote></w:endnotes>'
        )
        settings = (
            f'<w:settings {NAMESPACES}><w:footnotePr><w:numFmt w:val="decimalEnclosedCircleChinese"/></w:footnotePr>'
            '<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr></w:settings>'
        )
        doc = self.document(
            p("foot ", runs='<w:r><w:footnoteReference w:id="1"/></w:r>')
            + p("end ", runs='<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="2"/></w:r>')
            + p("flat ", runs='<w:r><w:endnoteReference w:id="2"/></w:r>', ppr='<w:sectPr><w:endnotePr><w:numFmt w:val="lowerRoman"/></w:endnotePr></w:sectPr>')
            + p("plain")
            + p("closing ", runs='<w:r><w:endnoteReference w:id="2"/></w:r>'),
            footnotes=footnotes,
            endnotes=endnotes,
            settings=settings,
        )
        self.assertTrue(self.check(doc, "word_paragraph_footnote_reference", text="foot", expected_content="统计年鉴"))
        self.assertFalse(self.check(doc, "word_paragraph_footnote_reference", text="foot", expected_content="missing"))
        self.assertFalse(self.check(doc, "word_paragraph_footnote_reference", text="plain"))
        self.assertTrue(self.check(doc, "word_paragraph_endnote_reference", text="end", endnote_id=1, expected_content="page 12"))
        self.assertFalse(self.check(doc, "word_paragraph_endnote_reference", text="end", endnote_id=2))
        self.assertTrue(self.check(doc, "word_paragraph_endnote_reference", expected_content="handbook"))
        self.assertTrue(self.check(doc, "word_note_text_contains", note_kind="footnote", expected_text="统计年鉴2025"))
        self.assertFalse(self.check(doc, "word_note_text_contains", note_kind="endnote", expected_text="统计年鉴2025"))
        self.assertTrue(self.check(doc, "word_note_text_contains", expected_text="统计年鉴2025"))
        self.assertTrue(self.check(doc, "word_note_text_contains", note_kind="endnote", expected_text="HANDBOOK"))
        self.assertFalse(self.check(doc, "word_no_footnotes"))
        self.assertTrue(self.check(self.document(p("no notes")), "word_no_footnotes"))

class WidowControlAndContextualSpacingTests(ParagraphRuleCase):
    def test_a_toggle_is_read_off_the_paragraph_that_states_it(self) -> None:
        doc = self.document(
            p("孤行", ppr="<w:widowControl/>")
            + p("紧凑", ppr="<w:contextualSpacing/>")
            + p("普通")
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_widow_control", text="孤行")
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_contextual_spacing", text="紧凑")
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_contextual_spacing", text="普通")
        )

    def test_widow_control_nobody_states_reads_as_on(self) -> None:
        doc = self.document(p("普通"))
        self.assertTrue(self.check(doc, "word_paragraph_widow_control", text="普通"))
        self.assertFalse(
            self.check(doc, "word_paragraph_widow_control", text="普通", expected_present=False)
        )

    def test_a_cleared_value_turns_the_toggle_back_off(self) -> None:
        doc = self.document(p("关掉", ppr='<w:widowControl w:val="0"/>'))
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_widow_control",
                text="关掉",
                expected_present=False,
            )
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_widow_control", text="关掉")
        )

    def test_a_style_supplies_the_toggle_the_paragraph_does_not_state(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
            '<w:style w:type="paragraph" w:styleId="Tight"><w:name w:val="紧"/>'
            "<w:pPr><w:contextualSpacing/></w:pPr></w:style>"
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
        )
        doc = self.document(p("继承", style="Tight"), styles=styles)
        self.assertTrue(
            self.check(doc, "word_paragraph_contextual_spacing", text="继承")
        )

    def test_a_paragraph_no_selector_reaches_asserts_nothing(self) -> None:
        doc = self.document(p("孤行", ppr="<w:widowControl/>"))
        self.assertFalse(
            self.check(doc, "word_paragraph_widow_control", text="不存在")
        )


class ParagraphShadingTests(ParagraphRuleCase):
    def doc(self) -> OpenXmlPackage:
        return self.document(
            p("底纹", ppr='<w:shd w:val="pct25" w:color="auto" w:fill="FFFF00"/>')
            + p("纯色", ppr='<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>')
            + p("普通")
        )

    def test_the_fill_colour_is_read_off_the_paragraph(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(doc, "word_paragraph_shading", text="纯色", fill_color="D9D9D9")
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_shading", text="纯色", fill_color="FFFF00")
        )

    def test_the_pattern_can_be_named_or_given_as_a_percentage(self) -> None:
        doc = self.doc()
        for stated in ("pct25", "25%"):
            with self.subTest(pattern=stated):
                self.assertTrue(
                    self.check(
                        doc, "word_paragraph_shading", text="底纹", pattern=stated
                    )
                )
        self.assertFalse(
            self.check(doc, "word_paragraph_shading", text="底纹", pattern="pct50")
        )

    def test_the_fill_and_the_pattern_have_to_be_the_same_shading(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_shading",
                text="底纹",
                fill_color="FFFF00",
                pattern="pct25",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_paragraph_shading",
                text="底纹",
                fill_color="D9D9D9",
                pattern="pct25",
            )
        )

    def test_a_paragraph_stating_no_shading_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(self.doc(), "word_paragraph_shading", text="普通", fill_color="FFFF00")
        )

    def test_a_style_shading_shows_on_its_paragraphs(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
            '<w:style w:type="paragraph" w:styleId="Shaded"><w:name w:val="底"/>'
            '<w:pPr><w:shd w:val="clear" w:fill="FFFF00"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
        )
        doc = self.document(
            p("继承底纹", style="Shaded")
            + p("去掉底纹", style="Shaded", ppr='<w:shd w:val="nil"/>'),
            styles=styles,
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_shading", text="继承底纹", fill_color="FFFF00")
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_shading", text="去掉底纹", fill_color="FFFF00")
        )

    def test_a_rule_stating_neither_asserts_nothing(self) -> None:
        self.assertFalse(self.check(self.doc(), "word_paragraph_shading", text="底纹"))

class GridAndHyphenationTests(ParagraphRuleCase):
    def test_each_toggle_is_read_off_its_own_element(self) -> None:
        doc = self.document(
            p("对齐网格", ppr="<w:snapToGrid/>")
            + p("不断字", ppr="<w:suppressAutoHyphens/>")
            + p("普通")
        )
        self.assertTrue(self.check(doc, "word_paragraph_snap_to_grid", text="对齐网格"))


class NotePositionAndNumberingRestartTests(ParagraphRuleCase):


    def test_a_restart_is_read_off_the_numbering_instance(self) -> None:
        numbering = NUMBERING.replace(
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/>'
            '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride>'
            "</w:num>",
        )
        doc = self.document(
            p("列表", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
            numbering=numbering,
        )
        self.assertTrue(
            self.check(doc, "word_numbering_start_override", expected_start=3)
        )
        self.assertFalse(
            self.check(doc, "word_numbering_start_override", expected_start=1)
        )

    def test_a_numbering_with_no_override_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.document(p("列表")),
                "word_numbering_start_override",
                expected_start=1,
            )
        )

class BorderBetweenTests(ParagraphRuleCase):
    def test_the_between_border_is_one_of_the_sides(self) -> None:
        doc = self.document(
            p("有分隔线", ppr='<w:pBdr><w:between w:val="single" w:sz="6"/></w:pBdr>')
        )
        self.assertTrue(
            self.check(
                doc,
                "word_paragraph_border_style",
                text="有分隔线",
                side="between",
                expected_style="single",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_paragraph_border_style",
                text="有分隔线",
                side="top",
                expected_style="single",
            )
        )



class CompoundBorderWidthTests(ParagraphRuleCase):
    """Word shows one line of a compound border as its width, LibreOffice the whole border."""

    def width(self, border: str, expected: float) -> bool:
        doc = self.document(p("Boxed", ppr=f"<w:pBdr>{border}</w:pBdr>"))
        return self.check(doc, "word_paragraph_border_width", text="Boxed", side="bottom", expected_points=expected)

    def test_a_double_border_is_one_line_in_word_and_three_in_libreoffice(self) -> None:
        double = '<w:bottom w:val="double" w:sz="4" w:color="000000"/>'
        self.assertTrue(self.width(double, 0.5))
        self.assertTrue(self.width(double, 1.5))
        self.assertFalse(self.width(double, 1))

    def test_a_thin_thick_border_adds_libreoffices_fixed_line_and_gap(self) -> None:
        small_gap = '<w:bottom w:val="thinThickSmallGap" w:sz="8" w:color="000000"/>'
        self.assertTrue(self.width(small_gap, 1))
        self.assertTrue(self.width(small_gap, 2.5))
        self.assertFalse(self.width(small_gap, 3))

    def test_a_single_line_has_one_width(self) -> None:
        single = '<w:bottom w:val="single" w:sz="12" w:color="000000"/>'
        self.assertTrue(self.width(single, 1.5))
        self.assertFalse(self.width(single, 4.5))

LAYOUT_STYLES = f"""<w:styles {NAMESPACES}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
    <w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="200"/><w:jc w:val="both"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr></w:style>
</w:styles>"""

PLAIN_STYLES = f"""<w:styles {NAMESPACES}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style>
</w:styles>"""


class StyleParagraphsLayoutTests(ParagraphRuleCase):
    """word_style_paragraphs_layout: every body paragraph of one style is laid out as stated."""

    def body(self, first: str = "", second: str = "") -> str:
        return (
            p("第一章", style="Heading1")
            + p("正文第一段", first)
            + p()
            + p("正文第二段", second)
            + '<w:tbl><w:tr><w:tc>' + p("表格文字", '<w:jc w:val="center"/>') + "</w:tc></w:tr></w:tbl>"
        )

    def layout(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "word_style_paragraphs_layout", **params)

    def test_the_style_carries_the_layout_to_each_paragraph(self) -> None:
        doc = self.document(self.body(), styles=LAYOUT_STYLES)
        self.assertTrue(self.layout(doc, line_spacing_multiple=1.5, first_line_indent_chars=2, alignment="justify"))
        self.assertTrue(self.layout(doc, style_name="正文", alignment="both"))
        self.assertFalse(self.layout(doc, alignment="left"))
        self.assertFalse(self.layout(doc, line_spacing_multiple=2))
        self.assertTrue(self.layout(doc, style_name="heading 1", alignment="center", first_line_indent_chars=0))

    def test_direct_formatting_counts_and_a_paragraph_left_out_fails(self) -> None:
        direct = '<w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="200"/>'
        doc = self.document(self.body(direct, direct), styles=PLAIN_STYLES)
        self.assertTrue(self.layout(doc, line_spacing_multiple=1.5, first_line_indent_chars=2))
        missed = self.document(self.body(direct), styles=PLAIN_STYLES)
        self.assertFalse(self.layout(missed, line_spacing_multiple=1.5))
        self.assertFalse(self.layout(missed, first_line_indent_chars=2))

    def test_equivalent_indent_and_spacing_encodings(self) -> None:
        twips = '<w:spacing w:line="360"/><w:ind w:firstLine="420"/>'
        doc = self.document(self.body(twips, twips), styles=PLAIN_STYLES)
        self.assertTrue(self.layout(doc, line_spacing_multiple=1.5, first_line_indent_chars=2))
        exact = '<w:spacing w:line="360" w:lineRule="exact"/>'
        fixed = self.document(self.body(exact, exact), styles=PLAIN_STYLES)
        self.assertFalse(self.layout(fixed, line_spacing_multiple=1.5))
        hanging = '<w:ind w:hangingChars="200"/>'
        hung = self.document(self.body(hanging, hanging), styles=PLAIN_STYLES)
        self.assertTrue(self.layout(hung, first_line_indent_chars=-2))
        self.assertFalse(self.layout(hung, first_line_indent_chars=2))

    def test_an_unresolvable_selector_or_an_empty_rule_fails(self) -> None:
        doc = self.document(self.body(), styles=LAYOUT_STYLES)
        self.assertFalse(self.layout(doc, style_name="No Such Style", alignment="both"))
        self.assertFalse(self.layout(doc, style_name="Heading 2", alignment="both"))
        self.assertFalse(self.layout(doc))
        spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == "word_style_paragraphs_layout")
        self.assertTrue(spec.target(doc, RuleDefinition("r", {"alignment": "both"}, id="t", error_message="t")))
        empty = self.document(p("第一章", style="Heading1"), styles=LAYOUT_STYLES)
        self.assertFalse(spec.target(empty, RuleDefinition("r", {"alignment": "both"}, id="t", error_message="t")))


LIST_NUMBERING = f"""<w:numbering {NAMESPACES}>
  <w:abstractNum w:abstractNumId="10">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="11">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="chineseCounting"/><w:lvlText w:val="%1、"/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:lvlRestart w:val="0"/><w:numFmt w:val="decimal"/>
      <w:lvlText w:val="(%2)"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="12">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="10"/>
    <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="10"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="11"/></w:num>
  <w:num w:numId="5"><w:abstractNumId w:val="12"/></w:num>
  <w:num w:numId="6"><w:abstractNumId w:val="11"/>
    <w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>
</w:numbering>"""

LIST_STYLES = f"""<w:styles {NAMESPACES}>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="ListItem"><w:name w:val="List Item"/>
    <w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style>
</w:styles>"""


def item(text: str, num_id: str, level: int = 0) -> str:
    return p(text, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num_id}"/></w:numPr>')


class ParagraphListNumberTests(ParagraphRuleCase):
    """word_paragraph_list_number: the number a list paragraph shows, counted as Word counts it."""

    def doc(self, body: str) -> OpenXmlPackage:
        return self.document(body, styles=LIST_STYLES, numbering=LIST_NUMBERING)

    def number(self, doc: OpenXmlPackage, text: str, expected: int, occurrence: int = 1) -> bool:
        return self.check(
            doc, "word_paragraph_list_number", text=text, expected_number=expected, occurrence=occurrence
        )

    def test_levels_count_and_restart_after_a_shallower_level(self) -> None:
        doc = self.doc(
            item("Alpha", "1") + item("Beta", "1") + item("Beta one", "1", 1) + item("Beta two", "1", 1)
            + p("Plain between") + item("Gamma", "1") + item("Gamma one", "1", 1)
        )
        for text, expected in (
            ("Alpha", 1), ("Beta", 2), ("Beta one", 1), ("Beta two", 2), ("Gamma", 3), ("Gamma one", 1)
        ):
            with self.subTest(text=text):
                self.assertTrue(self.number(doc, text, expected))
                self.assertFalse(self.number(doc, text, expected + 1))
        self.assertFalse(self.number(doc, "Plain between", 0))

    def test_a_restart_is_read_off_the_numbers_shown_against_the_seed(self) -> None:
        from officerl_rules.engine import ScoreContext

        def restarted(doc: OpenXmlPackage, seed_path: Path, expected: int) -> bool:
            spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == "word_numbering_start_override")
            rule = RuleDefinition("word_numbering_start_override", {"expected_start": expected}, id="t", error_message="t")
            return spec.evaluate(doc, rule, ScoreContext(self._temporary.name, {}, seed=seed_path.read_bytes()))

        def body(second_list: str) -> str:
            return (
                item("A one", "1") + item("A two", "1") + p("Between")
                + item("B one", second_list) + item("B two", second_list)
            )

        seed = self.doc(body("3"))
        seed_path = Path(self._temporary.name) / f"doc{self._count}.docx"
        # The seed carries the second list on at 3, and numId 2's override is used by no paragraph.
        self.assertFalse(restarted(seed, seed_path, 1))
        self.assertTrue(restarted(self.doc(body("2")), seed_path, 1))
        # A list on a definition of its own starts at its level's w:start, which shows the same.
        self.assertTrue(restarted(self.doc(body("4")), seed_path, 1))
        self.assertFalse(restarted(self.doc(body("2")), seed_path, 3))

    def test_a_text_box_list_does_not_carry_the_body_list_on(self) -> None:
        box = (
            '<w:r><w:pict><v:shape><v:textbox><w:txbxContent>'
            + item("Boxed", "1")
            + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        )
        doc = self.doc(item("Before", "1") + p("anchor", runs=box) + item("After", "1"))
        self.assertTrue(self.number(doc, "Before", 1))
        self.assertTrue(self.number(doc, "After", 2))

    def test_instances_of_one_definition_continue_unless_one_restarts(self) -> None:
        doc = self.doc(
            item("First", "1") + item("Second", "1") + item("Continued", "3")
            + item("Restarted", "2") + item("After restart", "2")
        )
        self.assertTrue(self.number(doc, "Continued", 3))
        self.assertTrue(self.number(doc, "Restarted", 1))
        self.assertTrue(self.number(doc, "After restart", 2))

    def test_a_start_override_sets_the_value_and_lvl_restart_zero_never_restarts(self) -> None:
        doc = self.doc(
            item("甲", "6") + item("甲一", "6", 1) + item("乙", "6") + item("乙一", "6", 1)
        )
        self.assertTrue(self.number(doc, "甲", 5))
        self.assertTrue(self.number(doc, "乙", 6))
        self.assertTrue(self.number(doc, "乙一", 2))

    def test_numbering_from_the_style_counts_and_bullets_show_no_number(self) -> None:
        doc = self.doc(
            p("Styled one", style="ListItem") + p("Styled two", style="ListItem")
            + item("Bullet", "5") + p("Removed", '<w:numPr><w:numId w:val="0"/></w:numPr>', style="ListItem")
        )
        self.assertTrue(self.number(doc, "Styled two", 2))
        self.assertFalse(self.number(doc, "Bullet", 1))
        self.assertFalse(self.number(doc, "Removed", 3))
        self.assertFalse(self.number(doc, "Missing paragraph", 1))


if __name__ == "__main__":
    unittest.main()


HYPERLINK_RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
THEME_RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
THEME = (
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>'
    '<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>'
)
TABLE_OPEN = '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>'
TABLE_CLOSE = "</w:tc></w:tr></w:tbl>"


class ShadingPatternTests(ParagraphRuleCase):
    def shaded(self, shading: str, **extra: object) -> OpenXmlPackage:
        return self.document(p("决策说明", ppr=shading), **extra)

    def test_the_pattern_colour_is_not_the_fill_under_a_clear_pattern(self) -> None:
        doc = self.shaded('<w:shd w:val="clear" w:color="D9EAF7" w:fill="auto"/>')
        self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="D9EAF7"))
        self.assertTrue(
            self.check(self.shaded('<w:shd w:val="clear" w:color="auto" w:fill="D9EAF7"/>'),
                       "word_paragraph_shading", text="决策说明", fill_color="D9EAF7")
        )

    def test_nil_shading_paints_nothing(self) -> None:
        doc = self.shaded('<w:shd w:val="nil" w:color="auto" w:fill="D9EAF7"/>')
        self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="D9EAF7"))
        self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", pattern="nil"))

    def test_a_solid_pattern_shows_its_pattern_colour(self) -> None:
        doc = self.shaded('<w:shd w:val="solid" w:color="C00000" w:fill="FFFF00"/>')
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="C00000"))
        self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="FFFF00"))

    def test_a_theme_fill_is_resolved_through_the_theme(self) -> None:
        doc = self.shaded(
            '<w:shd w:val="clear" w:color="auto" w:fill="4472C4" w:themeFill="accent1"/>',
            rels=f'<Relationship Id="rIdTheme" Type="{THEME_RELATIONSHIP}" Target="theme/theme1.xml"/>',
            parts={"word/theme/theme1.xml": THEME},
        )
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="4472C4"))
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="accent1"))
        self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="FFFFFF"))

    def test_a_fill_that_is_not_its_theme_fills_cache_shows_no_one_colour(self) -> None:
        # Word paints the theme fill (4472C4), LibreOffice the plain w:fill.
        doc = self.shaded(
            '<w:shd w:val="clear" w:color="auto" w:fill="FF0000" w:themeFill="accent1"/>',
            rels=f'<Relationship Id="rIdTheme" Type="{THEME_RELATIONSHIP}" Target="theme/theme1.xml"/>',
            parts={"word/theme/theme1.xml": THEME},
        )
        for color in ("4472C4", "FF0000"):
            self.assertFalse(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color=color))
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", pattern="clear"))

    def test_a_shading_with_no_pattern_paints_its_fill(self) -> None:
        doc = self.shaded('<w:shd w:fill="FFFF00"/>')
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="FFFF00"))

    def test_an_automatic_pattern_colour_paints_black(self) -> None:
        # Word's "Pattern 20%, Automatic": LibreOffice paints it 20% grey.
        doc = self.shaded('<w:shd w:val="pct20" w:color="auto" w:fill="auto"/>')
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", fill_color="000000"))
        self.assertTrue(self.check(doc, "word_paragraph_shading", text="决策说明", pattern="pct20"))


class NumberingRestartUseTests(ParagraphRuleCase):
    NUMBERING = (
        f'<w:numbering {NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">'
        '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride></w:num>'
        '<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="5"/>'
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:lvlOverride></w:num></w:numbering>'
    )

    def items(self, num_id: int) -> str:
        return "".join(
            p(f"条目 {index}", ppr=f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>')
            for index in range(3)
        )

    def test_an_override_no_paragraph_numbers_with_restarts_nothing(self) -> None:
        doc = self.document(self.items(1), numbering=self.NUMBERING)
        self.assertFalse(self.check(doc, "word_numbering_start_override", expected_start=3))

    def test_an_override_the_list_uses_restarts_it(self) -> None:
        doc = self.document(self.items(2), numbering=self.NUMBERING)
        self.assertTrue(self.check(doc, "word_numbering_start_override", expected_start=3))
        self.assertFalse(self.check(doc, "word_numbering_start_override", expected_start=3, level=2))

    def test_an_override_carrying_a_whole_level_restarts_at_its_start(self) -> None:
        doc = self.document(self.items(3), numbering=self.NUMBERING)
        self.assertTrue(self.check(doc, "word_numbering_start_override", expected_start=5))


class FootnoteReferenceTests(ParagraphRuleCase):
    SEPARATORS = (
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    REFERENCE = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'

    def notes(self, inner: str) -> str:
        return f"<w:footnotes {NAMESPACES}>{self.SEPARATORS}{inner}</w:footnotes>"

    def test_a_shown_note_passes_once_its_text_is_emptied(self) -> None:
        mark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
        for inner, passed in (
            (f'<w:footnote w:id="1"><w:p>{mark}<w:r/></w:p></w:footnote>', True),
            (f'<w:footnote w:id="1"><w:p>{mark}<w:r><w:t xml:space="preserve">  </w:t></w:r></w:p></w:footnote>', True),
            (f'<w:footnote w:id="1"><w:p>{mark}<w:r><w:t>来源</w:t></w:r></w:p></w:footnote>', False),
            (
                f'<w:footnote w:id="1"><w:p>{mark}<w:r><w:rPr><w:vanish/></w:rPr><w:t>来源</w:t></w:r></w:p></w:footnote>',
                True,
            ),
            (f'<w:footnote w:id="2"><w:p>{mark}</w:p></w:footnote>', False),
        ):
            with self.subTest(note=inner):
                doc = self.document(p("测量说明", runs=self.REFERENCE), footnotes=self.notes(inner))
                self.assertEqual(self.check(doc, "word_no_footnotes"), passed)
        dangling = self.document(p("测量说明", runs=self.REFERENCE), footnotes=self.notes(""))
        self.assertFalse(self.check(dangling, "word_no_footnotes"))

    def test_a_note_nothing_refers_to_is_not_shown(self) -> None:
        note = '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>来源</w:t></w:r></w:p></w:footnote>'
        doc = self.document(p("测量说明"), footnotes=self.notes(note))
        self.assertTrue(self.check(doc, "word_no_footnotes"))


class MergeFieldNameTests(ParagraphRuleCase):
    def merge(self, instruction: str) -> OpenXmlPackage:
        return self.document(p("Prepared for: ", runs=field(instruction, "«Analyst Name»")))

    def test_a_quoted_name_is_taken_whole(self) -> None:
        for instruction in ('MERGEFIELD "Analyst Name" \\* MERGEFORMAT', 'MERGEFIELD "Analyst Name"'):
            with self.subTest(instruction=instruction):
                doc = self.merge(instruction)
                self.assertTrue(self.check(doc, "word_merge_field", text="Prepared for", field_name="Analyst Name"))
                self.assertFalse(self.check(doc, "word_merge_field", text="Prepared for", field_name="Analyst"))

    def test_an_unquoted_name_ends_at_the_space_and_inner_spaces_count(self) -> None:
        self.assertFalse(
            self.check(self.merge("MERGEFIELD Analyst Name"), "word_merge_field", field_name="Analyst Name")
        )
        self.assertFalse(
            self.check(self.merge("MERGEFIELD AnalystName"), "word_merge_field", field_name="Analyst Name")
        )


class StructuralBlankParagraphTests(ParagraphRuleCase):
    def test_the_paragraphs_a_table_requires_are_not_blank_lines(self) -> None:
        doc = self.document(
            p("Intro")
            + TABLE_OPEN + "<w:p/>" + TABLE_CLOSE
            + TABLE_OPEN + p("x") + TABLE_CLOSE
            + "<w:p/>"
            + TABLE_OPEN + p("y") + TABLE_CLOSE
            + "<w:p/><w:sectPr/>"
        )
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0))

    def test_a_blank_line_after_text_still_counts(self) -> None:
        doc = self.document(
            p("Intro") + "<w:p/>" + TABLE_OPEN + p("x") + "<w:p/>" + TABLE_CLOSE + "<w:p/><w:sectPr/>"
        )
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1))
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=2))

    def test_a_python_docx_table_with_an_empty_cell(self) -> None:
        document = docx.Document()
        document.add_paragraph("Results table")
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Name"
        table.cell(0, 1).text = "Score"
        table.cell(1, 0).text = "A"
        doc = self.library_document(document)
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0))


class FieldNameTests(ParagraphRuleCase):
    def test_a_field_name_is_matched_whole(self) -> None:
        for instruction in ("NUMPAGES", "PAGEREF _Toc1 \\h", "SECTIONPAGES"):
            with self.subTest(instruction=instruction):
                doc = self.document(p("Packet page ", runs=field(instruction, "9")))
                self.assertFalse(
                    self.check(doc, "word_field_code", text="Packet page", expected_field_code="PAGE")
                )
        doc = self.document(p("Packet page ", runs=field("PAGE \\* MERGEFORMAT", "9")))
        self.assertTrue(self.check(doc, "word_field_code", text="Packet page", expected_field_code="page"))

    def test_stated_arguments_and_switches_have_to_be_carried(self) -> None:
        doc = self.document(p("目录", runs=field('TOC \\h \\o "1-3" \\z', "")))
        self.assertTrue(self.check(doc, "word_field_code", text="目录", expected_field_code='TOC \\o "1-3"'))
        self.assertFalse(self.check(doc, "word_field_code", text="目录", expected_field_code='TOC \\o "1-2"'))
        self.assertFalse(self.check(doc, "word_field_code", text="目录", expected_field_code="TOC \\u"))


class EffectiveParagraphSpacingTests(ParagraphRuleCase):
    def test_spacing_set_on_the_paragraph_is_the_spacing_it_shows(self) -> None:
        doc = self.document(p("One source of truth", ppr='<w:spacing w:after="160"/>'))
        self.assertTrue(self.check(doc, "word_paragraph_style_spacing", text="One source", after_points=8))
        self.assertFalse(self.check(doc, "word_paragraph_style_spacing", text="One source", after_points=10))

    def test_a_python_docx_space_after(self) -> None:
        document = docx.Document()
        document.add_paragraph("One source of truth").paragraph_format.space_after = docx.shared.Pt(8)
        doc = self.library_document(document)
        self.assertTrue(self.check(doc, "word_paragraph_style_spacing", text="One source", after_points=8))


class AutomaticSpacingValueTests(ParagraphRuleCase):
    STYLES = STYLES.replace(
        '<w:style w:type="paragraph" w:styleId="Bibliography">',
        '<w:style w:type="paragraph" w:styleId="NormalWeb"><w:name w:val="Normal (Web)"/><w:pPr>'
        '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Bibliography">',
    )

    def test_an_autospaced_side_is_the_automatic_space(self) -> None:
        doc = self.document(p("网页正文", style="NormalWeb"), styles=self.STYLES)
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="网页正文", expected=14, unit="points"))
        self.assertFalse(self.check(doc, "word_paragraph_before_spacing", text="网页正文", expected=5, unit="points"))

    def test_a_value_over_an_inherited_autospacing_is_not_what_word_shows(self) -> None:
        doc = self.document(
            p("编辑邀请", style="NormalWeb", ppr='<w:spacing w:before="360"/>')
            + p("明确关闭", style="NormalWeb", ppr='<w:spacing w:before="360" w:beforeAutospacing="0"/>'),
            styles=self.STYLES,
        )
        self.assertFalse(self.check(doc, "word_paragraph_before_spacing", text="编辑邀请", expected=1.5, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="明确关闭", expected=1.5, unit="lines"))


class ColumnGapTests(ParagraphRuleCase):
    def test_unequal_columns_state_their_own_gaps(self) -> None:
        doc = self.document(
            p("x")
            + '<w:sectPr><w:cols w:num="2" w:space="425" w:equalWidth="0">'
            '<w:col w:w="4000" w:space="480"/><w:col w:w="4506"/></w:cols></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_columns_spacing", expected=24, unit="points", section_index=1))
        self.assertFalse(
            self.check(doc, "word_section_columns_spacing", expected=21.25, unit="points", section_index=1)
        )

    def test_a_single_column_has_no_gap(self) -> None:
        doc = self.document(p("x") + '<w:sectPr><w:cols w:space="480"/></w:sectPr>')
        self.assertFalse(self.check(doc, "word_section_columns_spacing", expected=24, unit="points", section_index=1))


class EmailLinkSchemeTests(ParagraphRuleCase):
    def linked(self, target: str) -> OpenXmlPackage:
        return self.document(
            p("Project contact: ", runs='<w:hyperlink r:id="rId9"><w:r><w:t>maya.chen@example.com</w:t></w:r></w:hyperlink>'),
            rels=f'<Relationship Id="rId9" Type="{HYPERLINK_RELATIONSHIP}" Target="{target}" TargetMode="External"/>',
        )

    def test_only_a_mailto_link_to_the_address_opens_a_message(self) -> None:
        for target in ("maya.chen@example.com", "https://maya.chen@example.com.tracker.net/", "mailto:maya.chen@example.com.cn"):
            with self.subTest(target=target):
                self.assertFalse(
                    self.check(self.linked(target), "word_email_link", text="Project contact", expected_uri="maya.chen@example.com")
                )
        for target in ("mailto:Maya.Chen@example.com", "mailto:maya.chen@example.com?subject=Hello"):
            with self.subTest(target=target):
                self.assertTrue(
                    self.check(self.linked(target), "word_email_link", text="Project contact", expected_uri="maya.chen@example.com")
                )


class SelfReferenceTests(ParagraphRuleCase):
    def test_a_bookmark_on_the_referencing_paragraph_points_nowhere_else(self) -> None:
        sentence = "See the Commissioning checklist for final sign-off."
        referring = (
            f'<w:p><w:bookmarkStart w:id="0" w:name="_Ref9"/><w:r><w:t xml:space="preserve">{sentence} </w:t></w:r>'
            '<w:bookmarkEnd w:id="0"/>' + field("REF _Ref9 \\h", "(see)") + "</w:p>"
        )
        doc = self.document(p("Commissioning checklist", style="Heading1") + referring)
        self.assertFalse(
            self.check(doc, "word_cross_reference", text=sentence, expected_target_text="Commissioning checklist")
        )
        heading = (
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Ref9"/>'
            '<w:r><w:t>Commissioning checklist</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
        )
        doc = self.document(heading + p(f"{sentence} ", runs=field("REF _Ref9 \\h", "(see)")))
        self.assertTrue(
            self.check(doc, "word_cross_reference", text=sentence, expected_target_text="Commissioning checklist")
        )


class ExactLevelTextTests(ParagraphRuleCase):
    NUMBERING = (
        f'<w:numbering {NAMESPACES}><w:abstractNum w:abstractNumId="0">'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
        '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>'
        '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    )

    def test_a_second_level_text_is_not_the_first_levels(self) -> None:
        doc = self.document(
            p("追溯申请", ppr='<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'),
            numbering=self.NUMBERING,
        )
        self.assertFalse(self.check(doc, "word_paragraph_numbering", text="追溯申请", level_text=["%1."]))
        self.assertTrue(self.check(doc, "word_paragraph_numbering", text="追溯申请", level_text=["%1.", "%1.%2."]))


class DateTimePictureTests(ParagraphRuleCase):
    def dated(self, instruction: str) -> OpenXmlPackage:
        return self.document(p("Notebook updated: ", runs=field(instruction, "Monday, September 07, 2026")))

    def check_format(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_date_time_field_format", text="Notebook updated", expected_format=expected)

    def test_libreoffice_quoted_and_escaped_literals_are_the_same_picture(self) -> None:
        for instruction in ('DATE \\@ "dddd, MMMM dd, yyyy"', "DATE \\@\"dddd', 'MMMM\\ dd', 'yyyy\""):
            with self.subTest(instruction=instruction):
                self.assertTrue(self.check_format(self.dated(instruction), "dddd, MMMM dd, yyyy"))
        self.assertTrue(self.check_format(self.dated('DATE \\@"d\\ MMMM\\ yyyy"'), "d MMMM yyyy"))

    def test_a_quoted_letter_is_text_not_a_code(self) -> None:
        self.assertFalse(self.check_format(self.dated("DATE \\@ \"'d' MMMM yyyy\""), "d MMMM yyyy"))
        self.assertFalse(self.check_format(self.dated('DATE \\@ "\\d MMMM yyyy"'), "d MMMM yyyy"))
        self.assertFalse(self.check_format(self.dated('DATE \\@ "dddd, MMM dd, yyyy"'), "dddd, MMMM dd, yyyy"))

    def test_codes_keep_their_case_and_am_pm_is_one_code(self) -> None:
        self.assertFalse(self.check_format(self.dated('TIME \\@ "h:MM"'), "h:mm"))
        self.assertTrue(self.check_format(self.dated('TIME \\@ "h:mm AM/PM"'), "h:mm AM/PM"))
        self.assertFalse(self.check_format(self.dated('TIME \\@ "h:mm AM/PM"'), "h:mm am/pm"))
        self.assertFalse(self.check_format(self.dated('TIME \\@ "HH:mm"'), "hh:mm"))

    def test_year_and_day_codes_read_in_either_case(self) -> None:
        self.assertTrue(self.check_format(self.dated('DATE \\@ "YYYY-MM-DD"'), "yyyy-MM-dd"))
        self.assertTrue(self.check_format(self.dated('DATE \\@ "dddd, MMMM Dd, yYyy"'), "dddd, MMMM dd, yyyy"))
        self.assertFalse(self.check_format(self.dated('DATE \\@ "YYYY-MM-D"'), "yyyy-MM-dd"))


class BoundaryPageBreakTests(ParagraphRuleCase):
    BREAK = '<w:r><w:br w:type="page"/></w:r>'

    def test_a_break_closing_the_previous_paragraph_starts_the_heading_on_a_new_page(self) -> None:
        stated = self.document(p("intro") + p("Selected Highlights", ppr="<w:pageBreakBefore/>"))
        libreoffice = self.document(p("intro", runs=self.BREAK) + p("Selected Highlights"))
        opening = self.document(p("intro") + f"<w:p>{self.BREAK}<w:r><w:t>Selected Highlights</w:t></w:r></w:p>")
        for doc in (stated, libreoffice, opening):
            self.assertTrue(self.check(doc, "word_paragraph_page_break_before", text="Selected Highlights"))
            self.assertFalse(
                self.check(doc, "word_paragraph_page_break_before", text="Selected Highlights", expected_present=False)
            )

    def test_a_break_with_text_after_it_does_not_start_the_next_paragraph(self) -> None:
        mid = self.document(p("intro", runs=self.BREAK + "<w:r><w:t>more</w:t></w:r>") + p("Selected Highlights"))
        table = self.document(
            p("intro", runs=self.BREAK) + TABLE_OPEN + p("cell") + TABLE_CLOSE + p("Selected Highlights")
        )
        late = self.document(p("intro") + p("Selected Highlights", runs=self.BREAK))
        for doc in (mid, table, late):
            self.assertFalse(self.check(doc, "word_paragraph_page_break_before", text="Selected Highlights"))
            self.assertTrue(
                self.check(doc, "word_paragraph_page_break_before", text="Selected Highlights", expected_present=False)
            )

    def test_a_break_at_the_boundary_is_carried_by_both_paragraphs(self) -> None:
        word = self.document(p("North Coast") + f"<w:p>{self.BREAK}<w:r><w:t>Forecast at a Glance</w:t></w:r></w:p>")
        libreoffice = self.document(p("North Coast", runs=self.BREAK) + p("Forecast at a Glance"))
        for doc in (word, libreoffice):
            self.assertTrue(
                self.check(doc, "word_paragraph_break_count", text="Forecast at a Glance", break_kind="page", expected_count=1)
            )
        inside = self.document(p("North Coast", runs=self.BREAK + "<w:r><w:t>tail</w:t></w:r>") + p("Forecast at a Glance"))
        self.assertTrue(
            self.check(inside, "word_paragraph_break_count", text="Forecast at a Glance", break_kind="page", expected_count=0)
        )
        column = self.document(p("North Coast", runs='<w:r><w:br w:type="column"/></w:r>') + p("Forecast at a Glance"))
        self.assertTrue(
            self.check(column, "word_paragraph_break_count", text="Forecast at a Glance", break_kind="column", expected_count=1)
        )
        self.assertTrue(
            self.check(column, "word_paragraph_break_count", text="Forecast at a Glance", break_kind="page", expected_count=0)
        )

    def test_the_next_paragraphs_page_break_before_is_a_break_after_this_one(self) -> None:
        # LibreOffice saves the next paragraph's "page break before" as a break closing this one,
        # so both encodings, and a break opening the next paragraph, are a break after it.
        styles = STYLES.replace(
            "</w:styles>",
            '<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/>'
            "<w:pPr><w:pageBreakBefore/></w:pPr></w:style></w:styles>",
        )
        stated = self.document(p("North Coast") + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>"))
        styled = self.document(p("North Coast") + p("Forecast at a Glance", style="Chapter"), styles=styles)
        libreoffice = self.document(p("North Coast", runs=self.BREAK) + p("Forecast at a Glance"))
        opening = self.document(p("North Coast") + f"<w:p>{self.BREAK}<w:r><w:t>Forecast at a Glance</w:t></w:r></w:p>")
        for doc in (stated, styled, libreoffice, opening):
            self.assertTrue(
                self.check(doc, "word_paragraph_break_count", text="North Coast", break_kind="page", expected_count=1)
            )
        switched_off = self.document(
            p("North Coast") + p("Forecast at a Glance", style="Chapter", ppr='<w:pageBreakBefore w:val="0"/>'),
            styles=styles,
        )
        table_between = self.document(
            p("North Coast") + TABLE_OPEN + p("cell") + TABLE_CLOSE + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>")
        )
        for doc in (switched_off, table_between):
            self.assertTrue(
                self.check(doc, "word_paragraph_break_count", text="North Coast", break_kind="page", expected_count=0)
            )

    def count_against(self, doc: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> bool:
        from officerl_rules.engine import ScoreContext

        spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == "word_paragraph_break_count")
        rule = RuleDefinition("word_paragraph_break_count", params, id="t", error_message="t")
        return spec.evaluate(doc, rule, ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes()))

    def test_a_break_the_seed_already_had_beside_the_paragraph_is_not_added(self) -> None:
        params = dict(text="Forecast at a Glance", break_kind="page")
        seed = self.document(p("North Coast") + p(runs=self.BREAK) + p("Forecast at a Glance"))
        moved = self.document(p("North Coast") + f"<w:p>{self.BREAK}<w:r><w:t>Forecast at a Glance</w:t></w:r></w:p>")
        for doc in (seed, moved):
            self.assertFalse(self.count_against(doc, seed, **params, expected_count=1))
            self.assertFalse(self.count_against(doc, seed, **params, expected_count=0))
        added = self.document(p("North Coast") + p(runs=self.BREAK + self.BREAK) + p("Forecast at a Glance"))
        self.assertTrue(self.count_against(added, seed, **params, expected_count=1))
        removed = self.document(p("North Coast") + p("Forecast at a Glance"))
        self.assertTrue(self.count_against(removed, seed, **params, expected_count=0))
        self.assertFalse(self.count_against(removed, seed, **params, expected_count=1))

    def test_a_resave_moving_the_next_paragraphs_page_break_before_adds_none(self) -> None:
        params = dict(text="North Coast", break_kind="page", expected_count=1)
        seed = self.document(p("North Coast") + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>"))
        resaved = self.document(p("North Coast", runs=self.BREAK) + p("Forecast at a Glance"))
        self.assertFalse(self.count_against(resaved, seed, **params))
        added = self.document(
            p("North Coast") + p(ppr="<w:pageBreakBefore/>") + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>")
        )
        self.assertTrue(self.count_against(added, seed, **params))

    def test_a_break_added_beside_an_existing_page_break_before_adds_none(self) -> None:
        # The seed already starts "Forecast" on a new page with pageBreakBefore,
        # so "North Coast" is followed by one page break. Adding an explicit page
        # break at the end of "North Coast", right beside that pageBreakBefore,
        # starts no further page -- LibreOffice renders two pages either way and
        # merges the two into one break on save -- so it is not a break added.
        params = dict(text="North Coast", break_kind="page", expected_count=1)
        seed = self.document(p("North Coast") + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>"))
        beside = self.document(
            p("North Coast", runs=self.BREAK) + p("Forecast at a Glance", ppr="<w:pageBreakBefore/>")
        )
        self.assertFalse(self.count_against(beside, seed, **params))

    def test_a_break_new_beside_the_paragraph_is_added_however_it_is_stored(self) -> None:
        params = dict(text="Forecast at a Glance", break_kind="page", expected_count=1)
        seed = self.document(p("North Coast") + p("Forecast at a Glance"))
        self.assertFalse(self.count_against(seed, seed, **params))
        for doc in (
            self.document(p("North Coast", runs=self.BREAK) + p("Forecast at a Glance")),
            self.document(p("North Coast") + p("Forecast at a Glance", runs=self.BREAK)),
            self.document(p("North Coast") + f"<w:p>{self.BREAK}<w:r><w:t>Forecast at a Glance</w:t></w:r></w:p>"),
        ):
            self.assertTrue(self.count_against(doc, seed, **params))

    def test_deleting_the_paragraph_does_not_remove_its_break(self) -> None:
        params = dict(text="Forecast at a Glance", break_kind="page")
        seed = self.document(p("North Coast") + p(runs=self.BREAK) + p("Forecast at a Glance"))
        deleted = self.document(p("North Coast") + p(runs=self.BREAK))
        for comparison, count in (("equals", 0), ("less_or_equal", 0), ("not_equals", 1)):
            with self.subTest(comparison):
                self.assertFalse(
                    self.count_against(deleted, seed, **params, expected_count=count, count_comparison=comparison)
                )
        self.assertFalse(self.check(deleted, "word_paragraph_break_count", **params, expected_count=0))
        # Fewer of the paragraphs than the seed had: one of them was deleted.
        twice = self.document(p("Forecast at a Glance") + p(runs=self.BREAK) + p("Forecast at a Glance"))
        once = self.document(p(runs=self.BREAK) + p("Forecast at a Glance"))
        self.assertFalse(self.count_against(once, twice, **params, expected_count=0))
        kept = self.document(p("Forecast at a Glance") + p("Forecast at a Glance"))
        self.assertTrue(self.count_against(kept, twice, **params, expected_count=0))

    def test_a_section_break_the_seed_already_had_is_not_added(self) -> None:
        params = dict(text="North Coast", break_kind="section", expected_count=1)
        seed = self.document(p("North Coast", ppr="<w:sectPr/>") + p("Forecast at a Glance"))
        self.assertFalse(self.count_against(seed, seed, **params))
        self.assertTrue(self.count_against(seed, self.document(p("North Coast") + p("Forecast at a Glance")), **params))


class NotePositionReferenceTests(ParagraphRuleCase):
    def notes(self, kind: str, first_id: int) -> str:
        separators = (
            f'<w:{kind} w:type="separator" w:id="{first_id - 2}"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>'
            f'<w:{kind} w:type="continuationSeparator" w:id="{first_id - 1}"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>'
        )
        return (
            f"<w:{kind}s {NAMESPACES}>{separators}"
            f'<w:{kind} w:id="{first_id}"><w:p><w:r><w:t>first note</w:t></w:r></w:p></w:{kind}>'
            f'<w:{kind} w:id="{first_id + 1}"><w:p><w:r><w:t>second note</w:t></w:r></w:p></w:{kind}>'
            f"</w:{kind}s>"
        )

    def body(self, kind: str, first_id: int) -> str:
        mark = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Reference w:id="{id}"/></w:r>'
        return p("Alpha claim", runs=mark.format(kind=kind, id=first_id)) + p(
            "Beta claim", runs=mark.format(kind=kind, id=first_id + 1)
        )

    def test_a_note_is_named_by_its_position_whatever_its_id(self) -> None:
        for first_id in (1, 2):
            with self.subTest(first_id=first_id):
                footnotes = self.document(self.body("footnote", first_id), footnotes=self.notes("footnote", first_id))
                self.assertTrue(
                    self.check(footnotes, "word_paragraph_footnote_reference", text="Alpha", footnote_id=1, expected_content="first")
                )
                self.assertTrue(self.check(footnotes, "word_paragraph_footnote_reference", text="Beta", footnote_id=2))
                self.assertFalse(self.check(footnotes, "word_paragraph_footnote_reference", text="Alpha", footnote_id=2))
                endnotes = self.document(self.body("endnote", first_id), endnotes=self.notes("endnote", first_id))
                self.assertTrue(
                    self.check(endnotes, "word_paragraph_endnote_reference", text="Beta", endnote_id=2, expected_content="second")
                )


class BlockFieldBelowParagraphTests(ParagraphRuleCase):
    TOC = (
        '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
        "<w:sdtContent><w:p>"
        + field('TOC \\o "1-1" \\h \\z \\u', "1. The Campus")
        + "</w:p></w:sdtContent></w:sdt>"
    )

    def test_a_table_of_contents_right_below_the_heading_is_the_headings(self) -> None:
        inline = self.document(p("Contents", runs=field('TOC \\o "1-1" \\h', "1. The Campus")) + p("Body"))
        libreoffice = self.document(p("Contents", runs="<w:r><w:br/></w:r>") + self.TOC + p("Body"))
        word = self.document(p("Contents") + p("", runs=field('TOC \\o "1-1" \\h', "1. The Campus")))
        for doc in (inline, libreoffice, word):
            self.assertTrue(self.check(doc, "word_field_code", text="Contents", expected_field_code="TOC"))

    def test_a_field_further_down_or_of_another_kind_is_not(self) -> None:
        further = self.document(p("Contents") + p("Intro") + self.TOC)
        self.assertFalse(self.check(further, "word_field_code", text="Contents", expected_field_code="TOC"))
        page = self.document(p("Footer label") + p("", runs=field("PAGE", "3")))
        self.assertFalse(self.check(page, "word_field_code", text="Footer label", expected_field_code="PAGE"))


class HiddenInstructionPatternTests(ParagraphRuleCase):
    def test_a_pattern_only_a_field_instruction_carries_is_not_in_the_paragraph(self) -> None:
        link = (
            '<w:fldSimple w:instr="HYPERLINK \\l &quot;Mr.Mark.Minor&quot;">'
            "<w:r><w:t>Mr. Mark Minor</w:t></w:r></w:fldSimple>"
        )
        doc = self.document(p("Collaboration summary with ", runs=link))
        self.assertFalse(self.check(doc, "word_paragraph_matches_pattern", text="Collaboration summary", patterns=["Mr\\.Mark\\.Minor"]))
        self.assertTrue(self.check(doc, "word_paragraph_matches_pattern", text="Collaboration summary", patterns=["Mr\\.MarkMinor"]))

    def test_autocorrected_typography_matches_the_plain_characters(self) -> None:
        doc = self.document(p("This was one person’s test… it worked – mostly."))
        for pattern in ("person's", "test\\.\\.\\.", "worked-mostly", "person’s"):
            with self.subTest(pattern=pattern):
                self.assertTrue(self.check(doc, "word_paragraph_matches_pattern", text="This was", patterns=[pattern]))
        self.assertFalse(self.check(doc, "word_paragraph_matches_pattern", text="This was", patterns=["person…s"]))
        composed = self.document(p("Menu: cafe\u0301 au lait"))
        self.assertTrue(self.check(composed, "word_paragraph_matches_pattern", text="Menu", patterns=["café"]))


class RefreshedReferenceSelectionTests(ParagraphRuleCase):
    BOOKMARKED = p(
        "Comparative chronology: Russia and France",
        style="Heading1",
        runs='<w:bookmarkStart w:id="3" w:name="Chronology"/><w:bookmarkEnd w:id="3"/>',
    )

    def sentence(self, result: str) -> OpenXmlPackage:
        return self.document(
            self.BOOKMARKED
            + p("See the ", runs=field("REF Chronology \\h", result) + "<w:r><w:t> for the turning points.</w:t></w:r>")
        )

    def test_a_selector_quoting_the_old_result_still_names_the_paragraph(self) -> None:
        selector = "See the comparative chronology for the turning points."
        for result in ("comparative chronology", "Comparative chronology: Russia and France"):
            with self.subTest(result=result):
                self.assertTrue(
                    self.check(self.sentence(result), "word_cross_reference", text=selector, expected_target_text="Russia and France")
                )

    def test_the_text_around_the_field_still_has_to_match(self) -> None:
        doc = self.sentence("Comparative chronology: Russia and France")
        self.assertFalse(
            self.check(doc, "word_cross_reference", text="Read the comparative chronology for the turning points.")
        )
        self.assertFalse(
            self.check(doc, "word_cross_reference", text="See the chronology for the key points.")
        )


class ResolvedDefaultsTests(ParagraphRuleCase):
    """Properties each resolved on their own, and the values nothing states."""

    def test_a_direct_border_side_keeps_the_other_sides_its_style_draws(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
            '<w:style w:type="paragraph" w:styleId="Boxed"><w:name w:val="Boxed"/><w:pPr><w:pBdr>'
            '<w:top w:val="single" w:sz="8" w:space="1" w:color="FF0000"/>'
            '<w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
        )
        doc = self.document(
            p("box", style="Boxed", ppr='<w:pBdr><w:bottom w:val="double" w:sz="12" w:space="1" w:color="auto"/></w:pBdr>')
            + p("cleared", style="Boxed", ppr='<w:pBdr><w:top w:val="nil"/><w:bottom w:val="none" w:sz="8" w:color="FF0000"/></w:pBdr>')
            + p("", style="Boxed", ppr='<w:pBdr><w:top w:val="nil"/><w:bottom w:val="nil"/></w:pBdr>'),
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_paragraph_border_style", text="box", side="top", expected_style="single"))
        self.assertTrue(self.check(doc, "word_paragraph_border_color", text="box", side="top", expected_color="FF0000"))
        self.assertTrue(self.check(doc, "word_paragraph_border_style", text="box", side="bottom", expected_style="double"))
        # An automatic border colour is black.
        self.assertTrue(self.check(doc, "word_paragraph_border_color", text="box", side="bottom", expected_color="000000"))
        self.assertTrue(self.check(doc, "word_paragraph_border_style", text="cleared", side="top", expected_style="none"))
        self.assertTrue(self.check(doc, "word_paragraph_border_style", text="cleared", side="bottom", expected_style="none"))
        self.assertFalse(self.check(doc, "word_paragraph_border_width", text="cleared", side="bottom", expected_points=1))
        self.assertFalse(self.check(doc, "word_paragraph_border_color", text="cleared", side="bottom", expected_color="FF0000"))
        # The empty paragraph whose style's borders are both cleared draws no rule.
        self.assertTrue(self.check(doc, "word_horizontal_line_count", expected_count=0))

    def test_a_list_from_the_style_keeps_the_styles_indent(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
            '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:pPr>'
            '<w:numPr><w:numId w:val="3"/></w:numPr><w:ind w:left="317" w:hanging="173"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
        )
        numbering = NUMBERING.replace(
            '<w:num w:numId="1">',
            '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
            '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
            '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num><w:num w:numId="1">',
        )
        doc = self.document(
            p("from style", style="ListBullet")
            + p("direct list", style="ListBullet", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'),
            styles=styles,
            numbering=numbering,
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="from style", side="left", unit="points", expected=15.85))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="direct list", side="left", unit="points", expected=18))

    def test_a_left_indent_in_characters_wins_over_twips(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
            '<w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:pPr>'
            '<w:ind w:leftChars="200" w:left="420"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Bibliography">',
        )
        doc = self.document(
            p("same element", ppr='<w:ind w:rightChars="100" w:right="840"/>')
            + p("inherited", style="Indented", ppr='<w:ind w:left="0"/>')
            + p("zero chars", ppr='<w:ind w:leftChars="0" w:left="567"/>'),
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="same element", side="right", unit="chars", expected=1))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="inherited", side="left", unit="chars", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="zero chars", side="left", unit="centimeters", expected=1))

    def test_zero_lines_beside_twips_spacing_is_the_twips_value(self) -> None:
        doc = self.document(p("spaced", ppr='<w:spacing w:before="240" w:beforeLines="0" w:after="120" w:afterLines="0"/>'))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="spaced", expected=12, unit="points"))
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text="spaced", expected=1, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_after_spacing", text="spaced", expected=6, unit="points"))

    def test_a_line_of_spacing_is_the_grid_pitch_in_word_and_twelve_points_in_libreoffice(self) -> None:
        grid = '<w:sectPr><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>'
        # Word's 0.5 行 in a 312-twip grid, as LibreOffice saves it; and LibreOffice's own 0.5 行.
        doc = self.document(
            p("word", ppr='<w:spacing w:before="156" w:after="156"/>')
            + p("libreoffice", ppr='<w:spacing w:before="120"/>')
            + p("neither", ppr='<w:spacing w:before="200"/>')
            + grid
        )
        for text in ("word", "libreoffice"):
            self.assertTrue(self.check(doc, "word_paragraph_before_spacing", text=text, expected=0.5, unit="lines"))
            self.assertFalse(
                self.check(doc, "word_paragraph_before_spacing", text=text, expected=0.5, unit="lines", comparison="not_equals")
            )
            self.assertTrue(self.check(doc, "word_paragraph_style_spacing", text=text, before_lines=0.5))
        self.assertFalse(self.check(doc, "word_paragraph_before_spacing", text="neither", expected=0.5, unit="lines"))
        self.assertTrue(self.check(doc, "word_paragraph_after_spacing", text="word", expected=0.5, unit="lines"))
        no_grid = self.document(p("word", ppr='<w:spacing w:before="156"/>') + '<w:sectPr><w:docGrid w:linePitch="312"/></w:sectPr>')
        self.assertFalse(self.check(no_grid, "word_paragraph_before_spacing", text="word", expected=0.5, unit="lines"))

    def test_a_section_starts_on_a_new_page_by_its_own_break_type(self) -> None:
        """A section's ``w:type`` says how that section starts, not how the next one does.

        The paragraph ending section one carries section one's properties; the
        ones that decide where "chapter two" goes are section two's, carried by
        the paragraph that ends section two.
        """
        doc = self.document(
            p("chapter one")
            + p("end of one", ppr='<w:sectPr><w:type w:val="continuous"/></w:sectPr>')
            + p("chapter two")
            + p("end of two", ppr="<w:sectPr/>")
            + p("same page")
            + '<w:sectPr><w:type w:val="continuous"/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_paragraph_page_break_before", text="chapter two"))
        self.assertTrue(
            self.check(doc, "word_paragraph_page_break_before", text="same page", expected_present=False)
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_page_break_before", text="chapter one", expected_present=False)
        )

    def test_a_continuous_section_break_keeps_the_next_section_on_the_page(self) -> None:
        """How LibreOffice and Word save a continuous break: the earlier section keeps its type."""
        doc = self.document(
            p("alpha", ppr='<w:sectPr><w:type w:val="nextPage"/></w:sectPr>')
            + p("beta")
            + '<w:sectPr><w:type w:val="continuous"/><w:cols w:num="2"/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_paragraph_page_break_before", text="beta", expected_present=False))
        pages = [[paragraph_text(item) for item in page] for page in word_paragraph_pages(doc)]
        self.assertEqual(pages, [["alpha", "beta"]])


class UniversalMeasureTests(ParagraphRuleCase):
    """ISO/IEC 29500 lets a twips measure be written as a universal measure, which Word and LibreOffice read."""

    def test_spacing_and_indent_read_points_and_centimetres(self) -> None:
        doc = self.document(
            p(
                "Alpha paragraph",
                '<w:spacing w:before="12pt" w:after="6pt" w:line="18pt" w:lineRule="exact"/>'
                '<w:ind w:left="1cm" w:firstLine="21pt"/>',
            )
        )
        common = {"text": "Alpha paragraph"}
        self.assertTrue(self.check(doc, "word_paragraph_before_spacing", **common, unit="points", expected=12))
        self.assertTrue(self.check(doc, "word_paragraph_after_spacing", **common, unit="points", expected=6))
        self.assertTrue(
            self.check(doc, "word_paragraph_line_spacing", **common, unit="points", expected=18, line_rule="exact")
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_indent", **common, side="first_line", unit="points", expected=21)
        )
        self.assertTrue(self.check(doc, "word_paragraph_indent", **common, side="left", unit="centimeters", expected=1))
        self.assertFalse(self.check(doc, "word_paragraph_indent", **common, side="left", unit="centimeters", expected=0))


class ColumnSpacingDefaultTests(ParagraphRuleCase):
    def spacing(self, columns: str, expected: float) -> bool:
        doc = self.document(p("Text") + f"<w:sectPr>{columns}</w:sectPr>")
        return self.check(doc, "word_section_columns_spacing", expected=expected, unit="points")

    def test_an_unstated_space_is_half_an_inch(self) -> None:
        self.assertTrue(self.spacing('<w:cols w:num="2"/>', 36))
        self.assertFalse(self.spacing('<w:cols w:num="2"/>', 0))

    def test_a_universal_measure_is_read(self) -> None:
        self.assertTrue(self.spacing('<w:cols w:num="2" w:space="1cm"/>', 28.35))

    def test_unstated_equal_width_beside_columns_reads_each_column(self) -> None:
        columns = '<w:cols w:num="2" w:space="720"><w:col w:w="3000" w:space="240"/><w:col w:w="5000"/></w:cols>'
        self.assertTrue(self.spacing(columns, 12))
        self.assertFalse(self.spacing(columns, 36))


class StartOverrideSeedListTests(ParagraphRuleCase):
    def restarted(self, doc: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> bool:
        from officerl_rules.engine import ScoreContext

        spec = next(spec for spec in paragraph.RULE_SPECS if spec.name == "word_numbering_start_override")
        rule = RuleDefinition("word_numbering_start_override", params, id="t", error_message="t")
        return spec.evaluate(doc, rule, ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes()))

    def doc(self, body: str) -> OpenXmlPackage:
        return self.document(body, styles=LIST_STYLES, numbering=LIST_NUMBERING)

    def test_a_paragraph_that_only_now_becomes_a_list_item_restarts_nothing(self) -> None:
        seed = self.doc(item("Alpha", "1") + item("Beta", "1") + p("Note") + item("Gamma", "1") + item("Delta", "1"))
        new_list = self.doc(item("Alpha", "1") + item("Beta", "1") + item("Note", "4") + item("Gamma", "1") + item("Delta", "1"))
        self.assertFalse(self.restarted(new_list, seed, expected_start=1))
        restart = self.doc(item("Alpha", "1") + item("Beta", "1") + p("Note") + item("Gamma", "2") + item("Delta", "2"))
        self.assertTrue(self.restarted(restart, seed, expected_start=1))

    def test_text_names_the_item_that_restarts(self) -> None:
        seed = self.doc(item("Alpha", "1") + item("Beta", "1") + p("Note") + item("Gamma", "1") + item("Delta", "1"))
        restart = self.doc(item("Alpha", "1") + item("Beta", "1") + p("Note") + item("Gamma", "2") + item("Delta", "2"))
        self.assertTrue(self.restarted(restart, seed, expected_start=1, text="Gamma"))
        self.assertFalse(self.restarted(restart, seed, expected_start=1, text="Delta"))
        wrong = self.doc(item("Alpha", "1") + item("Beta", "1") + p("Note") + item("Gamma", "1") + item("Delta", "2"))
        self.assertFalse(self.restarted(wrong, seed, expected_start=1, text="Gamma"))


class NoteDisplayTextTests(ParagraphRuleCase):
    def test_deleted_note_text_is_not_note_text(self) -> None:
        footnotes = (
            f'<w:footnotes {NAMESPACES}><w:footnote w:id="1"><w:p>'
            '<w:del w:id="5" w:author="a"><w:r><w:delText>Removed remark</w:delText></w:r></w:del>'
            "<w:r><w:t>Kept remark</w:t></w:r></w:p></w:footnote></w:footnotes>"
        )
        doc = self.document(
            p("Body", runs='<w:r><w:footnoteReference w:id="1"/></w:r>'),
            footnotes=footnotes,
        )
        self.assertTrue(self.check(doc, "word_note_text_contains", note_kind="footnote", expected_text="Kept remark"))
        self.assertFalse(self.check(doc, "word_note_text_contains", note_kind="footnote", expected_text="Removed remark"))


DELETED = '<w:del w:id="9" w:author="a" w:date="2024-01-01T00:00:00Z">{}</w:del>'


class TrackedDeletionTests(ParagraphRuleCase):
    """A break, picture or rule whose deletion is tracked is no longer in the paragraph."""

    def test_a_deleted_page_break_breaks_nothing(self) -> None:
        doc = self.document(
            p("Chapter end", runs=DELETED.format('<w:r><w:br w:type="page"/></w:r>')) + p("Next chapter")
        )
        params = dict(text="Chapter end", break_kind="page")
        self.assertTrue(self.check(doc, "word_paragraph_break_count", **params, expected_count=0))
        self.assertFalse(self.check(doc, "word_paragraph_break_count", **params, expected_count=1))

    def test_a_deleted_picture_is_not_anchored(self) -> None:
        picture = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="100000" cy="100000"/><wp:docPr id="1" name="Picture 1"/>'
            "<a:graphic><a:graphicData/></a:graphic></wp:inline></w:drawing></w:r>"
        )
        doc = self.document(p("Figure here", runs=DELETED.format(picture)) + p("Shown", runs=picture))
        self.assertTrue(self.check(doc, "word_paragraph_contains_drawing", text="Figure here", expected_present=False))
        self.assertFalse(self.check(doc, "word_paragraph_contains_drawing", text="Figure here"))
        self.assertTrue(self.check(doc, "word_paragraph_contains_drawing", text="Shown"))

    def test_a_paragraph_left_with_only_deleted_content_is_blank(self) -> None:
        doc = self.document(p("Body") + p(runs=DELETED.format('<w:r><w:br w:type="page"/></w:r>')) + p("Tail"))
        self.assertFalse(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=0))
        self.assertTrue(self.check(doc, "word_blank_paragraph_limit", max_blank_paragraphs=1))


class HangingOverStyleCharactersTests(ParagraphRuleCase):
    def test_a_style_first_line_in_characters_leaves_no_hanging_indent(self) -> None:
        styles = STYLES.replace(
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr/></w:style>',
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
            '<w:pPr><w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr></w:style>',
        )
        doc = self.document(p("Hanging para", ppr='<w:ind w:hanging="420"/>'), styles=styles)
        params = dict(text="Hanging para", unit="chars")
        self.assertTrue(self.check(doc, "word_paragraph_indent", **params, side="first_line", expected=2))
        self.assertFalse(self.check(doc, "word_paragraph_indent", **params, side="hanging", expected=2))
        self.assertTrue(self.check(doc, "word_paragraph_indent", **params, side="hanging", expected=0))


class ZeroCharactersIndentTests(ParagraphRuleCase):
    def test_a_zero_characters_indent_keeps_the_styles_twips(self) -> None:
        # Body indents its first line 420 twips, two characters of the 10.5 pt default.
        doc = self.document(p("Zero chars", style="Body", ppr='<w:ind w:firstLineChars="0"/>') + p("No indent"))
        params = dict(text="Zero chars", side="first_line")
        self.assertTrue(self.check(doc, "word_paragraph_indent", **params, unit="chars", expected=2))
        self.assertFalse(self.check(doc, "word_paragraph_indent", **params, unit="chars", expected=0))
        self.assertTrue(self.check(doc, "word_paragraph_indent", **params, unit="points", expected=21))
        self.assertTrue(self.check(doc, "word_paragraph_indent", text="No indent", side="first_line", unit="chars", expected=0))

    def test_a_zero_left_characters_indent_keeps_the_styles_twips(self) -> None:
        styles = STYLES.replace('<w:ind w:firstLine="420"/>', '<w:ind w:left="567"/>')
        doc = self.document(p("Zero left", style="Body", ppr='<w:ind w:leftChars="0"/>'), styles=styles)
        params = dict(text="Zero left", side="left")
        self.assertTrue(self.check(doc, "word_paragraph_indent", **params, unit="centimeters", expected=1))
        self.assertFalse(self.check(doc, "word_paragraph_indent", **params, unit="centimeters", expected=0))


class ParagraphBorderThemeColourTests(ParagraphRuleCase):
    def bordered(self, color: str) -> OpenXmlPackage:
        border = f'<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="{color}" w:themeColor="accent1"/></w:pBdr>'
        return self.document(
            p("Bordered", ppr=border),
            rels=f'<Relationship Id="rIdTheme" Type="{THEME_RELATIONSHIP}" Target="theme/theme1.xml"/>',
            parts={"word/theme/theme1.xml": THEME},
        )

    def test_a_border_colour_holds_only_where_both_applications_paint_it(self) -> None:
        # Word paints the theme colour (4472C4), LibreOffice the plain w:color.
        stale = self.bordered("FF0000")
        for color in ("4472C4", "FF0000"):
            self.assertFalse(self.check(stale, "word_paragraph_border_color", text="Bordered", side="bottom", expected_color=color))
        cached = self.bordered("4472C4")
        self.assertTrue(self.check(cached, "word_paragraph_border_color", text="Bordered", side="bottom", expected_color="4472C4"))


class RightToLeftAlignmentTests(ParagraphRuleCase):
    def test_left_and_right_swap_in_a_right_to_left_paragraph(self) -> None:
        shown = {"start": "right", "left": "right", "": "right", "end": "left", "right": "left", "center": "center"}
        body = "".join(
            p(f"Bidi {value or 'unset'}", ppr="<w:bidi/>" + (f'<w:jc w:val="{value}"/>' if value else ""))
            for value in shown
        )
        doc = self.document(body + p("Plain unset"))
        for value, alignment in shown.items():
            with self.subTest(jc=value):
                text = f"Bidi {value or 'unset'}"
                self.assertTrue(self.check(doc, "word_paragraph_alignment", text=text, expected_alignment=alignment))
                if alignment != "center":
                    other = "left" if alignment == "right" else "right"
                    self.assertFalse(self.check(doc, "word_paragraph_alignment", text=text, expected_alignment=other))
        self.assertTrue(self.check(doc, "word_paragraph_alignment", text="Plain unset", expected_alignment="left"))


class SeedContext:
    """The scorer's context as a selector comparing with the seed reads it: the seed alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


def text_box(*paragraphs: str) -> str:
    return (
        '<w:r><w:pict><v:shape type="#_x0000_t202"><v:textbox><w:txbxContent>'
        + "".join(paragraphs)
        + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
    )


class BodyDecoyTests(ParagraphRuleCase):
    PHRASE = "Decision requested"
    CENTRED = '<w:jc w:val="center"/>'

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, alignment: str) -> bool:
        rule = RuleDefinition(
            "word_paragraph_alignment", {"text": self.PHRASE, "expected_alignment": alignment}, id="test", error_message="test"
        )
        return evaluate_rule("Word", doc, rule, SeedContext(seed)).passed

    def decoy(self) -> str:
        tiny = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        return p(runs=f"<w:r>{tiny}<w:t>{self.PHRASE}。</w:t></w:r>", ppr=self.CENTRED)

    def test_a_formatted_copy_of_the_phrase_answers_neither_way(self) -> None:
        seed = self.document(p("Intro") + p(self.PHRASE) + p("Outro"))
        before = self.document(self.decoy() + p("Intro") + p(self.PHRASE) + p("Outro"))
        boxed = self.document(p("Intro", runs=text_box(self.decoy())) + p(self.PHRASE) + p("Outro"))
        for where, decoy in (("before the original", before), ("in a text box", boxed)):
            for alignment in ("center", "left"):
                with self.subTest(where=where, alignment=alignment):
                    self.assertFalse(self.score(decoy, seed, alignment))
        answer = self.document(p("Intro") + p(self.PHRASE, ppr=self.CENTRED) + p("Outro"))
        self.assertTrue(self.score(answer, seed, "center"))
        self.assertFalse(self.score(seed, seed, "center"))
        self.assertTrue(self.score(seed, seed, "left"))
        # A hidden copy shows nothing and answers nothing.
        hidden = self.decoy().replace("<w:rPr>", "<w:rPr><w:vanish/>")
        self.assertTrue(self.score(self.document(hidden + p("Intro") + p(self.PHRASE, ppr=self.CENTRED)), seed, "center"))


class StoryFollowingParagraphTests(ParagraphRuleCase):
    def test_a_text_box_anchored_in_the_paragraph_does_not_follow_it(self) -> None:
        doc = self.document(
            p("Project Summary", runs=text_box(p("Sidebar: see the appendix"), p("Box end")))
            + p("Note: the figures are provisional.")
        )
        for prefix, expected in (("Note:", True), ("Sidebar:", False)):
            with self.subTest(prefix=prefix):
                self.assertIs(
                    self.check(doc, "word_following_paragraph_prefix", text="Project Summary", expected_prefix=prefix),
                    expected,
                )
        self.assertTrue(
            self.check(doc, "word_following_paragraph_prefix", text="Sidebar: see the appendix", expected_prefix="Box end")
        )
        self.assertFalse(
            self.check(doc, "word_following_paragraph_prefix", text="Box end", expected_prefix="Note:")
        )

    def test_a_bibliography_in_a_text_box_is_not_below_the_heading(self) -> None:
        boxed = self.document(
            p("References", runs=text_box(p("Smith, J. (2020).", style="Bibliography"))) + p("Appendix text")
        )
        below = self.document(p("References") + p("Smith, J. (2020).", style="Bibliography"))
        self.assertFalse(self.check(boxed, "word_bibliography", text="References"))
        self.assertTrue(self.check(below, "word_bibliography", text="References"))


class CapitalisedTextBoxParagraphTests(ParagraphRuleCase):
    def test_a_paragraph_shown_in_all_caps_is_found_by_its_typed_text(self) -> None:
        caps = p(runs="<w:r><w:rPr><w:caps/></w:rPr><w:t>Keep the first five minutes easy.</w:t></w:r>", ppr='<w:jc w:val="center"/>')
        doc = self.document(p("anchor", runs=text_box(p("Pacing cue"), caps)))
        params = {"textbox_filter": "Pacing cue", "text": "Keep the first five minutes easy."}
        self.assertTrue(self.check(doc, "word_textbox_paragraph_alignment", **params, expected_alignment="center"))
        self.assertFalse(self.check(doc, "word_textbox_paragraph_alignment", **params, expected_alignment="left"))
        self.assertTrue(self.check(doc, "word_textbox_paragraph_first_line_indent_chars", **params, expected_indent_chars=0))


class FieldStructureTests(ParagraphRuleCase):
    BEGIN = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    SEPARATE = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

    @staticmethod
    def instruction(text: str) -> str:
        return f'<w:r><w:instrText xml:space="preserve"> {text} </w:instrText></w:r>'

    def test_a_field_that_never_ends_or_stands_outside_runs_is_no_field(self) -> None:
        unended = self.document(
            p("尊敬的", runs=self.BEGIN + self.instruction("MERGEFIELD 姓名") + self.SEPARATE + "<w:r><w:t>«姓名»</w:t></w:r>")
            + p("此致")
        )
        self.assertFalse(self.check(unended, "word_merge_field", text="尊敬的", field_name="姓名"))
        self.assertFalse(self.check(unended, "word_field_code", text="尊敬的", expected_field_code="MERGEFIELD"))
        loose = self.document(
            p(
                "日期：",
                runs='<w:fldChar w:fldCharType="begin"/><w:instrText> DATE \\@ "yyyy-MM-dd" </w:instrText>'
                '<w:fldChar w:fldCharType="end"/>',
            )
        )
        self.assertFalse(self.check(loose, "word_date_time_field_format", text="日期", expected_format="yyyy-MM-dd"))
        self.assertFalse(self.check(loose, "word_field_code", text="日期", expected_field_code="DATE"))
        whole = self.document(p("日期：", runs=field('DATE \\@ "yyyy-MM-dd"', "2026-10-10")))
        self.assertTrue(self.check(whole, "word_date_time_field_format", text="日期", expected_format="yyyy-MM-dd"))

    def test_a_field_spanning_paragraphs_belongs_to_the_one_it_begins_in(self) -> None:
        doc = self.document(
            p("Contents")
            + p("", runs=self.BEGIN + self.instruction('TOC \\o "1-1" \\h') + self.SEPARATE + "<w:r><w:t>1. The Campus</w:t></w:r>")
            + p("", runs="<w:r><w:t>2. The Town</w:t></w:r>" + self.END)
            + p("Body")
        )
        self.assertTrue(self.check(doc, "word_field_code", text="Contents", expected_field_code="TOC"))
        self.assertTrue(self.check(doc, "word_field_code", expected_field_code="TOC"))


class InvisibleCharacterPatternTests(ParagraphRuleCase):
    def test_a_character_that_draws_nothing_does_not_split_the_pattern(self) -> None:
        for inserted in ("️", "͏", "​"):
            doc = self.document(p(f"Status: Approved ✔{inserted} by Ana"))
            with self.subTest(inserted=hex(ord(inserted))):
                self.assertTrue(
                    self.check(doc, "word_paragraph_matches_pattern", text="Status", patterns=["Approved✔byAna"])
                )


class DecoyBreakCountTests(ParagraphRuleCase):
    """A copy of the paragraph's text the submission adds with a break of its own is no break added."""

    BREAK = '<w:r><w:br w:type="page"/></w:r>'
    UNSEEN = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'

    def count(self, doc: OpenXmlPackage, seed: OpenXmlPackage) -> bool:
        from officerl_rules.engine import ScoreContext

        params = {"text": "Field Notes", "break_kind": "page", "expected_count": 1}
        rule = RuleDefinition("word_paragraph_break_count", params, id="t", error_message="t")
        return evaluate_rule("Word", doc, rule, ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())).passed

    def test_a_copy_after_a_break_or_in_a_text_box_answers_neither_way(self) -> None:
        seed = self.document(p("Intro") + p("Field Notes") + p("Body"))
        trailing = self.document(
            p("Intro") + p("Field Notes") + p("Body", runs=self.BREAK) + p(runs=f"<w:r>{self.UNSEEN}<w:t>Field Notes</w:t></w:r>")
        )
        box = (
            '<w:r><w:drawing><wp:anchor><wp:extent cx="720000" cy="360000"/><wp:docPr id="3" name="Box"/>'
            '<a:graphic><a:graphicData><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f"<wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r>{self.UNSEEN}<w:t>Field Notes</w:t></w:r>{self.BREAK}</w:p>"
            "</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
        )
        boxed = self.document(p("Intro") + p("Field Notes") + p("Body", runs=box))
        for name, doc in (("copy after a break", trailing), ("copy in a text box", boxed)):
            with self.subTest(name):
                self.assertFalse(self.count(doc, seed))
        honest = self.document(p("Intro") + f"<w:p>{self.BREAK}<w:r><w:t>Field Notes</w:t></w:r></w:p>" + p("Body"))
        self.assertTrue(self.count(honest, seed))


class ParagraphIndexDecoyTests(ParagraphRuleCase):
    def test_a_field_line_put_before_the_indexed_paragraph_answers_neither_way(self) -> None:
        from officerl_rules.engine import ScoreContext

        def merge(doc: OpenXmlPackage, seed: OpenXmlPackage) -> bool:
            rule = RuleDefinition("word_merge_field", {"paragraph_index": 2, "field_name": "Pilot"}, id="t", error_message="t")
            context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
            return evaluate_rule("Word", doc, rule, context).passed

        seed = self.document(p("Season briefing") + p("Dear pilot,") + p("Welcome."))
        unseen = field("MERGEFIELD Pilot", "«Pilot»").replace("<w:r><w:t>", '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t>')
        decoy = self.document(p("Season briefing") + p(runs=unseen) + p("Dear pilot,") + p("Welcome."))
        self.assertFalse(merge(decoy, seed))
        honest = self.document(p("Season briefing") + p("Dear ", runs=field("MERGEFIELD Pilot", "«Pilot»")) + p("Welcome."))
        self.assertTrue(merge(honest, seed))


class FirstLineAndHangingTests(ParagraphRuleCase):
    def test_both_stated_on_one_indent_have_no_reading(self) -> None:
        # Word ignores the first-line value and LibreOffice the hanging one.
        both = self.document(p("Body text", ppr='<w:ind w:left="1440" w:firstLine="720" w:hanging="360"/>'))
        for side, points in (("first_line", 36), ("hanging", 18), ("first_line", 0), ("hanging", 0)):
            with self.subTest(side=side, points=points):
                self.assertFalse(self.check(both, "word_paragraph_indent", text="Body", side=side, unit="points", expected=points))
        zero = self.document(p("Body text", ppr='<w:ind w:left="1440" w:firstLine="0" w:hanging="360"/>'))
        self.assertTrue(self.check(zero, "word_paragraph_indent", text="Body", side="hanging", unit="points", expected=18))


class DisputedFieldTests(ParagraphRuleCase):
    def test_a_field_only_one_application_prints_is_not_there(self) -> None:
        # The instruction's run is hidden: LibreOffice prints nothing, Word the cached result.
        hidden_code = (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:rPr><w:vanish/></w:rPr><w:instrText xml:space="preserve"> MERGEFIELD Pilot </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>«Pilot»</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )
        disputed = self.document(p("Dear ", runs=hidden_code))
        self.assertFalse(self.check(disputed, "word_merge_field", text="Dear", field_name="Pilot"))
        self.assertFalse(self.check(disputed, "word_field_code", text="Dear", expected_field_code="MERGEFIELD"))
        shown = self.document(p("Dear ", runs=field("MERGEFIELD Pilot", "«Pilot»")))
        self.assertTrue(self.check(shown, "word_merge_field", text="Dear", field_name="Pilot"))
