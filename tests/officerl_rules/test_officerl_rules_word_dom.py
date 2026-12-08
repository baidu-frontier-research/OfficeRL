"""The shared WordprocessingML helpers resolve what Word shows, not what one attribute says.

Each case builds the smallest package that separates the effect a user sees
from a stored value that disagrees with it, and checks it through the rule
that reads the helper, or through the helper itself where the rule adds
nothing.
"""
from __future__ import annotations

import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import docx

from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import (
    document_misc,
    drawing_picture,
    header_footer,
    paragraph,
    table,
    text_style,
    word_dom,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NAMESPACES = (
    f'xmlns:w="{W}" xmlns:r="{R}" xmlns:a="{A}" xmlns:wp="{WP}" '
    f'xmlns:pic="{PIC}" xmlns:w14="{W14}" xmlns:mc="{MC}"'
)
RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MODULES = (text_style, paragraph, table, header_footer, document_misc, drawing_picture)

THEME = f"""<a:theme xmlns:a="{A}" name="Office"><a:themeElements>
  <a:clrScheme name="Office">
    <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
    <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
    <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
    <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
    <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
    <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
  </a:clrScheme>
  <a:fontScheme name="Office">
    <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/>
      <a:font script="Hans" typeface="等线 Light"/></a:majorFont>
    <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>
      <a:font script="Hans" typeface="等线"/></a:minorFont>
  </a:fontScheme>
</a:themeElements></a:theme>"""

SETTINGS = f'<w:settings xmlns:w="{W}"><w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/></w:settings>'


def p(text: str = "", *, ppr: str = "", rpr: str = "", runs: str = "") -> str:
    properties = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    run_properties = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    run = f'<w:r>{run_properties}<w:t xml:space="preserve">{text}</w:t></w:r>' if text else ""
    return f"<w:p>{properties}{run}{runs}</w:p>"


def cell(text: str, *, tcpr: str = "", ppr: str = "", rpr: str = "") -> str:
    properties = f"<w:tcPr>{tcpr}</w:tcPr>" if tcpr else ""
    return f"<w:tc>{properties}{p(text, ppr=ppr, rpr=rpr)}</w:tc>"


def row(*cells: str) -> str:
    return f"<w:tr>{''.join(cells)}</w:tr>"


def tbl(*rows: str, tblpr: str = "") -> str:
    properties = f"<w:tblPr>{tblpr}</w:tblPr>" if tblpr else ""
    return f"<w:tbl>{properties}{''.join(rows)}</w:tbl>"


def styles(inner: str) -> str:
    return f"<w:styles {NAMESPACES}>{inner}</w:styles>"


def relationship(rel_id: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{rel_id}" Type="{R}/{kind}" Target="{target}"/>'


class WordDomCase(unittest.TestCase):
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
        theme: bool = False,
        relationships: str = "",
        parts: dict[str, str | bytes] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        if theme:
            relationships += relationship("rIdTheme", "theme", "theme/theme1.xml")
        relationships += relationship("rIdStyles", "styles", "styles.xml")
        if numbering:
            relationships += relationship("rIdNumbering", "numbering", "numbering.xml")
        if settings:
            relationships += relationship("rIdSettings", "settings", "settings.xml")
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS_NS}">{relationships}</Relationships>',
            )
            archive.writestr("word/styles.xml", styles or f'<w:styles xmlns:w="{W}"/>')
            if numbering:
                archive.writestr("word/numbering.xml", numbering)
            if settings:
                archive.writestr("word/settings.xml", settings)
            if theme:
                archive.writestr("word/theme/theme1.xml", THEME)
            for part_path, content in (parts or {}).items():
                archive.writestr(part_path, content)
        return OpenXmlPackage(path)

    def library_document(self, document: docx.document.Document) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"library{self._count}.docx"
        document.save(path)
        return OpenXmlPackage(path)

    def footer_document(self, footer_body: str, **options: object) -> OpenXmlPackage:
        return self.document(
            p("Body") + '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>',
            relationships=relationship("rIdFooter", "footer", "footer1.xml"),
            parts={"word/footer1.xml": f"<w:ftr {NAMESPACES}>{footer_body}</w:ftr>"},
            **options,
        )

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for module in MODULES for spec in module.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class ToggleResolutionTests(WordDomCase):
    HEADING_STYLES = styles(
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
        '<w:basedOn w:val="Normal"/><w:link w:val="Heading1Char"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Heading1Char"><w:name w:val="Heading 1 Char"/>'
        '<w:link w:val="Heading1"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="KeyHeading"><w:name w:val="Key Heading"/>'
        '<w:basedOn w:val="Heading1"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
    )

    def test_a_linked_character_style_does_not_toggle_its_paragraph_style(self) -> None:
        doc = self.document(
            p("Executive summary", ppr='<w:pStyle w:val="Heading1"/>'),
            styles=self.HEADING_STYLES,
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_bold", text="Executive summary", expected_bold=True)
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_bold", text="Executive summary", expected_bold=False)
        )
        self.assertTrue(
            self.check(doc, "word_text_format", text="Executive summary", format="bold")
        )

    def test_a_based_on_chain_inherits_while_style_levels_still_toggle(self) -> None:
        doc = self.document(
            p("Key point", ppr='<w:pStyle w:val="KeyHeading"/>')
            + p(
                "Strong heading",
                ppr='<w:pStyle w:val="Heading1"/>',
                rpr='<w:rStyle w:val="Strong"/>',
            ),
            styles=self.HEADING_STYLES,
        )
        self.assertTrue(self.check(doc, "word_paragraph_bold", text="Key point", expected_bold=True))
        # A bold character style on bold paragraph-style text shows it plain.
        self.assertTrue(
            self.check(doc, "word_paragraph_bold", text="Strong heading", expected_bold=False)
        )
        key_heading = word_dom.word_style_matching(doc, "paragraph", "Key Heading")
        self.assertTrue(word_dom.word_style_toggle(doc, key_heading, "b"))

    def test_a_python_docx_heading_reads_bold(self) -> None:
        document = docx.Document()
        document.add_heading("Executive summary", 1)
        with self.library_document(document) as doc:
            self.assertTrue(
                self.check(doc, "word_paragraph_bold", text="Executive summary", expected_bold=True)
            )


class ThemeFontTests(WordDomCase):
    HEADING_STYLES = styles(
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" '
        'w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr>'
        '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:ascii="Arial" w:hAnsi="Arial"/>'
        "</w:rPr></w:style>"
    )

    def test_a_theme_attribute_beats_the_explicit_font_beside_it(self) -> None:
        doc = self.document(
            p("Bracing Pattern", ppr='<w:pStyle w:val="Heading1"/>') + p("Body text"),
            styles=self.HEADING_STYLES,
            settings=SETTINGS,
            theme=True,
        )
        self.assertFalse(
            self.check(doc, "word_text_font", text="Bracing Pattern", font_kind="ascii", expected_font="Arial")
        )
        self.assertTrue(
            self.check(
                doc, "word_text_font", text="Bracing Pattern", font_kind="ascii", expected_font="Calibri Light"
            )
        )

    def test_a_theme_only_font_resolves_through_the_font_scheme(self) -> None:
        doc = self.document(
            p("Body text") + p("正文"), styles=self.HEADING_STYLES, settings=SETTINGS, theme=True
        )
        self.assertTrue(
            self.check(doc, "word_text_font", text="Body text", font_kind="ascii", expected_font="Calibri")
        )
        # The East Asian slot is empty in the theme and taken from the script of themeFontLang.
        self.assertTrue(
            self.check(doc, "word_text_font", text="正文", font_kind="east_asia", expected_font="等线")
        )
        # Latin text shows no East Asian font, so the slot cannot be asked of it.
        self.assertFalse(
            self.check(doc, "word_text_font", text="Body text", font_kind="east_asia", expected_font="等线")
        )

    def test_a_cell_or_footer_run_shows_its_theme_font(self) -> None:
        georgia = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>'
        doc = self.document(
            tbl(row(cell("x"), cell("Revenue", rpr=georgia))) + p(),
            theme=True,
        )
        params = dict(table_index=1, row_index=1, column_index=2, font_slot="ascii")
        self.assertFalse(self.check(doc, "word_table_cell_font", expected_font="Georgia", **params))
        self.assertTrue(self.check(doc, "word_table_cell_font", expected_font="Calibri", **params))
        footer = self.footer_document(
            p(
                "COURTSIDE LIVE",
                ppr='<w:pStyle w:val="Footer"/>',
                rpr='<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>',
            ),
            styles=styles(
                '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/>'
                '<w:rPr><w:rFonts w:ascii="Aptos Display" w:hAnsi="Aptos Display"/></w:rPr></w:style>'
            ),
            theme=True,
        )
        footer_params = dict(
            part_kind="footer", reference_types=["default"], required_text="COURTSIDE LIVE", font_slot="ascii"
        )
        self.assertFalse(self.check(footer, "word_header_footer_font", font="Aptos Display", **footer_params))
        self.assertTrue(self.check(footer, "word_header_footer_font", font="Calibri", **footer_params))

    def test_python_docx_font_name_on_a_theme_heading_is_not_what_word_shows(self) -> None:
        document = docx.Document()
        document.add_heading("Bracing Pattern", 1)
        document.styles["Heading 1"].font.name = "Arial"
        with self.library_document(document) as doc:
            self.assertFalse(
                self.check(doc, "word_text_font", text="Bracing Pattern", font_kind="ascii", expected_font="Arial")
            )

    def test_without_the_package_the_theme_reference_is_returned(self) -> None:
        doc = self.document(p("x"), styles=self.HEADING_STYLES, theme=True)
        heading = word_dom.word_style_matching(doc, "paragraph", "Heading1")
        fonts = heading.find(f"{{{W}}}rPr/{{{W}}}rFonts")
        self.assertEqual(word_dom.word_font_value(fonts, "ascii"), "majorHAnsi")
        self.assertEqual(word_dom.word_font_value(fonts, "ascii", doc), "Calibri Light")


class ThemeColorTests(WordDomCase):
    def test_a_theme_colour_beside_a_stale_value_shows_no_one_colour(self) -> None:
        # Word paints the theme colour (376092), LibreOffice the stale w:val.
        heading = styles(
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
            '<w:rPr><w:color w:val="2F5597" w:themeColor="accent1" w:themeShade="BF"/></w:rPr></w:style>'
        )
        doc = self.document(
            p("Catch the bus", ppr='<w:pStyle w:val="Heading1"/>'), styles=heading, theme=True
        )
        for color in ("#2F5597", "376092"):
            for comparison in ("equals", "not_equals"):
                self.assertFalse(
                    self.check(
                        doc,
                        "word_text_color",
                        text="Catch the bus",
                        expected_color=color,
                        color_comparison=comparison,
                    )
                )

    def test_the_value_word_caches_for_a_theme_colour_still_matches(self) -> None:
        doc = self.document(
            p("Word saved", rpr='<w:color w:val="365F91" w:themeColor="accent1" w:themeShade="BF"/>'),
            theme=True,
        )
        self.assertTrue(self.check(doc, "word_text_color", text="Word saved", expected_color="365F91"))

    def test_text_one_goes_through_the_theme_and_its_mapping(self) -> None:
        footer = self.footer_document(
            p("CivicBridge", rpr='<w:color w:val="C00000" w:themeColor="text1"/>'), theme=True
        )
        params = dict(part_kind="footer", reference_types=["default"], required_text="CivicBridge")
        # Word paints text1 (black), LibreOffice the stale C00000: no one colour shows.
        self.assertFalse(self.check(footer, "word_header_footer_font", color="#C00000", **params))
        self.assertFalse(self.check(footer, "word_header_footer_font", color="#000000", **params))
        # The w:val caches text1 as the mapping resolves it, so Word and LibreOffice agree.
        remapped = self.document(
            p("Mapped", rpr='<w:color w:val="1F497D" w:themeColor="text1"/>'),
            settings=f'<w:settings xmlns:w="{W}"><w:clrSchemeMapping w:t1="dark2"/></w:settings>',
            theme=True,
        )
        self.assertTrue(self.check(remapped, "word_text_color", text="Mapped", expected_color="1F497D"))

    def test_border_and_fill_colours_resolve_their_own_theme_attributes(self) -> None:
        doc = self.document(p("x"), theme=True)
        border = doc.xml("word/document.xml").makeelement(
            f"{{{W}}}right",
            {f"{{{W}}}color": "2F75B5", f"{{{W}}}themeColor": "accent2", f"{{{W}}}themeShade": "BF"},
        )
        self.assertEqual(word_dom.word_color_attribute_rgb(doc, border, "color"), "953735")
        shading = doc.xml("word/document.xml").makeelement(
            f"{{{W}}}shd",
            {f"{{{W}}}fill": "FFFFFF", f"{{{W}}}themeFill": "accent1", f"{{{W}}}themeFillTint": "99"},
        )
        self.assertEqual(word_dom.word_color_attribute_rgb(doc, shading, "fill"), "95B3D7")


class NumberingTests(WordDomCase):
    NUMBERING = f"""<w:numbering xmlns:w="{W}">
      <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimalZero"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="4"><w:numStyleLink w:val="OutlineList"/></w:abstractNum>
      <w:abstractNum w:abstractNumId="5"><w:styleLink w:val="OutlineList"/>
        <w:lvl w:ilvl="0"><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="9"><w:lvl w:ilvl="0"><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/><w:suff w:val="nothing"/></w:lvl></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
      <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
      <w:num w:numId="3"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0">
        <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:suff w:val="space"/></w:lvl></w:lvlOverride></w:num>
      <w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>
      <w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num>
    </w:numbering>"""
    STYLES = styles(
        '<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/>'
        '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
        '<w:style w:type="numbering" w:styleId="OutlineList"><w:name w:val="Outline List"/>'
        '<w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:style>'
    )

    def numbered(self, body: str) -> OpenXmlPackage:
        return self.document(body, styles=self.STYLES, numbering=self.NUMBERING)

    def test_a_cell_numbered_through_its_style_has_that_format(self) -> None:
        doc = self.numbered(
            tbl(row(cell("Step")), row(cell("Mix", ppr='<w:pStyle w:val="ListNumber"/>'))) + p()
        )
        params = dict(table_index=1, row_index=2, column_index=1)
        self.assertTrue(
            self.check(doc, "word_table_cell_numbering_format", expected_format="decimal", expected_level_text="%1.", **params)
        )

    def test_the_format_and_level_text_are_compared_whole(self) -> None:
        doc = self.numbered(
            tbl(row(cell("Mix", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'))) + p()
        )
        params = dict(table_index=1, row_index=1, column_index=1)
        self.assertFalse(self.check(doc, "word_table_cell_numbering_format", expected_format="decimal", **params))
        self.assertTrue(self.check(doc, "word_table_cell_numbering_format", expected_format="decimalZero", **params))
        self.assertFalse(
            self.check(doc, "word_table_cell_numbering_format", expected_format="decimalZero", expected_level_text="%1", **params)
        )

    def test_formats_and_bullets_are_read_by_what_they_show(self) -> None:
        numbering = (
            f'<w:numbering xmlns:w="{W}">'
            '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="taiwaneseCountingThousand"/>'
            '<w:lvlText w:val="%1、"/></w:lvl></w:abstractNum>'
            '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/>'
            '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl></w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>'
            "</w:numbering>"
        )
        doc = self.document(
            tbl(
                row(
                    cell("一", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
                    cell("点", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'),
                )
            )
            + p(),
            numbering=numbering,
        )
        counted = dict(table_index=1, row_index=1, column_index=1)
        for named in ("chineseCounting", "chineseCountingThousand", "taiwaneseCountingThousand"):
            self.assertTrue(self.check(doc, "word_table_cell_numbering_format", expected_format=named, **counted))
        self.assertFalse(self.check(doc, "word_table_cell_numbering_format", expected_format="decimal", **counted))
        bulleted = dict(table_index=1, row_index=1, column_index=2)
        self.assertTrue(
            self.check(doc, "word_table_cell_numbering_format", expected_format="bullet", expected_level_text="•", **bulleted)
        )
        self.assertFalse(
            self.check(doc, "word_table_cell_numbering_format", expected_format="bullet", expected_level_text="■", **bulleted)
        )

    def test_a_level_override_replaces_the_abstract_level(self) -> None:
        doc = self.numbered(p("Studio prompts", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'))
        self.assertTrue(
            self.check(doc, "word_paragraph_numbering", text="Studio prompts", number_format="decimal", level_text=["%1."])
        )
        self.assertFalse(self.check(doc, "word_paragraph_numbering", text="Studio prompts", number_format="bullet"))
        self.assertTrue(
            self.check(doc, "word_paragraph_numbering_suffix", text="Studio prompts", expected_suffix="space")
        )

    def test_a_numbering_style_link_leads_to_the_levels_it_names(self) -> None:
        doc = self.numbered(p("Chapter", ppr='<w:numPr><w:numId w:val="4"/></w:numPr>'))
        level = word_dom.word_paragraph_numbering_level(doc, word_dom.word_paragraph_by_text(doc, "Chapter"))
        self.assertEqual(word_dom.word_level_number_format(level), "upperRoman")

    def test_an_abstract_definition_no_list_binds_numbers_nothing(self) -> None:
        # The suffix rule reads only levels a body paragraph is numbered at; this
        # one is numbered through list 3, whose override replaces its level.
        doc = self.numbered(p("x", ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'))
        self.assertFalse(self.check(doc, "word_numbering_level_suffix", level_text="%1.", expected_suffix="nothing"))
        self.assertTrue(self.check(doc, "word_numbering_level_suffix", level_text="%1.", expected_suffix="space"))


class ParagraphDefaultTests(WordDomCase):
    STYLES = styles(
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="ActionItem"><w:name w:val="Action Item"/><w:basedOn w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="FigureBase"><w:name w:val="Figure Base"/>'
        '<w:pPr><w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="4"/></w:pBdr></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Figure"><w:name w:val="Figure"/><w:basedOn w:val="FigureBase"/></w:style>'
    )

    def test_snap_to_grid_is_on_when_no_source_states_it(self) -> None:
        doc = self.document(
            p("Community Debrief", ppr='<w:pStyle w:val="ActionItem"/>')
            + p("Off", ppr='<w:snapToGrid w:val="0"/>'),
            styles=self.STYLES,
        )
        self.assertTrue(self.check(doc, "word_paragraph_snap_to_grid", text="Community Debrief"))
        self.assertFalse(
            self.check(doc, "word_paragraph_snap_to_grid", text="Community Debrief", expected_present=False)
        )
        self.assertFalse(self.check(doc, "word_paragraph_snap_to_grid", text="Off"))

    def test_keep_next_is_inherited_through_based_on(self) -> None:
        picture = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="1800000"/>'
            '<wp:docPr id="1" name="Cohort Flow Diagram"/><a:graphic><a:graphicData><pic:pic>'
            '<pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        doc = self.document(
            p(ppr='<w:pStyle w:val="Figure"/>', runs=picture) + p("Figure 1 caption"),
            styles=self.STYLES,
            relationships=relationship("rIdImage", "image", "media/image1.png"),
            parts={"word/media/image1.png": b"png"},
        )
        params = dict(drawing_type="picture", picture_name="Cohort Flow Diagram")
        self.assertTrue(self.check(doc, "word_drawing_keep_next", keep_next=True, **params))
        self.assertFalse(self.check(doc, "word_drawing_keep_next", keep_next=False, **params))

    def test_a_bottom_border_resolves_to_the_nearest_source(self) -> None:
        doc = self.document(
            p("Inherited", ppr='<w:pStyle w:val="Figure"/>')
            + p("Removed", ppr='<w:pStyle w:val="Figure"/><w:pBdr><w:bottom w:val="nil"/></w:pBdr>'),
            styles=self.STYLES,
        )
        inherited = word_dom.word_paragraph_by_text(doc, "Inherited")
        removed = word_dom.word_paragraph_by_text(doc, "Removed")
        self.assertTrue(word_dom.word_paragraph_has_bottom_border(doc, inherited))
        self.assertFalse(word_dom.word_paragraph_has_bottom_border(doc, removed))


class TextEffectTests(WordDomCase):
    def test_an_effect_switched_off_is_not_present(self) -> None:
        for rpr, effect in (
            ('<w:shadow w:val="0"/>', "shadow"),
            ('<w:shadow w:val="false"/>', "shadow"),
            ('<w14:glow w14:rad="0"><w14:schemeClr w14:val="accent1"/></w14:glow>', "glow"),
        ):
            with self.subTest(rpr=rpr):
                doc = self.document(p("Liverpool", rpr=rpr))
                self.assertFalse(self.check(doc, "word_text_effect", text="Liverpool", effect=effect))
                self.assertTrue(
                    self.check(doc, "word_text_effect", text="Liverpool", effect=effect, expected_present=False)
                )

    def test_a_run_switching_off_its_styles_effect_shows_none(self) -> None:
        doc = self.document(
            p("Styled", ppr='<w:pStyle w:val="Glowing"/>', rpr='<w14:glow w14:rad="0"/>')
            + p("Kept", ppr='<w:pStyle w:val="Glowing"/>'),
            styles=styles(
                '<w:style w:type="paragraph" w:styleId="Glowing"><w:rPr>'
                '<w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow></w:rPr></w:style>'
            ),
        )
        self.assertFalse(self.check(doc, "word_text_effect", text="Styled", effect="glow"))
        self.assertTrue(self.check(doc, "word_text_effect", text="Kept", effect="glow"))


class TableStyleTests(WordDomCase):
    STYLES = styles(
        '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="table" w:styleId="Ledger"><w:name w:val="Ledger"/><w:rPr><w:sz w:val="24"/></w:rPr>'
        '<w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:tblStylePr>'
        '<w:tblStylePr w:type="band2Horz"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>'
    )
    LOOK = (
        '<w:tblStyle w:val="Ledger"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" '
        'w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
    )

    def ledger(self, look: str = LOOK) -> OpenXmlPackage:
        return self.document(
            tbl(
                row(cell("Item"), cell("Cost")),
                row(cell("Tea"), cell("3")),
                row(cell("Milk"), cell("2")),
                tblpr=look,
            )
            + p(),
            styles=self.STYLES,
        )

    def test_the_header_row_shows_its_conditional_formatting(self) -> None:
        doc = self.ledger()
        header = dict(table_index=1, row_index=1, column_index=2)
        self.assertTrue(self.check(doc, "word_table_cell_bold", expected_set=True, **header))
        self.assertFalse(self.check(doc, "word_table_cell_bold", expected_set=False, **header))
        self.assertTrue(self.check(doc, "word_table_cell_horizontal_alignment", expected_alignment="center", **header))
        body = dict(table_index=1, row_index=2, column_index=2)
        self.assertTrue(self.check(doc, "word_table_cell_bold", expected_set=False, **body))

    def test_the_table_style_size_outranks_the_document_default(self) -> None:
        doc = self.ledger()
        params = dict(table_index=1, row_index=2, column_index=1)
        self.assertTrue(self.check(doc, "word_table_cell_font_size", expected_points=12, **params))
        self.assertFalse(self.check(doc, "word_table_cell_font_size", expected_points=10.5, **params))

    def test_row_bands_count_from_the_first_body_row(self) -> None:
        doc = self.ledger()
        tea, milk = (word_dom.word_paragraph_by_text(doc, text) for text in ("Tea", "Milk"))
        self.assertFalse(word_dom.word_run_toggle(doc, word_dom.word_paragraph_runs(tea)[0], "i", tea))
        self.assertTrue(word_dom.word_run_toggle(doc, word_dom.word_paragraph_runs(milk)[0], "i", milk))

    def test_a_switched_off_header_row_shows_nothing(self) -> None:
        doc = self.ledger('<w:tblStyle w:val="Ledger"/><w:tblLook w:val="0000"/>')
        header = dict(table_index=1, row_index=1, column_index=2)
        self.assertTrue(self.check(doc, "word_table_cell_bold", expected_set=False, **header))

    def test_a_text_box_anchored_in_a_cell_is_not_in_the_cell(self) -> None:
        # The box holds a story of its own: the table style's header-row bold
        # does not reach it, while a table inside the box has cells of its own.
        boxed = text_box("Callout").replace(
            "</w:txbxContent>", f"{tbl(row(cell('Inner')))}</w:txbxContent>"
        )
        header = f"<w:tc><w:p><w:r><w:t>Item</w:t></w:r>{boxed}</w:p></w:tc>"
        doc = self.document(
            tbl(row(header, cell("Cost")), row(cell("Tea"), cell("3")), tblpr=self.LOOK) + p(),
            styles=self.STYLES,
        )
        self.assertTrue(self.check(doc, "word_text_format", text="Item", format="bold"))
        self.assertFalse(self.check(doc, "word_text_format", text="Callout", format="bold"))
        self.assertTrue(self.check(doc, "word_text_format", text="Callout", format="bold", expected_state=False))
        callout, inner = (word_dom.word_paragraph_by_text(doc, text) for text in ("Callout", "Inner"))
        self.assertEqual(word_dom.word_paragraph_cell_positions(doc, callout), ())
        # The inner one-cell table only, not the outer cell around the box.
        positions = word_dom.word_paragraph_cell_positions(doc, inner)
        self.assertEqual([(position.rows, position.columns) for position in positions], [(1, 1)])


class HeaderFooterPartTests(WordDomCase):
    def footer_with(self, runs: str, *, footer_rels: str = "", files: dict[str, bytes] | None = None) -> OpenXmlPackage:
        parts: dict[str, str | bytes] = {"word/footer1.xml": f"<w:ftr {NAMESPACES}>{p(runs=runs)}</w:ftr>"}
        if footer_rels:
            parts["word/_rels/footer1.xml.rels"] = f'<Relationships xmlns="{RELATIONSHIPS_NS}">{footer_rels}</Relationships>'
        parts.update(files or {})
        return self.document(
            p("Body") + '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>',
            relationships=relationship("rIdFooter", "footer", "footer1.xml"),
            parts=parts,
        )

    def test_only_a_referenced_image_is_a_picture(self) -> None:
        params = dict(part_kind="footer", reference_types=["default"], section_index=1)
        shape = (
            '<w:r><w:drawing><wp:anchor><wp:extent cx="900000" cy="300000"/><a:graphic>'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/>'
            "</a:graphic></wp:anchor></w:drawing></w:r>"
        )
        self.assertFalse(self.check(self.footer_with(shape), "word_header_footer_part", contains_picture=True, **params))
        image_rel = relationship("rIdLogo", "image", "media/image1.png")
        orphan = self.footer_with(
            "<w:r><w:t>Confidential</w:t></w:r>", footer_rels=image_rel, files={"word/media/image1.png": b"png"}
        )
        self.assertFalse(self.check(orphan, "word_header_footer_part", contains_picture=True, **params))
        self.assertTrue(self.check(orphan, "word_header_footer_part", contains_picture=False, **params))
        logo = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="300000"/><a:graphic><a:graphicData>'
            '<pic:pic><pic:blipFill><a:blip r:embed="rIdLogo"/></pic:blipFill></pic:pic>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        pictured = self.footer_with(logo, footer_rels=image_rel, files={"word/media/image1.png": b"png"})
        self.assertTrue(self.check(pictured, "word_header_footer_part", contains_picture=True, **params))

    def test_a_title_page_switched_off_shows_the_default_header(self) -> None:
        doc = self.document(
            p("Body")
            + '<w:sectPr><w:headerReference w:type="first" r:id="rIdFirst"/>'
            '<w:headerReference w:type="default" r:id="rIdDefault"/><w:titlePg w:val="0"/></w:sectPr>',
            relationships=relationship("rIdFirst", "header", "header1.xml")
            + relationship("rIdDefault", "header", "header2.xml"),
            parts={
                "word/header1.xml": f"<w:hdr {NAMESPACES}>{p('DRAFT COVER')}</w:hdr>",
                "word/header2.xml": f"<w:hdr {NAMESPACES}>{p('Running head')}</w:hdr>",
            },
        )
        params = dict(part_kind="header", reference_types=["first"], section_index=1)
        self.assertFalse(self.check(doc, "word_header_footer_text", all_texts=["DRAFT COVER"], **params))
        self.assertTrue(self.check(doc, "word_header_footer_text", all_texts=["Running head"], **params))

    def test_hidden_header_text_is_not_shown(self) -> None:
        hidden_style = styles(
            '<w:style w:type="character" w:styleId="Hidden"><w:name w:val="Hidden"/><w:rPr><w:vanish/></w:rPr></w:style>'
        )
        for rpr in ("<w:vanish/>", '<w:rStyle w:val="Hidden"/>'):
            with self.subTest(rpr=rpr):
                doc = self.document(
                    p("Body") + '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>',
                    styles=hidden_style,
                    relationships=relationship("rIdHeader", "header", "header1.xml"),
                    parts={
                        "word/header1.xml": f"<w:hdr {NAMESPACES}>{p('MOBILITY AGREEMENT', rpr=rpr)}</w:hdr>"
                    },
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "word_header_footer_text",
                        part_kind="header",
                        reference_types=["default"],
                        section_index=1,
                        all_texts=["MOBILITY AGREEMENT"],
                    )
                )

    def test_a_field_in_a_header_nothing_refers_to_is_not_searched(self) -> None:
        field = (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>STYLEREF 1 \\s</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )
        doc = self.document(
            p("Body"), parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{p(runs=field)}</w:hdr>"}
        )
        self.assertEqual(word_dom.word_field_instructions_named(doc, "STYLEREF"), [])


class DocumentPropertyTests(WordDomCase):
    CORE_NS = (
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/"'
    )

    def test_a_custom_property_does_not_stand_in_for_the_core_title(self) -> None:
        custom = (
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Title">'
            "<vt:lpwstr>Harbor Brief</vt:lpwstr></property></Properties>"
        )
        doc = self.document(
            p("x"),
            parts={
                "docProps/core.xml": f"<cp:coreProperties {self.CORE_NS}><dc:creator>Old Author</dc:creator></cp:coreProperties>",
                "docProps/custom.xml": custom,
            },
        )
        self.assertFalse(
            self.check(doc, "word_document_property", property_name="title", expected_text="Harbor Brief", comparison="equals")
        )

    def test_the_author_is_the_creator_not_the_last_editor(self) -> None:
        doc = self.document(
            p("x"),
            parts={
                "docProps/core.xml": (
                    f"<cp:coreProperties {self.CORE_NS}><dc:creator>Old Author</dc:creator>"
                    "<cp:lastModifiedBy>Avery Morgan</cp:lastModifiedBy></cp:coreProperties>"
                )
            },
        )
        params = dict(property_name="author", comparison="equals")
        self.assertFalse(self.check(doc, "word_document_property", expected_text="Avery Morgan", **params))
        self.assertTrue(self.check(doc, "word_document_property", expected_text="Old Author", **params))


WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
V = "urn:schemas-microsoft-com:vml"


def fragment(xml: str) -> ET.Element:
    return ET.fromstring(f'<w:body {NAMESPACES} xmlns:wps="{WPS}" xmlns:v="{V}">{xml}</w:body>')


def text_box_drawing(text: str, *, inner_rpr: str = "") -> str:
    """A wps text box drawing whose one paragraph says ``text``."""
    inner = f'<w:p><w:r><w:rPr>{inner_rpr}</w:rPr><w:t>{text}</w:t></w:r></w:p>'
    return (
        '<w:drawing><wp:anchor><wp:docPr id="1" name="Box"/>'
        f'<a:graphic><a:graphicData><wps:wsp xmlns:wps="{WPS}"><wps:txbx>'
        f"<w:txbxContent>{inner}</w:txbxContent>"
        "</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"
    )


def text_box(text: str, *, anchor_rpr: str = "", inner_rpr: str = "") -> str:
    """A run anchoring a wps text box whose one paragraph says ``text``."""
    return f"<w:r><w:rPr>{anchor_rpr}</w:rPr>{text_box_drawing(text, inner_rpr=inner_rpr)}</w:r>"


class RunContentTests(WordDomCase):
    DRAWING = '<w:drawing><wp:inline><wp:docPr id="1" name="Box"/></wp:inline></w:drawing>'

    def test_a_drawing_is_shown_only_as_run_content(self) -> None:
        wrapped = f'<mc:AlternateContent><mc:Choice Requires="wps">{self.DRAWING}</mc:Choice></mc:AlternateContent>'
        for body, shown in (
            (f"<w:p>{self.DRAWING}</w:p>", False),
            (f"<w:p>{wrapped}</w:p>", False),
            (f"<w:p><w:r>{self.DRAWING}</w:r></w:p>", True),
            (f"<w:p><w:r>{wrapped}</w:r></w:p>", True),
        ):
            with self.subTest(body=body):
                found = word_dom.word_effective_elements(fragment(body), {"drawing", "docPr"})
                self.assertEqual(len(found), 2 if shown else 0)

    def test_a_choice_word_cannot_take_falls_back(self) -> None:
        def shown(choice_attributes: str) -> list[str]:
            body = (
                f"<w:p><w:r><mc:AlternateContent><mc:Choice {choice_attributes}><w:t>choice</w:t></mc:Choice>"
                "<mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"
            )
            return [item.text for item in word_dom.word_effective_elements(fragment(body), {"t"})]

        self.assertEqual(shown('Requires="wps"'), ["choice"])
        self.assertEqual(shown('Requires="wps w14"'), ["choice"])
        for attributes in ('Requires="zz"', 'Requires="wps x"', 'mc:Requires="wps"', ""):
            with self.subTest(attributes=attributes):
                self.assertEqual(shown(attributes), ["fallback"])


class TextBoxRunTests(WordDomCase):
    def test_a_text_box_text_is_not_its_anchor_runs_text(self) -> None:
        root = fragment(f"<w:p>{text_box('Plan')}</w:p>")
        anchor = root.find(f"{{{W}}}p/{{{W}}}r")
        self.assertEqual(word_dom.word_run_display_text(anchor), "")
        groups = word_dom.word_element_text_run_groups(root, "Plan")
        self.assertEqual(len(groups), 1)
        self.assertIsNot(groups[0][0][0], anchor)

    def test_a_text_box_offered_twice_is_one_occurrence(self) -> None:
        box = text_box_drawing("Plan")
        vml = f'<w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Plan</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>'
        body = (
            f"<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"wps\">{box}</mc:Choice>"
            f"<mc:Fallback>{vml}</mc:Fallback></mc:AlternateContent></w:r></w:p>"
        )
        self.assertEqual(len(word_dom.word_element_text_run_groups(fragment(body), "Plan")), 1)

    def test_a_shadow_on_the_anchor_run_alone_does_not_shade_the_box_text(self) -> None:
        for anchor_rpr, inner_rpr, shaded in (
            ("<w:shadow/>", "", False),
            ("", "<w:shadow/>", True),
        ):
            with self.subTest(anchor=anchor_rpr, inner=inner_rpr):
                doc = self.document(p(runs=text_box("Plan", anchor_rpr=anchor_rpr, inner_rpr=inner_rpr)))
                root = doc.xml("word/document.xml")
                groups = word_dom.word_element_text_run_groups(root, "Plan")
                self.assertEqual(
                    word_dom.word_any_run_group_matches(
                        groups,
                        lambda run, paragraph: word_dom.word_run_text_effect_matches(doc, run, paragraph, "shadow"),
                    ),
                    shaded,
                )


class InvalidRunPropertyTests(WordDomCase):
    def test_two_rfonts_in_one_source_state_no_font(self) -> None:
        for fonts, expected in (
            ('<w:rFonts w:ascii="Georgia"/>', "Georgia"),
            ('<w:rFonts w:ascii="Georgia"/><w:rFonts w:ascii="Arial"/>', ""),
        ):
            with self.subTest(fonts=fonts):
                doc = self.document(p("Cell", rpr=fonts))
                run = doc.xml("word/document.xml").find(f".//{{{W}}}r")
                self.assertEqual(word_dom.word_run_font(doc, run, "ascii"), expected)

    def test_only_the_wordprocessingml_toggles_and_w14_effects_count(self) -> None:
        colour = f'<w14:srgbClr w14:val="FF0000"/>'
        for element, on in (
            (f'<w:shadow {NAMESPACES}/>', True),
            (f'<w:outline {NAMESPACES}/>', True),
            (f'<w:glow {NAMESPACES} w:val="1"/>', False),
            (f'<w14:glow {NAMESPACES} w14:rad="63500">{colour}</w14:glow>', True),
            (f'<w14:glow {NAMESPACES} w14:rad="63500"/>', False),
            (f'<glow w14:rad="63500" {NAMESPACES}>{colour}</glow>', False),
        ):
            with self.subTest(element=element):
                self.assertIs(word_dom.word_text_effect_element_on(ET.fromstring(element)), on)


class FieldCharacterTests(WordDomCase):
    BEGIN = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    SEPARATE = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

    def codes(self, runs: str) -> list[str]:
        return word_dom.word_element_field_code_list(fragment(f"<w:p>{runs}</w:p>"))

    def test_an_instruction_counts_only_inside_a_field_of_runs(self) -> None:
        instruction = '<w:r><w:instrText>TOC \\o "1-3"</w:instrText></w:r>'
        self.assertEqual(self.codes(self.BEGIN + instruction + self.SEPARATE + self.END), ['TOC \\o "1-3"'])
        self.assertEqual(self.codes(instruction), [])
        self.assertEqual(self.codes(self.BEGIN + instruction), [])
        loose = '<w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="end"/>'
        self.assertEqual(self.codes(loose), [])
        self.assertEqual(self.codes('<w:fldSimple w:instr="PAGE"/>'), ["PAGE"])


class FieldTokenTests(unittest.TestCase):
    def test_libreoffice_escaped_pictures_and_glued_switches_split_as_word_reads_them(self) -> None:
        self.assertEqual(word_dom.word_field_switch_argument('DATE \\@"dd\\ MMMM\\ yyyy"', "@"), "dd MMMM yyyy")
        self.assertEqual(word_dom.word_field_switch_argument("DATE \\@\"MMMM\\ d', 'yyyy\"", "@"), "MMMM d', 'yyyy")
        self.assertEqual(word_dom.word_field_switch_argument('TOC \\o"1-3" \\h', "o"), "1-3")
        self.assertEqual(word_dom.word_field_switch_argument('TOC \\o"1-3" \\h', "h"), "")
        self.assertEqual(word_dom.word_field_switch_argument("= 1/3 \\#0.00", "#"), "0.00")
        self.assertEqual(word_dom.word_field_tokens('INDEX \\c "2" \\z "1033"'), ["INDEX", "\\c", "2", "\\z", "1033"])


class TextDirectionTests(unittest.TestCase):
    def test_lrtbv_lays_lines_horizontally(self) -> None:
        self.assertEqual(word_dom.word_text_direction_key("lrTbV"), "horizontal")
        self.assertEqual(word_dom.word_text_direction_key("tbRl"), "vertical")


class LeadingPageBreakTests(WordDomCase):
    def test_a_break_opening_a_paragraph_puts_it_on_the_new_page(self) -> None:
        page_break = '<w:r><w:br w:type="page"/></w:r>'
        for second, second_page in (
            (p(runs=page_break + '<w:r><w:t>Two</w:t></w:r>'), 2),
            (p("Two"), 1),
        ):
            with self.subTest(second=second):
                doc = self.document(p("One") + second + p("Three"))
                paragraphs = word_dom.word_body_paragraphs(doc)
                self.assertEqual(word_dom.word_page_index(doc, paragraphs[0]), 1)
                self.assertEqual(word_dom.word_page_index(doc, paragraphs[1]), second_page)
                self.assertEqual(word_dom.word_page_index(doc, paragraphs[2]), second_page)

    def test_a_break_after_the_text_starts_the_next_paragraph_on_a_new_page(self) -> None:
        doc = self.document(p(runs='<w:r><w:t>One</w:t><w:br w:type="page"/></w:r>') + p("Two"))
        paragraphs = word_dom.word_body_paragraphs(doc)
        self.assertEqual([word_dom.word_page_index(doc, item) for item in paragraphs], [1, 2])


class VmlNameTests(unittest.TestCase):
    def test_a_vml_shape_has_no_name_or_description(self) -> None:
        pict = ET.fromstring(
            f'<w:pict {NAMESPACES} xmlns:v="{V}"><v:shape id="Logo" name="Brand" title="Mark" alt="Company"/></w:pict>'
        )
        self.assertEqual(word_dom.word_drawing_name_values(pict), ["Logo", "Mark", "Company"])


class UnknownParagraphStyleTests(WordDomCase):
    """A w:pStyle naming no defined style is shown in the default paragraph style."""

    def test_the_default_style_formats_it(self) -> None:
        doc = self.document(
            p("Stray", ppr='<w:pStyle w:val="Gone"/>'),
            styles=styles(
                '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
                '<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:style>'
            ),
        )
        paragraph_element = word_dom.word_body_paragraphs(doc)[0]
        style = word_dom.word_paragraph_style(doc, paragraph_element)
        self.assertEqual(style.get(f"{{{W}}}styleId"), "Normal")
        self.assertEqual(word_dom.word_paragraph_justification(doc, paragraph_element), "center")
        run_element = word_dom.word_paragraph_runs(paragraph_element)[0]
        self.assertEqual(word_dom.word_run_size(doc, run_element, paragraph_element), 14.0)
        self.assertEqual(word_dom.word_style_body_paragraphs(doc), [paragraph_element])
        self.assertIsNone(word_dom.word_style_body_paragraphs(doc, "Gone"))



class DefaultRunSizeTests(WordDomCase):
    """word_run_size when nothing states a size."""

    def test_an_unsized_run_shows_the_ten_point_schema_default(self) -> None:
        doc = self.document(p("Plain"))
        paragraph_element = word_dom.word_body_paragraphs(doc)[0]
        run_element = word_dom.word_paragraph_runs(paragraph_element)[0]
        self.assertEqual(word_dom.word_run_size(doc, run_element, paragraph_element), 10.0)
        sized = self.document(p("Sized", rpr='<w:sz w:val="21"/>'))
        paragraph_element = word_dom.word_body_paragraphs(sized)[0]
        run_element = word_dom.word_paragraph_runs(paragraph_element)[0]
        self.assertEqual(word_dom.word_run_size(sized, run_element, paragraph_element), 10.5)


class HiddenRunTests(WordDomCase):
    """Text is found, and its formatting read, in the runs the page shows."""

    def test_a_hidden_copy_is_not_an_occurrence(self) -> None:
        doc = self.document(
            p("Secret", rpr='<w:vanish/><w:color w:val="FF0000"/>')
            + p("Title", rpr="<w:vanish/><w:b/>")
            + p("Title")
        )
        self.assertFalse(self.check(doc, "word_text_color", text="Secret", expected_color="FF0000"))
        self.assertFalse(self.check(doc, "word_text_format", text="Title", format="bold"))
        self.assertTrue(self.check(doc, "word_text_format", text="Title", format="bold", expected_state=False))

    def test_a_hidden_run_does_not_split_a_phrase(self) -> None:
        runs = (
            '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Hel</w:t></w:r>'
            '<w:r><w:rPr><w:vanish/></w:rPr><w:t>XYZ</w:t></w:r>'
            '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>lo world</w:t></w:r>'
        )
        doc = self.document(p(runs=runs))
        self.assertTrue(self.check(doc, "word_text_font_size", text="Hello", expected_size=12))
        self.assertFalse(self.check(doc, "word_text_font_size", text="XYZ", expected_size=10))

    def test_a_hidden_run_does_not_answer_for_its_paragraph(self) -> None:
        hidden_style = styles(
            '<w:style w:type="character" w:styleId="Note"><w:name w:val="Note"/><w:rPr><w:vanish/></w:rPr></w:style>'
        )
        runs = '<w:r><w:rPr><w:rStyle w:val="Note"/></w:rPr><w:t>note</w:t></w:r>'
        doc = self.document(p("Heading text", rpr='<w:b/><w:sz w:val="28"/>', runs=runs), styles=hidden_style)
        self.assertTrue(self.check(doc, "word_paragraph_bold", text="Heading text"))
        self.assertTrue(self.check(doc, "word_paragraph_font_size", text="Heading text", expected_size=14))

    def test_the_hidden_text_rule_still_reads_hidden_runs(self) -> None:
        doc = self.document(p("Secret", rpr="<w:vanish/>") + p("Shown"))
        self.assertTrue(self.check(doc, "word_text_hidden", text="Secret"))
        self.assertFalse(self.check(doc, "word_text_hidden", text="Secret", expected_hidden=False))
        self.assertTrue(self.check(doc, "word_text_hidden", text="Shown", expected_hidden=False))


class RunCharacterTests(WordDomCase):
    def test_a_non_breaking_hyphen_reads_as_a_hyphen(self) -> None:
        runs = '<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>e</w:t><w:noBreakHyphen/><w:t>mail</w:t></w:r>'
        doc = self.document(p(runs=runs))
        self.assertTrue(self.check(doc, "word_text_font_size", text="e-mail", expected_size=14))
        self.assertTrue(self.check(doc, "word_paragraph_contains_text", expected_text="e-mail"))

    def test_a_symbol_shows_its_character_and_a_soft_hyphen_nothing(self) -> None:
        runs = (
            '<w:r><w:t>A</w:t><w:sym w:font="Wingdings" w:char="F04A"/><w:t>B</w:t></w:r>'
            '<w:r><w:t>co</w:t><w:softHyphen/><w:t>operate</w:t></w:r>'
        )
        paragraph_element = fragment(p(runs=runs)).find(f"{{{W}}}p")
        self.assertEqual(word_dom.word_paragraph_text(paragraph_element), "A\uf04aBcooperate")
        self.assertEqual(
            [word_dom.word_run_display_text(run) for run in word_dom.word_paragraph_runs(paragraph_element)],
            ["A\uf04aB", "cooperate"],
        )

    def test_a_symbol_is_drawn_in_its_own_font(self) -> None:
        symbol = '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>'
        doc = self.document(p("Agree", rpr='<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>', runs=symbol))
        self.assertTrue(self.check(doc, "word_paragraph_font", text="Agree", expected_font="Arial"))
        self.assertFalse(self.check(doc, "word_paragraph_font", text="Agree", expected_font="Calibri"))


class ComplexScriptSizeTests(WordDomCase):
    def test_a_complex_script_run_shows_its_complex_script_size(self) -> None:
        doc = self.document(
            p("مرحبا", rpr='<w:rtl/><w:sz w:val="20"/><w:szCs w:val="28"/>')
            + p("سلام", rpr='<w:sz w:val="20"/>')
            + p("Latin", rpr='<w:sz w:val="20"/><w:szCs w:val="28"/>')
        )
        self.assertTrue(self.check(doc, "word_text_font_size", text="مرحبا", expected_size=14))
        self.assertFalse(self.check(doc, "word_text_font_size", text="مرحبا", expected_size=10))
        self.assertTrue(self.check(doc, "word_text_font_size", text="Latin", expected_size=10))
        for comparison in ("equals", "not_equals"):
            with self.subTest(comparison=comparison):
                self.assertFalse(
                    self.check(doc, "word_text_font_size", text="سلام", expected_size=10, size_comparison=comparison)
                )


class RubyTests(WordDomCase):
    RUBY = (
        '<w:r><w:ruby><w:rubyPr><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="28"/>'
        '<w:lid w:val="zh-CN"/></w:rubyPr><w:rt><w:r><w:rPr><w:sz w:val="10"/></w:rPr><w:t>zhong</w:t></w:r></w:rt>'
        '<w:rubyBase><w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>中</w:t></w:r></w:rubyBase></w:ruby></w:r>'
        '<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>国</w:t></w:r>'
    )

    def test_the_base_text_carries_the_ruby_and_the_guide_is_not_text(self) -> None:
        doc = self.document(p(runs=self.RUBY))
        self.assertTrue(self.check(doc, "word_text_font_size", text="中国", expected_size=14))
        self.assertFalse(self.check(doc, "word_text_font_size", text="zhong", expected_size=5))
        paragraph_element = word_dom.word_body_paragraphs(doc)[0]
        self.assertEqual(
            [word_dom.word_run_display_text(run) for run in word_dom.word_paragraph_runs(paragraph_element)],
            ["中", "国"],
        )


class ShownBackgroundTests(WordDomCase):
    def shading(self, **attributes: str) -> ET.Element:
        doc = self.document(p("x"))
        return doc.xml("word/document.xml").makeelement(
            f"{{{W}}}shd", {f"{{{W}}}{name}": value for name, value in attributes.items()}
        )

    def test_an_automatic_pattern_colour_paints_black(self) -> None:
        doc = self.document(p("x"))
        cases = {
            ("pct20", "auto", "auto"): ["000000"],
            ("solid", "auto", "FFFF00"): ["000000"],
            ("pct20", "auto", "FFFF00"): ["FFFF00", "000000"],
            ("clear", "auto", "auto"): [],
            ("clear", "FF0000", "FFFF00"): ["FFFF00"],
            ("nil", "auto", "FFFF00"): [],
        }
        for (val, color, fill), painted in cases.items():
            with self.subTest(val=val, color=color, fill=fill):
                shading = self.shading(val=val, color=color, fill=fill)
                self.assertEqual(word_dom.word_shading_colors(doc, shading), painted)

    def test_a_percentage_pattern_shows_its_colours_mixed(self) -> None:
        doc = self.document(p("x"))
        self.assertEqual(word_dom.word_shading_over(doc, self.shading(val="pct20", color="auto", fill="auto"), "FFFFFF"), ["CCCCCC"])
        self.assertEqual(word_dom.word_shading_over(doc, self.shading(val="clear", fill="auto"), "203864"), ["203864"])
        self.assertEqual(word_dom.word_shading_over(doc, self.shading(val="nil", fill="FFFF00"), "FFFFFF"), ["FFFFFF"])
        self.assertEqual(
            word_dom.word_shading_over(doc, self.shading(val="horzStripe", color="000000", fill="FFFFFF"), "FFFFFF"),
            ["FFFFFF", "000000"],
        )

    def test_automatic_text_shows_white_only_on_a_clearly_dark_background(self) -> None:
        for background, shown in {
            "000000": "FFFFFF",
            "1F3864": "FFFFFF",
            "4472C4": "FFFFFF",
            "FFFFFF": "000000",
            "D9D9D9": "000000",
            "FFFF00": "000000",
            "808080": None,
            "00FF00": None,
            "auto": None,
        }.items():
            with self.subTest(background=background):
                self.assertEqual(word_dom.word_automatic_text_color(background), shown)


class TableStyleToggleTests(WordDomCase):
    STYLES = styles(
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
        '<w:style w:type="table" w:styleId="Bolded"><w:name w:val="Bolded"/><w:rPr><w:b/></w:rPr></w:style>'
    )

    def test_a_table_style_toggle_beside_a_styled_one_cannot_be_told(self) -> None:
        doc = self.document(
            tbl(row(cell("Strong cell", rpr='<w:rStyle w:val="Strong"/>'), cell("Plain cell")), tblpr='<w:tblStyle w:val="Bolded"/>')
            + p("Strong body", rpr='<w:rStyle w:val="Strong"/>'),
            styles=self.STYLES,
        )
        paragraphs = {word_dom.word_paragraph_text(item): item for item in word_dom.word_body_paragraphs(doc)}

        def toggle(text: str) -> bool | None:
            paragraph_element = paragraphs[text]
            return word_dom.word_run_toggle(doc, word_dom.word_paragraph_runs(paragraph_element)[0], "b", paragraph_element)

        self.assertIsNone(toggle("Strong cell"))
        self.assertIs(toggle("Plain cell"), True)
        self.assertIs(toggle("Strong body"), True)


class NestedCellPositionTests(WordDomCase):
    def test_a_nested_cells_paragraph_lists_every_cell_it_sits_in(self) -> None:
        doc = self.document(tbl(row(f"<w:tc>{tbl(row(cell('Inner')))}{p()}</w:tc>")) + p("Outside"))
        paragraphs = {word_dom.word_paragraph_text(item): item for item in word_dom.word_body_paragraphs(doc)}
        positions = word_dom.word_paragraph_cell_positions(doc, paragraphs["Inner"])
        self.assertEqual(len(positions), 2)
        self.assertIs(word_dom.word_paragraph_cell_position(doc, paragraphs["Inner"]), positions[-1])
        self.assertEqual(word_dom.word_paragraph_cell_positions(doc, paragraphs["Outside"]), ())


class OnOffSpellingTests(WordDomCase):
    def test_a_switch_is_read_as_word_and_libreoffice_both_read_it(self) -> None:
        from officerl_rules.engine import ScoreContext, evaluate_rule
        from officerl_rules.ooxml import UnreadableValue

        root = self.document(p("x")).xml("word/document.xml")

        def bold(value: str | None) -> ET.Element:
            attributes = {} if value is None else {f"{{{W}}}val": value}
            return root.makeelement(f"{{{W}}}b", attributes)

        self.assertFalse(word_dom.word_property_on(None))
        for value, shown in ((None, True), ("True", True), ("on", True), ("1", True), ("0", False), ("OFF", False), ("false", False)):
            with self.subTest(value=value):
                self.assertIs(word_dom.word_property_on(bold(value)), shown)
        for value in ("TRUE", " true", "yes", "none"):
            with self.subTest(value=value), self.assertRaises(UnreadableValue):
                word_dom.word_property_on(bold(value))
        doc = self.document(p("Loud", rpr='<w:b w:val="TRUE"/>'))
        for state in (True, False):
            rule = RuleDefinition(
                "word_text_format", {"text": "Loud", "format": "bold", "expected_state": state}, id="test", error_message="test"
            )
            result = evaluate_rule("Word", doc, rule, ScoreContext(self._temporary.name, {}))
            self.assertFalse(result.passed)
            self.assertEqual(result.error_code, "unreadable")


if __name__ == "__main__":
    unittest.main()


class VmlShapeTypeGeometryTests(unittest.TestCase):
    V = "urn:schemas-microsoft-com:vml"
    O = "urn:schemas-microsoft-com:office:office"

    def pict(self, body: str) -> ET.Element:
        return ET.fromstring(f'<w:pict xmlns:w="{W}" xmlns:v="{self.V}" xmlns:o="{self.O}">{body}</w:pict>')

    def test_a_shape_of_a_rounded_rectangle_type_is_a_rounded_rectangle(self) -> None:
        defined = self.pict(
            '<v:shapetype id="_x0000_t2" o:spt="2" coordsize="21600,21600"/>'
            '<v:shape type="#_x0000_t2" style="width:100pt;height:50pt"/>'
        )
        named_only = self.pict('<v:shape type="#_x0000_t2" style="width:100pt;height:50pt"/>')
        own_spt = self.pict('<v:shape o:spt="3" style="width:100pt;height:50pt"/>')
        text_box = self.pict('<v:shape type="#_x0000_t202" style="width:100pt;height:50pt"/>')
        self.assertEqual(word_dom.word_drawing_geometries(defined), {"roundrect"})
        self.assertEqual(word_dom.word_drawing_geometries(named_only), {"roundrect"})
        self.assertEqual(word_dom.word_drawing_geometries(own_spt), {"ellipse"})
        self.assertEqual(word_dom.word_drawing_geometries(text_box), set())
        self.assertTrue(word_dom.word_drawing_shape_matches(defined, "roundRect"))


class HiddenFieldCodeTests(WordDomCase):
    BEGIN = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    INSTRUCTION = "<w:r><w:instrText>PAGE</w:instrText></w:r>"
    SEPARATE = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    RESULT = "<w:r><w:t>1</w:t></w:r>"
    END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

    @staticmethod
    def hidden(run: str, properties: str = "<w:vanish/>") -> str:
        return run.replace("<w:r>", f"<w:r><w:rPr>{properties}</w:rPr>")

    def codes(self, runs: str, doc: OpenXmlPackage | None = None) -> list[str]:
        return word_dom.word_element_field_code_list(fragment(f"<w:p>{runs}</w:p>"), doc)

    def test_a_field_whose_instruction_and_result_are_hidden_is_no_field(self) -> None:
        h = self.hidden
        self.assertEqual(self.codes(h(self.BEGIN + self.INSTRUCTION + self.SEPARATE + self.RESULT + self.END)), [])
        self.assertEqual(self.codes(h(self.BEGIN) + h(self.INSTRUCTION) + self.END), [])
        self.assertEqual(self.codes(self.BEGIN + h(self.INSTRUCTION) + self.SEPARATE + h(self.RESULT) + self.END), [])
        # Hidden begin or end characters alone hide nothing Word draws.
        self.assertEqual(self.codes(h(self.BEGIN) + self.INSTRUCTION + self.SEPARATE + self.RESULT + h(self.END)), ["PAGE"])

    def test_a_page_field_prints_in_the_formatting_of_its_instruction(self) -> None:
        # LibreOffice prints a field as its instruction is formatted, and Word the page number it
        # computes as the field code is, so a hidden instruction hides the number in both and a
        # hidden cached result alone hides nothing.
        h = self.hidden
        self.assertEqual(self.codes(self.BEGIN + h(self.INSTRUCTION) + self.SEPARATE + self.RESULT + self.END), [])
        self.assertEqual(self.codes(self.BEGIN + self.INSTRUCTION + self.SEPARATE + h(self.RESULT) + self.END), ["PAGE"])
        # Only the run the instruction starts in decides.
        split = "<w:r><w:instrText>PA</w:instrText></w:r><w:r><w:instrText>GE</w:instrText></w:r>"
        first, second = split.split("</w:r>", 1)
        self.assertEqual(self.codes(self.BEGIN + h(first + "</w:r>") + second + self.SEPARATE + self.RESULT + self.END), [])
        self.assertEqual(self.codes(self.BEGIN + first + "</w:r>" + h(second) + self.SEPARATE + self.RESULT + self.END), ["PAGE"])

    def test_a_field_word_shows_the_cached_result_of_is_disputed_where_one_part_is_hidden(self) -> None:
        # With MERGEFORMAT Word keeps the result's formatting, and a REF it does not recompute shows
        # its result as cached, while LibreOffice still prints the instruction's formatting: what is
        # printed depends on the application, so a rule asking that the field be there leaves it out.
        h = self.hidden
        merge = "<w:r><w:instrText>PAGE \\* MERGEFORMAT</w:instrText></w:r>"
        reference = "<w:r><w:instrText>REF Total \\h</w:instrText></w:r>"
        for instruction in (merge, reference):
            for runs in (
                self.BEGIN + h(instruction) + self.SEPARATE + self.RESULT + self.END,
                self.BEGIN + instruction + self.SEPARATE + h(self.RESULT) + self.END,
            ):
                with self.subTest(runs=runs):
                    root = fragment(f"<w:p>{runs}</w:p>")
                    self.assertEqual(len(word_dom.word_element_field_code_list(root)), 1)
                    self.assertEqual(word_dom.word_element_field_code_list(root, disputed=False), [])
        both = fragment(f"<w:p>{self.BEGIN + h(merge) + self.SEPARATE + h(self.RESULT) + self.END}</w:p>")
        self.assertEqual(word_dom.word_element_field_code_list(both), [])

    def test_a_field_hidden_through_its_run_style_is_no_field(self) -> None:
        doc = self.document(
            p(runs=self.hidden(self.BEGIN + self.INSTRUCTION + self.END, '<w:rStyle w:val="Secret"/>')),
            styles=styles('<w:style w:type="character" w:styleId="Secret"><w:name w:val="Secret"/><w:rPr><w:vanish/></w:rPr></w:style>'),
        )
        body = doc.word_document()
        self.assertEqual(word_dom.word_element_field_code_list(body, doc), [])
        self.assertEqual(word_dom.word_element_field_code_list(body), ["PAGE"])


class ChineseNormalStyleIdTests(WordDomCase):
    STYLES = styles(
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="A"><w:name w:val="重点A"/><w:basedOn w:val="a"/></w:style>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
    )

    def test_normal_is_found_by_its_name_not_by_the_id_a(self) -> None:
        doc = self.document(p("重点内容", ppr='<w:pStyle w:val="A"/>') + p("正文内容"), styles=self.STYLES)
        for name in ("Normal", "正文", "normal"):
            with self.subTest(name=name):
                style = word_dom.word_style_matching(doc, "paragraph", name)
                self.assertEqual(style.get(f"{{{W}}}styleId"), "a")
        self.assertFalse(self.check(doc, "word_paragraph_style", text="重点内容", expected_style="Normal"))
        self.assertFalse(self.check(doc, "word_paragraph_style", text="重点内容", expected_style="正文"))
        self.assertTrue(self.check(doc, "word_paragraph_style", text="重点内容", expected_style="重点A"))
        self.assertTrue(self.check(doc, "word_paragraph_style", text="正文内容", expected_style="正文"))


class EnclosedNumberFormatTests(unittest.TestCase):
    def test_formats_match_over_the_numbers_either_renders(self) -> None:
        self.assertTrue(word_dom.word_number_formats_match("decimalEnclosedCircle", "decimalEnclosedCircleChinese"))
        self.assertTrue(word_dom.word_number_formats_match("chineseCounting", "chineseCountingThousand"))
        self.assertFalse(word_dom.word_number_formats_match("decimalEnclosedCircle", "decimal"))
        self.assertFalse(word_dom.word_number_formats_match("decimalEnclosedCircle", "ideographEnclosedCircle"))
        # Only one renders 10 to 99, so they do not number a list alike.
        self.assertFalse(word_dom.word_number_formats_match("ideographDigital", "chineseCounting"))
        self.assertFalse(word_dom.word_number_formats_match("bullet", "none"))


class IsoTextDirectionTests(unittest.TestCase):
    def test_the_iso_spellings_read_as_the_directions_they_stand_for(self) -> None:
        for value, direction in (
            ("tb", "horizontal"), ("tbV", "horizontal"), ("rl", "vertical"),
            ("rlV", "vertical"), ("lr", "vertical"), ("lrV", "vertical"),
        ):
            with self.subTest(value=value):
                self.assertEqual(word_dom.word_text_direction_key(value), direction)
                self.assertEqual(word_dom.word_shown_text_direction(value), direction)


class TableBreakPageTests(WordDomCase):
    """LibreOffice saves a page break before a table as a break-only paragraph and "page break before" on its first cell."""

    BREAK = p(runs='<w:r><w:br w:type="page"/></w:r>')

    def test_the_two_breaks_start_one_page(self) -> None:
        before = '<w:pageBreakBefore/>'
        table = tbl(row(cell("Milestone", ppr=before), cell("Date")))
        for opening in (table, p("Schedule", ppr=before)):
            with self.subTest(opening=opening):
                doc = self.document(p("Overview") + self.BREAK + opening + p("Notes"))
                pages = [[word_dom.word_paragraph_text(item) for item in page] for page in word_dom.word_paragraph_pages(doc)]
                self.assertEqual(len(pages), 2)
                self.assertEqual(pages[0], ["Overview"])
                self.assertEqual(pages[1][-1], "Notes")
        doc = self.document(p("Overview") + table + p("Notes"))
        self.assertEqual(len(word_dom.word_paragraph_pages(doc)), 2)
        doc = self.document(p("Overview") + self.BREAK + p("Gap") + table)
        self.assertEqual(len(word_dom.word_paragraph_pages(doc)), 3)


class SharedCharacterFontSlotTests(WordDomCase):
    FONTS = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体" w:hint="eastAsia"/>'

    def test_the_hint_moves_only_characters_shared_between_scripts(self) -> None:
        self.assertEqual(word_dom.word_character_font_slot("’", True), "eastAsia")
        self.assertEqual(word_dom.word_character_font_slot("’"), "hAnsi")
        self.assertEqual(word_dom.word_character_font_slot("é", True), "hAnsi")
        self.assertEqual(word_dom.word_text_font_slots("COACH’S NOTE", True), {"ascii"})
        self.assertEqual(word_dom.word_text_font_slots("“智慧城市”", True), {"eastAsia"})
        self.assertEqual(word_dom.word_text_font_slots("——", True), {"eastAsia"})

    def test_an_english_phrase_with_a_curly_quote_is_asked_its_latin_font(self) -> None:
        rpr = f"<w:rPr>{self.FONTS}</w:rPr>"
        one_run = p(runs=f"<w:r>{rpr}<w:t>COACH’S NOTE</w:t></w:r>")
        split = p(runs=f"<w:r>{rpr}<w:t>COACH</w:t></w:r><w:r>{rpr}<w:t>’</w:t></w:r><w:r>{rpr}<w:t>S NOTE</w:t></w:r>")
        for body in (one_run, split):
            with self.subTest(body=body):
                doc = self.document(body)
                self.assertTrue(self.check(doc, "word_text_font", text="COACH’S NOTE", expected_font="Arial"))
                self.assertFalse(self.check(doc, "word_text_font", text="COACH’S NOTE", expected_font="宋体"))
        chinese = self.document(p(runs=f"<w:r>{rpr}<w:t>“智慧城市”建设方案</w:t></w:r>"))
        self.assertTrue(self.check(chinese, "word_text_font", text="“智慧城市”建设方案", expected_font="宋体"))


class DrawnRunTests(WordDomCase):
    """A seed guard sees through letters nobody sees: hidden, 1 pt, or white on the white page."""

    def drawn(self, doc: OpenXmlPackage) -> list[bool]:
        test = word_dom.word_run_drawn_test(doc)
        return [
            test(run, paragraph)
            for paragraph in word_dom.word_body_paragraphs(doc)
            for run in word_dom.word_paragraph_runs(paragraph)
        ]

    def test_tiny_hidden_and_white_runs_draw_nothing(self) -> None:
        doc = self.document(
            p("seen")
            + p("speck", rpr='<w:sz w:val="2"/>')
            + p("hidden", rpr="<w:vanish/>")
            + p("white", rpr='<w:color w:val="FFFFFF"/>')
            + p("nearly", rpr='<w:color w:val="F4F4F4"/>')
            + p("grey", rpr='<w:color w:val="D9D9D9"/>')
        )
        self.assertEqual(self.drawn(doc), [True, False, False, False, False, True])

    def test_white_text_shows_on_whatever_is_behind_it(self) -> None:
        white = '<w:color w:val="FFFFFF"/>'
        cases = {
            "highlight": p("x", rpr=white + '<w:highlight w:val="darkBlue"/>'),
            "run shading": p("x", rpr=white + '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>'),
            "paragraph shading": p("x", ppr='<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>', rpr=white),
            "cell shading": tbl(row(cell("x", tcpr='<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>', rpr=white))),
            "shadow": p("x", rpr=white + "<w:shadow/>"),
        }
        for name, body in cases.items():
            with self.subTest(name):
                self.assertEqual(self.drawn(self.document(body)), [True])
        dark_page = self.document(
            p("x", rpr=white),
            settings=f'<w:settings xmlns:w="{W}"><w:displayBackgroundShape/></w:settings>',
        )
        with zipfile.ZipFile(dark_page.filename) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        parts["word/document.xml"] = parts["word/document.xml"].replace(
            b"<w:body>", b'<w:background w:color="1F3864"/><w:body>'
        )
        path = Path(self._temporary.name) / "dark_page.docx"
        with zipfile.ZipFile(path, "w") as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        self.assertEqual(self.drawn(OpenXmlPackage(path)), [True])
        white_table_cell = tbl(row(cell("x", tcpr='<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>', rpr=white)))
        self.assertEqual(self.drawn(self.document(white_table_cell)), [False])


    def test_text_segments_carry_what_each_run_draws(self) -> None:
        doc = self.document(p(runs='<w:r><w:t>Joint Se</w:t></w:r><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>x</w:t></w:r><w:r><w:t>curity</w:t></w:r>'))
        body = doc.word_document()[0]
        self.assertEqual(
            [segments for _paragraph, segments in word_dom.word_element_text_segments(body, doc)],
            [[("jointse", True), ("x", False), ("curity", True)]],
        )


class ListingTextTests(WordDomCase):
    """Text is a listing's only inside a listing field's result or a listing style."""

    TOC_LINK = '<w:hyperlink w:anchor="_Toc900001"><w:r><w:t>Shared History</w:t></w:r></w:hyperlink>'

    def toc_field(self, entries: str) -> str:
        return (
            p(runs='<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>'
              '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + entries)
            + p(runs='<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        )

    def test_a_bare_toc_link_is_not_a_listing(self) -> None:
        doc = self.document(p(runs=self.TOC_LINK) + p("Body"))
        self.assertIn("Shared History", word_dom.word_paragraph_search_texts(doc))
        listed = self.document(self.toc_field(self.TOC_LINK) + p("Shared History") + p("Body"))
        self.assertEqual([text for text in word_dom.word_paragraph_search_texts(listed) if "Shared" in text], ["Shared History"])

    def test_a_seed_heading_made_listing_text_still_counts_as_its_place(self) -> None:
        from officerl_rules.rules_common import seed_in_view

        seed = self.document(p("Intro") + p("Shared History") + p("Body"))
        copy = p("Shared History", rpr='<w:b/><w:color w:val="FFFFFF"/><w:sz w:val="2"/>')
        wrapped = self.document(p("Intro") + self.toc_field("<w:r><w:t>Shared History</w:t></w:r>") + p("Body") + copy)
        linked = self.document(p("Intro") + p(runs=self.TOC_LINK) + p("Body") + copy)
        added_toc = self.document(
            self.toc_field("<w:r><w:t>Shared History\t2</w:t></w:r>") + p("Intro") + p("Shared History") + p("Body")
        )
        with seed_in_view(lambda: seed):
            self.assertTrue(word_dom.word_paragraph_text_outgrows_seed(wrapped, "Shared History"))
            self.assertTrue(word_dom.word_paragraph_text_outgrows_seed(linked, "Shared History"))
            self.assertFalse(word_dom.word_paragraph_text_outgrows_seed(added_toc, "Shared History"))
            self.assertFalse(word_dom.word_paragraph_text_outgrows_seed(seed, "Shared History"))


class RepeatedTextBoxTests(WordDomCase):
    """LibreOffice's shape and text frame over one place, holding the same text, is one place."""

    V = "urn:schemas-microsoft-com:vml"

    def group(self, second_text: str = "EDITOR'S NOTE", second_top: str = "0") -> str:
        def shape(text: str, top: str) -> str:
            return (
                f'<v:shape style="position:absolute;left:0;top:{top};width:8000;height:2000">'
                f"<v:textbox><w:txbxContent>{p(text)}</w:txbxContent></v:textbox></v:shape>"
            )

        return p(
            runs=f'<w:r><w:pict><v:group xmlns:v="{self.V}" coordsize="8000,2000">'
            + shape("EDITOR'S NOTE", "0")
            + shape(second_text, second_top)
            + "</v:group></w:pict></w:r>"
        )

    def test_the_repeat_counts_once(self) -> None:
        from officerl_rules.rules_common import seed_in_view

        seed = self.document(p("Intro") + p(runs="<w:r><w:t>EDITOR'S NOTE</w:t></w:r>"))
        resaved = self.document(p("Intro") + self.group())
        moved_copy = self.document(p("Intro") + self.group(second_top="3000"))
        with seed_in_view(lambda: seed):
            self.assertFalse(word_dom.word_paragraph_text_outgrows_seed(resaved, "EDITOR'S NOTE"))
            self.assertTrue(word_dom.word_paragraph_text_outgrows_seed(moved_copy, "EDITOR'S NOTE"))

    def test_a_drawingml_group_repeating_the_box_a_hair_off_counts_once(self) -> None:
        from officerl_rules.rules_common import seed_in_view

        wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
        wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        a = "http://schemas.openxmlformats.org/drawingml/2006/main"

        def member(y: int) -> str:
            return (
                f'<wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="{y}"/><a:ext cx="5348520" cy="1297800"/></a:xfrm></wps:spPr>'
                f"<wps:txbx><w:txbxContent>{p('EDITOR&apos;S NOTE')}</w:txbxContent></wps:txbx></wps:wsp>"
            )

        def group(second_y: int) -> str:
            return p(
                runs=f'<w:r><w:drawing><wpg:wgp xmlns:wpg="{wpg}" xmlns:wps="{wps}" xmlns:a="{a}">'
                + member(0)
                + member(second_y)
                + "</wpg:wgp></w:drawing></w:r>"
            )

        seed = self.document(p("Intro") + p(runs="<w:r><w:t>EDITOR'S NOTE</w:t></w:r>"))
        with seed_in_view(lambda: seed):
            self.assertFalse(word_dom.word_paragraph_text_outgrows_seed(self.document(p("Intro") + group(720)), "EDITOR'S NOTE"))
            self.assertTrue(word_dom.word_paragraph_text_outgrows_seed(self.document(p("Intro") + group(1500000)), "EDITOR'S NOTE"))


class ParagraphIndexGuardTests(WordDomCase):
    """A paragraph put in front of the seed's paragraph at an index does not take its place."""

    def test_an_inserted_paragraph_leaves_the_index_unsettled(self) -> None:
        from officerl_rules.rules_common import seed_in_view

        seed = self.document(p("Title") + p("Dear pilot,") + p("Body"))
        decoy = self.document(p("Title") + p("Pilot", rpr='<w:color w:val="FFFFFF"/><w:sz w:val="2"/>') + p("Dear pilot,") + p("Body"))
        edited = self.document(p("Title") + p("Dear Pilot,") + p("Body"))
        appended = self.document(p("Title") + p("Dear pilot,") + p("Body") + p("P.S."))
        with seed_in_view(lambda: seed):
            self.assertIsNone(word_dom.word_paragraph_by_index(decoy, 2))
            self.assertEqual(word_dom.word_paragraph_text(word_dom.word_paragraph_by_index(edited, 2)), "Dear Pilot,")
            self.assertEqual(word_dom.word_paragraph_text(word_dom.word_paragraph_by_index(appended, 4)), "P.S.")
        self.assertEqual(word_dom.word_paragraph_text(word_dom.word_paragraph_by_index(decoy, 2)), "Pilot")


class TextBoxBreakTests(WordDomCase):
    """A page break in a text box breaks no page of the body."""

    def test_a_text_box_break_is_not_the_anchor_paragraphs(self) -> None:
        box = (
            '<w:r><w:drawing><wp:anchor><wp:extent cx="720000" cy="360000"/><wp:docPr id="3" name="Box"/>'
            '<a:graphic><a:graphicData><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>Title</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>'
            "</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
        )
        doc = self.document(p("Intro") + p("Last", runs=box))
        anchor = word_dom.word_body_flow_paragraphs(doc)[-1]
        self.assertEqual(word_dom.word_paragraph_breaks(anchor, "page"), [])
        self.assertEqual(word_dom.word_paragraph_page_break_sides(anchor), (False, False))
        self.assertEqual(len(word_dom.word_paragraph_pages(doc)), 1)


class DrawnHeaderRunTests(WordDomCase):
    def test_a_speck_in_a_footer_draws_nothing(self) -> None:
        doc = self.footer_document(p("Page", rpr='<w:sz w:val="2"/>') + p("Footer", rpr='<w:color w:val="FFFFFF"/>') + p("Shown"))
        root = doc.xml("word/footer1.xml")
        test = word_dom.word_run_drawn_test(doc)
        paragraphs = list(root.iter(f"{{{W}}}p"))
        self.assertEqual(
            [test(run, paragraph) for paragraph in paragraphs for run in word_dom.word_paragraph_runs(paragraph)],
            [False, False, True],
        )
