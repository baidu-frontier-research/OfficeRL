from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import page

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
IMAGE_REL = f"{R}/image"
NAMESPACES = f'xmlns:w="{W}" xmlns:r="{R}" xmlns:v="{V}" xmlns:a="{A}" xmlns:o="{O}"'


def paragraph(text: str, *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


FIRST_SECTION = """
<w:sectPr>
  <w:footerReference w:type="default" r:id="rId1"/>
  <w:type w:val="nextPage"/>
  <w:pgSz w:w="11907" w:h="16839"/>
  <w:pgMar w:top="1701" w:bottom="1701" w:left="1134" w:right="1134" w:header="720" w:footer="720" w:gutter="0"/>
  <w:pgNumType w:start="1" w:fmt="decimal"/>
  <w:cols w:num="1"/>
  <w:docGrid w:type="lines" w:linePitch="360"/>
  <w:vAlign w:val="center"/>
  <w:pgBorders><w:bottom w:val="single" w:sz="8" w:color="FF0000" w:shadow="1"/></w:pgBorders>
</w:sectPr>
"""

FINAL_SECTION = """
<w:sectPr>
  <w:type w:val="oddPage"/>
  <w:pgSz w:w="16839" w:h="11907" w:orient="landscape"/>
  <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720" w:gutter="567"/>
  <w:pgNumType w:start="5" w:fmt="lowerRoman"/>
  <w:cols w:num="2" w:sep="1" w:equalWidth="1" w:space="720"/>
  <w:lnNumType w:countBy="5"/>
  <w:docGrid w:type="lines" w:linePitch="300"/>
  <w:vAlign w:val="top"/>
  <w:textDirection w:val="tbRl"/>
</w:sectPr>
"""

SETTINGS = f"""<w:settings {NAMESPACES}>
  <w:mirrorMargins/>
  <w:displayBackgroundShape/>
  <w:drawingGridHorizontalSpacing w:val="240"/>
</w:settings>"""

FOOTER = f"""<w:ftr {NAMESPACES}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>
  <w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText> PAGE </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p></w:ftr>"""


class PageRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        settings: str | None = SETTINGS,
        footer: str | None = FOOTER,
        footer2: str | None = None,
        styles: str | None = None,
        pages: int = 7,
        background: str = '<w:background w:color="FFFF00"><v:background><v:fill r:id="rIdBg" type="pattern" o:title="Hatch" color2="FF0000"/></v:background></w:background>',
        images: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}>{background}<w:body>{body}</w:body></w:document>",
            )
            relationships = [
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
            ]
            if footer2 is not None:
                relationships.append(
                    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>'
                )
            images = {"rIdBg": "media/image1.png"} if images is None else images
            for rid, target in images.items():
                relationships.append(
                    f'<Relationship Id="{rid}" Type="{IMAGE_REL}" Target="{target}"/>'
                )
                archive.writestr(f"word/{target}", b"\x89PNG\r\n\x1a\n")
            if settings is not None:
                relationships.append(f'<Relationship Id="rIdSettings" Type="{R}/settings" Target="settings.xml"/>')
            if styles is not None:
                relationships.append(f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>')
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(relationships)
                + "</Relationships>",
            )
            archive.writestr(
                "docProps/app.xml",
                f'<Properties xmlns="{EP}"><Pages>{pages}</Pages></Properties>',
            )
            if settings is not None:
                archive.writestr("word/settings.xml", settings)
            if footer is not None:
                archive.writestr("word/footer1.xml", footer)
            if footer2 is not None:
                archive.writestr("word/footer2.xml", footer2)
            if styles is not None:
                archive.writestr("word/styles.xml", styles)
        return OpenXmlPackage(path)

    def standard_document(self) -> OpenXmlPackage:
        body = (
            paragraph("Cover", properties=FIRST_SECTION)
            + paragraph(
                "Appendix",
                runs='<w:r><a:bodyPr vert="vert"/></w:r>',
            )
            + FINAL_SECTION
        )
        return self.document(body)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in page.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SectionLayoutTests(PageRuleCase):
    def test_section_selection_margin_orientation_and_start(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_page_margin", section_index=1, side="top", expected=3, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_page_margin", text="appendix", side="left", expected=72, unit="points"))
        self.assertTrue(self.check(doc, "word_page_margin", section_index=-1, side="gutter", expected=1, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_mirror_margins"))
        self.assertTrue(self.check(doc, "word_section_count", expected_count=2))
        self.assertTrue(self.check(doc, "word_section_orientation", section_index=1, expected_orientation="portrait"))
        self.assertTrue(self.check(doc, "word_section_orientation", text="Appendix", expected_orientation="landscape"))
        self.assertTrue(self.check(doc, "word_section_start", section_index=2, expected_type="oddPage"))
        self.assertFalse(self.check(doc, "word_section_start", section_index=2, expected_type="continuous"))

    def test_table_paragraph_selects_its_owning_section(self) -> None:
        table = '<w:tbl><w:tr><w:tc>' + paragraph("Table anchor") + "</w:tc></w:tr></w:tbl>"
        doc = self.document(table + paragraph("end", properties=FIRST_SECTION) + FINAL_SECTION)
        self.assertTrue(self.check(doc, "word_page_margin", text="Table anchor", side="top", expected=3, unit="centimeters"))


    def test_columns_line_numbering_and_grid(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_section_columns", text="Appendix", expected_count=2, separator=True, equal_width=True, spacing=720, spacing_unit="twips"))
        self.assertTrue(self.check(doc, "word_section_columns", section_index=1, expected_count=1))
        self.assertTrue(self.check(doc, "word_page_grid_lines", section_index=2, expected_lines=30, rounding="nearest"))
        self.assertTrue(self.check(doc, "word_page_grid_lines", section_index=2, expected_lines=30.1, rounding="one_decimal"))
        self.assertTrue(self.check(doc, "word_page_grid_lines", section_index=2, expected_lines=30, rounding="floor", grid_type="lines"))

    def test_column_width_in_characters(self) -> None:
        doc = self.document(
            paragraph("anchor")
            + '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/><w:pgMar w:left="1134" w:right="1134"/><w:cols w:equalWidth="0"><w:col w:w="3300"/></w:cols></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_columns", text="anchor", column_width=15, column_width_unit="characters"))

    def test_the_columns_negation_covers_every_selected_section(self) -> None:
        # Section 1 is a single column; section 2 (the Appendix) is two columns.
        doc = self.standard_document()
        # "No section is in columns" must fail: section 2 still has two columns,
        # even though section 1 does not.
        self.assertFalse(self.check(doc, "word_section_columns", expected_present=False))
        self.assertTrue(self.check(doc, "word_section_columns", expected_present=True))
        # A single selected section is still read on its own.
        self.assertTrue(self.check(doc, "word_section_columns", section_index=1, expected_present=False))
        self.assertTrue(self.check(doc, "word_section_columns", section_index=2, expected_present=True))


class NumberAndDimensionTests(PageRuleCase):
    def test_a_hyperlink_url_holding_page_is_not_a_page_field(self) -> None:
        # The field is a HYPERLINK whose target happens to contain "page"; it is
        # not the PAGE field, so the footer shows no page number.
        hyperlink_footer = (
            f"<w:ftr {NAMESPACES}><w:p>"
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://example.com/page" </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            "<w:r><w:t>link</w:t></w:r>"
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            "</w:p></w:ftr>"
        )
        section = '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>'
        doc = self.document(paragraph("body") + section, footer=hyperlink_footer)
        self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=False))
        self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=True))
        # A real PAGE field is still found.
        page_footer = (
            f"<w:ftr {NAMESPACES}><w:p>"
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            "</w:p></w:ftr>"
        )
        numbered = self.document(paragraph("body") + section, footer=page_footer)
        self.assertTrue(self.check(numbered, "word_footer_page_number", expected_present=True))
        self.assertFalse(self.check(numbered, "word_footer_page_number", expected_present=False))

    def test_section_and_footer_page_numbers(self) -> None:
        doc = self.standard_document()
        # Section 1 states a start of 1, which its first page shows anyway: no restart.
        self.assertTrue(self.check(doc, "word_section_page_number", section_index=1, start=1, format="decimal"))
        self.assertFalse(self.check(doc, "word_section_page_number", section_index=1, restart=True))
        self.assertTrue(self.check(doc, "word_section_page_number", section_index=-1, start=5, format="lowerRoman"))
        self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=True, alignment="center"))
        self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=False))

        star_footer = FOOTER.replace(
            "<w:fldChar w:fldCharType=\"begin\"/>",
            "<w:t>★</w:t><w:fldChar w:fldCharType=\"begin\"/>",
        ).replace(
            "<w:fldChar w:fldCharType=\"end\"/>",
            "<w:fldChar w:fldCharType=\"end\"/><w:t> ★</w:t>",
        )
        star_doc = self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=star_footer,
        )
        self.assertTrue(
            self.check(star_doc, "word_footer_page_number", decoration="star")
        )
        self.assertFalse(
            self.check(star_doc, "word_footer_page_number", decoration="triangle")
        )

    def test_missing_page_number_format_defaults_to_decimal(self) -> None:
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgNumType w:start="1"/><w:pgSz w:w="11907" w:h="16839"/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_page_number", format="decimal"))

    def test_first_footer_requires_title_page_and_default_is_inherited(self) -> None:
        no_page = f'<w:ftr {NAMESPACES}>{paragraph("cover")}</w:ftr>'
        first_section = paragraph("first", properties=FIRST_SECTION)
        dormant_first = '<w:sectPr><w:footerReference w:type="first" r:id="rId2"/><w:pgSz w:w="11907" w:h="16839"/></w:sectPr>'
        doc = self.document(first_section + paragraph("second") + dormant_first, footer2=no_page)
        self.assertFalse(self.check(doc, "word_footer_page_number", section_index=2, footer_reference_types=["first"], expected_present=False))
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=2, expected_present=True))

        active_first = '<w:sectPr><w:footerReference w:type="first" r:id="rId2"/><w:titlePg/><w:pgSz w:w="11907" w:h="16839"/></w:sectPr>'
        doc = self.document(first_section + paragraph("second") + active_first, footer2=no_page)
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=2, footer_reference_types=["first"], expected_present=False))

    def test_no_page_number_is_asked_of_every_footer_shown(self) -> None:
        # An empty first-page footer does not unnumber the pages the default footer still numbers.
        no_page = f'<w:ftr {NAMESPACES}>{paragraph("cover")}</w:ftr>'
        active_first = '<w:sectPr><w:footerReference w:type="first" r:id="rId2"/><w:titlePg/><w:pgSz w:w="11907" w:h="16839"/></w:sectPr>'
        doc = self.document(paragraph("first", properties=FIRST_SECTION) + paragraph("second") + active_first, footer2=no_page)
        self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=False))
        self.assertFalse(self.check(doc, "word_footer_page_number", section_index=2, footer_reference_types=["first", "default"], expected_present=False))
        self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=True))
        unnumbered = self.document(paragraph("body") + active_first.replace('w:type="first" r:id="rId2"', 'w:type="default" r:id="rId2"'), footer2=no_page)
        self.assertTrue(self.check(unnumbered, "word_footer_page_number", expected_present=False))

    def test_a_section_selector_reads_every_footer_the_section_shows(self) -> None:
        no_page = f'<w:ftr {NAMESPACES}>{paragraph("plain")}</w:ftr>'
        both = '<w:footerReference w:type="default" r:id="rId1"/><w:footerReference w:type="{kind}" r:id="rId2"/>'
        cases = {
            "first page": (both.format(kind="first") + "<w:titlePg/>", SETTINGS),
            "even pages": (both.format(kind="even"), f"<w:settings {NAMESPACES}><w:evenAndOddHeaders/></w:settings>"),
        }
        for case, (references, settings) in cases.items():
            with self.subTest(case=case):
                doc = self.document(
                    paragraph("body") + f"<w:sectPr>{references}</w:sectPr>",
                    settings=settings, footer=no_page, footer2=FOOTER,
                )
                for selector in ({"section_index": 1}, {"text": "body"}):
                    self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=True, **selector))
                    self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=False, **selector))
                    self.assertFalse(
                        self.check(doc, "word_footer_page_number", footer_reference_types=["default"], **selector)
                    )
        dormant = self.document(
            paragraph("body") + f'<w:sectPr>{both.format(kind="first")}</w:sectPr>', footer=no_page, footer2=FOOTER
        )
        self.assertFalse(self.check(dormant, "word_footer_page_number", section_index=1, expected_present=True))
        self.assertTrue(self.check(dormant, "word_footer_page_number", section_index=1, expected_present=False))

    def test_footer_alignment_uses_paragraph_style(self) -> None:
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="FooterCenter"><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
        </w:styles>'''
        footer = f'''<w:ftr {NAMESPACES}><w:p><w:pPr><w:pStyle w:val="FooterCenter"/></w:pPr>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:ftr>'''
        doc = self.document(paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION, footer=footer, styles=styles)
        self.assertTrue(self.check(doc, "word_footer_page_number", alignment="center"))

    def test_page_size(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_page_size", section_index=1, width=21, height=29.7, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_page_size", section_index=2, width=29.7, height=21, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_page_size", section_index=1, acceptable_widths=[20, 21], unit="centimeters"))
        self.assertFalse(self.check(doc, "word_page_size", section_index=1, width=29.7, unit="centimeters"))

    def test_a_page_sized_in_a_universal_measure_is_read(self) -> None:
        # ST_PageSize and the margins may be a universal measure, not just
        # whole twips: LibreOffice reads w:w="21cm" w:h="29.7cm" as A4
        # (11906 x 16838 twips) and shows a 2.5 cm top margin.
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="21cm" w:h="29.7cm"/>'
            '<w:pgMar w:top="2.5cm" w:bottom="2.5cm" w:left="3cm" w:right="3cm"/></w:sectPr>',
        )
        self.assertTrue(self.check(doc, "word_page_size", width=21, height=29.7, unit="centimeters"))
        self.assertTrue(self.check(doc, "word_section_orientation", expected_orientation="portrait"))
        self.assertTrue(self.check(doc, "word_page_margin", side="top", unit="centimeters", expected=2.5))


class DecorationAndGridTests(PageRuleCase):
    def test_border_and_vertical_alignment(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_page_border", section_index=1, side="bottom", style="single", width="1pt", color="red", shadow=True))
        self.assertTrue(self.check(doc, "word_page_vertical_alignment", section_index=1, expected_alignment="center"))
        self.assertTrue(self.check(doc, "word_page_vertical_alignment", section_index=2, expected_alignment="top"))

    def test_characters_per_line_and_text_direction(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_text_direction", expected_direction="vertical"))
        self.assertTrue(self.check(doc, "word_text_direction", section_index=2, expected_direction="vertical"))
        self.assertFalse(self.check(doc, "word_text_direction", section_index=2, expected_direction="horizontal"))

        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
        </w:styles>'''
        grid_doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/><w:pgMar w:left="1134" w:right="1134"/><w:docGrid w:type="linesAndChars" w:charSpace="8192"/></w:sectPr>',
            styles=styles,
        )
        self.assertTrue(self.check(grid_doc, "word_chars_per_line", expected_characters=40))
        self.assertFalse(self.check(doc, "word_chars_per_line", expected_characters=40))

    def test_an_illegal_section_direction_writes_across(self) -> None:
        # A section w:textDirection w:val="vert" is outside ST_TextDirection;
        # LibreOffice saves it back as "lrTb" and lays the text out across, so
        # the illegal value cannot pass "vertical".
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/><w:textDirection w:val="vert"/></w:sectPr>',
        )
        self.assertFalse(self.check(doc, "word_text_direction", expected_direction="vertical"))
        self.assertTrue(self.check(doc, "word_text_direction", expected_direction="horizontal"))

    def test_a_binding_gutter_narrows_the_text_width(self) -> None:
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
        </w:styles>'''
        grid_section = (
            '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/>'
            '<w:pgMar w:left="1134" w:right="1134" w:gutter="1134"/>'
            '<w:docGrid w:type="linesAndChars" w:charSpace="8192"/></w:sectPr>'
        )
        # The 1134-twip gutter comes out of the text width, so a line holds 35
        # characters, not the 40 the margins alone would leave.
        gutter_doc = self.document(paragraph("body") + grid_section, styles=styles)
        self.assertTrue(self.check(gutter_doc, "word_chars_per_line", expected_characters=35))
        self.assertFalse(self.check(gutter_doc, "word_chars_per_line", expected_characters=40))
        # w:gutterAtTop sends the gutter to the top of the page, so the width is whole again.
        at_top = self.document(
            paragraph("body") + grid_section,
            styles=styles,
            settings=f'<w:settings {NAMESPACES}><w:gutterAtTop/></w:settings>',
        )
        self.assertTrue(self.check(at_top, "word_chars_per_line", expected_characters=40))
        # Equal-width columns are laid out across the text width the gutter leaves.
        col_section = (
            '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/>'
            '<w:pgMar w:left="1134" w:right="1134" w:gutter="1134"/>'
            '<w:cols w:num="2" w:space="720"/></w:sectPr>'
        )
        col_doc = self.document(paragraph("body") + col_section, styles=styles)
        self.assertTrue(self.check(col_doc, "word_section_columns", column_width=6.87, column_width_unit="centimeters"))
        self.assertFalse(self.check(col_doc, "word_section_columns", column_width=7.87, column_width_unit="centimeters"))

    def test_art_border_width_uses_whole_points(self) -> None:
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgBorders><w:bottom w:val="apples" w:sz="15"/><w:left w:val="single" w:color="C00000"/></w:pgBorders></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_page_border", side="bottom", style="apples", width="15pt"))
        self.assertTrue(self.check(doc, "word_page_border", side="bottom", style="apples", width=15))
        self.assertFalse(self.check(doc, "word_page_border", side="bottom", style="apples", width="2pt"))
        self.assertTrue(self.check(doc, "word_page_border", side="left", style="single", color="C00000"))
        self.assertFalse(self.check(doc, "word_page_border", side="left", style="single", width="15pt"))

    def test_text_direction_does_not_scan_footer_parts(self) -> None:
        footer = f'<w:ftr {NAMESPACES}><w:p><w:r><a:bodyPr vert="vert"/></w:r></w:p></w:ftr>'
        doc = self.document(paragraph("body") + '<w:sectPr/>', footer=footer)
        self.assertFalse(self.check(doc, "word_text_direction", expected_direction="vertical"))


class PageContractAndMigrationTests(unittest.TestCase):
    def test_contract_fragments_follow_catalog_schema(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads((root / "taskgen/core/rule_contracts/catalog.schema.json").read_text())
        validator = Draft202012Validator(schema)
        for path in sorted((root / "taskgen/core/rule_contracts/contracts/word").glob("page_*.json")):
            with self.subTest(path=path.name):
                self.assertEqual(list(validator.iter_errors(json.loads(path.read_text()))), [])

    def test_every_required_parameter_is_one_the_schema_declares(self) -> None:
        root = Path(__file__).resolve().parents[2]
        for path in sorted((root / "taskgen/core/rule_contracts/contracts/word").glob("page_*.json")):
            for contract in json.loads(path.read_text())["contracts"]:
                schema = contract["params_schema"]
                declared = set(schema.get("properties", {}))
                for option in [schema, *schema.get("anyOf", [])]:
                    with self.subTest(rule=contract["name"], required=option.get("required")):
                        self.assertLessEqual(set(option.get("required", [])), declared)

class SectionTitlePageTests(PageRuleCase):
    def test_the_box_is_read_off_its_own_element(self) -> None:
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:titlePg/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_title_page"))
        self.assertFalse(
            self.check(doc, "word_section_title_page", expected_present=False)
        )

    def test_a_box_ticked_with_no_header_or_footer_changes_no_page(self) -> None:
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            "<w:sectPr><w:titlePg/></w:sectPr>"
        )
        self.assertFalse(self.check(doc, "word_section_title_page"))
        self.assertFalse(
            self.check(doc, "word_section_title_page", expected_present=False)
        )

    def test_a_first_page_sharing_the_default_part_changes_no_page(self) -> None:
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="first" r:id="rId1"/><w:titlePg/></w:sectPr>'
        )
        self.assertFalse(self.check(doc, "word_section_title_page"))

    def test_a_first_page_part_showing_the_same_content_changes_no_page(self) -> None:
        # Ticking "different first page" in Writer copies the body footer into a
        # separate first-page part, so both parts show the same text. LibreOffice
        # keeps the two parts but every page still reads the same, so this is no
        # title page even though the first-page part is a distinct part.
        same = f"<w:ftr {NAMESPACES}><w:p><w:r><w:t>ACME Corp</w:t></w:r></w:p></w:ftr>"
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="first" r:id="rId2"/><w:titlePg/></w:sectPr>',
            footer=same,
            footer2=same,
        )
        self.assertFalse(self.check(doc, "word_section_title_page"))
        # A first-page part that shows something else is a real title page.
        other = f"<w:ftr {NAMESPACES}><w:p><w:r><w:t>Confidential Draft</w:t></w:r></w:p></w:ftr>"
        titled = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="first" r:id="rId2"/><w:titlePg/></w:sectPr>',
            footer=same,
            footer2=other,
        )
        self.assertTrue(self.check(titled, "word_section_title_page"))

    def test_a_first_page_part_differing_by_a_field_printing_nothing_changes_no_page(self) -> None:
        same = f"<w:ftr {NAMESPACES}><w:p><w:r><w:t>ACME Corp</w:t></w:r></w:p></w:ftr>"
        index_entry = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> XE "Acme" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        marked = same.replace("</w:p>", f"{index_entry}</w:p>")
        body = (
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="first" r:id="rId2"/><w:titlePg/></w:sectPr>'
        )
        self.assertFalse(self.check(self.document(body, footer=same, footer2=marked), "word_section_title_page"))
        numbered = same.replace("</w:p>", f"{page_field()}</w:p>")
        self.assertTrue(self.check(self.document(body, footer=same, footer2=numbered), "word_section_title_page"))

    def later_title_page(self) -> OpenXmlPackage:
        """Section 2 ticks the box with an empty first-page footer of its own under section 1's inherited one."""
        return self.document(
            paragraph(
                "甲",
                properties='<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            )
            + paragraph("乙")
            + '<w:sectPr><w:footerReference w:type="first" r:id="rId2"/><w:type w:val="nextPage"/><w:titlePg/></w:sectPr>',
            footer2=f"<w:ftr {NAMESPACES}><w:p/></w:ftr>",
        )

    def test_an_inherited_footer_gives_a_later_first_page_something_to_differ_from(self) -> None:
        doc = self.later_title_page()
        self.assertTrue(self.check(doc, "word_section_title_page", section_index=2))
        self.assertTrue(
            self.check(doc, "word_section_title_page", section_index=1, expected_present=False)
        )

    def test_a_later_first_page_without_its_own_part_is_headed_apart(self) -> None:
        # Word leaves the first page of section 2 without a footer; LibreOffice
        # shows section 1's there, so the page differs in Word alone.
        doc = self.document(
            paragraph(
                "甲",
                properties='<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            )
            + paragraph("乙")
            + '<w:sectPr><w:type w:val="nextPage"/><w:titlePg/></w:sectPr>'
        )
        self.assertFalse(self.check(doc, "word_section_title_page", section_index=2))
        self.assertFalse(self.check(doc, "word_section_title_page", section_index=2, expected_present=False))

    def test_unticking_every_section_leaves_none_ticked(self) -> None:
        doc = self.later_title_page()
        self.assertTrue(self.check(doc, "word_section_title_page"))
        self.assertFalse(
            self.check(doc, "word_section_title_page", expected_present=False)
        )

    def test_a_section_stating_nothing_shares_its_header(self) -> None:
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p><w:sectPr/>"
        )
        self.assertTrue(
            self.check(doc, "word_section_title_page", expected_present=False)
        )
        self.assertFalse(self.check(doc, "word_section_title_page"))

    def test_a_cleared_value_turns_the_box_back_off(self) -> None:
        doc = self.document(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>"
            '<w:sectPr><w:titlePg w:val="0"/></w:sectPr>'
        )
        self.assertTrue(
            self.check(doc, "word_section_title_page", expected_present=False)
        )

if __name__ == "__main__":
    unittest.main()


def page_field(instruction: str = "PAGE", result: str = "3") -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def text_run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


class PageEffectTests(PageRuleCase):
    def section(self, properties: str, **options: object) -> OpenXmlPackage:
        return self.document(
            paragraph("Routes and Dates") + f"<w:sectPr>{properties}</w:sectPr>",
            **options,
        )

    def test_orientation_follows_the_page_dimensions(self) -> None:
        labelled = self.section('<w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/>')
        self.assertFalse(
            self.check(labelled, "word_section_orientation", section_index=1, expected_orientation="landscape")
        )
        self.assertTrue(
            self.check(labelled, "word_section_orientation", section_index=1, expected_orientation="portrait")
        )
        swapped = self.section('<w:pgSz w:w="16838" w:h="11906" w:orient="portrait"/>')
        self.assertTrue(
            self.check(swapped, "word_section_orientation", section_index=1, expected_orientation="landscape")
        )

    def test_a_line_pitch_counts_only_under_a_line_grid(self) -> None:
        geometry = (
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:bottom="1440" w:left="1800" w:right="1800"/>'
        )
        params = {"section_index": 1, "expected_lines": 42, "rounding": "nearest"}
        no_grid = self.section(geometry + '<w:docGrid w:linePitch="332"/>')
        self.assertFalse(self.check(no_grid, "word_page_grid_lines", **params))
        line_grid = self.section(geometry + '<w:docGrid w:type="lines" w:linePitch="332"/>')
        self.assertTrue(self.check(line_grid, "word_page_grid_lines", **params))

    def test_mirror_margins_can_be_switched_off(self) -> None:
        for value in ("0", "false"):
            with self.subTest(value=value):
                doc = self.section(
                    "",
                    settings=f'<w:settings {NAMESPACES}><w:mirrorMargins w:val="{value}"/></w:settings>',
                )
                self.assertFalse(self.check(doc, "word_mirror_margins"))

    def test_a_section_writes_across_unless_it_states_otherwise(self) -> None:
        cell = '<w:tcPr><w:textDirection w:val="tbRl"/></w:tcPr>'
        doc = self.document(
            paragraph("Checklist")
            + f"<w:tbl><w:tr><w:tc>{cell}{paragraph('x')}</w:tc></w:tr></w:tbl>"
            + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
        )
        self.assertFalse(
            self.check(doc, "word_text_direction", text="Checklist", expected_direction="vertical")
        )
        self.assertTrue(
            self.check(doc, "word_text_direction", text="Checklist", expected_direction="horizontal")
        )

    def test_an_undrawn_page_border_has_no_colour_or_width(self) -> None:
        undrawn = self.section(
            '<w:pgBorders><w:top w:val="none" w:sz="4" w:space="24" w:color="000000"/></w:pgBorders>'
        )
        self.assertFalse(self.check(undrawn, "word_page_border", section_index=1, side="top", color="#000000"))
        self.assertFalse(self.check(undrawn, "word_page_border", section_index=1, side="top", width="0.5pt"))
        self.assertTrue(self.check(undrawn, "word_page_border", section_index=1, side="top", style="none"))
        automatic = self.section(
            '<w:pgBorders><w:top w:val="single" w:sz="4" w:space="24" w:color="auto"/></w:pgBorders>'
        )
        self.assertTrue(self.check(automatic, "word_page_border", section_index=1, side="top", color="#000000"))

    def test_any_point_width_is_read_in_eighths(self) -> None:
        doc = self.section(
            '<w:pgBorders><w:top w:val="single" w:sz="16"/><w:bottom w:val="single" w:sz="24"/>'
            '<w:left w:val="single" w:sz="8"/></w:pgBorders>'
        )
        for side, widths in (("top", ["2pt", "2.0pt", "2 pt", 16, "16"]), ("bottom", ["3pt", "3.0pt"]), ("left", ["1pt", "1.0pt", "1 pt"])):
            for width in widths:
                with self.subTest(side=side, width=width):
                    self.assertTrue(self.check(doc, "word_page_border", section_index=1, side=side, width=width))
        for width in ("1pt", "2.5pt", "17", "wide", ""):
            with self.subTest(width=width):
                self.assertFalse(self.check(doc, "word_page_border", section_index=1, side="top", width=width))


class FooterPageNumberDecorationTests(PageRuleCase):
    def footer(self, *runs: str) -> OpenXmlPackage:
        footer = f'<w:ftr {NAMESPACES}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>{"".join(runs)}</w:p></w:ftr>'
        return self.document(
            paragraph("Body") + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            footer=footer,
        )

    def decorated(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "word_footer_page_number", section_index=1, decoration="dash")

    def test_the_dashes_have_to_flank_the_number(self) -> None:
        self.assertFalse(self.decorated(self.footer(text_run("Acme – Q3 Report   Page "), page_field())))
        self.assertFalse(self.decorated(self.footer(text_run("- "), page_field())))
        self.assertTrue(self.decorated(self.footer(text_run("- "), page_field(), text_run(" -"))))
        self.assertTrue(self.decorated(self.footer(text_run("第—"), page_field(), text_run("—页"))))

    def test_another_field_between_dashes_is_not_the_page_number(self) -> None:
        self.assertFalse(
            self.decorated(self.footer(text_run("- "), page_field("NUMPAGES"), text_run(" -"), page_field()))
        )

    def test_a_footer_no_section_refers_to_is_not_read(self) -> None:
        doc = self.document(
            paragraph("Body") + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
        )
        self.assertFalse(self.check(doc, "word_footer_page_number"))
        self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=False))


class LibreOfficeResaveTests(PageRuleCase):
    """Encodings LibreOffice writes for a correct result, and the markup that only looks like one."""

    def background(self, markup: str) -> OpenXmlPackage:
        return self.document(paragraph("body") + "<w:sectPr/>", background=markup)

    def grid(self, grid: str) -> OpenXmlPackage:
        styles = f"""<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
        </w:styles>"""
        return self.document(
            paragraph("body")
            + f'<w:sectPr><w:pgSz w:w="11907" w:h="16839"/><w:pgMar w:left="1134" w:right="1134"/>{grid}</w:sectPr>',
            styles=styles,
        )

    def test_a_character_grid_at_zero_spacing_is_the_natural_line(self) -> None:
        for grid in (
            '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="0"/>',
            '<w:docGrid w:type="linesAndChars" w:linePitch="360"/>',
            '<w:docGrid w:type="lines" w:linePitch="360" w:charSpace="0"/>',
            '<w:docGrid w:linePitch="360"/>',
            "",
        ):
            with self.subTest(grid=grid):
                doc = self.grid(grid)
                self.assertTrue(self.check(doc, "word_chars_per_line", expected_characters=48))
                self.assertFalse(self.check(doc, "word_chars_per_line", expected_characters=40))
        spaced = self.grid('<w:docGrid w:type="lines" w:linePitch="360" w:charSpace="8192"/>')
        self.assertFalse(self.check(spaced, "word_chars_per_line", expected_characters=40))

    def test_the_first_section_has_no_start_to_set(self) -> None:
        single = self.document(paragraph("甲") + '<w:sectPr><w:type w:val="continuous"/></w:sectPr>')
        for expected in ("continuous", "nextPage"):
            with self.subTest(expected=expected):
                self.assertFalse(
                    self.check(single, "word_section_start", section_index=1, expected_type=expected)
                )
                self.assertFalse(self.check(single, "word_section_start", text="甲", expected_type=expected))
        two = self.document(
            paragraph("甲", properties='<w:sectPr><w:type w:val="continuous"/></w:sectPr>')
            + paragraph("乙")
            + '<w:sectPr><w:type w:val="continuous"/></w:sectPr>'
        )
        self.assertFalse(self.check(two, "word_section_start", text="甲", expected_type="continuous"))
        self.assertTrue(self.check(two, "word_section_start", text="乙", expected_type="continuous"))
        self.assertTrue(self.check(two, "word_section_start", expected_type="continuous"))


PAGE_FIELD = (
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
)


class PageNumberPlacementTests(PageRuleCase):
    """Where a page number sits, however the footer places it, and single-column sections."""

    def footer_document(self, footer_paragraph: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=f"<w:ftr {NAMESPACES}>{footer_paragraph}</w:ftr>",
        )

    def test_a_frame_or_positional_tab_places_the_page_number(self) -> None:
        framed = self.footer_document(
            '<w:p><w:pPr><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="center" w:y="1"/></w:pPr>'
            f"{PAGE_FIELD}</w:p>"
        )
        self.assertTrue(self.check(framed, "word_footer_page_number", alignment="center"))
        self.assertFalse(self.check(framed, "word_footer_page_number", alignment="left"))
        # LibreOffice lays the positional tab out as a tab to the next stop: a
        # lone right stop puts the number where Word's right ptab does.
        tabbed = self.ptab_document('<w:tab w:val="right" w:pos="9000"/>')
        self.assertTrue(self.check(tabbed, "word_footer_page_number", alignment="right"))
        self.assertFalse(self.check(tabbed, "word_footer_page_number", alignment="left"))

    def ptab_document(self, stops: str) -> OpenXmlPackage:
        """A Footer-styled "Acme", a right positional tab and the page number, under the given tab stops."""
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Footer"><w:pPr><w:tabs>{stops}</w:tabs></w:pPr></w:style>
        </w:styles>'''
        return self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=(
                f'<w:ftr {NAMESPACES}><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr><w:r><w:t>Acme</w:t></w:r>'
                f'<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>{PAGE_FIELD}</w:p></w:ftr>'
            ),
            styles=styles,
        )

    def test_a_positional_tab_the_applications_lay_out_apart_places_nothing(self) -> None:
        # Word puts the number at the right margin; LibreOffice tabs it to the
        # centre stop of the Footer style both ship, or with no stop at all
        # leaves it in the left-aligned line.
        for stops in ('<w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/>', ""):
            with self.subTest(stops=stops):
                doc = self.ptab_document(stops)
                for alignment in ("left", "center", "right"):
                    self.assertFalse(self.check(doc, "word_footer_page_number", alignment=alignment))

    def test_tab_characters_place_the_page_number_at_the_stop_they_reach(self) -> None:
        """Word's and LibreOffice's Footer styles carry a center and a right stop, so tabs do the placing."""
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Footer"><w:pPr><w:tabs>
            <w:tab w:val="center" w:pos="4153"/><w:tab w:val="right" w:pos="8306"/>
          </w:tabs></w:pPr></w:style>
        </w:styles>'''
        tab = "<w:r><w:tab/></w:r>"
        cases = {
            "center": f"{tab}{PAGE_FIELD}",
            "right": f"{tab}{tab}{PAGE_FIELD}",
            "left": PAGE_FIELD,
        }
        for alignment, runs in cases.items():
            with self.subTest(alignment=alignment):
                doc = self.document(
                    paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
                    footer=f'<w:ftr {NAMESPACES}><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>{runs}</w:p></w:ftr>',
                    styles=styles,
                )
                self.assertTrue(self.check(doc, "word_footer_page_number", alignment=alignment))
        cleared = self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=(
                f'<w:ftr {NAMESPACES}><w:p><w:pPr><w:pStyle w:val="Footer"/>'
                '<w:tabs><w:tab w:val="clear" w:pos="4153"/></w:tabs></w:pPr>'
                f"{tab}{PAGE_FIELD}</w:p></w:ftr>"
            ),
            styles=styles,
        )
        self.assertTrue(self.check(cleared, "word_footer_page_number", alignment="right"))

    def test_asterisks_are_a_star_decoration(self) -> None:
        for star in ("*", "＊"):
            with self.subTest(star=star):
                doc = self.footer_document(
                    f'<w:p><w:r><w:t xml:space="preserve">{star} </w:t></w:r>{PAGE_FIELD}'
                    f'<w:r><w:t xml:space="preserve"> {star}</w:t></w:r></w:p>'
                )
                self.assertTrue(self.check(doc, "word_footer_page_number", decoration="star"))
                self.assertFalse(self.check(doc, "word_footer_page_number", decoration="dash"))

    def test_a_single_column_cols_element_is_not_columns(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_section_columns", section_index=1, expected_present=False))
        self.assertFalse(self.check(doc, "word_section_columns", section_index=1, expected_present=True))
        self.assertTrue(self.check(doc, "word_section_columns", section_index=-1, expected_present=True))


class SelectionAndGeometryRegressionTests(PageRuleCase):
    def test_a_footer_selector_addressing_nothing_fails_both_directions(self) -> None:
        doc = self.standard_document()
        for selector in (
            {"text": "No such heading"},
            {"section_index": 5},
            {"footer_reference_types": []},
            {"footer_reference_types": "first"},
            {"footer_reference_types": ["odd"]},
        ):
            with self.subTest(selector=selector):
                self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=False, **selector))
                self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=True, **selector))

    def test_a_footer_holding_only_an_uncached_page_field_varies_the_first_page(self) -> None:
        uncached = (
            '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        )
        for footer in (uncached, '<w:p><w:fldSimple w:instr="PAGE"/></w:p>'):
            with self.subTest(footer=footer):
                doc = self.document(
                    paragraph("Cover")
                    + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:titlePg/></w:sectPr>',
                    footer=f"<w:ftr {NAMESPACES}>{footer}</w:ftr>",
                )
                self.assertTrue(self.check(doc, "word_section_title_page"))
                self.assertFalse(self.check(doc, "word_section_title_page", expected_present=False))

    def test_a_line_holds_the_whole_characters_that_fit(self) -> None:
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:sz w:val="21"/></w:rPr></w:style>
        </w:styles>'''

        def grid(char_space: int, size: int = 21) -> OpenXmlPackage:
            return self.document(
                paragraph("body")
                + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440"/>'
                f'<w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="{char_space}"/></w:sectPr>',
                styles=styles.replace('w:val="21"', f'w:val="{size}"'),
            )

        # 451.3pt across a 10.6pt pitch is 42.58 pitches: 42 characters fit, not 43.
        doc = grid(409)
        self.assertTrue(self.check(doc, "word_chars_per_line", expected_characters=42))
        self.assertFalse(self.check(doc, "word_chars_per_line", expected_characters=43))
        # The whole charSpace Word stores for 40 characters at 10pt leaves 39.9997 pitches.
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/><w:pgMar w:left="1134" w:right="1134"/>'
            '<w:docGrid w:type="linesAndChars" w:charSpace="8392"/></w:sectPr>',
            styles=styles.replace('w:val="21"', 'w:val="20"'),
        )
        self.assertTrue(self.check(doc, "word_chars_per_line", expected_characters=40))
        self.assertFalse(self.check(doc, "word_chars_per_line", expected_characters=39))

    def test_columns_without_a_stated_space_are_half_an_inch_apart(self) -> None:
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1800" w:right="1800"/>'
            '<w:cols w:num="2"/></w:sectPr>'
        )
        self.assertTrue(self.check(doc, "word_section_columns", expected_count=2, spacing=1.27, spacing_unit="centimeters"))
        self.assertTrue(self.check(doc, "word_section_columns", column_width=6.99, column_width_unit="centimeters"))
        self.assertFalse(self.check(doc, "word_section_columns", column_width=7.62, column_width_unit="centimeters"))
        no_columns = self.document(paragraph("body") + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>')
        self.assertFalse(self.check(no_columns, "word_section_columns", spacing=1.27, spacing_unit="centimeters"))

    def test_a_margin_beside_a_footer_is_also_read_as_libreoffice_shows_it(self) -> None:
        # LibreOffice's Bottom 2.5 cm on a page with a footer saves the footer
        # distance as 2.5 cm and the body's bottom edge below the footer.
        margins = '<w:pgMar w:top="2002" w:bottom="2002" w:left="1701" w:right="1701" w:header="1417" w:footer="1417"/>'
        with_footer = self.document(
            paragraph("body")
            + f'<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>{margins}</w:sectPr>'
        )
        params = {"side": "bottom", "unit": "centimeters"}
        self.assertTrue(self.check(with_footer, "word_page_margin", expected=2.5, **params))
        self.assertTrue(self.check(with_footer, "word_page_margin", expected=3.53, **params))
        self.assertFalse(self.check(with_footer, "word_page_margin", expected=3, **params))
        self.assertFalse(self.check(with_footer, "word_page_margin", expected=2.5, comparison="not_equals", **params))
        self.assertTrue(self.check(with_footer, "word_page_margin", expected=3, comparison="not_equals", **params))
        # No header part: the top margin is w:top alone.
        self.assertFalse(self.check(with_footer, "word_page_margin", side="top", expected=2.5, unit="centimeters"))
        without_footer = self.document(paragraph("body") + f"<w:sectPr>{margins}</w:sectPr>")
        self.assertFalse(self.check(without_footer, "word_page_margin", expected=2.5, **params))
        self.assertTrue(self.check(without_footer, "word_page_margin", expected=3.53, **params))

    def test_a_margin_or_size_negation_covers_every_selected_section(self) -> None:
        # Section 1 is A4 portrait with 2cm side margins, section 2 A4 landscape with 2.54cm ones.
        doc = self.standard_document()
        params = {"side": "left", "expected": 2, "unit": "centimeters", "comparison": "not_equals"}
        self.assertFalse(self.check(doc, "word_page_margin", **params))
        self.assertTrue(self.check(doc, "word_page_margin", section_index=2, **params))
        self.assertFalse(self.check(doc, "word_page_margin", section_index=5, **params))
        self.assertTrue(self.check(doc, "word_page_margin", **{**params, "expected": 3}))

        self.assertFalse(self.check(doc, "word_page_size", width=21, unit="centimeters", comparison="not_equals"))
        self.assertTrue(self.check(doc, "word_page_size", width=25, unit="centimeters", comparison="not_equals"))
        a4 = [{"width_cm": 21, "height_cm": 29.7}]
        self.assertFalse(self.check(doc, "word_page_size", acceptable_sizes_cm=a4, comparison="not_equals"))
        self.assertTrue(self.check(doc, "word_page_size", section_index=2, acceptable_sizes_cm=a4, comparison="not_equals"))
        self.assertFalse(
            self.check(doc, "word_page_size", section_index=1, acceptable_widths=[20, 21], unit="centimeters", comparison="not_equals")
        )


class PageNumberRestartAndGridEncodingTests(PageRuleCase):
    def numbered_sections(self, *starts: str | None) -> OpenXmlPackage:
        body = ""
        for index, start in enumerate(starts, start=1):
            number = f'<w:pgNumType w:start="{start}"/>' if start is not None else ""
            sect = f'<w:sectPr><w:pgSz w:w="11907" w:h="16839"/>{number}</w:sectPr>'
            if index < len(starts):
                body += paragraph(f"Part {index}", properties=sect)
            else:
                body += paragraph(f"Part {index}") + sect
        return self.document(body)

    def test_a_first_section_starting_at_one_is_no_restart(self) -> None:
        doc = self.numbered_sections("1", None)
        self.assertTrue(self.check(doc, "word_section_page_number", restart=False))
        self.assertFalse(self.check(doc, "word_section_page_number", restart=True))
        self.assertFalse(self.check(doc, "word_section_page_number", section_index=1, restart=True))
        # A first section stating no start shows 1 on its first page all the same.
        unstated = self.numbered_sections(None, None)
        self.assertTrue(self.check(unstated, "word_section_page_number", section_index=1, start=1))
        self.assertFalse(self.check(unstated, "word_section_page_number", section_index=2, start=1))
        elsewhere = self.numbered_sections("5", None)
        self.assertTrue(self.check(elsewhere, "word_section_page_number", section_index=1, restart=True, start=5))
        self.assertFalse(self.check(elsewhere, "word_section_page_number", restart=False))

    def test_no_restart_is_asked_of_every_selected_section(self) -> None:
        doc = self.numbered_sections("1", None, "1")
        self.assertFalse(self.check(doc, "word_section_page_number", restart=False))
        self.assertTrue(self.check(doc, "word_section_page_number", section_index=2, restart=False))
        self.assertTrue(self.check(doc, "word_section_page_number", text="Part 3", restart=True, start=1))
        self.assertFalse(self.check(doc, "word_section_page_number", section_index=7, restart=False))
        unreadable = self.numbered_sections(None, "x")
        self.assertFalse(self.check(unreadable, "word_section_page_number", section_index=2, restart=False))
        self.assertFalse(self.check(unreadable, "word_section_page_number", section_index=2, restart=True))

    def test_a_char_space_out_of_the_signed_range_is_unreadable(self) -> None:
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:sz w:val="21"/></w:rPr></w:style>
        </w:styles>'''

        def grid(char_space: str) -> OpenXmlPackage:
            return self.document(
                paragraph("body")
                + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440"/>'
                f'<w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="{char_space}"/></w:sectPr>',
                styles=styles,
            )

        # -616 narrows the 10.5pt pitch to 10.35pt: 43 characters fit in 451.3pt.
        self.assertTrue(self.check(grid("-616"), "word_chars_per_line", expected_characters=43))
        # LibreOffice writes -616 as 4294966680 and does not read it back as -616.
        for expected in (0, 42, 43):
            with self.subTest(expected=expected):
                self.assertFalse(self.check(grid("4294966680"), "word_chars_per_line", expected_characters=expected))


class PageFieldFormatSwitchTests(PageRuleCase):
    """A PAGE field's \\* number-format switch prints over the section's pgNumType format."""

    def numbered(self, instruction: str, number_type: str = "") -> OpenXmlPackage:
        field = (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )
        return self.document(
            paragraph("body")
            + f'<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>{number_type}</w:sectPr>',
            footer=f"<w:ftr {NAMESPACES}><w:p>{field}</w:p></w:ftr>",
        )

    def test_the_switch_decides_the_printed_format(self) -> None:
        cases = (
            (self.numbered("PAGE \\* roman"), "lowerRoman", "decimal"),
            (self.numbered("PAGE \\* Arabic \\* MERGEFORMAT", '<w:pgNumType w:fmt="lowerRoman"/>'), "decimal", "lowerRoman"),
            (self.numbered("PAGE \\* MERGEFORMAT", '<w:pgNumType w:fmt="upperRoman"/>'), "upperRoman", "decimal"),
            (self.numbered("PAGE \\* ALPHABETIC"), "upperLetter", "lowerLetter"),
        )
        for doc, printed, other in cases:
            with self.subTest(printed=printed):
                self.assertTrue(self.check(doc, "word_section_page_number", format=printed))
                self.assertFalse(self.check(doc, "word_section_page_number", format=other))

    def test_a_switch_the_applications_read_apart_is_unknown(self) -> None:
        # Word reads Roman's case from nowhere; LibreOffice reads only the first
        # \\* switch, by exact spelling, and otherwise prints the section's format.
        for instruction in ("PAGE \\* Roman", "PAGE \\* ARABIC", "PAGE \\* MERGEFORMAT \\* upperRoman", "PAGE \\* MERGEFORMAT \\* ROMAN"):
            doc = self.numbered(instruction, '<w:pgNumType w:fmt="lowerRoman"/>')
            for wanted in ("lowerRoman", "upperRoman", "decimal"):
                with self.subTest(instruction=instruction, wanted=wanted):
                    self.assertFalse(self.check(doc, "word_section_page_number", format=wanted))

    def test_the_form_libreoffice_saves_an_arabic_field_in_is_decimal(self) -> None:
        for number_type in ("", '<w:pgNumType w:fmt="decimal"/>'):
            with self.subTest(number_type=number_type):
                doc = self.numbered("PAGE \\* ARABIC", number_type)
                self.assertTrue(self.check(doc, "word_section_page_number", format="decimal"))
                self.assertFalse(self.check(doc, "word_section_page_number", format="lowerRoman"))


class UnequalColumnTests(PageRuleCase):
    def columns(self, cols: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body")
            + f'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1800" w:right="1800"/>{cols}</w:sectPr>'
        )

    def test_unequal_columns_are_spaced_by_their_own_gaps(self) -> None:
        for cols in (
            '<w:cols w:num="2" w:space="425" w:equalWidth="0"><w:col w:w="1701" w:space="1134"/><w:col w:w="5471"/></w:cols>',
            '<w:cols w:num="2" w:equalWidth="false"><w:col w:w="1700" w:space="1134"/><w:col w:w="5471"/></w:cols>',
        ):
            with self.subTest(cols=cols):
                doc = self.columns(cols)
                self.assertTrue(self.check(doc, "word_section_columns", spacing=2, spacing_unit="centimeters"))
                self.assertFalse(self.check(doc, "word_section_columns", spacing=0.75, spacing_unit="centimeters"))
                self.assertFalse(self.check(doc, "word_section_columns", spacing=1.27, spacing_unit="centimeters"))

    def test_column_children_without_an_equal_width_switch_are_unequal(self) -> None:
        doc = self.columns('<w:cols w:num="2" w:space="425"><w:col w:w="1701" w:space="1134"/><w:col w:w="5471"/></w:cols>')
        self.assertTrue(self.check(doc, "word_section_columns", equal_width=False))
        self.assertFalse(self.check(doc, "word_section_columns", equal_width=True))
        self.assertTrue(self.check(doc, "word_section_columns", column_width=3, column_width_unit="centimeters"))
        self.assertTrue(self.check(doc, "word_section_columns", spacing=2, spacing_unit="centimeters"))

    def test_equal_columns_ignore_their_children(self) -> None:
        doc = self.columns('<w:cols w:num="2" w:space="425" w:equalWidth="1"><w:col w:w="1701" w:space="1134"/><w:col w:w="5471"/></w:cols>')
        self.assertTrue(self.check(doc, "word_section_columns", equal_width=True))
        self.assertTrue(self.check(doc, "word_section_columns", spacing=425, spacing_unit="twips"))
        self.assertTrue(self.check(doc, "word_section_columns", column_width=(8306 - 425) / 2, column_width_unit="twips"))
        self.assertFalse(self.check(doc, "word_section_columns", column_width=3, column_width_unit="centimeters"))


class TitlePageShapeContentTests(PageRuleCase):
    def test_a_part_holding_only_a_shape_varies_the_first_page(self) -> None:
        shape_footer = (
            f'<w:ftr {NAMESPACES}><w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" '
            'style="position:absolute;width:415pt;height:207pt"><v:textpath string="DRAFT"/></v:shape></w:pict></w:r></w:p></w:ftr>'
        )
        doc = self.document(
            paragraph("Cover") + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:titlePg/></w:sectPr>',
            footer=shape_footer,
        )
        self.assertTrue(self.check(doc, "word_section_title_page"))


class TabStopReachTests(PageRuleCase):
    STYLES = f'''<w:styles {NAMESPACES}>
      <w:style w:type="paragraph" w:styleId="Footer"><w:pPr><w:tabs>
        <w:tab w:val="center" w:pos="4153"/><w:tab w:val="right" w:pos="8306"/>
      </w:tabs></w:pPr><w:rPr><w:sz w:val="21"/></w:rPr></w:style>
    </w:styles>'''

    def footer_line(self, runs: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=f'<w:ftr {NAMESPACES}><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>{runs}</w:p></w:ftr>',
            styles=self.STYLES,
        )

    def test_text_past_a_stop_sends_the_tab_to_the_next(self) -> None:
        tab = "<w:r><w:tab/></w:r>"
        # Thirty full-width characters at 10.5pt run 315pt, past the center stop at 207.65pt.
        long_prefix = self.footer_line(f"<w:r><w:t>{'机密文件' * 7}报告</w:t></w:r>{tab}{PAGE_FIELD}")
        self.assertTrue(self.check(long_prefix, "word_footer_page_number", alignment="right"))
        self.assertFalse(self.check(long_prefix, "word_footer_page_number", alignment="center"))
        short_prefix = self.footer_line(f"<w:r><w:t>Page</w:t></w:r>{tab}{PAGE_FIELD}")
        self.assertTrue(self.check(short_prefix, "word_footer_page_number", alignment="center"))

    def test_text_that_may_or_may_not_pass_a_stop_matches_no_alignment(self) -> None:
        tab = "<w:r><w:tab/></w:r>"
        doc = self.footer_line(
            f"<w:r><w:t>Confidential report of the quarterly financial results</w:t></w:r>{tab}{PAGE_FIELD}"
        )
        for alignment in ("left", "center", "right"):
            with self.subTest(alignment=alignment):
                self.assertFalse(self.check(doc, "word_footer_page_number", alignment=alignment))


class UnstatedSizeAndPageSizeNegationTests(PageRuleCase):
    def test_a_line_without_a_stated_size_counts_ten_point_characters(self) -> None:
        styles = f'''<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
        </w:styles>'''
        doc = self.document(
            paragraph("body")
            + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1800" w:right="1800"/></w:sectPr>',
            styles=styles,
        )
        self.assertTrue(self.check(doc, "word_chars_per_line", expected_characters=41))
        self.assertFalse(self.check(doc, "word_chars_per_line", expected_characters=39))

    def test_a_page_keeping_one_dimension_no_longer_has_the_size(self) -> None:
        def sized(width: int, height: int) -> OpenXmlPackage:
            return self.document(paragraph("body") + f'<w:sectPr><w:pgSz w:w="{width}" w:h="{height}"/></w:sectPr>')

        a4 = {"width": 21, "height": 29.7, "unit": "centimeters", "comparison": "not_equals"}
        self.assertTrue(self.check(sized(11906, 14173), "word_page_size", **a4))
        self.assertTrue(self.check(sized(12240, 15840), "word_page_size", **a4))
        self.assertFalse(self.check(sized(11906, 16838), "word_page_size", **a4))
        self.assertFalse(self.check(sized(11906, 16838), "word_page_size", width=21, unit="centimeters", comparison="not_equals"))


class ColumnSpacingReadingTests(PageRuleCase):
    def columns(self, cols: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body")
            + f'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1800" w:right="1800"/>{cols}</w:sectPr>'
        )

    def test_a_single_column_has_no_spacing(self) -> None:
        doc = self.columns('<w:cols w:space="425"/>')
        self.assertFalse(self.check(doc, "word_section_columns", spacing=425, spacing_unit="twips"))
        self.assertTrue(self.check(doc, "word_section_columns", expected_count=1))

    def test_a_length_stated_without_its_unit_fails(self) -> None:
        doc = self.columns('<w:cols w:num="2" w:space="720"/>')
        self.assertTrue(self.check(doc, "word_section_columns", expected_count=2, spacing=1.27, spacing_unit="centimeters"))
        self.assertFalse(self.check(doc, "word_section_columns", expected_count=2, spacing=1.27))
        self.assertFalse(self.check(doc, "word_section_columns", expected_count=2, column_width=7.0))


class FirstPageReadingTests(PageRuleCase):
    """A later section's first page under titlePg without a part of its own: Word shows none, LibreOffice the previous section's."""

    def document_with_later_title_page(self, first_footer: str) -> OpenXmlPackage:
        return self.document(
            paragraph(
                "甲",
                properties='<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            )
            + paragraph("乙")
            + '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:type w:val="nextPage"/>'
            '<w:pgNumType w:fmt="decimal"/><w:titlePg/></w:sectPr>',
            footer=f"<w:ftr {NAMESPACES}><w:p>{first_footer}</w:p></w:ftr>",
            footer2=f"<w:ftr {NAMESPACES}><w:p>{PAGE_FIELD}</w:p></w:ftr>",
        )

    def test_a_page_number_shown_in_one_reading_fails_both_directions(self) -> None:
        doc = self.document_with_later_title_page(PAGE_FIELD)
        first = {"section_index": 2, "footer_reference_types": ["first"]}
        self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=True, **first))
        self.assertFalse(self.check(doc, "word_footer_page_number", expected_present=False, **first))

    def test_a_format_printed_in_one_reading_fails(self) -> None:
        doc = self.document_with_later_title_page(page_field("PAGE \\* ROMAN"))
        for wanted in ("decimal", "upperRoman"):
            with self.subTest(format=wanted):
                self.assertFalse(self.check(doc, "word_section_page_number", section_index=2, format=wanted))

    def test_readings_that_agree_are_read_once(self) -> None:
        # With nothing in section 1's footer both applications leave the first
        # page of section 2 without a page number.
        doc = self.document_with_later_title_page(text_run(""))
        first = {"section_index": 2, "footer_reference_types": ["first"]}
        self.assertTrue(self.check(doc, "word_footer_page_number", expected_present=False, **first))
        self.assertTrue(self.check(doc, "word_section_page_number", section_index=2, format="decimal"))


def anchored_page_number(position: str, *, fallback_style: str = "position:absolute") -> str:
    """A footer paragraph holding a page number in a text box, as LibreOffice saves a framed one."""
    content = f"<w:txbxContent><w:p>{PAGE_FIELD}</w:p></w:txbxContent>"
    return (
        '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" simplePos="0" behindDoc="0">'
        f'<wp:simplePos x="0" y="0"/>{position}<wp:extent cx="77470" cy="163830"/>'
        '<a:graphic><a:graphicData><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f"<wps:txbx>{content}</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"
        f'<mc:Fallback><w:pict><v:rect style="{fallback_style}"><v:textbox>{content}</v:textbox></v:rect></w:pict></mc:Fallback>'
        "</mc:AlternateContent></w:r></w:p>"
    )


class TextBoxPageNumberTests(PageRuleCase):
    """A page number in a text box sits where the box does."""

    def footer_document(self, footer_paragraph: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body", properties=FIRST_SECTION) + FINAL_SECTION,
            footer=f"<w:ftr {NAMESPACES}>{footer_paragraph}</w:ftr>",
        )

    def aligned(self, doc: OpenXmlPackage) -> list[str]:
        return [
            alignment
            for alignment in ("left", "center", "right")
            if self.check(doc, "word_footer_page_number", alignment=alignment)
        ]

    def test_a_floating_box_is_placed_by_its_horizontal_alignment(self) -> None:
        for alignment in ("center", "right"):
            with self.subTest(alignment=alignment):
                doc = self.footer_document(
                    anchored_page_number(
                        f'<wp:positionH relativeFrom="margin"><wp:align>{alignment}</wp:align></wp:positionH>'
                    )
                )
                self.assertEqual(self.aligned(doc), [alignment])

    def test_a_vml_box_is_placed_by_its_style(self) -> None:
        box = (
            '<w:p><w:r><w:pict><v:rect style="position:absolute;mso-position-horizontal:right;'
            f'mso-position-horizontal-relative:margin"><v:textbox><w:txbxContent><w:p>{PAGE_FIELD}</w:p>'
            "</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>"
        )
        self.assertEqual(self.aligned(self.footer_document(box)), ["right"])
        inline = (
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:pict><v:rect style="width:20pt"><v:textbox>'
            f"<w:txbxContent><w:p>{PAGE_FIELD}</w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>"
        )
        self.assertEqual(self.aligned(self.footer_document(inline)), ["center"])

    def test_a_box_placed_at_an_offset_or_by_the_page_side_has_no_alignment(self) -> None:
        for position in (
            '<wp:positionH relativeFrom="margin"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
            '<wp:positionH relativeFrom="margin"><wp:align>outside</wp:align></wp:positionH>',
            '<wp:positionH relativeFrom="character"><wp:align>right</wp:align></wp:positionH>',
        ):
            with self.subTest(position=position):
                self.assertEqual(self.aligned(self.footer_document(anchored_page_number(position))), [])

    def test_the_box_is_decorated_once(self) -> None:
        content = f"<w:txbxContent><w:p>{text_run('- ')}{PAGE_FIELD}{text_run(' -')}</w:p></w:txbxContent>"
        doc = self.footer_document(
            '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            f'<mc:Choice Requires="wps"><w:pict><v:rect style="position:absolute"><v:textbox>{content}</v:textbox></v:rect></w:pict></mc:Choice>'
            f'<mc:Fallback><w:pict><v:rect style="position:absolute"><v:textbox>{content}</v:textbox></v:rect></w:pict></mc:Fallback>'
            "</mc:AlternateContent></w:r></w:p>"
        )
        self.assertTrue(self.check(doc, "word_footer_page_number", decoration="dash"))


class PageBorderColourTests(PageRuleCase):
    """A page-border colour is read as the other Word colour rules read it."""

    THEME = (
        f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
        '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
        '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
        "</a:clrScheme></a:themeElements></a:theme>"
    )

    def bordered(self, border: str) -> OpenXmlPackage:
        path = Path(self._temporary.name) / f"border{border.count(' ')}{len(border)}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}><w:body>{paragraph('body')}"
                f"<w:sectPr><w:pgBorders>{border}</w:pgBorders></w:sectPr></w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/></Relationships>',
            )
            archive.writestr("word/theme/theme1.xml", self.THEME)
        return OpenXmlPackage(path)

    def test_colour_names_and_theme_colours_are_read(self) -> None:
        cases = {
            '<w:top w:val="single" w:sz="12" w:color="0000FF"/>': ("blue", "Blue", "#0000FF"),
            '<w:top w:val="single" w:sz="12" w:color="000000"/>': ("black", "auto"),
            '<w:top w:val="single" w:sz="12" w:color="4472C4" w:themeColor="accent1"/>': ("accent1", "Accent 1", "4472C4"),
        }
        for border, colours in cases.items():
            doc = self.bordered(border)
            for colour in colours:
                with self.subTest(border=border, colour=colour):
                    self.assertTrue(self.check(doc, "word_page_border", side="top", color=colour))
            with self.subTest(border=border, colour="red"):
                self.assertFalse(self.check(doc, "word_page_border", side="top", color="red"))

    def test_a_theme_colour_beside_another_value_shows_no_one_colour(self) -> None:
        # Word draws accent1, LibreOffice the stated red.
        doc = self.bordered('<w:top w:val="single" w:sz="12" w:color="FF0000" w:themeColor="accent1"/>')
        for colour in ("red", "accent1"):
            with self.subTest(colour=colour):
                self.assertFalse(self.check(doc, "word_page_border", side="top", color=colour))


class SeedContext:
    """The scorer's context as a selector comparing with the seed reads it: the seed alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


def hidden(runs: str) -> str:
    return runs.replace("<w:r>", "<w:r><w:rPr><w:vanish/></w:rPr>")


class FooterPageNumberShownTests(PageRuleCase):
    """What a footer's page number shows: not a hidden field, and one paragraph's alignment and dashes."""

    def footer(self, *paragraphs: str) -> OpenXmlPackage:
        footer = f'<w:ftr {NAMESPACES}>{"".join(paragraphs)}</w:ftr>'
        return self.document(
            paragraph("Body") + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            footer=footer,
        )

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, **params: object) -> bool:
        rule = RuleDefinition("word_footer_page_number", {"section_index": 1, **params}, id="test", error_message="test")
        return evaluate_rule("Word", doc, rule, SeedContext(seed)).passed

    def test_a_hidden_page_field_prints_no_number(self) -> None:
        centred = '<w:pPr><w:jc w:val="center"/></w:pPr>'
        doc = self.footer(f"<w:p>{centred}{hidden(text_run('- ') + page_field() + text_run(' -'))}</w:p>")
        self.assertFalse(self.check(doc, "word_footer_page_number", section_index=1))
        self.assertFalse(
            self.check(doc, "word_footer_page_number", section_index=1, alignment="center", decoration="dash")
        )
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1, expected_present=False))
        # LibreOffice prints a field whose begin character alone is hidden.
        begin_hidden = hidden('<w:r><w:fldChar w:fldCharType="begin"/></w:r>') + page_field().split("</w:r>", 1)[1]
        doc = self.footer(f"<w:p>{centred}{begin_hidden}</w:p>")
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1))
        self.assertFalse(self.check(doc, "word_footer_page_number", section_index=1, expected_present=False))

    def test_a_hidden_dash_does_not_decorate_the_number(self) -> None:
        doc = self.footer(f"<w:p>{hidden(text_run('- '))}{page_field()}{hidden(text_run(' -'))}</w:p>")
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1))
        self.assertFalse(self.check(doc, "word_footer_page_number", section_index=1, decoration="dash"))

    def test_non_breaking_hyphens_are_dashes(self) -> None:
        for left, right in (
            ('<w:r><w:noBreakHyphen/><w:t xml:space="preserve"> </w:t></w:r>', '<w:r><w:t xml:space="preserve"> </w:t><w:noBreakHyphen/></w:r>'),
            (text_run("\u2011 "), text_run(" \u2011")),
            (text_run("\u2010 "), text_run(" \u2010")),
        ):
            with self.subTest(left=left):
                doc = self.footer(f"<w:p>{left}{page_field()}{right}</w:p>")
                self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1, decoration="dash"))

    def test_alignment_and_decoration_have_to_hold_for_one_paragraph(self) -> None:
        centred_plain = f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{page_field()}</w:p>'
        left_dashed = f'<w:p><w:pPr><w:jc w:val="left"/></w:pPr>{text_run("- ")}{page_field()}{text_run(" -")}</w:p>'
        doc = self.footer(centred_plain, left_dashed)
        self.assertFalse(
            self.check(doc, "word_footer_page_number", section_index=1, alignment="center", decoration="dash")
        )
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1, alignment="left", decoration="dash"))
        self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1, alignment="center"))

    def test_a_page_number_added_beside_the_seed_one_answers_neither_way(self) -> None:
        plain = f'<w:p><w:pPr><w:jc w:val="left"/></w:pPr>{page_field()}</w:p>'
        asked = f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{text_run("- ")}{page_field()}{text_run(" -")}</w:p>'
        tiny = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        decoy = asked.replace("<w:r>", f"<w:r>{tiny}")
        seed = self.footer(plain)
        params = {"alignment": "center", "decoration": "dash"}
        self.assertFalse(self.score(self.footer(plain, decoy), seed, **params))
        self.assertTrue(self.score(self.footer(asked), seed, **params))
        self.assertFalse(self.score(seed, seed, **params))
        self.assertFalse(self.score(seed, self.footer(plain), **params))
        # A seed without a page number has none a copy could stand in for; dashes nobody sees decorate nothing.
        bare = self.footer(paragraph("Footer"))
        self.assertTrue(self.score(self.footer(paragraph("Footer"), asked), bare, **params))
        self.assertFalse(self.score(self.footer(paragraph("Footer"), decoy), bare, **params))

    def test_a_page_number_the_applications_print_differently_fails_both_ways(self) -> None:
        def field(instruction: str, hide: set[str]) -> str:
            def run(kind: str, content: str) -> str:
                properties = "<w:rPr><w:vanish/></w:rPr>" if kind in hide else ""
                return f"<w:r>{properties}{content}</w:r>"

            return (
                run("begin", '<w:fldChar w:fldCharType="begin"/>')
                + run("instruction", f'<w:instrText xml:space="preserve"> {instruction} </w:instrText>')
                + run("separate", '<w:fldChar w:fldCharType="separate"/>')
                + run("result", "<w:t>3</w:t>")
                + run("end", '<w:fldChar w:fldCharType="end"/>')
            )

        # Shown: both print the number (True), neither does (False), only one of them does (None).
        for instruction, hide, shown in (
            ("PAGE", {"instruction"}, False),
            ("PAGE", {"result"}, True),
            ("PAGE \\* MERGEFORMAT", {"instruction"}, None),
            ("PAGE \\* MERGEFORMAT", {"result"}, None),
        ):
            with self.subTest(instruction=instruction, hide=hide):
                doc = self.footer(f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{field(instruction, hide)}</w:p>')
                present = self.check(doc, "word_footer_page_number", section_index=1)
                absent = self.check(doc, "word_footer_page_number", section_index=1, expected_present=False)
                centred = self.check(doc, "word_footer_page_number", section_index=1, alignment="center")
                self.assertEqual(present, shown is True)
                self.assertEqual(centred, shown is True)
                self.assertEqual(absent, shown is False)

    def test_a_page_number_copied_into_an_even_page_footer_answers_neither_way(self) -> None:
        plain = f'<w:p><w:pPr><w:jc w:val="left"/></w:pPr>{text_run("Report | Page ")}{page_field()}</w:p>'
        centred = plain.replace('w:val="left"', 'w:val="center"')
        tiny = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        even_and_odd = f"<w:settings {NAMESPACES}><w:evenAndOddHeaders/></w:settings>"
        body = paragraph("Body") + (
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="even" r:id="rId2"/></w:sectPr>'
        )

        def odd_and_even(odd: str, even: str) -> OpenXmlPackage:
            return self.document(
                body, settings=even_and_odd, footer=f"<w:ftr {NAMESPACES}>{odd}</w:ftr>", footer2=f"<w:ftr {NAMESPACES}>{even}</w:ftr>"
            )

        seed = self.footer(plain)
        decoy = odd_and_even(plain, centred.replace("<w:r>", f"<w:r>{tiny}"))
        self.assertFalse(self.score(decoy, seed, alignment="center"))
        self.assertFalse(self.score(decoy, seed, alignment="left"))
        # Both pages centred alike, or an even-page footer the task asks for read on its own, answer.
        self.assertTrue(self.score(odd_and_even(centred, centred), seed, alignment="center"))
        even_asked = odd_and_even(plain, centred)
        self.assertTrue(self.score(even_asked, seed, footer_reference_types=["even"], alignment="center"))
        self.assertTrue(self.score(even_asked, seed, footer_reference_types=["default"], alignment="left"))

    def test_a_copy_in_the_number_s_own_paragraph_answers_neither_way(self) -> None:
        tiny = '<w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
        plain = f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{page_field()}</w:p>'
        copy = (text_run("-") + page_field() + text_run("-")).replace("<w:r>", f"<w:r>{tiny}")
        seed = self.footer(plain)
        self.assertFalse(self.score(self.footer(plain.replace("</w:p>", f"{copy}</w:p>")), seed, decoration="dash"))
        dashed = f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{text_run("- ")}{page_field()}{text_run(" -")}</w:p>'
        self.assertTrue(self.score(self.footer(dashed), seed, decoration="dash"))
        # "Page 3 of 4" prints one page number.
        of = f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{text_run("- Page ")}{page_field()}{text_run(" of ")}'
        of += f'{page_field("NUMPAGES")}{text_run(" -")}</w:p>'
        self.assertTrue(self.score(self.footer(of), seed, alignment="center"))

    def test_dashes_nobody_sees_decorate_nothing(self) -> None:
        for label, properties, background, decorated in (
            ("white and 1 pt", '<w:color w:val="FFFFFF"/><w:sz w:val="2"/>', "", False),
            ("1 pt", '<w:sz w:val="2"/>', "", False),
            ("white", '<w:color w:val="FFFFFF"/>', "", False),
            ("white on a dark highlight", '<w:color w:val="FFFFFF"/><w:highlight w:val="darkBlue"/>', "", True),
            ("white on a yellow page", '<w:color w:val="FFFFFF"/>', '<w:background w:color="FFFF00"/>', True),
        ):
            with self.subTest(label=label):
                left, right = (text_run(dash).replace("<w:r>", f"<w:r><w:rPr>{properties}</w:rPr>") for dash in ("- ", " -"))
                doc = self.document(
                    paragraph("Body") + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
                    footer=f'<w:ftr {NAMESPACES}><w:p>{left}{page_field()}{right}</w:p></w:ftr>',
                    background=background,
                )
                self.assertEqual(self.check(doc, "word_footer_page_number", section_index=1, decoration="dash"), decorated)
                self.assertTrue(self.check(doc, "word_footer_page_number", section_index=1))

    def test_a_hidden_seed_page_number_beside_a_copy_answers_neither_way(self) -> None:
        plain = f'<w:p><w:pPr><w:jc w:val="left"/></w:pPr>{text_run("Report | Page ")}{page_field()}</w:p>'
        centred = plain.replace('w:val="left"', 'w:val="center"')
        seed = self.footer(plain)
        self.assertFalse(self.score(self.footer(hidden(plain), centred), seed, alignment="center"))
        self.assertTrue(self.score(self.footer(centred), seed, alignment="center"))

    def test_iso_text_directions_read_as_libreoffice_lays_them_out(self) -> None:
        for value, direction in (
            ("rl", "vertical"), ("lr", "vertical"), ("rlV", "vertical"), ("lrV", "vertical"),
            ("tb", "horizontal"), ("tbV", "horizontal"),
        ):
            doc = self.document(paragraph("Body") + f'<w:sectPr><w:textDirection w:val="{value}"/></w:sectPr>')
            other = "horizontal" if direction == "vertical" else "vertical"
            with self.subTest(value=value):
                self.assertTrue(self.check(doc, "word_text_direction", section_index=1, expected_direction=direction))
                self.assertFalse(self.check(doc, "word_text_direction", section_index=1, expected_direction=other))

