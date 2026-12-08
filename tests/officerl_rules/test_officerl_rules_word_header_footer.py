from __future__ import annotations

import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from PIL import Image

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import (
    header_footer,
    page,
    table,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "urn:schemas-microsoft-com:vml"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
NAMESPACES = (
    f'xmlns:w="{W}" xmlns:r="{R}" xmlns:v="{V}" xmlns:wp="{WP}" '
    f'xmlns:mc="{MC}"'
)


def paragraph(text: str = "", *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


def field(instruction: str, result: str = "1") -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f"<w:r><w:instrText>{instruction}</w:instrText></w:r>"
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


HEADER = f"""<w:hdr {NAMESPACES}>
  <w:p>
    <w:pPr><w:pStyle w:val="HeaderStyle"/><w:ptab w:alignment="center"/><w:ptab w:alignment="right"/>
      <w:pBdr><w:bottom w:val="single" w:sz="8" w:color="C00000"/></w:pBdr>
    </w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="黑体"/><w:sz w:val="22"/><w:color w:val="C00000"/><w:b/></w:rPr><w:t>Quarterly Report</w:t></w:r>
    {field("PAGE \\* MERGEFORMAT")}
    <w:r><w:drawing><wp:inline><wp:extent cx="360000" cy="720000"/>
      <a:graphic xmlns:a="{A}"><a:graphicData><pic:pic xmlns:pic="{PIC}"><pic:blipFill><a:blip r:embed="rIdLogo"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
    </wp:inline></w:drawing></w:r>
    <w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" fillcolor="#D8D8D8" style="rotation:315">
      <v:fill opacity="18%"/><v:textpath style="font-family:微软雅黑;font-size:48pt" string="CONFIDENTIAL"/>
    </v:shape></w:pict></w:r>
  </w:p>
</w:hdr>"""

PLAIN_HEADER = f"""<w:hdr {NAMESPACES}>{paragraph("Plain Header")}</w:hdr>"""
EMPTY_HEADER = f"""<w:hdr {NAMESPACES}>{paragraph()}</w:hdr>"""


def filled_rectangle(
    cx: int, cy: int, fill: str = '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>', body: str = ""
) -> str:
    """The graphic of a DrawingML rectangle painting ``fill`` and no outline, ``body`` in its ``wps:bodyPr``."""
    return (
        f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{WPS}"><wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/>'
        f'<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{fill}<a:ln><a:noFill/></a:ln></wps:spPr>'
        f"<wps:bodyPr>{body}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>"
    )


def drawing_header(width_cm: float) -> str:
    cx = round(width_cm * 360000)
    return (
        f"<w:hdr {NAMESPACES}><w:p><w:r><w:drawing><wp:inline>"
        f'<wp:extent cx="{cx}" cy="360000"/><wp:docPr id="1" name="Shape 1"/>{filled_rectangle(cx, 360000)}'
        "</wp:inline></w:drawing></w:r></w:p></w:hdr>"
    )


FOOTER = f"""<w:ftr {NAMESPACES}>{paragraph(runs=field("NUMPAGES", "4"))}</w:ftr>"""

STYLES = f"""<w:styles {NAMESPACES}>
  <w:style w:type="paragraph" w:styleId="HeaderStyle"><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
</w:styles>"""


class HeaderFooterRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        parts: dict[str, str] | None = None,
        settings: str | None = None,
        styles: str = STYLES,
        files: dict[str, str | bytes] | None = None,
        theme: bool = False,
        background: str = "",
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        parts = parts or {}
        relationships = []
        for index, part_path in enumerate(parts, start=1):
            kind = "header" if part_path.startswith("word/header") else "footer"
            relationships.append(
                f'<Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{Path(part_path).name}"/>'
            )
        if theme:
            relationships.append(
                f'<Relationship Id="rIdTheme" Type="{THEME_REL}" Target="theme/theme1.xml"/>'
            )
            files = {**(files or {}), "word/theme/theme1.xml": THEME}
        relationships.append(f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>')
        if settings is not None:
            relationships.append(f'<Relationship Id="rIdSettings" Type="{R}/settings" Target="settings.xml"/>')
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}>{background}<w:body>{body}</w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(relationships)
                + "</Relationships>",
            )
            archive.writestr("word/styles.xml", styles)
            if settings is not None:
                archive.writestr("word/settings.xml", settings)
            for part_path, content in parts.items():
                archive.writestr(part_path, content)
            for file_path, content in (files or {}).items():
                archive.writestr(file_path, content)
        return OpenXmlPackage(path)

    def standard_document(self) -> OpenXmlPackage:
        first_section = (
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>'
            '<w:headerReference w:type="first" r:id="rId2"/>'
            '<w:footerReference w:type="default" r:id="rId4"/><w:titlePg/></w:sectPr>'
        )
        final_section = (
            '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/>'
            '<w:pgNumType w:fmt="lowerRoman"/></w:sectPr>'
        )
        return self.document(
            paragraph("First body", properties=first_section)
            + paragraph("Second body")
            + final_section,
            parts={
                "word/header1.xml": HEADER,
                "word/header2.xml": EMPTY_HEADER,
                "word/header3.xml": PLAIN_HEADER,
                "word/footer1.xml": FOOTER,
            },
            files={
                "word/_rels/header1.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rIdLogo" Type="{IMAGE_REL}" Target="media/logo.png"/>'
                    "</Relationships>"
                ),
                "word/media/logo.png": b"logo",
            },
        )

    def check(self, module, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in module.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SelectionAndContentTests(HeaderFooterRuleCase):
    def test_section_reference_and_anchor_selection(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                section_index=1,
                reference_types=["default"],
                all_texts=["Quarterly Report"],
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_part",
                part_kind="header",
                section_index=1,
                reference_types=["first"],
                expected_empty=True,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                text="Second body",
                all_texts=["Plain Header"],
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                section_index=9,
                all_texts=["Quarterly Report"],
            )
        )

    def test_all_requirements_must_match_the_same_part(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["quarterly report"],
                case_sensitive=False,
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["Quarterly Report", "Plain Header"],
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["Quarterly Report"],
                any_texts=["missing", "Report"],
            )
        )

    def test_visible_text_excludes_field_instructions(self) -> None:
        doc = self.standard_document()
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["PAGE"],
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["1"],
            )
        )

    def test_unreferenced_header_part_is_not_selected(self) -> None:
        doc = self.document(
            paragraph("Body") + "<w:sectPr/>",
            parts={"word/header1.xml": HEADER},
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_text",
                part_kind="header",
                all_texts=["Quarterly Report"],
            )
        )

    def test_part_picture_and_presence(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_part",
                part_kind="header",
                section_index=1,
                contains_picture=True,
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_part",
                part_kind="header",
                expected_empty=True,
                contains_picture=True,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_part",
                part_kind="footer",
                section_index=1,
                reference_types=["first"],
                expected_present=False,
            )
        )

    def test_part_picture_ignores_inactive_alternate_content_fallback(self) -> None:
        header = f"""<w:hdr {NAMESPACES}><w:p><w:r>
          <mc:AlternateContent>
            <mc:Choice Requires="wp"><w:t>Active text</w:t></mc:Choice>
            <mc:Fallback><w:pict><v:shape/></w:pict></mc:Fallback>
          </mc:AlternateContent>
        </w:r></w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_part",
                part_kind="header",
                contains_picture=False,
            )
        )


class PartPresenceTests(HeaderFooterRuleCase):
    def header_document(self, header: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": header},
        )

    def test_a_part_left_with_only_empty_paragraphs_is_no_header(self) -> None:
        for header in (
            EMPTY_HEADER,
            f"<w:hdr {NAMESPACES}>"
            '<w:p><w:pPr><w:pStyle w:val="HeaderStyle"/></w:pPr></w:p>'
            '<w:p><w:r><w:t xml:space="preserve">  </w:t></w:r></w:p></w:hdr>',
        ):
            with self.subTest(header=header):
                doc = self.header_document(header)
                self.assertTrue(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_present=False)
                )
                self.assertFalse(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_present=True)
                )

    def test_text_a_field_or_a_drawing_makes_the_part_present(self) -> None:
        for header in (
            PLAIN_HEADER,
            f"<w:hdr {NAMESPACES}>{paragraph(runs=field('PAGE', ''))}</w:hdr>",
            f'<w:hdr {NAMESPACES}><w:p><w:r><w:pict><v:shape id="WordPictureWatermark1"/></w:pict></w:r></w:p></w:hdr>',
        ):
            with self.subTest(header=header):
                doc = self.header_document(header)
                self.assertTrue(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_present=True)
                )
                self.assertFalse(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_present=False)
                )


class FieldAndFormatTests(HeaderFooterRuleCase):
    def test_field_names_are_exact_words(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="header",
                field_name="PAGE",
                field_switch="MERGEFORMAT",
                required_text="Quarterly Report",
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="footer",
                field_name="PAGE",
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="header",
                field_name="PAGE",
                required_text="PAGE",
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="footer",
                field_name="NUMPAGES",
            )
        )

    def test_a_field_absent_is_asked_of_every_selected_part(self) -> None:
        # The empty first-page header does not remove PAGE from the default header beside it.
        doc = self.standard_document()
        self.assertFalse(
            self.check(header_footer, doc, "word_header_footer_field", part_kind="header", field_name="PAGE", expected_present=False)
        )
        self.assertTrue(
            self.check(
                header_footer, doc, "word_header_footer_field",
                part_kind="header", field_name="PAGE", section_index=2, expected_present=False,
            )
        )
        self.assertTrue(
            self.check(header_footer, doc, "word_header_footer_field", part_kind="footer", field_name="PAGE", expected_present=False)
        )

    def test_field_options_stay_with_the_named_field(self) -> None:
        scoped = f"""<w:hdr {NAMESPACES}><w:p>
          {field("PAGE", "3")}
          {field("DOCPROPERTY OtherProp \\* MERGEFORMAT", "value")}
        </w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": scoped},
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="header",
                field_name="PAGE",
                field_switch="MERGEFORMAT",
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="header",
                field_name="PAGE",
                property_name="OtherProp",
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_field",
                part_kind="header",
                field_name="DOCPROPERTY",
                field_switch="MERGEFORMAT",
                property_name="OtherProp",
            )
        )

    def test_font_and_paragraph_properties(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Quarterly Report",
                font="Calibri",
                font_slot="ascii",
                size=11,
                color="C00000",
                bold=True,
            )
        )
        # Latin text shows no East Asian font, whatever the East Asian slot names.
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Quarterly Report",
                font="黑体",
            )
        )
        # Without required_text the size is the headers' own: the page number
        # beside the title, and the plain header, are 10 pt.
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                size=11,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_paragraph",
                part_kind="header",
                alignment="center",
                bottom_border=True,
                border_side="bottom",
                border_size_points=1,
                border_style="single",
                border_color="C00000",
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_paragraph",
                part_kind="header",
                alignment="right",
                bottom_border=True,
            )
        )

    def test_font_properties_belong_to_the_selected_text_runs(self) -> None:
        mixed_header = f"""<w:hdr {NAMESPACES}>
          <w:p>
            <w:pPr><w:rPr><w:b/></w:rPr></w:pPr>
            <w:r><w:rPr><w:color w:val="C00000"/><w:b/></w:rPr><w:t>Other</w:t></w:r>
            <w:r><w:rPr><w:color w:val="000000"/><w:b w:val="false"/></w:rPr><w:t>Target</w:t></w:r>
          </w:p>
        </w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": mixed_header},
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Target",
                color="C00000",
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Target",
                bold=True,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Target",
                color="000000",
                bold=False,
                italic=False,
            )
        )

        split_header = f"""<w:hdr {NAMESPACES}><w:p>
          <w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>Split </w:t></w:r>
          <w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>Target</w:t></w:r>
        </w:p></w:hdr>"""
        split_doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": split_header},
        )
        self.assertFalse(
            self.check(
                header_footer,
                split_doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Split Target",
                color="C00000",
            )
        )

    def test_font_without_required_text_describes_the_whole_part(self) -> None:
        header = f"""<w:hdr {NAMESPACES}><w:p>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/></w:rPr><w:t>某</w:t></w:r>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体"/></w:rPr><w:t>公司年度工作报告</w:t></w:r>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/></w:rPr><w:t>ACME</w:t></w:r>
        </w:p></w:hdr>"""
        footer = f"""<w:ftr {NAMESPACES}><w:p>
          <w:r><w:t xml:space="preserve">第 </w:t></w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
          <w:r><w:t xml:space="preserve"> 页</w:t></w:r>
        </w:p></w:ftr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="default" r:id="rId2"/></w:sectPr>',
            parts={"word/header1.xml": header, "word/footer1.xml": footer},
        )

        def font(**params: object) -> bool:
            return self.check(header_footer, doc, "word_header_footer_font", **params)

        # One 黑体 character does not make a 黑体 header; the Latin run is asked
        # for no East Asian font, as the header's text shows Chinese.
        self.assertFalse(font(part_kind="header", font="黑体"))
        self.assertTrue(font(part_kind="header", required_text="某", font="黑体"))
        self.assertTrue(font(part_kind="header", font="Arial", font_slot="ascii"))
        # A bold page number alone is not a bold footer.
        self.assertFalse(font(part_kind="footer", bold=True))
        self.assertTrue(font(part_kind="footer", size=10))
        self.assertTrue(font(part_kind="footer", required_text="1", bold=True))

    def test_font_slot_follows_the_required_text_characters(self) -> None:
        header = f"""<w:hdr {NAMESPACES}><w:p>
          <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/></w:rPr><w:t>ACME公司年度报告</w:t></w:r>
        </w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )

        def font(text: str, expected: str) -> bool:
            return self.check(
                header_footer, doc, "word_header_footer_font",
                part_kind="header", required_text=text, font=expected,
            )

        self.assertTrue(font("ACME", "Arial"))
        self.assertFalse(font("ACME", "黑体"))
        self.assertTrue(font("公司", "黑体"))
        self.assertTrue(font("ACME公司", "黑体"))

    def test_style_toggle_inversion_and_direct_override(self) -> None:
        styles = f"""<w:styles {NAMESPACES}>
          <w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:b/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="Derived">
            <w:basedOn w:val="Base"/><w:rPr><w:b/></w:rPr>
          </w:style>
          <w:style w:type="character" w:styleId="Strong"><w:rPr><w:b/></w:rPr></w:style>
        </w:styles>"""
        styled = f"""<w:hdr {NAMESPACES}><w:p>
          <w:pPr><w:pStyle w:val="Derived"/></w:pPr>
          <w:r><w:t>Inherited</w:t></w:r>
          <w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>Inverted</w:t></w:r>
          <w:r><w:rPr><w:rStyle w:val="Strong"/><w:b/></w:rPr><w:t>Direct</w:t></w:r>
        </w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": styled},
            styles=styles,
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Inverted",
                bold=False,
                italic=False,
            )
        )
        # A style based on a bold style inherits bold rather than toggling it off.
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Inherited",
                bold=True,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="header",
                required_text="Direct",
                bold=True,
            )
        )

    def test_logical_alignment_aliases(self) -> None:
        logical = f"""<w:hdr {NAMESPACES}>
          {paragraph("Logical", properties='<w:jc w:val="start"/>')}
        </w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": logical},
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_paragraph",
                part_kind="header",
                required_text="Logical",
                alignment="left",
            )
        )
    def test_drawing_uses_unqualified_emu_extent(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_drawing",
                part_kind="header",
                dimension="width",
                expected_cm=1,
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_drawing",
                part_kind="header",
                dimension="width",
                expected_cm=0.97,
                comparison="equals",
            )
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_drawing",
                part_kind="header",
                dimension="height",
                expected_cm=3,
                comparison="less_than",
            )
        )

    def test_drawing_uses_only_the_active_alternate_content_branch(self) -> None:
        header = f"""<w:hdr {NAMESPACES}><w:p><w:r>
          <mc:AlternateContent>
            <mc:Choice Requires="wp"><w:drawing><wp:inline>
              <wp:extent cx="360000" cy="720000"/>{filled_rectangle(360000, 720000)}
            </wp:inline></w:drawing></mc:Choice>
            <mc:Fallback><w:drawing><wp:inline>
              <wp:extent cx="3240000" cy="720000"/>{filled_rectangle(3240000, 720000)}
            </wp:inline></w:drawing></mc:Fallback>
          </mc:AlternateContent>
        </w:r></w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_drawing",
                part_kind="header",
                dimension="width",
                expected_cm=1,
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_drawing",
                part_kind="header",
                dimension="width",
                expected_cm=9,
            )
        )


class WatermarkTests(HeaderFooterRuleCase):
    def test_watermark_properties_share_one_shape(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_watermark",
                part_kind="header",
                section_index=1,
                reference_types=["default"],
                expected_text="CONFIDENTIAL",
                text_comparison="equals",
                font="微软雅黑",
                font_size="48pt",
                fill_color="D8D8D8",
                opacity=0.18,
                rotation_present=True,
            )
        )
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_watermark",
                part_kind="header",
                expected_text="CONFIDENTIAL",
                font="宋体",
            )
        )

    def test_ordinary_header_text_is_not_a_watermark(self) -> None:
        doc = self.standard_document()
        self.assertFalse(
            self.check(
                header_footer,
                doc,
                "word_header_watermark",
                part_kind="header",
                section_index=2,
                expected_text="Plain",
            )
        )

    def test_picture_watermark_is_structural(self) -> None:
        picture = f"""<w:hdr {NAMESPACES}><w:p><w:r><w:pict>
          <v:shape id="PowerPlusWaterMarkObject2"><v:imagedata/></v:shape>
        </w:pict></w:r></w:p></w:hdr>"""
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": picture},
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_watermark",
                part_kind="header",
                contains_picture=True,
            )
        )

    def test_a_drawingml_picture_behind_the_body_text_is_a_picture_watermark(self) -> None:
        def anchored(position: str, *, behind: str = "1", cy: int = 2636520) -> str:
            return (
                f'<w:hdr {NAMESPACES}><w:p><w:r><w:drawing>'
                f'<wp:anchor simplePos="0" behindDoc="{behind}" relativeHeight="2" locked="0" layoutInCell="1" allowOverlap="1">'
                f'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
                f'{position}<wp:extent cx="5273040" cy="{cy}"/><wp:wrapNone/><wp:docPr id="1" name="Picture 1"/>'
                f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}">'
                '<pic:blipFill><a:blip r:embed="rIdLogo"><a:lum bright="70000" contrast="-70000"/></a:blip></pic:blipFill>'
                "</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:hdr>"
            )

        def doc(header: str) -> OpenXmlPackage:
            return self.document(
                paragraph("Body")
                + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="12240" w:h="15840"/>'
                '<w:pgMar w:top="1440" w:bottom="1440" w:left="1800" w:right="1800" w:header="720"/></w:sectPr>',
                parts={"word/header1.xml": header},
                files={
                    "word/_rels/header1.xml.rels": (
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rIdLogo" Type="{IMAGE_REL}" Target="media/logo.png"/>'
                        "</Relationships>"
                    ),
                    "word/media/logo.png": b"logo",
                },
            )

        centred = '<wp:positionV relativeFrom="margin"><wp:align>center</wp:align></wp:positionV>'
        # As LibreOffice saves Word's picture watermark, and as it authors one from the header paragraph.
        for position in (centred, '<wp:positionV relativeFrom="paragraph"><wp:posOffset>635</wp:posOffset></wp:positionV>'):
            with self.subTest(position=position):
                watermark = doc(anchored(position))
                self.assertTrue(self.check(header_footer, watermark, "word_header_watermark", part_kind="header", contains_picture=True))
                self.assertTrue(
                    self.check(
                        header_footer, watermark, "word_header_watermark",
                        part_kind="header", contains_picture=True, rotation_present=False,
                    )
                )
                self.assertFalse(
                    self.check(header_footer, watermark, "word_header_watermark", part_kind="header", expected_text="CONFIDENTIAL")
                )
        # In front of the text, or a small logo kept within the header band, is no watermark.
        logo_band = '<wp:positionV relativeFrom="page"><wp:posOffset>300000</wp:posOffset></wp:positionV>'
        for header in (anchored(centred, behind="0"), anchored(logo_band, cy=360000)):
            with self.subTest(header=header):
                self.assertFalse(
                    self.check(header_footer, doc(header), "word_header_watermark", part_kind="header", contains_picture=True)
                )

    def test_vml_fixed_point_opacity(self) -> None:
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": HEADER.replace('opacity="18%"', 'opacity="32768f"')},
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_watermark",
                part_kind="header",
                opacity=0.5,
            )
        )


class VmlWatermarkPropertyTests(HeaderFooterRuleCase):
    def watermark(self, shape_attributes: str, textpath_style: str, fill: str = "") -> OpenXmlPackage:
        header = (
            f'<w:hdr {NAMESPACES}><w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" '
            f'style="rotation:315" {shape_attributes}>{fill}'
            f'<v:textpath style="{textpath_style}" string="DRAFT"/></v:shape></w:pict></w:r></w:p></w:hdr>'
        )
        return self.document(
            paragraph("Body") + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )

    def matches(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(header_footer, doc, "word_header_watermark", part_kind="header", **params)

    def test_the_text_size_is_a_number_of_points(self) -> None:
        doc = self.watermark('fillcolor="silver"', "font-family:&quot;Arial Black&quot;;font-size:54pt")
        self.assertTrue(self.matches(doc, font_size="54pt"))
        self.assertTrue(self.matches(doc, font_size="54"))
        for size in ("5", "4", "5pt", "36pt"):
            with self.subTest(size=size):
                self.assertFalse(self.matches(doc, font_size=size))

    def test_the_font_is_the_whole_family_name(self) -> None:
        doc = self.watermark('fillcolor="silver"', "font-family:&quot;Arial Black&quot;;font-size:54pt")
        self.assertTrue(self.matches(doc, font="Arial Black"))
        self.assertFalse(self.matches(doc, font="Arial"))
        self.assertTrue(self.matches(self.watermark("", "font-family:宋体;font-size:1pt"), font="SimSun"))

    def test_a_named_or_short_hex_fill_is_the_colour_it_paints(self) -> None:
        for attributes, colour in (
            ('fillcolor="silver"', "C0C0C0"),
            ('fillcolor="#ccc"', "#CCCCCC"),
            ('fillcolor="#bfbfbf [2412]"', "BFBFBF"),
            ("", "FFFFFF"),
        ):
            with self.subTest(attributes=attributes):
                doc = self.watermark(attributes, "font-family:Calibri;font-size:40pt")
                self.assertTrue(self.matches(doc, fill_color=colour))
                self.assertFalse(self.matches(doc, fill_color="000000"))
        self.assertTrue(
            self.matches(self.watermark('fillcolor="silver"', "font-size:40pt"), fill_color="silver")
        )
        unfilled = self.watermark('fillcolor="silver" filled="f"', "font-size:40pt")
        self.assertFalse(self.matches(unfilled, fill_color="C0C0C0"))

    def test_a_fill_stating_no_opacity_is_opaque(self) -> None:
        doc = self.watermark('fillcolor="silver"', "font-size:40pt")
        self.assertTrue(self.matches(doc, opacity=1.0))
        self.assertFalse(self.matches(doc, opacity=0.5))
        half = self.watermark('fillcolor="silver"', "font-size:40pt", fill='<v:fill opacity=".5"/>')
        self.assertTrue(self.matches(half, opacity=0.5))

    def test_an_opacity_libreoffice_saved_a_hundredth_lower_still_matches(self) -> None:
        saved = self.watermark('fillcolor="silver"', "font-size:40pt", fill='<v:fill opacity="0.17"/>')
        self.assertTrue(self.matches(saved, opacity=0.18))
        self.assertFalse(self.matches(saved, opacity=0.2))

    def test_an_opacity_two_libreoffice_saves_lowered_still_matches(self) -> None:
        # LibreOffice writes it a hundredth lower on each save: 0.18, then 0.17, then 0.16.
        saved_twice = self.watermark('fillcolor="silver"', "font-size:40pt", fill='<v:fill opacity="0.16"/>')
        self.assertTrue(self.matches(saved_twice, opacity=0.18))
        self.assertFalse(self.matches(saved_twice, opacity=0.19))
        made_in_libreoffice = self.watermark('fillcolor="silver"', "font-size:40pt", fill='<v:fill opacity="0.12"/>')
        self.assertTrue(self.matches(made_in_libreoffice, opacity=0.14))
        self.assertFalse(self.matches(made_in_libreoffice, opacity=0.15))


class OwnershipAndMigrationTests(HeaderFooterRuleCase):
    def test_table_header_rule_lives_in_table_module(self) -> None:
        table_xml = (
            '<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>'
            + paragraph("cell")
            + "</w:tc></w:tr></w:tbl>"
        )
        doc = self.document(table_xml + '<w:sectPr w:rsidR="1"/>')
        self.assertTrue(
            self.check(
                table,
                doc,
                "word_table_header_row",
                table_index=1,
            )
        )

    def test_page_number_format_uses_the_ooxml_default(self) -> None:
        doc = self.document('<w:sectPr><w:pgNumType w:start="1"/></w:sectPr>')
        self.assertTrue(
            self.check(
                page,
                doc,
                "word_section_page_number",
                format="decimal",
            )
        )

    def test_contract_fragments_follow_catalog_schema(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        validator = Draft202012Validator(schema)
        names = {
            "header_footer_content.json",
            "header_footer_format.json",
            "header_footer_watermark.json",
            "page_layout.json",
            "page_numbering.json",
            "table_structure.json",
        }
        for path in sorted(
            (root / "taskgen/core/rule_contracts/contracts/word").glob("*.json")
        ):
            if path.name not in names:
                continue
            with self.subTest(path=path.name):
                self.assertEqual(
                    list(validator.iter_errors(json.loads(path.read_text()))),
                    [],
                )


class RenderedEffectTests(HeaderFooterRuleCase):
    def watermark(self, style: str) -> OpenXmlPackage:
        header = (
            f'<w:hdr {NAMESPACES}><w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" '
            f'style="{style}" fillcolor="silver"><v:textpath string="CONFIDENTIAL"/>'
            "</v:shape></w:pict></w:r></w:p></w:hdr>"
        )
        return self.document(
            paragraph("Body")
            + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )

    def rotated(self, doc: OpenXmlPackage, expected: bool) -> bool:
        return self.check(
            header_footer,
            doc,
            "word_header_watermark",
            part_kind="header",
            section_index=1,
            expected_text="CONFIDENTIAL",
            rotation_present=expected,
        )

    def test_a_zero_rotation_leaves_the_watermark_level(self) -> None:
        level = self.watermark("position:absolute;rotation:0;width:400pt;height:100pt")
        self.assertFalse(self.rotated(level, True))
        self.assertTrue(self.rotated(level, False))
        for style in ("rotation:315", "width:400pt;rotation:-45", "rotation:20643840fd"):
            with self.subTest(style=style):
                self.assertTrue(self.rotated(self.watermark(style), True))

    def coloured_footer(self, color: str) -> OpenXmlPackage:
        footer = (
            f"<w:ftr {NAMESPACES}><w:p><w:r><w:rPr>{color}</w:rPr>"
            "<w:t>CivicBridge Solutions</w:t></w:r></w:p></w:ftr>"
        )
        return self.document(
            paragraph("Body")
            + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/footer1.xml": footer},
            theme=True,
        )

    def test_a_stale_value_beside_a_theme_text_colour_shows_no_one_colour(self) -> None:
        # Word paints text1 (black), LibreOffice the stale C00000.
        doc = self.coloured_footer('<w:color w:val="C00000" w:themeColor="text1"/>')
        common = {
            "part_kind": "footer",
            "section_index": 1,
            "reference_types": ["default"],
            "required_text": "CivicBridge Solutions",
        }
        for color in ("#C00000", "#000000"):
            with self.subTest(color=color):
                self.assertFalse(self.check(header_footer, doc, "word_header_footer_font", **common, color=color))
                self.assertFalse(self.check(header_footer, doc, "word_header_footer_font", part_kind="footer", color=color))
        cached = self.coloured_footer('<w:color w:val="000000" w:themeColor="text1"/>')
        self.assertTrue(self.check(header_footer, cached, "word_header_footer_font", **common, color="#000000"))
        self.assertTrue(self.check(header_footer, cached, "word_header_footer_font", **common, color="text1"))

    def test_a_tinted_theme_text_colour_matches_the_swatch(self) -> None:
        footer = (
            f"<w:ftr {NAMESPACES}><w:p><w:r><w:rPr>"
            '<w:color w:val="E2EFD9" w:themeColor="accent6" w:themeTint="33"/></w:rPr>'
            "<w:t>Tinted</w:t></w:r></w:p></w:ftr>"
        )
        doc = self.document(
            paragraph("Body")
            + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/footer1.xml": footer},
            theme=True,
        )
        self.assertTrue(
            self.check(
                header_footer,
                doc,
                "word_header_footer_font",
                part_kind="footer",
                section_index=1,
                required_text="Tinted",
                color="#E2EFD9",
            )
        )


    def bordered_header(self, stated: str) -> OpenXmlPackage:
        header = (
            f"<w:hdr {NAMESPACES}><w:p><w:pPr><w:pBdr>"
            f'<w:bottom w:val="single" w:sz="8" w:color="{stated}" w:themeColor="accent2" w:themeShade="BF"/>'
            "</w:pBdr></w:pPr><w:r><w:t>Running head</w:t></w:r></w:p></w:hdr>"
        )
        return self.document(
            paragraph("Body")
            + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
            theme=True,
        )

    def test_a_stale_value_beside_a_theme_paragraph_border_colour_shows_no_one_colour(self) -> None:
        # Word draws the shaded accent2 (C55A11), LibreOffice the stale 2F75B5.
        doc = self.bordered_header("2F75B5")
        common = {"part_kind": "header", "section_index": 1, "required_text": "Running head"}
        for color in ("2F75B5", "#C55A11"):
            for comparison in ("equals", "not_equals"):
                with self.subTest(color=color, comparison=comparison):
                    self.assertFalse(
                        self.check(
                            header_footer, doc, "word_header_footer_paragraph",
                            **common, border_color=color, border_comparison=comparison,
                        )
                    )
        cached = self.bordered_header("C55A11")
        self.assertTrue(
            self.check(header_footer, cached, "word_header_footer_paragraph", **common, border_color="#C55A11")
        )
        self.assertTrue(
            self.check(
                header_footer, cached, "word_header_footer_paragraph",
                **common, border_color="2F75B5", border_comparison="not_equals",
            )
        )


WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"


def wordart_header(
    *,
    behind: str = "1",
    warp: str = '<a:prstTxWarp prst="textPlain"/>',
    rotation: str = "18900000",
    run_properties: str = (
        '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="B7C9E2"/><w:sz w:val="72"/>'
        '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="b7c9e2"><w14:alpha w14:val="85000"/>'
        "</w14:srgbClr></w14:solidFill></w14:textFill>"
    ),
    text: str = "CONFIDENTIAL",
) -> str:
    """A header holding a DrawingML WordArt text box, the form LibreOffice saves a VML watermark in."""
    return (
        f'<w:hdr {NAMESPACES} xmlns:wps="{WPS}" xmlns:w14="{W14}" xmlns:a="{A}"><w:p><w:r>'
        '<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor behindDoc="{behind}" simplePos="0" relativeHeight="10" locked="0" layoutInCell="0" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
        '<wp:positionV relativeFrom="margin"><wp:align>center</wp:align></wp:positionV>'
        '<wp:extent cx="3429000" cy="657225"/><wp:wrapNone/><wp:docPr id="4" name=""/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm rot="{rotation}"><a:off x="0" y="0"/>'
        '<a:ext cx="3429000" cy="657360"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
        f"<wps:txbx><w:txbxContent><w:p><w:r><w:rPr>{run_properties}</w:rPr><w:t>{text}</w:t></w:r></w:p>"
        f"</w:txbxContent></wps:txbx><wps:bodyPr>{warp}<a:noAutofit/></wps:bodyPr></wps:wsp>"
        "</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"
        "<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r></w:p></w:hdr>"
    )


class DrawingMLWatermarkTests(HeaderFooterRuleCase):
    def doc(self, header: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body")
            + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )

    def watermark(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(
            header_footer,
            doc,
            "word_header_watermark",
            part_kind="header",
            section_index=1,
            reference_types=["default"],
            **params,
        )

    def test_wordart_behind_the_text_is_a_watermark(self) -> None:
        doc = self.doc(wordart_header())
        self.assertTrue(
            self.watermark(doc, expected_text="CONFIDENTIAL", text_comparison="equals", rotation_present=True)
        )
        self.assertTrue(self.watermark(doc, opacity=0.15))
        self.assertFalse(self.watermark(doc, opacity=0.25))
        self.assertTrue(self.watermark(doc, fill_color="#B7C9E2"))
        self.assertFalse(self.watermark(doc, fill_color="#2F75B5"))
        self.assertTrue(self.watermark(doc, font="Arial", font_size="36pt"))
        self.assertFalse(self.watermark(doc, font="Calibri"))
        self.assertFalse(self.watermark(doc, font_size="48pt"))
        self.assertFalse(self.watermark(doc, expected_text="DRAFT"))

    def test_a_level_wordart_is_not_rotated(self) -> None:
        doc = self.doc(wordart_header(rotation="0"))
        self.assertFalse(self.watermark(doc, expected_text="CONFIDENTIAL", rotation_present=True))
        self.assertTrue(self.watermark(doc, expected_text="CONFIDENTIAL", rotation_present=False))

    def test_a_text_colour_without_text_fill_is_read_from_the_run(self) -> None:
        doc = self.doc(wordart_header(run_properties='<w:color w:val="C0C0C0"/>'))
        self.assertTrue(self.watermark(doc, fill_color="#C0C0C0"))
        self.assertTrue(self.watermark(doc, opacity=1.0))

    def test_a_run_colour_the_applications_paint_apart_is_no_fill(self) -> None:
        # Word paints accent1 (4472C4), LibreOffice the stated C0C0C0.
        doc = self.document(
            paragraph("Body") + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": wordart_header(run_properties='<w:color w:val="C0C0C0" w:themeColor="accent1"/>')},
            theme=True,
        )
        for color in ("#C0C0C0", "#4472C4"):
            with self.subTest(color=color):
                self.assertFalse(self.watermark(doc, fill_color=color))

    def test_a_text_box_in_front_or_without_warp_is_header_content(self) -> None:
        for header in (wordart_header(behind="0"), wordart_header(warp="")):
            with self.subTest(header=header[-400:]):
                self.assertFalse(self.watermark(self.doc(header), expected_text="CONFIDENTIAL"))


class HeaderTextBoxTests(HeaderFooterRuleCase):
    """A header text box offered as an mc:Choice and its mc:Fallback shows its text once."""

    def test_header_text_box_text_is_read_once(self) -> None:
        box = f"<w:txbxContent>{paragraph('华北分公司')}</w:txbxContent>"
        header = (
            f'<w:hdr {NAMESPACES} xmlns:a="{A}" xmlns:wps="{WPS}">'
            + paragraph(runs=(
                '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="1" cy="1"/>'
                '<wp:docPr id="1" name="t"/><a:graphic><a:graphicData><wps:wsp><wps:txbx>'
                f"{box}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"
                f"</mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>{box}</v:textbox></v:shape></w:pict>"
                "</mc:Fallback></mc:AlternateContent></w:r>"
            ))
            + "</w:hdr>"
        )
        doc = self.document(
            paragraph("正文") + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/header1.xml": header},
        )
        self.assertTrue(
            self.check(
                header_footer, doc, "word_header_footer_text",
                part_kind="header", all_texts=["华北分公司"], comparison="equals",
            )
        )


class HeaderStyleBorderTests(HeaderFooterRuleCase):
    """A header border comes from the 页眉 style as much as from the paragraph."""

    BORDER_STYLES = f"""<w:styles {NAMESPACES}>
  <w:style w:type="paragraph" w:styleId="a3"><w:name w:val="header"/><w:pPr><w:pBdr>
    <w:bottom w:val="double" w:sz="12" w:space="1" w:color="FF0000"/></w:pBdr></w:pPr></w:style>
</w:styles>"""

    def header_document(self, header_paragraph: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{header_paragraph}</w:hdr>"},
            styles=self.BORDER_STYLES,
        )

    def test_the_header_style_border_counts(self) -> None:
        doc = self.header_document(paragraph("公司", properties='<w:pStyle w:val="a3"/>'))
        for params in (
            {"border_style": "double"},
            {"border_size_points": 1.5},
            {"border_color": "FF0000"},
            {"bottom_border": True},
        ):
            with self.subTest(**params):
                self.assertTrue(self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", **params))

    def test_nil_none_and_no_border_are_one_undrawn_value(self) -> None:
        for border in ('<w:bottom w:val="nil"/>', '<w:bottom w:val="none" w:sz="0" w:color="auto"/>', ""):
            properties = f'<w:pStyle w:val="a3"/><w:pBdr>{border}</w:pBdr>' if border else ""
            doc = self.header_document(paragraph("公司", properties=properties))
            for style in ("none", "nil"):
                with self.subTest(border=border, style=style):
                    self.assertTrue(
                        self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", border_style=style)
                    )
            self.assertFalse(
                self.check(
                    header_footer, doc, "word_header_footer_paragraph", part_kind="header",
                    border_size_points=1.5, border_comparison="not_equals",
                )
            )

    def test_an_automatic_border_colour_is_black(self) -> None:
        doc = self.header_document(
            paragraph("公司", properties='<w:pBdr><w:bottom w:val="single" w:sz="4" w:color="auto"/></w:pBdr>')
        )
        self.assertTrue(
            self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", border_color="000000")
        )


class MustNotDirectionCoversEveryPartTests(HeaderFooterRuleCase):
    """A must-not header/footer direction has to hold for every selected part."""

    def two_header_document(self, first_header: str, second_header: str) -> OpenXmlPackage:
        return self.document(
            paragraph("First", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>')
            + paragraph("Second")
            + '<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>',
            parts={"word/header1.xml": first_header, "word/header2.xml": second_header},
        )

    def test_an_empty_part_direction_covers_every_selected_part(self) -> None:
        text_header = f'<w:hdr {NAMESPACES}>{paragraph("Head one")}</w:hdr>'
        # "The header is empty" must fail: section 1's header still shows text,
        # even though section 2's is empty.
        mixed = self.two_header_document(text_header, EMPTY_HEADER)
        self.assertFalse(
            self.check(header_footer, mixed, "word_header_footer_part", part_kind="header", expected_empty=True)
        )
        both_empty = self.two_header_document(EMPTY_HEADER, EMPTY_HEADER)
        self.assertTrue(
            self.check(header_footer, both_empty, "word_header_footer_part", part_kind="header", expected_empty=True)
        )

    def test_a_border_negation_covers_every_selected_part(self) -> None:
        bordered = (
            f"<w:hdr {NAMESPACES}><w:p><w:pPr><w:pBdr>"
            '<w:bottom w:val="single" w:sz="8" w:color="C00000"/></w:pBdr></w:pPr>'
            "<w:r><w:t>Head one</w:t></w:r></w:p></w:hdr>"
        )
        plain = f'<w:hdr {NAMESPACES}>{paragraph("Head two")}</w:hdr>'
        # "No header draws a bottom border" must fail: section 1's header draws one.
        mixed = self.two_header_document(bordered, plain)
        self.assertFalse(
            self.check(header_footer, mixed, "word_header_footer_paragraph", part_kind="header", bottom_border=False)
        )
        both_plain = self.two_header_document(plain, f'<w:hdr {NAMESPACES}>{paragraph("Head three")}</w:hdr>')
        self.assertTrue(
            self.check(header_footer, both_plain, "word_header_footer_paragraph", part_kind="header", bottom_border=False)
        )

    def test_a_drawing_size_negation_covers_every_drawing(self) -> None:
        doc = self.two_header_document(drawing_header(1), drawing_header(2))
        params = {"part_kind": "header", "dimension": "width", "comparison": "not_equals"}
        self.assertFalse(self.check(header_footer, doc, "word_header_drawing", expected_cm=1, **params))
        self.assertTrue(self.check(header_footer, doc, "word_header_drawing", expected_cm=3, **params))
        self.assertTrue(self.check(header_footer, doc, "word_header_drawing", section_index=2, expected_cm=1, **params))
        self.assertTrue(self.check(header_footer, doc, "word_header_drawing", part_kind="header", dimension="width", expected_cm=2))
        no_drawing = self.two_header_document(PLAIN_HEADER, PLAIN_HEADER)
        self.assertFalse(self.check(header_footer, no_drawing, "word_header_drawing", expected_cm=3, **params))
        self.assertFalse(self.check(header_footer, doc, "word_header_drawing", section_index=5, expected_cm=3, **params))

    def test_a_section_showing_no_header_shows_no_header_picture(self) -> None:
        doc = self.document(paragraph("Body") + "<w:sectPr/>")
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=False))
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_empty=True))
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=True))
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_empty=False))
        self.assertFalse(
            self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_empty=True, contains_picture=True)
        )
        # A selector addressing no section answers nothing, in either direction.
        for selector in ({"section_index": 5}, {"text": "No such text"}):
            with self.subTest(selector=selector):
                self.assertFalse(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=False, **selector)
                )
                self.assertFalse(
                    self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=True, **selector)
                )


class FieldSwitchAndPropertyTests(HeaderFooterRuleCase):
    def footer_document(self, *instructions: str) -> OpenXmlPackage:
        runs = "".join(field(instruction, "x") for instruction in instructions)
        return self.document(
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/footer1.xml": f"<w:ftr {NAMESPACES}>{paragraph(runs=runs)}</w:ftr>"},
        )

    def field_check(self, doc: OpenXmlPackage, field_name: str, **params: object) -> bool:
        return self.check(header_footer, doc, "word_header_footer_field", part_kind="footer", field_name=field_name, **params)

    def test_roman_and_alphabetic_formats_keep_their_case(self) -> None:
        lower = self.footer_document("PAGE \\* roman \\* MERGEFORMAT")
        self.assertFalse(self.field_check(lower, "PAGE", field_switch="\\* ROMAN"))
        self.assertTrue(self.field_check(lower, "PAGE", field_switch="\\* roman"))
        self.assertTrue(self.field_check(lower, "PAGE", field_switch="\\* roman \\* MERGEFORMAT"))
        self.assertTrue(self.field_check(lower, "PAGE", field_switch="mergeformat"))
        self.assertFalse(self.field_check(lower, "PAGE", field_switch="ROMAN"))
        upper = self.footer_document("PAGE \\* ALPHABETIC")
        self.assertFalse(self.field_check(upper, "PAGE", field_switch="\\* alphabetic"))
        self.assertTrue(self.field_check(upper, "PAGE", field_switch="\\* ALPHABETIC"))
        # Arabic has no case to show, so its spelling does not matter.
        arabic = self.footer_document("PAGE \\* ARABIC")
        self.assertTrue(self.field_check(arabic, "PAGE", field_switch="\\* Arabic"))

    def test_switches_are_read_as_switches_not_letters(self) -> None:
        doc = self.footer_document("PAGEREF _Ref1 \\h", 'DATE \\@ "yyyy-MM-dd"')
        self.assertFalse(self.field_check(doc, "PAGEREF", field_switch="\\p"))
        self.assertTrue(self.field_check(doc, "PAGEREF", field_switch="\\h"))
        self.assertTrue(self.field_check(doc, "DATE", field_switch='\\@ "yyyy-MM-dd"'))
        self.assertFalse(self.field_check(doc, "DATE", field_switch='\\@ "yyyy-mm-dd"'))

    def test_a_property_name_is_the_whole_first_argument(self) -> None:
        doc = self.footer_document('DOCPROPERTY "Prepared for" \\* MERGEFORMAT', "DOCPROPERTY Title2")
        self.assertTrue(self.field_check(doc, "DOCPROPERTY", property_name="Prepared for"))
        self.assertFalse(self.field_check(doc, "DOCPROPERTY", property_name="Prepared"))
        self.assertFalse(self.field_check(doc, "DOCPROPERTY", property_name="Title"))
        self.assertTrue(self.field_check(doc, "DOCPROPERTY", property_name="title2"))

    def test_reference_types_listing_no_type_fail_both_directions(self) -> None:
        doc = self.footer_document("NUMPAGES")
        for reference_types in ([], "default"):
            with self.subTest(reference_types=reference_types):
                for expected_present in (True, False):
                    self.assertFalse(
                        self.field_check(doc, "PAGE", reference_types=reference_types, expected_present=expected_present)
                    )


class RequiredTextUnderMustNotTests(HeaderFooterRuleCase):
    """A must-not border direction reads only the parts holding the paragraph it names."""

    STYLES_WITH_HEADER_RULE = f"""<w:styles {NAMESPACES}>
  <w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:pPr><w:pBdr>
    <w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr></w:pPr></w:style>
</w:styles>"""

    def cover_document(self, report_properties: str) -> OpenXmlPackage:
        styled = '<w:pStyle w:val="Header"/>'
        return self.document(
            paragraph(
                "Body",
                properties=(
                    '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>'
                    '<w:headerReference w:type="first" r:id="rId2"/><w:titlePg/></w:sectPr>'
                ),
            ),
            parts={
                "word/header1.xml": f'<w:hdr {NAMESPACES}>{paragraph("Company Report", properties=styled + report_properties)}</w:hdr>',
                "word/header2.xml": f'<w:hdr {NAMESPACES}>{paragraph("Cover header", properties=styled)}</w:hdr>',
            },
            styles=self.STYLES_WITH_HEADER_RULE,
        )

    def test_a_part_without_the_required_text_is_not_read(self) -> None:
        params = {"part_kind": "header", "required_text": "Company Report"}
        removed = self.cover_document('<w:pBdr><w:bottom w:val="nil"/></w:pBdr>')
        kept = self.cover_document("")
        self.assertTrue(self.check(header_footer, removed, "word_header_footer_paragraph", bottom_border=False, **params))
        self.assertFalse(self.check(header_footer, removed, "word_header_footer_paragraph", bottom_border=True, **params))
        self.assertFalse(self.check(header_footer, kept, "word_header_footer_paragraph", bottom_border=False, **params))
        self.assertTrue(self.check(header_footer, kept, "word_header_footer_paragraph", bottom_border=True, **params))
        self.assertTrue(
            self.check(
                header_footer, removed, "word_header_footer_paragraph",
                border_style="single", border_comparison="not_equals", **params,
            )
        )
        # Text no selected part holds answers nothing.
        self.assertFalse(
            self.check(
                header_footer, removed, "word_header_footer_paragraph",
                part_kind="header", required_text="Annual Summary", bottom_border=False,
            )
        )


class PictureWatermarkNegationTests(HeaderFooterRuleCase):
    def watermark_document(self, shape_content: str, shape_type: str = "") -> OpenXmlPackage:
        shape = (
            f'<w:p><w:r><w:pict>{shape_type}<v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" '
            'style="position:absolute;width:415pt;height:415pt;z-index:-251657216">'
            f"{shape_content}</v:shape></w:pict></w:r></w:p>"
        )
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{shape}</w:hdr>"},
        )

    def test_contains_picture_false_is_compared(self) -> None:
        picture = self.watermark_document('<v:imagedata r:id="rIdLogo"/>')
        text = self.watermark_document('<v:textpath style="font-family:Arial;font-size:54pt" string="DRAFT"/>')
        params = {"part_kind": "header"}
        self.assertTrue(self.check(header_footer, picture, "word_header_watermark", contains_picture=True, **params))
        self.assertFalse(self.check(header_footer, picture, "word_header_watermark", contains_picture=False, **params))
        self.assertTrue(self.check(header_footer, text, "word_header_watermark", contains_picture=False, **params))
        self.assertFalse(self.check(header_footer, text, "word_header_watermark", contains_picture=True, **params))

    def test_a_shape_type_holding_a_text_box_is_dropped_by_libreoffice(self) -> None:
        # The text path is the shape's own; LibreOffice draws it unless the shape type holds a v:textbox.
        def shape_type(content: str) -> str:
            return (
                '<v:shapetype xmlns:o="urn:schemas-microsoft-com:office:office" id="_x0000_t136" '
                'coordsize="21600,21600" o:spt="136" adj="10800" '
                f'path="m@7,l@8,m@5,21600l@6,21600e"><v:path textpathok="t" o:connecttype="custom"/>{content}'
                "</v:shapetype>"
            )

        text = '<v:textpath on="t" fitshape="t" style="font-family:&quot;Arial&quot;;font-size:1pt" string="DRAFT"/>'
        for content, shown in (
            ("", True),
            ('<v:textpath on="t" fitshape="t"/>', True),
            ("<v:textbox/>", False),
            ('<v:textpath on="t" fitshape="t"/><v:textbox/>', False),
        ):
            with self.subTest(content=content):
                doc = self.watermark_document(text, shape_type(content))
                self.assertEqual(
                    self.check(header_footer, doc, "word_header_watermark", part_kind="header", expected_text="DRAFT"),
                    shown,
                )


class HeaderParagraphAlignmentTests(HeaderFooterRuleCase):
    """A header's alignment is that of the paragraphs showing its text."""

    def header_document(self, content: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{content}</w:hdr>"},
            styles=f"<w:styles {NAMESPACES}/>",
        )

    def test_an_empty_or_text_box_paragraph_does_not_align_the_header(self) -> None:
        centred = '<w:jc w:val="center"/>'
        empty_centred = self.header_document(paragraph("Company Report") + paragraph(properties=centred))
        box = f"<w:txbxContent>{paragraph('Box', properties=centred)}</w:txbxContent>"
        boxed = self.header_document(
            paragraph(
                "Company Report",
                runs=f'<w:r><w:pict><v:shape style="position:absolute"><v:textbox>{box}</v:textbox></v:shape></w:pict></w:r>',
            )
        )
        for doc in (empty_centred, boxed):
            self.assertFalse(
                self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", alignment="center")
            )
        text_centred = self.header_document(paragraph("Company Report", properties=centred) + paragraph())
        self.assertTrue(
            self.check(header_footer, text_centred, "word_header_footer_paragraph", part_kind="header", alignment="center")
        )

    def test_every_line_of_text_has_to_have_the_alignment(self) -> None:
        doc = self.header_document(
            paragraph("Company Report", properties='<w:jc w:val="center"/>') + paragraph("2024")
        )
        self.assertFalse(
            self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", alignment="center")
        )
        self.assertTrue(
            self.check(
                header_footer, doc, "word_header_footer_paragraph",
                part_kind="header", alignment="center", required_text="Company Report",
            )
        )


class HeaderTextEqualityTests(HeaderFooterRuleCase):
    """equals reads the part's text a line per paragraph, without the tabs that place it."""

    def header_document(self, content: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{content}</w:hdr>"},
        )

    def equals(self, doc: OpenXmlPackage, text: str, **params: object) -> bool:
        return self.check(
            header_footer, doc, "word_header_footer_text",
            part_kind="header", all_texts=[text], comparison="equals", **params,
        )

    def test_a_tab_placing_the_text_is_not_part_of_it(self) -> None:
        doc = self.header_document(paragraph(runs="<w:r><w:tab/><w:t>Company Report</w:t></w:r>") + paragraph())
        self.assertTrue(self.equals(doc, "Company Report"))
        self.assertFalse(self.equals(doc, "Company"))

    def test_two_paragraphs_are_two_lines(self) -> None:
        doc = self.header_document(paragraph("Company") + paragraph("Report"))
        self.assertFalse(self.equals(doc, "CompanyReport"))
        self.assertFalse(self.equals(doc, "Company Report"))
        self.assertTrue(self.equals(doc, "Company Report", ignore_whitespace=True))
        self.assertFalse(
            self.check(header_footer, doc, "word_header_footer_text", part_kind="header", all_texts=["CompanyReport"])
        )


def header_only_document(case: HeaderFooterRuleCase, content: str, *, styles: str = STYLES) -> OpenXmlPackage:
    """A one-section document whose default header holds ``content``."""
    return case.document(
        paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
        parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{content}</w:hdr>"},
        styles=styles,
    )


class BorderNegationReadsEveryLineTests(HeaderFooterRuleCase):
    """A must-not border direction is asked of every paragraph of a part, not of some one."""

    BORDERED_LINE = paragraph(
        "Harborlight Standard",
        properties='<w:pBdr><w:bottom w:val="double" w:sz="6" w:color="C00000"/></w:pBdr>',
    )

    def paragraph_check(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="header", **params)

    def test_a_borderless_second_line_does_not_answer_for_the_first(self) -> None:
        doc = header_only_document(self, self.BORDERED_LINE + paragraph("Quarterly edition"))
        self.assertTrue(self.paragraph_check(doc, border_style="double"))
        self.assertFalse(self.paragraph_check(doc, border_style="double", border_comparison="not_equals"))
        self.assertTrue(self.paragraph_check(doc, border_style="single", border_comparison="not_equals"))
        self.assertFalse(self.paragraph_check(doc, bottom_border=False, alignment="left"))
        self.assertFalse(self.paragraph_check(doc, bottom_border=False))

    def test_a_width_or_colour_negation_reads_the_lines_drawing_the_side(self) -> None:
        doc = header_only_document(self, self.BORDERED_LINE + paragraph("Quarterly edition"))
        self.assertFalse(self.paragraph_check(doc, border_color="C00000", border_comparison="not_equals"))
        self.assertTrue(self.paragraph_check(doc, border_color="0000FF", border_comparison="not_equals"))
        self.assertFalse(self.paragraph_check(doc, border_size_points=0.75, border_comparison="not_equals"))
        self.assertTrue(self.paragraph_check(doc, border_size_points=2, border_comparison="not_equals"))
        # A part drawing no such border has no colour to differ.
        plain = header_only_document(self, paragraph("Quarterly edition"))
        self.assertFalse(self.paragraph_check(plain, border_color="0000FF", border_comparison="not_equals"))

    def test_an_empty_bordered_paragraph_still_draws_its_border(self) -> None:
        empty_bordered = paragraph(properties='<w:pBdr><w:bottom w:val="single" w:sz="8"/></w:pBdr>')
        doc = header_only_document(self, paragraph("Report") + empty_bordered)
        self.assertFalse(self.paragraph_check(doc, bottom_border=False, alignment="left"))
        self.assertTrue(self.paragraph_check(header_only_document(self, paragraph("Report")), bottom_border=False, alignment="left"))


class FontNegationCoversEveryOccurrenceTests(HeaderFooterRuleCase):
    """bold or italic false has to hold on every occurrence in every selected part."""

    def font_check(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(header_footer, doc, "word_header_footer_font", part_kind="header", **params)

    def test_one_plain_occurrence_does_not_unbold_another(self) -> None:
        doc = header_only_document(
            self,
            paragraph(
                runs='<w:r><w:rPr><w:b/></w:rPr><w:t>Draft</w:t></w:r><w:r><w:t xml:space="preserve"> - internal - </w:t></w:r>'
                "<w:r><w:t>Draft</w:t></w:r>"
            ),
        )
        self.assertFalse(self.font_check(doc, required_text="Draft", bold=False))
        self.assertTrue(self.font_check(doc, required_text="Draft", bold=True))
        self.assertTrue(self.font_check(doc, required_text="Draft", italic=False))
        self.assertFalse(self.font_check(doc, bold=False))
        self.assertFalse(self.font_check(doc, required_text="Missing", bold=False))

    def test_a_plain_first_page_header_does_not_unbold_the_others(self) -> None:
        doc = self.document(
            paragraph(
                "Body",
                properties=(
                    '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>'
                    '<w:headerReference w:type="first" r:id="rId2"/><w:titlePg/></w:sectPr>'
                ),
            ),
            parts={
                "word/header1.xml": f'<w:hdr {NAMESPACES}>{paragraph(runs="<w:r><w:rPr><w:b/></w:rPr><w:t>CONFIDENTIAL</w:t></w:r>")}</w:hdr>',
                "word/header2.xml": f'<w:hdr {NAMESPACES}>{paragraph("CONFIDENTIAL")}</w:hdr>',
            },
        )
        self.assertFalse(self.font_check(doc, required_text="CONFIDENTIAL", bold=False))
        self.assertTrue(self.font_check(doc, required_text="CONFIDENTIAL", reference_types=["first"], bold=False))


class FieldNegationReadsItsOptionsTests(HeaderFooterRuleCase):
    """expected_present false forbids only the field its switches and property describe."""

    def test_switches_and_property_narrow_the_forbidden_field(self) -> None:
        runs = field("DOCPROPERTY Title \\* MERGEFORMAT", "Field Guide") + field("PAGE \\* Arabic", "1")
        doc = self.document(
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
            parts={"word/footer1.xml": f"<w:ftr {NAMESPACES}>{paragraph(runs=runs)}</w:ftr>"},
        )

        def absent(**params: object) -> bool:
            return self.check(
                header_footer, doc, "word_header_footer_field", part_kind="footer", expected_present=False, **params
            )

        self.assertTrue(absent(field_name="DOCPROPERTY", property_name="Company"))
        self.assertFalse(absent(field_name="DOCPROPERTY", property_name="Title"))
        self.assertTrue(absent(field_name="PAGE", field_switch="\\* roman"))
        self.assertFalse(absent(field_name="PAGE", field_switch="\\* Arabic"))
        self.assertFalse(absent(field_name="PAGE"))
        self.assertTrue(absent(field_name="PAGE", required_text="Not shown"))
        self.assertFalse(absent(field_name="PAGE", required_text="Field Guide"))


class AllCapsTextTests(HeaderFooterRuleCase):
    """Text in All Caps is read in the case the page shows it."""

    CAPS_STYLES = f"""<w:styles {NAMESPACES}>
  <w:style w:type="character" w:styleId="Shout"><w:rPr><w:caps/></w:rPr></w:style>
</w:styles>"""

    def equals(self, doc: OpenXmlPackage, text: str, **params: object) -> bool:
        return self.check(
            header_footer, doc, "word_header_footer_text",
            part_kind="header", all_texts=[text], comparison="equals", **params,
        )

    def test_caps_shows_upper_case_letters(self) -> None:
        doc = header_only_document(self, paragraph(runs="<w:r><w:rPr><w:caps/></w:rPr><w:t>Annual Report 2026</w:t></w:r>"))
        self.assertTrue(self.equals(doc, "ANNUAL REPORT 2026"))
        self.assertFalse(self.equals(doc, "Annual Report 2026"))
        self.assertTrue(self.equals(doc, "Annual Report 2026", case_sensitive=False))

    def test_caps_from_a_character_style_and_its_direct_override(self) -> None:
        styled = header_only_document(
            self,
            paragraph(runs='<w:r><w:rPr><w:rStyle w:val="Shout"/></w:rPr><w:t>Annual</w:t></w:r>'),
            styles=self.CAPS_STYLES,
        )
        self.assertTrue(self.equals(styled, "ANNUAL"))
        overridden = header_only_document(
            self,
            paragraph(runs='<w:r><w:rPr><w:rStyle w:val="Shout"/><w:caps w:val="0"/></w:rPr><w:t>Annual</w:t></w:r>'),
            styles=self.CAPS_STYLES,
        )
        self.assertTrue(self.equals(overridden, "Annual"))

    def test_small_caps_keep_the_stored_case(self) -> None:
        doc = header_only_document(self, paragraph(runs="<w:r><w:rPr><w:smallCaps/></w:rPr><w:t>Annual</w:t></w:r>"))
        self.assertTrue(self.equals(doc, "Annual"))
        self.assertFalse(self.equals(doc, "ANNUAL"))


class ResultlessFieldTextTests(HeaderFooterRuleCase):
    """A field prints its result whether or not one is stored, as python-docx code leaves a PAGE field."""

    UNCACHED = (
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr=" PAGE "/></w:p>',
    )

    def footer_document(self, content: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/footer1.xml": f"<w:ftr {NAMESPACES}>{content}</w:ftr>"},
            styles=f"<w:styles {NAMESPACES}/>",
        )

    def test_a_footer_holding_only_an_uncached_page_field_is_not_empty(self) -> None:
        for content in self.UNCACHED:
            with self.subTest(content=content):
                doc = self.footer_document(content)
                for empty in (True, False):
                    self.assertEqual(
                        self.check(header_footer, doc, "word_header_footer_part", part_kind="footer", expected_empty=empty),
                        not empty,
                    )

    def test_an_uncached_page_number_line_has_its_alignment_read(self) -> None:
        for content in self.UNCACHED:
            with self.subTest(content=content):
                doc = self.footer_document(content + paragraph("Acme"))
                for alignment in ("center", "left"):
                    self.assertFalse(
                        self.check(
                            header_footer, doc, "word_header_footer_paragraph", part_kind="footer", alignment=alignment
                        )
                    )
                alone = self.footer_document(content)
                self.assertTrue(
                    self.check(header_footer, alone, "word_header_footer_paragraph", part_kind="footer", alignment="center")
                )

    def test_a_field_printing_nothing_shows_no_text(self) -> None:
        doc = self.footer_document('<w:p><w:fldSimple w:instr=" XE &quot;Budget&quot; "/></w:p>')
        self.assertTrue(
            self.check(header_footer, doc, "word_header_footer_part", part_kind="footer", expected_empty=True)
        )
        self.assertFalse(
            self.check(header_footer, doc, "word_header_footer_part", part_kind="footer", expected_present=True)
        )


class DocumentPropertyFieldTests(HeaderFooterRuleCase):
    """LibreOffice saves DOCPROPERTY Title as a TITLE field, which prints the same title."""

    def header_document(self, instruction: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Body", properties='<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>'),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{paragraph(runs=field(instruction, 'Annual Report'))}</w:hdr>"},
        )

    def field_check(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(header_footer, doc, "word_header_footer_field", part_kind="header", **params)

    def test_the_property_field_and_docproperty_are_one_field(self) -> None:
        for instruction in (" TITLE ", ' DOCPROPERTY "Title" \\* MERGEFORMAT ', " DOCPROPERTY  title "):
            with self.subTest(instruction=instruction):
                doc = self.header_document(instruction)
                self.assertTrue(self.field_check(doc, field_name="DOCPROPERTY", property_name="Title"))
                self.assertTrue(self.field_check(doc, field_name="TITLE"))
                self.assertFalse(self.field_check(doc, field_name="DOCPROPERTY", property_name="Subject"))
                self.assertFalse(self.field_check(doc, field_name="SUBJECT"))
                self.assertFalse(
                    self.field_check(doc, field_name="DOCPROPERTY", property_name="Title", expected_present=False)
                )
                self.assertFalse(self.field_check(doc, field_name="TITLE", expected_present=False))

    def test_other_properties_keep_their_docproperty_spelling(self) -> None:
        for name in ("SUBJECT", "KEYWORDS", "COMMENTS", "LASTSAVEDBY"):
            with self.subTest(name=name):
                doc = self.header_document(f" {name} ")
                self.assertTrue(
                    self.field_check(doc, field_name="DOCPROPERTY", property_name=header_footer.PROPERTY_FIELDS[name])
                )
        company = self.header_document(' DOCPROPERTY "Company" ')
        self.assertTrue(self.field_check(company, field_name="DOCPROPERTY", property_name="Company"))
        self.assertFalse(self.field_check(company, field_name="TITLE"))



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


TINY_WHITE = '<w:color w:val="FFFFFF"/><w:sz w:val="2"/>'


class ShownFooterCase(HeaderFooterRuleCase):
    def footed(self, *paragraphs: str, sections: int = 1) -> OpenXmlPackage:
        """A body of ``sections`` sections, each showing its own copy of the footer, as LibreOffice saves one."""
        body = "".join(
            paragraph(f"Body {index}", properties=f'<w:sectPr><w:footerReference w:type="default" r:id="rId{index}"/></w:sectPr>')
            for index in range(1, sections)
        )
        body += paragraph("Last body") + f'<w:sectPr><w:footerReference w:type="default" r:id="rId{sections}"/></w:sectPr>'
        footer = f"<w:ftr {NAMESPACES}>{''.join(paragraphs)}</w:ftr>"
        return self.document(body, parts={f"word/footer{index}.xml": footer for index in range(1, sections + 1)})

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, {"part_kind": "footer", **params}, id="test", error_message="test")
        return evaluate_rule("Word", doc, rule, SeedContext(seed)).passed


class HiddenFieldTests(ShownFooterCase):
    def test_a_field_whose_runs_are_hidden_prints_nothing(self) -> None:
        doc = self.footed(f"<w:p>{hidden(field(' PAGE '))}</w:p>")
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_field", part_kind="footer", field_name="PAGE"))
        self.assertTrue(
            self.check(
                header_footer, doc, "word_header_footer_field", part_kind="footer", field_name="PAGE", expected_present=False
            )
        )
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_part", part_kind="footer", expected_present=True))
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_part", part_kind="footer", expected_present=False))

    def test_a_field_the_applications_would_hide_differently_reads_as_shown(self) -> None:
        begin, instruction, separate, result, end = field(" PAGE ").split("</w:r>")[:5]
        result_hidden = f"{begin}</w:r>{instruction}</w:r>{separate}</w:r>{hidden(result + '</w:r>')}{end}</w:r>"
        for runs in (result_hidden, f'<w:fldSimple w:instr=" PAGE ">{hidden("<w:r><w:t>1</w:t></w:r>")}</w:fldSimple>'):
            with self.subTest(runs=runs):
                doc = self.footed(f"<w:p>{runs}</w:p>")
                self.assertTrue(
                    self.check(header_footer, doc, "word_header_footer_field", part_kind="footer", field_name="PAGE")
                )


class FieldThePagesPrintDifferentlyTests(ShownFooterCase):
    """A field only one of Word and LibreOffice prints answers a header or footer rule neither way."""

    @staticmethod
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

    def test_a_field_one_application_prints_fails_both_ways(self) -> None:
        # Shown: both print the number (True), neither does (False), only one of them does (None).
        for instruction, hide, shown in (
            ("PAGE", {"instruction"}, False),
            ("PAGE", {"result"}, True),
            ("PAGE \\* MERGEFORMAT", {"instruction"}, None),
            ("PAGE \\* MERGEFORMAT", {"result"}, None),
        ):
            with self.subTest(instruction=instruction, hide=hide):
                doc = self.footed(f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{self.field(instruction, hide)}</w:p>')
                assertion, negation = shown is True, shown is False
                for name, asked, denied in (
                    ("word_header_footer_field", {"field_name": "PAGE"}, {"field_name": "PAGE", "expected_present": False}),
                    ("word_header_footer_part", {"expected_present": True}, {"expected_present": False}),
                    ("word_header_footer_part", {"expected_empty": False}, {"expected_empty": True}),
                ):
                    with self.subTest(name=name, asked=asked):
                        self.assertEqual(self.check(header_footer, doc, name, part_kind="footer", **asked), assertion)
                        self.assertEqual(self.check(header_footer, doc, name, part_kind="footer", **denied), negation)
                self.assertEqual(
                    self.check(header_footer, doc, "word_header_footer_paragraph", part_kind="footer", alignment="center"),
                    assertion,
                )


class HeaderFooterDecoyTests(ShownFooterCase):
    PHRASE = "Annual Report"

    def line(self, run_properties: str = "", paragraph_properties: str = "") -> str:
        ppr = f"<w:pPr>{paragraph_properties}</w:pPr>" if paragraph_properties else ""
        rpr = f"<w:rPr>{run_properties}</w:rPr>" if run_properties else ""
        return f"<w:p>{ppr}<w:r>{rpr}<w:t>{self.PHRASE}</w:t></w:r></w:p>"

    def font(self, doc: OpenXmlPackage, seed: OpenXmlPackage, bold: bool) -> bool:
        return self.score(doc, seed, "word_header_footer_font", required_text=self.PHRASE, bold=bold)

    def test_a_formatted_copy_of_the_phrase_answers_the_font_neither_way(self) -> None:
        seed = self.footed(self.line())
        decoy = self.footed(self.line(), self.line("<w:b/>" + TINY_WHITE))
        self.assertFalse(self.font(decoy, seed, bold=True))
        self.assertFalse(self.font(decoy, seed, bold=False))
        self.assertTrue(self.font(self.footed(self.line("<w:b/>")), seed, bold=True))
        self.assertFalse(self.font(seed, seed, bold=True))
        self.assertTrue(self.font(seed, seed, bold=False))
        # LibreOffice saves the footer once per section showing it: the copies are one phrase.
        self.assertTrue(self.font(self.footed(self.line("<w:b/>"), sections=2), self.footed(self.line()), bold=True))

    def test_a_formatted_copy_of_the_line_answers_the_alignment_neither_way(self) -> None:
        centred = '<w:jc w:val="center"/>'
        seed = self.footed(self.line())
        decoy = self.footed(self.line(), self.line(TINY_WHITE, centred))
        params = {"required_text": self.PHRASE, "alignment": "center"}
        self.assertFalse(self.score(decoy, seed, "word_header_footer_paragraph", **params))
        self.assertTrue(
            self.score(self.footed(self.line(paragraph_properties=centred)), seed, "word_header_footer_paragraph", **params)
        )
        self.assertFalse(self.score(seed, seed, "word_header_footer_paragraph", **params))
        self.assertTrue(self.score(seed, seed, "word_header_footer_paragraph", required_text=self.PHRASE, alignment="left"))


class UncachedFieldFontTests(ShownFooterCase):
    def test_a_field_without_a_stored_result_is_drawn_in_its_instruction_run(self) -> None:
        sized = '<w:rPr><w:b/><w:sz w:val="18"/></w:rPr>'
        uncached = (
            f'<w:r>{sized}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{sized}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            f'<w:r>{sized}<w:fldChar w:fldCharType="end"/></w:r>'
        )
        doc = self.footed(f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{uncached}</w:p>')
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_font", part_kind="footer", size=9))
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_font", part_kind="footer", bold=True))
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_font", part_kind="footer", size=12))
        self.assertFalse(self.check(header_footer, doc, "word_header_footer_font", part_kind="footer", bold=False))


def png(alpha: int) -> bytes:
    """An 8 x 8 PNG of one blue at ``alpha`` (0 wholly transparent)."""
    buffer = io.BytesIO()
    Image.new("RGBA", (8, 8), (47, 117, 181, alpha)).save(buffer, "PNG")
    return buffer.getvalue()


PAGE_GEOMETRY = (
    '<w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="1440" w:bottom="1440" w:left="1800" w:right="1800" w:header="720" w:footer="720"/>'
)


def group_picture(x: int, cx: int, cy: int, *, image: str = "rIdLogo", crop: str = "") -> str:
    """A DrawingML picture of ``cx`` x ``cy`` placed ``x`` across in its group's coordinates."""
    return (
        f'<pic:pic xmlns:pic="{PIC}"><pic:nvPicPr><pic:cNvPr id="7" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{image}"/>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
    )


def picture_run(
    cx: int,
    cy: int,
    *,
    image: str = "rIdLogo",
    properties: str = "",
    blip: str = "",
    crop: str = "",
    fill_rect: str = "<a:fillRect/>",
) -> str:
    """A run drawing an inline DrawingML picture of ``cx`` x ``cy`` EMUs, cropped by ``crop`` (an ``a:srcRect``)."""
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="7" name="Logo" {properties}/>'
        f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}">'
        '<pic:nvPicPr><pic:cNvPr id="7" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{image}">{blip}</a:blip>{crop}<a:stretch>{fill_rect}</a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
        "</wp:inline></w:drawing></w:r>"
    )


def shape_run(cx: int, cy: int, fill: str) -> str:
    """A run drawing an inline DrawingML rectangle painting ``fill``, with no outline."""
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="8" name="Shape 8"/>'
        f"{filled_rectangle(cx, cy, fill)}</wp:inline></w:drawing></w:r>"
    )


VML_WATERMARK_STYLE = (
    "position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:315;z-index:-251654144;"
    "mso-position-horizontal:center;mso-position-horizontal-relative:margin;"
    "mso-position-vertical:center;mso-position-vertical-relative:margin"
)


def vml_watermark_shape(
    text: str = "WORKING DRAFT",
    *,
    style: str = VML_WATERMARK_STYLE,
    paint: str = 'fillcolor="silver" stroked="f"',
    fill: str = '<v:fill opacity=".5"/>',
    name: str = "PowerPlusWaterMarkObject1",
) -> str:
    """A VML text watermark shape as Word writes one."""
    return (
        f'<v:shape id="{name}" type="#_x0000_t136" style="{style}" {paint}>{fill}'
        f'<v:textpath on="t" fitshape="t" style="font-family:&quot;Calibri&quot;;font-size:1pt" string="{text}"/>'
        "</v:shape>"
    )


def vml_watermark_run(text: str = "WORKING DRAFT", **options: str) -> str:
    """A run holding a VML text watermark as Word writes one (:func:`vml_watermark_shape`)."""
    return f"<w:r><w:pict>{vml_watermark_shape(text, **options)}</w:pict></w:r>"


class DrawnObjectCase(HeaderFooterRuleCase):
    """Headers whose pictures and shapes the page draws, or does not."""

    def headed(self, *runs: str, first: str | None = None, sections: int = 1) -> OpenXmlPackage:
        """A body of ``sections`` sections, each heading its pages with its own copy of a header holding
        ``runs`` (as LibreOffice saves a header for each section), and the first section's first page with
        ``first`` under a title page when given."""
        header = f"<w:hdr {NAMESPACES}><w:p>{''.join(runs)}</w:p></w:hdr>"
        parts = {f"word/header{index}.xml": header for index in range(1, sections + 1)}
        first_reference = ""
        if first is not None:
            parts[f"word/header{sections + 1}.xml"] = f"<w:hdr {NAMESPACES}><w:p>{first}</w:p></w:hdr>"
            first_reference = f'<w:headerReference w:type="first" r:id="rId{sections + 1}"/><w:titlePg/>'
        body = "".join(
            paragraph(
                f"Body {index}",
                properties=f'<w:sectPr><w:headerReference w:type="default" r:id="rId{index}"/>'
                + (first_reference if index == 1 else "")
                + f"{PAGE_GEOMETRY}</w:sectPr>",
            )
            for index in range(1, sections)
        )
        body += paragraph("Last body") + (
            f'<w:sectPr><w:headerReference w:type="default" r:id="rId{sections}"/>'
            + (first_reference if sections == 1 else "")
            + f"{PAGE_GEOMETRY}</w:sectPr>"
        )
        rels = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rIdLogo" Type="{IMAGE_REL}" Target="media/logo.png"/>'
            f'<Relationship Id="rIdClear" Type="{IMAGE_REL}" Target="media/clear.png"/>'
            "</Relationships>"
        )
        files: dict[str, str | bytes] = {"word/media/logo.png": png(255), "word/media/clear.png": png(0)}
        for path in parts:
            files[f"word/_rels/{Path(path).name}.rels"] = rels
        return self.document(body, parts=parts, files=files)

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, {"part_kind": "header", **params}, id="test", error_message="test")
        return evaluate_rule("Word", doc, rule, SeedContext(seed)).passed


CM = 360000


class WatermarkDrawnOnThePageTests(DrawnObjectCase):
    def watermark(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None = None, text: str = "FIELDWORK DRAFT") -> bool:
        return self.score(doc, seed, "word_header_watermark", expected_text=text, text_comparison="equals")

    def test_a_watermark_nobody_sees_is_none(self) -> None:
        self.assertTrue(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT"))))
        unseen = {
            "hidden": {"style": VML_WATERMARK_STYLE.replace("position:absolute;", "position:absolute;visibility:hidden;")},
            "not displayed": {"style": VML_WATERMARK_STYLE + ";display:none"},
            "a speck": {"style": VML_WATERMARK_STYLE.replace("width:468pt;height:117pt", "width:0.5pt;height:0.5pt")},
            "letters squeezed flat": {"style": VML_WATERMARK_STYLE.replace("height:117pt", "height:0.5pt")},
            "below the page": {
                "style": VML_WATERMARK_STYLE.replace("margin-top:0", "margin-top:2000pt").replace(
                    "mso-position-vertical:center;", ""
                )
            },
            "a transparent fill": {"fill": '<v:fill opacity="0"/>'},
            "neither filled nor stroked": {"paint": 'fillcolor="silver" filled="f" stroked="f"'},
        }
        for label, options in unseen.items():
            with self.subTest(label=label):
                self.assertFalse(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT", **options))))
        # Letters outlined but not filled still show.
        self.assertTrue(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT", paint='filled="f"'))))

    def test_a_drawingml_watermark_nobody_sees_is_none(self) -> None:
        wordart = wordart_header()
        hidden = wordart.replace('<wp:docPr id="4" name=""/>', '<wp:docPr id="4" name="" hidden="1"/>')
        clear = wordart_header(
            run_properties='<w:color w:val="B7C9E2"/><w14:textFill><w14:solidFill><w14:srgbClr w14:val="b7c9e2">'
            '<w14:alpha w14:val="100000"/></w14:srgbClr></w14:solidFill></w14:textFill>'
        )
        for header, shown in ((wordart, True), (hidden, False), (clear, False)):
            with self.subTest(shown=shown):
                doc = self.document(
                    paragraph("Body") + f'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>{PAGE_GEOMETRY}</w:sectPr>',
                    parts={"word/header1.xml": header},
                )
                self.assertEqual(self.watermark(doc, text="CONFIDENTIAL"), shown)

    def test_a_watermark_added_beside_the_unchanged_seed_watermark_answers_neither_way(self) -> None:
        seed = self.headed(vml_watermark_run("WORKING DRAFT"))
        copy = vml_watermark_run("FIELDWORK DRAFT", name="PowerPlusWaterMarkObject2")
        decoy = self.headed(vml_watermark_run("WORKING DRAFT"), copy)
        self.assertFalse(self.watermark(decoy, seed))
        self.assertFalse(self.watermark(decoy, seed, text="WORKING DRAFT"))
        # The seed watermark hidden beside a new one still counts.
        hidden = VML_WATERMARK_STYLE.replace("position:absolute;", "position:absolute;visibility:hidden;")
        self.assertFalse(self.watermark(self.headed(vml_watermark_run("WORKING DRAFT", style=hidden), copy), seed))
        # Changed in place, also in the copy LibreOffice saves for each section, it answers.
        self.assertTrue(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT")), seed))
        self.assertTrue(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT"), sections=2), seed))
        self.assertTrue(self.watermark(seed, seed, text="WORKING DRAFT"))


class HeaderDrawingDrawnOnThePageTests(DrawnObjectCase):
    def width(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, expected_cm: float, **params: object) -> bool:
        return self.score(doc, seed, "word_header_drawing", dimension="width", expected_cm=expected_cm, **params)

    def test_a_drawing_that_draws_nothing_shows_no_size(self) -> None:
        seed = self.headed(picture_run(2 * CM, 2 * CM))
        self.assertTrue(self.width(self.headed(picture_run(3 * CM, 3 * CM)), seed, 3))
        nothing = {
            "an empty rectangle": shape_run(3 * CM, CM, "<a:noFill/>"),
            "a transparent picture": picture_run(3 * CM, 3 * CM, image="rIdClear"),
            "a hidden picture": picture_run(3 * CM, 3 * CM, properties='hidden="1"'),
            "a picture made transparent": picture_run(3 * CM, 3 * CM, blip='<a:alphaModFix amt="0"/>'),
            "a sliver": picture_run(3 * CM, 1080),
        }
        for label, run in nothing.items():
            with self.subTest(label=label):
                doc = self.headed(picture_run(2 * CM, 2 * CM), run)
                self.assertFalse(self.width(doc, seed, 3))
                # A copy of the seed picture nobody sees still counts beside it, so the size is unsettled.
                self.assertEqual(self.width(doc, seed, 2), label in ("an empty rectangle", "a transparent picture"))
        # A rule drawn as a thin picture across the header shows its width.
        self.assertTrue(self.width(self.headed(picture_run(16 * CM, 32400)), None, 16))

    def test_a_drawing_added_beside_the_unchanged_original_answers_neither_way(self) -> None:
        seed = self.headed(picture_run(2 * CM, 2 * CM))
        for label, decoy in (
            ("beside it", self.headed(picture_run(2 * CM, 2 * CM), picture_run(3 * CM, 3 * CM))),
            ("on the first page alone", self.headed(picture_run(2 * CM, 2 * CM), first=picture_run(3 * CM, 3 * CM))),
            ("the original hidden", self.headed(picture_run(2 * CM, 2 * CM, properties='hidden="1"'), picture_run(3 * CM, 3 * CM))),
        ):
            with self.subTest(label=label):
                self.assertFalse(self.width(decoy, seed, 3))
                self.assertFalse(self.width(decoy, seed, 3, comparison="not_equals"))
        # The original redrawn as a VML picture the rule does not read still shows beside the copy.
        vml_original = '<w:r><w:pict><v:shape id="Logo" style="width:56.7pt;height:56.7pt"><v:imagedata r:id="rIdLogo"/></v:shape></w:pict></w:r>'
        self.assertFalse(self.width(self.headed(vml_original, picture_run(3 * CM, 3 * CM)), seed, 3))
        resized = self.headed(picture_run(3 * CM, 3 * CM))
        self.assertTrue(self.width(resized, seed, 3))
        # A text watermark added beside the resized drawing is no second drawing.
        self.assertTrue(self.width(self.headed(picture_run(3 * CM, 3 * CM), vml_watermark_run()), seed, 3))
        self.assertTrue(self.width(self.headed(picture_run(3 * CM, 3 * CM), sections=2), seed, 3))
        self.assertTrue(self.width(resized, seed, 2, comparison="not_equals"))
        self.assertTrue(self.width(self.headed(picture_run(3 * CM, 3 * CM), first=picture_run(3 * CM, 3 * CM)), seed, 3))


class HeaderPictureShownTests(DrawnObjectCase):
    def test_a_picture_nobody_sees_is_no_picture(self) -> None:
        for label, run in (
            ("transparent", picture_run(3 * CM, 3 * CM, image="rIdClear")),
            ("hidden", picture_run(3 * CM, 3 * CM, properties='hidden="1"')),
            ("made transparent", picture_run(3 * CM, 3 * CM, blip='<a:alphaModFix amt="0"/>')),
        ):
            with self.subTest(label=label):
                doc = self.headed(f'<w:r><w:t>Head</w:t></w:r>{run}')
                self.assertFalse(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=True))
                self.assertTrue(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", contains_picture=False))
        shown = self.headed(picture_run(3 * CM, 3 * CM))
        self.assertTrue(self.check(header_footer, shown, "word_header_footer_part", part_kind="header", contains_picture=True))

    def test_a_header_holding_only_an_empty_shape_shows_nothing(self) -> None:
        empty = self.headed(shape_run(3 * CM, CM, "<a:noFill/>"))
        self.assertFalse(self.check(header_footer, empty, "word_header_footer_part", part_kind="header", expected_present=True))
        self.assertTrue(self.check(header_footer, empty, "word_header_footer_part", part_kind="header", expected_present=False))
        filled = self.headed(shape_run(3 * CM, CM, '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>'))
        self.assertTrue(self.check(header_footer, filled, "word_header_footer_part", part_kind="header", expected_present=True))


class FooterCopyForOtherPagesTests(ShownFooterCase):
    """A copy of the footer in a part of its own heading other pages is counted beside the original."""

    PHRASE = "Annual Report"
    EVEN_AND_ODD = f"<w:settings {NAMESPACES}><w:evenAndOddHeaders/></w:settings>"

    def line(self, run_properties: str = "", alignment: str = "left") -> str:
        rpr = f"<w:rPr>{run_properties}</w:rPr>" if run_properties else ""
        return f'<w:p><w:pPr><w:jc w:val="{alignment}"/></w:pPr><w:r>{rpr}<w:t>{self.PHRASE}</w:t></w:r></w:p>'

    def odd_and_even(self, odd: str, even: str) -> OpenXmlPackage:
        body = paragraph("Body") + (
            '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
            '<w:footerReference w:type="even" r:id="rId2"/></w:sectPr>'
        )
        return self.document(
            body,
            parts={"word/footer1.xml": f"<w:ftr {NAMESPACES}>{odd}</w:ftr>", "word/footer2.xml": f"<w:ftr {NAMESPACES}>{even}</w:ftr>"},
            settings=self.EVEN_AND_ODD,
        )

    def test_a_reformatted_copy_heading_the_even_pages_answers_neither_way(self) -> None:
        seed = self.footed(self.line())
        decoy = self.odd_and_even(self.line(), self.line("<w:b/>" + TINY_WHITE, alignment="center"))
        for name, params in (
            ("word_header_footer_paragraph", {"alignment": "center"}),
            ("word_header_footer_paragraph", {"alignment": "left"}),
            ("word_header_footer_font", {"bold": True}),
        ):
            with self.subTest(name=name, params=params):
                self.assertFalse(self.score(decoy, seed, name, required_text=self.PHRASE, **params))
        # Both pages changed alike, or an even-page footer the task asks for read on its own, answer.
        both = self.odd_and_even(self.line(alignment="center"), self.line(alignment="center"))
        self.assertTrue(self.score(both, seed, "word_header_footer_paragraph", required_text=self.PHRASE, alignment="center"))
        even_asked = self.odd_and_even(self.line(), self.line(alignment="center"))
        self.assertTrue(
            self.score(
                even_asked, seed, "word_header_footer_paragraph",
                required_text=self.PHRASE, reference_types=["even"], alignment="center",
            )
        )
        self.assertTrue(
            self.score(
                even_asked, seed, "word_header_footer_paragraph",
                required_text=self.PHRASE, reference_types=["default"], alignment="left",
            )
        )

    def test_a_look_alike_original_beside_a_copy_answers_neither_way(self) -> None:
        seed = self.footed(self.line())
        look_alike = self.line().replace("Annual", "Annuаl")
        decoy = self.footed(look_alike, self.line("<w:b/>" + TINY_WHITE, alignment="center"))
        self.assertFalse(self.score(decoy, seed, "word_header_footer_paragraph", required_text=self.PHRASE, alignment="center"))
        self.assertFalse(self.score(decoy, seed, "word_header_footer_font", required_text=self.PHRASE, bold=True))


WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"


def group_run(cx: int, cy: int, *members: str, child_extent: tuple[int, int] | None = None) -> str:
    """A run drawing an inline DrawingML group of ``cx`` x ``cy`` EMUs whose child extent is ``child_extent``."""
    child_x, child_y = child_extent or (cx, cy)
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="9" name="Group 9"/>'
        f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{WPG}"><wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/>'
        f'<wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/><a:chOff x="0" y="0"/>'
        f'<a:chExt cx="{child_x}" cy="{child_y}"/></a:xfrm></wpg:grpSpPr>'
        + "".join(members)
        + "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def group_shape(x: int, cx: int, cy: int, fill: str) -> str:
    """A DrawingML rectangle in a group painting ``fill`` and no outline."""
    return (
        f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvPr id="3" name="Spacer"/><wps:cNvSpPr/><wps:spPr>'
        f'<a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{fill}<a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>'
    )


WHITE_FILL = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
DARK_PAGE = '<w:background w:color="1F3864"/>'
SHOWN_BACKGROUND = f"<w:settings {NAMESPACES}><w:displayBackgroundShape/></w:settings>"


class HeaderDrawingPaintedSizeTests(DrawnObjectCase):
    """A header drawing is as big as what it paints, not as the frame around it."""

    def width(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, expected_cm: float, **params: object) -> bool:
        return self.score(doc, seed, "word_header_drawing", dimension="width", expected_cm=expected_cm, **params)

    def test_an_emblem_grouped_with_a_spacer_painting_nothing_keeps_its_width(self) -> None:
        seed = self.headed(picture_run(2 * CM, 2 * CM))
        for label, fill in (("no fill", "<a:noFill/>"), ("white on the white page", WHITE_FILL)):
            with self.subTest(spacer=label):
                decoy = self.headed(group_run(3 * CM, 2 * CM, group_picture(0, 2 * CM, 2 * CM), group_shape(0, 3 * CM, 2 * CM, fill)))
                self.assertFalse(self.width(decoy, seed, 3))
                self.assertTrue(self.width(decoy, seed, 2))
        # A group drawing the emblem enlarged, or beside a bar it paints, is as wide as it paints.
        enlarged = self.headed(group_run(3 * CM, 3 * CM, group_picture(0, 2 * CM, 2 * CM), child_extent=(2 * CM, 2 * CM)))
        self.assertTrue(self.width(enlarged, seed, 3))
        bar = group_shape(2 * CM, CM, CM, '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>')
        self.assertTrue(self.width(self.headed(group_run(3 * CM, 2 * CM, group_picture(0, 2 * CM, 2 * CM), bar)), None, 3))

    def test_a_copy_of_the_emblem_grouped_with_the_original_answers_neither_way(self) -> None:
        seed = self.headed(picture_run(2 * CM, 2 * CM))
        decoy = self.headed(group_run(5 * CM, 3 * CM, group_picture(0, 2 * CM, 2 * CM), group_picture(2 * CM, 3 * CM, 3 * CM)))
        self.assertFalse(self.width(decoy, seed, 5))
        self.assertFalse(self.width(decoy, seed, 3, comparison="not_equals"))

    def test_an_outcropped_emblem_is_as_wide_as_its_image(self) -> None:
        seed = self.headed(picture_run(2 * CM, 2 * CM))
        outcropped = self.headed(picture_run(3 * CM, 2 * CM, crop='<a:srcRect l="-25000" r="-25000"/>'))
        self.assertFalse(self.width(outcropped, seed, 3))
        self.assertTrue(self.width(outcropped, seed, 2))
        # A crop into the image still fills the frame.
        self.assertTrue(self.width(self.headed(picture_run(3 * CM, 2 * CM, crop='<a:srcRect l="10000"/>')), seed, 3))
        # Word draws a fill-rectangle inset inside the frame, LibreOffice over all of it: no size is settled.
        inset = self.headed(picture_run(3 * CM, 2 * CM, fill_rect='<a:fillRect l="16667" r="16667"/>'))
        for expected_cm, comparison in ((3, "equals"), (2, "equals"), (3, "not_equals")):
            with self.subTest(expected_cm=expected_cm, comparison=comparison):
                self.assertFalse(self.width(inset, seed, expected_cm, comparison=comparison))

    def test_a_thin_filled_bar_written_as_word_writes_shapes_shows(self) -> None:
        no_warp = '<a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp>'
        bar = f'<w:r><w:drawing><wp:inline><wp:extent cx="{15 * CM}" cy="18000"/><wp:docPr id="8" name="Rule"/>'
        bar += f"{filled_rectangle(15 * CM, 18000, body=no_warp)}</wp:inline></w:drawing></w:r>"
        doc = self.headed(bar)
        self.assertTrue(self.width(doc, None, 15))
        self.assertTrue(self.check(header_footer, doc, "word_header_footer_part", part_kind="header", expected_present=True))
        # Letters squeezed as flat, painted by nothing else, are read by no one.
        text = "<wps:txbx><w:txbxContent><w:p><w:r><w:t>Squeezed</w:t></w:r></w:p></w:txbxContent></wps:txbx>"
        letters = bar.replace("<wps:bodyPr>", text + "<wps:bodyPr>")
        letters = letters.replace('<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>', "<a:noFill/>")
        for warp in (no_warp, '<a:prstTxWarp prst="textPlain"><a:avLst/></a:prstTxWarp>'):
            with self.subTest(warp=warp):
                self.assertFalse(self.width(self.headed(letters.replace(no_warp, warp)), None, 15))


def picture_watermark_run(rotation: int = 0) -> str:
    """A run anchoring a picture behind the body text, as LibreOffice saves Word's VML picture watermark."""
    return (
        '<w:r><w:drawing><wp:anchor behindDoc="1" simplePos="0" relativeHeight="2" locked="0" layoutInCell="0" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
        '<wp:positionV relativeFrom="margin"><wp:align>center</wp:align></wp:positionV>'
        f'<wp:extent cx="{14 * CM}" cy="{8 * CM}"/><wp:wrapNone/><wp:docPr id="1" name="WordPictureWatermark1"/>'
        f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}">'
        '<pic:nvPicPr><pic:cNvPr id="2" name="WordPictureWatermark1"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="rIdLogo"><a:lum bright="70000" contrast="-70000"/></a:blip><a:stretch/></pic:blipFill>'
        f'<pic:spPr><a:xfrm rot="{rotation}"><a:off x="0" y="0"/><a:ext cx="{14 * CM}" cy="{8 * CM}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
        "</wp:anchor></w:drawing></w:r>"
    )


class PictureWatermarkInDrawingMLTests(DrawnObjectCase):
    """Word's VML picture watermark as LibreOffice saves it: a picture behind the body text."""

    def test_it_answers_rotation_alone(self) -> None:
        doc = self.headed(picture_watermark_run())
        self.assertTrue(self.score(doc, None, "word_header_watermark", rotation_present=False))
        self.assertFalse(self.score(doc, None, "word_header_watermark", rotation_present=True))
        self.assertTrue(self.score(doc, None, "word_header_watermark", contains_picture=True, rotation_present=False))
        self.assertFalse(self.score(doc, None, "word_header_watermark", contains_picture=False))
        self.assertFalse(self.score(doc, None, "word_header_watermark", expected_text="DRAFT"))
        turned = self.headed(picture_watermark_run(rotation=2700000))
        self.assertTrue(self.score(turned, None, "word_header_watermark", rotation_present=True))

    def test_it_is_no_header_drawing(self) -> None:
        doc = self.headed(picture_run(3 * CM, 3 * CM), picture_watermark_run())
        params = {"dimension": "width", "expected_cm": 5, "comparison": "greater_or_equal"}
        self.assertFalse(self.score(doc, None, "word_header_drawing", **params))
        self.assertTrue(self.score(doc, None, "word_header_drawing", dimension="width", expected_cm=3))
        self.assertFalse(self.score(doc, None, "word_header_drawing", dimension="width", expected_cm=3, comparison="not_equals"))
        # Resized beside the watermark the seed already had, the logo answers.
        seed = self.headed(picture_run(2 * CM, 2 * CM), picture_watermark_run())
        self.assertTrue(self.score(doc, seed, "word_header_drawing", dimension="width", expected_cm=3))


GROUP_STYLE = (
    "position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;z-index:-251654144;"
    "mso-position-horizontal:center;mso-position-horizontal-relative:margin;"
    "mso-position-vertical:center;mso-position-vertical-relative:margin"
)


def vml_group_run(*shapes: str) -> str:
    """A run holding a VML group of ``shapes``, placed in 21600 x 21600 group coordinates."""
    return (
        f'<w:r><w:pict><v:group id="Watermarks" style="{GROUP_STYLE}" coordorigin="0,0" coordsize="21600,21600">'
        + "".join(shapes)
        + "</v:group></w:pict></w:r>"
    )


MEMBER_STYLE = "position:absolute;left:0;top:0;width:21600;height:21600;rotation:315"


class WatermarkPaintAndGroupTests(DrawnObjectCase):
    def watermark(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None = None, text: str = "FIELDWORK DRAFT") -> bool:
        return self.score(doc, seed, "word_header_watermark", expected_text=text, text_comparison="equals")

    def test_a_copy_grouped_with_the_seed_watermark_answers_neither_way(self) -> None:
        seed = self.headed(vml_watermark_run("WORKING DRAFT"))
        original = vml_watermark_shape("WORKING DRAFT", style=MEMBER_STYLE)
        for label, paint in (("visible", 'fillcolor="silver" stroked="f"'), ("white", 'fillcolor="white" stroked="f"')):
            with self.subTest(copy=label):
                copy = vml_watermark_shape("FIELDWORK DRAFT", style=MEMBER_STYLE, paint=paint, name="Copy")
                self.assertFalse(self.watermark(self.headed(vml_group_run(original, copy)), seed))
        # The watermark changed in place inside a group of its own answers, placed in the group's coordinates.
        changed = vml_watermark_shape("FIELDWORK DRAFT", style=MEMBER_STYLE)
        self.assertTrue(self.watermark(self.headed(vml_group_run(changed)), seed))
        offset = vml_watermark_shape("FIELDWORK DRAFT", style=MEMBER_STYLE.replace("left:0;top:0", "left:5000;top:8000"))
        self.assertTrue(self.watermark(self.headed(vml_group_run(offset)), seed))

    def test_white_letters_paint_nothing_on_a_white_page(self) -> None:
        for label, paint, shown in (
            ("no fill colour, so VML's white", 'stroked="f"', False),
            ("white", 'fillcolor="white" stroked="f"', False),
            ("near white", 'fillcolor="#F8F8F8" stroked="f"', False),
            ("silver", 'fillcolor="silver" stroked="f"', True),
            ("white with VML's black outline", 'fillcolor="white"', True),
        ):
            with self.subTest(label=label):
                self.assertEqual(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT", paint=paint))), shown)
        white = vml_watermark_run("FIELDWORK DRAFT", paint='fillcolor="white" stroked="f"')
        header = f"<w:hdr {NAMESPACES}><w:p>{white}</w:p></w:hdr>"
        dark = self.document(
            paragraph("Body") + f'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>{PAGE_GEOMETRY}</w:sectPr>',
            parts={"word/header1.xml": header},
            settings=SHOWN_BACKGROUND,
            background=DARK_PAGE,
        )
        self.assertTrue(self.watermark(dark))

    def test_white_wordart_letters_paint_nothing(self) -> None:
        white_fill = '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="FFFFFF"/></w14:solidFill></w14:textFill>'
        for label, properties, shown in (
            ("white text fill", white_fill, False),
            ("white text colour", '<w:color w:val="FFFFFF"/>', False),
            ("white with a dark outline", white_fill + '<w14:textOutline w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="1F3864"/></w14:solidFill></w14:textOutline>', True),
            ("grey", '<w:color w:val="A6A6A6"/>', True),
        ):
            with self.subTest(label=label):
                doc = self.document(
                    paragraph("Body") + f'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>{PAGE_GEOMETRY}</w:sectPr>',
                    parts={"word/header1.xml": wordart_header(run_properties=properties)},
                )
                self.assertEqual(self.watermark(doc, text="CONFIDENTIAL"), shown)

    def test_an_opacity_written_as_a_percentage_is_read_as_one(self) -> None:
        for fill, shown in (('<v:fill opacity="0%"/>', False), ('<v:fill opacity="50%"/>', True), ('<v:fill opacity="0"/>', False)):
            with self.subTest(fill=fill):
                self.assertEqual(self.watermark(self.headed(vml_watermark_run("FIELDWORK DRAFT", fill=fill))), shown)
        outline_only = vml_watermark_run("FIELDWORK DRAFT", paint='fillcolor="silver" filled="f"', fill='<v:stroke opacity="0%"/>')
        self.assertFalse(self.watermark(self.headed(outline_only)))
        self.assertTrue(self.score(self.headed(vml_watermark_run("FIELDWORK DRAFT", fill='<v:fill opacity="50%"/>')), None, "word_header_watermark", opacity=0.5))


class HorizontalLineTests(DrawnObjectCase):
    def test_word_s_horizontal_line_spans_the_column(self) -> None:
        line = (
            '<w:r><w:pict><v:rect id="_x0000_i1025" style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" '
            'fillcolor="#a0a0a0" stroked="f"/></w:pict></w:r>'
        )
        office = 'xmlns:o="urn:schemas-microsoft-com:office:office"'
        doc = self.headed(line.replace("<v:rect ", f"<v:rect {office} "))
        self.assertTrue(self.score(doc, None, "word_header_footer_part", expected_present=True))
        speck = line.replace(' o:hralign="center" o:hrstd="t" o:hr="t"', "")
        self.assertFalse(self.score(self.headed(speck), None, "word_header_footer_part", expected_present=True))


class InvisibleMarksInHeaderTextTests(DrawnObjectCase):
    def test_marks_that_draw_nothing_do_not_change_the_text(self) -> None:
        for typed in ("Approved ✔️", "Appro͏ved ✔"):
            with self.subTest(typed=typed):
                doc = self.headed(f"<w:r><w:t>{typed}</w:t></w:r>")
                self.assertTrue(
                    self.score(doc, None, "word_header_footer_text", all_texts=["Approved ✔"], comparison="equals")
                )


class SlippedLetterDecoyTests(ShownFooterCase):
    PHRASE = "Annual Report"

    def test_a_letter_nobody_sees_slipped_into_the_original_beside_a_copy_answers_neither_way(self) -> None:
        seed = self.footed(f"<w:p><w:r><w:t>{self.PHRASE}</w:t></w:r></w:p>")
        slipped = (
            '<w:p><w:r><w:t>Annual Rep</w:t></w:r>'
            f'<w:r><w:rPr>{TINY_WHITE}</w:rPr><w:t>x</w:t></w:r><w:r><w:t>ort</w:t></w:r></w:p>'
        )
        copy = f"<w:p><w:r><w:rPr><w:b/>{TINY_WHITE}</w:rPr><w:t>{self.PHRASE}</w:t></w:r></w:p>"
        decoy = self.footed(slipped, copy)
        self.assertFalse(self.score(decoy, seed, "word_header_footer_font", required_text=self.PHRASE, bold=True))
        self.assertTrue(
            self.score(self.footed(f"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>{self.PHRASE}</w:t></w:r></w:p>"), seed,
                       "word_header_footer_font", required_text=self.PHRASE, bold=True)
        )



if __name__ == "__main__":
    unittest.main()
