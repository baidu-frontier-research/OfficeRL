from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import Mock

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import Compare, OpenXmlPackage
from officerl_rules.word_rules import drawing_picture
from officerl_rules.word_rules import page
from officerl_rules.word_rules import text_style
from officerl_rules.word_rules import word_dom

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
W10 = "urn:schemas-microsoft-com:office:word"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NAMESPACES = (
    f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:wp14="{WP14}" xmlns:a="{A}" '
    f'xmlns:pic="{PIC}" xmlns:wps="{WPS}" xmlns:v="{V}" xmlns:o="{O}" xmlns:w10="{W10}" xmlns:mc="{MC}"'
)
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"


def paragraph(text: str = "", *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


def picture(
    rel_id: str,
    name: str,
    *,
    anchor: bool,
    width: int,
    height: int,
    extra_shape: str = "",
    wrap: str = '<wp:wrapSquare wrapText="bothSides"/>',
    behind: str = "0",
    crop: str = "",
    blip: str = "",
) -> str:
    container = (
        f'<wp:anchor behindDoc="{behind}"><wp:positionH relativeFrom="margin"><wp:align>center</wp:align>'
        '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>720000</wp:posOffset>'
        f"</wp:positionV>{wrap}"
        if anchor
        else "<wp:inline>"
    )
    close = "</wp:anchor>" if anchor else "</wp:inline>"
    return (
        f"<w:r><w:drawing>{container}<wp:extent cx=\"{width}\" cy=\"{height}\"/>"
        f'<wp:docPr id="1" name="{name}" descr="{name} description"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:nvPicPr>"
        f'<pic:cNvPr id="1" name="{name}"/><pic:cNvPicPr><a:picLocks noResize="1"/>'
        "</pic:cNvPicPr></pic:nvPicPr><pic:blipFill>"
        f'<a:blip r:embed="{rel_id}">{blip}</a:blip>{crop}</pic:blipFill><pic:spPr>'
        '<a:prstGeom prst="rect"/><a:ln w="12700"><a:solidFill>'
        f'<a:srgbClr val="FF0000"/></a:solidFill></a:ln>{extra_shape}'
        f"</pic:spPr></pic:pic></a:graphicData></a:graphic>{close}</w:drawing></w:r>"
    )


def shape(
    name: str,
    *,
    geometry: str = "roundRect",
    text: str = "",
    fill: str = "",
    body: str = "",
    transform: str = "",
) -> str:
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else ""
    txbx = (
        f"<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>"
        if text
        else ""
    )
    return (
        '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="720000"/>'
        f'<wp:docPr id="7" name="{name}"/><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr/>'
        f'<wps:spPr>{transform}<a:prstGeom prst="{geometry}"/>{fill_xml}</wps:spPr>{txbx}'
        f"<wps:bodyPr {body}/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def image_effect(effect: str) -> str:
    """An artistic effect in the blip's image-effect extension, as Word writes it."""
    return (
        '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">'
        f'<a14:imgProps xmlns:a14="{A14}"><a14:imgLayer><a14:imgEffect>{effect}'
        "</a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext></a:extLst>"
    )


def relationship(rel_id: str, target: str) -> str:
    return f'<Relationship Id="{rel_id}" Type="{IMAGE_REL}" Target="{target}"/>'


def smartart_data(*texts: str, drawing_id: str = "") -> str:
    """A SmartArt data model whose ``doc`` point holds one node per text."""
    points = "".join(
        f'<dgm:pt modelId="n{index}"><dgm:t><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dgm:t></dgm:pt>'
        f'<dgm:pt modelId="s{index}" type="sibTrans" cxnId="c{index}"/>'
        for index, text in enumerate(texts)
    )
    connections = "".join(
        f'<dgm:cxn modelId="c{index}" srcId="doc" destId="n{index}" srcOrd="{index}" destOrd="0"/>'
        for index in reversed(range(len(texts)))
    )
    extension = (
        '<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
        f'<dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="{drawing_id}"/>'
        "</a:ext></dgm:extLst>"
        if drawing_id
        else ""
    )
    return (
        f'<dgm:dataModel xmlns:dgm="{DGM}" xmlns:a="{A}"><dgm:ptLst><dgm:pt modelId="doc" type="doc"/>'
        f"{points}</dgm:ptLst><dgm:cxnLst>{connections}</dgm:cxnLst>{extension}</dgm:dataModel>"
    )


class DrawingPictureRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        background: str = "",
        relationships: str = "",
        parts: dict[str, str | bytes] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}>{background}<w:body>{body}</w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + relationships
                + "</Relationships>",
            )
            for part_path, content in (parts or {}).items():
                archive.writestr(part_path, content)
        return OpenXmlPackage(path)

    def standard_document(
        self, *, reflection: str = "<a:effectLst><a:reflection/></a:effectLst>"
    ) -> OpenXmlPackage:
        hero = picture(
            "rIdImage1",
            "Hero Poster",
            anchor=True,
            width=3600000,
            height=1800000,
            extra_shape=reflection,
            blip=image_effect('<a14:artisticMosiaicBubbles trans="80000"/>'),
        )
        other = picture(
            "rIdImage2",
            "Other Picture",
            anchor=False,
            width=720000,
            height=360000,
        )
        textbox = (
            '<w:r><w:pict><v:shape id="TextBox 1" '
            'style="position:absolute;margin-left:2cm;margin-top:3cm;rotation:30;z-index:5">'
            '<v:textbox><w:txbxContent><w:p><w:r><w:t>Box copy</w:t></w:r></w:p>'
            "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        )
        smartart = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="1800000"/>'
            '<wp:docPr id="9" name="Diagram 1"/><a:graphic><a:graphicData>'
            f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="rIdDiagramData" r:lo="rIdDiagram"/>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        ole = (
            '<w:r><w:object><v:shape id="OLE 1" style="width:5cm;height:3cm">'
            '<v:imagedata r:id="rIdOlePreview" o:title=""/></v:shape>'
            '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="OLE 1" r:id="rIdOle"/>'
            "</w:object></w:r>"
        )
        relationships = (
            relationship("rIdImage1", "media/hero.png")
            + relationship("rIdImage2", "media/other.png")
            + relationship("rIdBackdrop", "media/backdrop.png")
            + relationship("rIdOlePreview", "media/budget.emf")
            + '<Relationship Id="rIdDiagramData" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="diagrams/data1.xml"/>'
            + '<Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/budget.xlsx"/>'
            '<Relationship Id="rIdDiagram" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout" Target="diagrams/layout1.xml"/>'
            '<Relationship Id="rIdDiagramDrawing" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="diagrams/drawing1.xml"/>'
            f'<Relationship Id="rIdSettings" Type="{R}/settings" Target="settings.xml"/>'
        )
        parts: dict[str, str | bytes] = {
            "word/media/hero.png": b"hero",
            "word/media/other.png": b"other",
            "word/media/backdrop.png": b"backdrop",
            "word/settings.xml": f"<w:settings {NAMESPACES}><w:displayBackgroundShape/></w:settings>",
            "word/embeddings/budget.xlsx": b"budget",
            "word/media/budget.emf": b"preview",
            "word/diagrams/data1.xml": smartart_data("Plan", drawing_id="rIdDiagramDrawing"),
            "word/diagrams/layout1.xml": f'<a:layoutDef xmlns:a="{A}" name="Radial Cycle"/>',
            "word/diagrams/drawing1.xml": (
                f'<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="{A}">'
                '<dsp:sp><a:txBody><a:p><a:r><a:t>Plan</a:t></a:r></a:p></a:txBody>'
                '<a:spPr><a:prstGeom prst="roundRect"/></a:spPr></dsp:sp></dsp:drawing>'
            ),
        }
        return self.document(
            paragraph("Hero paragraph", properties='<w:jc w:val="left"/>', runs=hero)
            + paragraph("Figure 1 Hero caption")
            + paragraph("Other paragraph", properties='<w:keepNext/>', runs=other)
            + paragraph("Text box", runs=textbox)
            + paragraph("Budget workbook", runs=ole)
            + paragraph("Diagram section")
            + paragraph("Cycle diagram", runs=smartart),
            background='<w:background><v:background><v:fill r:id="rIdBackdrop" type="tile" o:title="Backdrop"/></v:background></w:background>',
            relationships=relationships,
            parts=parts,
        )

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in drawing_picture.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)

    def check_page(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in page.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)

    def check_text_style(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in text_style.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class SelectorTests(DrawingPictureRuleCase):
    def test_picture_name_is_scoped_to_the_drawing_and_its_own_relationship(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(doc, "word_drawing_count", text="Hero paragraph", picture_name="hero.png", expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", text="Hero paragraph", picture_name="other.png", expected_count=0)
        )

        body_picture = picture("rIdSame", "Body Picture", anchor=False, width=360000, height=360000)
        collision = self.document(
            paragraph("Body", runs=body_picture),
            relationships=relationship("rIdSame", "media/body.png"),
            parts={
                "word/header1.xml": f"<w:hdr {NAMESPACES}><w:p/></w:hdr>",
                "word/_rels/header1.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + relationship("rIdSame", "media/header.png")
                    + "</Relationships>"
                ),
                "word/media/body.png": b"body",
                "word/media/header.png": b"header",
            },
        )
        self.assertTrue(
            self.check(collision, "word_drawing_count", picture_name="header.png", expected_count=0)
        )

    def test_page_scope_uses_page_break_semantics(self) -> None:
        first = picture("rIdFirst", "First page", anchor=False, width=360000, height=360000)
        second = picture("rIdSecond", "Second page", anchor=False, width=360000, height=360000)
        doc = self.document(
            paragraph("Line break", runs="<w:r><w:br/></w:r>")
            + paragraph("First", runs=first)
            + paragraph("Page boundary", runs='<w:r><w:br w:type="page"/></w:r>')
            + paragraph("Second", runs=second)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", page_index=1, drawing_type="picture", expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", page_index=2, picture_name="Second page", expected_count=1)
        )

    def test_section_scope_includes_table_drawings(self) -> None:
        table_picture = picture("rIdTable", "Table picture", anchor=False, width=360000, height=360000)
        doc = self.document(
            "<w:tbl><w:tr><w:tc>"
            + paragraph("Table cell", runs=table_picture)
            + "</w:tc></w:tr></w:tbl><w:sectPr/>"
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", section_index=1, picture_name="Table picture", expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", section_index=-1, drawing_type="picture", expected_count=1)
        )
        # A section that is not there is a missing container, not an emptied
        # one: deleting a section break (resaving leaves one section with the
        # picture still in it) must not satisfy "no drawing in section 2".
        self.assertFalse(self.check(doc, "word_drawing_count", section_index=2, expected_count=0))

    def test_absence_in_a_section_needs_the_section_to_be_there(self) -> None:
        # Two sections, a picture in section 2. "No picture in section 2" is
        # false while it is there, and a legitimate removal (section 2 kept,
        # empty) satisfies it -- but deleting the section break, leaving one
        # section with the picture, must not.
        anchored = picture("rIdS2", "Hero", anchor=False, width=360000, height=360000)
        two_sections = (
            paragraph("Section one", properties='<w:sectPr><w:type w:val="nextPage"/></w:sectPr>')
            + paragraph("Section two", runs=anchored)
            + "<w:sectPr/>"
        )
        present = self.document(two_sections)
        self.assertFalse(self.check(present, "word_drawing_count", section_index=2, expected_count=0))
        emptied = self.document(
            paragraph("Section one", properties='<w:sectPr><w:type w:val="nextPage"/></w:sectPr>')
            + paragraph("Section two") + "<w:sectPr/>"
        )
        self.assertTrue(self.check(emptied, "word_drawing_count", section_index=2, expected_count=0))
        break_deleted = self.document(paragraph("Section one") + paragraph("Section two", runs=anchored) + "<w:sectPr/>")
        self.assertFalse(self.check(break_deleted, "word_drawing_count", section_index=2, expected_count=0))


        header_picture = picture("rIdHeaderImage", "Header mark", anchor=False, width=360000, height=360000)
        doc = self.document(
            '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>',
            relationships=(
                '<Relationship Id="rIdHeader" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
                'Target="header1.xml"/>'
            ),
            parts={
                "word/header1.xml": f"<w:hdr {NAMESPACES}>{paragraph('', runs=header_picture)}</w:hdr>",
            },
        )
        self.assertTrue(
            self.check(
                doc,
                "word_drawing_count",
                section_index=1,
                header_reference_type="default",
                picture_name="Header mark",
                expected_count=1,
            )
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", header_reference_type="default", expected_count=1)
        )
        # Section 2 is not there, so "no drawing in section 2's header" is not
        # vacuously satisfied: the missing section is a missing container.
        self.assertFalse(
            self.check(doc, "word_drawing_count", section_index=2, header_reference_type="default", expected_count=0)
        )
        self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="picture", expected_count=0))

    def test_caption_text_reads_the_adjacent_paragraph_only(self) -> None:
        doc = self.standard_document()
        # The caption sits between the hero picture and another, as near to both, and no caption of
        # the document tells which side its pictures are on: it labels neither, not both.
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Hero caption", expected_count=0)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Hero caption", drawing_index=1, picture_name="Hero Poster", expected_count=0)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Budget workbook", expected_count=1, drawing_type="textbox")
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Budget workbook", expected_count=0, drawing_type="picture")
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Box copy", expected_count=0)
        )
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="hero CAPTION", picture_name="Hero Poster", expected_count=0)
        )
        # The paragraph after the hero picture's is text, so the caption beside it labels the hero picture.
        other = picture("rIdImage2", "Other Picture", anchor=False, width=720000, height=360000)
        hero = picture("rIdImage1", "Hero Poster", anchor=False, width=720000, height=360000)
        spaced = self.document(
            paragraph("Hero paragraph", runs=hero) + paragraph("Figure 1 Hero caption") + paragraph("Notes")
            + paragraph("Other paragraph", runs=other),
            relationships=relationship("rIdImage1", "media/hero.png") + relationship("rIdImage2", "media/other.png"),
            parts={"word/media/hero.png": b"hero", "word/media/other.png": b"other"},
        )
        self.assertTrue(
            self.check(spaced, "word_drawing_count", caption_text="hero CAPTION", picture_name="Hero Poster", expected_count=1)
        )
        self.assertTrue(self.check(spaced, "word_drawing_count", caption_text="Hero caption", expected_count=1))

    def test_picture_source_requires_identical_file_bytes(self) -> None:
        png_header = (
            b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"
            b"\x00\x00\x00\x01\x00\x00\x00\x01"
        )
        embedded = png_header + b"embedded-pixels"
        source = Path(self._temporary.name) / "source.png"
        source.write_bytes(png_header + b"different-pixels")
        context = Mock()
        context.find_question_file.return_value = source
        context.result_path = None
        rule = RuleDefinition(
            "word_picture_source",
            {"source_file": source.name},
            id="test",
            error_message="test",
        )
        spec = next(
            spec
            for spec in drawing_picture.RULE_SPECS
            if spec.name == "word_picture_source"
        )
        with self.document(
            paragraph(
                "Picture",
                runs=picture(
                    "rIdSource",
                    "Source",
                    anchor=False,
                    width=360000,
                    height=360000,
                ),
            ),
            relationships=relationship("rIdSource", "media/source.png"),
            parts={"word/media/source.png": embedded},
        ) as doc:
            self.assertFalse(spec.evaluate(doc, rule, context))
            source.write_bytes(embedded)
            self.assertTrue(spec.evaluate(doc, rule, context))

    def test_type_geometry_text_and_index_filters(self) -> None:
        doc = self.document(
            paragraph("Shapes", runs=shape("Note", text="Only here") + shape("Plain", geometry="ellipse"))
            + paragraph("Picture", runs=picture("rIdP", "Photo", anchor=False, width=360000, height=360000)),
            relationships=relationship("rIdP", "media/photo.png"),
        )
        self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="shape", expected_count=2))
        self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="textbox", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="picture", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", geometry="ellipse", expected_count=1))
        self.assertTrue(
            self.check(doc, "word_drawing_text", drawing_type="shape", drawing_index=2, expected_text="Only here")
            is False
        )
        self.assertTrue(
            self.check(doc, "word_drawing_text", drawing_type="shape", drawing_index=1, expected_text="Only here")
        )

    def test_markup_compatibility_choice_is_counted_once(self) -> None:
        alternate = self.document(
            paragraph(
                "Compatibility picture",
                runs=(
                    '<mc:AlternateContent><mc:Choice Requires="pic">'
                    + picture("rIdChoice", "Choice Picture", anchor=False, width=360000, height=360000)
                    + "</mc:Choice><mc:Fallback>"
                    + picture("rIdFallback", "Fallback Picture", anchor=False, width=360000, height=360000)
                    + "</mc:Fallback></mc:AlternateContent>"
                ),
            )
        )
        self.assertTrue(self.check(alternate, "word_drawing_count", drawing_type="picture", expected_count=1))
        self.assertTrue(
            self.check(alternate, "word_drawing_count", picture_name="Fallback Picture", expected_count=0)
        )


class LayoutRuleTests(DrawingPictureRuleCase):
    def test_size_reads_the_selected_drawing_in_centimeters(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(doc, "word_drawing_size", picture_name="Hero Poster", expected_width=10, expected_height=5)
        )
        self.assertFalse(self.check(doc, "word_drawing_size", picture_name="Other Picture", expected_width=10))
        self.assertTrue(
            self.check(doc, "word_drawing_size", drawing_type="picture", expected_width=3, comparison="less_than")
        )
        self.assertTrue(
            self.check(doc, "word_drawing_size", text="Other paragraph", expected_width=2, expected_height=1)
        )
        self.assertFalse(self.check(doc, "word_drawing_size", text="Hero caption", expected_width=10))

    def test_wrap_styles(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Hero Poster", wrap="square"))
        self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Hero Poster", wrap="floating"))
        self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Other Picture", wrap="inline"))
        self.assertFalse(self.check(doc, "word_drawing_wrap", picture_name="Other Picture", wrap="floating"))
        self.assertTrue(self.check(doc, "word_drawing_wrap", drawing_type="textbox", wrap="in_front_of_text"))

        behind = self.document(
            paragraph(
                "Watermark",
                runs=picture("rIdB", "Backdrop", anchor=True, width=360000, height=360000, wrap="<wp:wrapNone/>", behind="1"),
            ),
            relationships=relationship("rIdB", "media/b.png"),
        )
        self.assertTrue(self.check(behind, "word_drawing_wrap", wrap="behind_text"))
        self.assertFalse(self.check(behind, "word_drawing_wrap", wrap="in_front_of_text"))

    def test_a_square_wrap_needs_the_sides_text_flows_around(self) -> None:
        # LibreOffice draws a square wrap without a valid wrapText as top and
        # bottom, so its style cannot be read; the drawing still floats.
        for wrap in ('<wp:wrapSquare wrapText="both"/>', "<wp:wrapSquare/>", '<wp:wrapTight wrapText="all"/>'):
            with self.subTest(wrap=wrap):
                doc = self.document(
                    paragraph("Figure", runs=picture("rIdW", "Wrapped", anchor=True, width=360000, height=360000, wrap=wrap)),
                    relationships=relationship("rIdW", "media/w.png"),
                )
                for wanted in ("square", "tight", "top_and_bottom", "floating", "inline"):
                    self.assertFalse(self.check(doc, "word_drawing_wrap", picture_name="Wrapped", wrap=wanted))
        for side in ("bothSides", "left", "right", "largest"):
            doc = self.document(
                paragraph(
                    "Figure",
                    runs=picture(
                        "rIdW", "Wrapped", anchor=True, width=360000, height=360000,
                        wrap=f'<wp:wrapSquare wrapText="{side}"/>',
                    ),
                ),
                relationships=relationship("rIdW", "media/w.png"),
            )
            self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Wrapped", wrap="square"))

    def test_position_reads_alignment_reference_and_offset_of_floating_drawings(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                doc,
                "word_drawing_position",
                picture_name="Hero Poster",
                axis="horizontal",
                alignment="center",
                relative_from=["margin", "page"],
            )
        )
        self.assertFalse(
            self.check(doc, "word_drawing_position", picture_name="Hero Poster", axis="horizontal", relative_from=["page"])
        )
        self.assertTrue(self.check(doc, "word_drawing_position", picture_name="Hero Poster", axis="vertical", offset=2))
        self.assertFalse(self.check(doc, "word_drawing_position", picture_name="Other Picture", axis="horizontal", alignment="center"))
        self.assertTrue(self.check(doc, "word_drawing_position", drawing_type="textbox", axis="vertical", offset=3))

    def test_alignment_uses_anchor_for_floating_and_paragraph_for_inline(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_drawing_alignment", picture_name="Hero Poster", alignment="center"))
        self.assertTrue(self.check(doc, "word_drawing_alignment", picture_name="Other Picture", alignment="left"))
        self.assertFalse(self.check(doc, "word_drawing_alignment", drawing_type="picture", alignment="center", minimum_count=2))

    def test_keep_next_and_order_read_the_holding_paragraph(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_drawing_keep_next", picture_name="Other Picture", keep_next=True))
        self.assertTrue(self.check(doc, "word_drawing_keep_next", picture_name="Hero Poster", keep_next=False))
        self.assertTrue(self.check(doc, "word_drawing_keep_next", drawing_type="picture", keep_next=True))
        self.assertFalse(self.check(doc, "word_drawing_keep_next", drawing_type="picture", keep_next=True, minimum_count=2))
        self.assertTrue(
            self.check(doc, "word_drawing_order", picture_name="Other Picture", anchor_text="Hero caption", relative_position="after")
        )
        self.assertFalse(
            self.check(doc, "word_drawing_order", picture_name="Hero Poster", anchor_text="Hero caption", relative_position="after")
        )
        self.assertTrue(
            self.check(doc, "word_drawing_order", picture_name="Hero Poster", anchor_text="Hero caption", relative_position="before_or_at")
        )


class FormatRuleTests(DrawingPictureRuleCase):
    def test_fill_and_line_read_shape_properties_only(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(doc, "word_drawing_fill_line", picture_name="Hero Poster", line_color="FF0000", line_width_points=1)
        )
        self.assertFalse(self.check(doc, "word_drawing_fill_line", picture_name="Hero Poster", fill_color="FF0000"))
        shapes = self.document(paragraph("Shapes", runs=shape("Box", fill="1F4E79")))
        self.assertTrue(self.check(shapes, "word_drawing_fill_line", geometry="roundRect", fill_color="1F4E79"))
        self.assertFalse(self.check(shapes, "word_drawing_fill_line", geometry="rect", fill_color="1F4E79"))


    def test_a_vml_rectangle_is_selected_by_its_id(self) -> None:
        doc = self.document(
            paragraph(
                "Shapes",
                runs='<w:r><w:pict><v:rect id="Rectangle 3" style="position:absolute;width:100pt;height:50pt" '
                'fillcolor="red"/></w:pict></w:r>',
            )
        )
        self.assertTrue(self.check(doc, "word_drawing_count", picture_name="Rectangle 3", expected_count=1))
        self.assertFalse(self.check(doc, "word_drawing_count", picture_name="Rectangle 4", expected_count=1))

    def test_text_uses_visible_text_with_normalization(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_drawing_text", drawing_type="textbox", expected_text="boxcopy"))
        self.assertTrue(self.check(doc, "word_drawing_text", drawing_type="textbox", expected_text="Box copy", comparison="equals"))
        self.assertFalse(self.check(doc, "word_drawing_text", drawing_type="textbox", expected_text="Box", comparison="equals"))
        generic_shape = self.document(
            paragraph(
                "Shape",
                runs=(
                    '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><a:graphic><a:graphicData><wps:wsp>'
                    '<a:txBody><a:p><a:r><a:t>Not a text box</a:t></a:r></a:p></a:txBody>'
                    "</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
                ),
            )
        )
        self.assertFalse(self.check(generic_shape, "word_drawing_text", drawing_type="textbox", expected_text="Not a text box"))
        self.assertTrue(self.check(generic_shape, "word_drawing_text", drawing_type="shape", expected_text="Not a text box"))

    def test_shared_shape_helpers_keep_text_style_rules_structural(self) -> None:
        vml_shape = (
            '<w:r><w:pict><v:roundrect strokecolor="FF0000"><v:textbox><w:txbxContent><w:p><w:r>'
            '<w:rPr><w:sz w:val="28"/></w:rPr><w:t>Label</w:t>'
            '</w:r></w:p></w:txbxContent></v:textbox></v:roundrect></w:pict></w:r>'
        )
        doc = self.document(paragraph("Shape", runs=vml_shape) + "<w:sectPr/>")
        self.assertTrue(
            self.check_text_style(
                doc,
                "word_section_shape_text_font_size",
                section_index=1,
                geometry="roundRect",
                text="Label",
                expected_size=14,
            )
        )
        self.assertTrue(
            self.check(doc, "word_drawing_fill_line", geometry="roundRect", line_color="FF0000")
        )
        self.assertTrue(self.check(doc, "word_drawing_count", geometry="roundRect", drawing_type="textbox", expected_count=1))


class StructuredObjectTests(DrawingPictureRuleCase):

    def test_embedded_object_binds_object_paragraph_and_dimensions(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(doc, "word_embedded_object", program_id="Excel.Sheet.12", visible_text="budgetworkbook", expected_width=5, expected_height=3)
        )
        self.assertTrue(self.check(doc, "word_embedded_object", relationship_target="budget.xlsx"))
        self.assertFalse(self.check(doc, "word_embedded_object", relationship_target="budget.xlsx", expected_width=4))
        self.assertTrue(self.check(doc, "word_embedded_object", after_text="Text box", program_id="Excel.Sheet.12"))
        self.assertFalse(self.check(doc, "word_embedded_object", text="Text box", program_id="Excel.Sheet.12"))


class ResavedDrawingEncodingTests(DrawingPictureRuleCase):
    """A drawing property counts where Word paints it, in each encoding that paints it."""

    def pictured(self, name: str, **options: str) -> OpenXmlPackage:
        return self.document(
            paragraph("Figure", runs=picture("rIdPic", name, anchor=False, width=720000, height=360000, **options)),
            relationships=relationship("rIdPic", "media/pic.png"),
            parts={"word/media/pic.png": b"pic"},
        )

    def test_a_drawing_outside_a_run_is_not_drawn(self) -> None:
        drawing = picture("rIdPic", "Loose", anchor=False, width=720000, height=360000)
        bare = drawing.removeprefix("<w:r>").removesuffix("</w:r>")
        loose = self.document(f"<w:p>{bare}</w:p>", relationships=relationship("rIdPic", "media/pic.png"))
        self.assertTrue(self.check(loose, "word_drawing_count", drawing_type="picture", expected_count=0))
        choice = (
            f'<w:p><mc:AlternateContent><mc:Choice Requires="wps">{bare}</mc:Choice>'
            "<mc:Fallback><w:r><w:t>Loose</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>"
        )
        in_choice = self.document(choice, relationships=relationship("rIdPic", "media/pic.png"))
        self.assertTrue(self.check(in_choice, "word_drawing_count", drawing_type="picture", expected_count=0))
        run_choice = self.document(
            choice.replace(bare, drawing), relationships=relationship("rIdPic", "media/pic.png")
        )
        self.assertTrue(self.check(run_choice, "word_drawing_count", drawing_type="picture", expected_count=1))


    def diagram(self, data: str, *, drawing: str | None = None) -> OpenXmlPackage:
        frame = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="1800000"/>'
            '<wp:docPr id="9" name="Diagram 1"/><a:graphic><a:graphicData>'
            f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="rIdData" r:lo="rIdLayout"/>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        layout = (
            f'<dgm:layoutDef xmlns:dgm="{DGM}" uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/process1">'
            '<dgm:layoutNode name="Name0"><dgm:shape/><dgm:forEach name="nodesForEach" axis="ch" ptType="node">'
            '<dgm:layoutNode name="node"><dgm:shape type="roundRect"/></dgm:layoutNode>'
            '<dgm:forEach name="sibTransForEach" axis="followSib" ptType="sibTrans" cnt="1">'
            '<dgm:layoutNode name="sibTrans"><dgm:shape type="rightArrow"/></dgm:layoutNode>'
            "</dgm:forEach></dgm:forEach></dgm:layoutNode></dgm:layoutDef>"
        )
        parts: dict[str, str | bytes] = {
            "word/diagrams/data1.xml": data,
            "word/diagrams/layout1.xml": layout,
            "word/theme/theme1.xml": f'<a:theme xmlns:a="{A}" name="Office"/>',
        }
        if drawing is not None:
            parts["word/diagrams/drawing1.xml"] = drawing
        return self.document(
            paragraph("Workflow", runs=frame),
            relationships=(
                '<Relationship Id="rIdData" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="diagrams/data1.xml"/>'
                '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout" Target="diagrams/layout1.xml"/>'
                '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
                '<Relationship Id="rIdCache" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="diagrams/drawing1.xml"/>'
            ),
            parts=parts,
        )

    CACHE = (
        f'<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="{A}">'
        '<dsp:sp><dsp:spPr><a:prstGeom prst="ellipse"/></dsp:spPr><dsp:txBody><a:p><a:r><a:t>Cached step</a:t></a:r></a:p></dsp:txBody></dsp:sp>'
        "</dsp:drawing>"
    )

    def test_a_smartart_shape_is_not_a_geometry_only_when_none_of_its_geometries_is(self) -> None:
        SmartArtShape = drawing_picture.SmartArtShape
        matches = drawing_picture.smartart_geometry_matches
        not_equals = Compare.NOT_EQUALS
        connector = SmartArtShape("", ["line", "triangle"])
        self.assertFalse(matches(connector, "line", not_equals))
        self.assertTrue(matches(connector, "ellipse", not_equals))
        self.assertFalse(matches(SmartArtShape("", ["line", "arrow"]), "arrow", not_equals))
        self.assertTrue(matches(SmartArtShape("", ["line", "arrow"]), "stealth", Compare.EQUALS))
        self.assertFalse(matches(SmartArtShape("", []), "ellipse", not_equals))

    def ole(self, shape: str, *, shape_id: str = "OLE 1", target: str = "embeddings/budget.xlsx") -> OpenXmlPackage:
        named = f' ShapeID="{shape_id}"' if shape_id else ""
        return self.document(
            paragraph(
                "Budget workbook",
                runs=(
                    f"<w:r><w:object>{shape}"
                    f'<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12"{named} DrawAspect="Content" r:id="rIdOle"/>'
                    "</w:object></w:r>"
                ),
            ),
            relationships=(
                '<Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" '
                f'Target="{target}"/>' + relationship("rIdPreview", "media/image1.emf")
            ),
            parts={"word/media/image1.emf": b"preview", f"word/{target}": b"workbook"},
        )

    def test_an_embedded_object_shows_through_its_preview_picture(self) -> None:
        preview = '<v:shape id="OLE 1" style="width:7.5cm;height:3.8cm"><v:imagedata r:id="rIdPreview" o:title=""/></v:shape>'
        self.assertTrue(self.check(self.ole(preview), "word_embedded_object", program_id="Excel.Sheet.12", expected_width=7.5, expected_height=3.8))
        self.assertTrue(self.check(self.ole(preview, shape_id=""), "word_embedded_object", program_id="Excel.Sheet.12"))
        self.assertFalse(self.check(self.ole(preview, shape_id="OLE 2"), "word_embedded_object", program_id="Excel.Sheet.12"))
        textbox = (
            '<v:shape id="OLE 1" style="width:8.5cm;height:5.0cm"><v:textbox><w:txbxContent>'
            "<w:p><w:r><w:t>PicoTest test matrix</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>"
        )
        self.assertFalse(self.check(self.ole(textbox), "word_embedded_object", program_id="Excel.Sheet.12"))
        self.assertFalse(self.check(self.ole(textbox, shape_id=""), "word_embedded_object", visible_text="PicoTest test matrix"))

    def test_the_embedded_part_name_does_not_select_an_object(self) -> None:
        preview = '<v:shape id="OLE 1" style="width:7.5cm;height:3.8cm"><v:imagedata r:id="rIdPreview" o:title=""/></v:shape>'
        renamed = self.ole(preview, target="embeddings/oleObject1.xlsx")
        self.assertTrue(self.check(renamed, "word_embedded_object", relationship_target="galapagos_trip_budget", program_id="Excel.Sheet.12", expected_width=7.5))


class ContractAndMigrationTests(DrawingPictureRuleCase):
    def test_contract_fragments_follow_catalog_schema(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads((root / "taskgen/core/rule_contracts/catalog.schema.json").read_text())
        validator = Draft202012Validator(schema)
        names: list[str] = []
        for name in (
            "drawing_picture_content.json",
            "drawing_picture_layout.json",
            "drawing_picture_format.json",
            "drawing_picture_shapes.json",
        ):
            with self.subTest(path=name):
                data = json.loads((root / "taskgen/core/rule_contracts/contracts/word" / name).read_text())
                self.assertEqual(list(validator.iter_errors(data)), [])
                names.extend(contract["name"] for contract in data["contracts"])
                serialized = json.dumps(data)
                for retired_parameter in (
                    "tolerance",
                    "location_required",
                    "required_element",
                    "margin_left",
                    "line_width_emu",
                    "object_kind",
                    "selector_color",
                    "name_prefix",
                    "cover_page",
                    "content_scope",
                    "count_unit",
                    "effect_attributes",
                    "contains_text",
                ):
                    self.assertNotIn(retired_parameter, serialized)
                for contract in data["contracts"]:
                    declared = set(contract["params_schema"]["properties"])
                    located = {"header_reference_type", "section_index", "page_index", "caption_text"}
                    if contract["name"] in ("word_drawing_count", "word_picture_source"):
                        self.assertTrue(located <= declared, contract["name"])
                    elif contract["name"] != "word_embedded_object":
                        self.assertFalse(located & declared, contract["name"])
                        self.assertNotIn("occurrence", declared, contract["name"])
                        self.assertLessEqual(len(declared), 10, contract["name"])
                    if "minimum_count" in declared:
                        self.assertIn(contract["name"], ("word_drawing_alignment", "word_drawing_keep_next", "word_drawing_lock"))
        self.assertEqual(sorted(names), sorted(spec.name for spec in drawing_picture.RULE_SPECS))

class PictureCropTests(DrawingPictureRuleCase):
    def doc(self, crop: str) -> OpenXmlPackage:
        return self.document(
            paragraph(
                runs=picture(
                    "rId1", "Hero Poster", anchor=False, width=1800000, height=720000,
                    crop=crop,
                )
            ),
            relationships=relationship("rId1", "media/image1.png"),
        )

    def test_a_crop_is_read_as_a_percentage_of_the_original(self) -> None:
        doc = self.doc('<a:srcRect l="25000" b="10000"/>')
        self.assertTrue(
            self.check(doc, "word_picture_crop", edge="left", expected_percent=25)
        )
        self.assertTrue(
            self.check(doc, "word_picture_crop", edge="bottom", expected_percent=10)
        )
        self.assertFalse(
            self.check(doc, "word_picture_crop", edge="left", expected_percent=10)
        )

    def test_an_edge_the_crop_does_not_state_is_uncropped(self) -> None:
        doc = self.doc('<a:srcRect l="25000"/>')
        self.assertTrue(
            self.check(doc, "word_picture_crop", edge="right", expected_percent=0)
        )

    def test_a_picture_with_no_crop_at_all_is_uncropped(self) -> None:
        doc = self.doc("")
        self.assertTrue(
            self.check(doc, "word_picture_crop", edge="top", expected_percent=0)
        )
        self.assertFalse(
            self.check(doc, "word_picture_crop", edge="top", expected_percent=25)
        )

    def test_the_comparison_can_be_a_bound(self) -> None:
        doc = self.doc('<a:srcRect l="25000"/>')
        self.assertTrue(
            self.check(
                doc,
                "word_picture_crop",
                edge="left",
                expected_percent=10,
                crop_comparison="greater_than",
            )
        )


class NamedPictureAndNegationTests(DrawingPictureRuleCase):
    """A picture rule names its picture, and a negation holds of every selected one."""

    def two_pictures(self, first: str = "", second: str = "", *, blip: str = "", between: str = "") -> OpenXmlPackage:
        return self.document(
            paragraph("First", runs=picture("rId1", "Pic A", anchor=False, width=720000, height=360000, crop=first, blip=blip))
            + between
            + paragraph("Second", runs=picture("rId1", "Pic B", anchor=False, width=720000, height=360000, crop=second)),
            relationships=relationship("rId1", "media/a.png"),
            parts={"word/media/a.png": b"a"},
        )

    def test_a_crop_is_judged_on_the_named_picture(self) -> None:
        doc = self.two_pictures('<a:srcRect l="20000"/>')
        self.assertFalse(self.check(doc, "word_picture_crop", picture_name="Pic B", edge="left", expected_percent=20))
        self.assertTrue(self.check(doc, "word_picture_crop", picture_name="Pic A", edge="left", expected_percent=20))
        self.assertTrue(self.check(doc, "word_picture_crop", picture_name="Pic B", edge="left", expected_percent=0))
        self.assertTrue(self.check(doc, "word_picture_crop", text="Second", edge="left", expected_percent=0))
        self.assertTrue(self.check(doc, "word_picture_crop", drawing_index=1, edge="left", expected_percent=20))

    def test_no_crop_holds_of_every_selected_picture_and_ignores_text_boxes(self) -> None:
        doc = self.two_pictures('<a:srcRect l="20000"/>', between=paragraph("Box", runs=shape("TextBox 1", geometry="rect", text="hello")))
        self.assertFalse(self.check(doc, "word_picture_crop", edge="left", expected_percent=0))
        self.assertFalse(self.check(doc, "word_picture_crop", drawing_index=2, edge="left", expected_percent=0))
        self.assertFalse(self.check(doc, "word_picture_crop", edge="left", expected_percent=5, crop_comparison="less_than"))
        boxes = self.document(paragraph("Box", runs=shape("TextBox 1", geometry="rect", text="hello")))
        self.assertFalse(self.check(boxes, "word_picture_crop", edge="left", expected_percent=0))

    def test_a_vml_picture_crops_by_its_imagedata_fractions(self) -> None:
        def legacy(crop: str) -> OpenXmlPackage:
            run = (
                '<w:r><w:pict><v:shape id="Picture 1" type="#_x0000_t75" style="width:100pt;height:50pt">'
                f'<v:imagedata r:id="rId1" o:title="" {crop}/></v:shape></w:pict></w:r>'
            )
            return self.document(paragraph("Legacy", runs=run), relationships=relationship("rId1", "media/a.png"))

        fixed = legacy('cropleft="13107f" cropbottom="0.1"')
        self.assertTrue(self.check(fixed, "word_picture_crop", edge="left", expected_percent=20))
        self.assertFalse(self.check(fixed, "word_picture_crop", edge="left", expected_percent=0))
        self.assertTrue(self.check(fixed, "word_picture_crop", edge="bottom", expected_percent=10))
        self.assertTrue(self.check(fixed, "word_picture_crop", edge="top", expected_percent=0))

    def test_a_negation_by_index_alone_fails_once_the_target_is_deleted(self) -> None:
        mirrored = picture(
            "rId1", "Pic A", anchor=False, width=720000, height=360000,
            extra_shape="<a:effectLst><a:reflection/></a:effectLst>",
        )
        plain = picture("rId1", "Pic B", anchor=False, width=720000, height=360000)
        relationships = relationship("rId1", "media/a.png")
        deleted = self.document(paragraph("First") + paragraph("Second", runs=plain), relationships=relationships)
        self.assertFalse(self.check(deleted, "word_drawing_keep_next", drawing_index=1, keep_next=False))
        self.assertFalse(self.check(deleted, "word_drawing_keep_next", picture_name="Pic A", keep_next=False))
        kept = self.document(
            paragraph("First", runs=mirrored) + paragraph("Second", runs=plain),
            relationships=relationships,
        )
        self.assertTrue(self.check(kept, "word_drawing_keep_next", picture_name="Pic A", keep_next=False))
        self.assertTrue(self.check(kept, "word_drawing_keep_next", drawing_type="picture", keep_next=False, minimum_count=2))
        self.assertFalse(self.check(kept, "word_drawing_keep_next", drawing_type="picture", keep_next=False, minimum_count=3))


    def test_inline_wrapping_is_a_negation(self) -> None:
        floating = picture("rId1", "Pic A", anchor=True, width=720000, height=360000)
        plain = picture("rId1", "Pic B", anchor=False, width=720000, height=360000)
        relationships = relationship("rId1", "media/a.png")
        doc = self.document(paragraph("First", runs=floating) + paragraph("Second", runs=plain), relationships=relationships)
        self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Pic B", wrap="inline"))
        self.assertTrue(self.check(doc, "word_drawing_wrap", text="Second", wrap="inline"))
        self.assertFalse(self.check(doc, "word_drawing_wrap", picture_name="Pic A", wrap="inline"))
        self.assertFalse(self.check(doc, "word_drawing_wrap", wrap="inline"))
        self.assertFalse(self.check(doc, "word_drawing_wrap", drawing_index=2, wrap="inline"))
        deleted = self.document(paragraph("First") + paragraph("Second", runs=plain), relationships=relationships)
        self.assertFalse(self.check(deleted, "word_drawing_wrap", picture_name="Pic A", wrap="inline"))
        self.assertFalse(self.check(deleted, "word_drawing_wrap", drawing_index=1, wrap="inline"))

    def test_a_picture_in_the_anchor_paragraph_is_ordered_by_its_run(self) -> None:
        figure = picture("rId1", "Figure", anchor=False, width=720000, height=360000)
        relationships = relationship("rId1", "media/a.png")
        params = {"anchor_text": "Anchor text", "picture_name": "Figure"}
        trailing = self.document(
            paragraph("Intro") + paragraph("Anchor text", runs=figure) + paragraph("Next"),
            relationships=relationships,
        )
        self.assertTrue(self.check(trailing, "word_drawing_order", relative_position="after", **params))
        self.assertFalse(self.check(trailing, "word_drawing_order", relative_position="before_or_at", **params))
        leading = self.document(
            paragraph("Intro") + f"<w:p>{figure}<w:r><w:t>Anchor text</w:t></w:r></w:p>" + paragraph("Next"),
            relationships=relationships,
        )
        self.assertFalse(self.check(leading, "word_drawing_order", relative_position="after", **params))
        self.assertTrue(self.check(leading, "word_drawing_order", relative_position="before_or_at", **params))

    def test_without_a_shipped_file_the_seed_holds_the_picture(self) -> None:
        spec = next(spec for spec in drawing_picture.RULE_SPECS if spec.name == "word_picture_source")
        rule = RuleDefinition("word_picture_source", {"source_file": "logo.png"}, id="test", error_message="test")

        def document(name: str, data: bytes) -> OpenXmlPackage:
            return self.document(
                paragraph("Logo", runs=picture("rId1", name, anchor=False, width=360000, height=360000)),
                relationships=relationship("rId1", "media/image1.png"),
                parts={"word/media/image1.png": data},
            )

        seed = document("logo.png", b"logo-pixels")
        context = Mock()
        context.find_question_file.return_value = None
        context.result_path = None
        context.seed_document.return_value = seed
        self.assertTrue(spec.evaluate(document("Picture 2", b"logo-pixels"), rule, context))
        # A picture named after the file is not the file.
        self.assertFalse(spec.evaluate(document("logo.png", b"other-pixels"), rule, context))
        context.seed_document.return_value = None
        self.assertFalse(spec.evaluate(document("logo.png", b"logo-pixels"), rule, context))

    def test_an_svg_picture_matches_its_svg_source(self) -> None:
        svg = b'<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>'
        source = Path(self._temporary.name) / "logo.svg"
        source.write_bytes(svg)
        context = Mock()
        context.find_question_file.return_value = source
        context.result_path = None
        blip = (
            '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
            '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/>'
            "</a:ext></a:extLst>"
        )
        spec = next(spec for spec in drawing_picture.RULE_SPECS if spec.name == "word_picture_source")
        rule = RuleDefinition("word_picture_source", {"source_file": source.name}, id="test", error_message="test")
        with self.document(
            paragraph("Logo", runs=picture("rIdPng", "Logo", anchor=False, width=360000, height=360000, blip=blip)),
            relationships=relationship("rIdPng", "media/image1.png") + relationship("rIdSvg", "media/image2.svg"),
            parts={"word/media/image1.png": b"png-fallback", "word/media/image2.svg": svg},
        ) as doc:
            self.assertTrue(spec.evaluate(doc, rule, context))
            source.write_bytes(b"png-fallback")
            self.assertTrue(spec.evaluate(doc, rule, context))
            source.write_bytes(b"other")
            self.assertFalse(spec.evaluate(doc, rule, context))


class EffectSelectionTests(DrawingPictureRuleCase):
    """A rule reads the drawing and the anchor a reader sees."""

    def test_the_order_anchor_is_the_heading_not_an_earlier_mention(self) -> None:
        figure = picture("rId1", "Pilot Architecture Diagram", anchor=False, width=360000, height=360000)
        doc = self.document(
            paragraph("Section 3 (Evaluation Protocol) explains the tests.")
            + paragraph(runs=figure)
            + paragraph("Evaluation Protocol", properties='<w:pStyle w:val="Heading1"/>')
            + paragraph("Body of the protocol."),
            relationships=relationship("rId1", "media/a.png"),
        )
        params = {"anchor_text": "Evaluation Protocol", "picture_name": "Pilot Architecture Diagram"}
        self.assertFalse(self.check(doc, "word_drawing_order", relative_position="after", **params))
        self.assertTrue(self.check(doc, "word_drawing_order", relative_position="before_or_at", **params))


WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
ADEC = "http://schemas.microsoft.com/office/drawing/2017/decorative"
SHAPE_THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:fmtScheme name="Office">'
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:noFill/><a:noFill/></a:fillStyleLst>'
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>'
    '<a:ln w="19050"><a:noFill/></a:ln></a:lnStyleLst>'
    "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000"><a:srgbClr val="000000">'
    '<a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>'
    "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>"
    "</a:fmtScheme></a:themeElements></a:theme>"
)
THEME_RELATIONSHIP = (
    '<Relationship Id="rIdTheme" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
)


def styled_shape(name: str, properties: str, *, fill_ref: int = 1, line_ref: int = 2, effect_ref: int = 0,
                 anchor: str = "", geometry: str = "rect") -> str:
    """A Word 2010 shape with the wps:style Word gives a newly drawn shape."""
    style = (
        f'<wps:style><a:lnRef idx="{line_ref}"><a:schemeClr val="accent1"/></a:lnRef>'
        f'<a:fillRef idx="{fill_ref}"><a:schemeClr val="accent1"/></a:fillRef>'
        f'<a:effectRef idx="{effect_ref}"><a:schemeClr val="accent1"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>'
    )
    container = anchor or "<wp:inline>"
    close = "</wp:anchor>" if anchor else "</wp:inline>"
    return (
        f'<w:r><w:drawing>{container}<wp:extent cx="720000" cy="360000"/><wp:docPr id="3" name="{name}"/>'
        f'<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="{geometry}"/>{properties}'
        f"</wps:spPr>{style}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>{close}</w:drawing></w:r>"
    )


def vml_shape(name: str, attributes: str = "", children: str = "", tag: str = "shape", style: str = "") -> str:
    return f'<w:r><w:pict><v:{tag} id="{name}" style="{style}" {attributes}>{children}</v:{tag}></w:pict></w:r>'


class ShapeRuleCase(DrawingPictureRuleCase):
    def shapes(self, *runs: str) -> OpenXmlPackage:
        return self.document(
            "".join(paragraph(f"P{index}", runs=item) for index, item in enumerate(runs)),
            relationships=THEME_RELATIONSHIP + relationship("rIdImage1", "media/hero.png"),
            parts={"word/theme/theme1.xml": SHAPE_THEME, "word/media/hero.png": b"hero"},
        )

    def target(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in drawing_picture.RULE_SPECS if spec.name == name)
        return spec.target(doc, RuleDefinition(name, params, id="t", error_message="t"))


class FillLinePresenceTests(ShapeRuleCase):
    """word_drawing_fill_line_presence: no fill (无填充) and no outline (无轮廓)."""

    def presence(self, doc: OpenXmlPackage, layer: str, present: bool = True, **params: object) -> bool:
        return self.check(doc, "word_drawing_fill_line_presence", layer=layer, expected_present=present, **params)

    def test_the_theme_style_paints_until_no_fill_or_no_line_is_stated(self) -> None:
        styled = self.shapes(styled_shape("Box", ""))
        self.assertTrue(self.presence(styled, "fill"))
        self.assertTrue(self.presence(styled, "outline"))
        self.assertFalse(self.presence(styled, "fill", False))
        cleared = self.shapes(styled_shape("Box", "<a:noFill/><a:ln><a:noFill/></a:ln>"))
        self.assertTrue(self.presence(cleared, "fill", False))
        self.assertTrue(self.presence(cleared, "outline", False))
        self.assertFalse(self.presence(cleared, "fill"))

    def test_equivalent_encodings_of_nothing_painted(self) -> None:
        transparent = styled_shape(
            "Clear", '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'
        )
        no_references = styled_shape("Bare", "", fill_ref=0, line_ref=0)
        theme_no_fill = styled_shape("Theme", "", fill_ref=2, line_ref=3)
        for run in (transparent, no_references, theme_no_fill):
            with self.subTest(run=run[60:120]):
                self.assertTrue(self.presence(self.shapes(run), "fill", False))
        self.assertTrue(self.presence(self.shapes(no_references), "outline", False))
        self.assertTrue(self.presence(self.shapes(theme_no_fill), "outline", False))
        self.assertTrue(self.presence(self.shapes(transparent), "outline"))

    def test_vml_switches_and_shapetypes(self) -> None:
        shapetype = (
            '<w:r><w:pict><v:shapetype id="_x0000_t75" filled="f" stroked="f"/>'
            '<v:shape id="Photo" type="#_x0000_t75" style="width:2cm;height:2cm">'
            '<v:imagedata r:id="rIdImage1"/></v:shape>'
            "</w:pict></w:r>"
        )
        doc = self.shapes(
            vml_shape("Filled", 'fillcolor="red"'),
            vml_shape("Unfilled", 'filled="f" stroked="false"'),
            vml_shape("FillOff", "", '<v:fill on="f"/><v:stroke opacity="0"/>'),
            shapetype,
        )
        self.assertTrue(self.presence(doc, "fill", picture_name="Filled"))
        self.assertTrue(self.presence(doc, "outline", picture_name="Filled"))
        for name in ("Unfilled", "FillOff", "Photo"):
            with self.subTest(name=name):
                self.assertTrue(self.presence(doc, "fill", False, picture_name=name))
                self.assertTrue(self.presence(doc, "outline", False, picture_name=name))

    def test_pictures_state_their_own_outline_and_charts_answer_neither(self) -> None:
        framed = picture("rIdImage1", "Framed", anchor=False, width=360000, height=360000)
        doc = self.shapes(framed)
        self.assertTrue(self.presence(doc, "outline", picture_name="Framed"))
        self.assertTrue(self.presence(doc, "fill", False, picture_name="Framed"))
        chart = (
            '<w:r><w:drawing><wp:inline><wp:docPr id="5" name="Chart 1"/><a:graphic><a:graphicData>'
            '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        charted = self.shapes(chart)
        self.assertFalse(self.presence(charted, "fill", False, picture_name="Chart 1"))
        self.assertFalse(self.presence(charted, "fill", True, picture_name="Chart 1"))
        self.assertFalse(self.target(charted, "word_drawing_fill_line_presence", layer="fill", picture_name="Chart 1"))
        self.assertTrue(self.target(doc, "word_drawing_fill_line_presence", layer="fill", picture_name="Framed"))

    def test_a_negation_is_not_met_by_an_unrelated_drawing(self) -> None:
        seed = self.shapes(styled_shape("Box", ""))
        self.assertFalse(self.presence(seed, "outline", False))
        added = self.shapes(styled_shape("Box", ""), styled_shape("Other", "", line_ref=0))
        self.assertFalse(self.presence(added, "outline", False))
        self.assertFalse(self.presence(added, "outline", False, picture_name="Box"))
        removed = self.shapes(styled_shape("Box", "<a:ln><a:noFill/></a:ln>"), styled_shape("Other", "", line_ref=0))
        self.assertTrue(self.presence(removed, "outline", False))
        self.assertTrue(self.presence(removed, "outline", False, picture_name="Box"))
        self.assertTrue(self.presence(added, "outline", picture_name="Box"))

    def test_a_negation_names_its_drawing_rather_than_counting_to_it(self) -> None:
        pair = self.shapes(styled_shape("A", ""), styled_shape("B", "", line_ref=0))
        self.assertFalse(self.presence(pair, "outline", False, drawing_index=2))
        self.assertTrue(self.presence(pair, "outline", False, picture_name="B"))
        shifted = self.shapes(styled_shape("B", "", line_ref=0))
        self.assertFalse(self.presence(shifted, "outline", False, drawing_index=1))
        self.assertTrue(self.presence(shifted, "outline", False, picture_name="B", drawing_index=1))
        self.assertTrue(self.presence(pair, "outline", drawing_index=1))
        self.assertFalse(self.presence(self.shapes(), "outline", False))

    def test_a_line_never_shows_a_fill(self) -> None:
        filled_line = self.shapes(
            styled_shape("Line 1", '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', geometry="line")
        )
        self.assertFalse(self.presence(filled_line, "fill"))
        self.assertFalse(self.target(filled_line, "word_drawing_fill_line_presence", layer="fill"))
        self.assertTrue(self.target(filled_line, "word_drawing_fill_line_presence", layer="outline"))
        connector = styled_shape("Line 1", "", geometry="straightConnector1")
        for run in (connector, connector.replace("<wps:spPr>", "<wps:spPr><a:noFill/>")):
            with self.subTest(run=run[180:260]):
                self.assertFalse(self.presence(self.shapes(run), "fill", False))
        vml_line = self.shapes(vml_shape("Line", 'from="0,0" to="10pt,0" fillcolor="red"', tag="line"))
        self.assertFalse(self.presence(vml_line, "fill"))
        self.assertFalse(self.presence(vml_line, "fill", False))
        rect_and_line = self.shapes(
            group_drawing(
                '<wps:wsp><wps:cNvPr id="11" name="Frame"/><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"/>'
                '<a:noFill/></wps:spPr><wps:bodyPr/></wps:wsp>'
                '<wps:wsp><wps:cNvPr id="12" name="Rule"/><wps:cNvCnPr/><wps:spPr><a:prstGeom prst="line"/>'
                '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>'
            )
        )
        self.assertTrue(self.presence(rect_and_line, "fill", False))
        self.assertFalse(self.presence(rect_and_line, "fill"))


class ArrowTests(ShapeRuleCase):
    """word_drawing_arrow: the arrowhead at either end of a line."""

    def arrow(self, doc: OpenXmlPackage, end: str, kind: str = "any", present: bool = True) -> bool:
        return self.check(doc, "word_drawing_arrow", line_end=end, arrow_type=kind, expected_present=present)

    def test_head_and_tail_ends_are_the_start_and_end(self) -> None:
        line = '<a:ln w="12700"><a:headEnd type="oval"/><a:tailEnd type="stealth"/></a:ln>'
        doc = self.shapes(styled_shape("Line 1", line, geometry="line"))
        self.assertTrue(self.arrow(doc, "start", "oval"))
        self.assertTrue(self.arrow(doc, "end", "stealth"))
        self.assertTrue(self.arrow(doc, "end"))
        self.assertFalse(self.arrow(doc, "end", "triangle"))
        self.assertTrue(self.arrow(doc, "end", "triangle", False))
        plain = self.shapes(styled_shape("Line 1", '<a:ln><a:headEnd type="none"/></a:ln>', geometry="line"))
        self.assertTrue(self.arrow(plain, "start", present=False))

    def test_the_theme_line_and_a_hidden_outline(self) -> None:
        themed = self.shapes(styled_shape("Arrow", "", line_ref=2, geometry="straightConnector1"))
        self.assertTrue(self.arrow(themed, "end", "triangle"))
        self.assertTrue(self.arrow(themed, "start", present=False))
        hidden = self.shapes(
            styled_shape("Arrow", '<a:ln><a:noFill/><a:tailEnd type="triangle"/></a:ln>', geometry="line")
        )
        self.assertTrue(self.arrow(hidden, "end", present=False))

    def test_vml_arrows_map_to_drawingml_ones(self) -> None:
        doc = self.shapes(
            vml_shape("Line", 'from="0,0" to="100pt,0"', '<v:stroke startarrow="block" endarrow="open"/>', tag="line")
        )
        self.assertTrue(self.arrow(doc, "start", "triangle"))
        self.assertTrue(self.arrow(doc, "end", "arrow"))
        off = self.shapes(vml_shape("Line", 'stroked="f"', '<v:stroke endarrow="block"/>', tag="line"))
        self.assertTrue(self.arrow(off, "end", present=False))

    def test_only_open_paths_show_arrowheads(self) -> None:
        tail = '<a:ln><a:tailEnd type="triangle"/></a:ln>'
        rect = self.shapes(styled_shape("Rect 1", tail))
        self.assertFalse(self.arrow(rect, "end"))
        self.assertFalse(self.arrow(rect, "end", present=False))
        self.assertFalse(self.target(rect, "word_drawing_arrow", line_end="end"))
        vml_rect = self.shapes(vml_shape("Rect 1", "", '<v:stroke endarrow="block"/>', tag="rect"))
        self.assertFalse(self.arrow(vml_rect, "end"))
        self.assertFalse(self.target(vml_rect, "word_drawing_arrow", line_end="end"))
        for geometry in ("line", "bentConnector3", "curvedConnector3", "arc", "leftBrace"):
            with self.subTest(geometry=geometry):
                doc = self.shapes(styled_shape("Path", tail, geometry=geometry))
                self.assertTrue(self.arrow(doc, "end", "triangle"))
                self.assertTrue(self.target(doc, "word_drawing_arrow", line_end="end"))
        connector = styled_shape("Link", tail).replace("<wps:cNvSpPr/>", "<wps:cNvCnPr/>")
        self.assertTrue(self.arrow(self.shapes(connector), "end", "triangle"))
        open_path = (
            '<a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
            '<a:lnTo><a:pt x="10" y="10"/></a:lnTo>{close}</a:path></a:pathLst></a:custGeom>'
        )
        freeform = styled_shape("Path", open_path.format(close="") + tail).replace('<a:prstGeom prst="rect"/>', "")
        closed = styled_shape("Path", open_path.format(close="<a:close/>") + tail).replace('<a:prstGeom prst="rect"/>', "")
        self.assertTrue(self.arrow(self.shapes(freeform), "end", "triangle"))
        self.assertFalse(self.arrow(self.shapes(closed), "end"))

    def test_vml_open_paths(self) -> None:
        stroke = '<v:stroke endarrow="block"/>'
        connector_type = (
            '<w:r><w:pict><v:shapetype id="_x0000_t32" coordsize="21600,21600" o:spt="32" o:oned="t" '
            'path="m,l21600,21600e" filled="f"/><v:shape id="Link" type="#_x0000_t32" style="">'
            f"{stroke}</v:shape></w:pict></w:r>"
        )
        self.assertTrue(self.arrow(self.shapes(connector_type), "end", "triangle"))
        self.assertTrue(self.arrow(self.shapes(vml_shape("Path", 'path="m0,0l100,100e"', stroke)), "end", "triangle"))
        self.assertFalse(self.arrow(self.shapes(vml_shape("Path", 'path="m0,0l100,100l0,100xe"', stroke)), "end"))
        self.assertTrue(self.arrow(self.shapes(vml_shape("Poly", 'points="0,0,10,10"', stroke, tag="polyline")), "end"))
        self.assertFalse(self.arrow(self.shapes(vml_shape("Plain", "", stroke)), "end"))

    def test_a_negation_is_not_met_by_an_inserted_line(self) -> None:
        arrowed = styled_shape("L", '<a:ln><a:tailEnd type="triangle"/></a:ln>', geometry="straightConnector1")
        plain = styled_shape("M", "", line_ref=1, geometry="line")
        self.assertFalse(self.arrow(self.shapes(arrowed), "end", present=False))
        self.assertFalse(self.arrow(self.shapes(arrowed, plain), "end", present=False))
        self.assertFalse(self.arrow(self.shapes(arrowed, styled_shape("R", "")), "end", present=False))
        cleared = arrowed.replace('<a:tailEnd type="triangle"/>', '<a:tailEnd type="none"/>')
        self.assertTrue(self.arrow(self.shapes(cleared, plain), "end", present=False))
        self.assertFalse(
            self.check(
                self.shapes(plain, arrowed), "word_drawing_arrow", line_end="end", expected_present=False, drawing_index=1
            )
        )


def group_drawing(children: str, name: str = "Group 1") -> str:
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="10" name="{name}"/>'
        f'<a:graphic><a:graphicData><wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>{children}'
        "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def group_member(name: str) -> str:
    return f'<wps:wsp><wps:cNvPr id="11" name="{name}"/><wps:cNvSpPr/><wps:spPr/><wps:bodyPr/></wps:wsp>'


class GroupTests(ShapeRuleCase):
    """word_drawing_group: named drawings in one group."""

    def grouped(self, doc: OpenXmlPackage, names: list[str], present: bool = True) -> bool:
        return self.check(doc, "word_drawing_group", drawing_names=names, expected_present=present)

    def test_a_word_group_holds_its_members(self) -> None:
        doc = self.shapes(
            group_drawing(group_member("Rectangle 1") + group_member("Oval 2")),
            styled_shape("Rectangle 10", ""),
        )
        self.assertTrue(self.grouped(doc, ["Rectangle 1", "oval 2"]))
        self.assertFalse(self.grouped(doc, ["Rectangle 1", "Oval 2"], False))
        self.assertFalse(self.grouped(doc, ["Rectangle 1", "Rectangle 10"]))
        self.assertTrue(self.grouped(doc, ["Rectangle 1", "Rectangle 10"], False))

    def test_ungrouped_shapes_and_vml_groups(self) -> None:
        loose = self.shapes(styled_shape("Rectangle 1", ""), styled_shape("Oval 2", ""))
        self.assertTrue(self.grouped(loose, ["Rectangle 1", "Oval 2"], False))
        vml = self.shapes(
            '<w:r><w:pict><v:group id="Group 3" style="position:absolute"><v:rect id="Rectangle 1"/>'
            '<v:oval id="Oval 2"/></v:group></w:pict></w:r>'
        )
        self.assertTrue(self.grouped(vml, ["Rectangle 1", "Oval 2"]))

    def test_a_missing_name_or_a_short_list_fails_both_ways(self) -> None:
        doc = self.shapes(group_drawing(group_member("Rectangle 1") + group_member("Oval 2")))
        for names in (["Rectangle 1", "Star 5"], ["Rectangle 1"], ["Rectangle 1", "rectangle 1"]):
            with self.subTest(names=names):
                self.assertFalse(self.grouped(doc, names))
                self.assertFalse(self.grouped(doc, names, False))
        self.assertTrue(self.target(doc, "word_drawing_group", drawing_names=["Rectangle 1", "Oval 2"]))
        self.assertFalse(self.target(doc, "word_drawing_group", drawing_names=["Rectangle 1", "Star 5"]))

    def test_copies_disagreeing_with_the_originals_answer_neither_way(self) -> None:
        names = ["Rectangle 1", "Oval 2"]
        # Grouped copies behind the ungrouped originals.
        behind = self.shapes(
            styled_shape("Rectangle 1", ""), styled_shape("Oval 2", ""),
            group_drawing(group_member("Rectangle 1") + group_member("Oval 2")),
        )
        # Ungrouped copies beside the group.
        beside = self.shapes(
            group_drawing(group_member("Rectangle 1") + group_member("Oval 2")),
            styled_shape("Rectangle 1", ""), styled_shape("Oval 2", ""),
        )
        for doc in (behind, beside):
            self.assertFalse(self.grouped(doc, names))
            self.assertFalse(self.grouped(doc, names, False))


def floating(name: str, height: int, behind: str = "0") -> str:
    """A shape floating over or under the text at one relativeHeight."""
    anchor = (
        f'<wp:anchor behindDoc="{behind}" relativeHeight="{height}" simplePos="0" locked="0" layoutInCell="1" '
        'allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    )
    return styled_shape(name, "", anchor=anchor).replace("<wp:docPr", "<wp:wrapNone/><wp:docPr")


class StackingTests(ShapeRuleCase):
    """word_drawing_stacking: which floating drawing is in front."""

    def front(self, doc: OpenXmlPackage, front: str, back: str, present: bool = True) -> bool:
        return self.check(doc, "word_drawing_stacking", front_name=front, back_name=back, expected_present=present)

    def test_relative_height_orders_one_layer_and_behind_text_is_below(self) -> None:
        doc = self.shapes(floating("Sun", 251660288), floating("Cloud", 251659264), floating("Sky", 251661312, "1"))
        self.assertTrue(self.front(doc, "Sun", "Cloud"))
        self.assertFalse(self.front(doc, "Sun", "Cloud", False))
        self.assertTrue(self.front(doc, "Cloud", "Sun", False))
        self.assertTrue(self.front(doc, "Cloud", "Sky"))
        self.assertTrue(self.front(doc, "Sky", "Sun", False))

    def test_vml_z_index_and_undecidable_pairs(self) -> None:
        doc = self.shapes(
            vml_shape("Front", style="position:absolute;z-index:3"),
            vml_shape("Back", style="position:absolute;z-index:-2"),
            floating("Tie A", 251659264), floating("Tie B", 251659264),
            styled_shape("Inline", ""),
        )
        self.assertTrue(self.front(doc, "Front", "Back"))
        for front, back in (("Tie A", "Tie B"), ("Inline", "Tie A"), ("Front", "Tie A"), ("Front", "Missing")):
            with self.subTest(front=front, back=back):
                self.assertFalse(self.front(doc, front, back))
                self.assertFalse(self.front(doc, front, back, False))
        self.assertTrue(self.front(doc, "Tie A", "Back"))
        self.assertTrue(self.target(doc, "word_drawing_stacking", front_name="Front", back_name="Back"))
        self.assertFalse(self.target(doc, "word_drawing_stacking", front_name="Inline", back_name="Back"))


class PictureAltTextTests(ShapeRuleCase):
    """word_picture_alt_text: a picture's alternative text."""

    def alt(self, doc: OpenXmlPackage, text: str, comparison: str = "equals", **params: object) -> bool:
        return self.check(doc, "word_picture_alt_text", expected_text=text, text_comparison=comparison, **params)

    def test_the_description_and_its_title_fallback(self) -> None:
        described = picture("rIdImage1", "Hero", anchor=False, width=1, height=1)
        titled = described.replace('descr="Hero description"', 'descr="" title="校园全景"')
        doc = self.shapes(described, titled.replace('name="Hero"', 'name="Campus"'))
        self.assertTrue(self.alt(doc, "Hero description", picture_name="Hero"))
        self.assertTrue(self.alt(doc, "description", "contains", picture_name="Hero"))
        self.assertFalse(self.alt(doc, "description", picture_name="Hero"))
        self.assertTrue(self.alt(doc, "校园全景", picture_name="Campus"))
        self.assertFalse(self.alt(doc, "Hero description", picture_name="Campus"))

    def test_decorative_pictures_vml_alt_and_shapes(self) -> None:
        decorative = picture("rIdImage1", "Border", anchor=False, width=1, height=1).replace(
            'descr="Border description"/>',
            f'descr="Border description"><a:extLst><a:ext uri="{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}">'
            f'<adec:decorative xmlns:adec="{ADEC}" val="1"/></a:ext></a:extLst></wp:docPr>',
        )
        vml = (
            '<w:r><w:pict><v:shape id="Logo" alt="公司标志" style="width:2cm;height:2cm">'
            '<v:imagedata r:id="rIdImage1"/></v:shape></w:pict></w:r>'
        )
        doc = self.shapes(decorative, vml, styled_shape("Box", "").replace('name="Box"', 'name="Box" descr="说明"'))
        self.assertFalse(self.alt(doc, "Border description", picture_name="Border"))
        self.assertTrue(self.alt(doc, "公司标志", picture_name="Logo"))
        self.assertFalse(self.alt(doc, "说明", picture_name="Box"))
        self.assertFalse(self.target(doc, "word_picture_alt_text", expected_text="说明", picture_name="Box"))
        self.assertTrue(self.target(doc, "word_picture_alt_text", expected_text="x", picture_name="Logo"))

    def test_a_grouped_picture_keeps_its_alt_text_on_its_own_properties(self) -> None:
        def member(descr: str = "") -> str:
            stated = f' descr="{descr}"' if descr else ""
            return (
                f'<pic:pic><pic:nvPicPr><pic:cNvPr id="12" name="Photo"{stated}/><pic:cNvPicPr/></pic:nvPicPr>'
                '<pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill>'
                '<pic:spPr><a:prstGeom prst="rect"/></pic:spPr></pic:pic>'
            )

        seed = self.shapes(group_drawing(member() + group_member("Caption box")))
        self.assertFalse(self.alt(seed, "校园全景", picture_name="Photo"))
        self.assertTrue(self.target(seed, "word_picture_alt_text", expected_text="x", picture_name="Photo"))
        edited = self.shapes(group_drawing(member("校园全景") + group_member("Caption box")))
        self.assertTrue(self.alt(edited, "校园全景", picture_name="Photo"))
        on_group = group_drawing(member() + group_member("Caption box")).replace(
            'name="Group 1"', 'name="Group 1" descr="校园全景"'
        )
        self.assertFalse(self.alt(self.shapes(on_group), "校园全景", picture_name="Photo"))
        self.assertFalse(self.alt(self.shapes(on_group), "校园全景"))
        self.assertFalse(self.target(self.shapes(on_group), "word_picture_alt_text", expected_text="x", picture_name="Caption"))

    def test_the_name_selector_does_not_read_the_asserted_alt_text(self) -> None:
        # picture_name is matched against the name, not the alternative text,
        # so writing the asserted alt text on the wrong picture -- whose descr
        # then contains the name -- does not make it answer to the name.
        logo = picture("rIdImage1", "Logo", anchor=False, width=1, height=1).replace(
            ' descr="Logo description"', ' descr=""'
        )
        banner = picture("rIdImage1", "Banner", anchor=False, width=1, height=1).replace(
            ' descr="Banner description"', ' descr="Logo badge"'
        )
        hacked = self.shapes(logo, banner)
        self.assertFalse(self.alt(hacked, "Logo badge", picture_name="Logo"))
        correct = self.shapes(
            picture("rIdImage1", "Logo", anchor=False, width=1, height=1).replace(
                ' descr="Logo description"', ' descr="Logo badge"'
            ),
            banner.replace(' descr="Logo badge"', ' descr=""'),
        )
        self.assertTrue(self.alt(correct, "Logo badge", picture_name="Logo"))


        inner = picture("rIdImage1", "Photo", anchor=False, width=1, height=1).replace(' descr="Photo description"', "")
        text_box = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="20" name="Text Box 1" descr="校园全景"/>'
            '<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>'
            f"<wps:txbx><w:txbxContent><w:p>{inner}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        doc = self.shapes(text_box)
        self.assertFalse(self.alt(doc, "校园全景"))
        self.assertFalse(self.alt(doc, "校园全景", picture_name="Photo"))
        described = self.shapes(
            text_box.replace('<wp:docPr id="1" name="Photo"', '<wp:docPr id="1" name="Photo" descr="校园全景"')
        )
        self.assertTrue(self.alt(described, "校园全景", picture_name="Photo"))
        blip_fill = styled_shape(
            "Box", '<a:blipFill><a:blip r:embed="rIdImage1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
        ).replace('name="Box"', 'name="Box" descr="说明"')
        filled = self.shapes(blip_fill)
        self.assertFalse(self.alt(filled, "说明", picture_name="Box"))
        self.assertFalse(self.target(filled, "word_picture_alt_text", expected_text="说明", picture_name="Box"))
        self.assertNotIn("picture", word_dom.word_drawing_kinds(filled.word_document().find(f".//{{{W}}}drawing")))


DRAWING_THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
DRAWING_THEME_REL = (
    '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
    'Target="theme/theme1.xml"/>'
)


def painted_shape(properties: str, style: str = "") -> str:
    """A DrawingML rectangle whose ``spPr`` carries ``properties`` after its geometry."""
    return (
        '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="720000"/><wp:docPr id="7" name="S"/>'
        f'<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"/>{properties}</wps:spPr>'
        f"{style}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


class ShownDrawingTests(DrawingPictureRuleCase):
    """Drawings are read as Word shows them: tracked deletions, theme colours, unstated rotation."""

    def test_a_tracked_deleted_picture_is_not_counted(self) -> None:
        pic = picture("rIdImage1", "Pic A", anchor=False, width=720000, height=360000)
        deleted = f'<w:del w:id="1" w:author="a">{pic}</w:del>'
        doc = self.document(
            paragraph("p", runs=deleted),
            relationships=relationship("rIdImage1", "media/a.png"),
            parts={"word/media/a.png": b"a"},
        )
        self.assertTrue(self.check(doc, "word_drawing_count", expected_count=0, drawing_type="picture"))
        self.assertFalse(self.check(doc, "word_drawing_count", expected_count=1, drawing_type="picture"))


    def test_fill_and_line_colours_are_the_painted_ones(self) -> None:
        themed = painted_shape(
            '<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'
            '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>'
        )
        doc = self.document(
            paragraph("p", runs=themed), relationships=DRAWING_THEME_REL, parts={"word/theme/theme1.xml": DRAWING_THEME}
        )
        self.assertTrue(self.check(doc, "word_drawing_fill_line", fill_color="ED7D31"))
        self.assertTrue(self.check(doc, "word_drawing_fill_line", line_color="4472C4", line_width_points=1))
        self.assertFalse(self.check(doc, "word_drawing_fill_line", fill_color="4472C4"))
        darkened = self.document(
            paragraph("p", runs=painted_shape('<a:solidFill><a:srgbClr val="FF0000"><a:lumMod val="50000"/></a:srgbClr></a:solidFill>'))
        )
        self.assertFalse(self.check(darkened, "word_drawing_fill_line", fill_color="FF0000"))
        self.assertTrue(self.check(darkened, "word_drawing_fill_line", fill_color="800000"))
        styled = self.document(
            paragraph("p", runs=painted_shape(
                "",
                '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>'
                '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
                '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
                '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>',
            )),
            relationships=DRAWING_THEME_REL,
            parts={"word/theme/theme1.xml": DRAWING_THEME},
        )
        self.assertTrue(self.check(styled, "word_drawing_fill_line", fill_color="4472C4", line_color="4472C4"))


LIBREOFFICE_APP = (
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    "<Application>LibreOffice/26.2.6.3$Linux_X86_64 LibreOffice_project/0</Application>"
    "<AppVersion>15.0000</AppVersion></Properties>"
)
"""Extended properties as every LibreOffice save writes them."""


class LibreOfficeAltTextTests(ShapeRuleCase):
    """LibreOffice saves a picture's title and description together in descr."""

    def described(self, descr: str, app: str = "") -> OpenXmlPackage:
        run = picture("rIdImage1", "Chart", anchor=False, width=1, height=1).replace(
            'descr="Chart description"', f'descr="{descr}"'
        )
        parts: dict[str, str | bytes] = {"word/media/hero.png": b"hero"}
        if app:
            parts["docProps/app.xml"] = app
        return self.document(
            paragraph("p", runs=run), relationships=relationship("rIdImage1", "media/hero.png"), parts=parts
        )

    def alt(self, doc: OpenXmlPackage, text: str) -> bool:
        return self.check(doc, "word_picture_alt_text", expected_text=text, picture_name="Chart")

    def test_the_description_after_libreoffice_s_title_line(self) -> None:
        saved = self.described("Regional chart&#10;Sales by region", LIBREOFFICE_APP)
        self.assertTrue(self.alt(saved, "Sales by region"))
        self.assertTrue(self.alt(saved, "Regional chart Sales by region"))
        self.assertFalse(self.alt(saved, "Regional chart"))
        self.assertTrue(self.alt(self.described("Sales by region", LIBREOFFICE_APP), "Sales by region"))

    def test_a_description_of_several_lines_from_word_is_read_whole(self) -> None:
        word = self.described("Regional chart&#10;Sales by region")
        self.assertFalse(self.alt(word, "Sales by region"))
        self.assertTrue(self.alt(word, "Regional chart Sales by region"))


class UnpaintedLayerColorTests(ShapeRuleCase):
    """word_drawing_fill_line reads only the layers a shape paints."""

    def test_vml_switched_off_layers_show_no_colour(self) -> None:
        attributes = 'fillcolor="#FF0000" strokecolor="#0000FF" strokeweight="2pt"'
        painted = self.shapes(vml_shape("Note", attributes, tag="rect"))
        self.assertTrue(self.check(painted, "word_drawing_fill_line", picture_name="Note", fill_color="FF0000"))
        self.assertTrue(
            self.check(painted, "word_drawing_fill_line", picture_name="Note", line_color="0000FF", line_width_points=2)
        )
        cleared = self.shapes(vml_shape("Note", attributes + ' filled="f" stroked="f"', tag="rect"))
        self.assertFalse(self.check(cleared, "word_drawing_fill_line", picture_name="Note", fill_color="FF0000"))
        self.assertFalse(self.check(cleared, "word_drawing_fill_line", picture_name="Note", line_color="0000FF"))
        self.assertFalse(self.check(cleared, "word_drawing_fill_line", picture_name="Note", line_width_points=2))

    def test_a_vml_stroke_child_states_the_outline(self) -> None:
        doc = self.shapes(vml_shape("Note", "", '<v:stroke color="#00FF00" weight="3pt"/>', tag="rect"))
        self.assertTrue(
            self.check(doc, "word_drawing_fill_line", picture_name="Note", line_color="00FF00", line_width_points=3)
        )

    def test_a_drawingml_outline_with_no_fill_has_no_width(self) -> None:
        hidden = self.shapes(styled_shape("Box", '<a:ln w="25400"><a:noFill/></a:ln>'))
        self.assertFalse(self.check(hidden, "word_drawing_fill_line", picture_name="Box", line_width_points=2))
        shown = self.shapes(styled_shape("Box", '<a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'))
        self.assertTrue(self.check(shown, "word_drawing_fill_line", picture_name="Box", line_width_points=2))
        unfilled = self.shapes(styled_shape("Box", '<a:noFill/>'))
        self.assertFalse(self.check(unfilled, "word_drawing_fill_line", picture_name="Box", fill_color="4472C4"))


class PictureNameRelationshipTests(ShapeRuleCase):
    """picture_name matches a picture's names and its image's target, not the relationship type."""

    def test_the_relationship_type_names_no_picture(self) -> None:
        doc = self.shapes(
            picture("rIdImage1", "Logo", anchor=False, width=1, height=1),
            picture("rIdImage1", "Photo", anchor=False, width=1, height=1),
        )
        for name in ("relationships/image", "openxmlformats"):
            with self.subTest(name=name):
                self.assertFalse(self.check(doc, "word_drawing_count", picture_name=name, expected_count=2))
                self.assertFalse(self.target(doc, "word_picture_alt_text", expected_text="x", picture_name=name))
        self.assertTrue(self.check(doc, "word_drawing_count", picture_name="hero.png", expected_count=2))
        self.assertTrue(self.target(doc, "word_picture_alt_text", expected_text="x", picture_name="hero.png"))
        self.assertTrue(self.check(doc, "word_picture_alt_text", expected_text="Photo description", picture_name="Photo"))


def text_box(content: str) -> str:
    """An inline Word 2010 text box whose content is ``content``'s paragraphs."""
    return (
        '<w:r><w:drawing><wp:inline><wp:extent cx="2743200" cy="1828800"/><wp:docPr id="2" name="Text Box 2"/>'
        '<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>'
        f"<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
        "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


class TextBoxPictureTests(DrawingPictureRuleCase):
    """A picture inside a text box belongs to the text box's paragraph."""

    def boxed(self, properties: str = "") -> OpenXmlPackage:
        inner = paragraph(
            "inside", properties=properties, runs=picture("rIdImage1", "Boxed", anchor=False, width=1, height=1)
        )
        return self.document(
            paragraph("Outer", runs=text_box(inner)),
            relationships=relationship("rIdImage1", "media/boxed.png"),
            parts={"word/media/boxed.png": b"boxed"},
        )

    def test_a_picture_in_a_text_box_is_counted_once_on_its_page(self) -> None:
        doc = self.boxed()
        for scope in ({}, {"page_index": 1}, {"section_index": 1}):
            with self.subTest(scope=scope):
                self.assertTrue(self.check(doc, "word_drawing_count", expected_count=2, **scope))
                self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="picture", expected_count=1, **scope))
        self.assertTrue(self.check(doc, "word_drawing_count", page_index=1, picture_name="Boxed", expected_count=1))
        self.assertFalse(self.check(doc, "word_drawing_count", page_index=1, drawing_index=3, expected_count=1))

    def test_alignment_and_keep_next_read_the_text_box_paragraph(self) -> None:
        doc = self.boxed('<w:keepNext/><w:jc w:val="center"/>')
        self.assertTrue(self.check(doc, "word_drawing_alignment", picture_name="Boxed", alignment="center"))
        self.assertFalse(self.check(doc, "word_drawing_alignment", picture_name="Boxed", alignment="left"))
        self.assertTrue(self.check(doc, "word_drawing_keep_next", picture_name="Boxed", keep_next=True))
        self.assertFalse(self.check(doc, "word_drawing_keep_next", picture_name="Boxed", keep_next=False))

    def boxed_between(self, box: str, after: str) -> OpenXmlPackage:
        """Intro, a paragraph holding a text box of ``box`` paragraphs, then ``after``."""
        return self.document(
            paragraph("Intro") + paragraph("Outer", runs=text_box(box)) + paragraph(after),
            relationships=relationship("rIdImage1", "media/boxed.png"),
            parts={"word/media/boxed.png": b"boxed"},
        )

    def test_a_caption_is_read_beside_the_picture_or_beside_its_text_box(self) -> None:
        held = paragraph(runs=picture("rIdImage1", "Boxed", anchor=False, width=1, height=1))
        below = self.boxed_between(held + paragraph("Note in box"), "Figure 1 below the box")
        inside = self.boxed_between(held + paragraph("Figure 2 inside"), "After")
        for doc, caption in ((below, "Figure 1"), (below, "Note in box"), (inside, "Figure 2")):
            with self.subTest(caption=caption):
                self.assertTrue(self.check(doc, "word_drawing_count", drawing_type="picture", caption_text=caption, expected_count=1))
        self.assertFalse(self.check(inside, "word_drawing_count", drawing_type="picture", caption_text="Outer", expected_count=1))

    def test_a_picture_in_a_text_box_is_ordered_by_its_own_paragraph(self) -> None:
        held = paragraph(runs=picture("rIdImage1", "Boxed", anchor=False, width=1, height=1))
        doc = self.boxed_between(paragraph("Anchor heading") + held, "After")
        self.assertTrue(self.check(doc, "word_drawing_order", picture_name="Boxed", anchor_text="Anchor heading"))
        self.assertFalse(
            self.check(doc, "word_drawing_order", picture_name="Boxed", anchor_text="Anchor heading", relative_position="before_or_at")
        )
        self.assertTrue(
            self.check(doc, "word_drawing_order", picture_name="Boxed", anchor_text="After", relative_position="before_or_at")
        )
        self.assertTrue(self.check(doc, "word_drawing_order", picture_name="Boxed", anchor_text="Intro"))


class OwnTextSelectorTests(DrawingPictureRuleCase):
    """``text`` names a shape or text box by the text it shows, as well as by the paragraph holding it."""

    def callouts(self) -> OpenXmlPackage:
        return self.document(
            paragraph("Lesson flow")
            + paragraph(
                "Cycle",
                runs=shape("Callout 1", text="TEACHER MOVE") + shape("Callout 2", geometry="ellipse", text="LEARNER STEP"),
            )
        )

    def test_a_shape_is_selected_by_its_own_text(self) -> None:
        doc = self.callouts()
        self.assertTrue(self.check(doc, "word_drawing_count", text="teacher move", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", text="TEACHER MOVE", geometry="roundRect", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", text="TEACHER MOVE", geometry="ellipse", expected_count=0))
        self.assertTrue(
            self.check(doc, "word_drawing_text", text="TEACHER MOVE", expected_text="TEACHER MOVE", comparison="equals")
        )
        self.assertTrue(self.check(doc, "word_drawing_size", text="LEARNER STEP", expected_width=5, expected_height=2))

    def test_the_paragraph_holding_drawings_still_selects_them(self) -> None:
        doc = self.callouts()
        self.assertTrue(self.check(doc, "word_drawing_count", text="Cycle", expected_count=2))
        self.assertTrue(self.check(doc, "word_drawing_count", text="Lesson flow", expected_count=0))
        # A paragraph that is not there holds nothing to count: "none there" fails.
        self.assertFalse(self.check(doc, "word_drawing_count", text="Not shown anywhere", expected_count=0))

    def test_a_nested_drawings_text_is_not_its_holders(self) -> None:
        inner = paragraph("Box heading", runs=shape("Inner", geometry="ellipse", text="Inner label"))
        doc = self.document(paragraph("Outer", runs=text_box(inner)))
        self.assertTrue(self.check(doc, "word_drawing_count", text="Inner label", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", text="Inner label", geometry="ellipse", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", text="Box heading", expected_count=2))


class PaintEncodingTests(ShapeRuleCase):
    """word_drawing_fill_line reads a colour however Word or LibreOffice writes it, and only a one-colour paint."""

    def test_vml_colours_as_word_writes_them(self) -> None:
        for fill, stroke in (
            ("#4472c4", "#ff0000"),
            ("#4472c4 [3204]", "#ff0000 [3205]"),
            ("#47c", "#f00"),
            ("teal", "red"),
        ):
            with self.subTest(fill=fill, stroke=stroke):
                doc = self.shapes(vml_shape("Note", f'fillcolor="{fill}" strokecolor="{stroke}"', tag="rect"))
                wanted = {"teal": "008080", "#47c": "4477CC"}.get(fill, "4472C4")
                self.assertTrue(self.check(doc, "word_drawing_fill_line", picture_name="Note", fill_color=wanted))
                self.assertTrue(self.check(doc, "word_drawing_fill_line", picture_name="Note", line_color="FF0000"))
                self.assertFalse(self.check(doc, "word_drawing_fill_line", picture_name="Note", fill_color="FF0000"))
        child = self.shapes(vml_shape("Note", 'fillcolor="#ffffff"', '<v:fill color="#00b050 [3209]"/>', tag="rect"))
        self.assertTrue(self.check(child, "word_drawing_fill_line", picture_name="Note", fill_color="00B050"))
        unread = self.shapes(vml_shape("Note", 'fillcolor="fill darken(118)"', tag="rect"))
        self.assertFalse(self.check(unread, "word_drawing_fill_line", picture_name="Note", fill_color="FFFFFF"))

    def test_a_paint_of_two_colours_is_neither(self) -> None:
        gradient = (
            '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="{}"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
        )
        pattern = (
            '<a:pattFill prst="pct5"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>'
            '<a:bgClr><a:srgbClr val="{}"/></a:bgClr></a:pattFill>'
        )
        for paint in (gradient, pattern):
            with self.subTest(paint=paint[:12]):
                mixed = self.document(paragraph("p", runs=painted_shape(paint.format("0000FF"))))
                for color in ("FF0000", "0000FF"):
                    self.assertFalse(self.check(mixed, "word_drawing_fill_line", fill_color=color))
                outlined = self.document(paragraph("p", runs=painted_shape(f'<a:ln w="12700">{paint.format("0000FF")}</a:ln>')))
                self.assertFalse(self.check(outlined, "word_drawing_fill_line", line_color="FF0000"))
                single = self.document(paragraph("p", runs=painted_shape(paint.format("FF0000"))))
                self.assertTrue(self.check(single, "word_drawing_fill_line", fill_color="FF0000"))


class VmlLengthTests(DrawingPictureRuleCase):
    """VML style lengths are read in every CSS unit Word and LibreOffice write, with their sign."""

    def rectangle(self, style: str) -> OpenXmlPackage:
        return self.document(paragraph("p", runs=vml_shape("R", 'fillcolor="red"', tag="rect", style=style)))

    def test_sizes_in_each_unit(self) -> None:
        for size, centimeters in (("50mm", 5.0), ("96px", 2.54), ("6pc", 2.54), ("1in", 2.54), ("72pt", 2.54), ("96", 2.54)):
            with self.subTest(size=size):
                doc = self.rectangle(f"width:{size};height:1cm")
                self.assertTrue(self.check(doc, "word_drawing_size", expected_width=centimeters, expected_height=1))
        self.assertFalse(self.check(self.rectangle("width:50%;height:1cm"), "word_drawing_size", expected_width=0.5))

    def test_a_negative_margin_is_an_offset_before_the_reference(self) -> None:
        doc = self.rectangle("position:absolute;margin-left:-28.35pt;margin-top:-5mm;width:100pt;height:20pt;z-index:1")
        self.assertTrue(self.check(doc, "word_drawing_position", axis="horizontal", offset=-1))
        self.assertTrue(self.check(doc, "word_drawing_position", axis="vertical", offset=-0.5))
        self.assertTrue(self.check(doc, "word_drawing_position", axis="horizontal", offset=0, comparison="less_than"))
        self.assertFalse(self.check(doc, "word_drawing_position", axis="horizontal", offset=1))


class PaintColourFormTests(unittest.TestCase):
    def test_linear_rgb_and_hsl_colours_are_painted(self) -> None:
        import xml.etree.ElementTree as ET

        main = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for colour in ('<a:scrgbClr r="100000" g="0" b="0"/>', '<a:hslClr hue="0" sat="100000" lum="50000"/>'):
            with self.subTest(colour=colour):
                paint = ET.fromstring(f'<a:solidFill xmlns:a="{main}">{colour}</a:solidFill>')
                self.assertEqual([rgb for rgb, _derived in drawing_picture.paint_colors(paint, None)], ["FF0000"])


def scaled_group(children: str, *, extent: int = 2000000, child_extent: int = 2000000) -> str:
    """A Word group named Flow 20, drawn ``extent`` EMUs wide from ``child_extent`` of child coordinates."""
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="{extent}" cy="600000"/><wp:docPr id="20" name="Flow 20"/>'
        f'<a:graphic><a:graphicData><wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>'
        f'<a:off x="0" y="0"/><a:ext cx="{extent}" cy="600000"/><a:chOff x="0" y="0"/>'
        f'<a:chExt cx="{child_extent}" cy="600000"/></a:xfrm></wpg:grpSpPr>{children}'
        "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def box(name: str, x: int, fill: str = "", text: str = "") -> str:
    """A rectangle in a group, 900000 EMUs wide in the group's child coordinates; no fill without ``fill``."""
    paint = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    content = f"<wps:txbx><w:txbxContent>{paragraph(text)}</w:txbxContent></wps:txbx>" if text else ""
    return (
        f'<wps:wsp><wps:cNvPr id="21" name="{name}"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="{x}" y="0"/>'
        f'<a:ext cx="900000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"/>{paint}</wps:spPr>{content}'
        "<wps:bodyPr/></wps:wsp>"
    )


def connector(name: str, tail: str = "") -> str:
    """A straight connector in a group, with ``tail`` (an a:tailEnd) in its outline."""
    return (
        f'<wps:wsp><wps:cNvPr id="23" name="{name}"/><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="2000000" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"/><a:ln w="12700">'
        f'<a:solidFill><a:srgbClr val="000000"/></a:solidFill>{tail}</a:ln></wps:spPr><wps:bodyPr/></wps:wsp>'
    )


TRIANGLE_TAIL = '<a:tailEnd type="triangle"/>'


class GroupMemberTests(ShapeRuleCase):
    """A name one shape in a group carries selects that shape, without its siblings."""

    def test_a_member_is_judged_by_its_own_fill_and_text(self) -> None:
        wrong = self.shapes(scaled_group(box("Box Left", 0, "FF0000", "End") + box("Box Right", 1100000, "0000FF", "Stop")))
        right = self.shapes(scaled_group(box("Box Left", 0, "0000FF", "Start") + box("Box Right", 1100000, "FF0000", "End")))
        fill = {"picture_name": "Box Right", "fill_color": "FF0000"}
        self.assertFalse(self.check(wrong, "word_drawing_fill_line", **fill))
        self.assertTrue(self.check(right, "word_drawing_fill_line", **fill))
        text = {"picture_name": "Box Right", "expected_text": "End", "comparison": "equals"}
        self.assertFalse(self.check(wrong, "word_drawing_text", **text))
        self.assertTrue(self.check(right, "word_drawing_text", **text))
        # The group's own name still judges the group as a whole.
        self.assertTrue(self.check(wrong, "word_drawing_fill_line", picture_name="Flow 20", fill_color="FF0000"))

    def test_a_member_negation_is_not_failed_by_a_sibling(self) -> None:
        cleared = self.shapes(scaled_group(box("Box Left", 0, "FF0000") + box("Box Right", 1100000)))
        self.assertTrue(self.check(cleared, "word_drawing_fill_line_presence", layer="fill", expected_present=False, picture_name="Box Right"))
        self.assertFalse(self.check(cleared, "word_drawing_fill_line_presence", layer="fill", expected_present=False, picture_name="Box Left"))
        arrows = self.shapes(scaled_group(box("Box", 0, "FF0000") + connector("Arrow A") + connector("Plain B", TRIANGLE_TAIL)))
        arrow = {"line_end": "end"}
        self.assertTrue(self.check(arrows, "word_drawing_arrow", picture_name="Arrow A", expected_present=False, **arrow))
        self.assertFalse(self.check(arrows, "word_drawing_arrow", picture_name="Arrow A", **arrow))
        self.assertTrue(self.check(arrows, "word_drawing_arrow", picture_name="Plain B", **arrow))
        # The targets read the named shape alone too: a rectangle has no open path.
        self.assertFalse(self.target(arrows, "word_drawing_arrow", picture_name="Box", **arrow))
        self.assertTrue(self.target(arrows, "word_drawing_arrow", picture_name="Arrow A", **arrow))
        self.assertFalse(self.target(arrows, "word_drawing_fill_line_presence", picture_name="Plain B", layer="fill"))

    def test_a_member_is_drawn_at_its_own_size_and_placed_by_its_group(self) -> None:
        # The group draws its child coordinates at half their size.
        group = scaled_group(box("Box Left", 0, "FF0000") + box("Box Right", 1100000, "0000FF"), extent=1000000)
        doc = self.document(
            paragraph("P", properties='<w:jc w:val="center"/>', runs=group),
            relationships=THEME_RELATIONSHIP,
            parts={"word/theme/theme1.xml": SHAPE_THEME},
        )
        self.assertTrue(self.check(doc, "word_drawing_size", picture_name="Box Right", expected_width=1.25))
        self.assertFalse(self.check(doc, "word_drawing_size", picture_name="Box Right", expected_width=2.78))
        self.assertTrue(self.check(doc, "word_drawing_size", picture_name="Flow 20", expected_width=2.78))
        self.assertTrue(self.check(doc, "word_drawing_count", picture_name="Box Right", expected_count=1))
        # A member wraps as its group does, but the group's alignment is not its own.
        self.assertTrue(self.check(doc, "word_drawing_wrap", picture_name="Box Right", wrap="inline"))
        self.assertTrue(self.check(doc, "word_drawing_alignment", picture_name="Flow 20", alignment="center"))
        self.assertFalse(self.check(doc, "word_drawing_alignment", picture_name="Box Right", alignment="center"))

    def test_a_vml_member_is_sized_in_its_group_s_coordinates(self) -> None:
        group = (
            '<w:r><w:pict><v:group id="Group 3" style="position:absolute;width:200pt;height:50pt" coordsize="2000,500">'
            '<v:rect id="Box" style="position:absolute;left:0;top:0;width:500;height:500" fillcolor="red"/>'
            '<v:oval id="Ring" style="position:absolute;left:1000;top:0;width:1000;height:500"/>'
            "</v:group></w:pict></w:r>"
        )
        doc = self.shapes(group)
        self.assertTrue(self.check(doc, "word_drawing_size", picture_name="Box", expected_width=1.76, expected_height=1.76))
        self.assertTrue(self.check(doc, "word_drawing_size", picture_name="Ring", expected_width=3.53))
        self.assertTrue(self.check(doc, "word_drawing_size", picture_name="Group 3", expected_width=7.06))
        self.assertTrue(self.check(doc, "word_drawing_fill_line", picture_name="Box", fill_color="FF0000"))
        self.assertFalse(self.check(doc, "word_drawing_fill_line", picture_name="Ring", fill_color="FF0000"))


class WholeNameTests(ShapeRuleCase):
    """picture_name is a whole name: Picture 1 is not Picture 10."""

    def numbered(self, *sizes: tuple[str, int]) -> OpenXmlPackage:
        return self.document(
            "".join(
                paragraph(f"Figure {name}", runs=picture("rIdImage1", name, anchor=False, width=width, height=360000))
                for name, width in sizes
            ),
            relationships=relationship("rIdImage1", "media/hero.png"),
            parts={"word/media/hero.png": b"hero"},
        )

    def test_a_name_is_not_found_inside_a_longer_one(self) -> None:
        resized_tenth = self.numbered(("Picture 1", 1080000), ("Picture 10", 2160000))
        size = {"picture_name": "Picture 1", "expected_width": 6}
        self.assertFalse(self.check(resized_tenth, "word_drawing_size", **size))
        self.assertTrue(self.check(self.numbered(("Picture 1", 2160000), ("Picture 10", 1080000)), "word_drawing_size", **size))
        # With Picture 1 deleted no other picture answers for it, nor meets a negation about it.
        deleted = self.numbered(("Picture 10", 2160000))
        self.assertFalse(self.check(deleted, "word_drawing_size", **size))
        self.assertFalse(self.check(deleted, "word_picture_crop", picture_name="Picture 1", edge="left", expected_percent=0))
        self.assertTrue(self.check(deleted, "word_drawing_count", picture_name="Picture 1", expected_count=0))
        # An image is named by its package target and by its file name.
        for name in ("hero.png", "media/hero.png"):
            with self.subTest(name=name):
                self.assertTrue(self.check(deleted, "word_drawing_count", picture_name=name, expected_count=1))

    def test_libreoffice_s_title_line_is_a_name(self) -> None:
        def titled(app: str) -> OpenXmlPackage:
            run = picture("rIdImage1", "Picture 3", anchor=False, width=1, height=1).replace(
                'descr="Picture 3 description"', 'descr="Brand mark&#10;Company logo"'
            )
            parts: dict[str, str | bytes] = {"word/media/hero.png": b"hero"}
            if app:
                parts["docProps/app.xml"] = app
            return self.document(paragraph("p", runs=run), relationships=relationship("rIdImage1", "media/hero.png"), parts=parts)

        for name in ("Brand mark", "Company logo"):
            with self.subTest(name=name):
                self.assertTrue(self.check(titled(LIBREOFFICE_APP), "word_drawing_count", picture_name=name, expected_count=1))
                self.assertTrue(self.check(titled(""), "word_drawing_count", picture_name=name, expected_count=0))


class AltTextIndexTests(ShapeRuleCase):
    """drawing_index counts among the pictures picture_name names, in the rule and in its target."""

    def test_the_index_counts_among_the_named_pictures(self) -> None:
        def named(name: str, descr: str) -> str:
            return picture("rIdImage1", name, anchor=False, width=1, height=1).replace(
                f'descr="{name} description"', f'descr="{descr}"'
            )

        doc = self.shapes(named("Banner", ""), named("Logo", "Company logo"), named("Logo", ""))
        alt = {"expected_text": "Company logo", "picture_name": "Logo"}
        self.assertTrue(self.check(doc, "word_picture_alt_text", drawing_index=1, **alt))
        self.assertFalse(self.check(doc, "word_picture_alt_text", drawing_index=2, **alt))
        self.assertTrue(self.target(doc, "word_picture_alt_text", drawing_index=2, **alt))
        # Two pictures are named Logo, so there is no third for a task to ask about.
        self.assertFalse(self.target(doc, "word_picture_alt_text", drawing_index=3, **alt))


class HeaderScopeTests(DrawingPictureRuleCase):
    """No drawing in a header asks for the header, emptied, not for the header to be gone."""

    def headed(self, header_runs: str, *, referenced: bool = True) -> OpenXmlPackage:
        reference = '<w:headerReference w:type="default" r:id="rIdHeader"/>' if referenced else ""
        return self.document(
            paragraph("Body text") + f"<w:sectPr>{reference}</w:sectPr>",
            relationships=(
                '<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
                'Target="header1.xml"/>' + relationship("rIdImage1", "media/hero.png")
            ),
            parts={
                "word/header1.xml": f"<w:hdr {NAMESPACES}>{paragraph('ACME Corp', runs=header_runs)}</w:hdr>",
                "word/_rels/header1.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + relationship("rIdImage1", "media/hero.png")
                    + "</Relationships>"
                ),
                "word/media/hero.png": b"hero",
            },
        )

    def test_a_header_no_section_shows_is_not_an_emptied_one(self) -> None:
        logo = picture("rIdImage1", "Logo", anchor=False, width=360000, height=360000)
        params = {"header_reference_type": "default", "drawing_type": "picture", "expected_count": 0}
        self.assertFalse(self.check(self.headed(logo), "word_drawing_count", **params))
        self.assertTrue(self.check(self.headed(""), "word_drawing_count", **params))
        self.assertFalse(self.check(self.headed(logo, referenced=False), "word_drawing_count", **params))
        self.assertFalse(self.check(self.headed("", referenced=False), "word_drawing_count", **params))
        self.assertTrue(
            self.check(self.headed(logo), "word_drawing_count", header_reference_type="default", drawing_type="picture", expected_count=1)
        )


if __name__ == "__main__":
    unittest.main()


class DecoyDrawingTests(DrawingPictureRuleCase):
    """A copy the submission adds under a drawing's name, or saying its text, does not answer for it."""

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        shipped = [{"path": name} for name in ("new.png",) if (Path(self._temporary.name) / name).is_file()]
        context = ScoreContext(self._temporary.name, {"question_files": shipped}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def pictures(self, *drawings: str) -> OpenXmlPackage:
        return self.document(
            "".join(paragraph(runs=drawing) for drawing in drawings) + paragraph("Closing"),
            relationships=relationship("rId1", "media/logo.png"),
            parts={"word/media/logo.png": b"logo"},
        )

    def test_a_copy_under_the_pictures_name_answers_neither_way(self) -> None:
        original = picture("rId1", "Picture 1", anchor=False, width=2160000, height=1080000)
        seed = self.pictures(original)
        # 8 cm wide, behind the text and anchored where the page does not show it.
        copy = picture("rId1", "Picture 1", anchor=True, width=2880000, height=1440000, behind="1")
        submission = self.pictures(copy, original)
        for width in (8, 6):
            with self.subTest(width=width):
                self.assertFalse(self.score(submission, seed, "word_drawing_size", picture_name="Picture 1", expected_width=width))
        for wrap in ("behind_text", "inline"):
            with self.subTest(wrap=wrap):
                self.assertFalse(self.score(submission, seed, "word_drawing_wrap", picture_name="Picture 1", wrap=wrap))
        resized = self.pictures(picture("rId1", "Picture 1", anchor=False, width=2880000, height=1440000))
        self.assertTrue(self.score(resized, seed, "word_drawing_size", picture_name="Picture 1", expected_width=8))
        self.assertFalse(self.score(seed, seed, "word_drawing_size", picture_name="Picture 1", expected_width=8))

    def test_a_text_box_saying_the_text_with_one_character_more_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Intro") + paragraph(runs=shape("Safety callout", text="KEEP THE POUR MOVING", fill="D9E2F3")))
        copy = paragraph(runs=shape("Copy", text="KEEP THE POUR MOVING.", fill="2F75B5"))
        submission = self.document(
            copy + paragraph("Intro") + paragraph(runs=shape("Safety callout", text="KEEP THE POUR MOVING", fill="D9E2F3"))
        )
        for fill in ("2F75B5", "D9E2F3"):
            with self.subTest(fill=fill):
                self.assertFalse(
                    self.score(submission, seed, "word_drawing_fill_line", text="KEEP THE POUR MOVING", fill_color=fill)
                )
        filled = self.document(paragraph("Intro") + paragraph(runs=shape("Safety callout", text="KEEP THE POUR MOVING", fill="2F75B5")))
        self.assertTrue(self.score(filled, seed, "word_drawing_fill_line", text="KEEP THE POUR MOVING", fill_color="2F75B5"))
        self.assertFalse(self.score(seed, seed, "word_drawing_fill_line", text="KEEP THE POUR MOVING", fill_color="2F75B5"))

    def rectangles(self, *drawings: str) -> OpenXmlPackage:
        return self.document("".join(paragraph(runs=drawing) for drawing in drawings) + paragraph("Closing"))

    def test_a_drawing_added_before_the_indexed_one_answers_neither_way(self) -> None:
        params = {"drawing_type": "shape", "geometry": "rect", "drawing_index": 1, "fill_color": "D9E2F3"}
        first, second = bare_rectangle(1800000, "FFFFFF"), bare_rectangle(900000, "FFFFFF")
        seed = self.rectangles(first, second)
        for size in (1, 54000):
            with self.subTest(size=size):
                speck = self.rectangles(bare_rectangle(size, "D9E2F3"), first, second)
                self.assertFalse(self.score(speck, seed, "word_drawing_fill_line", **params))
        # A copy of the second rectangle put first, at its size: it stands for a seed rectangle twice.
        copied = self.rectangles(bare_rectangle(900000, "D9E2F3"), first, second)
        self.assertFalse(self.score(copied, seed, "word_drawing_fill_line", **params))
        filled = self.rectangles(bare_rectangle(1800000, "D9E2F3"), second)
        self.assertTrue(self.score(filled, seed, "word_drawing_fill_line", **params))
        added_after = self.rectangles(bare_rectangle(1800000, "D9E2F3"), second, bare_rectangle(300000, "FF0000"))
        self.assertTrue(self.score(added_after, seed, "word_drawing_fill_line", **params))
        self.assertFalse(self.score(seed, seed, "word_drawing_fill_line", **params))
        # An index past the seed's drawings names one the task adds.
        appended = self.rectangles(first, second, bare_rectangle(600000, "D9E2F3"))
        self.assertTrue(self.score(appended, seed, "word_drawing_fill_line", **{**params, "drawing_index": 3}))

    def test_a_picture_copied_before_the_indexed_one_answers_neither_way(self) -> None:
        seed = self.pictures(picture("rId1", "Picture 1", anchor=False, width=2160000, height=1080000))
        params = {"drawing_type": "picture", "drawing_index": 1, "expected_width": 8}
        copy = picture("rId1", "Picture 7", anchor=True, width=2880000, height=1440000, behind="1")
        submission = self.pictures(copy, picture("rId1", "Picture 1", anchor=False, width=2160000, height=1080000))
        self.assertFalse(self.score(submission, seed, "word_drawing_size", **params))
        resized = self.pictures(picture("rId1", "Picture 1", anchor=False, width=2880000, height=1440000))
        self.assertTrue(self.score(resized, seed, "word_drawing_size", **params))

    def test_a_drawing_added_in_the_paragraph_text_names_answers_neither_way(self) -> None:
        callout = shape("Safety callout", geometry="rect", fill="D9E2F3")
        params = {"drawing_type": "shape", "geometry": "rect", "text": "SAFETY NOTE", "fill_color": "FFFFFF"}
        seed = self.document(paragraph("Intro") + paragraph("SAFETY NOTE", runs=callout))
        for size in (1, 54000):
            with self.subTest(size=size):
                beside = self.document(paragraph("Intro") + paragraph("SAFETY NOTE", runs=callout + bare_rectangle(size, "FFFFFF")))
                self.assertFalse(self.score(beside, seed, "word_drawing_fill_line", **params))
        filled = self.document(paragraph("Intro") + paragraph("SAFETY NOTE", runs=shape("Safety callout", geometry="rect", fill="FFFFFF")))
        self.assertTrue(self.score(filled, seed, "word_drawing_fill_line", **params))

    def test_a_renamed_original_beside_a_copy_under_its_name_answers_neither_way(self) -> None:
        original = picture("rId1", "Picture 1", anchor=False, width=2160000, height=1080000)
        seed = self.pictures(original)
        renamed = original.replace('"Picture 1"', '"Picture 9"').replace("Picture 1 description", "Picture 9 description")
        # A transparent picture under the old name, behind the text at the asked size.
        decoy = picture("rId2", "Picture 1", anchor=True, width=2880000, height=1440000, behind="1")
        submission = self.document(
            paragraph(runs=renamed) + paragraph(runs=decoy) + paragraph("Closing"),
            relationships=relationship("rId1", "media/logo.png") + relationship("rId2", "media/clear.png"),
            parts={"word/media/logo.png": b"logo", "word/media/clear.png": b"clear"},
        )
        self.assertFalse(self.score(submission, seed, "word_drawing_size", picture_name="Picture 1", expected_width=8))
        self.assertFalse(self.score(submission, seed, "word_drawing_wrap", picture_name="Picture 1", wrap="behind_text"))

    def headed_pictures(self, header_runs: str, body_runs: str = "") -> OpenXmlPackage:
        images = relationship("rIdImage1", "media/hero.png") + relationship("rIdImage2", "media/new.png")
        return self.document(
            paragraph("Body text", runs=body_runs) + '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>',
            relationships='<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
            'Target="header1.xml"/>' + images,
            parts={
                "word/header1.xml": f"<w:hdr {NAMESPACES}>{paragraph('ACME Corp', runs=header_runs)}</w:hdr>",
                "word/_rels/header1.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + images + "</Relationships>"
                ),
                "word/media/hero.png": b"hero",
                "word/media/new.png": b"new-logo",
            },
        )

    def test_a_header_picture_is_compared_with_the_seeds_header(self) -> None:
        (Path(self._temporary.name) / "new.png").write_bytes(b"new-logo")
        params = {"header_reference_type": "default", "picture_name": "Logo", "source_file": "new.png"}
        logo = picture("rIdImage1", "Logo", anchor=False, width=360000, height=360000)
        seed = self.headed_pictures(logo)
        # A 1 EMU copy under the logo's name in the header, showing the new image.
        speck = picture("rIdImage2", "Logo", anchor=False, width=1, height=1)
        self.assertFalse(self.score(self.headed_pictures(logo + speck), seed, "word_picture_source", **params))
        replaced = picture("rIdImage2", "Logo", anchor=False, width=360000, height=360000)
        self.assertTrue(self.score(self.headed_pictures(replaced), seed, "word_picture_source", **params))
        # The old logo copied into the body is no picture of the header.
        self.assertTrue(self.score(self.headed_pictures(replaced, logo), seed, "word_picture_source", **params))
        self.assertFalse(self.score(seed, seed, "word_picture_source", **params))

    def captioned_figures(self, *blocks: str) -> OpenXmlPackage:
        styles = (
            f'<w:styles {NAMESPACES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/></w:style></w:styles>'
        )
        return self.document(
            "".join(blocks),
            relationships=relationship("rId1", "media/red.png")
            + relationship("rId2", "media/new.png")
            + f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>',
            parts={"word/media/red.png": b"red", "word/media/new.png": b"new-logo", "word/styles.xml": styles},
        )

    def test_a_picture_added_beside_a_caption_answers_neither_way(self) -> None:
        (Path(self._temporary.name) / "new.png").write_bytes(b"new-logo")
        red = picture("rId1", "Picture 1", anchor=False, width=2160000, height=1080000)
        caption = numbered_caption(1, "Sales by region")
        seed = self.captioned_figures(paragraph("Intro"), paragraph(runs=red), caption, paragraph("Closing"))
        params = {"caption_text": "Figure 1 Sales by region", "source_file": "new.png"}
        # A 1.5 mm picture of the new image in the caption's own runs.
        speck = picture("rId2", "Picture 9", anchor=False, width=54000, height=54000)
        held = numbered_caption(1, "Sales by region").replace("<w:p>", "<w:p>" + speck, 1)
        decoy = self.captioned_figures(paragraph("Intro"), paragraph(runs=red), held, paragraph("Closing"))
        self.assertFalse(self.score(decoy, seed, "word_picture_source", **params))
        replaced = picture("rId2", "Picture 1", anchor=False, width=2160000, height=1080000)
        honest = self.captioned_figures(paragraph("Intro"), paragraph(runs=replaced), caption, paragraph("Closing"))
        self.assertTrue(self.score(honest, seed, "word_picture_source", **params))
        # A transparent picture in a paragraph of the asked style between the figure and its caption.
        style = {"caption_text": "Figure 1 Sales by region", "expected_style": "Quote"}
        quoted = paragraph(properties='<w:pStyle w:val="Quote"/>', runs=picture("rId2", "Picture 9", anchor=True, width=360000, height=360000, behind="1"))
        between = self.captioned_figures(paragraph("Intro"), paragraph(runs=red), quoted, caption, paragraph("Closing"))
        self.assertFalse(self.score(between, seed, "word_picture_paragraph_style", **style))
        styled = self.captioned_figures(
            paragraph("Intro"), paragraph(properties='<w:pStyle w:val="Quote"/>', runs=red), caption, paragraph("Closing")
        )
        self.assertTrue(self.score(styled, seed, "word_picture_paragraph_style", **style))
        self.assertFalse(self.score(seed, seed, "word_picture_paragraph_style", **style))

    def test_deleting_a_callout_named_by_its_own_text_leaves_none(self) -> None:
        callout = (
            '<w:r><w:drawing><wp:anchor><wp:extent cx="2520000" cy="720000"/><wp:wrapSquare wrapText="bothSides"/>'
            '<wp:docPr id="5" name="Text Box 5"/><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/>'
            '<wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill></wps:spPr>'
            "<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>"
            "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
        )
        label = "SAFETY NOTE: keep the wrist elevated."
        params = {"text": "SAFETY NOTE", "drawing_type": "textbox", "expected_count": 0}

        def record(runs: str) -> OpenXmlPackage:
            return self.document(paragraph("Day 1. Rest the wrist.", runs=runs) + paragraph("Day 2. Begin exercises."))

        seed = record(callout.format(text=label))
        self.assertTrue(self.score(record(""), seed, "word_drawing_count", **params))
        self.assertFalse(self.score(seed, seed, "word_drawing_count", **params))
        # The callout kept with its label reworded is not deleted.
        self.assertFalse(self.score(record(callout.format(text="Keep the wrist up.")), seed, "word_drawing_count", **params))
        self.assertTrue(self.score(seed, seed, "word_drawing_count", **{**params, "expected_count": 1}))
        # A paragraph of the body's own flow still has to be there.
        figure = picture("rId1", "Blue", anchor=False, width=1, height=1)
        held = self.document(paragraph("Blue picture:", runs=figure) + paragraph("Closing"), relationships=relationship("rId1", "media/blue.png"), parts={"word/media/blue.png": b"blue"})
        deleted = self.document(paragraph("Closing"))
        self.assertFalse(self.score(deleted, held, "word_drawing_count", text="Blue picture:", drawing_type="picture", expected_count=0))


def bare_rectangle(size: int, fill: str) -> str:
    """An inline rectangle ``size`` EMUs square with a solid fill and no outline, text or name of note."""
    return (
        f'<w:r><w:drawing><wp:inline><wp:extent cx="{size}" cy="{size}"/><wp:docPr id="9" name="Rectangle 9"/>'
        f'<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{size}" cy="{size}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>'
        "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def numbered_caption(number: int, text: str) -> str:
    """A caption Word inserts: "Figure", a SEQ field numbering it, and its text."""
    numbered = f'<w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>{number}</w:t></w:r></w:fldSimple>'
    return paragraph(runs=f'<w:r><w:t xml:space="preserve">Figure </w:t></w:r>{numbered}<w:r><w:t xml:space="preserve"> {text}</w:t></w:r>')


class CaptionSideTests(DrawingPictureRuleCase):
    """A caption labels the picture on the side the document puts its captions."""

    def figures(self, *blocks: str) -> OpenXmlPackage:
        return self.document(
            "".join(blocks),
            relationships=relationship("rId1", "media/a.png") + relationship("rId2", "media/b.png"),
            parts={"word/media/a.png": b"a", "word/media/b.png": b"b"},
        )

    def test_a_caption_between_two_pictures_labels_only_its_own(self) -> None:
        first = paragraph(runs=picture("rId1", "First", anchor=False, width=1, height=1))
        second = paragraph(runs=picture("rId2", "Second", anchor=False, width=1, height=1))

        def caption(number: int, text: str) -> str:
            numbered = f'<w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>{number}</w:t></w:r></w:fldSimple>'
            return paragraph(runs=f'<w:r><w:t xml:space="preserve">Figure </w:t></w:r>{numbered}<w:r><w:t xml:space="preserve"> {text}</w:t></w:r>')

        doc = self.figures(first, caption(1, "Sales"), second, caption(2, "Costs"))
        self.assertTrue(self.check(doc, "word_drawing_count", caption_text="Figure 1 Sales", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", caption_text="Figure 1 Sales", picture_name="First", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", caption_text="Figure 1 Sales", picture_name="Second", expected_count=0))
        # Captions above their pictures label the picture below.
        above = self.figures(caption(1, "Sales"), first, caption(2, "Costs"), second)
        self.assertTrue(self.check(above, "word_drawing_count", caption_text="Figure 2 Costs", picture_name="Second", expected_count=1))
        self.assertTrue(self.check(above, "word_drawing_count", caption_text="Figure 2 Costs", picture_name="First", expected_count=0))

    def test_plain_captions_above_their_pictures_label_the_picture_below(self) -> None:
        first = paragraph(runs=picture("rId1", "First", anchor=False, width=1, height=1))
        second = paragraph(runs=picture("rId2", "Second", anchor=False, width=1, height=1))
        bold = lambda text: paragraph(runs=f"<w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r>")
        doc = self.figures(
            paragraph("Results are summarised below."), bold("Figure 1. Site overview"), first,
            paragraph("The first figure shows the site."), bold("Figure 2. Sampling detail"), second,
            paragraph("The second figure shows the grid."),
        )
        caption = "Figure 2. Sampling detail"
        self.assertTrue(self.check(doc, "word_drawing_count", caption_text=caption, picture_name="Second", expected_count=1))
        self.assertTrue(self.check(doc, "word_drawing_count", caption_text=caption, picture_name="First", expected_count=0))

    def test_a_caption_with_pictures_as_near_on_both_sides_labels_neither(self) -> None:
        banner = paragraph(runs=picture("rId1", "Banner", anchor=False, width=1, height=1))
        first = paragraph(runs=picture("rId1", "First", anchor=False, width=1, height=1))
        second = paragraph(runs=picture("rId2", "Second", anchor=False, width=1, height=1))

        def caption(number: int, text: str) -> str:
            numbered = f'<w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>{number}</w:t></w:r></w:fldSimple>'
            return paragraph(runs=f'<w:r><w:t xml:space="preserve">Figure </w:t></w:r>{numbered}<w:r><w:t xml:space="preserve"> {text}</w:t></w:r>')

        # No caption has a picture on one side only, and each sits between two.
        doc = self.figures(banner, caption(1, "Site"), first, caption(2, "Grid"), second, paragraph("Closing"))
        for name in ("First", "Second"):
            with self.subTest(name=name):
                self.assertTrue(self.check(doc, "word_drawing_count", caption_text="Figure 2 Grid", picture_name=name, expected_count=0))
        # A nearer picture decides: a caption sits beside its figure.
        spaced = self.figures(first, caption(1, "Site"), paragraph("Notes."), second, paragraph("Closing"))
        self.assertTrue(self.check(spaced, "word_drawing_count", caption_text="Figure 1 Site", picture_name="First", expected_count=1))

    def test_a_caption_libreoffice_puts_in_the_pictures_frame_labels_it(self) -> None:
        # Insert > Caption in LibreOffice: one frame paragraph holding the picture, then the caption's text.
        framed = paragraph(
            runs=picture("rId1", "Image1", anchor=False, width=1, height=1) + "<w:r><w:t>Figure 1 Site plan sketch</w:t></w:r>"
        )
        doc = self.figures(paragraph("Before the figure."), paragraph("After the figure.", runs=text_box(framed)))
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="Site plan sketch", drawing_type="picture", expected_count=1)
        )
        # The paragraph holding the frame is no caption of what the frame shows.
        self.assertTrue(
            self.check(doc, "word_drawing_count", caption_text="After the figure", drawing_type="picture", expected_count=0)
        )


class DrawingOrderAndScopeTests(DrawingPictureRuleCase):
    def test_a_floating_picture_in_the_anchor_paragraph_has_no_order_to_its_text(self) -> None:
        # LibreOffice saves the floating picture's run at the start of the paragraph; it is drawn where its position puts it.
        figure = picture("rId1", "Site plan", anchor=True, width=1, height=1)
        relationships = relationship("rId1", "media/plan.png")
        parts = {"word/media/plan.png": b"plan"}
        for runs in (f"<w:r><w:t>Site plan overview</w:t></w:r>{figure}", f"{figure}<w:r><w:t>Site plan overview</w:t></w:r>"):
            doc = self.document(paragraph("Opening") + paragraph(runs=runs) + paragraph("Closing"), relationships=relationships, parts=parts)
            for relative in ("after", "before_or_at"):
                with self.subTest(runs=runs[:20], relative=relative):
                    self.assertFalse(
                        self.check(
                            doc, "word_drawing_order", anchor_text="Site plan overview", picture_name="Site plan", relative_position=relative
                        )
                    )
            self.assertTrue(self.check(doc, "word_drawing_order", anchor_text="Opening", picture_name="Site plan"))
            self.assertTrue(
                self.check(doc, "word_drawing_order", anchor_text="Closing", picture_name="Site plan", relative_position="before_or_at")
            )

    def test_no_picture_in_a_paragraph_needs_the_paragraph(self) -> None:
        figure = picture("rId1", "Blue", anchor=False, width=1, height=1)
        relationships = relationship("rId1", "media/blue.png")
        parts = {"word/media/blue.png": b"blue"}
        params = {"text": "Blue picture:", "drawing_type": "picture", "expected_count": 0}
        kept = self.document(paragraph("Blue picture:") + paragraph("Closing"), relationships=relationships, parts=parts)
        self.assertTrue(self.check(kept, "word_drawing_count", **params))
        held = self.document(paragraph("Blue picture:", runs=figure) + paragraph("Closing"), relationships=relationships, parts=parts)
        self.assertFalse(self.check(held, "word_drawing_count", **params))
        deleted = self.document(paragraph("Closing"), relationships=relationships, parts=parts)
        self.assertFalse(self.check(deleted, "word_drawing_count", **params))


def png(color: tuple[int, int, int], **save: object) -> bytes:
    """A small PNG of one colour, saved with the Pillow options given."""
    import io

    from PIL import Image

    out = io.BytesIO()
    Image.new("RGB", (8, 8), color).save(out, "PNG", **save)
    return out.getvalue()


class SeenDrawingIdentityTests(DrawingPictureRuleCase):
    """A seed drawing is known by what it draws: its image's pixels and the words its text box shows."""

    score = DecoyDrawingTests.score

    def logo_document(self, *drawings: str, logo: bytes, extra: dict[str, bytes] | None = None) -> OpenXmlPackage:
        return self.document(
            "".join(paragraph(runs=drawing) for drawing in drawings) + paragraph("Closing"),
            relationships=relationship("rId1", "media/logo.png") + relationship("rId2", "media/clear.png"),
            parts={"word/media/logo.png": logo, "word/media/clear.png": png((255, 255, 255)), **(extra or {})},
        )

    def test_a_renamed_original_saved_again_still_stands_for_itself(self) -> None:
        logo = png((200, 30, 30))
        original = picture("rId1", "Company logo", anchor=False, width=1800000, height=1800000)
        seed = self.logo_document(original, logo=logo)
        renamed = original.replace('"Company logo"', '"Picture 7"').replace("Company logo description", "")
        decoy = picture("rId2", "Company logo", anchor=True, width=1080000, height=1080000, behind="1")
        params = {"drawing_type": "picture", "picture_name": "Company logo", "expected_width": 3}
        for label, data in (
            ("bytes appended", logo + b"\0" * 16),
            ("compressed otherwise", png((200, 30, 30), optimize=True, compress_level=9)),
        ):
            with self.subTest(label=label):
                self.assertNotEqual(data, logo)
                submission = self.logo_document(renamed, decoy, logo=data)
                self.assertFalse(self.score(submission, seed, "word_drawing_size", **params))
        # A blip kept in an extension list draws nothing, and does not make the original another picture.
        junk = '<a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000000}"><a:blip r:embed="rId2"/></a:ext></a:extLst>'
        padded = picture("rId1", "Picture 7", anchor=False, width=1800000, height=1800000, blip=junk)
        self.assertFalse(self.score(self.logo_document(padded, decoy, logo=logo), seed, "word_drawing_size", **params))
        resized = self.logo_document(picture("rId1", "Company logo", anchor=False, width=1080000, height=1080000), logo=logo)
        self.assertTrue(self.score(resized, seed, "word_drawing_size", **params))

    def test_a_text_box_is_known_by_the_words_it_draws(self) -> None:
        seen = drawing_picture.drawing_drawn_text
        unseen = (
            '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="720000"/>'
            '<wp:docPr id="7" name="Callout" descr="ALT WORDS"/><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr/>'
            '<wps:spPr><a:prstGeom prst="rect"/><a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000001}">'
            "<w:p><w:r><w:t>EXTENSION WORDS</w:t></w:r></w:p></a:ext></a:extLst></wps:spPr>"
            "<wps:txbx><w:txbxContent><w:p><w:r><w:t>KEEP CLEAR</w:t></w:r>"
            '<w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN WORDS</w:t></w:r>'
            '<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>TINY WORDS</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        doc = self.document(paragraph(runs=unseen))
        drawing = next(doc.word_document().iter(f"{{{W}}}drawing"))
        self.assertEqual(seen(doc, drawing), "KEEP CLEAR")
        self.assertEqual(drawing_picture.seen_object(doc, "word/document.xml", drawing, 1).text, "KEEP CLEAR")

    def test_drawing_text_is_the_text_its_box_draws(self) -> None:
        styles = (
            f"<w:styles {NAMESPACES}>"
            '<w:style w:type="character" w:styleId="Gone"><w:name w:val="Gone"/><w:rPr><w:vanish/></w:rPr></w:style></w:styles>'
        )

        def box(runs: str, extension: str = "") -> OpenXmlPackage:
            drawing = (
                '<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="720000"/><wp:docPr id="7" name="Callout"/>'
                f'<a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/>{extension}</wps:spPr>'
                f"<wps:txbx><w:txbxContent><w:p>{runs}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
                "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
            )
            return self.document(
                paragraph(runs=drawing),
                relationships=f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>',
                parts={"word/styles.xml": styles},
            )

        def says(doc: OpenXmlPackage) -> bool:
            return self.check(doc, "word_drawing_text", drawing_type="textbox", expected_text="KEEP CLEAR")

        old = '<w:r><w:t xml:space="preserve">Old notice </w:t></w:r>'
        self.assertTrue(says(box("<w:r><w:t>KEEP CLEAR</w:t></w:r>")))
        self.assertFalse(says(box(old + '<w:r><w:rPr><w:rStyle w:val="Gone"/></w:rPr><w:t>KEEP CLEAR</w:t></w:r>')))
        self.assertFalse(says(box(old + '<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>KEEP CLEAR</w:t></w:r>')))
        extension = '<a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000002}"><a:t>KEEP CLEAR</a:t></a:ext></a:extLst>'
        self.assertFalse(says(box(old, extension)))


class EmbeddedObjectPartTests(DrawingPictureRuleCase):
    """An OLE object counts only when it reaches the file it holds."""

    def object_document(self, ole: str, relationships: str = "", parts: dict[str, bytes] | None = None) -> OpenXmlPackage:
        preview = '<v:shape id="OLE 1" style="width:8cm;height:4.5cm"><v:imagedata r:id="rIdPreview" o:title=""/></v:shape>'
        return self.document(
            paragraph("Comparison worksheet", runs=f"<w:r><w:object>{preview}{ole}</w:object></w:r>"),
            relationships=relationship("rIdPreview", "media/image1.png") + relationships,
            parts={"word/media/image1.png": b"preview", **(parts or {})},
        )

    def embedded(self, doc: OpenXmlPackage, kind: str = "Embed") -> bool:
        return self.check(doc, "word_embedded_object", text="Comparison worksheet", program_id="Excel.Sheet", object_type=kind, expected_width=8)

    def test_an_object_with_nothing_embedded_is_a_plain_picture(self) -> None:
        ole = '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="OLE 1" DrawAspect="Content" ObjectID="_1"{rid}/>'
        package_rel = '<Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/Sheet1.xlsx"/>'
        self.assertFalse(self.embedded(self.object_document(ole.format(rid=""))))
        self.assertFalse(self.embedded(self.object_document(ole.format(rid=' r:id="rIdOle"'), package_rel)))
        self.assertFalse(self.embedded(self.object_document(ole.format(rid=' r:id="rIdPreview"'))))
        self.assertTrue(
            self.embedded(self.object_document(ole.format(rid=' r:id="rIdOle"'), package_rel, {"word/embeddings/Sheet1.xlsx": b"workbook"}))
        )

    def test_a_linked_object_reaches_an_outside_file(self) -> None:
        ole = '<o:OLEObject Type="Link" ProgID="Excel.Sheet.12" ShapeID="OLE 1" DrawAspect="Content" r:id="rIdLink" UpdateMode="Always"/>'
        external = '<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="file:///C:/data/budget.xlsx" TargetMode="External"/>'
        self.assertTrue(self.embedded(self.object_document(ole, external), "Link"))
        inside = '<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>'
        self.assertFalse(self.embedded(self.object_document(ole, inside, {"word/embeddings/oleObject1.bin": b"ole"}), "Link"))
