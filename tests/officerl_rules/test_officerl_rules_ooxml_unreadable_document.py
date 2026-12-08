"""A document its applications do not read as one thing, and the text a slide's graphics show.

A switch spelled outside the forms Office and LibreOffice read alike, or a part Office refuses to
read, leaves a rule with no verdict: it fails, its negation fails too, and the scorer reports no
fault of its own. A SmartArt graphic or a chart shows text the slide's own shapes do not hold, and
where PowerPoint and LibreOffice draw a graphic's text differently a rule has to hold as both do.
"""

from __future__ import annotations

import io
import unittest
import xml.etree.ElementTree as ET
import zipfile

import docx
from docx.oxml.ns import qn

from officerl_rules.engine import SCORER_FAULT_ERROR_CODES, RuleResult, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import (
    OpenXmlPackage,
    UnreadablePart,
    UnreadableValue,
    word_on_off_value,
    xsd_boolean_value,
)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"


def evaluate(app: str, document: OpenXmlPackage, name: str, **params: object) -> RuleResult:
    return evaluate_rule(app, document, RuleDefinition(name, params, id="test", error_message="test"), None)


def package(parts: dict[str, bytes | str]) -> OpenXmlPackage:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return OpenXmlPackage(buffer.getvalue())


def rewritten(document: bytes, part: str, data: bytes) -> OpenXmlPackage:
    """``document`` with one part's bytes replaced."""
    with zipfile.ZipFile(io.BytesIO(document)) as source:
        parts: dict[str, bytes | str] = {name: source.read(name) for name in source.namelist()}
    parts[part] = data
    return package(parts)


class SwitchSpellingTests(unittest.TestCase):
    def test_an_on_off_value_reads_as_word_and_libreoffice_both_read_it(self) -> None:
        # ``True`` is what a script writing ``str(True)`` leaves; LibreOffice reads it on.
        for value in ("true", "True", "on", "On", "1"):
            with self.subTest(value=value):
                self.assertTrue(word_on_off_value(value))
        # LibreOffice reads every value but its five spellings of on as off.
        for value in ("false", "False", "FALSE", "off", "Off", "0", " 0 "):
            with self.subTest(value=value):
                self.assertFalse(word_on_off_value(value))
        # On once folded, off to LibreOffice; or no on/off value at all.
        for value in ("TRUE", "ON", " true ", "yes", ""):
            with self.subTest(value=value), self.assertRaises(UnreadableValue):
                word_on_off_value(value)

    def test_an_xsd_boolean_outside_the_schema_spellings_is_unreadable(self) -> None:
        for value in ("true", "1", " 1 "):
            with self.subTest(value=value):
                self.assertTrue(xsd_boolean_value(value))
        for value in ("false", "0", " false "):
            with self.subTest(value=value):
                self.assertFalse(xsd_boolean_value(value))
        # LibreOffice's chart, sheet and slide import reads ``True`` and `` true `` as off.
        for value in ("True", "TRUE", "on", " true ", "yes", ""):
            with self.subTest(value=value), self.assertRaises(UnreadableValue):
                xsd_boolean_value(value)

    def test_a_reader_treating_an_unknown_spelling_as_unstated_still_catches_it(self) -> None:
        with self.assertRaises(KeyError):
            xsd_boolean_value("yes")


class UnreadableDocumentRuleTests(unittest.TestCase):
    @staticmethod
    def columns(separator: str) -> OpenXmlPackage:
        document = docx.Document()
        document.add_paragraph("Body")
        columns = document.sections[0]._sectPr.find(qn("w:cols"))
        columns.set(qn("w:num"), "2")
        columns.set(qn("w:sep"), separator)
        buffer = io.BytesIO()
        document.save(buffer)
        return OpenXmlPackage(buffer.getvalue())

    def assertUnreadable(self, result: RuleResult) -> None:
        self.assertFalse(result.passed)
        self.assertEqual(result.error_code, "unreadable")
        self.assertNotIn(result.error_code, SCORER_FAULT_ERROR_CODES)

    def test_a_capitalised_switch_reads_as_libreoffice_shows_it(self) -> None:
        document = self.columns("True")
        self.assertTrue(evaluate("Word", document, "word_section_columns", separator=True).passed)
        result = evaluate("Word", document, "word_section_columns", separator=False)
        self.assertFalse(result.passed)
        self.assertIsNone(result.error_code)

    def test_a_switch_the_two_read_differently_fails_the_rule_and_its_negation(self) -> None:
        document = self.columns("TRUE")
        for separator in (True, False):
            with self.subTest(separator=separator):
                self.assertUnreadable(evaluate("Word", document, "word_section_columns", separator=separator))

    def test_a_part_office_refuses_is_unreadable_rather_than_a_scorer_fault(self) -> None:
        document = docx.Document()
        document.add_paragraph("你好世界 Hello")
        buffer = io.BytesIO()
        document.save(buffer)
        with zipfile.ZipFile(io.BytesIO(buffer.getvalue())) as source:
            body = source.read("word/document.xml")
        root = ET.fromstring(body)
        torn = body[: len(body) // 2]
        for label, data in (
            ("GBK", b'<?xml version="1.0" encoding="GBK"?>' + ET.tostring(root, encoding="unicode").encode("gbk")),
            ("torn", torn),
        ):
            with self.subTest(part=label):
                damaged = rewritten(buffer.getvalue(), "word/document.xml", data)
                with self.assertRaises(UnreadablePart) as raised:
                    damaged.word_document()
                # Still the error a reader catching a part that does not parse expects.
                self.assertIsInstance(raised.exception, ET.ParseError)
                for expected in (True, False):
                    self.assertUnreadable(
                        evaluate("Word", damaged, "word_document_text_presence", text="你好世界", expected_present=expected)
                    )


def slide(shapes: str, relationships: str = "") -> dict[str, str]:
    """A one-slide deck's parts, the slide holding ``shapes`` and relating ``relationships``."""
    return {
        "ppt/presentation.xml": (
            f'<p:presentation xmlns:p="{P_NS}" xmlns:r="{R_NS}">'
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>'
        ),
        "ppt/_rels/presentation.xml.rels": (
            f'<Relationships xmlns="{PKG_NS}">'
            f'<Relationship Id="rId1" Type="{R_NS}/slide" Target="slides/slide1.xml"/></Relationships>'
        ),
        "ppt/slides/slide1.xml": (
            f'<p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><p:cSld><p:spTree>{shapes}'
            "</p:spTree></p:cSld></p:sld>"
        ),
        "ppt/slides/_rels/slide1.xml.rels": f'<Relationships xmlns="{PKG_NS}">{relationships}</Relationships>',
    }


def text_shape(text: str, hidden: str | None = None) -> str:
    flag = f' hidden="{hidden}"' if hidden is not None else ""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"{flag}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>'
        f"<p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"
    )


def graphic_frame(uri: str, body: str) -> str:
    return (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Graphic"/><p:cNvGraphicFramePr/><p:nvPr/>'
        '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="{uri}">{body}</a:graphicData></a:graphic></p:graphicFrame>'
    )


def paragraph(text: str) -> str:
    return f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>"


def smartart(nodes: list[str], cached: list[str] | None) -> OpenXmlPackage:
    """A deck whose one slide shows a SmartArt graphic: its data model's nodes and, unless None,
    the shapes Office cached for it."""
    points = "".join(
        f'<dgm:pt modelId="{index}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/>{paragraph(text)}</dgm:t></dgm:pt>'
        for index, text in enumerate(nodes, 1)
    )
    extension = (
        '<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
        f'<dsp:dataModelExt xmlns:dsp="{DSP_NS}" relId="rId6" minVer="{DGM_NS}"/></a:ext></dgm:extLst>'
        if cached is not None
        else ""
    )
    relationships = f'<Relationship Id="rId2" Type="{R_NS}/diagramData" Target="../diagrams/data1.xml"/>'
    parts = slide(
        text_shape("Process") + graphic_frame(DGM_NS, f'<dgm:relIds xmlns:dgm="{DGM_NS}" r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/>'),
        relationships
        + (
            '<Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" '
            'Target="../diagrams/drawing1.xml"/>'
            if cached is not None
            else ""
        ),
    )
    parts["ppt/diagrams/data1.xml"] = (
        f'<dgm:dataModel xmlns:dgm="{DGM_NS}" xmlns:a="{A_NS}"><dgm:ptLst>'
        '<dgm:pt modelId="0" type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p/></dgm:t></dgm:pt>'
        f'{points}<dgm:pt modelId="9" type="parTrans"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/>{paragraph("Link")}</dgm:t></dgm:pt>'
        f"</dgm:ptLst><dgm:cxnLst/>{extension}</dgm:dataModel>"
    )
    if cached is not None:
        shapes = "".join(
            f'<dsp:sp modelId="{index}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr/>'
            f"<dsp:txBody><a:bodyPr/>{paragraph(text)}</dsp:txBody></dsp:sp>"
            for index, text in enumerate(cached, 1)
        )
        parts["ppt/diagrams/drawing1.xml"] = (
            f'<dsp:drawing xmlns:dsp="{DSP_NS}" xmlns:a="{A_NS}"><dsp:spTree><dsp:nvGrpSpPr>'
            f'<dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{shapes}</dsp:spTree></dsp:drawing>'
        )
    return package(parts)


class KeptDeck:
    """The scorer's context for a deck kept as it was: the seed is the deck itself, so a count no slide showing
    the text meets, which follows the seed's slides, reads the deck as it is."""

    result_path = None

    def __init__(self, document: OpenXmlPackage) -> None:
        self.document = document

    def find_question_file(self, name: str) -> None:
        return None

    def seed_document(self) -> OpenXmlPackage:
        return self.document


class SlideGraphicTextTests(unittest.TestCase):
    def count(self, document: OpenXmlPackage, text: str, expected: int) -> RuleResult:
        rule = RuleDefinition("ppt_slide_text_count", {"expected_text": text, "expected_count": expected}, id="test", error_message="test")
        return evaluate_rule("PPT", document, rule, KeptDeck(document))

    def assertShownOnOneSlide(self, document: OpenXmlPackage, text: str) -> None:
        self.assertTrue(self.count(document, text, 1).passed)
        self.assertFalse(self.count(document, text, 0).passed)

    def test_text_drawn_only_in_a_smartart_graphic_is_on_the_slide(self) -> None:
        document = smartart(["Listen", "Imprimatura"], ["Listen", "Imprimatura"])
        self.assertEqual(document.ppt_slide_shape_texts(1), ["Process", "Listen", "Imprimatura"])
        self.assertShownOnOneSlide(document, "Imprimatura")
        # A connection's text is not a node's, and the graphic draws no such shape.
        self.assertTrue(self.count(document, "Link", 0).passed)

    def test_a_graphic_without_cached_shapes_shows_its_data_model(self) -> None:
        self.assertShownOnOneSlide(smartart(["Listen", "Imprimatura"], None), "Imprimatura")

    def test_a_drawing_id_libreoffice_left_naming_a_picture_reads_the_data_model(self) -> None:
        # LibreOffice drops the cached drawing on save but keeps the data model's dataModelExt
        # id, which the slide then relates to a picture: neither reading may parse the picture.
        parts = slide(
            text_shape("Process")
            + graphic_frame(DGM_NS, f'<dgm:relIds xmlns:dgm="{DGM_NS}" r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/>'),
            f'<Relationship Id="rId2" Type="{R_NS}/diagramData" Target="../diagrams/data1.xml"/>'
            f'<Relationship Id="rId6" Type="{R_NS}/image" Target="../media/image1.png"/>',
        )
        parts["ppt/diagrams/data1.xml"] = (
            f'<dgm:dataModel xmlns:dgm="{DGM_NS}" xmlns:a="{A_NS}"><dgm:ptLst>'
            f'<dgm:pt modelId="1"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/>{paragraph("Imprimatura")}</dgm:t></dgm:pt>'
            '</dgm:ptLst><dgm:cxnLst/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
            f'<dsp:dataModelExt xmlns:dsp="{DSP_NS}" relId="rId6" minVer="{DGM_NS}"/></a:ext></dgm:extLst></dgm:dataModel>'
        )
        parts["ppt/media/image1.png"] = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"
        document = package(parts)
        self.assertFalse(document.ppt_smartart_readings_differ())
        self.assertShownOnOneSlide(document, "Imprimatura")

    def test_text_only_one_application_draws_fails_the_rule_and_its_negation(self) -> None:
        # The data model was edited and the cached shapes were not: PowerPoint lays out the new
        # text, LibreOffice draws the old.
        document = smartart(["Listen", "Glaze"], ["Listen", "Varnish"])
        for text in ("Glaze", "Varnish"):
            with self.subTest(text=text):
                self.assertFalse(self.count(document, text, 1).passed)
                self.assertFalse(self.count(document, text, 0).passed)
        # What both draw, or neither does, is read as usual.
        self.assertShownOnOneSlide(document, "Listen")
        self.assertTrue(self.count(document, "Imprimatura", 0).passed)

    def test_a_chart_shows_its_title_and_its_drawn_axes_titles(self) -> None:
        def title(text: str) -> str:
            return f"<c:title><c:tx><c:rich><a:bodyPr/>{paragraph(text)}</c:rich></c:tx></c:title>"

        parts = slide(
            graphic_frame(C_NS, f'<c:chart xmlns:c="{C_NS}" r:id="rId2"/>'),
            f'<Relationship Id="rId2" Type="{R_NS}/chart" Target="../charts/chart1.xml"/>',
        )
        parts["ppt/charts/chart1.xml"] = (
            f'<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}"><c:chart>{title("Quarterly sales")}<c:plotArea>'
            f'<c:catAx><c:axId val="1"/><c:delete val="0"/>{title("Region")}</c:catAx>'
            f'<c:valAx><c:axId val="2"/><c:delete val="1"/>{title("Revenue")}</c:valAx>'
            "</c:plotArea></c:chart></c:chartSpace>"
        )
        document = package(parts)
        self.assertEqual(document.ppt_slide_shape_texts(1), ["Quarterly sales", "Region"])
        self.assertShownOnOneSlide(document, "Quarterly sales")
        self.assertTrue(self.count(document, "Revenue", 0).passed)

    def test_a_table_cell_a_merge_swallowed_shows_no_text(self) -> None:
        def table(flag: str, spanning: str = ' gridSpan="2"') -> OpenXmlPackage:
            def cell(text: str, attributes: str = "") -> str:
                return f"<a:tc{attributes}><a:txBody><a:bodyPr/>{paragraph(text)}</a:txBody><a:tcPr/></a:tc>"

            rows = (
                f'<a:tr h="100">{cell("Quarterly total", spanning)}{cell("Draft figure", flag)}</a:tr>'
                f'<a:tr h="100">{cell("Q1")}{cell("100")}</a:tr>'
            )
            grid = '<a:tblGrid><a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>'
            return package(slide(graphic_frame(f"{A_NS}/table", f"<a:tbl>{grid}{rows}</a:tbl>")))

        # Neither application draws the swallowed cell, and LibreOffice drops its text on save.
        merged = table(' hMerge="1"')
        self.assertEqual(merged.ppt_slide_shape_texts(1), ["Quarterly total", "Q1", "100"])
        self.assertTrue(self.count(merged, "Draft figure", 0).passed)
        self.assertFalse(self.count(merged, "Draft figure", 1).passed)
        self.assertShownOnOneSlide(table(' hMerge="0"', spanning=""), "Draft figure")
        for flag in (' hMerge="True"', ' vMerge="True"'):
            with self.subTest(flag=flag):
                for expected in (0, 1):
                    result = self.count(table(flag), "Draft figure", expected)
                    self.assertFalse(result.passed)
                    self.assertEqual(result.error_code, "unreadable")

    def test_a_table_cell_inside_a_span_is_swallowed_without_its_merge_mark(self) -> None:
        # LibreOffice merges by the anchor cell's gridSpan and rowSpan, whatever the covered cell's mark says.
        def table(anchor: str, covered: str) -> OpenXmlPackage:
            def cell(text: str, attributes: str = "") -> str:
                return f"<a:tc{attributes}><a:txBody><a:bodyPr/>{paragraph(text)}</a:txBody><a:tcPr/></a:tc>"

            rows = (
                f'<a:tr h="100">{cell("Quarterly total", anchor)}{cell("Status")}</a:tr>'
                f'<a:tr h="100">{cell("Draft figure", covered)}{cell("100")}</a:tr>'
            )
            grid = '<a:tblGrid><a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>'
            return package(slide(graphic_frame(f"{A_NS}/table", f"<a:tbl>{grid}{rows}</a:tbl>")))

        for anchor, covered in ((' rowSpan="2"', ""), (' rowSpan="2"', ' vMerge="0"'), (' rowSpan="2" gridSpan="2"', "")):
            with self.subTest(anchor=anchor, covered=covered):
                document = table(anchor, covered)
                self.assertNotIn("Draft figure", document.ppt_slide_shape_texts(1))
                self.assertTrue(self.count(document, "Draft figure", 0).passed)
                self.assertFalse(self.count(document, "Draft figure", 1).passed)
        self.assertEqual(table(' rowSpan="2" gridSpan="2"', "").ppt_slide_shape_texts(1), ["Quarterly total"])
        self.assertShownOnOneSlide(table(' gridSpan="2"', ""), "Draft figure")

    def test_a_hidden_flag_outside_the_schema_spellings_makes_the_slide_unreadable(self) -> None:
        self.assertTrue(self.count(package(slide(text_shape("Draft", hidden="1"))), "Draft", 0).passed)
        # LibreOffice draws a shape flagged ``True``; PowerPoint's schema has no such spelling.
        document = package(slide(text_shape("Draft", hidden="True")))
        for expected in (0, 1):
            with self.subTest(expected=expected):
                result = self.count(document, "Draft", expected)
                self.assertFalse(result.passed)
                self.assertEqual(result.error_code, "unreadable")


if __name__ == "__main__":
    unittest.main()
