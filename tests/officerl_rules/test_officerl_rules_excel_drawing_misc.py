from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.excel_rules import drawing_misc
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_TYPE = f"{R}/worksheet"
DRAWING_TYPE = f"{R}/drawing"
DIAGRAM_DATA_TYPE = f"{R}/diagramData"
DIAGRAM_LAYOUT_TYPE = f"{R}/diagramLayout"
THEME_TYPE = f"{R}/theme"
HYPERLINK_TYPE = f"{R}/hyperlink"
LAYOUT_ID = "urn:microsoft.com/office/officeart/2005/8/layout/"


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{kind}" Target="{target}"/>'


def relationships(entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{entries}</Relationships>'


def marker(kind: str, col: int, row: int) -> str:
    """A from or to marker, counted from zero as the file stores it."""
    return (
        f"<xdr:{kind}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{kind}>"
    )


def sp(
    text: str = "",
    *,
    fill: str = "",
    name: str = "Shape 1",
    hidden: bool = False,
    properties: str = "",
    run_properties: str = "",
    style: str = "",
) -> str:
    """One xdr:sp, with its name, fill, text and optional shape style."""
    body = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else ""
    flag = ' hidden="1"' if hidden else ""
    return (
        f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="{name}"{flag}/><xdr:cNvSpPr/></xdr:nvSpPr>'
        f"<xdr:spPr>{body}{properties}</xdr:spPr>{style}"
        f"<xdr:txBody><a:bodyPr/><a:p><a:r>{run_properties}<a:t>{text}</a:t></a:r></a:p>"
        "</xdr:txBody></xdr:sp>"
    )


def anchored(content: str, *, start: tuple[int, int] = (0, 0), end: tuple[int, int] = (2, 4)) -> str:
    """A two-cell anchor placing one object on the sheet."""
    return (
        f"<xdr:twoCellAnchor>{marker('from', *start)}{marker('to', *end)}"
        f"{content}<xdr:clientData/></xdr:twoCellAnchor>"
    )


def shape(text: str = "", *, fill: str = "", **options: object) -> str:
    """One anchored drawing shape, with the text it shows and the colour it is filled."""
    return anchored(sp(text, fill=fill, **options))


def diagram_data(nodes: tuple[str, ...]) -> str:
    """A SmartArt data part, which is where its node text lives."""
    points = "".join(
        f"<dgm:pt><dgm:t><a:p><a:r><a:t>{node}</a:t></a:r></a:p></dgm:t></dgm:pt>"
        for node in nodes
    )
    return (
        f'<dgm:dataModel xmlns:dgm="{DIAGRAM}" xmlns:a="{A}">'
        f"<dgm:ptLst>{points}</dgm:ptLst></dgm:dataModel>"
    )


def smartart_frame(*, layout: bool = False) -> str:
    """A drawing frame that explicitly owns the test diagram relationships."""
    lo = ' r:lo="rIdLayout"' if layout else ""
    return (
        "<xdr:graphicFrame><a:graphic>"
        f'<a:graphicData uri="{DIAGRAM}"><dgm:relIds r:dm="rIdData"{lo}/>'
        "</a:graphicData></a:graphic></xdr:graphicFrame>"
    )


def layout_definition(unique_id: str, title: str = "") -> str:
    """A SmartArt layout part, as Office writes it: an identifier and a title that is often empty."""
    return (
        f'<dgm:layoutDef xmlns:dgm="{DIAGRAM}" uniqueId="{unique_id}">'
        f'<dgm:title val="{title}"/></dgm:layoutDef>'
    )


def theme_part(accent1: str = "4472C4") -> str:
    """A theme part whose colour scheme gives accent1, and a formatting scheme of solid fills and lines."""
    return (
        f'<a:theme xmlns:a="{A}"><a:themeElements>'
        '<a:clrScheme name="t"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        f'<a:accent1><a:srgbClr val="{accent1}"/></a:accent1></a:clrScheme>'
        '<a:fmtScheme name="t"><a:fillStyleLst>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:gradFill><a:gsLst/></a:gradFill>'
        '</a:fillStyleLst><a:lnStyleLst>'
        '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        "</a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>"
    )


STYLES = (
    f'<styleSheet xmlns="{S}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
    '<cellXfs count="1"><xf numFmtId="0" fontId="0"/></cellXfs></styleSheet>'
)
"""A stylesheet whose default font is Calibri 11, as Excel and openpyxl write it."""


class ExcelDrawingMiscCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        *,
        drawing: str = "",
        diagram: str = "",
        sheet_name: str = "路线",
        threaded_comments: str = "",
        persons: str = "",
        layout: str = "",
        theme: str = "",
        sheet_body: str = "<sheetData/>",
        sheet_relationships: str = "",
        workbook_relationships: str = "",
        parts: dict[str, str] | None = None,
        drawing_named: bool = True,
        other_sheets: tuple[str, ...] = (),
        styles: str = STYLES,
    ) -> OpenXmlPackage:
        """A workbook whose one worksheet carries a drawing and its diagram.

        ``layout`` is a SmartArt layout part the diagram frame relates to,
        ``theme`` a theme part the workbook relates to, ``sheet_body`` what
        the worksheet holds before its drawing, and ``sheet_relationships``
        and ``workbook_relationships`` further entries of the worksheet's and
        the workbook's relationships; ``parts`` are further package parts.
        ``drawing_named`` cleared leaves the drawing related but out of the
        worksheet's ``drawing`` element. ``other_sheets`` are further, empty
        worksheets. ``styles`` is the stylesheet, Calibri 11 unless stated.
        """
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        sheet_rels = (
            relationship("rIdDrawing", DRAWING_TYPE, "../drawings/drawing1.xml")
            if drawing
            else ""
        ) + sheet_relationships
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                f'<sheet name="{sheet_name}" sheetId="1" r:id="rId1"/>'
                + "".join(
                    f'<sheet name="{name}" sheetId="{index}" r:id="rIdOther{index}"/>'
                    for index, name in enumerate(other_sheets, start=2)
                )
                + "</sheets></workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                relationships(
                    relationship("rId1", WORKSHEET_TYPE, "worksheets/sheet1.xml")
                    + relationship("rIdStyles", f"{R}/styles", "styles.xml")
                    + (relationship("rIdTheme", THEME_TYPE, "theme/theme1.xml") if theme else "")
                    + workbook_relationships
                    + "".join(
                        relationship(f"rIdOther{index}", WORKSHEET_TYPE, f"worksheets/sheet{index}.xml")
                        for index in range(2, len(other_sheets) + 2)
                    )
                ),
            )
            for index in range(2, len(other_sheets) + 2):
                archive.writestr(f"xl/worksheets/sheet{index}.xml", f'<worksheet xmlns="{S}"><sheetData/></worksheet>')
            archive.writestr("xl/styles.xml", styles)
            for member, body in (parts or {}).items():
                archive.writestr(member, body)
            if theme:
                archive.writestr("xl/theme/theme1.xml", theme)
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}">{sheet_body}'
                + ('<drawing r:id="rIdDrawing"/>' if drawing and drawing_named else "")
                + "</worksheet>",
            )
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels", relationships(sheet_rels)
            )
            if drawing:
                archive.writestr(
                    "xl/drawings/drawing1.xml",
                    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" '
                    f'xmlns:dgm="{DIAGRAM}" xmlns:r="{R}">'
                    f"{drawing}"
                    f"{smartart_frame(layout=bool(layout)) if diagram else ''}</xdr:wsDr>",
                )
                archive.writestr(
                    "xl/drawings/_rels/drawing1.xml.rels",
                    relationships(
                        (
                            relationship(
                                "rIdData", DIAGRAM_DATA_TYPE, "../diagrams/data1.xml"
                            )
                            if diagram
                            else ""
                        )
                        + (
                            relationship(
                                "rIdLayout", DIAGRAM_LAYOUT_TYPE, "../diagrams/layout1.xml"
                            )
                            if layout
                            else ""
                        )
                    ),
                )
            if diagram:
                archive.writestr("xl/diagrams/data1.xml", diagram)
            if layout:
                archive.writestr("xl/diagrams/layout1.xml", layout)
            if threaded_comments:
                archive.writestr(
                    "xl/threadedComments/threadedComment1.xml",
                    f'<ThreadedComments xmlns="{S}">{threaded_comments}</ThreadedComments>',
                )
            if persons:
                archive.writestr(
                    "xl/persons/person.xml",
                    f'<personList xmlns="{S}">{persons}</personList>',
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in drawing_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class HyperlinkRemovedTests(ExcelDrawingMiscCase):
    """``excel_hyperlink`` negated: the cells no longer carry a link."""

    LINK = (
        '<Relationship Id="rIdLink" Type="' + HYPERLINK_TYPE + '" '
        'Target="https://example.org/" TargetMode="External"/>'
    )

    def book(self, body: str, *, relationships: str = "") -> OpenXmlPackage:
        return self.workbook(sheet_name="Links", sheet_body=body, sheet_relationships=relationships)

    def removed(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "excel_hyperlink", sheet="Links", expected_present=False, **params)

    def test_a_sheet_with_no_link_left_answers_the_negation(self) -> None:
        doc = self.book('<sheetData><row r="4"><c r="B4" t="inlineStr"><is><t>Site</t></is></c></row></sheetData>')
        self.assertTrue(self.removed(doc))
        self.assertTrue(self.removed(doc, address="B4"))
        self.assertFalse(
            self.check(doc, "excel_hyperlink", sheet="Links", address="B4", expected_target="https://example.org/")
        )

    def test_a_link_left_over_the_cell_fails(self) -> None:
        body = '<sheetData/><hyperlinks><hyperlink ref="B4:B6" r:id="rIdLink"/></hyperlinks>'
        doc = self.book(body, relationships=self.LINK)
        self.assertFalse(self.removed(doc))
        self.assertFalse(self.removed(doc, address="B5"))
        self.assertTrue(self.removed(doc, address="C5"))

    def test_a_named_target_narrows_what_has_to_be_gone(self) -> None:
        body = '<sheetData/><hyperlinks><hyperlink ref="B4" r:id="rIdLink"/></hyperlinks>'
        doc = self.book(body, relationships=self.LINK)
        self.assertTrue(self.removed(doc, address="B4", expected_target="https://other.org/"))
        self.assertFalse(self.removed(doc, address="B4", expected_target="https://example.org"))

    def test_an_internal_location_is_a_link_too(self) -> None:
        body = '<sheetData/><hyperlinks><hyperlink ref="A2" location="Summary!A1"/></hyperlinks>'
        self.assertFalse(self.removed(self.book(body), address="A2"))

    def test_a_hyperlink_formula_still_links_the_cell(self) -> None:
        body = (
            '<sheetData><row r="5"><c r="B5" t="str"><f>IF(A5="","",HYPERLINK("https://example.org/","Go"))</f>'
            "<v>Go</v></c></row></sheetData>"
        )
        doc = self.book(body)
        self.assertFalse(self.removed(doc, address="B5"))
        self.assertFalse(self.removed(doc))
        self.assertTrue(self.removed(doc, address="C5"))

    def test_a_missing_sheet_or_an_unreadable_address_answers_neither_form(self) -> None:
        doc = self.book("<sheetData/>")
        self.assertFalse(self.check(doc, "excel_hyperlink", sheet="缺失", expected_present=False))
        self.assertFalse(self.removed(doc, address="not a cell"))

    def removed_from(self, doc: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> bool:
        spec = next(spec for spec in drawing_misc.RULE_SPECS if spec.name == "excel_hyperlink")
        stated = {"sheet": "Links", "expected_present": False, **params}
        rule = RuleDefinition(spec.name, stated, id="t", error_message="t")
        return spec.evaluate(doc, rule, SeedContext(seed))

    def test_given_the_seed_the_linked_cells_keep_their_text(self) -> None:
        texts = '<row r="4"><c r="B4" t="inlineStr"><is><t>Site</t></is></c><c r="C4"><v>12</v></c></row>'
        seed = self.book(
            f'<sheetData>{texts}</sheetData><hyperlinks><hyperlink ref="B4:C4" r:id="rIdLink"/></hyperlinks>',
            relationships=self.LINK,
        )
        kept = self.book(f"<sheetData>{texts.replace('<v>12</v>', '<v>12.0</v>')}</sheetData>")
        self.assertTrue(self.removed_from(kept, seed))
        self.assertTrue(self.removed_from(kept, seed, address="B4"))
        cleared = self.book('<sheetData><row r="4"><c r="C4"><v>12</v></c></row></sheetData>')
        self.assertFalse(self.removed_from(cleared, seed))
        self.assertFalse(self.removed_from(self.book("<sheetData/>"), seed, address="B4"))
        # A link the rule does not name may be cleared along with its text.
        self.assertTrue(self.removed_from(cleared, seed, address="B4", expected_target="https://other.org/"))

    def test_a_hyperlink_formula_replaced_by_its_text_keeps_the_cell(self) -> None:
        seed = self.book(
            '<sheetData><row r="5"><c r="B5" t="str"><f>HYPERLINK("https://example.org/","Go")</f>'
            "<v>Go</v></c></row></sheetData>"
        )
        text = self.book('<sheetData><row r="5"><c r="B5" t="inlineStr"><is><t>Go</t></is></c></row></sheetData>')
        self.assertTrue(self.removed_from(text, seed, address="B5"))
        self.assertFalse(self.removed_from(self.book("<sheetData/>"), seed, address="B5"))


CORE_TYPE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"


class HyperlinkAddressTests(ExcelDrawingMiscCase):
    """``excel_hyperlink`` with an ``address``: every cell of it opens the target."""

    def present(self, body: str, address: str) -> bool:
        doc = self.workbook(
            sheet_name="Links", sheet_body=body, sheet_relationships=HyperlinkRemovedTests.LINK
        )
        return self.check(
            doc, "excel_hyperlink", sheet="Links", address=address, expected_target="https://example.org/"
        )

    def test_a_link_over_a_range_reaches_each_cell_of_it(self) -> None:
        body = '<sheetData/><hyperlinks><hyperlink ref="B4:B6" r:id="rIdLink"/></hyperlinks>'
        for address, expected in (
            ("B5", True), ("$B$5", True), ("B4:B6", True), ("B4:B7", False), ("C5", False),
        ):
            with self.subTest(address=address):
                self.assertEqual(self.present(body, address), expected)

    def test_a_link_on_the_top_left_cell_of_a_merged_range_covers_the_range(self) -> None:
        body = (
            '<sheetData/><mergeCells count="1"><mergeCell ref="B4:D4"/></mergeCells>'
            '<hyperlinks><hyperlink ref="B4" r:id="rIdLink"/></hyperlinks>'
        )
        for address, expected in (("B4:D4", True), ("C4", True), ("B5", False)):
            with self.subTest(address=address):
                self.assertEqual(self.present(body, address), expected)

class DocumentPropertyTests(ExcelDrawingMiscCase):
    def book(self, properties: str, *, related: bool = True, part: str = "docProps/core.xml") -> OpenXmlPackage:
        core = (
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
            ' xmlns:dc="http://purl.org/dc/elements/1.1/">'
            f"{properties}</cp:coreProperties>"
        )
        root_relationships = relationships(
            relationship("rId1", f"{R}/officeDocument", "xl/workbook.xml")
            + (relationship("rId2", CORE_TYPE, part) if related else "")
        )
        return self.workbook(parts={part: core, "_rels/.rels": root_relationships})

    def prop(self, doc: OpenXmlPackage, name: str, text: str) -> bool:
        return self.check(doc, "excel_document_property", property=name, expected_text=text)

    PROPERTIES = (
        "<dc:title>2024 Sales Review</dc:title><dc:creator>Li Ming</dc:creator>"
        "<cp:lastModifiedBy>Zhang Wei</cp:lastModifiedBy><dc:subject>Quarterly figures</dc:subject>"
        "<cp:keywords>sales; review;Q4</cp:keywords>"
    )

    def test_each_property_is_read_from_its_own_element(self) -> None:
        doc = self.book(self.PROPERTIES)
        self.assertTrue(self.prop(doc, "title", "2024 sales review"))
        self.assertFalse(self.prop(doc, "title", "2024 Sales"))
        self.assertTrue(self.prop(doc, "author", "Li Ming"))
        self.assertFalse(self.prop(doc, "author", "Zhang Wei"))
        self.assertTrue(self.prop(doc, "subject", "Quarterly figures"))
        self.assertFalse(self.prop(doc, "comments", "Quarterly figures"))

    def test_keywords_are_compared_as_a_set(self) -> None:
        doc = self.book(self.PROPERTIES)
        self.assertTrue(self.prop(doc, "keywords", "Q4, sales, review"))
        self.assertTrue(self.prop(doc, "keywords", "sales;review;q4"))
        self.assertFalse(self.prop(doc, "keywords", "sales;review"))

    def test_keywords_libreoffice_joined_with_spaces_are_the_same_set(self) -> None:
        doc = self.book("<cp:keywords>sales review Q4</cp:keywords>")
        self.assertTrue(self.prop(doc, "keywords", "sales;review;Q4"))
        self.assertTrue(self.prop(doc, "keywords", "Q4，sales、review"))
        self.assertFalse(self.prop(doc, "keywords", "sales;review"))
        self.assertFalse(self.prop(doc, "keywords", "sales;review;Q4;2024"))

    def test_the_part_the_package_relates_to_is_read(self) -> None:
        moved = self.book(self.PROPERTIES, part="meta/core1.xml")
        self.assertTrue(self.prop(moved, "title", "2024 Sales Review"))
        orphan = self.book(self.PROPERTIES, related=False)
        self.assertFalse(self.prop(orphan, "title", "2024 Sales Review"))

    def test_an_empty_expectation_states_nothing(self) -> None:
        self.assertFalse(self.prop(self.book("<dc:title/>"), "title", ""))


IMAGE_TYPE = f"{R}/image"
PNG = b"\x89PNG\r\n\x1a\n" + b"logo"


def picture(name: str = "Picture 1", *, embed: str = "rIdImage", hidden: bool = False, descr: str = "") -> str:
    flag = ' hidden="1"' if hidden else ""
    described = f' descr="{descr}"' if descr else ""
    return (
        f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="{name}"{described}{flag}/><xdr:cNvPicPr/></xdr:nvPicPr>'
        f'<xdr:blipFill><a:blip r:embed="{embed}"/><a:stretch/></xdr:blipFill>'
        '<xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:pic>'
    )


class SeedContext:
    """What the scorer is given about the task: here only the file the submission started from."""

    result_path = None

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> None:
        return None


class SheetPictureContext:
    def __init__(self, files: dict[str, Path]) -> None:
        self.files = files
        self.result_path = None

    def find_question_file(self, name: str) -> Path | None:
        return self.files.get(name)

    def seed_document(self) -> None:
        return None


class SheetPictureTests(ExcelDrawingMiscCase):
    def book(self, drawing: str, images: dict[str, bytes] | None = None) -> OpenXmlPackage:
        images = {"rIdImage": PNG} if images is None else images
        self._count += 1
        path = self.root / f"pictures{self._count}.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="封面" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                relationships(relationship("rId1", WORKSHEET_TYPE, "worksheets/sheet1.xml")),
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>',
            )
            archive.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships(relationship("rIdDrawing", DRAWING_TYPE, "../drawings/drawing1.xml")),
            )
            archive.writestr(
                "xl/drawings/drawing1.xml",
                f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">{drawing}</xdr:wsDr>',
            )
            archive.writestr(
                "xl/drawings/_rels/drawing1.xml.rels",
                relationships(
                    "".join(
                        relationship(identifier, IMAGE_TYPE, f"../media/image{index}.png")
                        for index, identifier in enumerate(images, start=1)
                    )
                ),
            )
            for index, data in enumerate(images.values(), start=1):
                archive.writestr(f"xl/media/image{index}.png", data)
        return OpenXmlPackage(path)

    def shipped(self, data: bytes = PNG) -> SheetPictureContext:
        source = self.root / "logo.png"
        source.write_bytes(data)
        return SheetPictureContext({"logo.png": source})

    def pictures(self, doc: OpenXmlPackage, context: object = None, **params: object) -> bool:
        spec = next(spec for spec in drawing_misc.RULE_SPECS if spec.name == "excel_sheet_picture")
        rule = RuleDefinition("excel_sheet_picture", {"sheet": "封面", **params}, id="t", error_message="t")
        return spec.evaluate(doc, rule, context)

    def test_a_sheet_showing_a_picture_answers(self) -> None:
        doc = self.book(anchored(picture()))
        self.assertTrue(self.pictures(doc))
        self.assertTrue(self.pictures(doc, expected_count=1))
        self.assertFalse(self.pictures(doc, expected_count=2))
        self.assertFalse(self.pictures(doc, expected_count=0))

    def test_a_shape_is_not_a_picture_and_a_hidden_picture_is_not_shown(self) -> None:
        self.assertFalse(self.pictures(self.book(shape("Title"))))
        self.assertTrue(self.pictures(self.book(shape("Title")), expected_count=0))
        self.assertFalse(self.pictures(self.book(anchored(picture(hidden=True)))))

    def test_a_picture_inside_a_group_is_shown(self) -> None:
        group = (
            '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
            f'<xdr:grpSpPr/>{picture()}{sp("Caption")}</xdr:grpSp>'
        )
        self.assertTrue(self.pictures(self.book(anchored(group)), expected_count=1))
        hidden = group.replace('name="Group 1"', 'name="Group 1" hidden="1"')
        self.assertTrue(self.pictures(self.book(anchored(hidden)), expected_count=0))

    def test_a_picture_whose_image_is_missing_draws_nothing(self) -> None:
        self.assertFalse(self.pictures(self.book(anchored(picture(embed="rIdGone")))))

    def test_a_shipped_file_is_matched_by_its_bytes(self) -> None:
        doc = self.book(anchored(picture()) + anchored(picture(embed="rIdOther")), {"rIdImage": PNG, "rIdOther": b"other"})
        self.assertTrue(self.pictures(doc, self.shipped(), source_file="logo.png"))
        self.assertTrue(self.pictures(doc, self.shipped(), source_file="logo.png", expected_count=1))
        self.assertFalse(self.pictures(doc, self.shipped(b"changed"), source_file="logo.png"))
        self.assertTrue(self.pictures(doc, self.shipped(b"changed"), source_file="logo.png", expected_count=0))

    def test_a_shipped_file_re_encoded_on_embedding_is_matched_by_its_pixels(self) -> None:
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow is not installed")
        import io

        def encoded(color: tuple[int, int, int], kind: str, size: tuple[int, int] = (4, 3)) -> bytes:
            buffer = io.BytesIO()
            Image.new("RGB", size, color).save(buffer, format=kind)
            return buffer.getvalue()

        # openpyxl stores a shipped BMP as a PNG.
        bmp = encoded((10, 200, 30), "BMP")
        doc = self.book(anchored(picture()), {"rIdImage": encoded((10, 200, 30), "PNG")})
        self.assertTrue(self.pictures(doc, self.shipped(bmp), source_file="logo.png", expected_count=1))
        self.assertFalse(self.pictures(doc, self.shipped(encoded((10, 200, 31), "BMP")), source_file="logo.png"))
        self.assertFalse(self.pictures(doc, self.shipped(encoded((10, 200, 30), "BMP", (3, 4))), source_file="logo.png"))
        self.assertFalse(self.pictures(self.book(anchored(picture()), {"rIdImage": b"not an image"}), self.shipped(bmp), source_file="logo.png"))

    def test_without_pillow_only_the_bytes_are_compared(self) -> None:
        original = drawing_misc.PillowImage
        drawing_misc.PillowImage = None
        self.addCleanup(setattr, drawing_misc, "PillowImage", original)
        self.assertTrue(drawing_misc.same_image(PNG, PNG))
        self.assertFalse(drawing_misc.same_image(PNG, PNG + b"x"))

    def test_without_a_shipped_file_the_seed_holds_the_file(self) -> None:
        seed = self.book(anchored(picture(descr="logo.png")))
        for labels in ({"descr": "logo.png"}, {"name": "logo"}):
            with self.subTest(**labels):
                labelled = self.book(anchored(picture(**labels)), images={"rIdImage": b"other image"})
                # The submission's label is not the file, and with no seed nothing is.
                self.assertFalse(self.pictures(labelled, source_file="logo.png"))
                self.assertFalse(self.pictures(labelled, SeedContext(seed), source_file="logo.png"))
        renamed = self.book(anchored(picture(name="Picture 9")))
        self.assertTrue(self.pictures(renamed, SeedContext(seed), source_file="logo.png"))
        self.assertFalse(self.pictures(renamed, SeedContext(seed), source_file="other.png"))

    def test_a_named_file_with_no_contents_answers_no_count(self) -> None:
        """Neither shipped nor held by the seed, the file cannot be told on any picture, so not even its absence."""
        empty = self.book(shape("Title"))
        shown = self.book(anchored(picture()))
        for doc in (empty, shown):
            for context in (None, SeedContext(None), SeedContext(self.book(shape("Title"))), self.shipped(b"")):
                for count in (0, 1):
                    with self.subTest(doc=doc.filename, context=context, count=count):
                        self.assertFalse(self.pictures(doc, context, source_file="logo.png", expected_count=count))
        self.assertTrue(self.pictures(empty, self.shipped(), source_file="logo.png", expected_count=0))

    def test_a_missing_sheet_or_an_unreadable_count_answers_nothing(self) -> None:
        doc = self.book(anchored(picture()))
        spec = next(spec for spec in drawing_misc.RULE_SPECS if spec.name == "excel_sheet_picture")
        rule = RuleDefinition("excel_sheet_picture", {"sheet": "缺失", "expected_count": 0}, id="t", error_message="t")
        self.assertFalse(spec.evaluate(doc, rule, None))
        self.assertFalse(self.pictures(doc, expected_count=-1))
        self.assertFalse(self.pictures(doc, expected_count="1"))


if __name__ == "__main__":
    unittest.main()


class DrawingStartRowTests(ExcelDrawingMiscCase):
    def book(self, marker_row: str) -> OpenXmlPackage:
        return self.workbook(
            sheet_name="传承总览",
            drawing=(
                "<xdr:twoCellAnchor><xdr:from>"
                f"<xdr:col>2</xdr:col><xdr:row>{marker_row}</xdr:row>"
                f"</xdr:from>{sp('图')}</xdr:twoCellAnchor>"
            ),
        )

    def test_an_anchor_row_is_counted_from_one(self) -> None:
        book = self.book("26")
        self.assertTrue(
            self.check(book, "excel_drawing_start_row", sheet="传承总览", expected_row=27)
        )
        self.assertFalse(
            self.check(book, "excel_drawing_start_row", sheet="传承总览", expected_row=26)
        )

    def test_a_comparison_says_where_a_drawing_may_start(self) -> None:
        self.assertTrue(
            self.check(
                self.book("26"),
                "excel_drawing_start_row",
                sheet="传承总览",
                expected_row=9,
                row_comparison="greater_or_equal",
            )
        )

    def test_a_worksheet_with_no_drawing_starts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.workbook(sheet_name="传承总览"),
                "excel_drawing_start_row",
                sheet="传承总览",
                expected_row=27,
            )
        )


class DrawingPositionTests(ExcelDrawingMiscCase):
    def book(self) -> OpenXmlPackage:
        return self.workbook(
            drawing=(
                "<xdr:twoCellAnchor><xdr:from>"
                "<xdr:col>2</xdr:col><xdr:row>7</xdr:row>"
                "</xdr:from><xdr:to>"
                "<xdr:col>5</xdr:col><xdr:row>19</xdr:row>"
                f"</xdr:to>{sp('图')}</xdr:twoCellAnchor>"
            ),
            sheet_name="销售汇总",
        )

    def test_anchor_cells_are_exact(self) -> None:
        book = self.book()
        self.assertTrue(
            self.check(
                book,
                "excel_drawing_start",
                sheet="销售汇总",
                expected_cell="C8",
            )
        )
        self.assertTrue(
            self.check(
                book,
                "excel_drawing_end",
                sheet="销售汇总",
                expected_cell="F20",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_drawing_start",
                sheet="销售汇总",
                expected_cell="D9",
            )
        )
        self.assertFalse(
            self.check(
                book,
                "excel_drawing_end",
                sheet="销售汇总",
                expected_cell="G21",
            )
        )


class DrawingRelationshipTests(ExcelDrawingMiscCase):
    """A sheet shows only the drawing parts its own elements name."""

    def test_a_drawing_no_element_names_is_not_shown(self) -> None:
        # LibreOffice drops such a drawing, and everything on it, on save.
        anchor = (
            "<xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:row>7</xdr:row></xdr:from>"
            f"<xdr:to><xdr:col>5</xdr:col><xdr:row>19</xdr:row></xdr:to>{sp('图')}</xdr:twoCellAnchor>"
        )
        for named in (True, False):
            with self.subTest(named=named):
                book = self.workbook(drawing=anchor, drawing_named=named)
                self.assertEqual(
                    self.check(book, "excel_drawing_start", sheet="路线", expected_cell="C8"), named
                )

    def test_a_note_is_presented_by_the_vml_its_legacy_drawing_names(self) -> None:
        comments = (
            f'<comments xmlns="{S}"><authors><author>me</author></authors><commentList>'
            '<comment ref="A1" authorId="0"><text><t>复核</t></text></comment></commentList></comments>'
        )
        vml = (
            '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">'
            '<v:shape fillcolor="#70AD47" style="visibility:visible"><x:ClientData ObjectType="Note">'
            "<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>"
        )
        for body, shown in (('<sheetData/><legacyDrawing r:id="rIdVml"/>', True), ("<sheetData/>", False)):
            with self.subTest(body=body):
                book = self.workbook(
                    sheet_body=body,
                    sheet_relationships=relationship("rIdComments", f"{R}/comments", "../comments1.xml")
                    + relationship("rIdVml", f"{R}/vmlDrawing", "../drawings/vmlDrawing1.vml"),
                    parts={"xl/comments1.xml": comments, "xl/drawings/vmlDrawing1.vml": vml},
                )
                self.assertTrue(self.check(book, "excel_note", sheet="路线", expected_text="复核"))
                self.assertEqual(
                    self.check(book, "excel_note", sheet="路线", expected_text="复核", expected_color="70AD47"),
                    shown,
                )

    def test_a_note_is_shown_when_excel_and_libreoffice_both_show_it(self) -> None:
        """Excel reads x:Visible, LibreOffice the style's visibility; both write the two in step."""
        comments = (
            f'<comments xmlns="{S}"><authors><author>me</author></authors><commentList>'
            '<comment ref="A1" authorId="0"><text><t>复核</t></text></comment></commentList></comments>'
        )
        for style, visible, answer in (
            ("position:absolute;visibility:visible", "<x:Visible/>", True),
            ("position:absolute", "<x:Visible/>", True),
            ("position:absolute; visibility: hidden", "", False),
            ("position:absolute;visibility:visible", "", None),
            ("position:absolute;visibility:hidden", "<x:Visible/>", None),
        ):
            with self.subTest(style=style, visible=visible):
                vml = (
                    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">'
                    f'<v:shape fillcolor="#70AD47" style="{style}"><x:ClientData ObjectType="Note">'
                    f"<x:Row>0</x:Row><x:Column>0</x:Column>{visible}</x:ClientData></v:shape></xml>"
                )
                book = self.workbook(
                    sheet_body='<sheetData/><legacyDrawing r:id="rIdVml"/>',
                    sheet_relationships=relationship("rIdComments", f"{R}/comments", "../comments1.xml")
                    + relationship("rIdVml", f"{R}/vmlDrawing", "../drawings/vmlDrawing1.vml"),
                    parts={"xl/comments1.xml": comments, "xl/drawings/vmlDrawing1.vml": vml},
                )
                for expected in (True, False):
                    self.assertEqual(
                        self.check(book, "excel_note", sheet="路线", expected_text="复核", expected_visible=expected),
                        answer is expected,
                    )

    def test_a_note_says_only_what_its_text_holds(self) -> None:
        # LibreOffice writes the note box's anchor numbers into the comment after its text.
        comments = (
            f'<comments xmlns="{S}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            f'xmlns:xdr="{XDR}"><authors><author>me</author></authors><commentList>'
            '<comment ref="B4" authorId="0"><text><r><rPr><sz val="10"/></rPr><t>Please check</t></r></text>'
            '<mc:AlternateContent><mc:Choice Requires="v2"><commentPr><anchor><xdr:from><xdr:col>1</xdr:col>'
            "<xdr:colOff>15</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>2</xdr:rowOff></xdr:from></anchor>"
            "</commentPr></mc:Choice><mc:Fallback/></mc:AlternateContent></comment></commentList></comments>"
        )
        book = self.workbook(
            sheet_relationships=relationship("rIdComments", f"{R}/comments", "../comments1.xml"),
            parts={"xl/comments1.xml": comments},
        )
        for text, answer in (("Please check", True), ("Please check1150", False)):
            with self.subTest(text=text):
                self.assertEqual(
                    self.check(book, "excel_note", sheet="路线", address="B4", expected_text=text), answer
                )


class DrawingAnchorSelectionTests(ExcelDrawingMiscCase):
    """A task moving one object is answered by that object, not by another one."""

    def book(self) -> OpenXmlPackage:
        chart = anchored(sp(name="Chart 1", fill="4472C4"), start=(1, 23), end=(7, 38))
        panel = anchored(sp("说明", name="Policy panel"), start=(3, 4), end=(7, 19))
        hidden = anchored(sp(name="Old chart", hidden=True), start=(3, 4), end=(7, 19))
        return self.workbook(drawing=chart + panel + hidden, sheet_name="看板")

    def test_the_named_object_answers(self) -> None:
        doc = self.book()
        named = dict(sheet="看板", shape_name="Chart 1")
        self.assertFalse(self.check(doc, "excel_drawing_start", expected_cell="D5", **named))
        self.assertFalse(self.check(doc, "excel_drawing_end", expected_cell="H20", **named))
        self.assertFalse(self.check(doc, "excel_drawing_start_row", expected_row=5, **named))
        self.assertTrue(self.check(doc, "excel_drawing_start", expected_cell="B24", **named))
        self.assertTrue(
            self.check(doc, "excel_drawing_start", sheet="看板", expected_cell="D5")
        )

    def test_an_object_excel_wraps_for_older_readers_is_placed(self) -> None:
        # How Excel anchors a chartEx chart (a waterfall, a histogram): the frame in mc:Choice,
        # a placeholder shape in mc:Fallback.
        frame = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="cx1"><xdr:graphicFrame><xdr:nvGraphicFramePr>'
            '<xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            "</xdr:graphicFrame></mc:Choice>"
            f"<mc:Fallback>{sp('This chart is not available', name='')}</mc:Fallback></mc:AlternateContent>"
        )
        doc = self.workbook(drawing=anchored(frame, start=(2, 1), end=(9, 15)), sheet_name="看板")
        named = dict(sheet="看板", shape_name="Chart 1")
        self.assertTrue(self.check(doc, "excel_drawing_start", expected_cell="C2", **named))
        self.assertTrue(self.check(doc, "excel_drawing_end", expected_cell="J16", **named))
        self.assertTrue(self.check(doc, "excel_drawing_start_row", expected_row=2, **named))
        self.assertFalse(self.check(doc, "excel_drawing_start", expected_cell="D2", **named))

    def test_a_hidden_object_is_not_placed(self) -> None:
        doc = self.book()
        self.assertFalse(
            self.check(
                doc, "excel_drawing_start", sheet="看板",
                expected_cell="D5", shape_name="Old chart",
            )
        )


class OneCellAnchorTests(ExcelDrawingMiscCase):
    """openpyxl anchors every chart and picture at one cell and states its size."""

    def book(self, sheet_body: str, anchor: str) -> OpenXmlPackage:
        return self.workbook(drawing=anchor, sheet_name="看板", sheet_body=sheet_body)

    def one_cell(self, col: int, row: int, cx: int, cy: int) -> str:
        return (
            f"<xdr:oneCellAnchor>{marker('from', col, row)}"
            f'<xdr:ext cx="{cx}" cy="{cy}"/>{sp(name="Chart 1", fill="4472C4")}<xdr:clientData/>'
            "</xdr:oneCellAnchor>"
        )

    def test_the_end_cell_is_laid_out_from_the_size(self) -> None:
        """A 15 cm by 7.5 cm chart placed at D2 on default columns ends in L16."""
        doc = self.book(
            '<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><sheetData/>',
            self.one_cell(3, 1, 5400000, 2700000),
        )
        self.assertTrue(self.check(doc, "excel_drawing_start", sheet="看板", expected_cell="D2"))
        self.assertTrue(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="L16"))
        self.assertFalse(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="K16"))

    def test_column_widths_and_row_heights_move_the_end_cell(self) -> None:
        """Columns D:L widened to 20.71 characters and row 3 hidden.

        Excel draws such a column 145 px wide and LibreOffice 2299 twips
        (1459865 EMU). Three of LibreOffice's columns and 30 px more reach
        into G in both; two pixels under two rows' height from row 2 ends in
        row 4, because the hidden row 3 takes no room. Three of Excel's
        columns and 5 px more reach into G in Excel but stay in F in
        LibreOffice, so the chart ends in neither.
        """
        body = (
            '<sheetFormatPr defaultRowHeight="15"/>'
            '<cols><col min="4" max="12" width="20.7109375" customWidth="1"/></cols>'
            '<sheetData><row r="3" hidden="1"/></sheetData>'
        )
        height = 190500 * 2 - 2 * 9525
        doc = self.book(body, self.one_cell(3, 1, 1459865 * 3 + 30 * 9525, height))
        self.assertTrue(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="G4"))
        doc = self.book(body, self.one_cell(3, 1, (145 * 3 + 5) * 9525, height))
        for cell in ("F4", "G4"):
            self.assertFalse(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell=cell))

    def test_a_listed_row_keeps_the_default_height_on_a_sheet_hiding_unlisted_rows(self) -> None:
        """Rows 1 to 5 are listed with no height of their own under ``zeroHeight``.

        They are drawn at the default 15 pt, so two pixels under two rows'
        height from row 2 ends in row 3.
        """
        body = (
            '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData>'
            + "".join(f'<row r="{number}"/>' for number in range(1, 6))
            + "</sheetData>"
        )
        doc = self.book(body, self.one_cell(3, 1, 10, 190500 * 2 - 2 * 9525))
        self.assertTrue(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="D3"))
        self.assertFalse(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="D6"))

    def test_an_absolute_anchor_is_laid_out_from_the_sheets_corner(self) -> None:
        anchor = (
            '<xdr:absoluteAnchor><xdr:pos x="1219200" y="381000"/>'
            f'<xdr:ext cx="1219200" cy="381000"/>{sp(name="Chart 1", fill="4472C4")}<xdr:clientData/>'
            "</xdr:absoluteAnchor>"
        )
        doc = self.book("<sheetData/>", anchor)
        self.assertTrue(self.check(doc, "excel_drawing_start", sheet="看板", expected_cell="C3"))
        self.assertTrue(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="E5"))


def offset_marker(kind: str, col: int, col_off: int, row: int, row_off: int) -> str:
    """A from or to marker with offsets into its cell, in EMUs."""
    return (
        f"<xdr:{kind}><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>"
        f"<xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></xdr:{kind}>"
    )


def sized_object(kind: str, name: str, size: tuple[int, int]) -> str:
    """One drawing object of ``kind`` stating the size it is drawn at, the way LibreOffice saves it."""
    extent = f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{size[0]}" cy="{size[1]}"/></a:xfrm>'
    if kind == "frame":
        return (
            f'<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="{name}"/>'
            f"<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>{extent.replace('a:xfrm', 'xdr:xfrm')}"
            "<a:graphic/></xdr:graphicFrame>"
        )
    if kind == "picture":
        return picture(name).replace('<xdr:spPr><a:prstGeom prst="rect"/>', f'<xdr:spPr>{extent}<a:prstGeom prst="rect"/>')
    if kind == "connector":
        return (
            f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="{name}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>'
            f'<xdr:spPr>{extent}<a:prstGeom prst="line"/><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
            "</xdr:spPr></xdr:cxnSp>"
        )
    if kind == "group":
        return (
            f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="{name}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
            f"<xdr:grpSpPr>{extent}</xdr:grpSpPr>{sp(name='Inner', fill='4472C4', properties=extent)}</xdr:grpSp>"
        )
    return sp(name=name, fill="4472C4", properties=extent)


class SizedTwoCellAnchorTests(ExcelDrawingMiscCase):
    """LibreOffice draws a two-cell anchor marked oneCell or absolute at its object's stated size.

    Excel draws it to its ``to`` marker, so the object ends where it does only
    when that size, laid out from the ``from`` marker over LibreOffice's
    columns, ends in the marker's cell. Default columns are 64 px (609600
    EMU) to Excel and 963 twips (611505 EMU) to LibreOffice; rows are 15 pt
    (190500 EMU) to both.
    """

    BODY = '<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><sheetData/>'
    COLUMN = 611505
    ROW = 190500

    def book(
        self,
        end: tuple[int, int],
        size: tuple[int, int],
        *,
        edit: str = "oneCell",
        kind: str = "picture",
        body: str = BODY,
        start: str = marker("from", 3, 1),
        end_marker: str = "",
    ) -> OpenXmlPackage:
        anchor = (
            f'<xdr:twoCellAnchor editAs="{edit}">{start}{end_marker or marker("to", *end)}'
            f"{sized_object(kind, 'Chart 1', size)}<xdr:clientData/></xdr:twoCellAnchor>"
        )
        return self.workbook(drawing=anchor, sheet_name="看板", sheet_body=body)

    def ends_at(self, doc: OpenXmlPackage, cell: str) -> bool:
        return self.check(doc, "excel_drawing_end", sheet="看板", expected_cell=cell)

    def test_a_stated_height_the_markers_disagree_with_ends_nowhere(self) -> None:
        # D2 to L16 is 14 rows; the object states the 10 rows it had before.
        for kind in ("picture", "frame"):
            with self.subTest(kind=kind):
                moved = self.book((11, 15), (8 * self.COLUMN, 10 * self.ROW), kind=kind)
                self.assertFalse(self.ends_at(moved, "L16"))
                self.assertFalse(self.ends_at(moved, "L12"))
                kept = self.book((11, 15), (8 * self.COLUMN, 14 * self.ROW), kind=kind)
                self.assertTrue(self.ends_at(kept, "L16"))

    def test_an_anchor_drawn_to_its_markers_by_both_is_read_off_them(self) -> None:
        self.assertTrue(self.ends_at(self.book((11, 15), (8 * self.COLUMN, 10 * self.ROW), edit="twoCell"), "L16"))

    def test_the_end_marker_has_to_meet_the_stated_width_over_libreoffices_columns(self) -> None:
        saved = self.book((11, 15), (8 * self.COLUMN, 14 * self.ROW))
        self.assertTrue(self.ends_at(saved, "L16"))
        # Moving only the end marker resizes the object for Excel alone.
        stretched = self.book((14, 15), (8 * self.COLUMN, 14 * self.ROW))
        self.assertFalse(self.ends_at(stretched, "O16"))
        self.assertFalse(self.ends_at(stretched, "L16"))
        resized = self.book((14, 15), (11 * self.COLUMN, 14 * self.ROW))
        self.assertTrue(self.ends_at(resized, "O16"))
        # Eight of Excel's narrower columns stop 1.6 px short of L in LibreOffice: the
        # corner Excel puts where K and L meet is in K alone.
        narrow = self.book((11, 15), (8 * 609600, 14 * self.ROW))
        self.assertTrue(self.ends_at(narrow, "K16"))
        self.assertFalse(self.ends_at(narrow, "L16"))

    def test_a_shape_connector_or_group_states_its_size_too(self) -> None:
        for kind in ("shape", "connector", "group"):
            with self.subTest(kind=kind):
                kept = self.book((11, 15), (8 * self.COLUMN, 14 * self.ROW), kind=kind)
                self.assertTrue(self.ends_at(kept, "L16"))
                stretched = self.book((14, 19), (8 * self.COLUMN, 14 * self.ROW), kind=kind)
                self.assertFalse(self.ends_at(stretched, "O20"))
                self.assertFalse(self.ends_at(stretched, "L16"))

    def test_a_libreoffice_move_over_wide_columns_ends_where_it_was_dropped(self) -> None:
        """A LibreOffice save of a chart, moved without resizing so it ends in N24.

        LibreOffice draws the 13-character columns F:J 1443 twips wide where
        Excel draws them 91 px, so the markers of the chart it moved span more
        of Excel's columns than its stated width does; both still end it in
        N24. The chart before the move states markers ending in I17 that
        LibreOffice, laying its width out, ends in K17: it ends nowhere.
        """
        rows = "".join(
            f'<row r="{number}" ht="{height}" customHeight="1"/>'
            for number, height in [(1, 30), (2, 24), *((n, 21.75) for n in range(3, 6)), *((n, 33.75) for n in range(6, 11)), *((n, 21.75) for n in range(11, 29))]
        )
        body = (
            '<sheetFormatPr defaultColWidth="8.5390625" defaultRowHeight="15"/><cols>'
            '<col min="1" max="1" width="20" customWidth="1"/><col min="2" max="4" width="22" customWidth="1"/>'
            '<col min="5" max="5" width="3" customWidth="1"/><col min="6" max="10" width="13" customWidth="1"/>'
            '<col min="11" max="11" width="3" customWidth="1"/><col min="12" max="14" width="16" customWidth="1"/>'
            f"</cols><sheetData>{rows}</sheetData>"
        )
        moved = self.book(
            (0, 0),
            (4621320, 4627800),
            kind="frame",
            body=body,
            start=offset_marker("from", 8, 242280, 7, 387360),
            end_marker=offset_marker("to", 13, 563760, 23, 138240),
        )
        self.assertTrue(self.ends_at(moved, "N24"))
        self.assertTrue(self.check(moved, "excel_drawing_start", sheet="看板", expected_cell="I8"))
        before = self.book(
            (0, 0),
            (4621680, 4628160),
            kind="frame",
            body=body,
            start=offset_marker("from", 5, 0, 3, 0),
            end_marker=offset_marker("to", 8, 1154520, 16, 275040),
        )
        for cell in ("I17", "J17", "K17", "J18"):
            self.assertFalse(self.ends_at(before, cell))


class LibreOfficeGridTests(ExcelDrawingMiscCase):
    """LibreOffice measures a column width in digits of the workbook's default font as it draws it."""

    def styled(self, styles: str) -> OpenXmlPackage:
        return self.workbook(styles=styles)

    def test_the_digit_width_follows_the_default_font(self) -> None:
        for font, twips in (
            ('<sz val="11"/><name val="Calibri"/>', 111),
            ('<sz val="10"/><name val="Calibri"/>', 101),
            ('<sz val="10"/><name val="Arial"/>', 111),
            ('<sz val="12"/><name val="Arial"/>', 133),
            ('<sz val="12"/><name val="Times New Roman"/>', 120),
            ('<sz val="11"/><name val="Aptos Narrow"/>', 126),
            ('<sz val="11"/>', 122),
            ('<name val="Calibri"/>', 111),
        ):
            with self.subTest(font=font):
                doc = self.styled(f'<styleSheet xmlns="{S}"><fonts count="1"><font>{font}</font></fonts></styleSheet>')
                self.assertEqual(drawing_misc.libreoffice_digit_twips(doc), twips)

    def test_the_normal_style_names_the_default_font(self) -> None:
        fonts = '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="12"/><name val="Arial"/></font></fonts>'
        styles = '<cellStyleXfs count="2"><xf fontId="0"/><xf fontId="1"/></cellStyleXfs>'
        named = f'{styles}<cellStyles count="1"><cellStyle name="Normal" xfId="1" builtinId="0"/></cellStyles>'
        self.assertEqual(drawing_misc.libreoffice_digit_twips(self.styled(f'<styleSheet xmlns="{S}">{fonts}{named}</styleSheet>')), 133)
        # Without a Normal style the first font is the default one.
        self.assertEqual(drawing_misc.libreoffice_digit_twips(self.styled(f'<styleSheet xmlns="{S}">{fonts}{styles}</styleSheet>')), 111)
        self.assertAlmostEqual(drawing_misc.libreoffice_digit_twips(self.styled(f'<styleSheet xmlns="{S}"/>')), 113.386, places=3)

    def test_columns_are_laid_out_in_whole_twips(self) -> None:
        def grid(body: str) -> drawing_misc.SheetGrid:
            from xml.etree import ElementTree

            return drawing_misc.SheetGrid(ElementTree.fromstring(f'<worksheet xmlns="{S}">{body}</worksheet>'), 111)

        widths = grid('<sheetFormatPr baseColWidth="8"/><cols><col min="1" max="1" width="13"/><col min="2" max="2" width="12.5"/></cols>')
        self.assertEqual((widths.columns[0], widths.columns[1], widths.default_column), (1443 * 635, 1388 * 635, 963 * 635))
        self.assertEqual(grid('<sheetFormatPr defaultColWidth="8.5390625"/>').default_column, 948 * 635)
        self.assertEqual(grid("<sheetData/>").default_column, 944 * 635)
        self.assertEqual(grid("<sheetData/>").default_row, 256 * 635)


class DrawingSeedGuardTests(ExcelDrawingMiscCase):
    """An object added beside the one a rule speaks about does not answer in its place."""

    def chart(self, name: str = "Chart 1", *, start=(5, 3), end=(8, 16), hidden: bool = False) -> str:
        return anchored(sp("Learning Balance", name=name, hidden=hidden), start=start, end=end)

    def copy(self, name: str = "Chart 1") -> str:
        """A copy of the chart one pixel square, its corner in N24."""
        return (
            f"<xdr:twoCellAnchor>{marker('from', 13, 23)}{offset_marker('to', 13, 9525, 23, 9525)}"
            f"{sp('Learning Balance', name=name)}<xdr:clientData/></xdr:twoCellAnchor>"
        )

    def answers(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        with seed_in_view(lambda: seed):
            return self.check(doc, name, sheet="看板", **params)

    def test_a_copy_under_the_name_does_not_answer(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        for drawing in (
            self.chart() + self.copy(),
            self.chart("Chart 9") + self.copy(),
            self.chart(hidden=True) + self.copy(),
        ):
            with self.subTest(drawing=drawing):
                doc = self.workbook(drawing=drawing, sheet_name="看板")
                for named in ({"shape_name": "Chart 1"}, {}):
                    self.assertTrue(self.answers(doc, None, "excel_drawing_end", expected_cell="N24", **named))
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24", **named))
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_start", expected_cell="N24", **named))
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_start_row", expected_row=24, **named))

    def test_the_original_moved_answers(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        for name in ("Chart 1", "Chart 9"):
            with self.subTest(name=name):
                doc = self.workbook(drawing=self.chart(name, start=(10, 10), end=(13, 23)), sheet_name="看板")
                self.assertTrue(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24"))
                self.assertEqual(
                    self.answers(doc, seed, "excel_drawing_end", expected_cell="N24", shape_name="Chart 1"),
                    name == "Chart 1",
                )

    def test_another_object_added_unsettles_a_rule_naming_none(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        moved = self.chart(start=(10, 10), end=(13, 23))
        panel = anchored(sp("说明", name="Panel"), start=(0, 30), end=(3, 40))
        doc = self.workbook(drawing=moved + panel, sheet_name="看板")
        self.assertFalse(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24"))
        self.assertTrue(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24", shape_name="Chart 1"))

    def test_an_object_the_seed_did_not_have_is_read(self) -> None:
        empty = self.workbook(sheet_name="看板")
        doc = self.workbook(drawing=self.chart(start=(10, 10), end=(13, 23)), sheet_name="看板")
        self.assertTrue(self.answers(doc, empty, "excel_drawing_end", expected_cell="N24"))
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        added = self.workbook(drawing=self.chart() + self.chart("Picture 2", start=(10, 10), end=(13, 23)), sheet_name="看板")
        self.assertTrue(self.answers(added, seed, "excel_drawing_end", expected_cell="N24", shape_name="Picture 2"))


def transformed(width: int, height: int, x: int = 0, y: int = 0) -> str:
    """A shape's transform: where it is drawn in its group's child coordinates."""
    return f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>'


INVISIBLE = "<a:noFill/><a:ln><a:noFill/></a:ln>"
"""Shape properties painting neither a fill nor an outline."""


class DrawingSeedObjectTests(ExcelDrawingMiscCase):
    """Where the seed held the object a rule asks about, only that object kept answers."""

    COLUMN = 609600
    ROW = 190500

    def chart(self, name: str = "Chart 1", *, start=(5, 3), end=(8, 16)) -> str:
        return anchored(sp("Learning Balance", name=name, fill="4472C4"), start=start, end=end)

    def answers(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        with seed_in_view(lambda: seed):
            return self.check(doc, name, sheet="看板", **params)

    def group(self, members: str, *, start=(5, 3), end=(14, 24), name: str = "Group 6") -> str:
        """A group anchored from ``start`` to ``end`` whose child coordinates are the sheet's EMUs from its corner."""
        width, height = (end[0] - start[0]) * self.COLUMN, (end[1] - start[1]) * self.ROW
        frame = (
            f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{width}" cy="{height}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{width}" cy="{height}"/></a:xfrm>'
        )
        content = (
            f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="6" name="{name}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
            f"<xdr:grpSpPr>{frame}</xdr:grpSpPr>{members}</xdr:grpSp>"
        )
        return anchored(content, start=start, end=end)

    def grouped_chart(self) -> str:
        """The chart as a group member, drawn over the three columns and thirteen rows it covered alone."""
        return sp("Learning Balance", name="Chart 1", fill="4472C4", properties=transformed(3 * self.COLUMN, 13 * self.ROW))

    def test_another_object_in_the_seed_objects_stead_does_not_answer(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        for drawing in (
            anchored(picture("Picture 2"), start=(10, 10), end=(13, 23)),
            anchored(sp(name="Chart 1", fill="FF0000"), start=(10, 10), end=(13, 23)),
            anchored(sp("Notes", name="Chart 1", fill="FF0000"), start=(10, 10), end=(13, 23)),
        ):
            with self.subTest(drawing=drawing):
                doc = self.workbook(drawing=drawing, sheet_name="看板")
                for named in ({"shape_name": "Chart 1"}, {}):
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24", **named))
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_start", expected_cell="K11", **named))
                    self.assertFalse(self.answers(doc, seed, "excel_drawing_start_row", expected_row=11, **named))
                self.assertTrue(self.answers(doc, None, "excel_drawing_end", expected_cell="N24"))
        moved = self.workbook(drawing=self.chart(start=(10, 10), end=(13, 23)), sheet_name="看板")
        self.assertTrue(self.answers(moved, seed, "excel_drawing_end", expected_cell="N24", shape_name="Chart 1"))

    def test_a_shape_saying_nothing_is_known_by_its_outline(self) -> None:
        arrow = '<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>'
        seed = self.workbook(drawing=anchored(sp(fill="4472C4", properties=arrow)), sheet_name="看板")
        moved = self.workbook(
            drawing=anchored(sp(fill="4472C4", properties=arrow), start=(10, 10), end=(13, 23)), sheet_name="看板"
        )
        self.assertTrue(self.answers(moved, seed, "excel_drawing_end", expected_cell="N24"))
        box = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        other = self.workbook(
            drawing=anchored(sp(fill="4472C4", properties=box), start=(10, 10), end=(13, 23)), sheet_name="看板"
        )
        self.assertFalse(self.answers(other, seed, "excel_drawing_end", expected_cell="N24"))

    def test_a_group_is_read_where_its_members_are_drawn(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        ghost = sp(name="Rectangle 5", properties=transformed(self.COLUMN, self.ROW, 8 * self.COLUMN, 20 * self.ROW) + INVISIBLE)
        decoy = self.workbook(drawing=self.group(self.grouped_chart() + ghost), sheet_name="看板")
        for seeded in (seed, None):
            with self.subTest(seeded=seeded is not None):
                self.assertFalse(self.answers(decoy, seeded, "excel_drawing_end", expected_cell="N24"))
                self.assertTrue(self.answers(decoy, seeded, "excel_drawing_end", expected_cell="H16"))
                self.assertTrue(self.answers(decoy, seeded, "excel_drawing_start", expected_cell="F4"))
        # A member drawing something the seed did not have is no seed object kept.
        dot = sp(name="Rectangle 5", fill="FF0000", properties=transformed(self.COLUMN, self.ROW, 8 * self.COLUMN, 20 * self.ROW))
        dotted = self.workbook(drawing=self.group(self.grouped_chart() + dot), sheet_name="看板")
        self.assertTrue(self.answers(dotted, None, "excel_drawing_end", expected_cell="N24"))
        self.assertFalse(self.answers(dotted, seed, "excel_drawing_end", expected_cell="N24"))
        self.assertTrue(self.answers(dotted, seed, "excel_drawing_end", expected_cell="H16"))
        # The group moved takes the chart along.
        moved = self.workbook(drawing=self.group(self.grouped_chart() + dot, start=(10, 10), end=(19, 31)), sheet_name="看板")
        self.assertTrue(self.answers(moved, seed, "excel_drawing_end", expected_cell="N24"))
        self.assertTrue(self.answers(moved, seed, "excel_drawing_start_row", expected_row=11))

    def test_text_nobody_sees_does_not_make_the_original_another_object(self) -> None:
        seed = self.workbook(drawing=self.chart(), sheet_name="看板")
        unseen = (
            '<a:rPr><a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000001}">'
            f'<x:t xmlns:x="urn:example:notes">{"q" * 400}</x:t></a:ext></a:extLst></a:rPr>'
        )
        renamed = anchored(
            sp("Learning Balance", name="Chart 9", fill="4472C4").replace(
                "<a:r><a:t>Learning Balance</a:t></a:r>",
                f"<a:r><a:t>Learning </a:t></a:r><a:r>{unseen}<a:t>Balance</a:t></a:r>",
            ),
            start=(5, 3),
            end=(8, 16),
        )
        copy = (
            f"<xdr:twoCellAnchor>{marker('from', 13, 23)}{offset_marker('to', 13, 9525, 23, 9525)}"
            f"{sp('Learning Balance', name='Chart 1', fill='4472C4')}<xdr:clientData/></xdr:twoCellAnchor>"
        )
        doc = self.workbook(drawing=renamed + copy, sheet_name="看板")
        self.assertFalse(self.answers(doc, seed, "excel_drawing_end", expected_cell="N24", shape_name="Chart 1"))
        self.assertFalse(self.answers(doc, seed, "excel_drawing_start_row", expected_row=24, shape_name="Chart 1"))

    def test_an_object_drawing_nothing_does_not_answer(self) -> None:
        for content, drawn in (
            (sp(), False),
            (sp(properties=INVISIBLE, fill=""), False),
            (sp(fill="4472C4"), True),
            (sp("说明"), True),
            (sp("说明", run_properties='<a:rPr sz="100"/>'), False),
            (sp("说明", run_properties='<a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'), False),
            (sp("说明", fill="4472C4", run_properties='<a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'), True),
            (sp(fill="4472C4").replace('<a:srgbClr val="4472C4"/>', '<a:srgbClr val="4472C4"><a:alpha val="0"/></a:srgbClr>'), False),
            (sp(style='<xdr:style><a:lnRef idx="2"/><a:fillRef idx="1"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></xdr:style>'), True),
            (sp(style='<xdr:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></xdr:style>'), False),
        ):
            with self.subTest(content=content):
                doc = self.workbook(drawing=anchored(content, start=(10, 10), end=(13, 23)), sheet_name="看板")
                self.assertEqual(self.answers(doc, None, "excel_drawing_end", expected_cell="N24"), drawn)


class LibreOfficeRowFitTests(ExcelDrawingMiscCase):
    """LibreOffice fits a row stating no height of its own to its content when it opens the file."""

    STYLES = (
        f'<styleSheet xmlns="{S}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><sz val="16"/><name val="Calibri"/></font></fonts>'
        '<cellXfs count="3"><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="1"/>'
        '<xf numFmtId="0" fontId="0"><alignment wrapText="1"/></xf></cellXfs></styleSheet>'
    )

    def book(self, row: str) -> OpenXmlPackage:
        """A 15 x 7.5 cm chart placed at D10, as openpyxl anchors it, over a sheet whose row 12 is ``row``."""
        anchor = (
            f"<xdr:oneCellAnchor>{marker('from', 3, 9)}"
            f'<xdr:ext cx="5400000" cy="2700000"/>{sp(name="Chart 1", fill="4472C4")}<xdr:clientData/>'
            "</xdr:oneCellAnchor>"
        )
        body = f'<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><sheetData>{row}</sheetData>'
        return self.workbook(drawing=anchor, sheet_name="看板", sheet_body=body, styles=self.STYLES)

    def ends(self, doc: OpenXmlPackage) -> set[str]:
        return {
            cell
            for cell in ("L23", "L24", "L25", "M24")
            if self.check(doc, "excel_drawing_end", sheet="看板", expected_cell=cell)
        }

    def test_a_row_of_a_larger_font_stating_no_height_ends_the_chart_nowhere(self) -> None:
        for cells in ('<c r="A12" s="1" t="inlineStr"><is><t>note</t></is></c>', '<c r="A12" s="1"/>'):
            with self.subTest(cells=cells):
                self.assertEqual(self.ends(self.book(f'<row r="12">{cells}</row>')), set())
        wrapped = '<row r="12"><c r="A12" s="2" t="inlineStr"><is><t>a long note</t></is></c></row>'
        self.assertEqual(self.ends(self.book(wrapped)), set())
        styled = '<row r="12" s="1" customFormat="1"/>'
        self.assertEqual(self.ends(self.book(styled)), set())
        self.assertEqual(self.ends(self.book('<row r="9"><c r="A9" s="1"/></row>')), {"L24"})

    def test_a_row_stating_its_height_is_drawn_at_it(self) -> None:
        # The height an application fitted the row to when it saved it; 5.25 pt more ends the chart a row higher.
        big = '<c r="A12" s="1" t="inlineStr"><is><t>note</t></is></c>'
        self.assertEqual(self.ends(self.book(f'<row r="12" ht="20.25">{big}</row>')), {"L23"})
        self.assertEqual(self.ends(self.book(f'<row r="12" ht="15" customHeight="1">{big}</row>')), {"L24"})
        self.assertEqual(self.ends(self.book('<row r="12"><c r="A12" t="inlineStr"><is><t>note</t></is></c></row>')), {"L24"})

    def test_a_height_a_row_of_the_default_font_states_without_custom_height_is_refitted(self) -> None:
        """Excel draws row 12 40 pt tall and ends the chart in L22; LibreOffice refits it to 15 pt and ends it in L24."""
        doc = self.book('<row r="12" ht="40"><c r="A12" t="inlineStr"><is><t>note</t></is></c></row>')
        self.assertEqual(self.ends(doc), set())
        self.assertFalse(self.check(doc, "excel_drawing_end", sheet="看板", expected_cell="L22"))
        excel, libreoffice = drawing_misc.sheet_grids(doc, "xl/worksheets/sheet1.xml")
        self.assertEqual((excel.rows[11], libreoffice.rows[11]), (40 * 12700, 15 * 12700))


CONNECTIONS_TYPE = f"{R}/connections"


class GridlineCornerTests(ExcelDrawingMiscCase):
    """A corner on a gridline is read the same however the marker spells the point."""

    BODY = (
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<cols><col min="6" max="6" width="10" customWidth="1"/></cols><sheetData/>'
    )

    def book(self, to: tuple[int, int, int, int]) -> OpenXmlPackage:
        col, col_off, row, row_off = to
        anchor = (
            f"<xdr:twoCellAnchor>{marker('from', 2, 3)}<xdr:to><xdr:col>{col}</xdr:col>"
            f"<xdr:colOff>{col_off}</xdr:colOff><xdr:row>{row}</xdr:row>"
            f"<xdr:rowOff>{row_off}</xdr:rowOff></xdr:to>{sp(name='Chart 1', fill='4472C4')}"
            "<xdr:clientData/></xdr:twoCellAnchor>"
        )
        return self.workbook(drawing=anchor, sheet_name="排班", sheet_body=self.BODY)

    def ends(self, doc: OpenXmlPackage) -> set[str]:
        return {
            cell
            for cell in ("E14", "F15", "F16", "G15", "G16", "H17")
            if self.check(doc, "excel_drawing_end", sheet="排班", expected_cell=cell)
        }

    def test_libreoffice_writes_a_gridline_as_the_far_edge_of_the_cell_before(self) -> None:
        """Column F is 10 characters: 70 px (666750 EMU) to Excel, 1110 twips (704850 EMU) to LibreOffice.

        Row 15 is 15 pt (190500 EMU) to both. LibreOffice rounds positions
        to hundredths of a millimetre, so the corner Excel stores as G16 with
        no offset comes back as F15 with an offset a fraction of a pixel short
        of the column's edge as LibreOffice draws it, past the edge Excel
        draws, and a row offset a fraction of a pixel short. The corner ends
        the object where F15 and G16 meet, so it answers for both: the cell
        the marker names and the cell the object covers.
        """
        for to in ((6, 0, 15, 0), (5, 704160, 14, 190080)):
            with self.subTest(to=to):
                self.assertEqual(self.ends(self.book(to)), {"F15", "F16", "G15", "G16"})

    def test_an_offset_reaching_excels_edge_stops_short_of_libreoffices(self) -> None:
        # 70 px into F is its far edge to Excel and 4 px short of it to LibreOffice.
        self.assertEqual(self.ends(self.book((5, 666750, 14, 190500))), {"F15", "F16"})

    def test_a_corner_a_pixel_or_more_off_a_gridline_is_in_one_cell(self) -> None:
        self.assertEqual(self.ends(self.book((5, 666750 - 9525, 14, 190500 - 2 * 9525))), {"F15"})
        self.assertEqual(self.ends(self.book((6, 9525, 15, 2 * 9525))), {"G16"})

    def test_a_start_corner_on_a_gridline_starts_in_the_cell_after_it(self) -> None:
        for start in (
            "<xdr:col>1</xdr:col><xdr:colOff>609600</xdr:colOff>"
            "<xdr:row>2</xdr:row><xdr:rowOff>190080</xdr:rowOff>",
            "<xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff>",
        ):
            with self.subTest(start=start):
                anchor = (
                    f"<xdr:twoCellAnchor><xdr:from>{start}</xdr:from>"
                    f"{marker('to', 6, 15)}{sp(name='Chart 1', fill='4472C4')}<xdr:clientData/></xdr:twoCellAnchor>"
                )
                doc = self.workbook(drawing=anchor, sheet_name="排班", sheet_body=self.BODY)
                for cell, answer in (("C4", True), ("B3", False), ("B4", False), ("C3", False)):
                    self.assertEqual(
                        self.check(doc, "excel_drawing_start", sheet="排班", expected_cell=cell),
                        answer,
                    )
                self.assertTrue(self.check(doc, "excel_drawing_start_row", sheet="排班", expected_row=4))
                self.assertFalse(self.check(doc, "excel_drawing_start_row", sheet="排班", expected_row=3))


class HyperlinkTests(ExcelDrawingMiscCase):
    def test_a_hyperlink_formula_is_a_link(self) -> None:
        cells = (
            "<sheetData>"
            '<row r="5"><c r="B5" t="str"><f>HYPERLINK("https://www.wga.org/","Writers Guild")</f>'
            "<v>Writers Guild</v></c>"
            '<c r="C5" t="str"><f>HYPERLINK("#\'Art Inventory\'!A1","Go")</f><v>Go</v></c>'
            '<c r="D5" t="str"><f>"x"&amp;HYPERLINK("https://example.com/","y")</f><v>xy</v></c>'
            "</row></sheetData>"
        )
        doc = self.workbook(sheet_name="Links", sheet_body=cells)
        for address, target, expected in (
            ("B5", "https://www.wga.org/", True),
            ("B5", "https://www.wga.org/about", False),
            ("C5", "Art Inventory!A1", True),
            ("C5", "Art Inventory", True),
            ("C5", "Art Inventory!A2", False),
            ("D5", "https://example.com/", False),
        ):
            with self.subTest(address=address, target=target):
                self.assertEqual(
                    self.check(
                        doc, "excel_hyperlink", sheet="Links", address=address,
                        expected_target=target,
                    ),
                    expected,
                )

    def test_a_target_is_compared_whole(self) -> None:
        body = (
            '<sheetData/><hyperlinks><hyperlink ref="B4" r:id="rIdLink"/>'
            '<hyperlink ref="B6" location="\'Discussion Notes\'!A10"/></hyperlinks>'
        )
        doc = self.workbook(
            sheet_name="Links",
            sheet_body=body,
            sheet_relationships=(
                '<Relationship Id="rIdLink" Type="' + HYPERLINK_TYPE + '" '
                'Target="https://www.wga.org/evil" TargetMode="External"/>'
            ),
        )
        for address, target, expected in (
            ("B4", "https://www.wga.org/", False),
            ("B4", "https://www.wga.org/evil", True),
            ("B6", "'Discussion Notes'!A1", False),
            ("B6", "Discussion Notes!A10", True),
            ("B6", "Discussion Notes", True),
        ):
            with self.subTest(address=address, target=target):
                self.assertEqual(
                    self.check(
                        doc, "excel_hyperlink", sheet="Links", address=address,
                        expected_target=target,
                    ),
                    expected,
                )

    def test_a_sheet_named_like_a_cell_is_the_sheet(self) -> None:
        body = '<sheetData/><hyperlinks><hyperlink ref="B4" location="\'Q1\'!A1"/></hyperlinks>'
        doc = self.workbook(
            sheet_name="Links",
            sheet_body=body,
            other_sheets=("Q1",),
        )
        for target, expected in (("Q1", True), ("'Q1'", True), ("Q1!A1", True), ("Q2", False), ("FY24", False)):
            with self.subTest(target=target):
                self.assertEqual(
                    self.check(doc, "excel_hyperlink", sheet="Links", address="B4", expected_target=target),
                    expected,
                )

    def test_a_relationship_target_starting_with_a_hash_is_a_place_in_this_workbook(self) -> None:
        """openpyxl writes a link to a cell of this workbook as an external '#...' target."""
        body = '<sheetData/><hyperlinks><hyperlink ref="B4" r:id="rIdLink"/></hyperlinks>'
        doc = self.workbook(
            sheet_name="Links",
            sheet_body=body,
            sheet_relationships=(
                '<Relationship Id="rIdLink" Type="' + HYPERLINK_TYPE + '" '
                'Target="#\'Rider Notes\'!A1" TargetMode="External"/>'
            ),
        )
        for target, expected in (
            ("'Rider Notes'!A1", True),
            ("#'Rider Notes'!A1", True),
            ("Rider Notes", True),
            ("'Rider Notes'!A2", False),
            ("'Rider Archive'!A1", False),
        ):
            with self.subTest(target=target):
                self.assertEqual(
                    self.check(
                        doc, "excel_hyperlink", sheet="Links", address="B4",
                        expected_target=target,
                    ),
                    expected,
                )

    def test_a_link_libreoffice_saves_to_this_workbook_goes_to_its_location(self) -> None:
        """LibreOffice saves a link to a place in its workbook as a link to the workbook's own file."""
        body = (
            '<sheetData/><hyperlinks><hyperlink ref="B4" r:id="rIdLink" location="\'Rider%20Notes\'!A1"/>'
            '<hyperlink ref="B5" r:id="rIdOther" location="Notes!A1"/></hyperlinks>'
        )

        def book(own: str) -> OpenXmlPackage:
            return self.workbook(
                sheet_name="Links",
                sheet_body=body,
                sheet_relationships=(
                    f'<Relationship Id="rIdLink" Type="{HYPERLINK_TYPE}" Target="{own}" TargetMode="External"/>'
                    f'<Relationship Id="rIdOther" Type="{HYPERLINK_TYPE}" Target="other.xlsx" TargetMode="External"/>'
                ),
            )

        for own in (f"book{self._count + 1}.xlsx", f"../saved/book{self._count + 2}.xlsx"):
            doc = book(own)
            for address, target, expected in (
                ("B4", "'Rider Notes'!A1", True),
                ("B4", "Rider Notes", True),
                ("B4", "'Rider Notes'!A2", False),
                ("B4", own, False),
                # A link opening another workbook does not go to a place in this one.
                ("B5", "Notes!A1", False),
            ):
                with self.subTest(own=own, address=address, target=target):
                    self.assertEqual(
                        self.check(doc, "excel_hyperlink", sheet="Links", address=address, expected_target=target),
                        expected,
                    )
            self.assertFalse(
                self.check(
                    doc, "excel_hyperlink", sheet="Links", address="B4",
                    expected_target="'Rider Notes'!A1", expected_present=False,
                )
            )


def button(*, linked: bool = True, hidden: bool = False) -> str:
    """One xdr:sp named 按钮, whose click follows the rIdLink relationship when ``linked``."""
    flag = ' hidden="1"' if hidden else ""
    link = '<a:hlinkClick r:id="rIdLink"/>' if linked else ""
    return (
        f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="按钮"{flag}>{link}</xdr:cNvPr>'
        "<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>"
    )


def group(content: str, *, hidden: bool = False) -> str:
    """One xdr:grpSp named 组合 drawing ``content``."""
    flag = ' hidden="1"' if hidden else ""
    return (
        f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="组合"{flag}/><xdr:cNvGrpSpPr/>'
        f"</xdr:nvGrpSpPr><xdr:grpSpPr/>{content}</xdr:grpSp>"
    )


