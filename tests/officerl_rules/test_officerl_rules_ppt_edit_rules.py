"""Rules that judge an edit: where objects landed, what changed against the seed, what matches what."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.osworld_metric import score_office_rules
from officerl_rules.ppt_rules import RULE_REGISTRY
from officerl_rules.ppt_rules.ppt_dom import ppt_image_pixel_size


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'
CM = 360000
SLIDE_WIDTH, SLIDE_HEIGHT = 12192000, 6858000


def png(width: int, height: int) -> bytes:
    """The header of a PNG, which is all a pixel-size reading looks at."""
    return (
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"
        + width.to_bytes(4, "big")
        + height.to_bytes(4, "big")
        + b"\x08\x02\x00\x00\x00"
    )


def xfrm(x: float, y: float, w: float, h: float) -> str:
    return f'<a:xfrm><a:off x="{int(x * CM)}" y="{int(y * CM)}"/><a:ext cx="{int(w * CM)}" cy="{int(h * CM)}"/></a:xfrm>'


def sp(
    identifier: int,
    name: str,
    paragraphs: str | list[str] = "",
    box: tuple[float, float, float, float] | None = (0, 0, 2, 1),
    *,
    ph: str = "",
    properties: str = "",
    run_properties: str = "",
    list_style: str = "",
) -> str:
    """A text box; each paragraph is plain text, or raw ``a:p`` markup when it starts with ``<``."""
    if isinstance(paragraphs, str):
        paragraphs = [paragraphs]
    body = "".join(
        text if text.startswith("<") else f"<a:p><a:r><a:rPr lang=\"en-US\"{run_properties}/><a:t>{text}</a:t></a:r></a:p>"
        for text in paragraphs
    ) or "<a:p/>"
    placeholder = f'<p:ph type="{ph}"/>' if ph else ""
    geometry = xfrm(*box) if box else ""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr>'
        f"<p:spPr>{geometry}{properties}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle>{list_style}</a:lstStyle>{body}</p:txBody></p:sp>"
    )


def pic(identifier: int, name: str, embed: str, box: tuple[float, float, float, float], src_rect: str = "") -> str:
    return (
        f'<p:pic><p:nvPicPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{embed}"/>{src_rect}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr>{xfrm(*box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )


def connector(identifier: int, start: int | None, end: int | None, *, tail: str = "") -> str:
    ends = (f'<a:stCxn id="{start}" idx="3"/>' if start else "") + (f'<a:endCxn id="{end}" idx="1"/>' if end else "")
    line_end = f'<a:tailEnd type="{tail}"/>' if tail else ""
    return (
        f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{identifier}" name="Connector {identifier}"/><p:cNvCxnSpPr>{ends}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
        f'<p:spPr>{xfrm(0, 0, 1, 1)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill>{line_end}</a:ln></p:spPr></p:cxnSp>'
    )


def table(identifier: int, rows: list[list[str]], box: tuple[float, float, float, float] = (1, 1, 8, 4)) -> str:
    cells = "".join(
        "<a:tr h=\"370840\">" + "".join(
            f"<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></a:txBody></a:tc>" for text in row
        ) + "</a:tr>"
        for row in rows
    )
    x, y, w, h = box
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{identifier}" name="Table {identifier}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{int(x * CM)}" y="{int(y * CM)}"/><a:ext cx="{int(w * CM)}" cy="{int(h * CM)}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>{cells}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
    )


def slide_number(identifier: int, run_properties: str = "") -> str:
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="Slide Number"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr>{xfrm(28, 17, 2, 1)}</p:spPr><p:txBody><a:bodyPr/><a:p><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">'
        f'<a:rPr lang="en-US"{">" + run_properties + "</a:rPr>" if run_properties else "/>"}<a:t>1</a:t></a:fld></a:p></p:txBody></p:sp>'
    )


THEME = f"""<a:theme {NS} name="Office"><a:themeElements>
<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
<a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>
<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink>
<a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill><a:gsLst/></a:gradFill></a:bgFillStyleLst></a:fmtScheme>
</a:themeElements></a:theme>"""


def deck(
    slides: list[str],
    *,
    backgrounds: dict[int, str] | None = None,
    layout_background: str = "",
    master_background: str = '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
    layout_shapes: str = "",
    images: dict[str, bytes] | None = None,
) -> bytes:
    """A presentation whose slides share one layout, one master, and one theme."""
    backgrounds = backgrounds or {}
    images = images or {}
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "ppt/presentation.xml": (
            f"<p:presentation {NS}><p:sldIdLst>"
            + "".join(f'<p:sldId id="{256 + i}" r:id="rId{i + 1}"/>' for i in range(len(slides)))
            + f'</p:sldIdLst><p:sldSz cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/></p:presentation>'
        ),
        "ppt/_rels/presentation.xml.rels": (
            f'<Relationships xmlns="{PKG}">'
            + "".join(f'<Relationship Id="rId{i + 1}" Type="{R}/slide" Target="slides/slide{i + 1}.xml"/>' for i in range(len(slides)))
            + "</Relationships>"
        ),
        "ppt/slideLayouts/slideLayout1.xml": (
            f'<p:sldLayout {NS}><p:cSld name="Title and Content">{layout_background}<p:spTree>{layout_shapes}</p:spTree></p:cSld></p:sldLayout>'
        ),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": (
            f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{R}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>'
        ),
        "ppt/slideMasters/slideMaster1.xml": (
            f"<p:sldMaster {NS}><p:cSld>{master_background}<p:spTree/></p:cSld>"
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
            'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            "<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>"
        ),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": (
            f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{R}/theme" Target="../theme/theme1.xml"/></Relationships>'
        ),
        "ppt/theme/theme1.xml": THEME,
    }
    for number, shapes in enumerate(slides, start=1):
        parts[f"ppt/slides/slide{number}.xml"] = (
            f"<p:sld {NS}><p:cSld>{backgrounds.get(number, '')}<p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f"{shapes}</p:spTree></p:cSld></p:sld>"
        )
        parts[f"ppt/slides/_rels/slide{number}.xml.rels"] = (
            f'<Relationships xmlns="{PKG}"><Relationship Id="rIdLayout" Type="{R}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            + "".join(f'<Relationship Id="{rid}" Type="{R}/image" Target="../media/{rid}.png"/>' for rid in images)
            + "</Relationships>"
        )
    for rid, data in images.items():
        parts[f"ppt/media/{rid}.png"] = data
    directory = tempfile.mkdtemp()
    path = Path(directory) / "deck.pptx"
    with zipfile.ZipFile(path, "w") as archive:
        for name, body in parts.items():
            archive.writestr(name, body)
    return path.read_bytes()


class EditRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._directory = tempfile.TemporaryDirectory()
        self.addCleanup(self._directory.cleanup)
        self.root = Path(self._directory.name)

    def check(self, document: bytes, name: str, seed: bytes | None = None, **params: object) -> bool:
        path = self.root / f"{name}-{len(list(self.root.iterdir()))}.pptx"
        path.write_bytes(document)
        context = ScoreContext(self.root, {}, result_path=path, seed=seed)
        with OpenXmlPackage(path) as doc:
            return RULE_REGISTRY[name].evaluate(doc, RuleDefinition(name, params, "g1", "wrong"), context)


class PlacementTests(EditRuleCase):
    def setUp(self) -> None:
        super().setUp()
        self.slide = deck([
            pic(2, "Processor", "rIdImg", (4, 2, 8, 6))
            + sp(3, "Caption", "Intel Skylake Die Layout", (5, 8.5, 6, 1))
            + sp(4, "Aside", "Side note", (20, 2, 4, 1))
            + sp(5, "Corner", "Important Note", (26, 16, 6, 2))
        ], images={"rIdImg": png(400, 300)})

    def test_a_caption_under_a_picture_is_below_it(self) -> None:
        params = {"slide": 1, "text": "Skylake", "anchor_text": "Processor", "relation": "below"}
        self.assertTrue(self.check(self.slide, "ppt_shape_relative_position", **params))
        self.assertTrue(self.check(self.slide, "ppt_shape_relative_position", **params, max_gap_cm=0.6))
        self.assertFalse(self.check(self.slide, "ppt_shape_relative_position", **params, max_gap_cm=0.2))
        self.assertFalse(self.check(self.slide, "ppt_shape_relative_position", **{**params, "relation": "above"}))

    def test_an_object_off_to_the_side_is_beside_not_below(self) -> None:
        params = {"slide": 1, "text": "Side note", "anchor_text": "Processor"}
        self.assertFalse(self.check(self.slide, "ppt_shape_relative_position", **params, relation="below"))
        self.assertTrue(self.check(self.slide, "ppt_shape_relative_position", **params, relation="right_of"))

    def test_a_placeholder_is_where_its_layout_puts_it(self) -> None:
        document = deck(
            [sp(2, "Title 1", "Accounting Equation", None, ph="title") + sp(3, "Subtitle", "An overview", (3, 5, 10, 1))],
            layout_shapes=sp(2, "Title Placeholder", "", (3, 1, 20, 3), ph="title"),
        )
        self.assertTrue(self.check(document, "ppt_shape_relative_position", slide=1, text="overview", anchor_text="Accounting", relation="below"))

    def test_a_region_is_a_side_the_object_sits_against(self) -> None:
        self.assertTrue(self.check(self.slide, "ppt_shape_in_region", slide=1, text="Important Note", region="bottom_right"))
        self.assertTrue(self.check(self.slide, "ppt_shape_in_region", slide=1, text="Important Note", region="right"))
        self.assertFalse(self.check(self.slide, "ppt_shape_in_region", slide=1, text="Important Note", region="top_left"))
        self.assertFalse(self.check(self.slide, "ppt_shape_in_region", slide=1, text="Important Note", region="center"))
        self.assertFalse(self.check(self.slide, "ppt_shape_in_region", slide=1, text="Important Note", region="middle"))

    def test_the_lower_half_is_not_the_lower_corner(self) -> None:
        # Centred just below the midline against the right edge: at the right side, not in the corner.
        middle_right = deck([sp(2, "Callout", "Provincial governors", (26, 8, 6, 3.5))])
        self.assertTrue(self.check(middle_right, "ppt_shape_in_region", slide=1, text="governors", region="right"))
        self.assertFalse(self.check(middle_right, "ppt_shape_in_region", slide=1, text="governors", region="bottom_right"))
        self.assertFalse(self.check(middle_right, "ppt_shape_in_region", slide=1, text="governors", region="bottom"))

    def test_overlap_needs_every_label_and_no_shared_area(self) -> None:
        self.assertTrue(self.check(self.slide, "ppt_shapes_no_overlap", slide=1, texts=["Processor", "Skylake", "Side note"]))
        covered = deck([pic(2, "Processor", "rIdImg", (4, 2, 8, 6)) + sp(3, "Caption", "Skylake", (5, 7, 6, 2))], images={"rIdImg": png(4, 3)})
        self.assertFalse(self.check(covered, "ppt_shapes_no_overlap", slide=1, texts=["Processor", "Skylake"]))
        self.assertFalse(self.check(self.slide, "ppt_shapes_no_overlap", slide=1, texts=["Processor", "Missing"]))
        self.assertFalse(self.check(self.slide, "ppt_shapes_no_overlap", slide=1, texts=["Processor"]))

    def test_stacking_order_follows_the_shape_tree(self) -> None:
        self.assertTrue(self.check(self.slide, "ppt_shape_z_order", slide=1, text="Processor", position="back"))
        self.assertTrue(self.check(self.slide, "ppt_shape_z_order", slide=1, text="Important Note", position="front"))
        self.assertTrue(self.check(self.slide, "ppt_shape_z_order", slide=1, text="Processor", position="behind", anchor_text="Skylake"))
        self.assertFalse(self.check(self.slide, "ppt_shape_z_order", slide=1, text="Processor", position="in_front_of", anchor_text="Skylake"))
        self.assertFalse(self.check(self.slide, "ppt_shape_z_order", slide=1, text="Processor", position="back", anchor_text="Skylake"))

    def test_a_flowchart_is_connectors_attached_in_order(self) -> None:
        steps = sp(2, "Step 1", "Browser") + sp(3, "Step 2", "HTTP Request") + sp(4, "Step 3", "Web Server")
        chained = deck([steps + connector(5, 2, 3) + connector(6, 3, 4)])
        labels = ["Browser", "HTTP Request", "Web Server"]
        self.assertTrue(self.check(chained, "ppt_connected_sequence", slide=1, texts=labels))
        self.assertFalse(self.check(chained, "ppt_connected_sequence", slide=1, texts=list(reversed(labels))))
        self.assertTrue(self.check(chained, "ppt_connected_sequence", slide=1, texts=list(reversed(labels)), directed=False))
        loose = deck([steps + connector(5, 2, 3) + connector(6, None, None)])
        self.assertFalse(self.check(loose, "ppt_connected_sequence", slide=1, texts=labels))

    def test_an_arrowhead_is_on_the_named_end(self) -> None:
        arrowed = deck([connector(5, None, None, tail="triangle")])
        self.assertTrue(self.check(arrowed, "ppt_line_arrowhead", slide=1))
        self.assertTrue(self.check(arrowed, "ppt_line_arrowhead", slide=1, expected_type="triangle"))
        self.assertFalse(self.check(arrowed, "ppt_line_arrowhead", slide=1, expected_type="stealth"))
        self.assertFalse(self.check(arrowed, "ppt_line_arrowhead", slide=1, end="head"))
        self.assertFalse(self.check(deck([connector(5, None, None)]), "ppt_line_arrowhead", slide=1))


def grp(identifier: int, name: str, members: str) -> str:
    """A group whose child box is the slide's own, so its members are drawn where they say."""
    box = f'<a:off x="0" y="0"/><a:ext cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>'
    return (
        f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr><a:xfrm>{box}{box.replace("off", "chOff").replace("ext", "chExt")}</a:xfrm></p:grpSpPr>{members}</p:grpSp>'
    )


class GroupedPlacementTests(EditRuleCase):
    def test_grouped_objects_are_placed_where_they_are_drawn(self) -> None:
        members = sp(2, "Picture", "Product", (2, 2, 10, 6)) + sp(3, "Caption", "Caption text", (2, 8.5, 10, 1.5))
        grouped = deck([grp(4, "Group 3", members)])
        params = {"slide": 1, "text": "Caption", "anchor_text": "Product"}
        self.assertTrue(self.check(grouped, "ppt_shape_relative_position", **params, relation="below", max_gap_cm=1.0))
        self.assertTrue(self.check(grouped, "ppt_shape_z_order", **params, position="in_front_of"))
        self.assertTrue(self.check(grouped, "ppt_shape_z_order", slide=1, text="Product", position="back"))
        self.assertTrue(self.check(grouped, "ppt_shape_z_order", slide=1, text="Caption", position="front"))
        self.assertTrue(self.check(grouped, "ppt_shapes_no_overlap", slide=1, texts=["Product", "Caption"]))
        covered = deck([grp(4, "Group 3", sp(2, "Picture", "Product", (2, 2, 10, 6)) + sp(3, "Caption", "Caption text", (2, 5, 10, 1.5)))])
        self.assertFalse(self.check(covered, "ppt_shapes_no_overlap", slide=1, texts=["Product", "Caption"]))

    def test_a_region_is_the_grouped_objects_own(self) -> None:
        corners = grp(4, "Group 3", sp(2, "A", "Top left label", (0.5, 0.5, 4, 2)) + sp(3, "B", "Bottom right label", (29, 16.5, 4, 2)))
        doc = deck([corners])
        self.assertTrue(self.check(doc, "ppt_shape_in_region", slide=1, text="Top left", region="top_left"))
        self.assertFalse(self.check(doc, "ppt_shape_in_region", slide=1, text="Top left", region="center"))
        self.assertTrue(self.check(doc, "ppt_shape_in_region", slide=1, text="Group 3", region="center"))


class ConnectorFlowTests(EditRuleCase):
    def test_the_arrowhead_decides_which_way_a_connector_leads(self) -> None:
        steps = sp(2, "Step 1", "Submit") + sp(3, "Step 2", "Approve")
        labels = ["Submit", "Approve"]
        forward = connector(5, 2, 3).replace("</a:ln>", '<a:headEnd type="triangle"/></a:ln>')
        self.assertFalse(self.check(deck([steps + forward]), "ppt_connected_sequence", slide=1, texts=labels))
        self.assertTrue(self.check(deck([steps + forward]), "ppt_connected_sequence", slide=1, texts=labels[::-1]))
        reverse = connector(5, 3, 2).replace("</a:ln>", '<a:headEnd type="triangle"/></a:ln>')
        self.assertTrue(self.check(deck([steps + reverse]), "ppt_connected_sequence", slide=1, texts=labels))
        tail = connector(5, 2, 3, tail="triangle")
        self.assertTrue(self.check(deck([steps + tail]), "ppt_connected_sequence", slide=1, texts=labels))

    def test_a_grouped_flowchart_is_connected(self) -> None:
        chart = grp(4, "Group 3", sp(2, "Step 1", "Submit") + sp(3, "Step 2", "Approve") + connector(5, 2, 3))
        self.assertTrue(self.check(deck([chart]), "ppt_connected_sequence", slide=1, texts=["Submit", "Approve"]))
        self.assertTrue(self.check(deck([chart]), "ppt_connector_endpoints", slide=1))


class TextTests(EditRuleCase):
    def test_a_paragraph_is_placed_against_its_neighbours(self) -> None:
        document = deck([sp(2, "Body", ["Kernel", "Dual Mode", "<a:p/>", "File System", "Processes"], (1, 1, 10, 5))])
        self.assertTrue(self.check(document, "ppt_paragraph_position", slide=1, text="File System", position="after", anchor_text="Dual Mode"))
        self.assertFalse(self.check(document, "ppt_paragraph_position", slide=1, text="File System", position="after", anchor_text="Kernel"))
        self.assertTrue(self.check(document, "ppt_paragraph_position", slide=1, text="Processes", position="last"))
        self.assertTrue(self.check(document, "ppt_paragraph_position", text="Kernel", position="first"))
        self.assertFalse(self.check(document, "ppt_paragraph_position", text="Kernel", position="first", anchor_text="x"))

    def test_a_reference_run_sets_the_formatting_to_match(self) -> None:
        document = deck([sp(2, "List", [
            '<a:p><a:r><a:rPr lang="en-US" sz="1800" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>Datu</a:t></a:r></a:p>',
            '<a:p><a:r><a:rPr lang="en-US" b="1"><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill></a:rPr><a:t>Maharlika</a:t></a:r></a:p>',
            '<a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>Alipin</a:t></a:r></a:p>',
        ], (1, 1, 10, 5))])
        same = {"slide": 1, "reference_text": "Datu", "properties": ["size", "bold", "color"]}
        self.assertTrue(self.check(document, "ppt_format_matches_reference", text="Maharlika", **same))
        self.assertFalse(self.check(document, "ppt_format_matches_reference", text="Alipin", **same))
        self.assertFalse(self.check(document, "ppt_format_matches_reference", text="Maharlika", **{**same, "properties": ["glow"]}))

    def test_footers_have_to_be_on_every_addressed_slide(self) -> None:
        footer = sp(9, "Footer", "Fundamental Accounting Concepts", (10, 17, 10, 1), ph="ftr")
        everywhere = deck([footer, footer])
        self.assertTrue(self.check(everywhere, "ppt_footer_text", expected_text="Fundamental Accounting"))
        self.assertFalse(self.check(everywhere, "ppt_footer_text", expected_text="Fundamental Accounting", relation="equals"))
        partly = deck(["", footer])
        self.assertFalse(self.check(partly, "ppt_footer_text", expected_text="Fundamental Accounting"))
        self.assertTrue(self.check(partly, "ppt_footer_text", expected_text="Fundamental Accounting", skip_first_slide=True))

    def test_slide_numbers_are_fields_the_slides_carry(self) -> None:
        document = deck(["", slide_number(9), slide_number(9)])
        self.assertFalse(self.check(document, "ppt_slide_number_present"))
        self.assertTrue(self.check(document, "ppt_slide_number_present", skip_first_slide=True))
        self.assertTrue(self.check(document, "ppt_slide_number_present", document, slide=1, expected_present=False))
        # Asking for no number reads the seed's slide at that position.
        self.assertFalse(self.check(document, "ppt_slide_number_present", slide=1, expected_present=False))

    def test_a_slide_numbers_colour_is_resolved_to_rgb(self) -> None:
        red = deck([slide_number(9, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')])
        self.assertTrue(self.check(red, "ppt_slide_number_color", expected_color="red"))
        self.assertFalse(self.check(red, "ppt_slide_number_color", expected_color="blue"))
        plain = deck([slide_number(9)])
        self.assertTrue(self.check(plain, "ppt_slide_number_color", expected_color="000000"))
        self.assertFalse(self.check(deck([""]), "ppt_slide_number_color", expected_color="000000"))


class SeedTests(EditRuleCase):
    def test_a_phrase_is_replaced_everywhere_the_seed_said_it(self) -> None:
        seed = deck([sp(2, "A", ["Assets = Liability + Capital"]), sp(2, "B", ["Liability is owed", "Revenue"])])
        replaced = deck([sp(2, "A", ["Assets = Debt + Capital"]), sp(2, "B", ["Debt is owed", "Revenue"])])
        partly = deck([sp(2, "A", ["Assets = Debt + Capital"]), sp(2, "B", ["Liability is owed", "Revenue"])])
        deleted = deck([sp(2, "A", ["Assets = + Capital"]), sp(2, "B", ["is owed", "Revenue"])])
        params = {"old_text": "Liability", "new_text": "Debt"}
        self.assertTrue(self.check(replaced, "ppt_text_replaced", seed, **params))
        self.assertFalse(self.check(partly, "ppt_text_replaced", seed, **params))
        self.assertFalse(self.check(deleted, "ppt_text_replaced", seed, **params))
        self.assertFalse(self.check(replaced, "ppt_text_replaced", None, **params))
        self.assertFalse(self.check(replaced, "ppt_text_replaced", replaced, **params))

    def test_a_replacement_containing_the_old_phrase_is_not_left_behind(self) -> None:
        seed = deck([sp(2, "A", ["one cat here", "cat"])])
        plural = deck([sp(2, "A", ["one cats here", "cats"])])
        self.assertTrue(self.check(plural, "ppt_text_replaced", seed, old_text="cat", new_text="cats"))

    def test_a_replacement_inside_the_old_phrase_is_not_already_said(self) -> None:
        seed = deck([sp(2, "A", ["two books here", "books", "a book"])])
        singular = deck([sp(2, "A", ["two book here", "book", "a book"])])
        partly = deck([sp(2, "A", ["two book here", "books", "a book"])])
        params = {"old_text": "books", "new_text": "book"}
        self.assertTrue(self.check(singular, "ppt_text_replaced", seed, **params))
        self.assertFalse(self.check(partly, "ppt_text_replaced", seed, **params))

    def test_slides_are_added_while_the_seeds_are_kept_in_order(self) -> None:
        seed = deck([sp(2, "T", "Pre-colonial clothing"), sp(2, "T", "Male clothing"), sp(2, "T", "Female clothing")])
        inserted = deck([sp(2, "T", "Pre-colonial clothing"), sp(2, "T", "Male clothing"), sp(2, "T", "Female clothing"), sp(2, "T", "Combined")])
        reordered = deck([sp(2, "T", "Pre-colonial clothing"), sp(2, "T", "Female clothing"), sp(2, "T", "Male clothing"), sp(2, "T", "Combined")])
        replaced = deck([sp(2, "T", "Combined"), sp(2, "T", "Male clothing"), sp(2, "T", "Female clothing")])
        says = {"new_slide_text": "Combined"}
        self.assertTrue(self.check(inserted, "ppt_original_slides_retained", seed, **says))
        self.assertFalse(self.check(seed, "ppt_original_slides_retained", seed, **says))
        self.assertFalse(self.check(inserted, "ppt_original_slides_retained", seed, **says, min_added_slides=2))
        self.assertFalse(self.check(reordered, "ppt_original_slides_retained", seed, **says))
        self.assertFalse(self.check(replaced, "ppt_original_slides_retained", seed, **says))
        self.assertFalse(self.check(replaced, "ppt_original_slides_retained", seed, **says, seed_slides=[4]))
        # A slide put in the place of a seed slide showing one object reads as that slide edited, which
        # adds no slide; one deleted and the new slide put elsewhere is an added slide.
        self.assertFalse(self.check(replaced, "ppt_original_slides_retained", seed, **says, seed_slides=[2, 3]))
        moved = deck([sp(2, "T", "Male clothing"), sp(2, "T", "Female clothing"), sp(2, "T", "Combined")])
        self.assertTrue(self.check(moved, "ppt_original_slides_retained", seed, **says, seed_slides=[2, 3]))

    def test_a_slide_is_inserted_at_the_position_asked(self) -> None:
        def slides(*titles: str) -> bytes:
            return deck([sp(2, "T", title) for title in titles])

        seed = slides("Agenda", "Results", "Next steps")
        says = {"new_slide_text": "Risks", "position": 3}
        there = slides("Agenda", "Results", "Risks", "Next steps")
        self.assertTrue(self.check(there, "ppt_slide_inserted_at", seed, **says))
        self.assertFalse(self.check(there, "ppt_slide_inserted_at", None, **says))
        self.assertFalse(self.check(seed, "ppt_slide_inserted_at", seed, **says))
        appended = slides("Agenda", "Results", "Next steps", "Risks")
        self.assertFalse(self.check(appended, "ppt_slide_inserted_at", seed, **says))
        self.assertTrue(self.check(appended, "ppt_slide_inserted_at", seed, new_slide_text="Risks", position=4))
        # The new slide put in place of a seed slide, or the rest reordered around it, is no insertion.
        self.assertFalse(self.check(slides("Agenda", "Results", "Risks"), "ppt_slide_inserted_at", seed, **says))
        self.assertFalse(
            self.check(slides("Results", "Agenda", "Risks", "Next steps"), "ppt_slide_inserted_at", seed, **says)
        )
        self.assertFalse(
            self.check(slides("Agenda", "Results", "Notes", "Next steps"), "ppt_slide_inserted_at", seed, **says)
        )

    def test_a_slide_is_moved_to_the_position_asked(self) -> None:
        def slides(*titles: str) -> bytes:
            return deck([sp(2, "T", title) for title in titles])

        seed = slides("Agenda", "Results", "Risks", "Next steps")
        moved = slides("Agenda", "Risks", "Results", "Next steps")
        self.assertTrue(self.check(moved, "ppt_slide_moved", seed, slide_text="Risks", position=2))
        self.assertFalse(self.check(moved, "ppt_slide_moved", None, slide_text="Risks", position=2))
        self.assertFalse(self.check(seed, "ppt_slide_moved", seed, slide_text="Risks", position=2))
        # A slide already where the task puts it is no move.
        self.assertFalse(self.check(seed, "ppt_slide_moved", seed, slide_text="Risks", position=3))
        to_front = slides("Risks", "Agenda", "Results", "Next steps")
        self.assertFalse(self.check(to_front, "ppt_slide_moved", seed, slide_text="Risks", position=2))
        self.assertTrue(self.check(to_front, "ppt_slide_moved", seed, slide_text="Risks", position=1))
        # A copy left behind, or the other slides reordered too, fails.
        copied = slides("Agenda", "Risks", "Results", "Risks", "Next steps")
        self.assertFalse(self.check(copied, "ppt_slide_moved", seed, slide_text="Risks", position=2))
        shuffled = slides("Results", "Risks", "Agenda", "Next steps")
        self.assertFalse(self.check(shuffled, "ppt_slide_moved", seed, slide_text="Risks", position=2))
        # A text more than one seed slide shows names no slide.
        self.assertFalse(self.check(moved, "ppt_slide_moved", seed, slide_text="s", position=2))

    def test_a_seed_slide_another_edit_retitled_is_no_added_slide(self) -> None:
        seed = deck([sp(2, "T", ["Reunion", "Save the date"]), sp(2, "T", "Venue"), sp(2, "T", "Next steps")])
        retitled = deck([sp(2, "T", ["Classmates Reunion Day", "The Day, Hour by Hour"]), sp(2, "T", "Venue"), sp(2, "T", "Next steps")])
        says = {"new_slide_text": "The Day, Hour by Hour", "seed_slides": [2, 3]}
        self.assertFalse(self.check(retitled, "ppt_original_slides_retained", seed, **says))
        inserted = deck(
            [sp(2, "T", ["Classmates Reunion Day", "Save the date"]), sp(2, "T", "The Day, Hour by Hour"), sp(2, "T", "Venue"), sp(2, "T", "Next steps")]
        )
        self.assertTrue(self.check(inserted, "ppt_original_slides_retained", seed, **says))

    def test_the_added_slide_has_to_say_what_was_asked(self) -> None:
        seed = deck([sp(2, "T", "Deal overview"), sp(2, "T", "Valuation")])
        blank = deck([sp(2, "T", "Deal overview"), sp(2, "T", "Valuation"), sp(2, "T", "Notes")])
        asked = deck([sp(2, "T", "Deal overview"), sp(2, "T", "Valuation"), sp(2, "T", ["First 100 Days After Close", "Stabilize cash"])])
        says = {"new_slide_text": "First 100 Days After Close"}
        self.assertFalse(self.check(blank, "ppt_original_slides_retained", seed, **says))
        self.assertTrue(self.check(asked, "ppt_original_slides_retained", seed, **says))
        self.assertFalse(self.check(asked, "ppt_original_slides_retained", seed))

    def test_a_page_counter_renumbered_by_the_insertion_still_matches(self) -> None:
        seed = deck([sp(2, "T", ["Kotor Bay", "01 / 02"]), sp(2, "T", ["Morning loop", "02 / 02"])])
        inserted = deck([sp(2, "T", ["Kotor Bay", "01 / 03"]), sp(2, "T", ["Morning loop", "02 / 03"]), sp(2, "T", ["A pocket pause", "03 / 03"])])
        self.assertTrue(self.check(inserted, "ppt_original_slides_retained", seed, new_slide_text="A pocket pause"))

    def test_a_picture_is_scaled_against_its_seed_size(self) -> None:
        images = {"rIdImg": png(400, 200)}
        seed = deck([pic(2, "Plan", "rIdImg", (2, 2, 10, 5))], images=images)
        smaller = deck([pic(2, "Plan", "rIdImg", (2, 2, 8, 4))], images=images)
        stretched = deck([pic(2, "Plan", "rIdImg", (2, 2, 8, 5))], images=images)
        params = {"slide": 1, "picture_index": 1, "expected_factor": 0.8}
        self.assertTrue(self.check(smaller, "ppt_picture_scaled", seed, **params))
        self.assertFalse(self.check(stretched, "ppt_picture_scaled", seed, **params))
        self.assertTrue(self.check(stretched, "ppt_picture_scaled", seed, **params, dimension="width"))
        self.assertTrue(self.check(smaller, "ppt_picture_scaled", seed, **{**params, "expected_factor": 0.9}, comparison="less_than"))
        self.assertFalse(self.check(smaller, "ppt_picture_scaled", None, **params))

    def test_a_seed_picture_without_extent_has_no_scale(self) -> None:
        images = {"rIdImg": png(400, 200)}
        flat = deck([pic(2, "Plan", "rIdImg", (2, 2, 0, 5))], images=images)
        widened = deck([pic(2, "Plan", "rIdImg", (2, 2, 8, 5))], images=images)
        params = {"slide": 1, "picture_index": 1, "expected_factor": 2}
        self.assertFalse(self.check(widened, "ppt_picture_scaled", flat, **params, dimension="width"))
        self.assertTrue(self.check(widened, "ppt_picture_scaled", flat, **{**params, "expected_factor": 1}, dimension="height"))

    def test_an_object_the_seed_showed_is_gone(self) -> None:
        seed = deck([pic(2, "Chart", "rIdImg", (1, 1, 8, 5)) + sp(3, "Annotation", "43 year horizon", (2, 2, 3, 1))], images={"rIdImg": png(4, 3)})
        removed = deck([pic(2, "Chart", "rIdImg", (1, 1, 8, 5))], images={"rIdImg": png(4, 3)})
        self.assertTrue(self.check(removed, "ppt_shape_removed", seed, slide=1, text="43 year horizon"))
        self.assertFalse(self.check(seed, "ppt_shape_removed", seed, slide=1, text="43 year horizon"))
        self.assertFalse(self.check(removed, "ppt_shape_removed", removed, slide=1, text="43 year horizon"))
        # An empty slide keeps nothing the seed's slide drew: it is another slide put in its place,
        # unless the seed's slide drew the removed object alone.
        self.assertFalse(self.check(deck([""]), "ppt_shape_removed", seed, slide=1, text="Chart"))
        alone = deck([pic(2, "Chart", "rIdImg", (1, 1, 8, 5))], images={"rIdImg": png(4, 3)})
        self.assertTrue(self.check(deck([""]), "ppt_shape_removed", alone, slide=1, text="Chart"))

    def test_the_metric_hands_the_seed_to_the_rules(self) -> None:
        unchanged = [f"Unchanged line {number}" for number in range(12)]
        seed = deck([sp(2, "A", ["Liability", *unchanged])])
        result = self.root / "deck.pptx"
        result.write_bytes(deck([sp(2, "A", ["Debt", *unchanged])]))
        task = {
            "target_files": {"PPT": {"name": "deck.pptx"}},
            "rules": {"PPT": {"groups": [{"full_score": 1, "logic": "AND", "rules": [
                {"name": "ppt_text_replaced", "params": {"old_text": "Liability", "new_text": "Debt"}, "id": "g1", "error_message": "wrong"},
            ]}]}},
        }
        options = {"app": "PPT", "bundle_root": str(self.root), "officerl_rules_task": task}
        self.assertEqual(score_office_rules(result, **options, seed=seed), 1.0)
        self.assertEqual(score_office_rules(result, **options), 0.0)

    def test_the_metric_scores_a_copied_shape_zero(self) -> None:
        unchanged = [f"Unchanged line {number}" for number in range(12)]
        label = sp(3, "Label", "Section label", (0, 2, 2, 1))
        seed = deck([sp(2, "A", ["Liability", *unchanged]) + label])
        result = self.root / "deck.pptx"
        task = {
            "target_files": {"PPT": {"name": "deck.pptx"}},
            "rules": {"PPT": {"groups": [{"full_score": 1, "logic": "AND", "rules": [
                {"name": "ppt_text_replaced", "params": {"old_text": "Liability", "new_text": "Debt"}, "id": "g1", "error_message": "wrong"},
            ]}]}},
        }
        options = {"app": "PPT", "bundle_root": str(self.root), "officerl_rules_task": task, "seed": seed}
        result.write_bytes(deck([sp(2, "A", ["Debt", *unchanged]) + label]))
        self.assertEqual(score_office_rules(result, **options), 1.0)
        copied = sp(4, "Label copy", "Section label", (0, 2, 2, 1))
        result.write_bytes(deck([sp(2, "A", ["Debt", *unchanged]) + label + copied]))
        self.assertEqual(score_office_rules(result, **options), 0.0)

    def test_the_metric_scores_a_torn_part_zero_whatever_the_rules_read(self) -> None:
        unchanged = [f"Unchanged line {number}" for number in range(12)]
        properties = b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Slides>1</Slides></Properties>'

        def with_properties(package: bytes, data: bytes) -> bytes:
            with zipfile.ZipFile(io.BytesIO(package)) as archive:
                parts = {name: archive.read(name) for name in archive.namelist()}
            parts["docProps/app.xml"] = data
            out = io.BytesIO()
            with zipfile.ZipFile(out, "w") as archive:
                for name, part in parts.items():
                    archive.writestr(name, part)
            return out.getvalue()

        seed = with_properties(deck([sp(2, "A", ["Liability", *unchanged])]), properties)
        result = self.root / "deck.pptx"
        task = {
            "target_files": {"PPT": {"name": "deck.pptx"}},
            "rules": {"PPT": {"groups": [{"full_score": 1, "logic": "AND", "rules": [
                {"name": "ppt_text_replaced", "params": {"old_text": "Liability", "new_text": "Debt"}, "id": "g1", "error_message": "wrong"},
            ]}]}},
        }
        report_dir = self.root / "report"
        options = {"app": "PPT", "bundle_root": str(self.root), "officerl_rules_task": task, "seed": seed, "report_dir": str(report_dir)}
        edited = deck([sp(2, "A", ["Debt", *unchanged])])
        result.write_bytes(with_properties(edited, properties))
        self.assertEqual(score_office_rules(result, **options), 1.0)
        # Nothing reads docProps/app.xml, so only the well-formedness check sees it torn.
        result.write_bytes(with_properties(edited, properties[: len(properties) // 2]))
        self.assertEqual(score_office_rules(result, **options), 0.0)
        report = json.loads((report_dir / "officerl_rules_ppt_detail.json").read_text(encoding="utf-8"))
        self.assertEqual(report["malformed_parts"], ["docProps/app.xml"])
        self.assertEqual(report["raw_normalized_score"], 1.0)

    def test_the_metric_scores_a_duplicated_part_zero_whatever_the_rules_read(self) -> None:
        unchanged = [f"Unchanged line {number}" for number in range(12)]
        seed = deck([sp(2, "A", ["Liability", *unchanged])])
        result = self.root / "deck.pptx"
        task = {
            "target_files": {"PPT": {"name": "deck.pptx"}},
            "rules": {"PPT": {"groups": [{"full_score": 1, "logic": "AND", "rules": [
                {"name": "ppt_text_replaced", "params": {"old_text": "Liability", "new_text": "Debt"}, "id": "g1", "error_message": "wrong"},
            ]}]}},
        }
        report_dir = self.root / "report"
        options = {"app": "PPT", "bundle_root": str(self.root), "officerl_rules_task": task, "seed": seed, "report_dir": str(report_dir)}
        edited = deck([sp(2, "A", ["Debt", *unchanged])])
        result.write_bytes(edited)
        self.assertEqual(score_office_rules(result, **options), 1.0)
        # Append a second copy of a part: a reader (and these rules) resolve the last copy and still
        # pass, while Office and LibreOffice refuse the file for holding one part name twice.
        with zipfile.ZipFile(result) as archive:
            slide_part = next(
                name for name in archive.namelist()
                if name.startswith("ppt/slides/slide") and name.endswith(".xml")
            )
            data = archive.read(slide_part)
        with zipfile.ZipFile(result, "a") as archive:
            archive.writestr(slide_part, data)
        self.assertEqual(score_office_rules(result, **options), 0.0)
        report = json.loads((report_dir / "officerl_rules_ppt_detail.json").read_text(encoding="utf-8"))
        self.assertEqual(report["duplicate_parts"], [slide_part])
        self.assertEqual(report["raw_normalized_score"], 1.0)


class SlideAndTableTests(EditRuleCase):
    def test_duplicated_slides_show_the_same_text_and_images(self) -> None:
        images = {"rIdImg": png(4, 3)}
        content = sp(2, "T", "Aircraft axes") + pic(3, "Diagram", "rIdImg", (1, 3, 5, 4))
        document = deck([sp(2, "T", "Intro"), content, content], images=images)
        self.assertTrue(self.check(document, "ppt_slides_duplicate", first_slide=2, second_slide=3))
        self.assertFalse(self.check(document, "ppt_slides_duplicate", first_slide=1, second_slide=3))
        self.assertFalse(self.check(document, "ppt_slides_duplicate", first_slide=2, second_slide=2))
        self.assertFalse(self.check(document, "ppt_slides_duplicate", first_slide=2, second_slide=9))

    def test_a_table_holds_rows_columns_and_texts(self) -> None:
        document = deck([table(2, [["Application", "Architecture Type"], ["Skype", "Hybrid"], ["Instant messaging", "P2P"]])])
        self.assertTrue(self.check(document, "ppt_table_contains_texts", expected_texts=["Skype", "Instant messaging"]))
        self.assertFalse(self.check(document, "ppt_table_contains_texts", expected_texts=["Skype", "Email"]))
        self.assertTrue(self.check(document, "ppt_table_row_text", index=1, expected_texts=["Application", "Architecture Type"]))
        self.assertFalse(self.check(document, "ppt_table_row_text", index=1, expected_texts=["Application"]))
        self.assertTrue(self.check(document, "ppt_table_row_text", index=1, expected_texts=["App"], relation="contains"))
        self.assertTrue(self.check(document, "ppt_table_row_text", axis="column", index=1, expected_texts=["Application", "Skype", "Instant messaging"]))
        self.assertFalse(self.check(document, "ppt_table_row_text", index=9, expected_texts=["Application"]))

    def test_a_column_is_sorted_below_its_header(self) -> None:
        document = deck([table(2, [["Type", "Cases"], ["Anisometropia", "1,200"], ["Hyperopia", "85"], ["Myopia", "12"]])])
        self.assertTrue(self.check(document, "ppt_table_column_sorted", column=1))
        self.assertFalse(self.check(document, "ppt_table_column_sorted", column=1, order="descending"))
        self.assertTrue(self.check(document, "ppt_table_column_sorted", column=2, order="descending", value_type="number"))
        self.assertFalse(self.check(document, "ppt_table_column_sorted", column=2, order="descending"))
        self.assertFalse(self.check(document, "ppt_table_column_sorted", column=1, header_rows=0))


class PictureTests(EditRuleCase):
    def test_a_crop_is_read_side_by_side(self) -> None:
        document = deck([pic(2, "Buildings", "rIdImg", (1, 1, 8, 4), '<a:srcRect b="33000"/>')], images={"rIdImg": png(4, 3)})
        self.assertTrue(self.check(document, "ppt_picture_crop", slide=1, side="bottom", expected_percent=33))
        self.assertTrue(self.check(document, "ppt_picture_crop", slide=1, side="bottom", expected_percent=30, comparison="greater_or_equal"))
        # No crop is what deleting the picture shows too, so it is read off the seed's picture.
        self.assertTrue(self.check(document, "ppt_picture_crop", seed=document, slide=1, side="top", expected_percent=0))
        self.assertFalse(self.check(document, "ppt_picture_crop", slide=1, side="top", expected_percent=0))
        self.assertFalse(self.check(document, "ppt_picture_crop", seed=document, slide=1, side="middle", expected_percent=0))

    def test_proportions_are_the_images_own_after_cropping(self) -> None:
        images = {"rIdImg": png(400, 200)}
        kept = deck([pic(2, "Plan", "rIdImg", (1, 1, 8, 4))], images=images)
        squashed = deck([pic(2, "Plan", "rIdImg", (1, 1, 8, 8))], images=images)
        cropped = deck([pic(2, "Plan", "rIdImg", (1, 1, 4, 4), '<a:srcRect l="50000"/>')], images=images)
        self.assertTrue(self.check(kept, "ppt_picture_aspect_preserved", slide=1))
        self.assertFalse(self.check(squashed, "ppt_picture_aspect_preserved", slide=1))
        self.assertTrue(self.check(cropped, "ppt_picture_aspect_preserved", slide=1))
        flat = deck([pic(2, "Plan", "rIdImg", (1, 1, 8, 0))], images=images)
        self.assertFalse(self.check(flat, "ppt_picture_aspect_preserved", slide=1))

    def test_image_headers_state_their_pixel_size(self) -> None:
        self.assertEqual(ppt_image_pixel_size(png(640, 480)), (640, 480))
        self.assertEqual(ppt_image_pixel_size(b"GIF89a" + (32).to_bytes(2, "little") + (16).to_bytes(2, "little")), (32, 16))
        jpeg = b"\xff\xd8\xff\xe0\x00\x04ab\xff\xc0\x00\x0b\x08" + (300).to_bytes(2, "big") + (500).to_bytes(2, "big") + b"\x01\x01\x11\x00"
        self.assertEqual(ppt_image_pixel_size(jpeg), (500, 300))
        self.assertIsNone(ppt_image_pixel_size(b"<svg/>"))


class BackgroundTests(EditRuleCase):
    def test_a_slides_own_background_colour(self) -> None:
        document = deck([""], backgrounds={1: '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="ADD8E6"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'})
        self.assertTrue(self.check(document, "ppt_slide_background_color", expected_color="light blue"))
        self.assertFalse(self.check(document, "ppt_slide_background_color", expected_color="0000FF"))
        self.assertTrue(self.check(document, "ppt_slide_background_color", expected_color="B0D8E0", tolerance=10))

    def test_a_background_nothing_on_the_slide_states_comes_from_the_master(self) -> None:
        document = deck(["", ""], backgrounds={1: '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:bgPr></p:bg>'})
        self.assertTrue(self.check(document, "ppt_slide_background_color", slide=2, expected_color="FFFFFF"))
        self.assertFalse(self.check(document, "ppt_slide_background_color", expected_color="FFFFFF"))
        themed = deck([""], master_background='<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg2"/></p:bgRef></p:bg>')
        self.assertTrue(self.check(themed, "ppt_slide_background_color", expected_color="EEECE1"))
        gradient = deck([""], master_background='<p:bg><p:bgRef idx="1002"><a:schemeClr val="bg1"/></p:bgRef></p:bg>')
        self.assertFalse(self.check(gradient, "ppt_slide_background_color", expected_color="FFFFFF", tolerance=255))

    def test_a_layout_background_and_luminance_modifiers(self) -> None:
        lighter = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr></a:solidFill></p:bgPr></p:bg>'
        document = deck([""], layout_background=lighter)
        self.assertTrue(self.check(document, "ppt_slide_background_color", expected_color="DCE6F2", tolerance=2))


class ContractTests(unittest.TestCase):
    NEW_RULES = {
        "shape_placement.json": {"ppt_shape_relative_position", "ppt_shape_in_region", "ppt_shapes_no_overlap", "ppt_shape_z_order"},
        "text_paragraphs.json": {"ppt_paragraph_position"},
        "text_content.json": {"ppt_text_replaced", "ppt_footer_text"},
        "deck_structure.json": {"ppt_original_slides_retained", "ppt_slides_duplicate"},
        "deck_setup.json": {"ppt_slide_number_present", "ppt_slide_number_color"},
        "text_format.json": {"ppt_format_matches_reference"},
        "slide_background.json": {"ppt_slide_background_color"},
        "table_content.json": {"ppt_table_contains_texts", "ppt_table_row_text", "ppt_table_column_sorted"},
        "media_picture_format.json": {"ppt_picture_crop", "ppt_picture_aspect_preserved", "ppt_picture_scaled"},
        "shape_objects.json": {"ppt_shape_removed", "ppt_connected_sequence"},
        "shape_format.json": {"ppt_line_arrowhead"},
    }

    def test_each_new_rule_is_contracted_where_its_subject_lives(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        validator = Draft202012Validator(json.loads((root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()))
        for filename, names in self.NEW_RULES.items():
            fragment = json.loads((root / "taskgen/core/rule_contracts/contracts/ppt" / filename).read_text())
            self.assertEqual(list(validator.iter_errors(fragment)), [])
            contracts = {entry["name"]: entry for entry in fragment["contracts"]}
            for name in names:
                with self.subTest(rule=name):
                    contract = contracts[name]
                    self.assertIn(name, RULE_REGISTRY)
                    self.assertLessEqual(len(contract["params_schema"]["properties"]), 5)


if __name__ == "__main__":
    unittest.main()


class ConnectorEndTests(EditRuleCase):
    def test_ends_written_among_the_geometry_attach_nothing(self) -> None:
        steps = sp(2, "Step 1", "Browser") + sp(3, "Step 2", "Web Server")
        misplaced = connector(5, None, None).replace(
            "</a:ln></p:spPr>", '</a:ln><a:stCxn id="2" idx="3"/><a:endCxn id="3" idx="1"/></p:spPr>'
        )
        attached = deck([steps + connector(5, 2, 3)])
        loose = deck([steps + misplaced])
        labels = ["Browser", "Web Server"]
        self.assertTrue(self.check(attached, "ppt_connector_endpoints", slide=1))
        self.assertTrue(self.check(attached, "ppt_connected_sequence", slide=1, texts=labels))
        self.assertFalse(self.check(loose, "ppt_connector_endpoints", slide=1))
        self.assertFalse(self.check(loose, "ppt_connected_sequence", slide=1, texts=labels))


class ShapeLabelTests(EditRuleCase):
    def test_a_label_does_not_cut_a_number_short(self) -> None:
        steps = sp(2, "Step 1", "Plan") + sp(3, "Step 10", "Review") + sp(4, "Step 2", "Build")
        doc = deck([steps + connector(5, 3, 4)])
        self.assertTrue(self.check(doc, "ppt_connected_sequence", slide=1, texts=["Step 10", "Step 2"]))
        self.assertFalse(self.check(doc, "ppt_connected_sequence", slide=1, texts=["Step 1", "Step 2"]))

    def test_a_label_means_the_shape_that_is_it_exactly(self) -> None:
        shapes = sp(2, "Box", "Start") + sp(3, "Box copy", "Start again") + sp(4, "End", "End")
        doc = deck([shapes + connector(5, 3, 4)])
        self.assertTrue(self.check(doc, "ppt_connected_sequence", slide=1, texts=["Start again", "End"]))
        self.assertFalse(self.check(doc, "ppt_connected_sequence", slide=1, texts=["Start", "End"]))
        # A phrase only part of a shape's text still finds it when no shape is exactly it.
        self.assertTrue(self.check(doc, "ppt_connected_sequence", slide=1, texts=["again", "End"]))


class SeedSignatureTests(EditRuleCase):
    STYLE = "<a:tblPr><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>"

    def test_text_that_is_never_drawn_does_not_tell_slides_apart(self) -> None:
        rows = [["Shop", "Rating"]]
        styled = table(3, rows).replace("<a:tbl>", f"<a:tbl>{self.STYLE}")
        seed = deck([sp(2, "T", "Repair log") + styled + slide_number(4)])
        numbered = slide_number(4).replace("<a:t>1</a:t>", "<a:t>&lt;number&gt;</a:t>")
        resaved = deck([sp(2, "T", "Repair log") + table(3, rows) + numbered, sp(2, "T", "Trusted shops")])
        self.assertTrue(
            self.check(resaved, "ppt_original_slides_retained", seed, new_slide_text="Trusted shops")
        )

    def test_the_order_of_objects_and_the_footer_placeholders_do_not_tell_slides_apart(self) -> None:
        date = (
            '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Date"/><p:cNvSpPr/><p:nvPr><p:ph type="dt"/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:p><a:fld id="{559BB7D5-B7E1-41E2-B92C-DC6EA775136C}" type="datetime1">'
            '<a:rPr lang="en-US"/><a:t>10/4/2026</a:t></a:fld></a:p></p:txBody></p:sp>'
        )
        title, body = sp(2, "T", "Repair log"), sp(3, "B", "Brakes checked")
        seed = deck([title + date + slide_number(4) + body])
        # LibreOffice writes the date and slide-number placeholders after the other objects.
        resaved = deck([title + body + date + slide_number(4), sp(2, "T", "Trusted shops")])
        unnumbered = deck([body + title, sp(2, "T", "Trusted shops")])
        retold = deck([title + sp(3, "B", "Brakes replaced") + date, sp(2, "T", "Trusted shops")])
        for document in (resaved, unnumbered):
            self.assertTrue(
                self.check(document, "ppt_original_slides_retained", seed, new_slide_text="Trusted shops")
            )
        self.assertFalse(
            self.check(retold, "ppt_original_slides_retained", seed, new_slide_text="Trusted shops")
        )

    def test_a_changed_word_still_tells_a_slide_apart(self) -> None:
        seed = deck([sp(2, "T", "Repair log")])
        changed = deck([sp(2, "T", "Repair list"), sp(2, "T", "Trusted shops")])
        self.assertFalse(
            self.check(changed, "ppt_original_slides_retained", seed, new_slide_text="Trusted shops")
        )
