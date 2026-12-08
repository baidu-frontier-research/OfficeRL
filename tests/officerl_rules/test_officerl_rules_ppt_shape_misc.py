from __future__ import annotations

import json
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from jsonschema import Draft202012Validator
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Cm, Pt

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import (
    OpenXmlPackage,
    first_child,
    first_descendant,
)
from officerl_rules.ppt_rules import shape_misc
from officerl_rules.ppt_rules.ppt_dom import (
    ppt_drawn_words,
    ppt_font_value,
    ppt_referenced_relationships,
    ppt_shape_fill_opacities,
    ppt_shape_matches_type,
    ppt_shape_measure_cm,
)


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'
CM = 360000

THEME = (
    f'<a:theme {NS} name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="2F75B5"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    '</a:clrScheme><a:fmtScheme name="Office"><a:fillStyleLst/><a:lnStyleLst>'
    '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '</a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>'
)
"""A theme whose accent 1 is 2F75B5 and whose first line style is half a point wide."""

STYLED_THEME = THEME.replace(
    "<a:fillStyleLst/>",
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst>'
    '<a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/>'
    '<a:tint val="67000"/></a:schemeClr></a:gs>'
    '<a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/>'
    '<a:tint val="73000"/></a:schemeClr></a:gs>'
    '<a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/>'
    '<a:tint val="81000"/></a:schemeClr></a:gs>'
    '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst>',
).replace(
    '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>',
    '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/>'
    '<a:satMod val="105000"/></a:schemeClr></a:solidFill></a:ln>',
)
""":data:`THEME` with a plain and a gradient fill style and a shaded first line style."""

COLORLESS_LINE_THEME = STYLED_THEME.replace(
    '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/>'
    '<a:satMod val="105000"/></a:schemeClr></a:solidFill></a:ln>',
    '<a:ln w="6350"><a:prstDash val="solid"/></a:ln>',
)
""":data:`STYLED_THEME` with its first line style stating no fill, as LibreOffice writes its themes."""


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{R}/{kind}" Target="{target}"/>'


def relationships(*entries: str) -> str:
    return f'<Relationships xmlns="{PKG_R}">{"".join(entries)}</Relationships>'


def shape(
    identifier: int,
    name: str,
    text: str,
    *,
    x: int = 0,
    y: int = 0,
    width: int = CM,
    height: int = CM,
    properties: str = "",
    body_properties: str = "",
    run_properties: str = "",
    style: str = "",
) -> str:
    return (
        "<p:sp><p:nvSpPr>"
        f'<p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr/>'
        "</p:nvSpPr><p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/>'
        f"</a:xfrm>{properties}</p:spPr>{style}<p:txBody><a:bodyPr>{body_properties}"
        f"</a:bodyPr><a:p><a:r><a:rPr>{run_properties}</a:rPr><a:t>{text}</a:t>"
        "</a:r></a:p></p:txBody></p:sp>"
    )


class ShapeMiscCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        path = Path(self._temporary.name) / "shapes.pptx"
        target = shape(
            2,
            "ColdStartNode",
            "冷启动",
            x=3 * CM,
            y=4 * CM,
            width=2 * CM,
            height=CM,
            properties=(
                '<a:solidFill><a:schemeClr val="accent5"><a:alpha val="65000"/>'
                '</a:schemeClr></a:solidFill><a:ln w="28575"><a:solidFill>'
                '<a:srgbClr val="F39A21"/></a:solidFill></a:ln>'
                '<a:effectLst><a:reflection/></a:effectLst>'
            ),
            body_properties='<a:prstTxWarp prst="textArchUp"/>',
            run_properties=(
                '<a:ea typeface="Microsoft YaHei"/><a:latin typeface="Aptos"/>'
                '<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'
            ),
            style=(
                '<p:style><a:lnRef idx="1"><a:schemeClr val="accent5"/></a:lnRef>'
                '<a:fillRef idx="1"><a:schemeClr val="accent5"/></a:fillRef>'
                '<a:effectRef idx="1"><a:schemeClr val="accent5"/></a:effectRef>'
                '<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>'
            ),
        )
        title = shape(3, "TextBox", "从冷启动到复购", width=8 * CM).replace(
            'name="TextBox"/>',
            'name="TextBox"><a:hlinkClick r:id="rIdWeb"/></p:cNvPr>',
        )
        equal_one = shape(4, "First card", "第一卡", x=5 * CM, width=2 * CM)
        equal_two = shape(5, "Second card", "第二卡", x=7 * CM, width=2 * CM)
        equal_three = shape(6, "Third card", "第三卡", x=9 * CM, width=2 * CM)
        spaced_one = shape(30, "Narrow card", "窄卡", width=CM)
        spaced_two = shape(31, "Medium card", "中卡", x=2 * CM, width=2 * CM)
        spaced_three = shape(32, "Wide card", "宽卡", x=5 * CM, width=3 * CM)
        gradient_decoration = shape(
            33,
            "Gradient decoration",
            "背景装饰",
            x=12 * CM,
            properties="<a:gradFill/>",
        )
        group_children = "".join(
            shape(10 + index, f"child {index}", f"child {index}")
            for index in range(3)
        )
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group"/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f"{group_children}</p:grpSp>"
        )
        picture = (
            '<p:pic><p:nvPicPr><p:cNvPr id="20" name="Picture"/>'
            '<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill/>'
            '<p:spPr><a:prstGeom prst="rect"/></p:spPr></p:pic>'
        )
        tree = (
            '<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
            f"{title}{target}{equal_one}{equal_two}{equal_three}"
            f"{spaced_one}{spaced_two}{spaced_three}{gradient_decoration}"
            f"{group}{picture}"
            "</p:spTree></p:cSld>"
        )
        empty_tree = '<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>'
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst>'
                '<p:sldId id="256" r:id="rIdFirst"/>'
                '<p:sldId id="257" r:id="rIdSecond"/>'
                "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    relationship("rIdFirst", "slide", "slides/slide7.xml"),
                    relationship("rIdSecond", "slide", "slides/slide2.xml"),
                ),
            )
            archive.writestr("ppt/slides/slide7.xml", f'<p:sld {NS}>{tree}</p:sld>')
            archive.writestr("ppt/slides/slide2.xml", f'<p:sld {NS}>{empty_tree}</p:sld>')
            archive.writestr(
                "ppt/slides/_rels/slide7.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    '<Relationship Id="rIdWeb" Type="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships/hyperlink" '
                    'Target="https://example.com/" TargetMode="External"/>',
                ),
            )
            archive.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f'<p:sldLayout {NS}><p:cSld/></p:sldLayout>',
            )
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")
                ),
            )
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f'<p:sldMaster {NS}><p:cSld><p:bg><p:bgRef idx="1001">'
                '<a:schemeClr val="bg1"/></p:bgRef></p:bg></p:cSld>'
                '<p:clrMap bg1="lt1" bg2="lt2" tx1="dk1" tx2="dk2"/>'
                "</p:sldMaster>",
            )
        self.doc = OpenXmlPackage(path)

    def check(self, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(self.doc, rule, None)


class ShapeStructureTests(ShapeMiscCase):
    def test_shape_selection_prefers_the_named_objects_own_text_or_name(self) -> None:
        self.assertTrue(
            self.check(
                "ppt_shape_measure",
                slide=1,
                shape_name="ColdStartNode",
                measure="width",
                expected_cm=2,
            )
        )
        self.assertTrue(
            self.check(
                "ppt_shape_outline_width",
                slide=1,
                shape_name="ColdStartNode",
                expected_width_points=2.25,
            )
        )
        self.assertFalse(
            self.check(
                "ppt_shape_measure",
                slide=2,
                shape_name="ColdStartNode",
                measure="width",
                expected_cm=2,
            )
        )

    def test_measure_and_type_helpers_do_not_accept_substrings_or_xml_tokens(self) -> None:
        root = self.doc.xml(self.doc.ppt_slide_path(1))
        target = next(
            element
            for element in root.iter()
            if first_descendant(element, "cNvPr") is not None
            and first_descendant(element, "cNvPr").get("name") == "ColdStartNode"
        )
        self.assertEqual(ppt_shape_measure_cm(target, "width"), 2)
        self.assertIsNone(ppt_shape_measure_cm(target, "w"))
        self.assertIsNone(ppt_shape_measure_cm(target, "宽度"))
        picture = next(element for element in root.iter() if element.tag == f"{{{P}}}pic")
        self.assertTrue(ppt_shape_matches_type(picture, "picture"))
        self.assertFalse(ppt_shape_matches_type(picture, "shape"))
        # A picture's plain rectangular frame is not a drawn rectangle.
        self.assertFalse(ppt_shape_matches_type(picture, "rect"))
        self.assertFalse(ppt_shape_matches_type(picture, "sp"))

    def test_type_is_read_from_the_object_itself(self) -> None:
        def element(markup: str) -> ET.Element:
            return ET.fromstring(markup.replace(">", f" {NS}>", 1))

        def placeholder(ph: str, text_box: str = "") -> ET.Element:
            return element(
                f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="X"/><p:cNvSpPr{text_box}/><p:nvPr>{ph}</p:nvPr>'
                '</p:nvSpPr><p:spPr><a:prstGeom prst="rect"/></p:spPr></p:sp>'
            )

        # python-pptx's Title and Content body is a p:ph with an index and no type.
        content = placeholder('<p:ph idx="1"/>')
        self.assertTrue(ppt_shape_matches_type(content, "body"))
        self.assertTrue(ppt_shape_matches_type(content, "obj"))
        self.assertFalse(ppt_shape_matches_type(content, "title"))
        for token, words in (
            ("subTitle", "subtitle"),
            ("ctrTitle", "title"),
            ("sldNum", "slide_number"),
            ("dt", "date_time"),
            ("ftr", "footer"),
            ("pic", "picture_placeholder"),
        ):
            shape_element = placeholder(f'<p:ph type="{token}"/>')
            self.assertTrue(ppt_shape_matches_type(shape_element, token), token)
            self.assertTrue(ppt_shape_matches_type(shape_element, words), words)
        self.assertTrue(ppt_shape_matches_type(placeholder(""), "rect"))
        text_box = placeholder("", ' txBox="1"')
        self.assertFalse(ppt_shape_matches_type(text_box, "rect"))
        self.assertTrue(ppt_shape_matches_type(text_box, "text_box"))
        group = element(
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="4" name="C"/><p:cNvSpPr/><p:nvPr>'
            '<p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:prstGeom prst="ellipse"/></p:spPr>'
            '</p:sp></p:grpSp>'
        )
        self.assertTrue(ppt_shape_matches_type(group, "group"))
        self.assertFalse(ppt_shape_matches_type(group, "ellipse"))
        self.assertFalse(ppt_shape_matches_type(group, "title"))

    def test_font_slots_do_not_fall_back_to_latin(self) -> None:
        root = self.doc.xml(self.doc.ppt_slide_path(1))
        target = next(
            element
            for element in root.iter()
            if first_descendant(element, "cNvPr") is not None
            and first_descendant(element, "cNvPr").get("name") == "ColdStartNode"
        )
        run_properties = first_child(first_descendant(target, "r"), "rPr")
        self.assertEqual(ppt_font_value(run_properties, "east_asian"), "Microsoft YaHei")
        self.assertEqual(ppt_font_value(run_properties, "latin"), "Aptos")
        self.assertEqual(ppt_font_value(run_properties, "bogus"), "")

    def test_format_rules_are_bound_to_the_selected_shape(self) -> None:
        self.assertTrue(self.check("ppt_shape_fill", slide=1, shape_name="ColdStartNode", fill_kind="solid"))
        self.assertTrue(
            self.check("ppt_shape_opacity", slide=1, shape_name="ColdStartNode", expected_opacity_percent=65)
        )
        self.assertFalse(
            self.check("ppt_shape_opacity", slide=1, shape_name="ColdStartNode", expected_opacity_percent=64.999)
        )
        self.assertTrue(self.check("ppt_shape_transparency_present", slide=1, shape_name="ColdStartNode"))
        self.assertTrue(
            self.check("ppt_slide_shape_outline_color", slide=1, shape_name="ColdStartNode", expected_color="F39A21")
        )
        self.assertTrue(self.check("ppt_shape_effect", slide=1, shape_name="ColdStartNode", effect_kind="reflection"))
        # ColdStartNode's own fill and outline colour override its style references.
        self.assertFalse(
            self.check("ppt_shape_style", slide=1, shape_name="ColdStartNode", expected_scheme_color="accent5")
        )
        self.assertTrue(self.check("ppt_text_warp", slide=1, shape_name="ColdStartNode", expected_preset="textArchUp"))
        self.assertTrue(self.check("ppt_external_uri", slide=1, expected_uri="example.com"))
        self.assertFalse(
            self.check("ppt_slide_shape_fill_color", slide=1, shape_name="TextBox", expected_color="accent5")
        )
        self.assertTrue(self.check("ppt_slide_has_shape_fill", slide=1, fill_kind="gradient"))
        self.assertFalse(
            self.check(
                "ppt_shape_fill",
                slide=1,
                shape_name="TextBox",
                fill_kind="gradient",
            )
        )

    def test_multi_shape_and_group_rules_require_real_structure(self) -> None:
        names = ["First card", "Second card", "Third card"]
        self.assertTrue(self.check("ppt_shapes_same_measure", slide=1, shape_names=names, measure="width"))
        self.assertTrue(self.check("ppt_shapes_evenly_distributed", slide=1, shape_names=names, axis="horizontal"))
        self.assertFalse(self.check("ppt_shapes_evenly_distributed", slide=1, shape_names=names[:2], axis="horizontal"))
        self.assertTrue(
            self.check(
                "ppt_shapes_evenly_distributed",
                slide=1,
                shape_names=["Narrow card", "Medium card", "Wide card"],
                axis="horizontal",
            )
        )
        self.assertTrue(self.check("ppt_group_shape_child_count", slide=1, expected_count=3))


class GroupedShapeMeasureTests(unittest.TestCase):
    """A grouped shape is measured where its group draws it on the slide."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "group.pptx"
        # The group draws its 16 x 2 cm child box into 8 x 1 cm starting at
        # (2 cm, 3 cm), so every child is drawn at half the size it states.
        children = shape(10, "Scaled card", "缩放卡", width=12 * CM, height=2 * CM) + shape(
            11, "Second scaled", "第二缩放", x=12 * CM, width=4 * CM, height=2 * CM
        )
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group"/>'
            "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"
            f'<a:off x="{2 * CM}" y="{3 * CM}"/><a:ext cx="{8 * CM}" cy="{CM}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{16 * CM}" cy="{2 * CM}"/>'
            f"</a:xfrm></p:grpSpPr>{children}</p:grpSp>"
        )
        loose = shape(20, "Loose card", "散卡", width=6 * CM)
        tree = (
            '<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
            f"{group}{loose}</p:spTree></p:cSld>"
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rIdOne"/>'
                "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(relationship("rIdOne", "slide", "slides/slide1.xml")),
            )
            archive.writestr("ppt/slides/slide1.xml", f'<p:sld {NS}>{tree}</p:sld>')
        self.doc = OpenXmlPackage(path)
        self.addCleanup(self.doc.close)

    def check(self, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(self.doc, rule, None)

    def test_a_grouped_shape_measures_as_drawn(self) -> None:
        for measure, drawn in (("width", 6), ("height", 1), ("left", 2), ("top", 3)):
            with self.subTest(measure=measure):
                self.assertTrue(
                    self.check(
                        "ppt_shape_measure", slide=1, shape_name="Scaled card",
                        measure=measure, expected_cm=drawn,
                    )
                )
        self.assertFalse(
            self.check(
                "ppt_shape_measure", slide=1, shape_name="Scaled card",
                measure="width", expected_cm=12,
            )
        )

    def test_two_names_for_one_shape_line_up_nothing(self) -> None:
        # "缩放卡" is the text the shape named "Scaled card" shows: both name one shape.
        params = {"slide": 1, "shape_names": ["Scaled card", "缩放卡"], "measure": "width"}
        self.assertFalse(self.check("ppt_shapes_same_measure", **params))
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shapes_same_measure")
        rule = RuleDefinition("ppt_shapes_same_measure", params, id="test", error_message="test")
        self.assertFalse(spec.target(self.doc, rule))
        distinct = RuleDefinition(
            "ppt_shapes_same_measure", {**params, "shape_names": ["Scaled card", "Loose card"]}, id="t", error_message="t"
        )
        self.assertTrue(spec.target(self.doc, distinct))

    def test_shapes_compare_by_their_drawn_size(self) -> None:
        self.assertTrue(
            self.check(
                "ppt_shapes_same_measure", slide=1,
                shape_names=["Scaled card", "Loose card"], measure="width",
            )
        )


DRAWN_OBJECT_RULES = {
    "ppt_connector_endpoints",
    "ppt_connected_sequence",
    "ppt_slide_shape_count",
    "ppt_slide_objects_have_alt_text",
}
"""Rules text_slide implements that shape_objects.json holds beside the shape rules: the objects
a slide draws, connectors and diagrams among them."""


class ShapeContractAndMigrationTests(unittest.TestCase):
    def test_contract_fragments_match_the_live_shape_rules(self) -> None:
        root = Path(__file__).resolve().parents[2]
        catalog_schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        validator = Draft202012Validator(catalog_schema)
        names = []
        specs = {
            spec.name: spec
            for spec in shape_misc.RULE_SPECS
            if spec.name != "office_student_file_exists"
        }
        expected_by_file = {
            "shape_geometry.json": {
                "ppt_shape_measure",
                "ppt_shapes_same_measure",
                "ppt_shapes_evenly_distributed",
                "ppt_group_shape_child_count",
                "ppt_shape_rotation",
                "ppt_shapes_grouped",
            },
            "shape_format.json": {
                "ppt_two_run_font_same",
                "ppt_two_run_font_size_same",
                "ppt_two_run_scheme_color_same",
                "ppt_slide_shape_fill_color",
                "ppt_slide_shape_outline_color",
                "ppt_shape_opacity",
                "ppt_shape_transparency_present",
                "ppt_shape_fill",
                "ppt_slide_has_shape_fill",
                "ppt_shape_effect",
                "ppt_shape_style",
                "ppt_shape_outline_width",
                "ppt_text_warp",
                "ppt_line_arrowhead",
                "ppt_shape_outline_dash",
            },
            "shape_objects.json": {
                "ppt_shape_presence",
                "ppt_external_uri",
                "ppt_shape_removed",
                *DRAWN_OBJECT_RULES,
            },
        }
        for filename, expected_names in expected_by_file.items():
            fragment = json.loads(
                (root / "taskgen/core/rule_contracts/contracts/ppt" / filename).read_text()
            )
            self.assertEqual(list(validator.iter_errors(fragment)), [])
            self.assertEqual(
                {contract["name"] for contract in fragment["contracts"]},
                expected_names,
            )
            for contract in fragment["contracts"]:
                names.append(contract["name"])
                self.assertLessEqual(len(contract["params_schema"]["properties"]), 5)
        expected = set(specs) | DRAWN_OBJECT_RULES
        self.assertEqual(set(names), expected)
        self.assertEqual(len(names), len(expected))

class ObjectPropertyTests(unittest.TestCase):
    """What an object's own ``p:spPr`` states, apart from its text's formatting."""

    SHADOW = (
        '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000">'
        '<a:prstClr val="black"><a:alpha val="40000"/></a:prstClr>'
        "</a:outerShdw></a:effectLst>"
    )

    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def deck(
        self, shapes: str, *, slide_rels: str = "", master: bool = False, theme: str = THEME
    ) -> OpenXmlPackage:
        """A one-slide deck; ``master`` puts the slide on a master themed with ``theme``."""
        self._count += 1
        path = Path(self._temporary.name) / f"objects{self._count}.pptx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/>'
                "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(relationship("rId1", "slide", "slides/slide1.xml")),
            )
            archive.writestr(
                "ppt/slides/slide1.xml",
                f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
                f"{shapes}</p:spTree></p:cSld></p:sld>",
            )
            if master:
                slide_rels += relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml")
                archive.writestr(
                    "ppt/slideLayouts/slideLayout1.xml", f"<p:sldLayout {NS}><p:cSld/></p:sldLayout>"
                )
                archive.writestr(
                    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                    relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
                )
                archive.writestr(
                    "ppt/slideMasters/slideMaster1.xml",
                    f'<p:sldMaster {NS}><p:cSld><p:bg><p:bgRef idx="1001">'
                    '<a:schemeClr val="bg1"/></p:bgRef></p:bg></p:cSld>'
                    '<p:clrMap bg1="lt1" bg2="lt2" tx1="dk1" tx2="dk2"/></p:sldMaster>',
                )
                archive.writestr(
                    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                    relationships(relationship("rIdTheme", "theme", "../theme/theme1.xml")),
                )
                archive.writestr("ppt/theme/theme1.xml", theme)
            archive.writestr("ppt/slides/_rels/slide1.xml.rels", relationships(slide_rels))
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)

    def shape_element(self, doc: OpenXmlPackage):
        return first_descendant(doc.xml(doc.ppt_slide_path(1)), "sp")

    def test_a_font_colour_is_not_the_shape_fill(self) -> None:
        doc = self.deck(
            shape(
                2, "Setup card", "修复设置",
                run_properties='<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>',
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_shape_fill_color", slide=1, shape_name="Setup card", expected_color="2F75B5")
        )
        self.assertFalse(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Setup card", fill_kind="solid"))
        self.assertFalse(self.check(doc, "ppt_slide_has_shape_fill", slide=1, fill_kind="solid"))

    def test_unfilled_text_is_not_an_unfilled_shape(self) -> None:
        doc = self.deck(
            shape(
                2, "Evidence card", "古气候证据",
                properties='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>',
                run_properties="<a:noFill/>",
            )
        )
        self.assertFalse(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Evidence card", fill_kind="none"))
        self.assertTrue(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Evidence card", fill_kind="solid"))
        self.assertTrue(
            self.check(doc, "ppt_slide_shape_fill_color", slide=1, shape_name="Evidence card", expected_color="FF0000")
        )

    def test_a_text_shadow_is_not_a_shape_effect(self) -> None:
        text_shadow = self.deck(shape(2, "Signal card", "可靠信号", run_properties=self.SHADOW))
        shape_shadow = self.deck(shape(2, "Signal card", "可靠信号", properties=self.SHADOW))
        self.assertFalse(
            self.check(text_shadow, "ppt_shape_effect", slide=1, shape_name="Signal card", effect_kind="shadow")
        )
        self.assertTrue(
            self.check(shape_shadow, "ppt_shape_effect", slide=1, shape_name="Signal card", effect_kind="shadow")
        )

    def test_text_alpha_is_not_the_shape_opacity(self) -> None:
        doc = self.deck(
            shape(
                2, "Roots map", "社区地图",
                properties='<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>',
                run_properties='<a:solidFill><a:srgbClr val="000000"><a:alpha val="72000"/></a:srgbClr></a:solidFill>',
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_opacity", slide=1, shape_name="Roots map", expected_opacity_percent=72)
        )

    def test_an_unfilled_shape_is_as_opaque_as_what_it_draws(self) -> None:
        translucent_text = '<a:solidFill><a:srgbClr val="7D8C9C"><a:alpha val="72000"/></a:srgbClr></a:solidFill>'

        def outline(alpha: str) -> str:
            return f'<a:ln w="18415"><a:solidFill><a:srgbClr val="0F1012">{alpha}</a:srgbClr></a:solidFill></a:ln>'

        styled_fill = (
            '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>'
            '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
        )
        cases = {
            "text on no fill": (
                shape(2, "Subtitle", "副标题", properties="<a:noFill/><a:ln><a:noFill/></a:ln>",
                      run_properties=translucent_text),
                72, True,
            ),
            "text on a text box": (shape(2, "Subtitle", "副标题", run_properties=translucent_text), 72, True),
            "opaque text": (shape(2, "Subtitle", "副标题", properties="<a:noFill/>"), 72, False),
            "outline on no fill": (
                shape(2, "Haze loop", "", properties="<a:noFill/>" + outline('<a:alpha val="28000"/>')),
                28, True,
            ),
            "opaque outline round translucent text": (
                shape(2, "Subtitle", "副标题", properties="<a:noFill/>" + outline(""),
                      run_properties=translucent_text),
                72, False,
            ),
            "text on a theme fill": (
                shape(2, "Subtitle", "副标题", run_properties=translucent_text, style=styled_fill),
                72, False,
            ),
        }
        for label, (shapes, percent, matches) in cases.items():
            with self.subTest(label):
                doc = self.deck(shapes, master=True, theme=STYLED_THEME)
                name = "Haze loop" if "Haze" in shapes else "Subtitle"
                self.assertIs(
                    self.check(doc, "ppt_shape_opacity", slide=1, shape_name=name, expected_opacity_percent=percent),
                    matches,
                )
                self.assertIs(
                    self.check(doc, "ppt_shape_transparency_present", slide=1, shape_name=name),
                    matches,
                )

    def test_the_opacity_is_read_off_the_fill_colour_alone(self) -> None:
        opaque = self.deck(
            shape(
                2, "Starter tip", "入门提示",
                properties='<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' + self.SHADOW,
            )
        )
        translucent = self.deck(
            shape(
                2, "Starter tip", "入门提示",
                properties='<a:solidFill><a:srgbClr val="4472C4"><a:alpha val="65000"/></a:srgbClr></a:solidFill>'
                + self.SHADOW,
            )
        )
        unfilled = self.deck(shape(2, "Starter tip", "入门提示", properties="<a:noFill/>" + self.SHADOW))
        self.assertEqual(ppt_shape_fill_opacities(self.shape_element(opaque)), [100.0])
        self.assertEqual(ppt_shape_fill_opacities(self.shape_element(translucent)), [65.0])
        self.assertEqual(ppt_shape_fill_opacities(self.shape_element(unfilled)), [])

    def test_a_relationship_nothing_names_is_not_live(self) -> None:
        web = (
            '<Relationship Id="{}" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/hyperlink" '
            'Target="https://example.com/{}" TargetMode="External"/>'
        )
        linked = shape(2, "Source", "来源").replace(
            'name="Source"/>',
            'name="Source"><a:hlinkClick r:id="rIdUsed"/></p:cNvPr>',
        )
        doc = self.deck(
            linked,
            slide_rels=web.format("rIdUsed", "used") + web.format("rIdLeft", "left"),
        )
        live = ppt_referenced_relationships(doc, doc.ppt_slide_path(1))
        self.assertEqual(sorted(live), ["rIdUsed"])

    def test_a_run_colour_is_its_fill_not_its_outline(self) -> None:
        def run(text: str, properties: str) -> str:
            return f"<a:r><a:rPr>{properties}</a:rPr><a:t>{text}</a:t></a:r>"

        outlined = run(
            "Anchor sleep",
            '<a:ln><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:ln>'
            '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>',
        )
        darker = run(
            "Anchor sleep",
            '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>',
        )
        plain = run("Recovery reserve", '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>')

        def two_runs(first: str) -> OpenXmlPackage:
            return self.deck(
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f"<p:spPr/><p:txBody><a:bodyPr/><a:p>{first}</a:p><a:p>{plain}</a:p>"
                "</p:txBody></p:sp>"
            )

        for first, same in ((outlined, True), (darker, False)):
            with self.subTest(same=same):
                self.assertTrue(
                    self.check(
                        two_runs(first), "ppt_two_run_scheme_color_same", slide=1,
                        first_text="Anchor sleep", second_text="Recovery reserve",
                        expected_same=same,
                    )
                )

    def test_an_opaque_fill_with_a_preset_shadow_is_not_transparent(self) -> None:
        opaque = self.deck(
            shape(
                2, "Starter tip", "入门提示",
                properties='<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' + self.SHADOW,
            )
        )
        self.assertFalse(self.check(opaque, "ppt_shape_transparency_present", slide=1, shape_name="Starter tip"))
        self.assertFalse(
            self.check(opaque, "ppt_shape_opacity", slide=1, shape_name="Starter tip", expected_opacity_percent=40)
        )
        self.assertTrue(
            self.check(opaque, "ppt_shape_opacity", slide=1, shape_name="Starter tip", expected_opacity_percent=100)
        )
        translucent = self.deck(
            shape(
                2, "Starter tip", "入门提示",
                properties='<a:solidFill><a:srgbClr val="4472C4"><a:alpha val="65000"/></a:srgbClr></a:solidFill>'
                + self.SHADOW,
            )
        )
        self.assertTrue(self.check(translucent, "ppt_shape_transparency_present", slide=1, shape_name="Starter tip"))

    def test_an_external_uri_nothing_links_to_is_not_on_the_slide(self) -> None:
        address = "https://www.nationalarchives.gov.uk/education/resources/first-world-war/"
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        box = slide.shapes.add_textbox(Cm(1), Cm(1), Cm(5), Cm(1))
        box.text_frame.text = "Source"
        slide.part.relate_to(address, RT.HYPERLINK, is_external=True)
        orphan = Path(self._temporary.name) / "orphan_link.pptx"
        presentation.save(orphan)
        box.text_frame.paragraphs[0].runs[0].hyperlink.address = address
        linked = Path(self._temporary.name) / "linked.pptx"
        presentation.save(linked)
        for path, found in ((orphan, False), (linked, True)):
            with self.subTest(path=path.name):
                self.assertIs(
                    self.check(OpenXmlPackage(path), "ppt_external_uri", slide=1, expected_uri=address),
                    found,
                )

    def test_an_external_uri_only_a_link_nobody_can_click_names_is_not_reached(self) -> None:
        address = "https://www.who.int/news"

        def linked(where: str) -> OpenXmlPackage:
            link = '<a:hlinkClick r:id="rIdLink"/>'
            runs = {
                "run": f'<a:r><a:rPr lang="en-US">{link}</a:rPr><a:t>WHO briefing</a:t></a:r>',
                "end mark": f'<a:r><a:rPr lang="en-US"/><a:t>WHO briefing</a:t></a:r><a:endParaRPr lang="en-US">{link}</a:endParaRPr>',
                "empty run": f'<a:r><a:rPr lang="en-US"/><a:t>WHO briefing</a:t></a:r><a:r><a:rPr lang="en-US">{link}</a:rPr><a:t></a:t></a:r>',
            }[where]
            box = (
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{CM}" y="{CM}"/><a:ext cx="{6 * CM}" cy="{CM}"/></a:xfrm></p:spPr>'
                f"<p:txBody><a:bodyPr/><a:p>{runs}</a:p></p:txBody></p:sp>"
            )
            target = f'<Relationship Id="rIdLink" Type="{R}/hyperlink" Target="{address}" TargetMode="External"/>'
            return self.deck(box, slide_rels=target)

        for where, reached in (("run", True), ("end mark", False), ("empty run", False)):
            with self.subTest(where=where):
                self.assertIs(self.check(linked(where), "ppt_external_uri", slide=1, expected_uri=address), reached)

    def test_a_site_named_without_a_scheme_is_reached_by_any_page_on_it(self) -> None:
        def linked(target: str) -> OpenXmlPackage:
            return self.deck(
                shape(2, "Source", "来源").replace(
                    'name="Source"/>', 'name="Source"><a:hlinkClick r:id="rIdWeb"/></p:cNvPr>'
                ),
                slide_rels=(
                    '<Relationship Id="rIdWeb" Type="http://schemas.openxmlformats.org/'
                    f'officeDocument/2006/relationships/hyperlink" Target="{target}" '
                    'TargetMode="External"/>'
                ),
            )

        page = "https://www.who.int/news-room/fact-sheets/detail/physical-activity"
        for target, expected, found in (
            (page, "who.int", True),
            (page, "www.who.int", True),
            ("https://who.int/", "www.who.int", True),
            ("https://evilwho.int/", "who.int", False),
            ("https://who.int.example.com/", "who.int", False),
            ("mailto:office@who.int", "who.int", False),
            (page, "https://www.who.int", False),
            ("https://planning.dc.gov/news", "https://planning.dc.gov/", False),
            ("https://planning.dc.gov", "https://planning.dc.gov/", True),
            ("https://www.who.int/news-room", "www.who.int/news-room/", True),
            ("https://www.who.int/news-room/other", "www.who.int/news-room", False),
        ):
            with self.subTest(target=target, expected=expected):
                self.assertIs(
                    self.check(linked(target), "ppt_external_uri", slide=1, expected_uri=expected),
                    found,
                )


    STYLE = (
        '<p:style><a:lnRef idx="2"><a:schemeClr val="accent2"/></a:lnRef>'
        '<a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef>'
        '<a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
    )

    def test_a_style_overridden_by_direct_formatting_is_not_shown(self) -> None:
        overridden = self.deck(
            shape(
                2, "Pause card", "暂停交易",
                properties='<a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill>'
                '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
                style=self.STYLE,
            )
        )
        styled = self.deck(
            shape(2, "Pause card", "暂停交易", properties='<a:ln w="19050"/>', style=self.STYLE)
        )
        for doc, shown in ((overridden, False), (styled, True)):
            with self.subTest(shown=shown):
                self.assertIs(
                    self.check(
                        doc, "ppt_shape_style", slide=1, shape_name="Pause card", expected_scheme_color="accent2"
                    ),
                    shown,
                )

    def test_a_direct_fill_of_the_style_colour_shows_the_style(self) -> None:
        def styled(properties: str, style: str = "") -> OpenXmlPackage:
            return self.deck(
                shape(2, "Pause card", "暂停交易", properties=properties, style=style or self.STYLE),
                master=True,
            )

        def solid(color: str) -> str:
            return f"<a:solidFill>{color}</a:solidFill>"

        themed = '<a:schemeClr val="accent2"/>'
        literal = '<a:srgbClr val="ED7D31"/>'
        cases = {
            "theme swatch": (solid(themed) + f"<a:ln>{solid(themed)}</a:ln>", True),
            "its hex": (solid(literal) + f"<a:ln>{solid(literal)}</a:ln>", True),
            "another colour": (solid('<a:srgbClr val="7F7F7F"/>'), False),
            "darkened": (solid('<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>'), False),
            "translucent": (solid('<a:srgbClr val="ED7D31"><a:alpha val="40000"/></a:srgbClr>'), False),
            "no fill": ("<a:noFill/>", False),
            "no line": ("<a:ln><a:noFill/></a:ln>", False),
            "gradient": ("<a:gradFill/>", False),
        }
        for label, (properties, shown) in cases.items():
            with self.subTest(label):
                self.assertIs(
                    self.check(
                        styled(properties), "ppt_shape_style", slide=1, shape_name="Pause card",
                        expected_scheme_color="accent2",
                    ),
                    shown,
                )

    def test_a_theme_style_written_out_shows_the_style(self) -> None:
        """LibreOffice saves a shape drawn from a style reference with the style resolved into ``p:spPr``."""
        style = (
            '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
            '<a:fillRef idx="{fill}"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
        )

        def gradient(
            colors: tuple[str, ...], positions: tuple[int, ...] = (0, 50000, 100000), angle: int = 5400000
        ) -> str:
            stops = "".join(
                f'<a:gs pos="{position}"><a:srgbClr val="{color}"/></a:gs>'
                for position, color in zip(positions, colors, strict=True)
            )
            return f'<a:gradFill rotWithShape="0"><a:gsLst>{stops}</a:gsLst><a:lin ang="{angle}"/></a:gradFill>'

        def line(color: str) -> str:
            return f'<a:ln><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln>'

        written = ("5484BF", "2774BB", "1D68AC")
        styled, colorless = STYLED_THEME, COLORLESS_LINE_THEME
        cases = {
            "the style by reference": ("", "2", styled, True),
            "the gradient style written out": (gradient(written) + line("2A72B4"), "2", styled, True),
            "the gradient with its line left to the reference": (gradient(written), "2", styled, True),
            "the plain style written out": ('<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>', "1", styled, True),
            "a gradient of another colour": (gradient(("F4B183", "ED7D31", "C55A11")), "2", styled, False),
            "stops moved": (gradient(written, positions=(0, 35000, 100000)), "2", styled, False),
            "running another way": (gradient(written, angle=16200000), "2", styled, False),
            "two stops": (gradient(("5484BF", "1D68AC"), positions=(0, 100000)), "2", styled, False),
            "a gradient for a plain style": (gradient(written), "1", styled, False),
            "the line in another colour": (gradient(written) + line("ED7D31"), "2", styled, False),
            "a darker shade for a plain style": (
                '<a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>', "1", styled, False
            ),
            "a shaded line under a colourless line style": (line("2A72B4"), "1", colorless, True),
            "another colour under a colourless line style": (line("ED7D31"), "1", colorless, False),
            "no line under a colourless line style": ("<a:ln><a:noFill/></a:ln>", "1", colorless, False),
        }
        for label, (properties, fill, theme, shown) in cases.items():
            with self.subTest(label):
                doc = self.deck(
                    shape(2, "Reserve", "预留座位", properties=properties, style=style.format(fill=fill)),
                    master=True,
                    theme=theme,
                )
                self.assertIs(
                    self.check(doc, "ppt_shape_style", slide=1, shape_name="Reserve", expected_scheme_color="accent1"),
                    shown,
                )

    def test_a_pale_stop_written_out_keeps_the_hue_of_the_style_colour(self) -> None:
        """A tint towards white keeps the reference colour's hue, however pale the stop LibreOffice writes."""
        theme = THEME.replace("2F75B5", "4F81BD").replace(
            "<a:fillStyleLst/>",
            '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:gradFill rotWithShape="1"><a:gsLst>'
            '<a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/><a:satMod val="300000"/></a:schemeClr></a:gs>'
            '<a:gs pos="35000"><a:schemeClr val="phClr"><a:tint val="37000"/><a:satMod val="300000"/></a:schemeClr></a:gs>'
            '<a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/><a:satMod val="350000"/></a:schemeClr>'
            '</a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill></a:fillStyleLst>',
        ).replace(
            '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>',
            '<a:ln w="6350"><a:prstDash val="solid"/></a:ln>',
        )
        style = (
            '<p:style><a:lnRef idx="1"><a:schemeClr val="{color}"/></a:lnRef>'
            '<a:fillRef idx="{fill}"><a:schemeClr val="{color}"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="{color}"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
        )

        def written(colors: tuple[str, str, str], line: str) -> str:
            stops = "".join(
                f'<a:gs pos="{position}"><a:srgbClr val="{color}"/></a:gs>'
                for position, color in zip((0, 35000, 100000), colors, strict=True)
            )
            return (
                f'<a:gradFill rotWithShape="0"><a:gsLst>{stops}</a:gsLst><a:lin ang="16200000"/></a:gradFill>'
                f'<a:ln><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>'
            )

        cases = {
            "the stops LibreOffice writes": (written(("A4C1FF", "BFD4FE", "E5EFFF"), "4F81BD"), "accent1", "2", True),
            "pale stops of another hue": (written(("FFC9A4", "FED8BF", "FFEDE5"), "4F81BD"), "accent1", "2", False),
            "a grey last stop": (written(("A4C1FF", "BFD4FE", "999999"), "4F81BD"), "accent1", "2", False),
            "a white style's line shaded to a light grey": ('<a:ln><a:solidFill><a:srgbClr val="F9F9F9"/></a:solidFill></a:ln>', "lt1", "1", True),
            "a white style's line in black": ('<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>', "lt1", "1", False),
        }
        for label, (properties, color, fill, shown) in cases.items():
            with self.subTest(label):
                doc = self.deck(
                    shape(2, "Card", "Card", properties=properties, style=style.format(color=color, fill=fill)),
                    master=True,
                    theme=theme,
                )
                self.assertIs(
                    self.check(doc, "ppt_shape_style", slide=1, shape_name="Card", expected_scheme_color=color),
                    shown,
                )

    def test_a_style_reference_that_paints_nothing_is_not_shown(self) -> None:
        def style(line: str, fill: str) -> str:
            return (
                f'<p:style><a:lnRef idx="{line}"><a:schemeClr val="accent2"/></a:lnRef>'
                f'<a:fillRef idx="{fill}"><a:schemeClr val="accent2"/></a:fillRef>'
                '<a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef>'
                '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
            )

        for line, fill, shown in (("2", "1", True), ("2", "0", False), ("0", "1", False), ("2", "1000", False)):
            with self.subTest(line=line, fill=fill):
                doc = self.deck(shape(2, "Pause card", "暂停交易", style=style(line, fill)), master=True)
                self.assertIs(
                    self.check(
                        doc, "ppt_shape_style", slide=1, shape_name="Pause card", expected_scheme_color="accent2"
                    ),
                    shown,
                )

    def test_only_a_reference_that_paints_has_to_name_the_colour(self) -> None:
        """A stated fill, line or effect list replaces its reference's colour, which LibreOffice never rewrites."""
        theme = THEME.replace(
            "</a:lnStyleLst>",
            "</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
            '<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000">'
            '<a:schemeClr val="phClr"/></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>',
        )

        def style(token: str, effect: str = "1") -> str:
            return (
                f'<p:style><a:lnRef idx="2"><a:schemeClr val="{token}"/></a:lnRef>'
                f'<a:fillRef idx="1"><a:schemeClr val="{token}"/></a:fillRef>'
                f'<a:effectRef idx="{effect}"><a:schemeClr val="{token}"/></a:effectRef>'
                '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
            )

        accent2 = '<a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill>'
        both = accent2 + f"<a:ln>{accent2}</a:ln>"
        cases = {
            "fill and line stated over another colour's references": (both, style("accent1"), True),
            "the fill left to another colour's reference": (f"<a:ln>{accent2}</a:ln>", style("accent1"), False),
            "the line left to another colour's reference": (accent2 + '<a:ln w="12700"/>', style("accent1"), False),
            "a phClr shadow left to another colour's reference": (both, style("accent1", effect="2"), False),
            "a phClr shadow replaced by the shape's own effects": (
                both + "<a:effectLst/>", style("accent1", effect="2"), True,
            ),
            "every reference painting the colour": ("", style("accent2", effect="2"), True),
        }
        for label, (properties, styled, shown) in cases.items():
            with self.subTest(label):
                doc = self.deck(
                    shape(2, "Pause card", "暂停交易", properties=properties, style=styled), master=True, theme=theme
                )
                self.assertIs(
                    self.check(
                        doc, "ppt_shape_style", slide=1, shape_name="Pause card", expected_scheme_color="accent2"
                    ),
                    shown,
                )

    def test_a_shape_stating_two_styles_is_not_styled(self) -> None:
        doc = self.deck(shape(2, "Pause card", "暂停交易", style=self.STYLE + self.STYLE), master=True)
        self.assertFalse(
            self.check(doc, "ppt_shape_style", slide=1, shape_name="Pause card", expected_scheme_color="accent2")
        )

    def test_an_outline_width_counts_only_on_a_drawn_line(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        box = slide.shapes.add_textbox(Cm(1), Cm(1), Cm(6), Cm(2))
        box.text_frame.text = "Field Methods"
        box.line.width = Pt(2.25)
        undrawn = Path(self._temporary.name) / "undrawn_outline.pptx"
        presentation.save(undrawn)
        box.line.color.rgb = RGBColor(0x2F, 0x75, 0xB5)
        drawn = Path(self._temporary.name) / "drawn_outline.pptx"
        presentation.save(drawn)
        for path, width_drawn in ((undrawn, False), (drawn, True)):
            with self.subTest(path=path.name):
                self.assertIs(
                    self.check(
                        OpenXmlPackage(path), "ppt_shape_outline_width", slide=1,
                        shape_name="Field Methods", expected_width_points=2.25,
                    ),
                    width_drawn,
                )
        unfilled = self.deck(
            shape(2, "Field Methods", "野外方法", properties='<a:ln w="28575"><a:noFill/></a:ln>')
        )
        self.assertFalse(
            self.check(
                unfilled, "ppt_shape_outline_width", slide=1, shape_name="Field Methods", expected_width_points=2.25
            )
        )

    def test_a_referenced_theme_line_draws_the_outline(self) -> None:
        widened = self.deck(
            shape(2, "Card", "卡片", properties='<a:ln w="28575"/>', style=self.STYLE), master=True
        )
        themed = self.deck(shape(2, "Card", "卡片", style=self.STYLE), master=True)
        self.assertTrue(
            self.check(widened, "ppt_shape_outline_width", slide=1, shape_name="Card", expected_width_points=2.25)
        )
        self.assertTrue(
            self.check(themed, "ppt_shape_outline_width", slide=1, shape_name="Card", expected_width_points=1)
        )

    def test_a_theme_swatch_is_the_colour_it_shows(self) -> None:
        def run(text: str, fill: str) -> str:
            return f"<a:r><a:rPr><a:solidFill>{fill}</a:solidFill></a:rPr><a:t>{text}</a:t></a:r>"

        themed = run("Anchor sleep", '<a:schemeClr val="accent1"/>')
        darker = run("Anchor sleep", '<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>')
        literal = run("Recovery reserve", '<a:srgbClr val="2F75B5"/>')

        def two_runs(first: str) -> OpenXmlPackage:
            return self.deck(
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f"<p:spPr/><p:txBody><a:bodyPr/><a:p>{first}</a:p><a:p>{literal}</a:p>"
                "</p:txBody></p:sp>",
                master=True,
            )

        for first, same in ((themed, True), (darker, False)):
            with self.subTest(same=same):
                self.assertTrue(
                    self.check(
                        two_runs(first), "ppt_two_run_scheme_color_same", slide=1,
                        first_text="Anchor sleep", second_text="Recovery reserve",
                        expected_same=same,
                    )
                )
        filled = self.deck(
            shape(2, "Card", "卡片", properties='<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'),
            master=True,
        )
        self.assertTrue(
            self.check(filled, "ppt_slide_shape_fill_color", slide=1, shape_name="Card", expected_color="2F75B5")
        )
        # The hex accent 1 renders as, which LibreOffice writes for the swatch, answers to the slot.
        written_out = self.deck(
            shape(
                2, "Card", "卡片",
                properties='<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>'
                '<a:ln w="12700"><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill></a:ln>',
            ),
            master=True,
        )
        for name in ("ppt_slide_shape_fill_color", "ppt_slide_shape_outline_color"):
            with self.subTest(name=name):
                self.assertTrue(self.check(written_out, name, slide=1, shape_name="Card", expected_color="accent1"))
                self.assertFalse(self.check(written_out, name, slide=1, shape_name="Card", expected_color="accent2"))

    def test_two_runs_agree_on_a_swatch_within_the_rounding_of_its_modifiers(self) -> None:
        """Text 1 lightened 50% computes to 808080; PowerPoint shows and writes 7F7F7F for it."""
        def run(text: str, fill: str) -> str:
            return f"<a:r><a:rPr><a:solidFill>{fill}</a:solidFill></a:rPr><a:t>{text}</a:t></a:r>"

        swatch = run("甲号", '<a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr>')

        def two_runs(second: str) -> OpenXmlPackage:
            return self.deck(
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f"<p:spPr/><p:txBody><a:bodyPr/><a:p>{swatch}</a:p><a:p>{run('乙号', second)}</a:p>"
                "</p:txBody></p:sp>",
                master=True,
            )

        for second, same in (('<a:srgbClr val="7F7F7F"/>', True), ('<a:srgbClr val="7C7C7C"/>', False)):
            for expected in (True, False):
                with self.subTest(second=second, expected=expected):
                    self.assertIs(
                        self.check(
                            two_runs(second), "ppt_two_run_scheme_color_same", slide=1,
                            first_text="甲号", second_text="乙号", expected_same=expected,
                        ),
                        same is expected,
                    )

    def test_a_label_names_the_run_it_is_before_one_mentioning_it(self) -> None:
        def run(text: str, fill: str) -> str:
            return f"<a:r><a:rPr><a:solidFill>{fill}</a:solidFill></a:rPr><a:t>{text}</a:t></a:r>"

        subtitle = run(
            "A calm operating view for briefs and reviews",
            '<a:schemeClr val="accent1"><a:tint val="65000"/></a:schemeClr>',
        )

        def deck(schedule: str) -> OpenXmlPackage:
            labels = run("BRIEF", '<a:schemeClr val="accent1"/>') + run("SCHEDULE", schedule)
            return self.deck(
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f"<p:spPr/><p:txBody><a:bodyPr/><a:p>{subtitle}</a:p><a:p>{labels}</a:p>"
                "</p:txBody></p:sp>",
                master=True,
            )

        for schedule, same in (('<a:schemeClr val="accent1"/>', True), ('<a:schemeClr val="accent2"/>', False)):
            with self.subTest(same=same):
                self.assertIs(
                    self.check(
                        deck(schedule), "ppt_two_run_scheme_color_same", slide=1,
                        first_text="BRIEF", second_text="SCHEDULE", expected_same=True,
                    ),
                    same,
                )
        self.assertTrue(
            self.check(
                deck('<a:schemeClr val="accent2"/>'), "ppt_two_run_scheme_color_same", slide=1,
                first_text="operating view", second_text="SCHEDULE", expected_same=False,
            )
        )

    def test_shapes_stacked_on_one_spot_are_not_distributed(self) -> None:
        names = ["Gate A", "Club Tent", "Merch Table"]
        stacked = "".join(
            shape(10 + index, name, name, x=3 * CM, width=4 * CM) for index, name in enumerate(names)
        )
        spaced = "".join(
            shape(10 + index, name, name, x=index * 5 * CM, width=4 * CM) for index, name in enumerate(names)
        )
        for shapes, distributed in ((stacked, False), (spaced, True)):
            with self.subTest(distributed=distributed):
                self.assertIs(
                    self.check(
                        self.deck(shapes), "ppt_shapes_evenly_distributed", slide=1,
                        axis="horizontal", shape_names=names,
                    ),
                    distributed,
                )

    def test_a_style_reference_paints_what_the_shape_does_not_state(self) -> None:
        theme = STYLED_THEME.replace(
            "</a:lnStyleLst>",
            "</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
            f"<a:effectStyle>{self.SHADOW}</a:effectStyle></a:effectStyleLst>",
        )
        style = (
            '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
            '<a:fillRef idx="2"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
        )
        styled = self.deck(shape(2, "Card", "卡片", style=style), master=True, theme=theme)
        # The second fill style is a gradient of accent 1, the first line style accent 1
        # shaded, and the second effect style a shadow.
        self.assertTrue(self.check(styled, "ppt_shape_fill", slide=1, shape_name="Card", fill_kind="gradient"))
        self.assertFalse(self.check(styled, "ppt_shape_fill", slide=1, shape_name="Card", fill_kind="none"))
        self.assertTrue(self.check(styled, "ppt_slide_has_shape_fill", slide=1, fill_kind="gradient"))
        # The gradient's colours are the tints its stops render accent 1 (2F75B5) as, and the
        # line is accent 1 shaded: what LibreOffice writes out when it saves the shape.
        for color, painted in (("A0B8DE", True), ("80A0D1", True), ("accent1", False), ("accent2", False)):
            with self.subTest(fill=color):
                self.assertIs(
                    self.check(styled, "ppt_slide_shape_fill_color", slide=1, shape_name="Card", expected_color=color),
                    painted,
                )
        for color, painted in (("2B73B4", True), ("accent1", False)):
            with self.subTest(outline=color):
                self.assertIs(
                    self.check(styled, "ppt_slide_shape_outline_color", slide=1, shape_name="Card", expected_color=color),
                    painted,
                )
        written_out = self.deck(
            shape(
                2, "Card", "卡片", style=style,
                properties=(
                    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="A0B8DE"/></a:gs>'
                    '<a:gs pos="100000"><a:srgbClr val="80A0D1"/></a:gs></a:gsLst></a:gradFill>'
                    '<a:ln><a:solidFill><a:srgbClr val="2B73B4"/></a:solidFill></a:ln>'
                ),
            ),
            master=True, theme=theme,
        )
        for name, color in (("ppt_slide_shape_fill_color", "A0B8DE"), ("ppt_slide_shape_outline_color", "2B73B4")):
            with self.subTest(written_out=name):
                self.assertTrue(self.check(written_out, name, slide=1, shape_name="Card", expected_color=color))
                self.assertFalse(self.check(written_out, name, slide=1, shape_name="Card", expected_color="accent1"))
        self.assertTrue(self.check(styled, "ppt_shape_effect", slide=1, shape_name="Card", effect_kind="shadow"))
        self.assertTrue(self.check(styled, "ppt_shape_opacity", slide=1, shape_name="Card", expected_opacity_percent=100))
        # What the shape states replaces its style: no shadow, no line, a solid fill.
        overridden = self.deck(
            shape(
                2, "Card", "卡片", style=style,
                properties='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/>',
            ),
            master=True, theme=theme,
        )
        self.assertTrue(self.check(overridden, "ppt_shape_fill", slide=1, shape_name="Card", fill_kind="solid"))
        self.assertFalse(
            self.check(overridden, "ppt_slide_shape_fill_color", slide=1, shape_name="Card", expected_color="accent1")
        )
        self.assertFalse(
            self.check(overridden, "ppt_slide_shape_outline_color", slide=1, shape_name="Card", expected_color="accent1")
        )
        self.assertFalse(self.check(overridden, "ppt_shape_effect", slide=1, shape_name="Card", effect_kind="shadow"))
        # A text box with neither a fill nor a style reference is unfilled.
        plain = self.deck(shape(2, "Card", "卡片"), master=True, theme=theme)
        self.assertTrue(self.check(plain, "ppt_shape_fill", slide=1, shape_name="Card", fill_kind="none"))

    def test_a_python_pptx_autoshape_is_drawn_from_its_style(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        box = slide.shapes.add_shape(1, Cm(1), Cm(1), Cm(4), Cm(2))
        box.text = "Box"
        path = Path(self._temporary.name) / "autoshape.pptx"
        presentation.save(path)
        with OpenXmlPackage(path) as doc:
            self.assertTrue(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Box", fill_kind="gradient"))
            # The style's gradient and line render as tints and a shade of accent 1 (4F81BD),
            # not as accent 1 itself.
            for name, color, painted in (
                ("ppt_slide_shape_fill_color", "3F80CE", True),
                ("ppt_slide_shape_fill_color", "accent1", False),
                ("ppt_slide_shape_outline_color", "4B7EBC", True),
                ("ppt_slide_shape_outline_color", "accent1", False),
            ):
                with self.subTest(name=name, color=color):
                    self.assertIs(
                        self.check(doc, name, slide=1, shape_name="Box", expected_color=color), painted
                    )
            self.assertTrue(self.check(doc, "ppt_shape_effect", slide=1, shape_name="Box", effect_kind="shadow"))

    def test_a_picture_is_as_transparent_as_its_image(self) -> None:
        def blip(amount: str) -> str:
            return f'<a:blip r:embed="rIdImage">{amount}</a:blip><a:stretch><a:fillRect/></a:stretch>'

        faded = '<a:alphaModFix amt="60000"/>'
        picture = (
            '<p:pic><p:nvPicPr><p:cNvPr id="2" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill>{blip(faded)}</p:blipFill><p:spPr><a:prstGeom prst="rect"/></p:spPr></p:pic>'
        )
        filled = shape(3, "Framed", "相框", properties=f"<a:blipFill>{blip(faded)}</a:blipFill>")
        opaque = shape(4, "Opaque", "不透明", properties=f"<a:blipFill>{blip('')}</a:blipFill>")
        doc = self.deck(picture + filled + opaque)
        for name in ("Photo", "Framed"):
            with self.subTest(name):
                self.assertTrue(self.check(doc, "ppt_shape_opacity", slide=1, shape_name=name, expected_opacity_percent=60))
                self.assertTrue(self.check(doc, "ppt_shape_transparency_present", slide=1, shape_name=name))
        self.assertFalse(self.check(doc, "ppt_shape_transparency_present", slide=1, shape_name="Opaque"))
        self.assertTrue(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Framed", fill_kind="picture"))

    def test_only_the_branch_powerpoint_takes_is_selected(self) -> None:
        def card(fill: str) -> str:
            return shape(2, "Card", "卡片", properties=f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>')

        doc = self.deck(
            f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:p14="{P14}"><mc:Choice Requires="p14">'
            f'{card("FF0000")}</mc:Choice><mc:Fallback>{card("00FF00")}</mc:Fallback></mc:AlternateContent>'
        )
        self.assertTrue(self.check(doc, "ppt_slide_shape_fill_color", slide=1, shape_name="Card", expected_color="FF0000"))
        self.assertFalse(self.check(doc, "ppt_slide_shape_fill_color", slide=1, shape_name="Card", expected_color="00FF00"))
        self.assertFalse(self.check(doc, "ppt_slide_shape_fill_color", slide=1, expected_color="00FF00"))
        self.assertTrue(self.check(doc, "ppt_shape_fill", slide=1, shape_name="Card", fill_kind="solid"))

    def test_a_theme_font_reference_is_the_face_it_names(self) -> None:
        theme = THEME.replace(
            "<a:fmtScheme",
            '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/>'
            '<a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/><a:ea typeface=""/>'
            '<a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme',
        )

        def runs(second_face: str) -> OpenXmlPackage:
            return self.deck(
                shape(2, "First", "Opening", run_properties='<a:latin typeface="+mn-lt"/>')
                + shape(3, "Second", "Closing", run_properties=f'<a:latin typeface="{second_face}"/>'),
                master=True, theme=theme,
            )

        for face, same in (("Aptos", True), ("+mn-lt", True), ("+mj-lt", False), ("Calibri", False)):
            with self.subTest(face=face):
                self.assertTrue(
                    self.check(
                        runs(face), "ppt_two_run_font_same", slide=1, first_text="Opening",
                        second_text="Closing", font_script="latin", expected_same=same,
                    )
                )

    def test_two_runs_are_compared_as_they_render(self) -> None:
        theme = THEME.replace(
            "<a:fmtScheme",
            '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/>'
            '<a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/><a:ea typeface=""/>'
            '<a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme',
        )

        def text_box(identifier: int, text: str, run_properties: str, list_style: str = "") -> str:
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="Box {identifier}"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
                f"</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle>{list_style}</a:lstStyle>"
                f"<a:p><a:r>{run_properties}<a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"
            )

        # The first run states nothing: its list style sizes and colours it, the theme sets its face.
        inherited = text_box(
            2, "Opening", "<a:rPr/>",
            '<a:lvl1pPr><a:defRPr sz="2400"><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill></a:defRPr></a:lvl1pPr>',
        )

        def compared(name: str, run_properties: str, **params: object) -> bool:
            doc = self.deck(inherited + text_box(3, "Closing", run_properties), master=True, theme=theme)
            return self.check(doc, name, slide=1, first_text="Opening", second_text="Closing", **params)

        cases = (
            ("ppt_two_run_font_same", '<a:rPr><a:latin typeface="Aptos"/></a:rPr>', True, {"font_script": "latin"}),
            ("ppt_two_run_font_same", '<a:rPr><a:latin typeface="Calibri"/></a:rPr>', False, {"font_script": "latin"}),
            ("ppt_two_run_font_size_same", '<a:rPr sz="2400"/>', True, {}),
            ("ppt_two_run_font_size_same", "<a:rPr/>", False, {}),
            (
                "ppt_two_run_scheme_color_same",
                '<a:rPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr>', True, {},
            ),
            ("ppt_two_run_scheme_color_same", '<a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>', False, {}),
        )
        for name, run_properties, same, params in cases:
            with self.subTest(name=name, run=run_properties):
                self.assertTrue(compared(name, run_properties, expected_same=same, **params))
                self.assertFalse(compared(name, run_properties, expected_same=not same, **params))

    def test_a_text_split_across_runs_is_compared_as_its_runs_draw_it(self) -> None:
        def text_box(identifier: int, runs: list[tuple[str, str]]) -> str:
            drawn = "".join(f"<a:r><a:rPr{attributes}/><a:t>{text}</a:t></a:r>" for text, attributes in runs)
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="Box {identifier}"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
                f"</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{drawn}</a:p></p:txBody></p:sp>"
            )

        def compared(first: list[tuple[str, str]], name: str, **params: object) -> list[bool]:
            # LibreOffice saves text mixing Chinese and Latin as one run per script.
            second = text_box(3, [("Q4", ' lang="en-US" sz="2400"'), ("季度目标", ' lang="zh-CN" sz="2400"')])
            doc = self.deck(text_box(2, first) + second)
            return [
                self.check(
                    doc, name, slide=1, first_text="2024年销售额", second_text="Q4季度目标", expected_same=same, **params
                )
                for same in (True, False)
            ]

        split = [("2024", ' lang="en-US" sz="2400"'), ("年销售额", ' lang="zh-CN" sz="2400"')]
        self.assertEqual(compared(split, "ppt_two_run_font_size_same"), [True, False])
        self.assertEqual(compared([("2024年销售额", ' sz="1800"')], "ppt_two_run_font_size_same"), [False, True])
        # The runs of one text set at two sizes give it no one size to compare.
        uneven = [("2024", ' sz="2400"'), ("年销售额", ' sz="1800"')]
        self.assertEqual(compared(uneven, "ppt_two_run_font_size_same"), [False, False])
        # A place whose runs say exactly the text names it before a longer sentence holding it.
        self.assertEqual(
            compared([("2024年销售额增长", ' sz="1200"')], "ppt_two_run_font_size_same"), [False, True]
        )
        doc = self.deck(
            text_box(2, [("2024年销售额增长", ' sz="1200"')])
            + text_box(4, split)
            + text_box(3, [("Q4", ' sz="2400"'), ("季度目标", ' sz="2400"')])
        )
        self.assertTrue(
            self.check(
                doc, "ppt_two_run_font_size_same", slide=1, first_text="2024年销售额",
                second_text="Q4季度目标", expected_same=True,
            )
        )

    def test_a_face_is_read_off_the_runs_that_draw_its_script(self) -> None:
        def text_box(identifier: int, runs: list[tuple[str, str]]) -> str:
            drawn = "".join(f"<a:r><a:rPr>{faces}</a:rPr><a:t>{text}</a:t></a:r>" for text, faces in runs)
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="Box {identifier}"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
                f"</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{drawn}</a:p></p:txBody></p:sp>"
            )

        # Arial was given to the digits alone: the Chinese run's Latin face draws nothing.
        first = text_box(2, [
            ("2024", '<a:latin typeface="Arial"/>'),
            ("年销售额", '<a:latin typeface="Calibri"/><a:ea typeface="黑体"/>'),
        ])
        second = text_box(3, [
            ("Q4", '<a:latin typeface="Arial"/>'),
            ("季度目标", '<a:latin typeface="Times New Roman"/><a:ea typeface="黑体"/>'),
        ])
        doc = self.deck(first + second)
        for script in ("latin", "east_asian"):
            with self.subTest(script=script):
                for same in (True, False):
                    self.assertIs(
                        self.check(
                            doc, "ppt_two_run_font_same", slide=1, first_text="2024年销售额",
                            second_text="Q4季度目标", font_script=script, expected_same=same,
                        ),
                        same,
                    )

    def test_an_arrowhead_on_an_undrawn_line_is_not_shown(self) -> None:
        def line(outline_fill: str, style: str = "") -> str:
            return (
                '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="Arrow"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
                '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="0"/></a:xfrm>'
                f'<a:prstGeom prst="straightConnector1"/><a:ln w="12700">{outline_fill}<a:tailEnd type="triangle"/>'
                f"</a:ln></p:spPr>{style}</p:cxnSp>"
            )

        line_reference = '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></p:style>'
        cases = (
            ('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>', "", True),
            ("<a:noFill/>", line_reference, False),
            ("", line_reference, True),
            ("", "", False),
        )
        for outline_fill, style, shown in cases:
            with self.subTest(outline_fill=outline_fill, style=style):
                doc = self.deck(line(outline_fill, style), master=True)
                self.assertIs(
                    self.check(doc, "ppt_line_arrowhead", slide=1, end="tail", expected_type="triangle"), shown
                )

    def test_an_arc_and_an_open_freeform_carry_arrowheads(self) -> None:
        outline = '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>'
        open_path = '<a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo></a:path></a:pathLst></a:custGeom>'
        closed_path = open_path.replace("</a:lnTo></a:path>", "</a:lnTo><a:close/></a:path>")
        cases = (
            ('<a:prstGeom prst="arc"/>', True),
            ('<a:prstGeom prst="curvedConnector3"/>', True),
            (open_path, True),
            (closed_path, False),
            ('<a:prstGeom prst="rect"/>', False),
        )
        for geometry, shown in cases:
            with self.subTest(geometry=geometry[:40]):
                doc = self.deck(shape(2, "Arrow", "", properties=geometry + outline))
                self.assertIs(self.check(doc, "ppt_line_arrowhead", slide=1, expected_type="triangle"), shown)

    def test_a_shape_effect_has_to_draw_something(self) -> None:
        front = '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
        turned = '<a:scene3d><a:camera prst="isometricOffAxis2Left"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
        cases = (
            ("three_d", front, False),
            ("three_d", turned, True),
            ("three_d", front + '<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>', True),
            ("bevel", front + "<a:sp3d><a:bevelB/></a:sp3d>", False),
            ("glow", '<a:effectLst><a:glow rad="0"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>', False),
            ("glow", '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>', True),
            ("shadow", '<a:effectLst><a:outerShdw><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>', False),
            (
                "shadow",
                '<a:effectLst><a:outerShdw blurRad="50800" dist="38100"><a:srgbClr val="000000">'
                '<a:alpha val="0"/></a:srgbClr></a:outerShdw></a:effectLst>',
                False,
            ),
            ("shadow", self.SHADOW, True),
        )
        for kind, properties, shown in cases:
            with self.subTest(kind=kind, properties=properties):
                doc = self.deck(shape(2, "Card", "卡片", properties=properties))
                self.assertIs(self.check(doc, "ppt_shape_effect", slide=1, shape_name="Card", effect_kind=kind), shown)


P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def transformed_shape(identifier: int, name: str, *, xfrm_attributes: str = "", properties: str = "",
                      style: str = "", x: int = 0, y: int = 0, width: int = CM, height: int = CM) -> str:
    """A text-free shape stating its transform attributes and outline."""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm{xfrm_attributes}><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{properties}</p:spPr>{style}</p:sp>'
    )


class ShapeTransformAndGroupingTests(unittest.TestCase):
    """Rotation, flips, dashes and grouping read what PowerPoint draws."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "transforms.pptx"
        line_reference = '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></p:style>'
        solid_line = '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>{dash}</a:ln>'
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="Cluster"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm rot="600000"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr>'
            + transformed_shape(31, "Card A")
            + '<p:pic><p:nvPicPr><p:cNvPr id="32" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill/>'
            '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic>'
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="33" name="Chart frame"/><p:cNvGraphicFramePr/>'
            '<p:nvPr/></p:nvGraphicFramePr><p:xfrm flipV="1"><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="x"/></a:graphic></p:graphicFrame></p:grpSp>'
        )
        alternate = (
            f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:p14="{P14}"><mc:Choice Requires="p14">'
            + transformed_shape(40, "Choice box", xfrm_attributes=' rot="2700000"')
            + "</mc:Choice><mc:Fallback>"
            + transformed_shape(41, "Fallback box", xfrm_attributes=' rot="2700000"')
            + "</mc:Fallback></mc:AlternateContent>"
        )
        title = (
            '<p:sp><p:nvSpPr><p:cNvPr id="50" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr>'
            "</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Heading</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        shapes = (
            transformed_shape(
                10, "Turned", xfrm_attributes=' rot="1800000" flipH="1"',
                properties=solid_line.format(dash='<a:prstDash val="sysDot"/>'),
            )
            + transformed_shape(11, "Styled", style=line_reference)
            + transformed_shape(12, "Unlined", properties='<a:ln><a:noFill/><a:prstDash val="dash"/></a:ln>')
            + transformed_shape(
                13, "Custom", properties=solid_line.format(dash='<a:custDash><a:ds d="1" sp="1"/></a:custDash>')
            )
            + transformed_shape(20, "Left A", x=CM, width=2 * CM)
            + transformed_shape(21, "Left B", x=CM, width=4 * CM)
            + transformed_shape(22, "Right A", x=3 * CM, width=2 * CM, y=2 * CM, height=2 * CM)
            + group + alternate + title
        )
        slide = f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>'
        layout_title = (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/>'
            '</p:nvPr></p:nvSpPr><p:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="10" cy="10"/>'
            "</a:xfrm></p:spPr></p:sp>"
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rIdOne"/></p:sldIdLst></p:presentation>',
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(relationship("rIdOne", "slide", "slides/slide1.xml")),
            )
            archive.writestr("ppt/slides/slide1.xml", slide)
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml")),
            )
            archive.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f"<p:sldLayout {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{layout_title}"
                "</p:spTree></p:cSld></p:sldLayout>",
            )
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
            )
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f'<p:sldMaster {NS}><p:cSld><p:spTree/></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'
                "</p:sldMaster>",
            )
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(relationship("rIdTheme", "theme", "../theme/theme1.xml")),
            )
            archive.writestr("ppt/theme/theme1.xml", THEME.replace(
                '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>',
                '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="lgDash"/></a:ln>',
            ))
        self.doc = OpenXmlPackage(path)
        self.addCleanup(self.doc.close)

    def check(self, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        return spec.evaluate(self.doc, RuleDefinition(name, params, id="test", error_message="test"), None)

    def target(self, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        return spec.target(self.doc, RuleDefinition(name, params, id="test", error_message="test"))

    def test_rotation_and_flip_are_read_from_every_kind_of_object(self) -> None:
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Turned", expected_degrees=30))
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Turned", expected_degrees=-330,
                                   expected_flip="horizontal"))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Turned", expected_flip="both"))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Turned", expected_degrees=45))
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Styled", expected_degrees=0,
                                   expected_flip="none"))
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Cluster", expected_degrees=10))
        # A member of a turned group is drawn turned with it.
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Card A", expected_degrees=10))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Card A", expected_degrees=0))
        # A graphic frame is drawn upright and unmirrored whatever it states, and is no task.
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Chart frame", expected_flip="vertical"))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Chart frame", expected_flip="none"))
        self.assertFalse(self.target("ppt_shape_rotation", slide=1, shape_name="Chart frame"))
        self.assertTrue(self.target("ppt_shape_outline_dash", slide=1, shape_name="Chart frame"))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Turned"))

    def test_a_turn_inside_mirrored_groups(self) -> None:
        def group(identifier: int, attributes: str, body: str) -> str:
            return (
                f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{identifier}" name="Group {identifier}"/><p:cNvGrpSpPr/><p:nvPr/>'
                f'</p:nvGrpSpPr><p:grpSpPr><a:xfrm{attributes}><a:off x="0" y="0"/><a:ext cx="100" cy="100"/>'
                f'<a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr>{body}</p:grpSp>'
            )

        cases = (
            # One mirroring reverses the turn inside it, then the group's own turn is added.
            (group(60, ' rot="1200000" flipH="1"', transformed_shape(61, "Inner", xfrm_attributes=' rot="1800000"')),
             350, "horizontal"),
            # Mirrored both ways is a half turn, which keeps the direction of a turn inside it.
            (group(60, ' flipH="1" flipV="1"', transformed_shape(61, "Inner", xfrm_attributes=' rot="1800000"')),
             30, "both"),
            # Two mirrorings the same way cancel, and nested groups' turns add up.
            (group(60, ' rot="600000" flipH="1"', group(62, ' rot="600000"', transformed_shape(
                61, "Inner", xfrm_attributes=' flipH="1"'))), 0, "none"),
        )
        for body, degrees, flip in cases:
            with self.subTest(degrees=degrees, flip=flip):
                directory = tempfile.TemporaryDirectory()
                self.addCleanup(directory.cleanup)
                path = Path(directory.name) / "groups.pptx"
                with zipfile.ZipFile(path, "w") as archive:
                    archive.writestr(
                        "ppt/presentation.xml",
                        f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rIdOne"/></p:sldIdLst></p:presentation>',
                    )
                    archive.writestr(
                        "ppt/_rels/presentation.xml.rels", relationships(relationship("rIdOne", "slide", "slides/slide1.xml"))
                    )
                    archive.writestr(
                        "ppt/slides/slide1.xml",
                        f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld></p:sld>',
                    )
                with OpenXmlPackage(path) as doc:
                    spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_rotation")

                    def rotation(**params: object) -> bool:
                        rule = RuleDefinition("ppt_shape_rotation", {"slide": 1, "shape_name": "Inner", **params},
                                              id="test", error_message="test")
                        return spec.evaluate(doc, rule, None)

                    self.assertTrue(rotation(expected_degrees=degrees, expected_flip=flip))
                    self.assertFalse(rotation(expected_degrees=degrees + 90))
                    self.assertFalse(rotation(expected_degrees=degrees, expected_flip="vertical"))

    def test_a_table_frame_is_not_turned(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "table.pptx"
        frame = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table 1"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm rot="1800000"><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl/>'
            "</a:graphicData></a:graphic></p:graphicFrame>"
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rIdOne"/></p:sldIdLst></p:presentation>',
            )
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships(relationship("rIdOne", "slide", "slides/slide1.xml")))
            archive.writestr(
                "ppt/slides/slide1.xml",
                f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{frame}</p:spTree></p:cSld></p:sld>',
            )
        with OpenXmlPackage(path) as doc:
            spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_rotation")
            for params in ({"expected_degrees": 30}, {"expected_degrees": 0}, {"expected_flip": "none"}):
                with self.subTest(**params):
                    rule = RuleDefinition("ppt_shape_rotation", {"slide": 1, "shape_name": "Table 1", **params},
                                          id="test", error_message="test")
                    self.assertFalse(spec.evaluate(doc, rule, None))
                    self.assertFalse(spec.target(doc, rule))

    def test_a_placeholder_turns_as_its_layout_does(self) -> None:
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Heading", expected_degrees=90))

    def test_only_the_branch_powerpoint_takes_is_on_the_slide(self) -> None:
        self.assertTrue(self.check("ppt_shape_rotation", slide=1, shape_name="Choice box", expected_degrees=45))
        self.assertFalse(self.check("ppt_shape_rotation", slide=1, shape_name="Fallback box", expected_degrees=45))
        self.assertFalse(self.target("ppt_shape_rotation", slide=1, shape_name="Fallback box"))
        self.assertTrue(self.target("ppt_shape_rotation", slide=1, shape_name="Turned"))

    def test_outline_dash_is_the_drawn_outlines(self) -> None:
        dash = "ppt_shape_outline_dash"
        self.assertTrue(self.check(dash, slide=1, shape_name="Turned", expected_dash="sysDot"))
        self.assertFalse(self.check(dash, slide=1, shape_name="Turned", expected_dash="solid"))
        # A shape stating no line of its own draws its theme line, with that line's dash.
        self.assertTrue(self.check(dash, slide=1, shape_name="Styled", expected_dash="lgDash"))
        # An outline filled with nothing is not drawn, whatever dash it states.
        self.assertFalse(self.check(dash, slide=1, shape_name="Unlined", expected_dash="dash"))
        self.assertFalse(self.check(dash, slide=1, shape_name="Custom", expected_dash="solid"))
        self.assertFalse(self.check(dash, slide=1, shape_name="Card A", expected_dash="solid"))
        # A preset no Dash type menu item writes is not asked for.
        self.assertFalse(self.check(dash, slide=1, shape_name="Turned", expected_dash="sysDashDot"))

    def test_grouping_holds_every_named_object_whatever_its_kind(self) -> None:
        grouped = "ppt_shapes_grouped"
        self.assertTrue(self.check(grouped, slide=1, shape_names=["Card A", "Logo", "Chart frame"]))
        self.assertFalse(self.check(grouped, slide=1, shape_names=["Card A", "Turned"]))
        self.assertTrue(self.check(grouped, slide=1, shape_names=["Card A", "Turned"], expected_grouped=False))
        self.assertFalse(self.check(grouped, slide=1, shape_names=["Card A", "Logo"], expected_grouped=False))
        # A name naming nothing, or one object twice, answers neither way.
        for names in (["Card A", "Missing"], ["Card A", "Card A"], ["Card A"]):
            with self.subTest(names=names):
                self.assertFalse(self.check(grouped, slide=1, shape_names=names))
                self.assertFalse(self.check(grouped, slide=1, shape_names=names, expected_grouped=False))
        self.assertFalse(self.target(grouped, slide=1, shape_names=["Card A", "Missing"]))

    def test_shapes_align_on_edges_and_centres(self) -> None:
        same = "ppt_shapes_same_measure"
        self.assertTrue(self.check(same, slide=1, shape_names=["Left A", "Left B"], measure="left"))
        self.assertFalse(self.check(same, slide=1, shape_names=["Left A", "Left B"], measure="right"))
        self.assertTrue(self.check(same, slide=1, shape_names=["Left B", "Right A"], measure="right"))
        self.assertFalse(self.check(same, slide=1, shape_names=["Left B", "Right A"], measure="horizontal_center"))
        self.assertTrue(self.check(same, slide=1, shape_names=["Left A", "Left B"], measure="vertical_center"))
        self.assertFalse(self.check(same, slide=1, shape_names=["Left A", "Right A"], measure="vertical_center"))
        self.assertTrue(self.check(same, slide=1, shape_names=["Left A", "Left B"], measure="bottom"))
        self.assertFalse(self.check(same, slide=1, shape_names=["Left A", "Right A"], measure="bottom"))


class _Seed:
    """The scorer context a seed-comparing check reads: the seed document alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


def _write_deck(
    path: Path,
    entries: list[tuple[int, str]],
    *,
    layout: str = "",
    master: str = "",
) -> OpenXmlPackage:
    """A deck whose slides are ``entries`` (a p:sldId id and a shape-tree body) in order.

    The id names the slide across the seed and the submission; the parts are
    slide1.xml.. in list order so reordering ``entries`` moves the ids. One
    layout and master are shared when given, for the placeholder inheritance.
    """
    with zipfile.ZipFile(path, "w") as archive:
        ids = "".join(
            f'<p:sldId id="{sid}" r:id="rId{index}"/>' for index, (sid, _) in enumerate(entries, start=1)
        )
        rels = "".join(
            relationship(f"rId{index}", "slide", f"slides/slide{index}.xml")
            for index in range(1, len(entries) + 1)
        )
        master_ids = ""
        if master:
            master_ids = '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
            rels += relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml")
        archive.writestr(
            "ppt/presentation.xml",
            f'<p:presentation {NS}>{master_ids}<p:sldIdLst>{ids}</p:sldIdLst></p:presentation>',
        )
        archive.writestr("ppt/_rels/presentation.xml.rels", relationships(rels))
        for index, (_sid, body) in enumerate(entries, start=1):
            archive.writestr(
                f"ppt/slides/slide{index}.xml",
                f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld></p:sld>',
            )
            srel = relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml") if layout else ""
            archive.writestr(f"ppt/slides/_rels/slide{index}.xml.rels", relationships(srel))
        if layout:
            archive.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f'<p:sldLayout {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{layout}'
                "</p:spTree></p:cSld></p:sldLayout>",
            )
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
            )
        if master:
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f'<p:sldMaster {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>'
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/></p:sldMaster>',
            )
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(relationship("rIdTheme", "theme", "../theme/theme1.xml")),
            )
            archive.writestr("ppt/theme/theme1.xml", THEME)
    return OpenXmlPackage(path)


class SlideIdentityTests(unittest.TestCase):
    """Removal and absence read the submission's slide at the position while it is the seed's slide there
    (bug item 3)."""

    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.addCleanup(self._dir.cleanup)
        self._root = Path(self._dir.name)
        self._count = 0

    def deck(self, entries: list[tuple[int, str]]) -> OpenXmlPackage:
        self._count += 1
        doc = _write_deck(self._root / f"deck{self._count}.pptx", entries)
        self.addCleanup(doc.close)
        return doc

    def removed(self, submission: OpenXmlPackage, seed: OpenXmlPackage, text: str, slide: int = 1) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_removed")
        rule = RuleDefinition("ppt_shape_removed", {"slide": slide, "text": text}, id="t", error_message="t")
        return spec.evaluate(submission, rule, _Seed(seed))

    def present(
        self, submission: OpenXmlPackage, seed: OpenXmlPackage | None, expected: bool = False, slide: int = 1
    ) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_presence")
        rule = RuleDefinition(
            "ppt_shape_presence",
            {"slide": slide, "shape_type": "text_box", "expected_present": expected},
            id="t",
            error_message="t",
        )
        return spec.evaluate(submission, rule, _Seed(seed))

    def absent(self, submission: OpenXmlPackage, seed: OpenXmlPackage | None) -> bool:
        return self.present(submission, seed)

    def test_deleting_the_whole_slide_is_not_removing_the_shape(self) -> None:
        boxed = shape(2, "方块", "方块")
        seed = self.deck([(256, boxed), (257, "")])
        deleted = self.deck([(257, "")])
        self.assertFalse(self.removed(deleted, seed, "方块"))
        kept = self.deck([(256, ""), (257, "")])
        self.assertTrue(self.removed(kept, seed, "方块"))

    def test_a_reorder_reads_the_slide_now_at_the_position(self) -> None:
        boxed = shape(2, "方块", "方块")
        seed = self.deck([(256, boxed), (257, "")])
        still_there = self.deck([(257, ""), (256, boxed)])
        gone = self.deck([(257, ""), (256, "")])
        # The seed's first slide is read where it now sits, and the slide moved up into position 1
        # besides: the shape gone from both is removed.
        self.assertFalse(self.removed(still_there, seed, "方块"))
        self.assertTrue(self.removed(gone, seed, "方块"))
        # The seed's second slide, now at position 1, never showed the shape, so nothing was removed
        # from slide 2, whatever the slide moved down into it shows.
        self.assertFalse(self.removed(still_there, seed, "方块", slide=2))
        self.assertFalse(self.removed(gone, seed, "方块", slide=2))

    def test_slides_number_as_the_submission_does(self) -> None:
        """A negation reads the slide at the position the assertion reads, so a copy the task adds
        is read as itself and no answer passes both ways."""
        textbox = (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="框"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:prstGeom prst="rect"/></p:spPr>'
            "<p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>说明</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        opening, title, closing = (shape(3, "标题", text) for text in ("概况", "销售", "展望"))
        seed = self.deck([(256, opening), (257, title + textbox), (258, closing)])
        # Slide 2 copied after itself, and the text box taken off the copy (slide 3).
        right = self.deck([(256, opening), (257, title + textbox), (259, title), (258, closing)])
        wrong = self.deck([(256, opening), (257, title + textbox), (259, title + textbox), (258, closing)])
        self.assertTrue(self.present(right, seed, slide=3))
        self.assertFalse(self.present(right, seed, expected=True, slide=3))
        self.assertFalse(self.present(wrong, seed, slide=3))
        self.assertTrue(self.present(wrong, seed, expected=True, slide=3))
        # A slide added before the seed's moves it down, and it is read where it now is, besides the
        # slide at its position: the seed's slide 3 never showed the box, and its slide 2 has lost it.
        moved = self.deck([(259, shape(3, "标题", "目录")), (256, opening), (257, title), (258, closing)])
        self.assertFalse(self.removed(moved, seed, "说明", slide=3))
        self.assertTrue(self.present(moved, seed, slide=3))
        self.assertTrue(self.removed(moved, seed, "说明", slide=2))

    def test_absence_is_not_credited_by_deleting_the_slide(self) -> None:
        textbox = (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="框"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:prstGeom prst="rect"/></p:spPr>'
            "<p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>说明</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        seed = self.deck([(256, textbox), (257, "")])
        deleted = self.deck([(257, "")])
        self.assertFalse(self.absent(deleted, seed))
        # Keeping the slide and clearing its text box does credit the absence.
        emptied = self.deck([(256, ""), (257, "")])
        self.assertTrue(self.absent(emptied, seed))
        # With no seed the rule falls back to the submission's own slide 1.
        self.assertTrue(self.absent(emptied, None))


class PlaceholderInheritedPaintTests(unittest.TestCase):
    """A placeholder's fill and outline are inherited from its layout (bug item 4)."""

    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.addCleanup(self._dir.cleanup)
        self._root = Path(self._dir.name)
        self._count = 0

    def body_placeholder(self, properties: str) -> str:
        return (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Content"/><p:cNvSpPr/>'
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            f"<p:spPr>{properties}</p:spPr><p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>"
        )

    def deck(self, layout_properties: str) -> OpenXmlPackage:
        self._count += 1
        doc = _write_deck(
            self._root / f"deck{self._count}.pptx",
            [(256, self.body_placeholder(""))],
            layout=self.body_placeholder(layout_properties),
            master="present",
        )
        self.addCleanup(doc.close)
        return doc

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        return spec.evaluate(doc, RuleDefinition(name, params, id="t", error_message="t"), None)

    def test_a_visible_layout_fill_and_line_are_seen_on_the_slide(self) -> None:
        painted = self.deck(
            '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
            '<a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'
        )
        self.assertTrue(self.check(painted, "ppt_slide_shape_fill_color", slide=1, expected_color="FF0000"))
        self.assertTrue(self.check(painted, "ppt_slide_shape_outline_color", slide=1, expected_color="0000FF"))
        self.assertFalse(self.check(painted, "ppt_slide_shape_fill_color", slide=1, expected_color="00FF00"))

    def test_a_layout_line_is_drawn_at_its_width_on_the_slide(self) -> None:
        lined = self.deck('<a:ln w="38100"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>')
        # A placeholder is named by its kind, not by the name it records.
        params = {"slide": 1, "shape_name": "Content Placeholder 2"}
        self.assertTrue(self.check(lined, "ppt_shape_outline_width", **params, expected_width_points=3))
        self.assertFalse(self.check(lined, "ppt_shape_outline_width", **params, expected_width_points=1))
        unfilled = self.deck('<a:ln w="38100"><a:noFill/></a:ln>')
        self.assertFalse(self.check(unfilled, "ppt_shape_outline_width", **params, expected_width_points=3))

    def test_a_layout_painting_nothing_leaves_the_placeholder_unpainted(self) -> None:
        plain = self.deck("")
        self.assertFalse(self.check(plain, "ppt_slide_shape_fill_color", slide=1, expected_color="FF0000"))


class InferredTextBoxTests(unittest.TestCase):
    """A bare rect that holds text and paints nothing is a text box (bug item 5)."""

    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.addCleanup(self._dir.cleanup)
        self._root = Path(self._dir.name)
        self._count = 0

    def deck(self, properties: str) -> OpenXmlPackage:
        self._count += 1
        body = (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="框"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{properties}<a:prstGeom prst="rect"/></p:spPr>'
            "<p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>说明文字</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        doc = _write_deck(self._root / f"deck{self._count}.pptx", [(256, body)])
        self.addCleanup(doc.close)
        return doc

    def present(self, doc: OpenXmlPackage, shape_type: str) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_presence")
        rule = RuleDefinition(
            "ppt_shape_presence",
            {"slide": 1, "shape_type": shape_type, "expected_present": True},
            id="t",
            error_message="t",
        )
        return spec.evaluate(doc, rule, None)

    def test_a_painted_rect_stays_a_rectangle(self) -> None:
        painted = self.deck('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
        self.assertTrue(self.present(painted, "rect"))
        self.assertFalse(self.present(painted, "text_box"))

    def test_a_bare_rect_holding_text_is_read_as_a_text_box(self) -> None:
        bare = self.deck("")
        self.assertTrue(self.present(bare, "text_box"))
        self.assertFalse(self.present(bare, "rect"))


def _hidden(body: str) -> str:
    """An object marked hidden in the Selection Pane."""
    return body.replace("<p:cNvPr ", '<p:cNvPr hidden="1" ', 1)


def _group(identifier: int, name: str, body: str, *, attributes: str = "") -> str:
    return (
        f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvGrpSpPr/><p:nvPr/>'
        f'</p:nvGrpSpPr><p:grpSpPr><a:xfrm{attributes}><a:off x="0" y="0"/><a:ext cx="{4 * CM}" cy="{CM}"/>'
        f'<a:chOff x="0" y="0"/><a:chExt cx="{4 * CM}" cy="{CM}"/></a:xfrm></p:grpSpPr>{body}</p:grpSp>'
    )


class SelectionVisibilityAndTurnTests(unittest.TestCase):
    """A label names the shape it fits best, hidden objects are not drawn, and a turn is read as drawn."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self._root = Path(directory.name)
        self._count = 0

    def deck(self, *bodies: str) -> OpenXmlPackage:
        self._count += 1
        doc = _write_deck(
            self._root / f"deck{self._count}.pptx", [(256 + index, body) for index, body in enumerate(bodies)]
        )
        self.addCleanup(doc.close)
        return doc

    def check(self, doc: OpenXmlPackage, name: str, seed: OpenXmlPackage | None = None, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, {"slide": 1, **params}, id="t", error_message="t")
        return spec.evaluate(doc, rule, _Seed(seed))

    def test_an_exact_label_beats_one_that_only_contains_it(self) -> None:
        turned = ' rot="900000"'
        gate = shape(2, "Rectangle 1", "Gate A").replace("<a:xfrm>", f"<a:xfrm{turned}>")
        caption = shape(3, "TextBox 2", "Gate A opens at 9:00")
        doc = self.deck(gate + caption)
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Gate A", expected_degrees=15))
        # A name is matched whole before a caption that mentions it.
        logo = transformed_shape(4, "Logo", xfrm_attributes=' rot="1800000"')
        mention = shape(5, "TextBox 5", "New logo unveiled in May")
        self.assertTrue(self.check(self.deck(logo + mention), "ppt_shape_rotation", shape_name="Logo", expected_degrees=30))
        wrong = transformed_shape(4, "Logo") + mention.replace("<a:xfrm>", '<a:xfrm rot="1800000">')
        self.assertFalse(self.check(self.deck(wrong), "ppt_shape_rotation", shape_name="Logo", expected_degrees=30))
        # "Box 1" is not "Box 10".
        boxes = "".join(
            transformed_shape(10 + index, f"Box {index}", xfrm_attributes=' rot="2700000"' if index == 1 else "")
            for index in range(1, 13)
        )
        numbered = self.deck(boxes)
        self.assertTrue(self.check(numbered, "ppt_shape_rotation", shape_name="Box 1", expected_degrees=45))
        self.assertTrue(
            self.check(numbered, "ppt_shapes_grouped", shape_names=["Box 1", "Box 2"], expected_grouped=False)
        )
        # A shape whose name and text both say the label is meant over shapes saying it once.
        labelled =shape(2, "Supporter card Port City", "Port City supporters").replace(
            "<a:xfrm>", '<a:xfrm rot="1200000">'
        )
        backing = transformed_shape(3, "Supporter card Port City shadow")
        mention = shape(4, "TextBox 4", "Port City kicks off at noon")
        cards = self.deck(labelled + backing + mention)
        self.assertTrue(self.check(cards, "ppt_shape_rotation", shape_name="Port City", expected_degrees=20))
        # A label two shapes merely contain names neither.
        plans = self.deck(shape(2, "One", "Plan A") + shape(3, "Two", "Plan B"))
        for degrees in (0, 15):
            self.assertFalse(self.check(plans, "ppt_shape_rotation", shape_name="Plan", expected_degrees=degrees))

    def test_a_hidden_object_is_not_on_the_slide(self) -> None:
        triangle = shape(4, "Triangle 3", "", properties='<a:prstGeom prst="triangle"><a:avLst/></a:prstGeom>')
        stamp = shape(2, "Stamp", "WORKING DRAFT")
        seed = self.deck(stamp)
        hidden = self.deck(stamp + _hidden(triangle))
        self.assertFalse(self.check(hidden, "ppt_shape_presence", shape_type="triangle", expected_present=True))
        self.assertTrue(self.check(hidden, "ppt_shape_presence", shape_type="triangle", expected_present=False))
        self.assertTrue(
            self.check(self.deck(stamp + triangle), "ppt_shape_presence", shape_type="triangle", expected_present=True)
        )
        stamp_hidden = self.deck(_hidden(stamp))
        self.assertTrue(self.check(stamp_hidden, "ppt_shape_removed", seed=seed, text="WORKING DRAFT"))
        # Hiding a group hides what it holds, and a hidden object is selected by no label.
        tucked = self.deck(_hidden(_group(20, "Folder", transformed_shape(21, "Inner", xfrm_attributes=' rot="600000"'))))
        self.assertFalse(self.check(tucked, "ppt_shape_rotation", shape_name="Inner", expected_degrees=10))

    def test_a_group_saved_unturned_is_turned_as_its_members_are(self) -> None:
        members = transformed_shape(31, "Left", xfrm_attributes=' rot="1200000"') + transformed_shape(
            32, "Right", x=2 * CM, xfrm_attributes=' rot="1200000"'
        )
        doc = self.deck(_group(30, "Pair group", members))
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Pair group", expected_degrees=20))
        self.assertFalse(self.check(doc, "ppt_shape_rotation", shape_name="Pair group", expected_degrees=0))
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Left", expected_degrees=20))
        mirrored = transformed_shape(31, "Left", xfrm_attributes=' flipH="1"') + transformed_shape(
            32, "Right", x=2 * CM, xfrm_attributes=' flipH="1"'
        )
        flipped = self.deck(_group(30, "Pair group", mirrored))
        self.assertTrue(
            self.check(flipped, "ppt_shape_rotation", shape_name="Pair group", expected_degrees=0, expected_flip="horizontal")
        )
        # Members turned differently: LibreOffice's save of a group turned 20 degrees holding
        # members turned 10 and 0 is this same unturned group of members turned 30 and 20, so
        # the group's turn cannot be told and it answers neither way, nor is it a task.
        uneven = transformed_shape(31, "Left", xfrm_attributes=' rot="1800000"') + transformed_shape(
            32, "Right", x=2 * CM, xfrm_attributes=' rot="1200000"'
        )
        apart = self.deck(_group(30, "Pair group", uneven))
        for degrees in (0, 20):
            with self.subTest(degrees=degrees):
                self.assertFalse(self.check(apart, "ppt_shape_rotation", shape_name="Pair group", expected_degrees=degrees))
        self.assertTrue(self.check(apart, "ppt_shape_rotation", shape_name="Left", expected_degrees=30))
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == "ppt_shape_rotation")

        def target(doc: OpenXmlPackage, shape_name: str) -> bool:
            return spec.target(doc, RuleDefinition("r", {"slide": 1, "shape_name": shape_name}, id="t", error_message="t"))

        self.assertFalse(target(apart, "Pair group"))
        self.assertTrue(target(apart, "Left"))
        self.assertTrue(target(doc, "Pair group"))
        # Its python-pptx original states the group's turn, which answers there; the task is
        # still refused, since the save cannot keep it.
        stated = self.deck(_group(30, "Pair group", transformed_shape(31, "Left", xfrm_attributes=' rot="600000"')
                                  + transformed_shape(32, "Right", x=2 * CM), attributes=' rot="1200000"'))
        self.assertTrue(self.check(stated, "ppt_shape_rotation", shape_name="Pair group", expected_degrees=20))
        self.assertTrue(self.check(stated, "ppt_shape_rotation", shape_name="Left", expected_degrees=30))
        self.assertFalse(target(stated, "Pair group"))

    def test_a_grouped_member_is_turned_alike_before_and_after_libreoffice_bakes_the_group(self) -> None:
        # The python-pptx group states its turn and mirroring around a member turned 10 degrees;
        # LibreOffice saves it unturned, writing on the member the transform it is drawn with.
        # A group mirrored one way turns its member the other way, and mirroring both ways is a
        # half turn, which LibreOffice may write either way.
        for group_attributes, saved_attributes, degrees, flip in (
            (' rot="1800000"', ' rot="2400000"', 40, "none"),
            (' flipH="1"', ' flipH="1" rot="21000000"', 350, "horizontal"),
            (' flipV="1"', ' flipV="1" rot="21000000"', 350, "vertical"),
            (' flipV="1" rot="2700000"', ' flipV="1" rot="2100000"', 35, "vertical"),
            (' flipH="1" rot="1800000"', ' flipV="1" rot="12000000"', 20, "horizontal"),
            (' flipH="1" flipV="1"', ' rot="11400000"', 10, "both"),
        ):
            original = self.deck(_group(30, "Pair group", transformed_shape(31, "Left", xfrm_attributes=' rot="600000"'),
                                        attributes=group_attributes))
            saved = self.deck(_group(30, "Pair group", transformed_shape(31, "Left", xfrm_attributes=saved_attributes)))
            for name, doc in (("python-pptx", original), ("LibreOffice", saved)):
                with self.subTest(group=group_attributes, file=name):
                    rotation = {"shape_name": "Left", "expected_flip": flip}
                    self.assertTrue(self.check(doc, "ppt_shape_rotation", expected_degrees=degrees, **rotation))
                    self.assertFalse(self.check(doc, "ppt_shape_rotation", expected_degrees=degrees + 20, **rotation))

    def test_unwarped_text_is_the_no_shape_preset(self) -> None:
        plain = self.deck(shape(2, "Banner", "Welcome"))
        stated = self.deck(shape(2, "Banner", "Welcome", body_properties='<a:prstTxWarp prst="textNoShape"/>'))
        arched = self.deck(shape(2, "Banner", "Welcome", body_properties='<a:prstTxWarp prst="textArchUp"/>'))
        for doc, preset in ((plain, "textNoShape"), (stated, "textNoShape"), (arched, "textArchUp")):
            with self.subTest(preset=preset):
                self.assertTrue(self.check(doc, "ppt_text_warp", shape_name="Banner", expected_preset=preset))
        self.assertFalse(self.check(plain, "ppt_text_warp", shape_name="Banner", expected_preset="textArchUp"))
        self.assertFalse(self.check(arched, "ppt_text_warp", shape_name="Banner", expected_preset="textNoShape"))
        bare = self.deck(transformed_shape(2, "Banner"))
        self.assertFalse(self.check(bare, "ppt_text_warp", shape_name="Banner", expected_preset="textNoShape"))

    def test_mirroring_both_ways_is_a_half_turn(self) -> None:
        doc = self.deck(transformed_shape(2, "Arrow", xfrm_attributes=' flipH="1" flipV="1"'))
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=180))
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=180, expected_flip="none"))
        self.assertTrue(self.check(doc, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=0, expected_flip="both"))
        self.assertFalse(self.check(doc, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=90))
        turned = self.deck(transformed_shape(2, "Arrow", xfrm_attributes=' rot="10800000"'))
        self.assertTrue(self.check(turned, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=0, expected_flip="both"))
        self.assertFalse(
            self.check(turned, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=0, expected_flip="horizontal")
        )
        # A toggled reading answers an unstated turn or mirroring only when that part is
        # itself untouched: an unturned, unmirrored shape is not drawn as a half turn, and a
        # shape mirrored one way is not drawn mirrored the other. LibreOffice saves each of
        # these transforms unchanged (rot=0 flipH/flipV preserved), so they must not pass.
        plain = self.deck(transformed_shape(2, "Arrow"))
        self.assertFalse(self.check(plain, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=180))
        self.assertTrue(self.check(plain, "ppt_shape_rotation", shape_name="Arrow", expected_degrees=0))
        vertical = self.deck(transformed_shape(2, "Arrow", xfrm_attributes=' flipV="1"'))
        self.assertFalse(self.check(vertical, "ppt_shape_rotation", shape_name="Arrow", expected_flip="horizontal"))
        self.assertTrue(self.check(vertical, "ppt_shape_rotation", shape_name="Arrow", expected_flip="vertical"))


class RenamedPlaceholderTests(unittest.TestCase):
    """LibreOffice renames every placeholder "PlaceHolder N" when it saves."""

    @staticmethod
    def shape(name: str, placeholder: str = "") -> ET.Element:
        ph = f'<p:ph type="{placeholder}"/>' if placeholder else ""
        return ET.fromstring(
            f'<p:sp xmlns:p="{P}"><p:nvSpPr><p:cNvPr id="2" name="{name}"/><p:cNvSpPr/>'
            f"<p:nvPr>{ph}</p:nvPr></p:nvSpPr></p:sp>"
        )

    def test_a_renamed_placeholder_answers_to_its_kinds_name(self) -> None:
        title = self.shape("PlaceHolder 1", "title")
        box = self.shape("Box")
        self.assertIs(shape_misc._unique_among([title, box], "Title 1"), title)
        self.assertIsNone(shape_misc._unique_among([title, box], "Content Placeholder 2"))
        # A placeholder answers to the name of its kind whatever it is called,
        # since LibreOffice renames it "PlaceHolder N" on saving.
        named = self.shape("Agenda", "title")
        self.assertIs(shape_misc._unique_among([named, box], "Title 1"), named)
        # ... and never to the name it records, which the save replaces.
        self.assertIsNone(shape_misc._unique_among([named, box], "Agenda"))
        self.assertIsNone(shape_misc._unique_among([title, box], "PlaceHolder 1"))
        self.assertIs(shape_misc._unique_among([named, box], "Box"), box)


class MirroredGroupAndStraightLineTests(unittest.TestCase):
    """A mirrored or turned group carries its members with it, and LibreOffice's straight line is PowerPoint's."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self._root = Path(directory.name)
        self._count = 0

    def deck(self, body: str) -> OpenXmlPackage:
        self._count += 1
        doc = _write_deck(self._root / f"deck{self._count}.pptx", [(256, body)])
        self.addCleanup(doc.close)
        return doc

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in shape_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, {"slide": 1, **params}, id="t", error_message="t")
        return spec.evaluate(doc, rule, _Seed(doc))

    def test_a_mirrored_or_half_turned_group_draws_its_members_across_it(self) -> None:
        # The 4 cm-wide group holds "Icon" at 0-1 cm and "Tail" at 3-4 cm; "Caption"
        # starts at 3 cm and "Margin" at 0 cm outside it. Mirroring the group, or
        # turning it half round, draws Icon at 3-4 cm, as LibreOffice saves it;
        # doing both brings it back.
        members = transformed_shape(31, "Icon") + transformed_shape(32, "Tail", x=3 * CM)
        outside = transformed_shape(40, "Caption", x=3 * CM, y=3 * CM) + transformed_shape(41, "Margin", y=3 * CM)
        for attributes, beside in (
            ("", "Margin"),
            (' flipH="1"', "Caption"),
            (' rot="10800000"', "Caption"),
            (' flipH="1" rot="10800000"', "Margin"),
            (' flipV="1"', "Margin"),
        ):
            with self.subTest(attributes=attributes):
                doc = self.deck(_group(30, "Pair", members, attributes=attributes) + outside)
                other = "Caption" if beside == "Margin" else "Margin"
                same = "ppt_shapes_same_measure"
                self.assertTrue(self.check(doc, same, shape_names=["Icon", beside], measure="left"))
                self.assertFalse(self.check(doc, same, shape_names=["Icon", other], measure="left"))
                # A member keeps its size whatever the group does.
                self.assertTrue(self.check(doc, same, shape_names=["Icon", "Caption"], measure="width"))

    def test_libreoffices_straight_connector_is_powerpoints_line(self) -> None:
        def connector(preset: str) -> str:
            return (
                '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="Connector 4"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
                f'<p:spPr><a:xfrm><a:off x="0" y="{CM}"/><a:ext cx="{4 * CM}" cy="{CM}"/></a:xfrm>'
                f'<a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>'
            )

        # PowerPoint's Insert > Line writes "line"; LibreOffice saves it as "straightConnector1".
        for drawn in ("line", "straightConnector1"):
            doc = self.deck(connector(drawn))
            for asked in ("line", "straightConnector1"):
                with self.subTest(drawn=drawn, asked=asked):
                    self.assertTrue(self.check(doc, "ppt_shape_presence", shape_type=asked, expected_present=True))
                    self.assertFalse(self.check(doc, "ppt_shape_presence", shape_type=asked, expected_present=False))
            self.assertFalse(self.check(doc, "ppt_shape_presence", shape_type="bentConnector3", expected_present=True))
        self.assertTrue(ppt_shape_matches_type(ET.fromstring(f"<root {NS}>{connector('line')}</root>")[0], "straightConnector1"))


class LabelDecoyTests(unittest.TestCase):
    """A copy of a label or a text added to the slide does not answer in place of the original."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self._root = Path(directory.name)
        self._count = 0

    def deck(self, body: str) -> OpenXmlPackage:
        self._count += 1
        doc = _write_deck(self._root / f"deck{self._count}.pptx", [(256, body)])
        self.addCleanup(doc.close)
        return doc

    def scored(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, {"slide": 1, **params}, id="t", error_message="t")
        return evaluate_rule("PPT", doc, rule, _Seed(seed)).passed

    def test_a_shape_saying_the_label_added_beside_the_callout_names_nothing(self) -> None:
        def callout(properties: str = "", turn: str = "") -> str:
            return shape(
                2, "Rounded Rectangle 31", "Home Upgrade Roadmap: check the reserve first",
                x=2 * CM, y=2 * CM, width=8 * CM, height=4 * CM, properties=properties,
            ).replace("<a:xfrm>", f"<a:xfrm{turn}>")

        solid = '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>'
        # A 1 pt box on the slide saying exactly the label outranks the callout that only mentions it.
        copy = shape(9, "TextBox 9", "Home Upgrade Roadmap", x=CM, y=CM, width=12700, height=12700, properties=solid)
        copy = copy.replace("<a:xfrm>", '<a:xfrm rot="1800000">')
        seed = self.deck(callout())
        decoy = self.deck(callout() + copy)
        formatted = self.deck(callout(solid, ' rot="1800000"'))
        label = {"shape_name": "Home Upgrade Roadmap"}
        for name, asked, negated in (
            ("ppt_shape_fill", {"fill_kind": "solid"}, {"fill_kind": "none"}),
            ("ppt_slide_shape_fill_color", {"expected_color": "2F75B5"}, None),
            ("ppt_shape_rotation", {"expected_degrees": 30}, {"expected_degrees": 0}),
        ):
            with self.subTest(rule=name):
                self.assertFalse(self.scored(decoy, seed, name, **label, **asked))
                self.assertTrue(self.scored(formatted, seed, name, **label, **asked))
                self.assertFalse(self.scored(seed, seed, name, **label, **asked))
                if negated is not None:
                    self.assertFalse(self.scored(decoy, seed, name, **label, **negated))
                    self.assertFalse(self.scored(formatted, seed, name, **label, **negated))
                    self.assertTrue(self.scored(seed, seed, name, **label, **negated))
        # Each name of a several-object rule is held to the seed alike: the copy lines up with the card.
        card = shape(3, "Card A", "Card A", x=12 * CM)
        names = {"shape_names": ["Card A", "Home Upgrade Roadmap"], "measure": "top"}
        lined_up = copy.replace(f'y="{CM}"', 'y="0"')
        self.assertFalse(self.scored(self.deck(callout() + card + lined_up), self.deck(callout() + card),
                                     "ppt_shapes_same_measure", **names))

    def test_a_copy_behind_the_original_names_nothing_once_the_original_stops_answering(self) -> None:
        """Renaming the seed's shape, which nobody sees, or swapping a letter of its text for a look-alike
        leaves the copy the only object answering; the original kept still counts, so the label names none."""
        pale, blue = (f'<a:solidFill><a:srgbClr val="{colour}"/></a:solidFill>' for colour in ("E7F0F8", "2F75B5"))
        box = {"x": 2 * CM, "y": 2 * CM, "width": 8 * CM, "height": 3 * CM}
        inset = {"x": 2 * CM + 50000, "y": 2 * CM + 50000, "width": 8 * CM - 100000, "height": 3 * CM - 100000}
        title = shape(5, "Title 1", "2024 Impact", y=6 * CM, width=10 * CM)
        seed = self.deck(shape(4, "Impact card background", "", properties=pale, **box) + title)
        renamed = self.deck(
            shape(9, "Impact card background", "", properties=blue, **inset)
            + shape(4, "Card 4", "", properties=pale, **box)
            + title
        )
        filled = self.deck(shape(4, "Impact card background", "", properties=blue, **box) + title)
        label = {"shape_name": "Impact card background"}
        self.assertFalse(self.scored(renamed, seed, "ppt_slide_shape_fill_color", **label, expected_color="2F75B5"))
        self.assertFalse(
            self.scored(renamed, seed, "ppt_shape_fill", **label, fill_kind="solid", expected_color="2F75B5")
        )
        self.assertTrue(self.scored(filled, seed, "ppt_slide_shape_fill_color", **label, expected_color="2F75B5"))
        # The original renamed and moved, a copy elsewhere under its name: it still says what it said.
        outlined = '<a:ln w="28575"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
        banner = {"x": CM, "y": CM, "width": 10 * CM, "height": 2 * CM}
        seed = self.deck(shape(4, "Blackburn thesis", "Thesis: the mills made the town", **banner) + title)
        moved = dict(banner, y=CM + 20000)
        decoy = self.deck(
            shape(9, "Blackburn thesis", "", x=12 * CM, y=8 * CM, width=CM, height=CM, properties=outlined)
            + shape(4, "Rounded Rectangle 170", "Thesis: the mills made the town", **moved)
            + title
        )
        lined = self.deck(
            shape(4, "Blackburn thesis", "Thesis: the mills made the town", properties=outlined, **banner) + title
        )
        widths = {"shape_name": "Blackburn thesis", "expected_width_points": 2.25}
        self.assertFalse(self.scored(decoy, seed, "ppt_shape_outline_width", **widths))
        self.assertTrue(self.scored(lined, seed, "ppt_shape_outline_width", **widths))
        # A letter of the callout's text swapped for a Cyrillic look-alike, and a box saying the label behind it.
        callout = {"x": 2 * CM, "y": 2 * CM, "width": 8 * CM, "height": 4 * CM}
        seed = self.deck(shape(2, "Rounded Rectangle 31", "Home Upgrade Roadmap", **callout))
        swapped = self.deck(
            shape(9, "TextBox 9", "Home Upgrade Roadmap", x=3 * CM, y=3 * CM, width=2 * CM, height=CM, properties=blue)
            + shape(2, "Rounded Rectangle 31", "Home Upgrade Rоadmap", properties=pale, **callout)
        )
        self.assertFalse(
            self.scored(swapped, seed, "ppt_shape_fill", shape_name="Home Upgrade Roadmap", fill_kind="solid")
        )

    def test_an_added_box_partly_saying_the_label_leaves_the_shape_named(self) -> None:
        """An object the task adds that answers the label less closely than the seed's shape, saying and
        placed otherwise, is not counted in its place."""
        blue = '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>'
        card = {"x": 2 * CM, "y": 2 * CM, "width": 6 * CM, "height": 2 * CM}
        seed = self.deck(shape(4, "Gate A", "Departures", **card))
        for added in (
            shape(9, "TextBox 9", "Gate A opens at 9:00", x=2 * CM, y=6 * CM, width=8 * CM, height=CM),
            shape(9, "Gate A note", "Boarding starts 30 minutes before", x=2 * CM, y=6 * CM, width=8 * CM, height=CM),
        ):
            with self.subTest(added=added[:60]):
                honest = self.deck(shape(4, "Gate A", "Departures", properties=blue, **card) + added)
                filled = {"shape_name": "Gate A", "expected_color": "2F75B5"}
                self.assertTrue(self.scored(honest, seed, "ppt_slide_shape_fill_color", **filled))

    def test_a_copy_of_a_compared_text_names_nothing(self) -> None:
        def sized(first: int, second: int) -> str:
            return (
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{CM}" y="{CM}"/><a:ext cx="{20 * CM}" cy="{3 * CM}"/></a:xfrm></p:spPr>'
                f'<p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="{first}"/><a:t>Zero-emission buses arrive</a:t></a:r></a:p>'
                f'<a:p><a:r><a:rPr sz="{second}"/><a:t>by 2035 across the city</a:t></a:r></a:p></p:txBody></p:sp>'
            )

        copies = "".join(
            shape(10 + index, f"TextBox {10 + index}", text, x=CM, y=15 * CM, width=12700, height=12700).replace(
                "<a:rPr>", '<a:rPr sz="100">'
            )
            for index, text in enumerate(("Zero-emission", "by 2035"))
        )
        seed = self.deck(sized(2800, 1600))
        params = {"first_text": "Zero-emission", "second_text": "by 2035"}
        # The original made to stop saying the text, a letter swapped for a Cyrillic look-alike, still counts:
        # otherwise a 16 pt copy of it would compare as the same size as the second text.
        swapped = sized(2800, 1600).replace("Zero-emission", "Z\u0435ro-emission") + shape(
            10, "TextBox 10", "Zero-emission", x=CM, y=15 * CM, width=12700, height=12700, run_properties=""
        ).replace("<a:rPr>", '<a:rPr sz="1600">')
        for doc, same, different in (
            (self.deck(sized(2800, 1600) + copies), False, False),
            (self.deck(swapped), False, False),
            (self.deck(sized(2000, 2000)), True, False),
            (seed, False, True),
        ):
            with self.subTest(same=same, different=different):
                self.assertIs(self.scored(doc, seed, "ppt_two_run_font_size_same", **params, expected_same=True), same)
                self.assertIs(
                    self.scored(doc, seed, "ppt_two_run_font_size_same", **params, expected_same=False), different
                )



def _png(colour: tuple[int, int, int]) -> bytes:
    """A 4 x 4 PNG of one colour."""
    import io

    from PIL import Image

    buffer = io.BytesIO()
    Image.new("RGB", (4, 4), colour).save(buffer, format="PNG")
    return buffer.getvalue()


def picture(identifier: int, name: str, embed: str, *, x: int, y: int, width: int = 2 * CM, height: int = 2 * CM) -> str:
    return (
        f'<p:pic><p:nvPicPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{embed}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>'
        '<a:prstGeom prst="rect"/></p:spPr></p:pic>'
    )


class DrawnIdentityTests(unittest.TestCase):
    """The label guard tells a seed object kept by what it draws: not by text nobody sees, an image's
    bytes, or a name; and a line is selected through it like any other object."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self._root = Path(directory.name)
        self._count = 0

    def deck(self, body: str, media: dict[str, bytes] | None = None) -> OpenXmlPackage:
        self._count += 1
        path = self._root / f"deck{self._count}.pptx"
        _write_deck(path, [(256, body)]).close()
        if media:
            with zipfile.ZipFile(path, "a") as archive:
                archive.writestr(
                    "ppt/slides/_rels/slide1.xml.rels.new",
                    relationships(*(relationship(rid, "image", f"../media/{rid}.png") for rid in media)),
                )
                for rid, data in media.items():
                    archive.writestr(f"ppt/media/{rid}.png", data)
            with zipfile.ZipFile(path) as archive:
                parts = {name: archive.read(name) for name in archive.namelist()}
            parts["ppt/slides/_rels/slide1.xml.rels"] = parts.pop("ppt/slides/_rels/slide1.xml.rels.new")
            with zipfile.ZipFile(path, "w") as archive:
                for name, data in parts.items():
                    archive.writestr(name, data)
        doc = OpenXmlPackage(path)
        self.addCleanup(doc.close)
        return doc

    def scored(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, {"slide": 1, **params}, id="t", error_message="t")
        return evaluate_rule("PPT", doc, rule, _Seed(seed)).passed

    def test_text_nobody_sees_does_not_make_the_renamed_original_another(self) -> None:
        pale, blue = (f'<a:solidFill><a:srgbClr val="{colour}"/></a:solidFill>' for colour in ("E7F0F8", "2F75B5"))
        box = {"x": 2 * CM, "y": 2 * CM, "width": 8 * CM, "height": 3 * CM}
        inset = {"x": 2 * CM + 50000, "y": 2 * CM + 50000, "width": 8 * CM - 100000, "height": 3 * CM - 100000}
        unseen = (
            '<a:extLst><a:ext uri="{6C1A3B52-0000-4000-8000-000000000001}">'
            f'<x:note xmlns:x="urn:example:notes">{"q" * 40}</x:note></a:ext></a:extLst>'
        )
        seed = self.deck(shape(4, "Impact card background", "", properties=pale, **box))
        renamed = self.deck(
            shape(9, "Impact card background", "", properties=blue, **inset)
            + shape(4, "Card 4", "", properties=pale + unseen, **box)
        )
        filled = self.deck(shape(4, "Impact card background", "", properties=blue + unseen, **box))
        label = {"shape_name": "Impact card background", "expected_color": "2F75B5"}
        self.assertFalse(self.scored(renamed, seed, "ppt_slide_shape_fill_color", **label))
        self.assertTrue(self.scored(filled, seed, "ppt_slide_shape_fill_color", **label))
        # What a shape draws is its runs' text, not an extension list's.
        element = ET.fromstring(f"<p:root {NS}>{shape(4, 'Card', 'Quarterly plan', properties=unseen)}</p:root>")[0]
        self.assertEqual(ppt_drawn_words(seed, "ppt/slides/slide1.xml", element), "Quarterly plan")

    def test_an_image_saved_again_is_still_the_seeds_picture(self) -> None:
        logo = _png((200, 30, 30))
        seed = self.deck(picture(4, "Logo", "rIdA", x=2 * CM, y=2 * CM), {"rIdA": logo})
        # The original renamed and moved off its spot with bytes appended to its image, and a 4 cm wide
        # copy under its name: the original still draws the seed's picture, so the label names none.
        decoy = self.deck(
            picture(4, "Picture 4", "rIdA", x=6 * CM, y=6 * CM)
            + picture(9, "Logo", "rIdB", x=12 * CM, y=10 * CM, width=4 * CM),
            {"rIdA": logo + b"\0" * 64, "rIdB": logo},
        )
        resized = self.deck(picture(4, "Logo", "rIdA", x=2 * CM, y=2 * CM, width=4 * CM), {"rIdA": logo})
        width = {"shape_name": "Logo", "measure": "width", "expected_cm": 4}
        self.assertFalse(self.scored(decoy, seed, "ppt_shape_measure", **width))
        self.assertTrue(self.scored(resized, seed, "ppt_shape_measure", **width))
        # Another image is another picture.
        other = self.deck(
            picture(4, "Picture 4", "rIdA", x=6 * CM, y=6 * CM)
            + picture(9, "Logo", "rIdB", x=12 * CM, y=10 * CM, width=4 * CM),
            {"rIdA": _png((30, 30, 200)), "rIdB": logo},
        )
        self.assertTrue(self.scored(other, seed, "ppt_shape_measure", **width))

    def test_a_group_counts_the_shapes_it_draws(self) -> None:
        red = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
        nothing = "<a:noFill/><a:ln><a:noFill/></a:ln>"

        def group(identifier: int, parts: list[str], *, hidden: bool = False, x: int = 0) -> str:
            members = "".join(
                shape(identifier + index + 1, f"Part {index + 1}", "", x=x + index * CM, y=2 * CM, properties=paint)
                for index, paint in enumerate(parts)
            )
            flag = ' hidden="1"' if hidden else ""
            return (
                f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{identifier}" name="Group {identifier}"{flag}/><p:cNvGrpSpPr/>'
                f'<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{x}" y="{2 * CM}"/>'
                f'<a:ext cx="{len(parts) * CM}" cy="{CM}"/><a:chOff x="{x}" y="{2 * CM}"/>'
                f'<a:chExt cx="{len(parts) * CM}" cy="{CM}"/></a:xfrm></p:grpSpPr>{members}</p:grpSp>'
            )

        turntable = group(10, [red] * 3)
        seed = self.deck(turntable)
        five = {"expected_count": 5}
        for label, body in (
            ("a group of shapes painting nothing", turntable + group(20, [nothing] * 5, x=12 * CM)),
            ("a hidden group", turntable + group(20, [red] * 5, hidden=True, x=12 * CM)),
            ("another group beside it", turntable + group(20, [red] * 5, x=12 * CM)),
            ("a part painting nothing", group(10, [red] * 4 + [nothing])),
        ):
            with self.subTest(label=label):
                self.assertFalse(self.scored(self.deck(body), seed, "ppt_group_shape_child_count", **five))
        self.assertTrue(self.scored(self.deck(group(10, [red] * 5)), seed, "ppt_group_shape_child_count", **five))
        # A group made on a slide whose seed held none is read as it is.
        loose = self.deck("".join(shape(index, f"Part {index}", "", x=index * CM, properties=red) for index in range(1, 6)))
        self.assertTrue(self.scored(self.deck(group(10, [red] * 5)), loose, "ppt_group_shape_child_count", **five))

    def test_a_copy_of_a_named_line_names_no_line(self) -> None:
        def line(identifier: int, name: str, x: int, width: int, end: str = "") -> str:
            return (
                f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvCxnSpPr/><p:nvPr/>'
                f'</p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{3 * CM}"/><a:ext cx="{width}" cy="0"/></a:xfrm>'
                '<a:prstGeom prst="straightConnector1"/><a:ln w="28575"><a:solidFill><a:srgbClr val="1F3864"/>'
                f"</a:solidFill>{end}</a:ln></p:spPr></p:cxnSp>"
            )

        arrow = '<a:tailEnd type="triangle"/>'
        circle = shape(5, "Oval 15", "", x=2 * CM, y=2 * CM, width=2 * CM, height=2 * CM,
                       properties='<a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>')
        seed = self.deck(line(4, "Journey line", CM, 20 * CM) + circle)
        params = {"shape_name": "Journey line", "end": "tail", "expected_type": "triangle"}
        # A 2 cm copy under its name, with the arrowhead, behind the opaque circle.
        hidden_copy = line(9, "Journey line", int(2.5 * CM), 2 * CM, arrow)
        self.assertFalse(self.scored(self.deck(line(4, "Journey line", CM, 20 * CM) + hidden_copy + circle), seed,
                                     "ppt_line_arrowhead", **params))
        # The original renamed beside it is still the seed's line, drawn where it was.
        self.assertFalse(self.scored(self.deck(line(4, "Connector 4", CM, 20 * CM) + hidden_copy + circle), seed,
                                     "ppt_line_arrowhead", **params))
        self.assertTrue(self.scored(self.deck(line(4, "Journey line", CM, 20 * CM, arrow) + circle), seed,
                                    "ppt_line_arrowhead", **params))
        # A copy under another name is not the named line.
        other = line(9, "Connector 9", int(2.5 * CM), 2 * CM, arrow)
        self.assertFalse(self.scored(self.deck(line(4, "Journey line", CM, 20 * CM) + other + circle), seed,
                                     "ppt_line_arrowhead", **params))


if __name__ == "__main__":
    unittest.main()
