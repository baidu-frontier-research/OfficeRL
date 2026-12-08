from __future__ import annotations

import io
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext
from officerl_rules.models import RuleDefinition
from officerl_rules import ooxml
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.ppt_rules import media_animation
from officerl_rules.ppt_rules.ppt_dom import ppt_media_kind, ppt_shape_tree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NAMESPACES = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_TYPE = f"{R}/slide"
LAYOUT_TYPE = f"{R}/slideLayout"
MASTER_TYPE = f"{R}/slideMaster"
IMAGE_TYPE = f"{R}/image"
AUDIO_TYPE = f"{R}/audio"
VIDEO_TYPE = f"{R}/video"
THEME_TYPE = f"{R}/theme"
DIAGRAM_DATA_TYPE = f"{R}/diagramData"

SLIDE_WIDTH = 12192000
SLIDE_HEIGHT = 6858000
CM = 360000


def transform(x: int = 0, y: int = 0, cx: int = CM, cy: int = CM, rotation: str = "") -> str:
    rot = f' rot="{rotation}"' if rotation else ""
    return (
        f"<a:xfrm{rot}><a:off x=\"{x}\" y=\"{y}\"/>"
        f"<a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>"
    )


def picture(
    name: str = "",
    *,
    descr: str = "",
    embed: str = "rId1",
    body: str = "",
    properties: str = "",
    non_visual: str = "",
    blip: str = "",
) -> str:
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="2" name="{name}" descr="{descr}"/>'
        f"<p:cNvPicPr>{non_visual}</p:cNvPicPr><p:nvPr>{body}</p:nvPr></p:nvPicPr>"
        f'<p:blipFill><a:blip r:embed="{embed}">{blip}</a:blip><a:stretch/></p:blipFill>'
        f"<p:spPr>{properties or transform()}</p:spPr>"
        "</p:pic>"
    )


def drawn_picture(name: str, image: str, **kwargs: object) -> str:
    """A picture labelled ``name`` drawing the image part ``image`` through its own relationship."""
    return picture(name, embed=f"rId_{image}", **kwargs)


def image_relationships(*images: str) -> str:
    """The slide relationships :func:`drawn_picture` pictures of these images name."""
    return "".join(relationship(f"rId_{image}", IMAGE_TYPE, f"../media/{image}.png") for image in images)


def graphic_frame(identifier: str, kind: str = "chart") -> str:
    """A graphic frame holding a chart or a SmartArt diagram."""
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{identifier}" name="{kind} {identifier}"/>'
        "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/{kind}"/></a:graphic>'
        "</p:graphicFrame>"
    )


def shape(text: str = "", *, name: str = "", identifier: str = "10") -> str:
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:spPr/>"
        f"<p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody>"
        "</p:sp>"
    )


def sound(name: str = "", *, descr: str = "", link: str = "rId2") -> str:
    return picture(name, descr=descr, body=f'<a:audioFile r:link="{link}"/>')


def movie(name: str = "", *, descr: str = "", link: str = "rId2") -> str:
    return picture(name, descr=descr, body=f'<a:videoFile r:link="{link}"/>')


def tree(body: str) -> str:
    return f"<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld>"


def relationships(entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{entries}</Relationships>'


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{kind}" Target="{target}"/>'


def fade(shape_id: str, *, duration: str = "500", target: str = "") -> str:
    """One fade behaviour on a shape, as a member of a time node list."""
    target = target or f'<p:spTgt spid="{shape_id}"/>'
    return (
        '<p:animEffect transition="in" filter="fade"><p:cBhvr>'
        f'<p:cTn dur="{duration}"/><p:tgtEl>{target}</p:tgtEl>'
        "</p:cBhvr></p:animEffect>"
    )


def visibility(shape_id: str, value: str = "visible") -> str:
    """One set of a shape's visibility: what makes an effect an entrance or an exit."""
    return (
        f'<p:set><p:cBhvr><p:cTn dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>'
        "<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>"
        f'<p:to><p:strVal val="{value}"/></p:to></p:set>'
    )


def fly(shape_id: str) -> str:
    """The two behaviours that move a shape in from below the slide."""
    return "".join(
        f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn dur="500" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl><p:attrNameLst><p:attrName>{name}</p:attrName>'
        f'</p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="{start}"/></p:val></p:tav>'
        f'<p:tav tm="100000"><p:val><p:strVal val="#{name}"/></p:val></p:tav></p:tavLst></p:anim>'
        for name, start in (("ppt_x", "#ppt_x"), ("ppt_y", "1+#ppt_h/2"))
    )


def motion(shape_id: str, path: str) -> str:
    """One motion behaviour moving a shape along a path."""
    return (
        f'<p:animMotion origin="layout" path="{path}"><p:cBhvr><p:cTn dur="2000"/>'
        f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl></p:cBhvr></p:animMotion>'
    )


def effect_node(behaviours: str, *, attributes: str = 'presetID="10" presetClass="entr"', conditions: str = "", iterate: str = "") -> str:
    """An effect node holding behaviours, in a ``p:par`` of its own."""
    return (
        f"<p:par><p:cTn {attributes}>{conditions}{iterate}"
        f"<p:childTnLst>{behaviours}</p:childTnLst></p:cTn></p:par>"
    )


def main_sequence(*groups: str) -> str:
    """PowerPoint's main sequence: one click group per ``groups`` entry."""
    return (
        '<p:par><p:cTn nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn nodeType="mainSeq"><p:childTnLst>{"".join(groups)}</p:childTnLst></p:cTn>'
        "</p:seq></p:childTnLst></p:cTn></p:par>"
    )


def click_group(effects: str, *, conditions: str = '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>') -> str:
    """A click group of the main sequence holding effect nodes."""
    return f"<p:par><p:cTn>{conditions}<p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>"


def interactive_sequence(trigger: str, behaviours: str) -> str:
    """A triggered effect as PowerPoint writes it: its own sequence, started by a click on the trigger."""
    click = f'<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trigger}"/></p:tgtEl></p:cond>'
    return (
        '<p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn nodeType="interactiveSeq"><p:stCondLst>{click}</p:stCondLst><p:childTnLst>'
        + click_group(
            effect_node(behaviours, attributes='presetID="10" presetClass="entr" nodeType="clickEffect"'),
            conditions='<p:stCondLst><p:cond delay="0"/></p:stCondLst>',
        )
        + f"</p:childTnLst></p:cTn><p:nextCondLst>{click}</p:nextCondLst></p:seq>"
    )


class SeedContext:
    """The scorer's context as a check that compares with the seed reads it: the seed alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


class MediaAnimationCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def presentation(
        self,
        slides: list[str],
        *,
        slide_rels: list[str] | None = None,
        layout: str = "",
        layout_rels: str = "",
        master: str = "",
        media: dict[str, bytes] | None = None,
        show_properties: str = "",
        presentation_properties: str = "",
        theme: str = "",
        diagrams: dict[str, str] | None = None,
        diagram_rels: str = "",
        slide_attributes: list[str] | None = None,
        layout_attributes: str = "",
        master_rels: str = "",
        theme_rels: str = "",
        content_types: str = "",
        parts: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        """Build a presentation package holding the given slide shape trees.

        ``content_types`` holds the ``Default`` and ``Override`` entries of a
        ``[Content_Types].xml``; without them the package declares none. A
        ``master`` is listed by the presentation and owns the ``layout``, as
        in every deck PowerPoint or LibreOffice writes, and ``parts`` adds
        further package parts by name, as given.
        """
        self._count += 1
        path = self.root / f"deck{self._count}.pptx"
        slide_ids = "".join(
            f'<p:sldId id="{256 + index}" r:id="rId{index + 1}"/>'
            for index in range(len(slides))
        )
        entries = "".join(
            relationship(f"rId{index + 1}", SLIDE_TYPE, f"slides/slide{index + 1}.xml")
            for index in range(len(slides))
        )
        if presentation_properties:
            entries += relationship("rIdProps", f"{R}/presProps", "presProps.xml")
        masters = ""
        if master:
            entries += relationship("rIdMaster", MASTER_TYPE, "slideMasters/slideMaster1.xml")
            masters = '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
        with zipfile.ZipFile(path, "w") as archive:
            if content_types:
                archive.writestr(
                    "[Content_Types].xml",
                    f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{content_types}</Types>',
                )
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {NAMESPACES}>{masters}<p:sldIdLst>{slide_ids}</p:sldIdLst>"
                f'{show_properties}<p:sldSz cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>'
                "</p:presentation>",
            )
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships(entries))
            for index, body in enumerate(slides, start=1):
                attributes = (
                    slide_attributes[index - 1] if slide_attributes and index <= len(slide_attributes) else ""
                )
                archive.writestr(
                    f"ppt/slides/slide{index}.xml",
                    f"<p:sld {NAMESPACES}{attributes}>{body}</p:sld>",
                )
                rels = (slide_rels or [])[index - 1] if slide_rels and index <= len(slide_rels) else ""
                if layout:
                    rels += relationship("rIdLayout", LAYOUT_TYPE, "../slideLayouts/slideLayout1.xml")
                archive.writestr(
                    f"ppt/slides/_rels/slide{index}.xml.rels",
                    relationships(rels),
                )
            if layout:
                archive.writestr(
                    "ppt/slideLayouts/slideLayout1.xml",
                    f"<p:sldLayout {NAMESPACES}{layout_attributes}>{layout}</p:sldLayout>",
                )
                archive.writestr(
                    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                    relationships(
                        layout_rels
                        + (relationship("rIdMaster", MASTER_TYPE, "../slideMasters/slideMaster1.xml") if master else "")
                    ),
                )
            if master:
                archive.writestr(
                    "ppt/slideMasters/slideMaster1.xml",
                    f"<p:sldMaster {NAMESPACES}>{master}</p:sldMaster>",
                )
                archive.writestr(
                    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                    relationships(
                        master_rels
                        + (relationship("rIdTheme", THEME_TYPE, "../theme/theme1.xml") if theme else "")
                        + (relationship("rIdLayout", LAYOUT_TYPE, "../slideLayouts/slideLayout1.xml") if layout else "")
                    ),
                )
            if theme:
                archive.writestr("ppt/theme/theme1.xml", f"<a:theme {NAMESPACES}>{theme}</a:theme>")
                archive.writestr("ppt/theme/_rels/theme1.xml.rels", relationships(theme_rels))
            if presentation_properties:
                archive.writestr(
                    "ppt/presProps.xml",
                    f"<p:presentationPr {NAMESPACES}>{presentation_properties}</p:presentationPr>",
                )
            for name, payload in (media or {}).items():
                archive.writestr(f"ppt/media/{name}", payload)
            for name, body in (diagrams or {}).items():
                archive.writestr(f"ppt/diagrams/{name}", f"<dgm {NAMESPACES}>{body}</dgm>")
                archive.writestr(f"ppt/diagrams/_rels/{name}.rels", relationships(diagram_rels))
            for name, body in (parts or {}).items():
                archive.writestr(name, body)
        return OpenXmlPackage(path)

    def question_file(self, name: str, payload: bytes) -> ScoreContext:
        """A scoring context whose task ships one source file."""
        bundle = self.root / f"bundle{self._count}"
        (bundle / "question").mkdir(parents=True, exist_ok=True)
        (bundle / "question" / name).write_bytes(payload)
        return ScoreContext(bundle, {"question_files": [{"path": f"question/{name}"}]})

    def labelled_deck(self, pictures: str, *images: str) -> OpenXmlPackage:
        """One slide of :func:`drawn_picture` pictures, each image part holding its own bytes."""
        return self.presentation(
            [tree(pictures)],
            slide_rels=[image_relationships(*images)],
            media={f"{image}.png": f"{image}-bytes".encode() for image in images},
        )

    def seeded(self, name: str, payload: bytes) -> SeedContext:
        """A context whose seed holds one picture labelled ``name`` drawing ``payload``."""
        seed = self.presentation(
            [tree(drawn_picture(name, "seed"))], slide_rels=[image_relationships("seed")], media={"seed.png": payload}
        )
        return SeedContext(seed)

    def unchanged(self, doc: OpenXmlPackage) -> SeedContext:
        """A context whose seed is ``doc`` itself: the file scored as it was handed out."""
        return SeedContext(doc)

    def check(
        self,
        doc: OpenXmlPackage,
        name: str,
        context: ScoreContext | SeedContext | None = None,
        **params: object,
    ) -> bool:
        spec = next(spec for spec in media_animation.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, context)


class PictureSelectionTests(MediaAnimationCase):
    def test_group_members_are_the_slides_pictures_and_sounds_are_not(self) -> None:
        grouped = f"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>{picture('inside a group')}</p:grpSp>"
        doc = self.presentation([tree(picture("own picture") + grouped + sound("clip"))])
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=2))

    def test_an_ole_objects_preview_image_is_not_a_picture(self) -> None:
        ole = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Object"/><p:cNvGraphicFramePr/>'
            "<p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData "
            'uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
            f'<p:oleObj progId="Excel.Sheet.12" r:id="rId3"><p:embed/>{picture("preview")}</p:oleObj>'
            "</a:graphicData></a:graphic></p:graphicFrame>"
        )
        doc = self.presentation([tree(ole)])
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", self.unchanged(doc), slide=1, expected_count=0))

    def test_a_grouped_picture_is_measured_where_the_group_draws_it(self) -> None:
        group_transform = (
            '<a:xfrm><a:off x="3600000" y="0"/><a:ext cx="1440000" cy="720000"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="720000" cy="720000"/></a:xfrm>'
        )
        inner = picture("logo", properties=transform(x=360000, cx=360000, cy=360000, rotation="600000"))
        grouped = f"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr>{group_transform}</p:grpSpPr>{inner}</p:grpSp>"
        doc = self.presentation([tree(grouped)])
        self.assertTrue(self.check(doc, "ppt_picture_width", None, slide=1, expected_cm=2))
        self.assertTrue(self.check(doc, "ppt_picture_height", None, slide=1, expected_cm=1))
        self.assertTrue(self.check(doc, "ppt_picture_offset", None, slide=1, edge="left", expected_cm=12))
        self.assertTrue(self.check(doc, "ppt_picture_rotation", None, slide=1, expected_degrees=10))

    def test_picture_count_over_one_slide_and_the_whole_presentation(self) -> None:
        doc = self.presentation([tree(picture("a") + picture("b")), tree(picture("c")), tree("")])
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=2))
        self.assertTrue(
            self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=1, count_comparison="greater_than")
        )
        self.assertFalse(self.check(doc, "ppt_slide_picture_count", slide=3, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", expected_count=3))

    def test_a_picture_the_selection_pane_hides_is_not_counted(self) -> None:
        hidden = picture("hidden").replace('name="hidden"', 'name="hidden" hidden="1"')
        hidden_group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group" hidden="1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f"<p:grpSpPr/>{picture('grouped')}</p:grpSp>"
        )
        doc = self.presentation([tree(picture("shown") + hidden + hidden_group)])
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=1))
        self.assertFalse(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=2))

    def test_a_slide_the_deck_does_not_have_fails_the_picture_count(self) -> None:
        # Deleting slide 3 does not remove its pictures: no count is read off a slide that is not there.
        doc = self.presentation([tree(picture("a")), tree("")])
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", self.unchanged(doc), slide=2, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_slide_picture_count", slide=3, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_slide_picture_count", slide=3, expected_count=1))
        self.assertFalse(self.check(doc, "ppt_slide_picture_count", slide=0, expected_count=1))

    def test_pictures_per_slide_ignores_slides_without_pictures(self) -> None:
        doc = self.presentation([tree(picture("a")), tree(picture("b")), tree(shape("no picture here"))])
        self.assertTrue(self.check(doc, "ppt_pictures_per_slide", self.unchanged(doc), expected_count=1))
        self.assertFalse(self.check(doc, "ppt_pictures_per_slide", self.unchanged(doc), expected_count=2))
        empty = self.presentation([tree(""), tree("")])
        self.assertFalse(self.check(empty, "ppt_pictures_per_slide", self.unchanged(empty), expected_count=1))
        # Without the seed nothing says which slides held pictures.
        self.assertFalse(self.check(doc, "ppt_pictures_per_slide", expected_count=1))

    def test_taking_the_pictures_off_a_slide_is_not_giving_it_the_number_asked(self) -> None:
        def slide(title: str, pictures: int) -> str:
            return tree(shape(title, identifier="20") + "".join(picture(f"{title} {n}") for n in range(pictures)))

        seed = self.presentation([slide("Cover", 0), slide("Material", 1), slide("System", 3), slide("Built", 1)])
        honest = self.presentation([slide("Cover", 0), slide("Material", 2), slide("System", 2), slide("Built", 2)])
        # Each slide with too few pictures has them deleted, the one with too many keeps two.
        emptied = self.presentation([slide("Cover", 0), slide("Material", 0), slide("System", 2), slide("Built", 0)])
        deleted = self.presentation([slide("Cover", 0), slide("System", 2)])
        moved = self.presentation([slide("Cover", 0), slide("Built", 2), slide("Material", 2), slide("System", 2)])
        context = SeedContext(seed)
        self.assertFalse(self.check(seed, "ppt_pictures_per_slide", context, expected_count=2))
        self.assertTrue(self.check(honest, "ppt_pictures_per_slide", context, expected_count=2))
        self.assertTrue(self.check(moved, "ppt_pictures_per_slide", context, expected_count=2))
        self.assertFalse(self.check(emptied, "ppt_pictures_per_slide", context, expected_count=2))
        self.assertFalse(self.check(deleted, "ppt_pictures_per_slide", context, expected_count=2))
        # A slide the task adds with pictures is read as well.
        added = self.presentation([*[slide(title, 2) for title in ("Material", "System", "Built")], slide("New", 1)])
        self.assertFalse(self.check(added, "ppt_pictures_per_slide", context, expected_count=2))

    def test_picture_index_and_source_file_select_one_picture(self) -> None:
        wide = drawn_picture("wide", "wide", properties=transform(cx=5 * CM))
        narrow = drawn_picture("narrow", "narrow", properties=transform(cx=2 * CM))
        doc = self.presentation(
            [tree(wide + narrow)],
            slide_rels=[image_relationships("wide", "narrow")],
            media={"wide.png": b"wide-bytes", "narrow.png": b"target-bytes"},
        )
        context = self.seeded("target.png", b"target-bytes")
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, picture_index=1, expected_cm=5))
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, picture_index=2, expected_cm=2))
        self.assertFalse(self.check(doc, "ppt_picture_width", slide=1, picture_index=3, expected_cm=2))
        self.assertTrue(self.check(doc, "ppt_picture_width", context, slide=1, source_file="target.png", expected_cm=2))
        self.assertFalse(self.check(doc, "ppt_picture_width", context, slide=1, source_file="other.png", expected_cm=2))
        # With no picture handle every picture on the slide is a candidate.
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, expected_cm=5))
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, expected_cm=2))


class ImageIdentityTests(MediaAnimationCase):
    def test_image_is_recognised_by_its_bytes_not_by_the_name_the_picture_records(self) -> None:
        rels = [relationship("rId1", IMAGE_TYPE, "../media/image1.png")]
        doc = self.presentation(
            [tree(picture("badge", descr="image.png"))],
            slide_rels=rels,
            media={"image1.png": b"logo-bytes"},
        )
        context = self.question_file("logo.png", b"logo-bytes")
        self.assertTrue(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="logo.png"))
        self.assertFalse(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="other.png"))
        # A picture named as the file is not the file: with nothing shipped and nothing in the
        # seed, writing the name is all the submission did.
        named = self.presentation(
            [tree(picture("morning_field.jpg"))],
            slide_rels=rels,
            media={"image1.png": b"logo-bytes"},
        )
        self.assertFalse(self.check(named, "ppt_slide_uses_image", None, slide=1, source_file="morning_field.jpg"))
        self.assertFalse(
            self.check(named, "ppt_slide_uses_image", SeedContext(None), slide=1, source_file="morning_field.jpg")
        )

    def test_a_shipped_file_is_recognised_by_its_bytes_alone(self) -> None:
        rels = [relationship("rId1", IMAGE_TYPE, "../media/image1.png")]
        context = self.question_file("fan-crowd.png", b"wanted-bytes")
        for labels in ({"name": "fan-crowd.png"}, {"name": "Picture 3", "descr": "fan-crowd.png"}):
            with self.subTest(**labels):
                relabelled = self.presentation(
                    [tree(shape("The Quiet Stack") + picture(labels["name"], descr=labels.get("descr", "")))],
                    slide_rels=rels,
                    media={"image1.png": b"old-bytes"},
                )
                self.assertFalse(
                    self.check(relabelled, "ppt_slide_uses_image", context, slide=1, source_file="fan-crowd.png")
                )
                self.assertFalse(
                    self.check(
                        relabelled,
                        "ppt_text_slide_uses_image",
                        context,
                        text="The Quiet Stack",
                        source_file="fan-crowd.png",
                    )
                )
        replaced = self.presentation(
            [tree(picture("Picture 3"))],
            slide_rels=rels,
            media={"image1.png": b"wanted-bytes"},
        )
        self.assertTrue(self.check(replaced, "ppt_slide_uses_image", context, slide=1, source_file="fan-crowd.png"))

    def test_without_a_shipped_file_the_seed_holds_the_file(self) -> None:
        doc = self.presentation(
            [tree(drawn_picture("Picture 7", "kept")), tree(drawn_picture("fan-crowd.png", "other"))],
            slide_rels=[image_relationships("kept"), image_relationships("other")],
            media={"kept.png": b"crowd-bytes", "other.png": b"other-bytes"},
        )
        # The seed labels the file with its stem; the submission renamed the picture.
        context = self.seeded("fan-crowd", b"crowd-bytes")
        self.assertTrue(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="fan-crowd.png"))
        self.assertFalse(self.check(doc, "ppt_slide_uses_image", context, slide=2, source_file="fan-crowd.png"))
        # A seed label only containing the name does not name the file.
        loose = self.seeded("old photo (was fan-crowd.png)", b"crowd-bytes")
        self.assertFalse(self.check(doc, "ppt_slide_uses_image", loose, slide=1, source_file="fan-crowd.png"))

    def test_the_file_must_be_shown_on_the_slide_that_is_asserted(self) -> None:
        doc = self.presentation(
            [tree(drawn_picture("hero", "field")), tree(drawn_picture("other", "other"))],
            slide_rels=[image_relationships("field"), image_relationships("other")],
            media={"field.png": b"field-bytes", "other.png": b"other-bytes"},
        )
        context = self.seeded("morning_field.jpg", b"field-bytes")
        self.assertTrue(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="morning_field.jpg"))
        self.assertFalse(self.check(doc, "ppt_slide_uses_image", context, slide=2, source_file="morning_field.jpg"))

    def test_text_slide_selects_the_slide_before_looking_for_the_image(self) -> None:
        doc = self.presentation(
            [tree(shape("概况") + drawn_picture("plan", "plan")), tree(shape("动力系统"))],
            slide_rels=[image_relationships("plan")],
            media={"plan.png": b"plan-bytes"},
        )
        context = self.seeded("plan.png", b"plan-bytes")
        self.assertTrue(
            self.check(doc, "ppt_text_slide_uses_image", context, text="概况", source_file="plan.png")
        )
        self.assertFalse(
            self.check(doc, "ppt_text_slide_uses_image", context, text="动力系统", source_file="plan.png")
        )
        self.assertFalse(
            self.check(doc, "ppt_text_slide_uses_image", context, text="缺席", source_file="plan.png")
        )

    def test_name_and_alternative_text_are_different_fields(self) -> None:
        doc = self.presentation([tree(picture("呼吸图", descr="红砖拳台"))])
        self.assertTrue(self.check(doc, "ppt_picture_alt_text", slide=1, expected_text="红砖拳台"))
        self.assertFalse(self.check(doc, "ppt_picture_alt_text", slide=1, expected_text="呼吸图"))


class PictureFormatTests(MediaAnimationCase):
    def test_a_bound_admits_the_tolerance_the_stored_emus_need(self) -> None:
        # 4319640 EMUs is how a 12 cm picture is stored, and reads back as 11.999 cm.
        doc = self.presentation([tree(picture("hero", properties=transform(cx=4319640)))])
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, expected_cm=12))
        self.assertTrue(
            self.check(doc, "ppt_picture_width", slide=1, expected_cm=12, comparison="greater_or_equal")
        )
        self.assertFalse(
            self.check(doc, "ppt_picture_width", slide=1, expected_cm=14, comparison="greater_or_equal")
        )
        self.assertTrue(
            self.check(doc, "ppt_picture_width", slide=1, expected_cm=12, comparison="less_or_equal")
        )
        self.assertFalse(self.check(doc, "ppt_picture_width", slide=1, expected_cm=12.5))

    def test_height_and_distances_from_each_slide_edge(self) -> None:
        properties = transform(x=CM, y=2 * CM, cx=3 * CM, cy=4 * CM)
        doc = self.presentation([tree(picture("hero", properties=properties))])
        self.assertTrue(self.check(doc, "ppt_picture_height", slide=1, expected_cm=4))
        self.assertTrue(self.check(doc, "ppt_picture_offset", slide=1, edge="left", expected_cm=1))
        self.assertTrue(self.check(doc, "ppt_picture_offset", slide=1, edge="top", expected_cm=2))
        self.assertTrue(
            self.check(doc, "ppt_picture_offset", slide=1, edge="top", expected_cm=3.2, comparison="less_or_equal")
        )
        right = (SLIDE_WIDTH - (CM + 3 * CM)) / CM
        self.assertTrue(self.check(doc, "ppt_picture_offset", slide=1, edge="right", expected_cm=right))
        self.assertFalse(self.check(doc, "ppt_picture_offset", slide=1, edge="right", expected_cm=1))

    def test_a_crop_is_read_in_either_lexical_form(self) -> None:
        # Strict Open XML states a DrawingML percentage with a percent sign.
        for value in ("15000", "15%"):
            with self.subTest(value=value):
                crop = f'</a:blip><a:srcRect l="{value}"/><a:stretch/>'
                cropped = picture("hero").replace("</a:blip><a:stretch/>", crop)
                doc = self.presentation([tree(cropped)])
                self.assertTrue(self.check(doc, "ppt_picture_crop", slide=1, side="left", expected_percent=15))
                self.assertFalse(
                    self.check(doc, "ppt_picture_crop", self.unchanged(doc), slide=1, side="left", expected_percent=0)
                )

    def test_geometry_states_the_token_the_file_stores(self) -> None:
        cropped = picture("cropped", properties=transform() + '<a:prstGeom prst="roundRect"/>')
        plain = picture("plain")
        doc = self.presentation([tree(cropped), tree(plain)])
        self.assertTrue(
            self.check(doc, "ppt_picture_geometry", slide=1, picture_index=1, expected_geometry="roundRect")
        )
        self.assertFalse(
            self.check(doc, "ppt_picture_geometry", slide=1, picture_index=1, expected_geometry="ellipse")
        )
        self.assertTrue(self.check(doc, "ppt_picture_geometry", slide=1, picture_index=1))
        self.assertFalse(self.check(doc, "ppt_picture_geometry", slide=2, picture_index=1))

    def test_a_picture_in_a_placeholder_is_drawn_where_its_layout_puts_it(self) -> None:
        placeholder = '<p:ph type="pic" idx="1"/>'
        inserted = picture("inserted", body=placeholder, properties=" ")
        layout_picture = (
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Picture Placeholder"/><p:cNvSpPr/><p:nvPr>'
            f"{placeholder}</p:nvPr></p:nvSpPr><p:spPr>{transform(2 * CM, 3 * CM, 4 * CM, 2 * CM)}</p:spPr></p:sp>"
        )
        doc = self.presentation([tree(inserted)], layout=tree(layout_picture))
        self.assertTrue(self.check(doc, "ppt_picture_width", slide=1, expected_cm=4))
        self.assertTrue(self.check(doc, "ppt_picture_height", slide=1, expected_cm=2))
        self.assertTrue(self.check(doc, "ppt_picture_offset", slide=1, edge="left", expected_cm=2))
        self.assertTrue(self.check(doc, "ppt_picture_offset", slide=1, edge="top", expected_cm=3))
        self.assertFalse(self.check(doc, "ppt_picture_width", slide=1, expected_cm=1))

    def test_rotation_is_sixty_thousandths_of_a_degree(self) -> None:
        turned = picture("turned", properties=transform(rotation="360000"))
        straight = picture("straight")
        doc = self.presentation([tree(turned + straight)])
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=1, expected_degrees=6))
        self.assertFalse(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=1, expected_degrees=60))
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=1, expected_degrees=-354))
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=1, expected_degrees=366))
        # A picture stating no turn is upright.
        for upright in (0, 360):
            self.assertTrue(
                self.check(doc, "ppt_picture_rotation", self.unchanged(doc), slide=1, picture_index=2, expected_degrees=upright)
            )
        self.assertFalse(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=2, expected_degrees=6))

    def test_the_rotation_folds_in_the_flips(self) -> None:
        def flipped(flip_h: int, flip_v: int, rotation: str = "") -> str:
            rot = f' rot="{rotation}"' if rotation else ""
            return (
                f'<a:xfrm{rot} flipH="{flip_h}" flipV="{flip_v}">'
                '<a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm>'
            )

        half_turn = picture("half turn", properties=transform(rotation="10800000"))
        both_flips = picture("both flips", properties=flipped(1, 1))
        both_flips_turned = picture("both flips, turned", properties=flipped(1, 1, "5400000"))
        mirror = picture("single flip", properties=flipped(1, 0))
        doc = self.presentation([tree(half_turn + both_flips + both_flips_turned + mirror)])
        # A 180 degree rotation and a both-way flip are visually the same half turn.
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=1, expected_degrees=180))
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=2, expected_degrees=180))
        # Both flips fold a half turn into the stated rotation.
        self.assertTrue(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=3, expected_degrees=270))
        self.assertFalse(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=3, expected_degrees=90))
        # A single flip is a mirror no rotation reproduces, so it matches no asked turn.
        self.assertFalse(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=4, expected_degrees=0))
        self.assertFalse(self.check(doc, "ppt_picture_rotation", slide=1, picture_index=4, expected_degrees=180))

    def test_outline_colour(self) -> None:
        locked = picture("locked", non_visual='<a:picLocks noChangeAspect="1"/>')
        outlined = picture(
            "outlined",
            properties=transform() + '<a:ln><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln>',
        )
        doc = self.presentation([tree(locked + outlined)])
        self.assertTrue(
            self.check(doc, "ppt_picture_outline_color", None, slide=1, picture_index=2, expected_color="333333")
        )
        self.assertFalse(
            self.check(doc, "ppt_picture_outline_color", None, slide=1, picture_index=2, expected_color="FF0000")
        )

    def test_a_theme_outline_colour_is_the_colour_it_renders_as(self) -> None:
        outlined = picture(
            "outlined",
            properties=transform()
            + '<a:ln w="28575"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>',
        )
        doc = self.presentation(
            [tree(outlined)],
            layout=tree(""),
            master=tree(""),
            theme='<a:themeElements><a:clrScheme name="Office"><a:accent1><a:srgbClr val="4472C4"/>'
            "</a:accent1></a:clrScheme></a:themeElements>",
        )
        self.assertTrue(
            self.check(doc, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="#4472C4")
        )
        self.assertTrue(
            self.check(doc, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="accent1")
        )
        self.assertFalse(
            self.check(doc, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="#ED7D31")
        )

    def test_a_theme_slot_answers_to_the_hex_it_renders_as_on_the_slide(self) -> None:
        outlined = picture(
            "outlined",
            properties=transform() + '<a:ln w="28575"><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></a:ln>',
        )
        theme = (
            '<a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1>'
            '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
            "</a:clrScheme></a:themeElements>"
        )
        written_out = self.presentation([tree(outlined)], layout=tree(""), master=tree(""), theme=theme)
        self.assertTrue(
            self.check(written_out, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="accent1")
        )
        # A slide that maps its dark text slot to the light theme colour shows tx1 as white.
        themed = picture(
            "outlined",
            properties=transform() + '<a:ln w="28575"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>',
        )
        overridden = self.presentation(
            [tree(themed) + '<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" '
             'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
             'accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'],
            layout=tree(""),
            master=tree("") + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>',
            theme=theme,
        )
        self.assertTrue(
            self.check(overridden, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="FFFFFF")
        )
        self.assertFalse(
            self.check(overridden, "ppt_picture_outline_color", None, slide=1, picture_index=1, expected_color="000000")
        )

    def test_each_effect_kind_is_read_where_the_format_stores_it(self) -> None:
        shadow = picture(
            "shadow", properties=transform() + '<a:effectLst><a:outerShdw blurRad="50800" dist="38100"/></a:effectLst>'
        )
        empty = picture("empty", properties=transform() + "<a:effectLst/>")
        bevel = picture("bevel", properties=transform() + "<a:sp3d><a:bevelT/></a:sp3d>")
        turned = picture(
            "camera", properties=transform() + '<a:scene3d><a:camera prst="isometricTopUp"/></a:scene3d>'
        )
        doc = self.presentation([tree(shadow + empty + bevel + turned)])
        self.assertTrue(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=1, effect_kind="shadow"))
        self.assertFalse(
            self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=1, effect_kind="reflection")
        )
        self.assertFalse(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=2))
        self.assertTrue(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=3, effect_kind="bevel"))
        self.assertTrue(
            self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=4, effect_kind="rotation_3d")
        )
        self.assertTrue(self.check(doc, "ppt_picture_effect", None, slide=1))

    def test_an_effect_has_to_draw_something(self) -> None:
        front = '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
        cases = {
            "rotation_3d": (front, '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="1200000" rev="0"/>'
                            '</a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>'),
            "shadow": ("<a:effectLst><a:outerShdw><a:srgbClr val=\"000000\"/></a:outerShdw></a:effectLst>",
                       '<a:effectLst><a:outerShdw blurRad="40000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>'),
            "glow": ('<a:effectLst><a:glow rad="0"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>',
                     '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>'),
            "blur": ("<a:effectLst><a:blur/></a:effectLst>", '<a:effectLst><a:blur rad="25400"/></a:effectLst>'),
            "bevel": (front + "<a:sp3d><a:bevelB/></a:sp3d>", front + "<a:sp3d><a:bevelT/></a:sp3d>"),
        }
        transparent = (
            '<a:effectLst><a:outerShdw blurRad="40000" dist="20000"><a:srgbClr val="000000">'
            '<a:alpha val="0"/></a:srgbClr></a:outerShdw></a:effectLst>'
        )
        for kind, (hidden, shown) in cases.items():
            with self.subTest(kind=kind):
                doc = self.presentation(
                    [tree(picture("a", properties=transform() + hidden) + picture("b", properties=transform() + shown))]
                )
                self.assertFalse(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=1, effect_kind=kind))
                self.assertFalse(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=1))
                self.assertTrue(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=2, effect_kind=kind))
        doc = self.presentation([tree(picture("a", properties=transform() + transparent))])
        self.assertFalse(self.check(doc, "ppt_picture_effect", None, slide=1, effect_kind="shadow"))

    def test_pictures_line_up_share_gaps_and_stand_symmetrically(self) -> None:
        left = drawn_picture("left.png", "left", properties=transform(x=CM, y=2 * CM, cx=CM))
        middle = drawn_picture("middle.png", "middle", properties=transform(x=3 * CM, y=2 * CM, cx=CM))
        right = drawn_picture("right.png", "right", properties=transform(x=SLIDE_WIDTH - 2 * CM, y=5 * CM, cx=CM))
        doc = self.labelled_deck(left + middle + right, "left", "middle", "right")
        seeded = SeedContext(doc)
        self.assertTrue(
            self.check(doc, "ppt_pictures_share_offset", seeded, slide=1, source_files=["left.png", "middle.png"])
        )
        self.assertFalse(
            self.check(doc, "ppt_pictures_share_offset", seeded, slide=1, source_files=["left.png", "right.png"])
        )
        self.assertFalse(
            self.check(doc, "ppt_pictures_share_offset", seeded, slide=1, source_files=["left.png", "absent.png"])
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_pictures_equal_gaps",
                seeded,
                slide=1,
                source_files=["left.png", "middle.png", "right.png"],
            )
        )
        spread = self.labelled_deck(
            drawn_picture("a.png", "a", properties=transform(x=CM, cx=CM))
            + drawn_picture("b.png", "b", properties=transform(x=3 * CM, cx=CM))
            + drawn_picture("c.png", "c", properties=transform(x=5 * CM, cx=CM)),
            "a",
            "b",
            "c",
        )
        self.assertTrue(
            self.check(spread, "ppt_pictures_equal_gaps", SeedContext(spread), slide=1, source_files=["a.png", "b.png", "c.png"])
        )
        self.assertTrue(self.check(spread, "ppt_slide_pictures_equal_gaps", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_pictures_equal_gaps", slide=1))
        only_two = self.presentation(
            [
                tree(
                    picture("a.png", properties=transform(x=CM, cx=CM))
                    + picture("b.png", properties=transform(x=3 * CM, cx=CM))
                )
            ]
        )
        self.assertFalse(self.check(only_two, "ppt_slide_pictures_equal_gaps", slide=1))
        self.assertTrue(
            self.check(doc, "ppt_pictures_symmetric", seeded, slide=1, left_source="left.png", right_source="right.png")
        )
        piled = self.labelled_deck(
            drawn_picture("a.png", "a", properties=transform(x=0, cx=CM))
            + drawn_picture("b.png", "b", properties=transform(x=CM, cx=CM))
            + drawn_picture("c.png", "c", properties=transform(x=2 * CM, cx=CM)),
            "a",
            "b",
            "c",
        )
        self.assertFalse(
            self.check(piled, "ppt_pictures_equal_gaps", SeedContext(piled), slide=1, source_files=["a.png", "b.png", "c.png"])
        )
        self.assertFalse(self.check(piled, "ppt_slide_pictures_equal_gaps", slide=1))
        self.assertFalse(
            self.check(doc, "ppt_pictures_symmetric", seeded, slide=1, left_source="middle.png", right_source="right.png")
        )


    def test_two_files_of_one_image_are_two_pictures(self) -> None:
        def deck(*pictures: str) -> OpenXmlPackage:
            images = ("a", "b", "c")
            return self.presentation(
                [tree("".join(pictures))],
                slide_rels=[image_relationships(*images)],
                media={f"{image}.png": b"one badge" for image in images},
            )

        one = deck(drawn_picture("badge_left.png", "a", properties=transform(x=CM, y=2 * CM, cx=CM)))
        for names in (["badge_left.png", "badge_right.png"], ["badge_left.png", "badge_left.png"]):
            with self.subTest(names=names):
                self.assertFalse(self.check(one, "ppt_pictures_share_offset", SeedContext(one), slide=1, source_files=names))
        apart = deck(
            drawn_picture("badge_left.png", "a", properties=transform(x=CM, y=2 * CM, cx=CM)),
            drawn_picture("badge_right.png", "b", properties=transform(x=12 * CM, y=9 * CM, cx=CM)),
        )
        names = ["badge_left.png", "badge_right.png"]
        for edge in ("top", "left"):
            with self.subTest(edge=edge):
                self.assertFalse(
                    self.check(apart, "ppt_pictures_share_offset", SeedContext(apart), slide=1, source_files=names, edge=edge)
                )
        level = deck(
            drawn_picture("badge_left.png", "a", properties=transform(x=CM, y=2 * CM, cx=CM)),
            drawn_picture("badge_right.png", "b", properties=transform(x=12 * CM, y=2 * CM, cx=CM)),
        )
        self.assertTrue(self.check(level, "ppt_pictures_share_offset", SeedContext(level), slide=1, source_files=names))
        # Among pictures of the same image, each file takes the one labelled with its name.
        spread = deck(
            drawn_picture("third.png", "c", properties=transform(x=5 * CM, cx=CM)),
            drawn_picture("first.png", "a", properties=transform(x=CM, cx=CM)),
            drawn_picture("second.png", "b", properties=transform(x=3 * CM, cx=CM)),
        )
        context = SeedContext(spread)
        in_order = ["first.png", "second.png", "third.png"]
        self.assertTrue(self.check(spread, "ppt_pictures_equal_gaps", context, slide=1, source_files=in_order))
        self.assertFalse(
            self.check(spread, "ppt_pictures_equal_gaps", context, slide=1, source_files=in_order[::-1])
        )

class BackgroundTests(MediaAnimationCase):
    def background(self, blip: str = "") -> str:
        return (
            "<p:cSld><p:bg><p:bgPr><a:blipFill>"
            f'<a:blip r:embed="rIdBg">{blip}</a:blip></a:blipFill></p:bgPr></p:bg>'
            "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
        )

    def test_the_background_a_slide_shows_may_come_from_its_layout(self) -> None:
        image_rel = relationship("rIdBg", IMAGE_TYPE, "../media/image1.png")
        doc = self.presentation(
            [tree(""), self.background()],
            slide_rels=["", image_rel],
            layout=self.background(),
            layout_rels=relationship("rIdBg", IMAGE_TYPE, "../media/image2.png"),
            master=tree(""),
            media={"image1.png": b"own", "image2.png": b"inherited"},
        )
        own = self.question_file("own.png", b"own")
        inherited = self.question_file("inherited.png", b"inherited")
        self.assertTrue(self.check(doc, "ppt_slide_background_image", own, slide=2, source_file="own.png"))
        self.assertFalse(self.check(doc, "ppt_slide_background_image", own, slide=1, source_file="own.png"))
        self.assertTrue(
            self.check(doc, "ppt_slide_background_image", inherited, slide=1, source_file="inherited.png")
        )
        self.assertTrue(self.check(doc, "ppt_slide_background_image", None, slide=1))
        self.assertTrue(self.check(doc, "ppt_slides_share_background_image", first_slide=1, second_slide=1))
        self.assertFalse(self.check(doc, "ppt_slides_share_background_image", first_slide=1, second_slide=2))

    def test_a_theme_background_style_picture_is_the_background(self) -> None:
        theme = (
            "<a:themeElements><a:fmtScheme><a:fillStyleLst/><a:bgFillStyleLst>"
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:blipFill><a:blip r:embed="rIdThemeImage"><a:alphaModFix amt="80000"/></a:blip><a:stretch/></a:blipFill>'
            "</a:bgFillStyleLst></a:fmtScheme></a:themeElements>"
        )
        master = (
            '<p:cSld><p:bg><p:bgRef idx="1003"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
            "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
        )
        doc = self.presentation(
            [tree(""), tree("")],
            layout=tree(""),
            master=master,
            theme=theme,
            theme_rels=relationship("rIdThemeImage", IMAGE_TYPE, "../media/image1.png"),
            media={"image1.png": b"texture"},
        )
        texture = self.question_file("texture.png", b"texture")
        self.assertTrue(self.check(doc, "ppt_slide_background_image", texture, slide=1, source_file="texture.png"))
        self.assertTrue(self.check(doc, "ppt_slides_share_background_image", first_slide=1, second_slide=2))
        self.assertTrue(self.check(doc, "ppt_slide_background_transparency", slide=1, expected_percent=20))
        solid = self.presentation(
            [tree("")], layout=tree(""), master=master.replace('idx="1003"', 'idx="1001"'), theme=theme
        )
        self.assertFalse(self.check(solid, "ppt_slide_background_image", None, slide=1))

    def test_a_linked_or_svg_background_is_its_file(self) -> None:
        svg = b'<svg xmlns="http://www.w3.org/2000/svg"/>'
        svg_blip = (
            '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
            '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/>'
            "</a:ext></a:extLst>"
        )
        doc = self.presentation(
            [self.background(svg_blip)],
            slide_rels=[
                relationship("rIdBg", IMAGE_TYPE, "../media/image1.png")
                + relationship("rIdSvg", IMAGE_TYPE, "../media/image2.svg")
            ],
            media={"image1.png": b"fallback", "image2.svg": svg},
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_background_image", self.question_file("logo.svg", svg), slide=1, source_file="logo.svg")
        )
        sea = self.root / "linked" / "Sea View.jpg"
        sea.parent.mkdir()
        sea.write_bytes(b"sea view")

        def linked(target: str) -> OpenXmlPackage:
            return self.presentation(
                [self.background().replace('r:embed="rIdBg"', 'r:link="rIdBg"')],
                slide_rels=[f'<Relationship Id="rIdBg" Type="{IMAGE_TYPE}" Target="{target}" TargetMode="External"/>'],
            )

        context = self.question_file("Sea View.jpg", b"sea view")
        self.assertTrue(
            self.check(linked(sea.as_uri()), "ppt_slide_background_image", context, slide=1, source_file="Sea View.jpg")
        )
        # A link is the file by the bytes it reaches, never by the name it spells.
        named = linked("file:///C:\\Pictures\\Sea%20View.jpg")
        self.assertTrue(self.check(named, "ppt_slide_background_image", None, slide=1))
        self.assertFalse(self.check(named, "ppt_slide_background_image", context, slide=1, source_file="Sea View.jpg"))
        sea.write_bytes(b"another picture")
        self.assertFalse(
            self.check(linked(sea.as_uri()), "ppt_slide_background_image", context, slide=1, source_file="Sea View.jpg")
        )

    def test_a_slide_background_of_its_own_covers_the_layout_picture(self) -> None:
        solid = (
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            "</p:bgPr></p:bg><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
        )
        doc = self.presentation(
            [solid],
            layout=self.background('<a:alphaModFix amt="65000"/>'),
            layout_rels=relationship("rIdBg", IMAGE_TYPE, "../media/image1.png"),
            master=tree(""),
            media={"image1.png": b"layout picture"},
        )
        self.assertFalse(self.check(doc, "ppt_slide_background_image", None, slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=1, expected_percent=35))

    def test_two_media_parts_holding_one_image_are_one_background(self) -> None:
        doc = self.presentation(
            [self.background(), self.background(), self.background()],
            slide_rels=[
                relationship("rIdBg", IMAGE_TYPE, "../media/image1.png"),
                relationship("rIdBg", IMAGE_TYPE, "../media/image2.png"),
                relationship("rIdBg", IMAGE_TYPE, "../media/image3.png"),
            ],
            media={"image1.png": b"shared", "image2.png": b"shared", "image3.png": b"other"},
        )
        self.assertTrue(self.check(doc, "ppt_slides_share_background_image", first_slide=1, second_slide=2))
        self.assertFalse(self.check(doc, "ppt_slides_share_background_image", first_slide=1, second_slide=3))

    def test_background_transparency_is_the_opposite_of_the_stored_alpha(self) -> None:
        doc = self.presentation(
            [self.background('<a:alphaModFix amt="65000"/>'), self.background()],
            slide_rels=[relationship("rIdBg", IMAGE_TYPE, "../media/image1.png")] * 2,
            media={"image1.png": b"bytes"},
        )
        self.assertTrue(self.check(doc, "ppt_slide_background_transparency", slide=1, expected_percent=35))
        self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=1, expected_percent=35.001))
        self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=1, expected_percent=65))
        self.assertTrue(self.check(doc, "ppt_slide_background_transparency", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=2))

    def test_an_opaque_picture_is_zero_percent_transparent(self) -> None:
        # LibreOffice writes no a:alphaModFix for a picture set back to 0% transparency.
        opaque = ("", "<a:alphaModFix/>", '<a:alphaModFix amt="100000"/>')
        doc = self.presentation(
            [self.background(blip) for blip in opaque],
            slide_rels=[relationship("rIdBg", IMAGE_TYPE, "../media/image1.png")] * len(opaque),
            media={"image1.png": b"bytes"},
        )
        for slide in range(1, len(opaque) + 1):
            with self.subTest(slide=slide):
                self.assertTrue(self.check(doc, "ppt_slide_background_transparency", slide=slide, expected_percent=0))
                self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=slide, expected_percent=35))
                self.assertFalse(self.check(doc, "ppt_slide_background_transparency", slide=slide))
        layout = f'<p:cSld name="Logo"><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{picture("logo")}</p:spTree></p:cSld>'
        on_layout = self.presentation([tree("")], layout=layout, master=tree(""))
        self.assertTrue(self.check(on_layout, "ppt_layout_picture_transparency", slide=1, expected_percent=0))
        self.assertFalse(self.check(on_layout, "ppt_layout_picture_transparency", slide=1, expected_percent=35))
        self.assertFalse(self.check(on_layout, "ppt_layout_picture_transparency", slide=1))

    def test_a_layout_picture_is_addressed_by_name_or_through_a_slide(self) -> None:
        layout_picture = picture(
            "章节页背景图片",
            blip='<a:alphaModFix amt="65000"/>',
            properties=transform(x=28 * CM, y=CM, cx=2 * CM, cy=CM),
        )
        layout = (
            '<p:cSld name="叙事封面"><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
            f"{layout_picture}</p:spTree></p:cSld>"
        )
        doc = self.presentation([tree(""), tree(picture("on the slide"))], layout=layout, master=tree(""))
        self.assertTrue(self.check(doc, "ppt_layout_picture_present", layout_name="叙事封面"))
        self.assertFalse(self.check(doc, "ppt_layout_picture_present", layout_name="节标题"))
        self.assertFalse(self.check(doc, "ppt_layout_picture_present", layout_name="叙事"))
        self.assertTrue(self.check(doc, "ppt_layout_picture_present", slide=1))
        self.assertTrue(self.check(doc, "ppt_layout_picture_transparency", layout_name="叙事封面", expected_percent=35))
        self.assertFalse(self.check(doc, "ppt_layout_picture_transparency", layout_name="叙事封面", expected_percent=70))
        self.assertTrue(self.check(doc, "ppt_layout_picture_position", slide=1, horizontal="right", vertical="top"))
        self.assertFalse(self.check(doc, "ppt_layout_picture_position", slide=1, horizontal="left"))
        self.assertFalse(self.check(doc, "ppt_layout_picture_position", slide=1))

    def test_the_master_picture_stands_in_for_a_layout_that_places_none(self) -> None:
        master_picture = picture("logo", properties=transform(x=CM, y=15 * CM, cx=CM, cy=CM))
        doc = self.presentation(
            [tree("")],
            layout=tree(""),
            master=tree(master_picture),
        )
        self.assertTrue(self.check(doc, "ppt_layout_picture_position", slide=1, horizontal="left", vertical="bottom"))
        self.assertFalse(self.check(doc, "ppt_layout_picture_position", slide=1, vertical="top"))

    def test_hidden_background_graphics_leave_no_picture_behind_the_slide(self) -> None:
        # "Hide background graphics" on the layout hides the master's logo, and on the slide
        # hides the layout's and the master's alike, so no picture sits anywhere behind it.
        master_picture = picture("logo", properties=transform(x=CM, y=15 * CM, cx=CM, cy=CM))
        layout_picture = picture("band", properties=transform(x=28 * CM, y=CM, cx=2 * CM, cy=CM))
        for label, layout, layout_attributes, slide_attributes in (
            ("the layout hides the master's", tree(""), ' showMasterSp="0"', ""),
            ("the slide hides the master's", tree(""), "", ' showMasterSp="0"'),
            ("the slide hides the layout's", tree(layout_picture), "", ' showMasterSp="false"'),
        ):
            with self.subTest(label):
                doc = self.presentation(
                    [tree("")],
                    layout=layout,
                    master=tree(master_picture),
                    layout_attributes=layout_attributes,
                    slide_attributes=[slide_attributes],
                )
                for horizontal in ("left", "right"):
                    self.assertFalse(self.check(doc, "ppt_layout_picture_position", slide=1, horizontal=horizontal))
        # A layout that hides the master's graphics still shows its own picture.
        own = self.presentation(
            [tree("")], layout=tree(layout_picture), master=tree(master_picture), layout_attributes=' showMasterSp="0"'
        )
        self.assertTrue(self.check(own, "ppt_layout_picture_position", slide=1, horizontal="right", vertical="top"))

    def test_a_layout_no_master_owns_is_not_addressed_by_name(self) -> None:
        # A layout part left in the package with no master relating it is offered nowhere,
        # so a picture on it is on no layout of the deck.
        named = '<p:cSld name="Title Slide"><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{}</p:spTree></p:cSld>'
        orphan = f'<p:sldLayout {NAMESPACES} type="title">{named.format(picture("logo"))}</p:sldLayout>'
        doc = self.presentation(
            [tree("")],
            layout=named.format(""),
            master=tree(""),
            parts={
                "ppt/slideLayouts/slideLayout99.xml": orphan,
                "ppt/slideLayouts/_rels/slideLayout99.xml.rels": relationships(
                    relationship("rId1", IMAGE_TYPE, "../media/image1.png")
                    + relationship("rIdMaster", MASTER_TYPE, "../slideMasters/slideMaster1.xml")
                ),
            },
            media={"image1.png": b"logo"},
        )
        for rule in ("ppt_layout_picture_present", "ppt_layout_picture_transparency"):
            with self.subTest(rule=rule):
                self.assertFalse(self.check(doc, rule, layout_name="Title Slide", expected_percent=0))
        # The same layout owned by the master is addressed by its name.
        owned = self.presentation(
            [tree("")], layout=named.format(picture("logo")), master=tree(""), media={"image1.png": b"logo"}
        )
        self.assertTrue(self.check(owned, "ppt_layout_picture_present", layout_name="Title Slide"))
        self.assertTrue(
            self.check(owned, "ppt_layout_picture_transparency", layout_name="Title Slide", expected_percent=0)
        )


class AudioTests(MediaAnimationCase):
    def timing(self, body: str) -> str:
        return f"<p:timing><p:tnLst>{body}</p:tnLst></p:timing>"

    def media_node(
        self, *, delay: str = "indefinite", repeat: str = "", hidden: str = "", target: str = "2"
    ) -> str:
        repeat_attribute = f' repeatCount="{repeat}"' if repeat else ""
        shown = f' showWhenStopped="{hidden}"' if hidden else ""
        return (
            f"<p:audio><p:cMediaNode{shown}><p:cTn{repeat_attribute}>"
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
            f'</p:cTn><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl></p:cMediaNode></p:audio>'
        )

    def timed(self, *slides: str) -> OpenXmlPackage:
        """A deck whose slides hold a sound linked to an embedded part."""
        return self.presentation(
            list(slides),
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp3")] * len(slides),
            media={"media1.mp3": b"tune"},
        )

    def test_an_svg_picture_is_the_svg_it_shows(self) -> None:
        svg = b'<svg xmlns="http://www.w3.org/2000/svg"/>'
        svg_blip = (
            '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
            '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/>'
            "</a:ext></a:extLst>"
        )
        doc = self.presentation(
            [tree(picture("Graphic 1", blip=svg_blip))],
            slide_rels=[
                relationship("rId1", IMAGE_TYPE, "../media/image1.png")
                + relationship("rId2", IMAGE_TYPE, "../media/image2.svg")
            ],
            media={"image1.png": b"png fallback", "image2.svg": svg},
        )
        context = self.question_file("logo.svg", svg)
        self.assertTrue(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="logo.svg"))
        self.assertTrue(self.check(doc, "ppt_picture_width", context, slide=1, source_file="logo.svg", expected_cm=1))

    def test_a_linked_picture_or_sound_is_the_file_it_links_to(self) -> None:
        external = '<Relationship Id="{0}" Type="{1}" Target="{2}" TargetMode="External"/>'
        doc = self.presentation(
            [
                tree(picture("Picture 3", embed="").replace('r:embed=""', 'r:link="rId1"')),
                tree(sound("Recording")),
            ],
            slide_rels=[
                external.format("rId1", IMAGE_TYPE, "file:///D:/photos/harbour.png"),
                external.format("rId2", AUDIO_TYPE, "../../sounds/intro%20theme.mp3"),
            ],
        )
        # A link naming the file reaches nothing here, so it is not the file.
        context = self.question_file("harbour.png", b"harbour")
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=1))
        self.assertFalse(self.check(doc, "ppt_slide_uses_image", context, slide=1, source_file="harbour.png"))
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", None, slide=2))
        self.assertFalse(
            self.check(doc, "ppt_slide_uses_audio", self.question_file("intro theme.mp3", b"tune"), slide=2, source_file="intro theme.mp3")
        )
        # A relative link starts from the document's folder, and the file it reaches is compared by its bytes.
        folder = self.root / "deck"
        (folder / "sounds").mkdir(parents=True)
        (folder / "photos").mkdir()
        (folder / "photos" / "harbour.png").write_bytes(b"harbour")
        (folder / "sounds" / "intro theme.mp3").write_bytes(b"another tune")
        relative = self.presentation(
            [
                tree(picture("Picture 3", embed="").replace('r:embed=""', 'r:link="rId1"')),
                tree(sound("Recording")),
            ],
            slide_rels=[
                external.format("rId1", IMAGE_TYPE, "photos/harbour.png"),
                external.format("rId2", AUDIO_TYPE, "sounds/intro%20theme.mp3"),
            ],
        )
        shipped = self.question_file("harbour.png", b"harbour")
        shipped.result_path = folder / "deck.pptx"
        self.assertTrue(self.check(relative, "ppt_slide_uses_image", shipped, slide=1, source_file="harbour.png"))
        sound_context = self.question_file("intro theme.mp3", b"tune")
        sound_context.result_path = folder / "deck.pptx"
        self.assertFalse(self.check(relative, "ppt_slide_uses_audio", sound_context, slide=2, source_file="intro theme.mp3"))
        (folder / "sounds" / "intro theme.mp3").write_bytes(b"tune")
        self.assertTrue(self.check(relative, "ppt_slide_uses_audio", sound_context, slide=2, source_file="intro theme.mp3"))

    def test_a_media_link_has_to_reach_a_sound_or_a_movie(self) -> None:
        png = b"\x89PNG\r\n\x1a\n" + b"\x00\x00\x00\rIHDR" + (40).to_bytes(4, "big") + (20).to_bytes(4, "big")
        declared = (
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="mp3" ContentType="audio/mpeg"/>'
        )

        def deck(link: str, *, content_types: str = declared, media: dict[str, bytes] | None = None) -> OpenXmlPackage:
            return self.presentation(
                [tree(sound("clip")), tree(movie("clip"))],
                slide_rels=[link, link],
                media=media if media is not None else {"image1.png": png, "media1.mp3": b"tune"},
                content_types=content_types,
            )

        # A picture whose sound link names its own image plays nothing.
        poster = deck(relationship("rId2", IMAGE_TYPE, "../media/image1.png"))
        self.assertFalse(self.check(poster, "ppt_slide_uses_audio", None, slide=1))
        self.assertFalse(self.check(poster, "ppt_slide_uses_video", None, slide=2))
        # A media relationship type does not make an image a sound, nor does the audio type
        # LibreOffice gives the image such a link names when it saves it.
        self.assertFalse(self.check(deck(relationship("rId2", AUDIO_TYPE, "../media/image1.png")), "ppt_slide_uses_audio", None, slide=1))
        relabelled = deck(
            relationship("rId2", AUDIO_TYPE, "../media/media1.png"),
            content_types=declared + '<Override PartName="/ppt/media/media1.png" ContentType="audio/unknown"/>',
            media={"media1.png": png},
        )
        self.assertFalse(self.check(relabelled, "ppt_slide_uses_audio", None, slide=1))
        # An external link plays a file only through a media relationship.
        external = '<Relationship Id="rId2" Type="{0}" Target="file:///D:/clip.png" TargetMode="External"/>'
        self.assertFalse(self.check(deck(external.format(IMAGE_TYPE)), "ppt_slide_uses_audio", None, slide=1))
        self.assertTrue(self.check(deck(external.format(AUDIO_TYPE)), "ppt_slide_uses_audio", None, slide=1))
        # The part the package declares as audio is a sound, whichever relationship names it
        # and whichever element links it: a movie object playing it plays a sound.
        genuine = deck(relationship("rId2", AUDIO_TYPE, "../media/media1.mp3"))
        self.assertTrue(self.check(genuine, "ppt_slide_uses_audio", None, slide=1))
        self.assertTrue(self.check(genuine, "ppt_slide_uses_audio", None, slide=2))
        self.assertFalse(self.check(genuine, "ppt_slide_uses_video", None, slide=2))
        undeclared = deck(relationship("rId2", AUDIO_TYPE, "../media/media1.mp3"), content_types="")
        self.assertTrue(self.check(undeclared, "ppt_slide_uses_audio", None, slide=1))
        self.assertFalse(
            self.check(deck(relationship("rId2", IMAGE_TYPE, "../media/media1.mp3"), content_types=""), "ppt_slide_uses_audio", None, slide=1)
        )

    def test_a_grouped_sound_is_the_slides(self) -> None:
        grouped = f"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>{sound('clip')}</p:grpSp>"
        doc = self.presentation(
            [tree(grouped)], slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp3")],
            media={"media1.mp3": b"tune"},
        )
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", None, slide=1))

    def test_a_sound_is_recognised_by_its_bytes_not_by_the_name_it_records(self) -> None:
        def audio(target: str) -> str:
            return relationship("rId2", AUDIO_TYPE, f"../media/{target}")

        doc = self.presentation(
            [
                tree(sound("Audio 1")),
                tree(sound("chant", descr="chant.mp3")),
                tree(picture("x")),
            ],
            slide_rels=[audio("tune.mp3"), audio("other.mp3"), audio("tune.mp3")],
            media={"tune.mp3": b"tune", "other.mp3": b"another tune"},
        )
        seed = self.presentation(
            [tree(sound("arctic_brand_opening")), tree(sound("", descr="chant.mp3"))],
            slide_rels=[audio("tune.mp3"), audio("tune.mp3")],
            media={"tune.mp3": b"tune"},
        )
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", None, slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", None, slide=3))
        # The seed labels the sound by its name or its alternative text; the submission's
        # labels do not decide.
        for name in ("arctic_brand_opening.mp3", "chant.mp3"):
            with self.subTest(name=name):
                self.assertTrue(self.check(doc, "ppt_slide_uses_audio", SeedContext(seed), slide=1, source_file=name))
                self.assertFalse(self.check(doc, "ppt_slide_uses_audio", SeedContext(seed), slide=2, source_file=name))
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", None, slide=2, source_file="chant.mp3"))
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", SeedContext(seed), slide=1, source_file="other.mp3"))
        context = self.question_file("named.mp3", b"tune")
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", context, slide=1, source_file="named.mp3"))
        other = self.question_file("chant.mp3", b"another tune")
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", other, slide=1, source_file="chant.mp3"))

    def test_the_start_is_read_per_slide(self) -> None:
        doc = self.timed(
            tree(sound("clip")) + self.timing(self.media_node()),
            tree(sound("clip")) + self.timing(self.media_node(delay="0", repeat="indefinite", hidden="0")),
            tree(sound("clip")),
        )
        self.assertTrue(self.check(doc, "ppt_slide_audio_start", slide=1, start="on_click"))
        self.assertFalse(self.check(doc, "ppt_slide_audio_start", slide=1, start="automatic"))
        self.assertTrue(self.check(doc, "ppt_slide_audio_start", slide=2, start="automatic"))
        self.assertFalse(self.check(doc, "ppt_slide_audio_start", slide=3, start="automatic"))
        self.assertTrue(self.check(doc, "ppt_slide_audio_start", slide=3, start="on_click"))


class AnimationTests(MediaAnimationCase):
    def animation(
        self,
        shape_id: str = "10",
        *,
        node: str = 'presetID="10" presetClass="entr" presetSubtype="8" nodeType="withEffect"',
        delay: str = "500",
        duration: str = "1000",
        effect: str = 'transition="in" filter="fade"',
        attribute: str = "",
    ) -> str:
        names = f"<p:attrNameLst><p:attrName>{attribute}</p:attrName></p:attrNameLst>" if attribute else ""
        return (
            f"<p:par><p:cTn {node}>"
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
            f"<p:childTnLst><p:animEffect {effect}><p:cBhvr>"
            f'<p:cTn dur="{duration}"/>'
            f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>{names}'
            "</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>"
        )

    def deck(self, body: str, timing: str) -> OpenXmlPackage:
        return self.presentation([tree(body) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"])

    def test_the_shape_handles_pick_out_one_animated_shape(self) -> None:
        body = shape("重试连接", name="Freeform 15", identifier="10") + shape("其他", name="Other", identifier="11")
        doc = self.deck(body, self.animation("10"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="重试连接"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="其他"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name="Freeform 15"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_kind="shape"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_kind="picture"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1))

    def test_a_placeholder_is_named_by_its_kind_not_by_labels_of_its_own(self) -> None:
        # LibreOffice renames every placeholder "PlaceHolder N" and drops its alternative text when it
        # saves, so a placeholder answers only to the name PowerPoint gives its kind, on either file.
        def title(name: str, descr: str) -> str:
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="10" name="{name}" descr="{descr}"/><p:cNvSpPr/>'
                '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>'
                "<p:txBody><a:bodyPr/><a:p><a:r><a:t>季度回顾</a:t></a:r></a:p></p:txBody></p:sp>"
            )

        caption = shape("说明", name="Logo caption", identifier="11").replace(
            'name="Logo caption"', 'name="Logo caption" descr="Brand line"'
        )
        timing = self.animation("10") + self.animation("11")
        for label, placeholder in (
            ("as python-pptx writes it", title("Big Heading", "Headline")),
            ("as LibreOffice saves it", title("PlaceHolder 1", "")),
        ):
            with self.subTest(label):
                doc = self.deck(placeholder + caption, timing)
                self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name="Title 1"))
                for own in ("Big Heading", "Headline", "PlaceHolder 1"):
                    self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name=own))
                # An object filling no placeholder keeps its name and alternative text through the save.
                for own in ("Logo caption", "Brand line"):
                    self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name=own))

    def test_preset_start_effect_duration_and_delay_are_read_where_each_lives(self) -> None:
        doc = self.deck(shape("重试连接"), self.animation("10"))
        self.assertTrue(
            self.check(doc, "ppt_shape_animation_start", slide=1, shape_text="重试连接", start="with_previous")
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_start", slide=1, shape_text="重试连接", start="on_click")
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_animation_effect", slide=1, shape_text="重试连接", filter="fade", direction="in")
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_effect", slide=1, shape_text="重试连接", filter="wipe(down)")
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_animation_duration", slide=1, shape_text="重试连接", expected_milliseconds=1000)
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_duration", slide=1, shape_text="重试连接", expected_milliseconds=500)
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_animation_delay", slide=1, shape_text="重试连接", expected_milliseconds=500)
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_delay", slide=1, shape_text="重试连接", expected_milliseconds=1000)
        )

    def test_the_start_is_where_the_timing_places_the_effect(self) -> None:
        body = "".join(shape(text, identifier=identifier) for text, identifier in (("甲", "10"), ("乙", "11"), ("丙", "12"), ("丁", "13")))

        def effect(shape_id: str, node_type: str, delay: str = "0") -> str:
            return effect_node(
                visibility(shape_id) + fade(shape_id),
                attributes=f'presetID="10" presetClass="entr" nodeType="{node_type}"',
                conditions=f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>',
            )

        def group(effects: str, delay: str = "0") -> str:
            return f'<p:par><p:cTn><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>'

        def starts(timing: str) -> dict[str, set[str]]:
            doc = self.deck(body, timing)
            return {
                text: {
                    start for start in ("on_click", "with_previous", "after_previous")
                    if self.check(doc, "ppt_shape_animation_start", slide=1, shape_text=text, start=start)
                }
                for text in ("甲", "乙", "丙", "丁")
            }

        # The labels agree with where the timing places each effect.
        genuine = main_sequence(
            click_group(group(effect("10", "clickEffect") + effect("11", "withEffect")) + group(effect("12", "afterEffect"), "500")),
            click_group(group(effect("13", "clickEffect"))),
        )
        self.assertEqual(
            starts(genuine),
            {"甲": {"on_click"}, "乙": {"with_previous"}, "丙": {"after_previous"}, "丁": {"on_click"}},
        )
        # Relabelled effects still play where they sit: in a click group of their own they wait
        # for its click, beside the first effect they play with it, and after it once it has ended.
        relabelled = main_sequence(
            click_group(group(effect("10", "clickEffect") + effect("11", "afterEffect")) + group(effect("12", "withEffect"), "500")),
            click_group(group(effect("13", "withEffect"))),
        )
        self.assertEqual(
            starts(relabelled),
            {"甲": {"on_click"}, "乙": {"with_previous"}, "丙": {"after_previous"}, "丁": {"on_click"}},
        )
        # A later group that begins while the one before it runs plays with it.
        overlapping = main_sequence(click_group(group(effect("10", "clickEffect")) + group(effect("11", "afterEffect"), "200")))
        self.assertEqual(starts(overlapping)["乙"], {"with_previous"})
        # A follower effect of a later group plays with that group's first effect, not after the
        # group before: it is "with previous" however its group as a whole begins.
        later_follower = main_sequence(click_group(
            group(effect("10", "clickEffect"))
            + group(effect("11", "afterEffect") + effect("12", "withEffect"), "500")
        ))
        self.assertEqual(
            starts(later_follower),
            {"甲": {"on_click"}, "乙": {"after_previous"}, "丙": {"with_previous"}, "丁": set()},
        )
        # The first effect of a slide that begins with it plays alike with or after the previous
        # one, so the recorded choice names it; a click label there is no click.
        with_slide = '<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
        for node_type, expected in (
            ("afterEffect", {"after_previous"}),
            ("withEffect", {"with_previous"}),
            ("clickEffect", {"with_previous", "after_previous"}),
        ):
            with self.subTest(node_type=node_type):
                automatic = main_sequence(click_group(group(effect("10", node_type)), conditions=with_slide))
                self.assertEqual(starts(automatic)["甲"], expected)

    def test_a_click_delay_is_a_trigger_rather_than_a_number(self) -> None:
        doc = self.deck(shape("卡片"), self.animation("10", delay="indefinite"))
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_delay", slide=1, shape_text="卡片", expected_milliseconds=0)
        )
        self.assertFalse(self.check(doc, "ppt_slide_animation_delay", slide=1, expected_milliseconds=0))

    def test_slide_wide_delay_duration_and_timing(self) -> None:
        doc = self.deck(shape("卡片"), self.animation("10", attribute="style.color"))
        self.assertTrue(self.check(doc, "ppt_slide_animation_delay", slide=1, expected_milliseconds=500))
        self.assertTrue(self.check(doc, "ppt_slide_animation_duration", slide=1, expected_milliseconds=1000))
        self.assertTrue(self.check(doc, "ppt_slide_timing_present", slide=1))

    def test_counts_of_animated_shapes_and_of_effects(self) -> None:
        body = shape("一", identifier="10") + shape("二", identifier="11") + picture("图", body="")
        timing = self.animation("10") + self.animation("10") + self.animation("11")
        doc = self.deck(body, timing)
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, expected_count=2))
        self.assertTrue(
            self.check(doc, "ppt_slide_animated_shape_count", slide=1, shape_kind="shape", expected_count=2)
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_animated_shape_count", slide=1, shape_text="一", expected_count=1)
        )
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=3))
        self.assertTrue(
            self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1, count_comparison="greater_or_equal")
        )
        self.assertTrue(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=1))
        self.assertFalse(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=2))

    def test_a_slide_past_the_end_of_the_deck_counts_no_animations(self) -> None:
        body = shape("一", identifier="10") + shape("二", identifier="11")
        doc = self.deck(body, self.animation("10") + self.animation("11"))
        # The one slide answers its real counts.
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, expected_count=2))
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=2))
        # Slide 9 is not in a one-slide deck, so it cannot be read as animating zero
        # shapes or playing zero effects: it fails rather than passing "count is 0".
        self.assertFalse(self.check(doc, "ppt_slide_animated_shape_count", slide=9, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_slide_animation_count", slide=9, expected_count=0))

    def test_entrance_and_exit_of_one_preset_are_two_effects(self) -> None:
        fade_out = fade("11").replace('transition="in"', 'transition="out"')
        timing = (
            effect_node(visibility("10") + fade("10"))
            + effect_node(fade_out + visibility("11", "hidden"), attributes='presetID="10" presetClass="exit"')
            + effect_node(visibility("10"), attributes='presetID="1" presetClass="entr"')
            + effect_node(
                '<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn dur="1"/>'
                '<p:tgtEl><p:spTgt spid="12"/></p:tgtEl></p:cBhvr></p:cmd>',
                attributes='presetID="1" presetClass="mediacall"',
            )
        )
        doc = self.deck(shape("一", identifier="10") + shape("二", identifier="11"), timing)
        self.assertTrue(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=3))

    def test_an_effect_is_the_preset_its_behaviours_play(self) -> None:
        body = shape("一", identifier="10") + shape("二", identifier="11")

        def distinct(*effects: str) -> int:
            doc = self.deck(body, "".join(effects))
            return next(
                count for count in range(len(effects) + 1)
                if self.check(doc, "ppt_distinct_animation_preset_count", expected_count=count)
            )

        appear = effect_node(visibility("10"), attributes='presetID="1" presetClass="entr"')
        fade_in = effect_node(visibility("11") + fade("11"))
        # A Fly In label on an effect that only sets its shape visible plays Appear.
        labelled_fly = effect_node(visibility("11"), attributes='presetID="2" presetClass="entr" presetSubtype="4"')
        self.assertEqual(distinct(appear, labelled_fly), 1)
        self.assertEqual(distinct(fade_in, labelled_fly), 2)
        # An entrance label on an effect that hides its shape is an exit.
        self.assertEqual(distinct(appear, effect_node(visibility("11", "hidden"), attributes='presetID="1" presetClass="entr"')), 2)
        # An effect written without preset attributes is still the effect it plays, and counted.
        unlabelled = effect_node(visibility("10") + fade("10"), attributes='nodeType="clickEffect"')
        self.assertEqual(distinct(fade_in, unlabelled), 1)
        self.assertEqual(distinct(labelled_fly, unlabelled), 2)
        doc = self.deck(body, labelled_fly + unlabelled)
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=2))
        # Presets that look alike stay apart by labels the behaviours agree with.
        fly_in = effect_node(visibility("10") + fly("10"), attributes='presetID="2" presetClass="entr"')
        crawl_in = effect_node(visibility("11") + fly("11"), attributes='presetID="7" presetClass="entr"')
        self.assertEqual(distinct(fly_in, crawl_in), 2)
        self.assertEqual(distinct(fly_in, effect_node(visibility("11") + fly("11"), attributes='presetID="0" presetClass="entr"')), 1)

    def distinct_effects(self, *effects: str) -> int:
        """How many distinct effects a slide of three shapes playing ``effects`` uses."""
        body = shape("一", identifier="10") + shape("二", identifier="11") + shape("三", identifier="12")
        doc = self.deck(body, "".join(effects))
        return next(
            count for count in range(len(effects) + 1)
            if self.check(doc, "ppt_distinct_animation_preset_count", expected_count=count)
        )

    def test_presets_powerpoint_writes_otherwise_than_libreoffice(self) -> None:
        def rotate(shape_id: str, by: str) -> str:
            return (
                f'<p:animRot by="{by}"><p:cBhvr><p:cTn dur="200" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>'
                "<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"
            )

        def grow(shape_id: str, *names: str) -> str:
            return "".join(
                f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="500" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl><p:attrNameLst><p:attrName>{name}</p:attrName>'
                f'</p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="#{name}"/></p:val></p:tav></p:tavLst></p:anim>'
                for name in names
            )

        # PowerPoint's Teeter only rocks the shape, which LibreOffice's also recolours: it is not Spin.
        spin = effect_node(rotate("10", "21600000"), attributes='presetID="8" presetClass="emph"')
        teeter = effect_node(
            "".join(rotate("11", by) for by in ("120000", "-240000", "240000", "-240000", "120000")),
            attributes='presetID="32" presetClass="emph"',
        )
        self.assertEqual(self.distinct_effects(spin, teeter), 2)
        # PowerPoint's Zoom from the slide centre also moves the shape: it is still Zoom.
        zoom = effect_node(
            visibility("10") + grow("10", "ppt_w", "ppt_h", "ppt_x", "ppt_y") + fade("10"),
            attributes='presetID="53" presetClass="entr" presetSubtype="528"',
        )
        alike = effect_node(
            visibility("11") + grow("11", "ppt_w", "ppt_h", "ppt_x", "ppt_y") + fade("11"),
            attributes='presetID="41" presetClass="entr"',
        )
        self.assertEqual(self.distinct_effects(zoom, alike), 2)

    def test_a_label_outside_the_library_does_not_rename_a_library_look(self) -> None:
        def fade_in(shape_id: str, preset: str) -> str:
            return effect_node(
                visibility(shape_id) + fade(shape_id), attributes=f'presetID="{preset}" presetClass="entr"'
            )

        # Three Fade entrances are one effect under whatever numbers outside the library.
        self.assertEqual(self.distinct_effects(fade_in("10", "10"), fade_in("11", "24"), fade_in("12", "57")), 1)
        self.assertEqual(self.distinct_effects(fade_in("10", "24"), fade_in("11", "57")), 1)
        # A look no preset of the library plays is taken at the label.
        turn = (
            '<p:animRot by="5400000"><p:cBhvr><p:cTn dur="500" fill="hold"/>'
            '<p:tgtEl><p:spTgt spid="{0}"/></p:tgtEl></p:cBhvr></p:animRot>'
        )

        def fade_turn(shape_id: str, preset: str) -> str:
            return effect_node(
                visibility(shape_id) + fade(shape_id) + turn.format(shape_id),
                attributes=f'presetID="{preset}" presetClass="entr"',
            )

        self.assertEqual(self.distinct_effects(fade_turn("10", "24"), fade_turn("11", "57")), 2)
        self.assertEqual(self.distinct_effects(fade_turn("10", "24"), fade_turn("11", "24")), 1)

    def test_labelled_motion_paths_drawing_one_path_are_one_effect(self) -> None:
        def path(shape_id: str, preset: str, drawn: str) -> str:
            return effect_node(motion(shape_id, drawn), attributes=f'presetID="{preset}" presetClass="path"')

        down = "M 0 0 L 0 0.25 E"
        circle = (
            "M 0 0 C 0.069 0 0.125 0.07461 0.125 0.16655 C 0.125 0.25849 0.069 0.3331 0 0.3331 "
            "C -0.069 0.3331 -0.125 0.25849 -0.125 0.16655 C -0.125 0.07461 -0.069 0 0 0 Z"
        )
        # One path under three numbers is one effect, drawn larger, in pieces or in relative steps alike.
        self.assertEqual(
            self.distinct_effects(path("10", "42", down), path("11", "63", down), path("12", "1", down)), 1
        )
        self.assertEqual(self.distinct_effects(path("10", "42", down), path("11", "63", "m 0 0 l 0 0.2 l 0 0.3")), 1)
        # Paths that run apart are distinct effects, and a preset dragged another way keeps its label.
        self.assertEqual(self.distinct_effects(path("10", "42", down), path("11", "1", circle)), 2)
        self.assertEqual(self.distinct_effects(path("10", "42", down), path("11", "64", "M 0 0 L 0.25 0 E")), 2)
        self.assertEqual(self.distinct_effects(path("10", "42", down), path("11", "42", "M 0 0 L 0.25 0 E")), 1)
        # A path that cannot be read stands by its label alone.
        self.assertEqual(self.distinct_effects(path("10", "42", down), path("11", "63", "M 0 0 Q 0 0.25")), 2)

    def test_custom_motion_paths_are_the_paths_they_draw(self) -> None:
        def path(shape_id: str, attributes: str, drawn: str) -> str:
            return effect_node(motion(shape_id, drawn), attributes=attributes)

        down, right = "M 0 0 L 0 0.25 E", "M 0 0 L 0.25 0 E"
        custom = 'presetID="0" presetClass="path"'
        # A Custom path down and the Down preset draw one path; two custom paths running apart are two.
        self.assertEqual(
            self.distinct_effects(path("10", 'presetID="42" presetClass="path"', down), path("11", custom, down)), 1
        )
        self.assertEqual(self.distinct_effects(path("10", custom, down), path("11", custom, right)), 2)
        self.assertEqual(self.distinct_effects(path("10", custom, down), path("11", "", right)), 2)
        self.assertEqual(self.distinct_effects(path("10", custom, down), path("11", "", "m 0 0 l 0 0.1 l 0 0.2")), 1)

    def test_a_filter_no_application_knows_plays_as_a_dissolve(self) -> None:
        def entrance(shape_id: str, spelled: str, preset: str = "10") -> str:
            behaviours = visibility(shape_id) + fade(shape_id).replace('filter="fade"', f'filter="{spelled}"')
            return effect_node(behaviours, attributes=f'presetID="{preset}" presetClass="entr"')

        unknown = (entrance("10", "fly(fromRight)"), entrance("11", "zoom(in)"), entrance("12", "spin"))
        self.assertEqual(self.distinct_effects(*unknown), 1)
        # They are the Dissolve LibreOffice saves them as, and no Fade.
        self.assertEqual(self.distinct_effects(unknown[0], entrance("11", "dissolve", "9")), 1)
        self.assertEqual(self.distinct_effects(unknown[0], entrance("11", "fade")), 2)
        # A filter is known only by its exact spelling: a family without its direction, a direction
        # it does not have, or another letter case plays as a dissolve too, whatever preset it is
        # labelled with.
        for misspelled in (
            (entrance("10", "wipe", "22"), entrance("11", "circle", "6"), entrance("12", "box", "4")),
            (entrance("10", "Wipe(Down)", "22"), entrance("11", "wheel(5)", "21"), entrance("12", "fade(in)")),
        ):
            with self.subTest(misspelled=True):
                self.assertEqual(self.distinct_effects(*misspelled), 1)
                self.assertEqual(self.distinct_effects(misspelled[0], entrance("11", "dissolve", "9")), 1)
        for spelled in (
            (entrance("10", "wipe(down)", "22"), entrance("11", "circle(in)", "6"), entrance("12", "box(out)", "4")),
            (entrance("10", "wheel(8)", "21"), entrance("11", "randombar(vertical)", "14"), entrance("12", "fade")),
        ):
            with self.subTest(misspelled=False):
                self.assertEqual(self.distinct_effects(*spelled), 3)

    def test_the_filter_asked_for_is_the_one_the_effect_plays(self) -> None:
        def filtered(spelled: str) -> OpenXmlPackage:
            return self.deck(shape("目标"), self.animation("10", effect=f'transition="in" filter="{spelled}"'))

        def plays(doc: OpenXmlPackage, asked: str) -> bool:
            return self.check(doc, "ppt_shape_animation_effect", slide=1, shape_text="目标", filter=asked)

        # Another letter case in the file is not the wipe it names; it plays as a dissolve.
        self.assertFalse(plays(filtered("Wipe(Down)"), "wipe(down)"))
        self.assertTrue(plays(filtered("Wipe(Down)"), "dissolve"))
        self.assertTrue(plays(filtered("wipe"), "dissolve"))
        # A task may spell the filter it asks for in another case or spacing.
        self.assertTrue(plays(filtered("wipe(down)"), "Wipe(Down)"))
        self.assertTrue(plays(filtered("randombar(horizontal)"), "randomBar(horizontal)"))
        # A filter neither application plays is asked of no slide, even one that spells it.
        self.assertFalse(plays(filtered("zoom(in)"), "zoom(in)"))
        self.assertFalse(plays(filtered("wipe"), "wipe"))

    def test_a_play_command_without_a_label_animates_nothing(self) -> None:
        def play(attributes: str) -> str:
            command = (
                '<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn dur="500" fill="hold"/>'
                '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:cmd>'
            )
            return effect_node(command, attributes=attributes)

        entrance = effect_node(visibility("10") + fade("10"))
        for attributes in ('presetID="1" presetClass="mediacall" nodeType="withEffect"', 'nodeType="withEffect"'):
            with self.subTest(attributes=attributes):
                doc = self.deck(shape("一", identifier="10") + sound("clip"), entrance + play(attributes))
                self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1))
                self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, expected_count=1))
                self.assertTrue(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=1))

    def test_an_object_a_motion_path_brings_onto_the_slide_is_animated(self) -> None:
        def parked(shape_id: str, text: str) -> str:
            return shape(text, identifier=shape_id).replace(
                "<p:spPr/>", f'<p:spPr><a:xfrm><a:off x="{-6 * CM}" y="{CM}"/><a:ext cx="{3 * CM}" cy="{CM}"/></a:xfrm></p:spPr>'
            )

        body = parked("10", "Car") + parked("11", "Decoy")
        driven = effect_node(motion("10", "M 0 0 L 0.5 0 E"), attributes='presetID="0" presetClass="path"')
        idle = effect_node(motion("11", "M 0 0 L -0.1 0 E"), attributes='presetID="0" presetClass="path"')
        doc = self.deck(body, driven + idle)
        # Driven in from beyond the left edge, the car is on the slide; the box that stays beyond it is not.
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Car"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Decoy"))
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1))
        # Driven from beyond one edge to beyond the other, along a line or a curve, it crosses the
        # slide though neither end of its path is on it; jumping across it by a move does not.
        for path, crosses in (
            ("M 0 0 L 1.5 0 E", True),
            ("M 0 0 C 0.5 0.3 1 0.3 1.5 0 E", True),
            ("M 0 0 L 0 -0.5 L 1.5 -0.5 E", False),
            ("M 0 0 M 1.5 0 E", False),
        ):
            with self.subTest(path=path):
                across = effect_node(motion("10", path), attributes='presetID="0" presetClass="path"')
                doc = self.deck(parked("10", "Car"), across)
                self.assertIs(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Car"), crosses)
                self.assertIs(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=1), crosses)

    def test_a_deck_without_slides_answers_no_count(self) -> None:
        # Deleting every slide is not leaving the deck without animations or pictures.
        empty = self.presentation([])
        for count in (0, 1):
            with self.subTest(count=count):
                self.assertFalse(self.check(empty, "ppt_distinct_animation_preset_count", expected_count=count))
                self.assertFalse(self.check(empty, "ppt_slide_picture_count", expected_count=count))
        unanimated = self.presentation([tree(shape("一"))])
        for name in ("ppt_distinct_animation_preset_count", "ppt_slide_picture_count"):
            with self.subTest(name=name):
                self.assertTrue(self.check(unanimated, name, self.unchanged(unanimated), expected_count=0))
                self.assertFalse(self.check(unanimated, name, expected_count=0))

    def test_deleting_a_slide_is_taking_away_only_what_it_showed(self) -> None:
        # "Delete the appendix slide and take every animation and picture off the deck": the
        # appendix showed neither, so deleting it takes nothing away; deleting the slide that
        # showed them is not taking them off.
        animated = tree(shape("一", identifier="10") + drawn_picture("Photo", "photo"))
        entrance = main_sequence(click_group(effect_node(visibility("10") + fade("10"))))
        seed = self.presentation(
            [animated + f"<p:timing><p:tnLst>{entrance}</p:tnLst></p:timing>", tree(shape("Appendix"))],
            slide_rels=[image_relationships("photo")],
            media={"photo.png": b"photo"},
        )
        cleared = self.presentation([tree(shape("一", identifier="10"))])
        emptied = self.presentation([tree(shape("Appendix"))])
        for name in ("ppt_distinct_animation_preset_count", "ppt_slide_picture_count"):
            with self.subTest(name=name):
                self.assertFalse(self.check(seed, name, SeedContext(seed), expected_count=0))
                self.assertTrue(self.check(cleared, name, SeedContext(seed), expected_count=0))
                self.assertFalse(self.check(emptied, name, SeedContext(seed), expected_count=0))

    def test_an_effect_runs_as_long_as_its_behaviours(self) -> None:
        container = self.deck(
            shape("卡片"),
            self.animation(
                "10", node='presetID="10" presetClass="entr" nodeType="clickEffect" dur="1200"', duration="500"
            ),
        )
        for rule in ("ppt_slide_animation_duration", "ppt_shape_animation_duration"):
            with self.subTest(rule=rule):
                self.assertFalse(self.check(container, rule, slide=1, shape_text="卡片", expected_milliseconds=1200))
                self.assertTrue(self.check(container, rule, slide=1, shape_text="卡片", expected_milliseconds=500))
        fly_in = (
            '<p:par><p:cTn presetID="2" presetClass="entr" nodeType="clickEffect"><p:childTnLst>'
            '<p:set><p:cBhvr><p:cTn dur="1"/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cBhvr></p:set>'
            '<p:anim><p:cBhvr><p:cTn dur="300"/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl>'
            "<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr></p:anim>"
            '<p:anim><p:cBhvr><p:cTn dur="500"/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl>'
            "<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:anim>"
            "</p:childTnLst></p:cTn></p:par>"
        )
        partial = self.deck(shape("卡片"), fly_in)
        for rule in ("ppt_slide_animation_duration", "ppt_shape_animation_duration"):
            with self.subTest(rule=rule, edit="one behaviour shortened"):
                self.assertFalse(self.check(partial, rule, slide=1, shape_text="卡片", expected_milliseconds=300))
                self.assertTrue(self.check(partial, rule, slide=1, shape_text="卡片", expected_milliseconds=500))

    def test_a_slide_effect_is_found_from_what_it_animates(self) -> None:
        without_preset = (
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="4" dur="1200" fill="hold"/>'
            '<p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cBhvr></p:animEffect>'
            "</p:childTnLst></p:cTn></p:par>"
        )
        doc = self.deck(shape("卡片"), without_preset)
        self.assertTrue(self.check(doc, "ppt_slide_animation_duration", slide=1, expected_milliseconds=1200))
        self.assertFalse(self.check(doc, "ppt_slide_animation_duration", slide=1, expected_milliseconds=500))
        empty_nodes = {
            "an empty root": '<p:par><p:cTn id="1" dur="1200" restart="never" nodeType="tmRoot"><p:childTnLst/></p:cTn></p:par>',
            "an empty preset": (
                '<p:par><p:cTn id="2" presetID="10" presetClass="entr" dur="1200" fill="hold">'
                '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst/></p:cTn></p:par>'
            ),
            "a bare target": (
                '<p:par><p:cTn id="2" presetID="10" presetClass="entr" dur="1200"><p:childTnLst>'
                '<p:spTgt spid="10"/></p:childTnLst></p:cTn></p:par>'
            ),
            "a behaviour without a target": (
                '<p:par><p:cTn id="2" presetID="10" presetClass="entr"><p:childTnLst>'
                '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1200"/></p:cBhvr></p:animEffect>'
                "</p:childTnLst></p:cTn></p:par>"
            ),
        }
        for label, timing in empty_nodes.items():
            with self.subTest(timing=label):
                empty = self.deck(shape("卡片"), timing)
                self.assertFalse(self.check(empty, "ppt_slide_animation_duration", slide=1, expected_milliseconds=1200))

    def test_a_trigger_shape_is_not_an_animated_shape(self) -> None:
        timing = (
            '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect">'
            '<p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="11"/></p:tgtEl></p:cond>'
            '</p:stCondLst><p:childTnLst><p:animEffect transition="in" filter="fade"><p:cBhvr>'
            '<p:cTn dur="500"/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cBhvr></p:animEffect>'
            "</p:childTnLst></p:cTn></p:par>"
        )
        doc = self.deck(shape("正文", identifier="10") + shape("按钮", identifier="11"), timing)
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="正文"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="按钮"))
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, expected_count=1))

    def test_animation_order_is_a_subsequence_of_the_target_order(self) -> None:
        body = (
            shape("标题内容", name="Title 1", identifier="10")
            + shape("正文", name="Content Placeholder 2", identifier="11")
            + picture("图片占位符", body="")
        )
        timing = self.animation("10") + self.animation("2") + self.animation("11")
        doc = self.deck(body, timing)
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Title 1", "正文"]))
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["标题内容", "图片占位符|正文"]))
        self.assertFalse(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["正文", "Title 1"]))
        self.assertFalse(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["缺席"]))

    def test_a_name_means_the_shape_it_names_exactly(self) -> None:
        body = (
            shape("议程", name="Title 1", identifier="10")
            + shape("附录", name="Title 10", identifier="11")
            + shape("箭头", name="Arrow", identifier="12")
            + shape("另一个箭头", name="Arrow 2", identifier="13")
            + shape("正文", identifier="14")
        )
        doc = self.deck(body, self.animation("11") + self.animation("13") + self.animation("14"))
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Title 10", "正文"]))
        # "Title 1" is not said by "Title 10", and "Arrow" means the shape named so, not "Arrow 2".
        self.assertFalse(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Title 1", "正文"]))
        self.assertFalse(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Arrow", "正文"]))
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Arrow 2", "正文"]))

    def test_an_animation_rule_addresses_the_shape_it_names_exactly(self) -> None:
        body = (
            shape("附录", name="Title 10", identifier="10")
            + shape("议程", name="Title 1", identifier="11")
            + shape("第一步骤", identifier="12")
            + shape("第一步", identifier="13")
        )
        doc = self.deck(body, self.animation("10") + self.animation("12"))
        # "Title 1" is the second shape, which nothing animates, not the "Title 10" before it.
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name="Title 1"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_name="Title 10"))
        # The shape saying exactly "第一步" wins over the earlier one saying it as part of more.
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="第一步"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="步骤"))

    MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

    def test_a_timing_in_the_branch_powerpoint_takes_is_read(self) -> None:
        def timing(shape_id: str) -> str:
            return f"<p:timing><p:tnLst>{self.animation(shape_id)}</p:tnLst></p:timing>"

        alternate = (
            f'<mc:AlternateContent xmlns:mc="{self.MC}" xmlns:p14="{self.P14}"><mc:Choice Requires="p14">'
            f"{timing('10')}</mc:Choice><mc:Fallback>{timing('11')}</mc:Fallback></mc:AlternateContent>"
        )
        body = shape("重试连接", identifier="10") + shape("其他", identifier="11")
        doc = self.presentation([tree(body) + alternate])
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="重试连接"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="其他"))
        self.assertTrue(self.check(doc, "ppt_slide_timing_present", slide=1))

    def test_an_effect_stating_no_transition_brings_the_shape_in(self) -> None:
        doc = self.deck(shape("重试连接"), self.animation("10", effect='filter="fade"'))
        self.assertTrue(
            self.check(doc, "ppt_shape_animation_effect", slide=1, shape_text="重试连接", filter="fade", direction="in")
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_animation_effect", slide=1, shape_text="重试连接", direction="out")
        )

    def test_an_effect_on_a_shape_the_slide_does_not_hold_plays_nothing(self) -> None:
        doc = self.deck(shape("重试连接", identifier="10"), self.animation("99", duration="2500"))
        self.assertFalse(self.check(doc, "ppt_slide_animation_duration", slide=1, expected_milliseconds=2500))
        held = self.deck(shape("重试连接", identifier="10"), self.animation("10", duration="2500"))
        self.assertTrue(self.check(held, "ppt_slide_animation_duration", slide=1, expected_milliseconds=2500))


class BuildAndShowTests(MediaAnimationCase):
    def behaviour(self, target: str) -> str:
        """One fade behaviour on a target, as the effects of a build play it."""
        return (
            '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect"><p:childTnLst>'
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="500"/>'
            f"<p:tgtEl>{target}</p:tgtEl></p:cBhvr></p:animEffect>"
            "</p:childTnLst></p:cTn></p:par>"
        )

    def paragraph(self, shape_id: str, index: int) -> str:
        return self.behaviour(
            f'<p:spTgt spid="{shape_id}"><p:txEl><p:pRg st="{index}" end="{index}"/></p:txEl></p:spTgt>'
        )

    def piece(self, shape_id: str, piece: str) -> str:
        return self.behaviour(f'<p:spTgt spid="{shape_id}"><p:graphicEl>{piece}</p:graphicEl></p:spTgt>')

    def timing(self, effects: str, builds: str = "") -> str:
        return f"<p:timing><p:tnLst>{effects}</p:tnLst><p:bldLst>{builds}</p:bldLst></p:timing>"

    def test_paragraph_and_graphic_builds_are_counted_apart(self) -> None:
        effects = (
            self.paragraph("10", 0) + self.paragraph("10", 1)
            + self.paragraph("11", 0)
            + self.piece("12", '<a:dgm id="{A}"/>')
            + self.piece("13", '<a:chart seriesIdx="0" categoryIdx="-4" bldStep="series"/>')
        )
        builds = (
            '<p:bldP spid="10" grpId="0" build="p"/><p:bldP spid="11" grpId="0" build="p"/>'
            '<p:bldGraphic spid="12" grpId="0"><p:bldSub><a:bldDgm bld="one"/></p:bldSub></p:bldGraphic>'
            '<p:bldGraphic spid="13" grpId="0"><p:bldSub><a:bldChart bld="series"/></p:bldSub></p:bldGraphic>'
        )
        frames = graphic_frame("12", "diagram") + graphic_frame("13")
        texts = shape("第一段\n第二段", identifier="10") + shape("要点", identifier="11")
        doc = self.presentation([tree(texts + frames) + self.timing(effects, builds), tree("")])
        # One effect on the one paragraph of 要点 brings it in as a whole: only 10 builds by paragraph.
        self.assertTrue(self.check(doc, "ppt_slide_paragraph_build_count", slide=1, expected_count=1))
        self.assertTrue(
            self.check(doc, "ppt_slide_paragraph_build_count", slide=1, expected_count=1, count_comparison="greater_or_equal")
        )
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=2))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="one"))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="series"))
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="gridLegend"))
        self.assertTrue(
            self.check(
                doc, "ppt_slide_graphic_build", self.unchanged(doc), slide=1, build_type="gridLegend",
                expected_present=False,
            )
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_paragraph_build_count", self.unchanged(doc), slide=2, expected_count=0)
        )
        self.assertFalse(self.check(doc, "ppt_slide_timing_present", slide=2))

    def test_a_slide_past_the_end_of_the_deck_counts_no_builds(self) -> None:
        effects = self.paragraph("10", 0) + self.paragraph("10", 1) + self.piece("12", '<a:dgm id="{A}"/>')
        builds = '<p:bldP spid="10" grpId="0" build="p"/><p:bldGraphic spid="12" grpId="0"/>'
        texts = shape("第一段\n第二段", identifier="10") + graphic_frame("12", "diagram")
        doc = self.presentation([tree(texts) + self.timing(effects, builds)])
        # The one slide answers its real build counts.
        self.assertTrue(self.check(doc, "ppt_slide_paragraph_build_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))
        # Slide 9 is not in a one-slide deck, so it fails rather than counting zero builds.
        self.assertFalse(self.check(doc, "ppt_slide_paragraph_build_count", slide=9, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build_count", slide=9, expected_count=0))

    def test_a_shape_built_as_one_object_does_not_build_by_paragraph(self) -> None:
        effects = "".join(self.behaviour(f'<p:spTgt spid="{shape_id}"/>') for shape_id in ("3", "4", "5"))
        builds = '<p:bldP spid="3" grpId="0"/><p:bldP spid="4" grpId="0" build="whole"/><p:bldP spid="5" grpId="0"/>'
        doc = self.presentation([tree("") + self.timing(effects, builds)])
        self.assertFalse(self.check(doc, "ppt_slide_paragraph_build_count", slide=1, expected_count=3))
        self.assertTrue(self.check(doc, "ppt_slide_paragraph_build_count", self.unchanged(doc), slide=1, expected_count=0))

    def test_a_paragraph_build_is_read_off_the_effects_without_a_build_list(self) -> None:
        effects = self.paragraph("10", 0) + self.paragraph("10", 1)
        doc = self.presentation([tree(shape("段落", identifier="10")) + self.timing(effects)])
        self.assertTrue(self.check(doc, "ppt_slide_paragraph_build_count", slide=1, expected_count=1))
        # Effects on a shape the slide does not hold build nothing.
        orphaned = self.presentation([tree(shape("段落", identifier="11")) + self.timing(effects)])
        self.assertTrue(self.check(orphaned, "ppt_slide_paragraph_build_count", self.unchanged(orphaned), slide=1, expected_count=0))

    def test_paragraphs_build_one_by_one_only_under_separate_effects(self) -> None:
        def ranged(first: int, last: int) -> str:
            return f'<p:spTgt spid="10"><p:txEl><p:pRg st="{first}" end="{last}"/></p:txEl></p:spTgt>'

        together = (
            '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect"><p:childTnLst>'
            + "".join(
                f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="500"/>'
                f"<p:tgtEl>{ranged(index, index)}</p:tgtEl></p:cBhvr></p:animEffect>"
                for index in range(3)
            )
            + "</p:childTnLst></p:cTn></p:par>"
        )
        cases = {
            "one effect over every paragraph": (self.behaviour(ranged(0, 2)), 0),
            "one effect over the first paragraph": (self.behaviour(ranged(0, 0)), 0),
            "one effect on each paragraph at once": (together, 0),
            "an effect on each paragraph in turn": ("".join(self.behaviour(ranged(index, index)) for index in range(3)), 1),
        }
        for label, (effects, built) in cases.items():
            with self.subTest(label):
                doc = self.presentation([tree(shape("第一段\n第二段\n第三段", identifier="10")) + self.timing(effects)])
                self.assertTrue(
                    self.check(doc, "ppt_slide_paragraph_build_count", self.unchanged(doc), slide=1, expected_count=built)
                )

    def test_paragraphs_beginning_together_do_not_build_one_by_one(self) -> None:
        def entering(index: int, node: str, delay: int = 0) -> str:
            target = f'<p:spTgt spid="10"><p:txEl><p:pRg st="{index}" end="{index}"/></p:txEl></p:spTgt>'
            return effect_node(
                visibility("10").replace('<p:spTgt spid="10"/>', target) + fade("10", target=target),
                attributes=f'presetID="10" presetClass="entr" nodeType="{node}"',
                conditions=f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>',
            )

        def group(effects: str, delay: int = 0) -> str:
            return click_group(effects, conditions=f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>')

        later = ("afterEffect", 500), ("afterEffect", 1000)
        cases = {
            # PowerPoint's By Paragraph, each paragraph on its own click.
            "on click": (main_sequence(*(click_group(group(entering(index, "clickEffect"))) for index in range(3))), 1),
            # Each later paragraph After Previous: groups of one click group at their delays.
            "after previous": (
                main_sequence(click_group(group(entering(0, "clickEffect")) + "".join(
                    group(entering(index, node), delay) for index, (node, delay) in enumerate(later, start=1)
                ))),
                1,
            ),
            # Each later paragraph With Previous at a delay of its own still enters after the one before.
            "with previous, staggered": (
                main_sequence(click_group(group(
                    entering(0, "clickEffect") + entering(1, "withEffect", 300) + entering(2, "withEffect", 600)
                ))),
                1,
            ),
            # Every paragraph With Previous: one group whose effects all begin with it.
            "with previous": (
                main_sequence(click_group(group(
                    entering(0, "clickEffect") + entering(1, "withEffect") + entering(2, "withEffect")
                ))),
                0,
            ),
        }
        for label, (effects, built) in cases.items():
            with self.subTest(label):
                doc = self.presentation([tree(shape("第一段\n第二段\n第三段", identifier="10")) + self.timing(effects)])
                count = self.check(
                    doc, "ppt_slide_paragraph_build_count", self.unchanged(doc), slide=1, expected_count=built
                )
                self.assertTrue(count)

    def test_deleting_the_slide_is_not_taking_its_animation_off_it(self) -> None:
        animated = (
            self.behaviour('<p:spTgt spid="10"/>')
            + self.behaviour('<p:spTgt spid="11"><p:txEl><p:pRg st="0" end="0"/></p:txEl></p:spTgt>')
            + self.behaviour('<p:spTgt spid="11"><p:txEl><p:pRg st="1" end="1"/></p:txEl></p:spTgt>')
            + self.behaviour('<p:spTgt spid="12"/>')
        )
        roadmap = shape("Roadmap", identifier="10") + shape("第一段\n第二段", identifier="11") + graphic_frame("12")
        diagram = self.piece("13", '<a:dgm id="{A}"/>')
        one_by_one = '<p:bldGraphic spid="13" grpId="0"><p:bldSub><a:bldDgm bld="one"/></p:bldSub></p:bldGraphic>'
        closing = tree(shape("Thanks", identifier="20") + graphic_frame("13", "diagram")) + self.timing(diagram, one_by_one)
        seed = self.presentation(
            [tree(shape("Intro", identifier="30")), tree(roadmap + picture("photo")) + self.timing(animated), closing]
        )
        deleted = self.presentation([tree(shape("Intro", identifier="30")), closing])
        emptied = self.presentation([tree(shape("Intro", identifier="30")), tree(roadmap), closing])
        counts = (
            "ppt_slide_animation_count", "ppt_slide_animated_shape_count", "ppt_slide_paragraph_build_count",
            "ppt_slide_graphic_build_count", "ppt_slide_picture_count",
        )
        for name in counts:
            with self.subTest(name):
                self.assertFalse(self.check(seed, name, SeedContext(seed), slide=2, expected_count=0))
                self.assertFalse(self.check(deleted, name, SeedContext(seed), slide=2, expected_count=0))
                self.assertTrue(self.check(emptied, name, SeedContext(seed), slide=2, expected_count=0))
                self.assertFalse(self.check(emptied, name, None, slide=2, expected_count=0))
        # The slide is the submission's at that position, as the assertion reads it, and the seed's
        # slide there wherever it now sits: a slide added before the seed's moves it on, and the
        # count of none has to hold on both, so the seed's slide kept as it was still fails it.
        # The seed's third slide, now fourth, has its diagram's animation taken off as well.
        still = tree(shape("Thanks", identifier="20") + graphic_frame("13", "diagram"))
        moved = self.presentation(
            [tree(shape("Agenda", identifier="40")), tree(shape("Intro", identifier="30")), tree(roadmap), still]
        )
        kept = self.presentation(
            [
                tree(shape("Agenda", identifier="40")),
                tree(shape("Intro", identifier="30")),
                tree(roadmap + picture("photo")) + self.timing(animated),
                closing,
            ]
        )
        for name in counts:
            with self.subTest(name, moved=True):
                self.assertTrue(self.check(moved, name, SeedContext(seed), slide=3, expected_count=0))
                self.assertFalse(self.check(kept, name, SeedContext(seed), slide=3, expected_count=0))
                self.assertFalse(self.check(kept, name, SeedContext(seed), slide=2, expected_count=0))
        # Left animating its diagram, the seed's third slide fails a count of none read at its old position.
        animating = self.presentation(
            [tree(shape("Agenda", identifier="40")), tree(shape("Intro", identifier="30")), tree(roadmap), closing]
        )
        for name in ("ppt_slide_animation_count", "ppt_slide_animated_shape_count", "ppt_slide_graphic_build_count"):
            with self.subTest(name, animating=True):
                self.assertFalse(self.check(animating, name, SeedContext(seed), slide=3, expected_count=0))
        self.assertFalse(self.check(deleted, "ppt_slide_picture_count", SeedContext(seed), expected_count=0))
        self.assertTrue(self.check(emptied, "ppt_slide_picture_count", SeedContext(seed), expected_count=0))
        # The diagram of the slide moved into the deleted one's place is not built as a whole.
        whole = {"slide": 2, "build_type": "allAtOnce", "expected_present": False}
        self.assertFalse(self.check(seed, "ppt_slide_graphic_build", SeedContext(seed), **whole))
        self.assertFalse(self.check(deleted, "ppt_slide_graphic_build", SeedContext(seed), **whole))

    def test_a_build_list_entry_without_an_effect_animates_nothing(self) -> None:
        builds = '<p:bldGraphic spid="7" grpId="0"><p:bldSub><a:bldChart bld="category"/></p:bldSub></p:bldGraphic>'
        doc = self.presentation([tree(graphic_frame("7")) + self.timing("", builds)])
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="category"))
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))
        # An effect on the whole frame animates the chart as one object, whatever the list records.
        whole = self.presentation([tree(graphic_frame("7")) + self.timing(self.behaviour('<p:spTgt spid="7"/>'), builds)])
        self.assertFalse(self.check(whole, "ppt_slide_graphic_build", slide=1, build_type="category"))
        self.assertTrue(self.check(whole, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))
        self.assertTrue(self.check(whole, "ppt_slide_graphic_build_count", slide=1, expected_count=1))
        by_category = self.presentation(
            [
                tree(graphic_frame("7"))
                + self.timing(self.piece("7", '<a:chart seriesIdx="-4" categoryIdx="0" bldStep="category"/>'), builds)
            ]
        )
        self.assertTrue(self.check(by_category, "ppt_slide_graphic_build", slide=1, build_type="category"))

    def test_the_chart_background_step_is_a_build_and_a_build_needs_an_animated_graphic(self) -> None:
        effects = (
            self.piece("13", '<a:chart seriesIdx="-3" categoryIdx="-3" bldStep="gridLegend"/>')
            + self.piece("13", '<a:chart seriesIdx="0" categoryIdx="-4" bldStep="series"/>')
        )
        doc = self.presentation([tree(graphic_frame("13")) + self.timing(effects)])
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="gridLegend"))
        self.assertFalse(
            self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="gridLegend", expected_present=False)
        )
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="series"))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))
        still = self.presentation([tree(graphic_frame("13"))])
        for build in ("series", "gridLegend"):
            with self.subTest(build=build):
                self.assertFalse(
                    self.check(still, "ppt_slide_graphic_build", slide=1, build_type=build, expected_present=False)
                )
        spec = next(spec for spec in media_animation.RULE_SPECS if spec.name == "ppt_slide_graphic_build")
        rule = RuleDefinition("ppt_slide_graphic_build", {"slide": 1, "build_type": "series"}, id="t", error_message="t")
        self.assertTrue(spec.target(doc, rule))
        self.assertFalse(spec.target(still, rule))

    def test_a_diagram_animated_as_one_object_builds_all_at_once(self) -> None:
        for recorded in ('<p:bldDgm spid="7" grpId="0"/>', '<p:bldDgm spid="7" grpId="0" bld="whole"/>', ""):
            with self.subTest(recorded=recorded):
                doc = self.presentation(
                    [tree(graphic_frame("7", "diagram")) + self.timing(self.behaviour('<p:spTgt spid="7"/>'), recorded)]
                )
                self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))
                self.assertFalse(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="one"))
        # Pieces animated together, recorded as all at once or left at that default.
        for recorded in ("<a:bldDgm/>", '<a:bldDgm bld="allAtOnce"/>'):
            with self.subTest(recorded=recorded):
                builds = f'<p:bldGraphic spid="7" grpId="0"><p:bldSub>{recorded}</p:bldSub></p:bldGraphic>'
                doc = self.presentation(
                    [tree(graphic_frame("7", "diagram")) + self.timing(self.piece("7", '<a:dgm id="{A}"/>'), builds)]
                )
                self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))

    def test_a_build_stating_no_type_builds_all_at_once(self) -> None:
        builds = '<p:bldGraphic spid="7" grpId="0"><p:bldSub><a:bldChart/></p:bldSub></p:bldGraphic>'
        doc = self.presentation([tree(graphic_frame("7")) + self.timing(self.behaviour('<p:spTgt spid="7"/>'), builds)])
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))

    def test_a_diagram_build_may_be_stated_without_a_graphic_wrapper(self) -> None:
        doc = self.presentation(
            [
                tree(graphic_frame("12", "diagram"))
                + self.timing(self.piece("12", '<a:dgm id="{A}"/>'), '<p:bldDgm spid="12" bld="lvlAtOnce"/>')
            ]
        )
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="lvlAtOnce"))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))

    def test_text_iterate_states_its_unit(self) -> None:
        timing = self.timing(
            effect_node(fade("10"), iterate='<p:iterate type="wd"><p:tmPct val="20000"/></p:iterate>')
        )
        doc = self.presentation([tree(shape("逐词出现")) + timing])
        self.assertTrue(self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="word"))
        self.assertFalse(self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="letter"))
        self.assertTrue(self.check(doc, "ppt_slide_animation_text_iterate", slide=1))

    def test_text_iterate_states_its_share_of_the_effect(self) -> None:
        def deck(interval: str, duration: str = "500") -> OpenXmlPackage:
            iterate = f'<p:iterate type="wd">{interval}</p:iterate>'
            return self.presentation(
                [tree(shape("逐词出现")) + self.timing(effect_node(fade("10", duration=duration), iterate=iterate))]
            )

        def iterates(doc: OpenXmlPackage, percent: object) -> bool:
            return self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="word", expected_percent=percent)

        stated = deck('<p:tmPct val="20000"/>')
        self.assertTrue(iterates(stated, 20))
        self.assertFalse(iterates(stated, 10))
        # LibreOffice writes the delay itself: 100 ms of a 500 ms effect is a fifth of it.
        absolute = deck('<p:tmAbs val="100"/>')
        self.assertTrue(iterates(absolute, 20))
        self.assertFalse(iterates(absolute, 10))
        # A delay is whole milliseconds, so the share of a 333 ms effect is met to the nearest one.
        self.assertTrue(iterates(deck('<p:tmAbs val="10"/>', duration="333"), 3))
        self.assertFalse(iterates(deck('<p:tmAbs val="11"/>', duration="333"), 3))
        for unreadable in (0, -5, "20", True):
            with self.subTest(expected_percent=unreadable):
                self.assertFalse(iterates(stated, unreadable))

    def test_an_element_iterate_animates_everything_at_once(self) -> None:
        for kind in ("", ' type="el"'):
            iterate = f'<p:iterate{kind}><p:tmPct val="15000"/></p:iterate>'
            doc = self.presentation([tree(shape("逐段出现")) + self.timing(effect_node(fade("10"), iterate=iterate))])
            self.assertFalse(self.check(doc, "ppt_slide_animation_text_iterate", slide=1))
            self.assertFalse(self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="element"))

    def test_an_iteration_with_no_interval_animates_everything_at_once(self) -> None:
        iterate = '<p:iterate type="wd"><p:tmPct val="0"/></p:iterate>'
        doc = self.presentation([tree(shape("逐词出现")) + self.timing(effect_node(fade("10"), iterate=iterate))])
        self.assertFalse(self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="word"))

    def test_an_interval_that_cannot_be_read_is_not_a_delivery_piece_by_piece(self) -> None:
        for interval in ('<p:tmPct val="lots"/>', ""):
            with self.subTest(interval=interval):
                iterate = f'<p:iterate type="wd">{interval}</p:iterate>'
                doc = self.presentation([tree(shape("逐词出现")) + self.timing(effect_node(fade("10"), iterate=iterate))])
                self.assertFalse(self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="word"))

    def test_recorded_timings_are_on_unless_the_show_settings_clear_them(self) -> None:
        on = self.presentation([tree("")], presentation_properties='<p:showPr useTimings="1"/>')
        unstated = self.presentation([tree("")], presentation_properties="<p:showPr/>")
        off = self.presentation([tree("")], presentation_properties='<p:showPr useTimings="0"/>')
        absent = self.presentation([tree("")])
        self.assertTrue(self.check(on, "ppt_show_use_timings"))
        self.assertTrue(self.check(unstated, "ppt_show_use_timings"))
        self.assertFalse(self.check(off, "ppt_show_use_timings"))
        self.assertTrue(self.check(absent, "ppt_show_use_timings"))

    def test_the_show_settings_are_read_from_the_presentation_properties(self) -> None:
        doc = self.presentation(
            [tree("")],
            show_properties="<p:showPr/>",
            presentation_properties='<p:showPr useTimings="0"/>',
        )
        self.assertFalse(self.check(doc, "ppt_show_use_timings"))

    def test_deleting_the_shape_a_count_names_is_not_taking_its_animation_off(self) -> None:
        steps = (
            shape("Step 1: collect", identifier="10")
            + shape("Step 2: review", identifier="11")
            + picture("photo").replace('id="2"', 'id="12"')
        )
        everything = self.behaviour('<p:spTgt spid="10"/>') + self.behaviour('<p:spTgt spid="11"/>')
        everything += self.behaviour('<p:spTgt spid="12"/>')
        title = tree(shape("Agenda", identifier="30"))
        seed = self.presentation([title, tree(steps) + self.timing(everything)])
        second = self.timing(self.behaviour('<p:spTgt spid="11"/>'))
        honest = self.presentation([title, tree(steps) + second])
        deleted = self.presentation([title, tree(shape("Step 2: review", identifier="11")) + second])
        # The picture replaced by another image is not the picture left unanimated either.
        replaced = self.presentation(
            [title, tree(steps) + second],
            slide_rels=["", relationship("rId1", IMAGE_TYPE, "../media/other.png")],
            media={"other.png": b"other-bytes"},
        )
        seed_with_image = self.presentation(
            [title, tree(steps) + self.timing(everything)],
            slide_rels=["", relationship("rId1", IMAGE_TYPE, "../media/photo.png")],
            media={"photo.png": b"photo-bytes"},
        )
        context = SeedContext(seed)
        for params in ({"shape_text": "Step 1"}, {"shape_kind": "picture"}, {}):
            with self.subTest(**params):
                asked = {"slide": 2, "expected_count": 0, **params}
                self.assertFalse(self.check(seed, "ppt_slide_animated_shape_count", context, **asked))
                self.assertFalse(self.check(deleted, "ppt_slide_animated_shape_count", context, **asked))
        for params in ({"shape_text": "Step 1"}, {"shape_kind": "picture"}):
            with self.subTest(honest=True, **params):
                asked = {"slide": 2, "expected_count": 0, **params}
                self.assertTrue(self.check(honest, "ppt_slide_animated_shape_count", context, **asked))
        self.assertFalse(
            self.check(
                replaced, "ppt_slide_animated_shape_count", SeedContext(seed_with_image),
                slide=2, shape_kind="picture", expected_count=0,
            )
        )
        # A count asking for some is read off the slide as it is.
        self.assertTrue(self.check(deleted, "ppt_slide_animated_shape_count", context, slide=2, expected_count=1))

    def test_deleting_the_built_text_or_the_chart_is_not_bringing_it_in_at_once(self) -> None:
        chart = self.piece("12", '<a:chart seriesIdx="0" categoryIdx="-4" bldStep="series"/>')
        effects = self.paragraph("10", 0) + self.paragraph("10", 1) + chart
        texts = shape("第一段\n第二段", identifier="10") + shape("要点", identifier="11")
        title = tree(shape("Agenda", identifier="30"))
        seed = self.presentation([title, tree(texts + graphic_frame("12")) + self.timing(effects)])
        # The same objects, built as one: the text in one effect, the chart as a whole.
        whole = self.behaviour('<p:spTgt spid="10"/>') + self.behaviour('<p:spTgt spid="12"/>')
        honest = self.presentation([title, tree(texts + graphic_frame("12")) + self.timing(whole)])
        deleted = self.presentation([title, tree(shape("要点", identifier="11"))])
        context = SeedContext(seed)
        for name in ("ppt_slide_paragraph_build_count", "ppt_slide_graphic_build_count"):
            with self.subTest(name):
                self.assertFalse(self.check(seed, name, context, slide=2, expected_count=0))
                self.assertFalse(self.check(deleted, name, context, slide=2, expected_count=0))
        self.assertTrue(self.check(honest, "ppt_slide_paragraph_build_count", context, slide=2, expected_count=0))
        # The chart animated as a whole is still an animated chart; taking its animation off leaves none.
        self.assertFalse(self.check(honest, "ppt_slide_graphic_build_count", context, slide=2, expected_count=0))
        unanimated = self.presentation(
            [title, tree(texts + graphic_frame("12")) + self.timing(self.behaviour('<p:spTgt spid="10"/>'))]
        )
        self.assertTrue(self.check(unanimated, "ppt_slide_graphic_build_count", context, slide=2, expected_count=0))


class SlideUsesVideoTests(MediaAnimationCase):
    def deck(self) -> OpenXmlPackage:
        return self.presentation(
            [
                tree(movie("launch_demo")),
                tree(movie("", descr="tour.mp4")),
                tree(sound("片头环境音")),
                tree(picture("封面")),
            ],
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp4")] * 4,
            media={"media1.mp4": b"frames"},
        )

    def test_a_movie_is_recognised_by_its_bytes_not_by_the_name_it_records(self) -> None:
        doc = self.deck()
        self.assertTrue(self.check(doc, "ppt_slide_uses_video", None, slide=1))
        # The deck is its own seed here: it already holds both movies under these labels.
        for slide, name in ((1, "launch_demo.mp4"), (2, "tour.mp4")):
            with self.subTest(name=name):
                self.assertTrue(self.check(doc, "ppt_slide_uses_video", SeedContext(doc), slide=slide, source_file=name))
                self.assertFalse(self.check(doc, "ppt_slide_uses_video", None, slide=slide, source_file=name))
        self.assertFalse(
            self.check(doc, "ppt_slide_uses_video", SeedContext(doc), slide=2, source_file="other.mp4")
        )

    def test_a_sound_is_not_a_movie_and_a_picture_is_neither(self) -> None:
        doc = self.deck()
        self.assertFalse(self.check(doc, "ppt_slide_uses_video", None, slide=3))
        self.assertFalse(self.check(doc, "ppt_slide_uses_video", None, slide=4))

    def test_a_movie_is_not_answered_by_the_audio_rule(self) -> None:
        doc = self.deck()
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", None, slide=1))
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", None, slide=3))

    def test_the_named_file_is_found_by_its_bytes_when_the_task_ships_it(self) -> None:
        doc = self.deck()
        context = self.question_file("named.mp4", b"frames")
        self.assertTrue(
            self.check(
                doc, "ppt_slide_uses_video", context, slide=2, source_file="named.mp4"
            )
        )

    def test_a_label_does_not_make_another_movie_the_shipped_file(self) -> None:
        doc = self.presentation(
            [tree(movie("old clip (was strategy_walkthrough.mp4)"))],
            slide_rels=[relationship("rId2", VIDEO_TYPE, "../media/media1.mp4")],
            media={"media1.mp4": b"old frames"},
        )
        shipped = self.question_file("strategy_walkthrough.mp4", b"new frames")
        self.assertFalse(
            self.check(doc, "ppt_slide_uses_video", shipped, slide=1, source_file="strategy_walkthrough.mp4")
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_uses_video", None, slide=1, source_file="strategy_walkthrough.mp4")
        )

    def test_a_slide_outside_the_deck_asserts_nothing(self) -> None:
        self.assertFalse(self.check(self.deck(), "ppt_slide_uses_video", None, slide=9))

class VideoPlaybackTests(MediaAnimationCase):
    def deck(self, timing: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(movie("演示片")) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"],
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp4")],
            media={"media1.mp4": b"frames"},
        )

    def node(self, *, delay: str = "0", full_screen: str = "") -> str:
        screen = f' fullScrn="{full_screen}"' if full_screen else ""
        return (
            f"<p:video{screen}><p:cMediaNode><p:cTn>"
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
            '</p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:video>'
        )

    def test_a_movie_waiting_for_a_click_is_told_from_an_automatic_one(self) -> None:
        clicked = self.deck(self.node(delay="indefinite"))
        automatic = self.deck(self.node(delay="0"))
        self.assertTrue(
            self.check(clicked, "ppt_slide_video_start", None, slide=1, start="on_click")
        )
        self.assertTrue(
            self.check(
                automatic, "ppt_slide_video_start", None, slide=1, start="automatic"
            )
        )
        self.assertFalse(
            self.check(clicked, "ppt_slide_video_start", None, slide=1, start="automatic")
        )

    def test_an_untimed_movie_plays_when_clicked(self) -> None:
        # LibreOffice writes no media node for the media it inserts and drops the bare one
        # that waits for a click, so an untimed movie is the one clicked to play.
        doc = self.presentation(
            [tree(movie("演示片")), tree(picture("still"))],
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp4"), ""],
            media={"media1.mp4": b"frames"},
        )
        self.assertTrue(self.check(doc, "ppt_slide_video_start", None, slide=1, start="on_click"))
        self.assertFalse(self.check(doc, "ppt_slide_video_start", None, slide=1, start="automatic"))
        for start in ("on_click", "automatic"):
            self.assertFalse(self.check(doc, "ppt_slide_video_start", None, slide=2, start=start))

    def test_an_effect_starts_media_no_media_node_times(self) -> None:
        for kind, rule in (("video", "ppt_slide_video_start"), ("audio", "ppt_slide_audio_start")):
            with self.subTest(rule=rule):
                automatic = self.played(kind, "afterEffect", begins_with_slide=True, media_node=False)
                self.assertTrue(self.check(automatic, rule, None, slide=1, start="automatic"))
                self.assertFalse(self.check(automatic, rule, None, slide=1, start="on_click"))
                clicked = self.played(kind, "clickEffect", begins_with_slide=False, media_node=False)
                self.assertTrue(self.check(clicked, rule, None, slide=1, start="on_click"))
                self.assertFalse(self.check(clicked, rule, None, slide=1, start="automatic"))

    def played(
        self, kind: str, node_type: str, *, begins_with_slide: bool, interactive: bool = False,
        cmd: str = "playFrom(0.0)", media_node: bool = True,
    ) -> OpenXmlPackage:
        """A slide whose movie or sound a ``mediacall`` effect starts, as PowerPoint writes it.

        The media node always waits indefinitely; the start is the effect's.
        LibreOffice writes the effect without the media node.
        """
        group_conditions = '<p:cond delay="indefinite"/>' + (
            '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' if begins_with_slide else ""
        )
        sequence = (
            '<p:seq concurrent="1" nextAc="seek">'
            f'<p:cTn id="2" nodeType="{"interactiveSeq" if interactive else "mainSeq"}"><p:childTnLst>'
            f'<p:par><p:cTn id="3"><p:stCondLst>{group_conditions}</p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="4"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="5" presetID="1" presetClass="mediacall" nodeType="{node_type}"><p:childTnLst>'
            f'<p:cmd type="call" cmd="{cmd}"><p:cBhvr><p:cTn id="6" dur="5000"/>'
            '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:cmd>'
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq>"
        )
        node = (
            f'<p:{kind}><p:cMediaNode vol="80000"><p:cTn id="7" display="0">'
            '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>'
            f'<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:{kind}>'
        ) if media_node else ""
        timing = (
            '<p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            f"{sequence}{node}</p:childTnLst></p:cTn></p:par>"
        )
        body = movie("演示片") if kind == "video" else sound("片头")
        return self.presentation(
            [tree(body) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"],
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp4")],
            media={"media1.mp4": b"frames"},
        )

    def test_the_effect_that_plays_the_media_decides_how_it_starts(self) -> None:
        for kind, rule in (("video", "ppt_slide_video_start"), ("audio", "ppt_slide_audio_start")):
            with self.subTest(rule=rule, start="automatically"):
                automatic = self.played(kind, "afterEffect", begins_with_slide=True)
                self.assertTrue(self.check(automatic, rule, None, slide=1, start="automatic"))
                self.assertFalse(self.check(automatic, rule, None, slide=1, start="on_click"))
            with self.subTest(rule=rule, start="in the click sequence"):
                clicked = self.played(kind, "clickEffect", begins_with_slide=False)
                self.assertTrue(self.check(clicked, rule, None, slide=1, start="on_click"))
                self.assertFalse(self.check(clicked, rule, None, slide=1, start="automatic"))
            with self.subTest(rule=rule, start="after a click effect"):
                after_click = self.played(kind, "afterEffect", begins_with_slide=False)
                self.assertTrue(self.check(after_click, rule, None, slide=1, start="on_click"))
            with self.subTest(rule=rule, start="when its trigger is clicked"):
                triggered = self.played(kind, "withEffect", begins_with_slide=True, interactive=True)
                self.assertTrue(self.check(triggered, rule, None, slide=1, start="on_click"))
                self.assertFalse(self.check(triggered, rule, None, slide=1, start="automatic"))

    def test_the_plain_play_verb_is_also_a_media_start(self) -> None:
        # An auto-play effect may call the plain "play" verb rather than "playFrom(t)";
        # it is a start of the play family, so the effect's start decides, not the media
        # node's indefinite wait which would otherwise read as on_click.
        for kind, rule in (("video", "ppt_slide_video_start"), ("audio", "ppt_slide_audio_start")):
            with self.subTest(rule=rule):
                automatic = self.played(kind, "afterEffect", begins_with_slide=True, cmd="play")
                self.assertTrue(self.check(automatic, rule, None, slide=1, start="automatic"))
                self.assertFalse(self.check(automatic, rule, None, slide=1, start="on_click"))
                clicked = self.played(kind, "clickEffect", begins_with_slide=False, cmd="play")
                self.assertTrue(self.check(clicked, rule, None, slide=1, start="on_click"))
                # A pause or stop verb is not a start, so the media node's own wait is read.
                paused = self.played(kind, "afterEffect", begins_with_slide=True, cmd="pause")
                self.assertFalse(self.check(paused, rule, None, slide=1, start="automatic"))
                self.assertTrue(self.check(paused, rule, None, slide=1, start="on_click"))

    def test_the_effect_that_plays_the_media_animates_nothing(self) -> None:
        for kind in ("video", "audio"):
            with self.subTest(kind=kind):
                doc = self.played(kind, "clickEffect", begins_with_slide=False)
                for rule in ("ppt_slide_animated_shape_count", "ppt_slide_animation_count"):
                    self.assertTrue(self.check(doc, rule, self.unchanged(doc), slide=1, expected_count=0))
                    self.assertFalse(self.check(doc, rule, None, slide=1, expected_count=1))
                self.assertFalse(self.check(doc, "ppt_shape_is_animated", None, slide=1, shape_kind="picture"))
                self.assertTrue(
                    self.check(doc, "ppt_distinct_animation_preset_count", self.unchanged(doc), expected_count=0)
                )
                # The media node still times the slide.
                self.assertTrue(self.check(doc, "ppt_slide_timing_present", None, slide=1))

    def test_a_sound_timing_does_not_answer_for_a_movie(self) -> None:
        doc = self.deck(
            '<p:audio><p:cMediaNode><p:cTn>'
            '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
            '</p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:audio>'
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_video_start", None, slide=1, start="on_click")
        )


class TimingStructureTests(MediaAnimationCase):
    """A timing tree plays only when it is built the way the schema defines it."""

    def deck(self, timing: str, body: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(body or shape("正文", identifier="10")) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"]
        )

    def test_a_behaviour_outside_a_time_node_list_animates_nothing(self) -> None:
        misplaced = {
            "beside the node in its par": (
                '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect"><p:stCondLst>'
                '<p:cond delay="0"/></p:stCondLst></p:cTn>' + fade("10") + "</p:par>"
            ),
            "in a par with no node": "<p:par>" + fade("10") + "</p:par>",
            "directly in the node": (
                '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect">' + fade("10") + "</p:cTn></p:par>"
            ),
            "a target directly in the node": (
                '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect"><p:stCondLst>'
                '<p:cond delay="0"/></p:stCondLst><p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cTn></p:par>'
            ),
            "three nodes in one par": (
                '<p:par><p:cTn presetID="1" presetClass="entr"><p:childTnLst>' + fade("10")
                + '</p:childTnLst></p:cTn><p:cTn presetID="1" presetClass="entr"/></p:par>'
            ),
            "a behaviour whose cBhvr has no node": (
                '<p:par><p:cTn presetID="10" presetClass="entr" nodeType="clickEffect"><p:childTnLst>'
                '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:tgtEl><p:spTgt spid="10"/></p:tgtEl>'
                "</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>"
            ),
            "a preset class outside the schema": effect_node(
                fade("10"), attributes='presetID="1" presetClass="media" nodeType="clickEffect"'
            ),
        }
        for label, timing in misplaced.items():
            with self.subTest(timing=label):
                doc = self.deck(timing)
                self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="正文"))
                self.assertFalse(self.check(doc, "ppt_shape_animation_start", slide=1, shape_text="正文", start="on_click"))
                self.assertFalse(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1))
                self.assertFalse(self.check(doc, "ppt_slide_timing_present", slide=1))
        valid = self.deck(
            main_sequence(
                click_group(effect_node(fade("10"), attributes='presetID="10" presetClass="entr" nodeType="clickEffect"'))
            )
        )
        self.assertTrue(self.check(valid, "ppt_shape_is_animated", slide=1, shape_text="正文"))
        self.assertTrue(self.check(valid, "ppt_shape_animation_start", slide=1, shape_text="正文", start="on_click"))
        self.assertTrue(self.check(valid, "ppt_slide_animation_count", slide=1, expected_count=1))

    def test_the_libreoffice_main_sequence_is_well_formed(self) -> None:
        """The form LibreOffice writes: an unattributed seq with its previous and next conditions."""
        libreoffice = (
            '<p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq>'
            '<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold">'
            '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par>'
            '<p:cTn id="4" presetID="10" presetClass="entr" fill="hold" nodeType="clickEffect">'
            '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            '<p:set><p:cBhvr><p:cTn id="5" dur="1" fill="hold"></p:cTn><p:tgtEl><p:spTgt spid="10"></p:spTgt></p:tgtEl>'
            "<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>"
            '<p:to><p:strVal val="visible"/></p:to></p:set>'
            '<p:animEffect transition="in" filter="fade"><p:cBhvr additive="repl"><p:cTn id="6" dur="500" fill="hold">'
            '</p:cTn><p:tgtEl><p:spTgt spid="10"></p:spTgt></p:tgtEl></p:cBhvr></p:animEffect>'
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>"
            '<p:prevCondLst><p:cond evt="onPrev"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            "</p:seq></p:childTnLst></p:cTn></p:par>"
        )
        doc = self.deck(libreoffice)
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="正文"))
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1))
        # The schema lists the previous conditions before the next ones.
        swapped = libreoffice.replace(
            '<p:prevCondLst><p:cond evt="onPrev"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>',
            '<p:nextCondLst><p:cond evt="onNext"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            '<p:prevCondLst><p:cond evt="onPrev"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>',
        )
        self.assertFalse(self.check(self.deck(swapped), "ppt_shape_is_animated", slide=1, shape_text="正文"))

    def test_timing_has_to_play_something(self) -> None:
        empty_sequence = main_sequence().replace("<p:childTnLst></p:childTnLst></p:cTn></p:seq>", "<p:childTnLst/></p:cTn></p:seq>")
        for label, timing in {"an empty main sequence": empty_sequence, "a node with no behaviour": effect_node("")}.items():
            with self.subTest(timing=label):
                self.assertFalse(self.check(self.deck(timing), "ppt_slide_timing_present", slide=1))
        bare = self.presentation([tree(shape("正文")) + "<p:timing/>"])
        self.assertFalse(self.check(bare, "ppt_slide_timing_present", slide=1))
        elsewhere = self.deck(effect_node(fade("99")))
        self.assertFalse(self.check(elsewhere, "ppt_slide_timing_present", slide=1))
        self.assertTrue(self.check(self.deck(effect_node(fade("10"))), "ppt_slide_timing_present", slide=1))


class AnimationPresetTests(MediaAnimationCase):
    def deck(self, timing: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("正文", identifier="10")) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"]
        )

    def test_a_preset_that_animates_no_shape_is_no_effect(self) -> None:
        idle = (
            '<p:par><p:cTn presetID="14" presetClass="entr" presetSubtype="10"><p:stCondLst>'
            '<p:cond delay="0"/></p:stCondLst></p:cTn></p:par>'
        )
        elsewhere = effect_node(fade("99"), attributes='presetID="2" presetClass="entr"')
        doc = self.deck(idle + elsewhere + effect_node(fade("10")))
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_distinct_animation_preset_count", expected_count=1))


class AnimationDelayTests(MediaAnimationCase):
    def deck(self, timing: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("正文", identifier="10")) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"]
        )

    def delays(self, doc: OpenXmlPackage, milliseconds: int) -> tuple[bool, bool]:
        return (
            self.check(doc, "ppt_slide_animation_delay", slide=1, expected_milliseconds=milliseconds),
            self.check(doc, "ppt_shape_animation_delay", slide=1, shape_text="正文", expected_milliseconds=milliseconds),
        )

    def test_a_delay_on_a_node_that_animates_nothing_is_no_wait(self) -> None:
        idle = '<p:par><p:cTn dur="indefinite"><p:stCondLst><p:cond delay="1200"/></p:stCondLst></p:cTn></p:par>'
        self.assertEqual(self.delays(self.deck(idle + effect_node(fade("10"))), 1200), (False, False))

    def test_the_click_group_starts_on_the_advance(self) -> None:
        collapsed = main_sequence(
            click_group(fade("10"), conditions='<p:stCondLst><p:cond delay="1200"/></p:stCondLst>')
        )
        self.assertEqual(self.delays(self.deck(collapsed), 1200), (False, False))
        powerpoint = main_sequence(
            click_group(
                effect_node(
                    fade("10"),
                    attributes='presetID="10" presetClass="entr" nodeType="clickEffect"',
                    conditions='<p:stCondLst><p:cond delay="1200"/></p:stCondLst>',
                )
            )
        )
        self.assertEqual(self.delays(self.deck(powerpoint), 1200), (True, True))
        libreoffice = main_sequence(
            click_group(click_group(fade("10"), conditions='<p:stCondLst><p:cond delay="1200"/></p:stCondLst>'))
        )
        self.assertEqual(self.delays(self.deck(libreoffice), 1200), (True, True))


class TextIterateScopeTests(MediaAnimationCase):
    def deck(self, timing: str, body: str = "") -> OpenXmlPackage:
        body = body or shape("逐段出现", identifier="10")
        return self.presentation([tree(body) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"])

    def iterates(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "ppt_slide_animation_text_iterate", slide=1, iterate_by="word")

    def test_an_iteration_over_nothing_delivers_nothing(self) -> None:
        share = '<p:iterate type="wd"><p:tmPct val="12500"/></p:iterate>'
        idle = f"<p:par><p:cTn>{share}</p:cTn></p:par>" + effect_node(fade("10"))
        self.assertFalse(self.iterates(self.deck(idle)))
        misplaced = f'<p:par><p:cTn id="3"><p:childTnLst>{fade("10")}</p:childTnLst></p:cTn>{share}</p:par>'
        self.assertFalse(self.iterates(self.deck(misplaced)))
        textless = picture("图") .replace('id="2"', 'id="10"')
        self.assertFalse(self.iterates(self.deck(effect_node(fade("10"), iterate=share), textless)))
        self.assertTrue(self.iterates(self.deck(effect_node(fade("10"), iterate=share))))

    def test_an_absolute_interval_iterates_unless_it_is_zero(self) -> None:
        for value, iterates in (("100", True), ("0", False)):
            absolute = f'<p:iterate type="wd"><p:tmAbs val="{value}"/></p:iterate>'
            doc = self.deck(effect_node(fade("10", duration="500"), iterate=absolute))
            self.assertEqual(self.iterates(doc), iterates)


class MediaNodeTargetTests(MediaAnimationCase):
    def deck(self, body: str, timing: str, *, kind: str = "audio") -> OpenXmlPackage:
        return self.presentation(
            [tree(body) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"],
            slide_rels=[relationship("rId2", AUDIO_TYPE if kind == "audio" else VIDEO_TYPE, "../media/media1.bin")],
            media={"media1.bin": b"media"},
        )

    def node(self, kind: str = "audio", *, target: str = '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>', data: str = "", common: str = "") -> str:
        common = common or '<p:cTn fill="hold" display="0"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        return f"<p:{kind}><p:cMediaNode{data}>{common}{target}</p:cMediaNode></p:{kind}>"

    def test_a_media_node_plays_one_of_the_slides_media_objects(self) -> None:
        text_box = shape("口播介绍", identifier="57")
        for label, (body, timing) in {
            "no time node": (sound("clip"), self.node(data=' showWhenStopped="0"', common="<p:cTn/>").replace("<p:cTn/>", "")),
            "a text box": (sound("clip") + text_box, self.node(target='<p:tgtEl><p:spTgt spid="57"/></p:tgtEl>', data=' showWhenStopped="0" ')),
            "no target": (sound("clip"), self.node(target="<p:tgtEl/>", data=' showWhenStopped="0"')),
            "a par with no node": (sound("clip"), "<p:par/>" + self.node(data=' showWhenStopped="0"')),
        }.items():
            with self.subTest(node=label):
                doc = self.deck(body, timing)
                self.assertFalse(self.check(doc, "ppt_slide_audio_start", slide=1, start="automatic"))
        valid = self.deck(sound("clip"), self.node(data=' showWhenStopped="0"'))
        self.assertTrue(self.check(valid, "ppt_slide_audio_start", slide=1, start="automatic"))
        self.assertTrue(self.check(valid, "ppt_slide_timing_present", slide=1))

    def test_a_command_starting_a_sound_is_timing_of_the_slide(self) -> None:
        # LibreOffice saves its Media: Start effect as the play command alone, with no media node.
        def started(verb: str, target: str = "2") -> str:
            command = (
                f'<p:cmd type="call" cmd="{verb}"><p:cBhvr><p:cTn dur="1" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl></p:cBhvr></p:cmd>'
            )
            return main_sequence(
                click_group(
                    effect_node(command, attributes='presetID="0" presetClass="mediacall" nodeType="withEffect"'),
                    conditions='<p:stCondLst><p:cond delay="0"/></p:stCondLst>',
                )
            )

        for verb in ("play", "playFrom(0.0)"):
            with self.subTest(verb=verb):
                doc = self.deck(sound("clip"), started(verb))
                self.assertTrue(self.check(doc, "ppt_slide_timing_present", slide=1))
                self.assertTrue(self.check(doc, "ppt_slide_audio_start", slide=1, start="automatic"))
        # Pausing or stopping it, or starting an object the slide does not hold, plays nothing.
        idle = {"a pause": started("pause"), "a stop": started("stop"), "another shape": started("play", "57")}
        for label, timing in idle.items():
            with self.subTest(command=label):
                doc = self.deck(sound("clip") + shape("说明", identifier="57"), timing)
                self.assertFalse(self.check(doc, "ppt_slide_timing_present", slide=1))

    def test_the_media_node_decides_how_the_object_is_timed(self) -> None:
        stored_as_movie = self.deck(movie("chime.wav"), self.node("audio"), kind="video")
        self.assertTrue(self.check(stored_as_movie, "ppt_slide_audio_start", slide=1, start="automatic"))
        self.assertFalse(self.check(stored_as_movie, "ppt_slide_video_start", slide=1, start="automatic"))

    def test_what_the_object_plays_decides_before_the_node(self) -> None:
        # python-pptx inserts a sound as a movie: an a:videoFile linking a part declared audio/wav,
        # timed under a p:video node that waits for a click. It plays a sound.
        def deck(declared: str) -> OpenXmlPackage:
            on_click = '<p:cTn fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>'
            timing = f"<p:timing><p:tnLst>{self.node('video', common=on_click)}</p:tnLst></p:timing>"
            return self.presentation(
                [tree(movie("a.wav")) + timing],
                slide_rels=[relationship("rId2", VIDEO_TYPE, "../media/media1.wav")],
                media={"media1.wav": b"RIFF\x24\x00\x00\x00WAVEfmt "},
                content_types=f'<Default Extension="wav" ContentType="{declared}"/>',
            )

        sound_file = deck("audio/wav")
        self.assertTrue(self.check(sound_file, "ppt_slide_uses_audio", None, slide=1))
        self.assertFalse(self.check(sound_file, "ppt_slide_uses_video", None, slide=1))
        self.assertTrue(self.check(sound_file, "ppt_slide_audio_start", slide=1, start="on_click"))
        self.assertFalse(self.check(sound_file, "ppt_slide_audio_start", slide=1, start="automatic"))
        self.assertFalse(self.check(sound_file, "ppt_slide_video_start", slide=1, start="on_click"))
        self.assertTrue(self.check(sound_file, "ppt_slide_timing_present", slide=1))
        movie_file = deck("video/mp4")
        self.assertTrue(self.check(movie_file, "ppt_slide_uses_video", None, slide=1))
        self.assertTrue(self.check(movie_file, "ppt_slide_video_start", slide=1, start="on_click"))
        self.assertFalse(self.check(movie_file, "ppt_slide_audio_start", slide=1, start="on_click"))

    def test_a_media_node_in_a_click_group_waits_for_that_click(self) -> None:
        def main_sequence(conditions: str) -> str:
            group = (
                f'<p:par><p:cTn id="3" fill="hold"><p:stCondLst>{conditions}</p:stCondLst>'
                f"<p:childTnLst>{self.node()}</p:childTnLst></p:cTn></p:par>"
            )
            return (
                '<p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst>'
                '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
                f"<p:childTnLst>{group}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par>"
            )

        on_click = self.deck(sound("clip"), main_sequence('<p:cond delay="indefinite"/>'))
        self.assertTrue(self.check(on_click, "ppt_slide_audio_start", slide=1, start="on_click"))
        self.assertFalse(self.check(on_click, "ppt_slide_audio_start", slide=1, start="automatic"))
        with_slide = self.deck(
            sound("clip"),
            main_sequence('<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>'),
        )
        self.assertTrue(self.check(with_slide, "ppt_slide_audio_start", slide=1, start="automatic"))
        self.assertFalse(self.check(with_slide, "ppt_slide_audio_start", slide=1, start="on_click"))

    def test_a_media_node_stating_no_begin_condition_begins_with_its_parent(self) -> None:
        doc = self.deck(sound("clip"), self.node(common='<p:cTn fill="hold" display="0"/>'))
        self.assertTrue(self.check(doc, "ppt_slide_audio_start", slide=1, start="automatic"))

    def test_a_movie_node_without_its_target_plays_nothing(self) -> None:
        for label, timing in {
            "no target": self.node("video", target=""),
            "inside a par with no node": "<p:par>" + self.node("video") + "</p:par>",
        }.items():
            with self.subTest(node=label):
                doc = self.deck(movie("clip"), timing, kind="video")
                self.assertFalse(self.check(doc, "ppt_slide_video_start", slide=1, start="automatic"))
        self.assertTrue(
            self.check(self.deck(movie("clip"), self.node("video"), kind="video"), "ppt_slide_video_start", slide=1, start="automatic")
        )


class MediaFileLinkTests(MediaAnimationCase):
    def test_a_media_file_is_reached_through_its_link(self) -> None:
        embedded = picture("clip", body='<a:audioFile r:embed="rId2"/>')
        linked = sound("clip")
        extension = (
            '<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">'
            '<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId3"/>'
            "</p:ext></p:extLst>"
        )
        powerpoint = picture("Audio 1", body=f'<a:audioFile r:link="rId2"/>{extension}')
        rels = relationship("rId2", AUDIO_TYPE, "../media/media1.mp3") + relationship(
            "rId3", "http://schemas.microsoft.com/office/2007/relationships/media", "../media/media2.mp3"
        )
        doc = self.presentation(
            [tree(embedded), tree(linked), tree(powerpoint), tree(sound("clip", link="rId9"))],
            slide_rels=[rels] * 4,
            media={"media1.mp3": b"link bytes", "media2.mp3": b"embedded bytes"},
        )
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", None, slide=1))
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", None, slide=2))
        self.assertFalse(self.check(doc, "ppt_slide_uses_audio", None, slide=4))
        shipped = self.question_file("theme.mp3", b"embedded bytes")
        self.assertTrue(self.check(doc, "ppt_slide_uses_audio", shipped, slide=3, source_file="theme.mp3"))
        movie_embed = picture("clip", body='<a:videoFile r:embed="rId2"/>')
        video = self.presentation(
            [tree(movie_embed), tree(movie("clip"))],
            slide_rels=[relationship("rId2", VIDEO_TYPE, "../media/media1.mp4")] * 2,
            media={"media1.mp4": b"frames"},
        )
        self.assertFalse(self.check(video, "ppt_slide_uses_video", None, slide=1))
        self.assertTrue(self.check(video, "ppt_slide_uses_video", None, slide=2))


class MediaKindTests(MediaAnimationCase):
    def test_the_declared_type_of_what_the_link_reaches_tells_a_sound_from_a_movie(self) -> None:
        # python-pptx inserts a sound only as a movie: an a:videoFile linking a part
        # declared audio/wav, which plays as a sound and LibreOffice saves as an a:audioFile.
        rels = (
            relationship("rId2", VIDEO_TYPE, "../media/media1.wav")
            + relationship("rId3", VIDEO_TYPE, "../media/media2.mp4")
            + relationship("rId4", AUDIO_TYPE, "../media/media3.bin")
        )
        doc = self.presentation(
            [tree(movie("clip")), tree(sound("clip", link="rId3")), tree(movie("clip", link="rId4")), tree(sound("clip"))],
            slide_rels=[rels] * 4,
            media={"media1.wav": b"RIFF", "media2.mp4": b"frames", "media3.bin": b"bytes"},
            content_types=(
                '<Override PartName="/ppt/media/media1.wav" ContentType="audio/wav"/>'
                '<Default Extension="mp4" ContentType="video/mp4"/>'
            ),
        )

        def kinds(slide: int) -> tuple[str, str]:
            media = ppt_shape_tree(doc, slide).find(f"{{{P}}}pic")
            return ppt_media_kind(media), ppt_media_kind(media, doc=doc, part_path=doc.ppt_slide_path(slide))

        self.assertEqual(kinds(1), ("video", "audio"))
        self.assertEqual(kinds(2), ("audio", "video"))
        # A part declared neither is what the element names.
        self.assertEqual(kinds(3), ("video", "video"))
        self.assertEqual(kinds(4), ("audio", "audio"))


class PictureFilledShapeTests(MediaAnimationCase):
    """LibreOffice writes a picture cropped to a preset shape as a picture-filled ``p:sp``."""

    def filled(
        self,
        name: str,
        geometry: str,
        *,
        identifier: str = "84",
        text: str = "",
        fill_mode: str = "<a:stretch/>",
        effects: str = "",
    ) -> str:
        body = f"<p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody>" if text else ""
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{name}" descr="{name} portrait"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform()}<a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>'
            f'<a:blipFill rotWithShape="0"><a:blip r:embed="rId1"/><a:srcRect/>{fill_mode}</a:blipFill>{effects}</p:spPr>'
            f"{body}</p:sp>"
        )

    def test_a_picture_filled_shape_is_a_picture(self) -> None:
        shadow = '<a:effectLst><a:outerShdw blurRad="63360" dist="25560" dir="5400000"/></a:effectLst>'
        rect = picture("Jonah", properties=transform() + '<a:prstGeom prst="rect"/>')
        doc = self.presentation(
            [tree(rect + self.filled("Picture 9", "ellipse", effects=shadow)), tree(self.filled("b", "hexagon"))]
        )
        self.assertTrue(self.check(doc, "ppt_picture_geometry", None, slide=1, picture_index=2, expected_geometry="ellipse"))
        self.assertTrue(self.check(doc, "ppt_picture_effect", None, slide=1, picture_index=2, effect_kind="shadow"))
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", slide=1, expected_count=2))

    def test_a_text_box_or_a_texture_is_not_a_picture(self) -> None:
        doc = self.presentation(
            [
                tree(
                    self.filled("caption", "rect", text="说明文字")
                    + self.filled("paper", "rect", identifier="85", fill_mode='<a:tile tx="0" ty="0" sx="100000" sy="100000"/>')
                )
            ]
        )
        self.assertTrue(self.check(doc, "ppt_slide_picture_count", self.unchanged(doc), slide=1, expected_count=0))


class GraphicBuildWithoutListTests(MediaAnimationCase):
    def timing(self, effects: str, builds: str = "") -> str:
        build_list = f"<p:bldLst>{builds}</p:bldLst>" if builds else ""
        return f"<p:timing><p:tnLst>{effects}</p:tnLst>{build_list}</p:timing>"

    def test_a_chart_animated_as_one_object_counts_without_a_build_list(self) -> None:
        doc = self.presentation([tree(graphic_frame("219")) + self.timing(effect_node(fade("219")))])
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))

    def test_a_group_of_shapes_is_no_chart_or_diagram(self) -> None:
        group = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="33" name="comparison diagram"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:grpSp>'
        builds = '<p:bldGraphic spid="33" grpId="0"><p:bldAsOne/></p:bldGraphic>'
        doc = self.presentation([tree(group) + self.timing(effect_node(fade("33")), builds)])
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", self.unchanged(doc), slide=1, expected_count=0))

    def test_a_piece_has_to_be_a_chart_or_diagram_element(self) -> None:
        invented = '<p:spTgt spid="16"><p:graphicEl><p:chartEl><p:bldStep val="series"/></p:chartEl></p:graphicEl></p:spTgt>'
        doc = self.presentation([tree(graphic_frame("16")) + self.timing(effect_node(fade("16", target=invented)))])
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", self.unchanged(doc), slide=1, expected_count=0))
        series = '<p:spTgt spid="16"><p:graphicEl><a:chart seriesIdx="0" categoryIdx="-3" bldStep="series"/></p:graphicEl></p:spTgt>'
        by_series = self.presentation([tree(graphic_frame("16")) + self.timing(effect_node(fade("16", target=series)))])
        self.assertTrue(self.check(by_series, "ppt_slide_graphic_build", slide=1, build_type="series"))
        self.assertTrue(self.check(by_series, "ppt_slide_graphic_build_count", slide=1, expected_count=1))

    def test_a_build_entry_stating_no_build_is_ignored(self) -> None:
        dgm = '<p:spTgt spid="12"><p:graphicEl><a:dgm id="{A}"/></p:graphicEl></p:spTgt>'
        builds = '<p:bldGraphic spid="12" grpId="0" build="lvlAtOnce"/>'
        doc = self.presentation([tree(graphic_frame("12", "diagram")) + self.timing(effect_node(fade("12", target=dgm)), builds)])
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="lvlAtOnce"))
        # Its pieces animate one by one, so the diagram does not build all at once either.
        self.assertFalse(self.check(doc, "ppt_slide_graphic_build", slide=1, build_type="allAtOnce"))
        self.assertTrue(self.check(doc, "ppt_slide_graphic_build_count", slide=1, expected_count=1))

    def test_a_build_type_that_names_no_build_fails_both_ways(self) -> None:
        dgm = '<p:spTgt spid="12"><p:graphicEl><a:dgm id="{A}"/></p:graphicEl></p:spTgt>'
        builds = '<p:bldGraphic spid="12" grpId="0"><p:bldSub><a:bldDgm bld="one"/></p:bldSub></p:bldGraphic>'
        timing = self.timing(effect_node(fade("12", target=dgm)), builds)
        doc = self.presentation([tree(graphic_frame("12", "diagram")) + timing])

        def builds_as(build_type: str, expected: bool = True) -> bool:
            return self.check(
                doc, "ppt_slide_graphic_build", self.unchanged(doc), slide=1, build_type=build_type,
                expected_present=expected,
            )

        self.assertTrue(builds_as("one"))
        self.assertFalse(builds_as("one", False))
        self.assertTrue(builds_as("allAtOnce", False))
        # A word no schema gives a build is not a build the slide leaves out.
        for unreadable in ("oneByOne", "byLevel", "whole", "One", ""):
            with self.subTest(build_type=unreadable):
                self.assertFalse(builds_as(unreadable))
                self.assertFalse(builds_as(unreadable, False))


A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
IMAGE_PROPERTIES = "{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"


def image_effects(*effects: str) -> str:
    """The image-properties extension PowerPoint 2010 writes a picture's corrections in."""
    layers = "".join(f"<a14:imgEffect>{effect}</a14:imgEffect>" for effect in effects)
    return (
        f'<a:extLst><a:ext uri="{IMAGE_PROPERTIES}"><a14:imgProps xmlns:a14="{A14}">'
        f'<a14:imgLayer r:embed="rId1">{layers}</a14:imgLayer></a14:imgProps></a:ext></a:extLst>'
    )


class PictureColorTests(MediaAnimationCase):
    def deck(self, *blips: str) -> OpenXmlPackage:
        return self.presentation(
            [tree("".join(picture(f"Picture {index}", blip=blip) for index, blip in enumerate(blips, start=1)))],
            slide_rels=[relationship("rId1", IMAGE_TYPE, "../media/image1.png")],
            media={"image1.png": b"png"},
        )

    def adjusted(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_picture_adjustment", self.unchanged(doc), slide=1, **params)

    def test_transparency_is_the_opacity_the_blip_leaves(self) -> None:
        doc = self.deck('<a:alphaModFix amt="65000"/>', "")
        rule = "ppt_picture_transparency"
        self.assertTrue(self.check(doc, rule, None, slide=1, picture_index=1, expected_percent=35))
        self.assertFalse(self.check(doc, rule, None, slide=1, picture_index=1, expected_percent=65))
        # A picture stating no alpha is opaque.
        self.assertTrue(self.check(doc, rule, self.unchanged(doc), slide=1, picture_index=2, expected_percent=0))
        self.assertFalse(self.check(doc, rule, None, slide=1, picture_index=3, expected_percent=0))
        spec = next(spec for spec in media_animation.RULE_SPECS if spec.name == rule)
        missing = RuleDefinition(rule, {"slide": 1, "picture_index": 3}, id="t", error_message="t")
        self.assertFalse(spec.target(doc, missing))

    def test_transparency_without_an_index_holds_for_every_picture(self) -> None:
        rule = "ppt_picture_transparency"
        seed = self.deck('<a:alphaModFix amt="60000"/>')
        self.assertFalse(self.check(seed, rule, None, slide=1, expected_percent=0))
        self.assertTrue(self.check(seed, rule, None, slide=1, expected_percent=40))
        # An opaque picture added beside the transparent one does not make the slide's picture opaque.
        added = self.deck('<a:alphaModFix amt="60000"/>', "")
        self.assertFalse(self.check(added, rule, None, slide=1, expected_percent=0))
        self.assertFalse(self.check(added, rule, None, slide=1, expected_percent=40))
        self.assertTrue(self.check(added, rule, None, slide=1, picture_index=1, expected_percent=40))
        # Making the picture opaque is the edit that is rewarded.
        self.assertTrue(self.check(self.deck(""), rule, SeedContext(seed), slide=1, expected_percent=0))
        stated = self.deck('<a:alphaModFix amt="100000"/>')
        self.assertTrue(self.check(stated, rule, SeedContext(seed), slide=1, expected_percent=0))

    def test_greyscale_and_recolouring_accept_each_encoding(self) -> None:
        doc = self.deck(
            "<a:grayscl/>",
            image_effects('<a14:saturation sat="0"/>'),
            '<a:duotone><a:prstClr val="black"/><a:srgbClr val="FF0000"/></a:duotone>',
            '<a:biLevel thresh="50000"/>',
        )
        self.assertTrue(self.adjusted(doc, picture_index=1, adjustment="grayscale"))
        self.assertTrue(self.adjusted(doc, picture_index=2, adjustment="grayscale"))
        self.assertTrue(self.adjusted(doc, picture_index=3, adjustment="recolor"))
        self.assertFalse(self.adjusted(doc, picture_index=3, adjustment="grayscale"))
        # Black and white is a recolouring, not greyscale.
        self.assertTrue(self.adjusted(doc, picture_index=4, adjustment="grayscale", expected_present=False))
        self.assertTrue(self.adjusted(doc, picture_index=4, adjustment="recolor"))
        self.assertFalse(self.adjusted(doc, picture_index=4, adjustment="recolor", expected_present=False))
        # "Not greyscale" has to hold for every picture on the slide.
        self.assertFalse(self.adjusted(doc, adjustment="grayscale", expected_present=False))
        self.assertTrue(self.adjusted(doc, adjustment="grayscale"))

    def test_corrections_are_read_from_either_element(self) -> None:
        doc = self.deck(
            image_effects('<a14:brightnessContrast bright="20000" contrast="-40000"/>'),
            '<a:lum bright="20000" contrast="-40000"/>',
            "",
        )
        for index in (1, 2):
            with self.subTest(picture=index):
                self.assertTrue(self.adjusted(doc, picture_index=index, adjustment="brightness", expected_percent=20))
                self.assertTrue(self.adjusted(doc, picture_index=index, adjustment="contrast", expected_percent=-40))
                self.assertFalse(self.adjusted(doc, picture_index=index, adjustment="brightness", expected_percent=40))
        self.assertTrue(self.adjusted(doc, picture_index=3, adjustment="brightness", expected_percent=0))
        self.assertTrue(self.adjusted(doc, picture_index=3, adjustment="brightness", expected_present=False))
        self.assertTrue(self.adjusted(doc, picture_index=1, adjustment="contrast"))
        self.assertFalse(self.adjusted(doc, picture_index=1, adjustment="grayscale", expected_percent=10))

    def test_a_removed_background_is_the_extensions_background_removal(self) -> None:
        removal = '<a14:backgroundRemoval t="0" b="100000" l="0" r="100000"/>'
        misplaced = (
            '<a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000000}">'
            f'<a14:imgProps xmlns:a14="{A14}"><a14:imgLayer><a14:imgEffect>{removal}</a14:imgEffect>'
            "</a14:imgLayer></a14:imgProps></a:ext></a:extLst>"
        )
        doc = self.deck(image_effects(removal), misplaced)
        self.assertTrue(self.adjusted(doc, picture_index=1, adjustment="background_removal"))
        self.assertFalse(self.adjusted(doc, picture_index=2, adjustment="background_removal"))
        self.assertTrue(self.adjusted(doc, picture_index=2, adjustment="background_removal", expected_present=False))


class DeletedPictureTests(MediaAnimationCase):
    """Asking for what an untouched picture shows is not met by deleting the picture."""

    CASES = {
        "ppt_picture_adjustment": {"adjustment": "grayscale", "expected_present": False},
        "ppt_picture_transparency": {"expected_percent": 0},
        "ppt_picture_crop": {"side": "left", "expected_percent": 0},
        "ppt_picture_rotation": {"expected_degrees": 0},
    }

    def pictures(self, *, first: bool = True, formatted: bool = True, x: int = 2 * CM, behind: str = "") -> str:
        """Two pictures of different images: the first greyscale, 35% transparent, turned 20 degrees
        and cropped 10% on the left while ``formatted``, drawn at ``x``, and deleted unless ``first``;
        the second plain; ``behind`` drawn before them."""
        pictures = drawn_picture("Second", "second", properties=transform(x=12 * CM, cx=3 * CM, cy=3 * CM))
        if first:
            drawn = drawn_picture(
                "First",
                "first",
                blip='<a:alphaModFix amt="65000"/><a:grayscl/>' if formatted else "",
                properties=transform(x=x, cx=6 * CM, cy=3 * CM, rotation="1200000" if formatted else ""),
            )
            if formatted:
                drawn = drawn.replace("</a:blip><a:stretch/>", '</a:blip><a:srcRect l="10000"/><a:stretch/>')
            pictures = drawn + pictures
        return behind + pictures

    def deck(self, *, media: dict[str, bytes] | None = None, **kwargs: object) -> OpenXmlPackage:
        """A slide of :meth:`pictures`."""
        return self.presentation(
            [tree(self.pictures(**kwargs))],
            slide_rels=[image_relationships("first", "second", "other")],
            media=media or {"first.png": b"first-bytes", "second.png": b"second-bytes", "other.png": b"other-bytes"},
        )

    def untouched(self, submission: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> dict[str, bool]:
        """What each picture-reset negation answers about picture 1 of slide 1, or of ``params``."""
        return {
            name: self.check(submission, name, SeedContext(seed), **{"slide": 1, "picture_index": 1, **case, **params})
            for name, case in self.CASES.items()
        }

    def test_a_copy_put_behind_the_picture_does_not_stand_for_it(self) -> None:
        seed = self.deck()
        # An upright, uncropped copy of the image put behind the untouched picture becomes picture 1,
        # and the picture the task meant is still drawn over it, turned, cropped, faded and grey.
        copy = drawn_picture("Copy", "first", properties=transform(x=3 * CM, cx=4 * CM, cy=2 * CM))
        for name, answer in self.untouched(self.deck(behind=copy), seed).items():
            with self.subTest(name=name, copy="same image"):
                self.assertFalse(answer)
        # Even reset, the picture is no longer told from the copy of it.
        for name, answer in self.untouched(self.deck(behind=copy, formatted=False), seed).items():
            with self.subTest(name=name, copy="beside the reset picture"):
                self.assertFalse(answer)
        # A picture of another image put behind it is picture 1 and is not the seed's picture 1.
        other = drawn_picture("Other", "other", properties=transform(x=3 * CM, cx=4 * CM, cy=2 * CM))
        for name, answer in self.untouched(self.deck(behind=other, formatted=False), seed).items():
            with self.subTest(name=name, copy="another image"):
                self.assertFalse(answer)
                self.assertTrue(self.untouched(self.deck(formatted=False), seed)[name])

    def test_a_reset_naming_no_picture_holds_for_every_picture(self) -> None:
        seed = self.deck()
        other = drawn_picture("Other", "other", properties=transform(x=20 * CM, cx=3 * CM, cy=3 * CM))
        for name in ("ppt_picture_crop", "ppt_picture_rotation"):
            with self.subTest(name=name):
                # The plain second picture beside the turned, cropped first does not make the slide's pictures
                # untouched, and neither does a plain picture added beside it.
                self.assertFalse(self.untouched(seed, seed, picture_index=None)[name])
                self.assertFalse(self.untouched(self.deck(behind=other), seed, picture_index=None)[name])
                self.assertTrue(self.untouched(self.deck(formatted=False), seed, picture_index=None)[name])
                self.assertTrue(
                    self.untouched(self.deck(formatted=False, behind=other), seed, picture_index=None)[name]
                )
        # Asking for the crop or the turn itself, one picture showing it is enough.
        self.assertTrue(self.check(seed, "ppt_picture_crop", slide=1, side="left", expected_percent=10))
        self.assertTrue(self.check(seed, "ppt_picture_rotation", slide=1, expected_degrees=20))

    def test_a_picture_moved_and_reset_is_the_picture_left_untouched(self) -> None:
        seed = self.deck()
        moved = self.deck(formatted=False, x=20 * CM)
        for name, answer in self.untouched(moved, seed).items():
            with self.subTest(name=name):
                self.assertTrue(answer)
        # Moved and still formatted, it still answers what it shows.
        for name, answer in self.untouched(self.deck(x=20 * CM), seed).items():
            with self.subTest(name=name, formatted=True):
                self.assertFalse(answer)

    @unittest.skipIf(ooxml.PillowImage is None, "decoding an image needs Pillow")
    def test_a_picture_saved_in_another_encoding_is_still_the_picture(self) -> None:
        from PIL import Image

        def encoded(kind: str, colour: tuple[int, int, int]) -> bytes:
            buffer = io.BytesIO()
            Image.new("RGB", (4, 3), colour).save(buffer, kind)
            return buffer.getvalue()

        def media(kind: str, first: tuple[int, int, int]) -> dict[str, bytes]:
            return {"first.png": encoded(kind, first), "second.png": encoded(kind, (20, 20, 200)), "other.png": b"x"}

        seed = self.deck(media=media("BMP", (200, 20, 20)))
        # LibreOffice saves a BMP picture as a PNG of the same pixels.
        for name, answer in self.untouched(self.deck(formatted=False, media=media("PNG", (200, 20, 20))), seed).items():
            with self.subTest(name=name):
                self.assertTrue(answer)
        # A PNG of other pixels is another picture.
        for name, answer in self.untouched(self.deck(formatted=False, media=media("PNG", (20, 200, 20))), seed).items():
            with self.subTest(name=name, pixels="other"):
                self.assertFalse(answer)

    def test_a_correction_reset_naming_no_picture_holds_for_every_picture(self) -> None:
        lum = '<a:lum bright="30000" contrast="20000"/>'

        def deck(first: str, *, added: bool = False) -> OpenXmlPackage:
            pictures = drawn_picture("First", "first", blip=first, properties=transform(x=2 * CM))
            pictures += drawn_picture("Second", "second", properties=transform(x=12 * CM))
            if added:
                pictures += drawn_picture("Other", "other", properties=transform(x=20 * CM))
            return self.presentation(
                [tree(pictures)],
                slide_rels=[image_relationships("first", "second", "other")],
                media={"first.png": b"first-bytes", "second.png": b"second-bytes", "other.png": b"other-bytes"},
            )

        seed = deck(lum)
        context = SeedContext(seed)
        for adjustment in ("brightness", "contrast"):
            with self.subTest(adjustment=adjustment):
                asked = {"slide": 1, "adjustment": adjustment, "expected_percent": 0}
                # The plain second picture beside the brightened first, or a plain one added, is not "0%".
                self.assertFalse(self.check(seed, "ppt_picture_adjustment", context, **asked))
                self.assertFalse(self.check(deck(lum, added=True), "ppt_picture_adjustment", context, **asked))
                self.assertTrue(self.check(deck(""), "ppt_picture_adjustment", context, **asked))
                self.assertTrue(self.check(deck("", added=True), "ppt_picture_adjustment", context, **asked))
                # Asking for a correction, the one picture showing it is enough.
                moved = {**asked, "expected_percent": 30 if adjustment == "brightness" else 20}
                self.assertTrue(self.check(seed, "ppt_picture_adjustment", context, **moved))

    def test_copies_of_one_image_are_told_apart_by_where_they_are_drawn(self) -> None:
        def deck(order: tuple[str, str], *, turned: bool = True) -> OpenXmlPackage:
            places = {
                "left": transform(x=1 * CM, cx=4 * CM, cy=3 * CM),
                "right": transform(x=13 * CM, cx=4 * CM, cy=3 * CM, rotation="900000" if turned else ""),
            }
            return self.presentation(
                [tree("".join(drawn_picture(side, "first", properties=places[side]) for side in order))],
                slide_rels=[image_relationships("first")],
                media={"first.png": b"first-bytes"},
            )

        seed = deck(("left", "right"))
        context = SeedContext(seed)
        asked = {"slide": 1, "picture_index": 2, "expected_degrees": 0}
        self.assertFalse(self.check(seed, "ppt_picture_rotation", context, **asked))
        self.assertTrue(self.check(deck(("left", "right"), turned=False), "ppt_picture_rotation", context, **asked))
        # Sending the turned copy behind the upright one changes their order, not which copy is which.
        self.assertFalse(self.check(deck(("right", "left")), "ppt_picture_rotation", context, **asked))
        # Moved a little, each copy is still the one nearest where it was.
        nudged = self.presentation(
            [
                tree(
                    drawn_picture("left", "first", properties=transform(x=2 * CM, cx=4 * CM, cy=3 * CM))
                    + drawn_picture("right", "first", properties=transform(x=12 * CM, cx=4 * CM, cy=3 * CM))
                )
            ],
            slide_rels=[image_relationships("first")],
            media={"first.png": b"first-bytes"},
        )
        self.assertTrue(self.check(nudged, "ppt_picture_rotation", context, **asked))

    def test_a_linked_picture_embedded_on_saving_is_still_the_picture(self) -> None:
        (self.root / "photo.png").write_bytes(b"photo-bytes")
        linked = (
            f'<Relationship Id="rId_first" Type="{IMAGE_TYPE}" Target="photo.png" TargetMode="External"/>'
            + relationship("rId_second", IMAGE_TYPE, "../media/second.png")
        )
        turned = transform(x=2 * CM, cx=6 * CM, cy=3 * CM, rotation="600000")
        pictures = drawn_picture("First", "first", properties=turned).replace("r:embed=", "r:link=")
        pictures += drawn_picture("Second", "second", properties=transform(x=12 * CM))
        seed = self.presentation([tree(pictures)], slide_rels=[linked], media={"second.png": b"second-bytes"})

        def embedded(first: bytes) -> OpenXmlPackage:
            pictures = drawn_picture("First", "first", properties=transform(x=2 * CM, cx=6 * CM, cy=3 * CM))
            pictures += drawn_picture("Second", "second", properties=transform(x=12 * CM))
            return self.presentation(
                [tree(pictures)],
                slide_rels=[image_relationships("first", "second")],
                media={"first.png": first, "second.png": b"second-bytes"},
            )

        asked = {"slide": 1, "picture_index": 1, "expected_degrees": 0}
        self.assertFalse(self.check(seed, "ppt_picture_rotation", SeedContext(seed), **asked))
        # LibreOffice embeds the linked file when it saves: the image part holds the file's bytes.
        self.assertTrue(self.check(embedded(b"photo-bytes"), "ppt_picture_rotation", SeedContext(seed), **asked))
        self.assertFalse(self.check(embedded(b"other-bytes"), "ppt_picture_rotation", SeedContext(seed), **asked))

    def test_a_slide_added_before_the_pictures_moves_them_on(self) -> None:
        seed = self.deck()
        title = tree(shape("Site photos"))
        added = self.presentation(
            [title, tree(self.pictures(formatted=False))],
            slide_rels=["", image_relationships("first", "second")],
            media={"first.png": b"first-bytes", "second.png": b"second-bytes"},
        )
        for name in self.CASES:
            with self.subTest(name=name):
                self.assertTrue(self.untouched(added, seed, slide=2)[name])
                self.assertFalse(self.untouched(added, seed, slide=1)[name])
        # A slide the task added holds no picture of the seed, and its pictures are read as they are.
        copied = self.presentation(
            [tree(self.pictures()), tree(self.pictures(formatted=False))],
            slide_rels=[image_relationships("first", "second")] * 2,
            media={"first.png": b"first-bytes", "second.png": b"second-bytes"},
        )
        for name in self.CASES:
            with self.subTest(name=name, copied=True):
                self.assertTrue(self.untouched(copied, seed, slide=2)[name])
                self.assertFalse(self.untouched(copied, seed, slide=1)[name])

    def test_a_deleted_picture_is_not_one_left_untouched(self) -> None:
        seed = self.deck()
        cases = self.CASES
        for submission, untouched in ((seed, False), (self.deck(first=False), False), (self.deck(formatted=False), True)):
            for name, params in cases.items():
                with self.subTest(name=name, untouched=untouched):
                    self.assertIs(
                        self.check(submission, name, SeedContext(seed), slide=1, picture_index=1, **params), untouched
                    )
        # A rule naming no picture asks it of the seed's pictures, the deleted one too.
        for name in ("ppt_picture_adjustment", "ppt_picture_transparency"):
            with self.subTest(name=name):
                self.assertFalse(self.check(self.deck(first=False), name, SeedContext(seed), slide=1, **cases[name]))
                self.assertTrue(self.check(self.deck(formatted=False), name, SeedContext(seed), slide=1, **cases[name]))
        # The asked property itself still reads off the picture.
        self.assertTrue(
            self.check(seed, "ppt_picture_transparency", SeedContext(seed), slide=1, picture_index=1, expected_percent=35)
        )


class MasterPictureTests(MediaAnimationCase):
    MASTER = tree(picture("Logo")) + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'

    def deck(self, *, master: str = MASTER, layout_attributes: str = "",
             slide_attributes: list[str] | None = None) -> OpenXmlPackage:
        return self.presentation(
            [tree(""), tree("")],
            layout=tree(""),
            master=master,
            layout_attributes=layout_attributes,
            slide_attributes=slide_attributes,
            layout_rels="",
        )

    def shown(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_master_picture_shown", None, **params)

    def test_a_master_logo_shows_on_every_slide_until_hidden(self) -> None:
        doc = self.deck()
        self.assertTrue(self.shown(doc))
        self.assertFalse(self.shown(doc, expected_shown=False))
        hidden_on_one = self.deck(slide_attributes=[' showMasterSp="0"', ""])
        self.assertTrue(self.shown(hidden_on_one, slide=1, expected_shown=False))
        self.assertTrue(self.shown(hidden_on_one, slide=2))
        self.assertFalse(self.shown(hidden_on_one))
        hidden_by_layout = self.deck(layout_attributes=' showMasterSp="0"')
        self.assertTrue(self.shown(hidden_by_layout, expected_shown=False))

    def test_deleting_the_logo_from_the_master_hides_it(self) -> None:
        seed = self.deck()
        removed = self.deck(master=tree("") + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>')
        rule = "ppt_master_picture_shown"
        self.assertTrue(self.check(removed, rule, SeedContext(seed), expected_shown=False))
        self.assertTrue(self.check(removed, rule, SeedContext(seed), slide=2, expected_shown=False))
        self.assertFalse(self.check(removed, rule, SeedContext(seed)))
        # The seed itself still shows the logo, and without the seed the removal cannot be told.
        self.assertFalse(self.check(seed, rule, SeedContext(seed), expected_shown=False))
        self.assertFalse(self.check(removed, rule, SeedContext(None), expected_shown=False))
        # A seed whose master had no picture either says nothing was taken off.
        self.assertFalse(self.check(removed, rule, SeedContext(removed), expected_shown=False))
        spec = next(spec for spec in media_animation.RULE_SPECS if spec.name == rule)
        self.assertEqual(spec.adapter.value, "rule_context")

    def test_a_logo_moved_onto_the_layout_or_grouped_is_still_shown(self) -> None:
        logo_rels = relationship("rId1", IMAGE_TYPE, "../media/image1.png")
        clr_map = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'

        def deck(master: str, layout: str = tree(""), layout_attributes: str = "") -> OpenXmlPackage:
            return self.presentation(
                [tree(""), tree("")], layout=layout, master=master + clr_map, master_rels=logo_rels,
                layout_rels=logo_rels, layout_attributes=layout_attributes, media={"image1.png": b"logo"},
            )

        seed = deck(tree(picture("Logo")))
        rule = "ppt_master_picture_shown"
        moved = deck(tree(""), layout=tree(picture("Logo")))
        self.assertFalse(self.check(moved, rule, SeedContext(seed), expected_shown=False))
        self.assertTrue(self.check(moved, rule, SeedContext(seed)))
        grouped = deck(tree(f"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>{picture('Logo')}</p:grpSp>"))
        self.assertFalse(self.check(grouped, rule, SeedContext(seed), expected_shown=False))
        self.assertTrue(self.check(grouped, rule, SeedContext(seed)))
        hidden = deck(tree(picture("Logo")), layout_attributes=' showMasterSp="0"')
        self.assertTrue(self.check(hidden, rule, SeedContext(seed), expected_shown=False))

    def test_a_master_without_a_picture_answers_neither(self) -> None:
        doc = self.deck(master=tree(shape("Logo text")))
        self.assertFalse(self.shown(doc))
        self.assertFalse(self.shown(doc, expected_shown=False))
        spec = next(spec for spec in media_animation.RULE_SPECS if spec.name == "ppt_master_picture_shown")
        rule = RuleDefinition("r", {"expected_shown": False}, id="t", error_message="t")
        self.assertFalse(spec.target(doc, rule))
        self.assertTrue(spec.target(doc, RuleDefinition("r", {}, id="t", error_message="t")))


class MediaPlaybackTests(MediaAnimationCase):
    def deck(self, node: str, *, slides: int = 1, media: str = "sound") -> OpenXmlPackage:
        body = sound("配乐") if media == "sound" else movie("片头")
        timing = f"<p:timing><p:tnLst>{node}</p:tnLst></p:timing>"
        return self.presentation(
            [tree(body) + timing] + [tree("")] * (slides - 1),
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp3")],
            media={"media1.mp3": b"tune"},
        )

    @staticmethod
    def node(kind: str = "audio", *, media: str = "", common: str = "") -> str:
        return (
            f"<p:{kind}><p:cMediaNode{media}><p:cTn{common}>"
            '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'</p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:{kind}>'
        )

    @staticmethod
    def clicked(node: str) -> str:
        """A media node that waits for a click: an indefinite delay, not only a ``clickEffect`` label."""
        return node.replace('<p:cond delay="0"/>', '<p:cond delay="indefinite"/>', 1)

    def test_a_click_label_on_a_node_beginning_by_itself_is_no_click(self) -> None:
        labelled = self.node(common=' nodeType="clickEffect"')
        doc = self.pair(labelled, labelled)
        self.assertFalse(self.check(doc, "ppt_slide_audio_start", None, slide=1, start="on_click"))
        self.assertTrue(self.check(doc, "ppt_slide_audio_start", None, slide=1, start="automatic"))

    def pair(self, first: str, second: str, *, media: str = "sound") -> OpenXmlPackage:
        """A slide timing two sounds, or two movies: shape 2 by ``first`` and shape 3 by ``second``."""
        build = sound if media == "sound" else movie
        body = build("配乐") + build("旁白").replace('id="2"', 'id="3"', 1)
        second = second.replace('spid="2"', 'spid="3"')
        timing = f"<p:timing><p:tnLst>{first}{second}</p:tnLst></p:timing>"
        return self.presentation(
            [tree(body) + timing, tree("")],
            slide_rels=[relationship("rId2", AUDIO_TYPE, "../media/media1.mp3")],
            media={"media1.mp3": b"tune"},
        )

    def test_a_second_media_set_the_asked_way_does_not_stand_for_the_first(self) -> None:
        cases = [
            ("ppt_slide_audio_start", {"start": "on_click"}, self.clicked(self.node(common=' nodeType="clickEffect"')), "sound"),
            ("ppt_slide_video_start", {"start": "on_click"}, self.clicked(self.node("video", common=' nodeType="clickEffect"')), "movie"),
        ]
        for rule, params, asked, media in cases:
            kind = "video" if media == "movie" else "audio"
            unchanged = self.node(kind, media=' vol="80000"')
            with self.subTest(rule=rule):
                self.assertTrue(self.check(self.pair(asked, asked, media=media), rule, None, slide=1, **params))
                self.assertFalse(self.check(self.pair(unchanged, asked, media=media), rule, None, slide=1, **params))


MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def alternate(choice: str, fallback: str, *, requires: str = "p14", namespace: str = P14) -> str:
    """``mc:AlternateContent`` as PowerPoint writes it: a choice requiring a namespace, and a fallback."""
    return (
        f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice xmlns:{requires}="{namespace}" Requires="{requires}">'
        f"{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"
    )


class AlternateTimingTests(MediaAnimationCase):
    """PowerPoint writes an effect carrying a ``p14`` attribute, such as Bounce, in both branches."""

    def deck(self, timing: str, body: str = "") -> OpenXmlPackage:
        body = body or shape("Alpha", identifier="10") + shape("Beta", identifier="11")
        return self.presentation([tree(body) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"])

    def bounce(self, shape_id: str, extension: str = "") -> str:
        attributes = f'presetID="26" presetClass="entr" nodeType="clickEffect"{extension}'
        return effect_node(fade(shape_id, duration="1822"), attributes=attributes)

    def test_an_effect_written_in_both_branches_plays_once(self) -> None:
        both = alternate(self.bounce("10", ' p14:presetBounceEnd="40000"'), self.bounce("10"))
        doc = self.deck(main_sequence(click_group(both), click_group(effect_node(fade("11")))))
        self.assertTrue(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=2))
        self.assertFalse(self.check(doc, "ppt_slide_animation_count", slide=1, expected_count=3))
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Alpha", "Beta"]))
        self.assertTrue(self.check(doc, "ppt_shape_animation_duration", slide=1, shape_text="Alpha", expected_milliseconds=1822))

    def test_only_the_branch_powerpoint_takes_plays(self) -> None:
        unknown = alternate(self.bounce("10"), self.bounce("11"), requires="x", namespace="urn:example:unknown")
        doc = self.deck(main_sequence(click_group(unknown)))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Alpha"))
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Beta"))
        understood = self.deck(main_sequence(click_group(alternate(self.bounce("10"), self.bounce("11")))))
        self.assertTrue(self.check(understood, "ppt_shape_is_animated", slide=1, shape_text="Alpha"))
        self.assertFalse(self.check(understood, "ppt_shape_is_animated", slide=1, shape_text="Beta"))
        self.assertTrue(self.check(understood, "ppt_slide_animation_count", slide=1, expected_count=1))

    def test_the_taken_branch_is_checked_like_any_member(self) -> None:
        misplaced = '<p:cTn dur="500"/>'
        broken = self.deck(main_sequence(click_group(alternate(misplaced, self.bounce("10")))))
        self.assertFalse(self.check(broken, "ppt_slide_timing_present", slide=1))
        passed_over = self.deck(main_sequence(click_group(alternate(self.bounce("10"), misplaced))))
        self.assertTrue(self.check(passed_over, "ppt_slide_timing_present", slide=1))


class AnimatedShapeSelectionTests(MediaAnimationCase):
    def deck(self, body: str, *shape_ids: str) -> OpenXmlPackage:
        groups = [click_group(effect_node(fade(shape_id))) for shape_id in shape_ids]
        return self.presentation([tree(body) + f"<p:timing><p:tnLst>{main_sequence(*groups)}</p:tnLst></p:timing>"])

    def test_a_movie_is_not_the_picture_an_animation_addresses(self) -> None:
        body = movie("clip.mp4").replace('id="2"', 'id="3"') + picture("photo").replace('id="2"', 'id="4"')
        doc = self.deck(body, "4")
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_kind="picture"))
        both = self.deck(body, "3", "4")
        self.assertTrue(self.check(both, "ppt_slide_animated_shape_count", slide=1, shape_kind="picture", expected_count=1))
        self.assertTrue(self.check(both, "ppt_slide_animated_shape_count", slide=1, expected_count=2))

    def test_a_picture_filled_shape_is_a_picture_and_no_plain_shape(self) -> None:
        cropped = (
            '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Picture 4"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform()}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
            '<a:blipFill><a:blip r:embed="rId1"/><a:stretch/></a:blipFill></p:spPr></p:sp>'
        )
        doc = self.deck(cropped, "5")
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_kind="picture"))
        self.assertFalse(self.check(doc, "ppt_shape_is_animated", slide=1, shape_kind="shape"))
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, shape_kind="picture", expected_count=1))
        self.assertTrue(
            self.check(doc, "ppt_slide_animated_shape_count", self.unchanged(doc), slide=1, shape_kind="shape", expected_count=0)
        )

    def test_a_shape_in_the_branch_powerpoint_takes_is_on_the_slide(self) -> None:
        a14 = "http://schemas.microsoft.com/office/drawing/2010/main"
        equation = shape("Formula E=mc2", name="TextBox 6", identifier="7")
        body = shape("Title text", identifier="2") + alternate(equation, equation, requires="a14", namespace=a14)
        doc = self.deck(body, "7", "2")
        self.assertTrue(self.check(doc, "ppt_shape_is_animated", slide=1, shape_text="Formula"))
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, expected_count=2))
        self.assertTrue(self.check(doc, "ppt_animation_order", slide=1, expected_targets=["Formula", "Title text"]))

    def test_counted_text_never_cuts_a_number_short(self) -> None:
        body = shape("Item 1", identifier="10") + shape("Item 10", identifier="11")
        doc = self.deck(body, "10", "11")
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, shape_text="Item 1", expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_animated_shape_count", slide=1, shape_text="Item", expected_count=2))


class BehaviourRunningTimeTests(MediaAnimationCase):
    def deck(self, behaviour: str) -> OpenXmlPackage:
        timing = main_sequence(click_group(effect_node(behaviour, attributes='presetID="26" presetClass="emph"')))
        return self.presentation([tree(shape("Alpha")) + f"<p:timing><p:tnLst>{timing}</p:tnLst></p:timing>"])

    def scale(self, common: str) -> str:
        return (
            f'<p:animScale><p:cBhvr><p:cTn {common}/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cBhvr>'
            '<p:by x="105000" y="105000"/></p:animScale>'
        )

    def test_a_reversed_or_repeated_behaviour_runs_each_play(self) -> None:
        # The Pulse emphasis: a 250 ms scale played forward and back, half a second in both applications.
        pulse = self.deck(self.scale('dur="250" autoRev="1"'))
        for rule in ("ppt_shape_animation_duration", "ppt_slide_animation_duration"):
            with self.subTest(rule=rule):
                self.assertTrue(self.check(pulse, rule, slide=1, shape_text="Alpha", expected_milliseconds=500))
                self.assertFalse(self.check(pulse, rule, slide=1, shape_text="Alpha", expected_milliseconds=250))
        twice = self.deck(self.scale('dur="300" repeatCount="2000"'))
        self.assertTrue(self.check(twice, "ppt_shape_animation_duration", slide=1, shape_text="Alpha", expected_milliseconds=600))
        endless = self.deck(self.scale('dur="300" repeatCount="indefinite"'))
        self.assertFalse(self.check(endless, "ppt_shape_animation_duration", slide=1, shape_text="Alpha", expected_milliseconds=300))

