from __future__ import annotations

import json
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage, UnreadablePart
from officerl_rules.ppt_rules import text_slide
from officerl_rules.ppt_rules.ppt_dom import (
    ppt_link_reaches,
    ppt_matching_slide_position,
    ppt_name_level,
    ppt_rotation_degrees,
    ppt_shape_matches_type,
    ppt_run_with_text,
    ppt_shape_text,
    ppt_shape_tree,
    ppt_slide_root,
    ppt_slide_timing,
    ppt_text_shapes,
)

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
POWERPOINT_2010 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NAMESPACES = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}" xmlns:m="{M}"'
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_TYPE = f"{R}/slide"
LAYOUT_TYPE = f"{R}/slideLayout"
MASTER_TYPE = f"{R}/slideMaster"
THEME_TYPE = f"{R}/theme"
NOTES_TYPE = f"{R}/notesSlide"
COMMENTS_TYPE = f"{R}/comments"
DIAGRAM_DATA_TYPE = f"{R}/diagramData"
HYPERLINK_TYPE = f"{R}/hyperlink"
CUSTOM_XML_TYPE = f"{R}/customXml"
INK_PART = (
    '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML">'
    "<inkml:trace>0 0, 10 10</inkml:trace></inkml:ink>"
)

NUMBER_FIELD = (
    '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
    "<a:rPr/><a:t>&lt;#&gt;</a:t></a:fld>"
)
"""The slide-number field PowerPoint's slide-number placeholders hold."""

SLIDE_WIDTH = 12192000
SLIDE_HEIGHT = 6858000
CM = 360000


def transform(x: int = 0, y: int = 0, cx: int = CM, cy: int = CM) -> str:
    return (
        f'<a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    )


def paragraph(text: str = "", *, properties: str = "") -> str:
    run = f"<a:r><a:rPr/><a:t>{text}</a:t></a:r>" if text else ""
    return f"<a:p>{properties}{run}</a:p>"


def shape(
    text: str = "",
    *,
    name: str = "",
    descr: str = "",
    placeholder: str = "",
    properties: str = "",
    body: str = "",
    body_children: str = "",
    paragraphs: str = "",
    list_style: str = "",
    geometry: str = "",
    identifier: str = "10",
    hyperlink: str = "",
) -> str:
    """One p:sp, the text box every text rule reads.

    ``hyperlink`` is the link element the object itself carries; PowerPoint
    writes it inside the shape's own p:cNvPr rather than beside the geometry.
    """
    geom = f'<a:prstGeom prst="{geometry}"/>' if geometry else ""
    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{identifier}" name="{name}" descr="{descr}">'
        f"{hyperlink}</p:cNvPr>"
        f"<p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr>"
        f"<p:spPr>{properties}{geom}</p:spPr>"
        f"<p:txBody><a:bodyPr {body}>{body_children}</a:bodyPr>{list_style}"
        f"{paragraphs or paragraph(text)}</p:txBody>"
        "</p:sp>"
    )


def picture(name: str = "", *, descr: str = "", properties: str = "") -> str:
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="20" name="{name}" descr="{descr}"/>'
        "<p:cNvPicPr/><p:nvPr/></p:nvPicPr>"
        '<p:blipFill><a:blip r:embed="rIdImage"/><a:stretch/></p:blipFill>'
        f"<p:spPr>{properties or transform()}</p:spPr>"
        "</p:pic>"
    )


def tree(body: str) -> str:
    return f"<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld>"


def relationships(entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{entries}</Relationships>'


def relationship(identifier: str, kind: str, target: str, mode: str = "") -> str:
    external = ' TargetMode="External"' if mode else ""
    return (
        f'<Relationship Id="{identifier}" Type="{kind}" '
        f'Target="{target}"{external}/>'
    )


class SeedContext:
    """The scorer's context as a check that compares with the seed reads it: the seed alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


class TextSlideCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def presentation(
        self,
        slides: list[str],
        *,
        slide_attributes: list[str] | None = None,
        slide_rels: list[str] | None = None,
        layouts: list[str] | None = None,
        master: str = "",
        master_rels: str = "",
        theme: str = "",
        presentation_body: str = "",
        presentation_rels: str = "",
        notes: dict[int, str] | None = None,
        comments: dict[int, str] | None = None,
        comment_authors: str = "",
        notes_masters: dict[int, str] | None = None,
        diagrams: dict[str, str] | None = None,
        parts: dict[str, str] | None = None,
        width: int = SLIDE_WIDTH,
        height: int = SLIDE_HEIGHT,
        presentation_attributes: str = "",
    ) -> OpenXmlPackage:
        """Build a presentation package holding the given slide shape trees.

        ``layouts`` are applied to the slides in order, the last one repeating
        for any slide beyond its length, so one deck can carry a shared header
        on one layout and none on another. ``parts`` are written as given, by
        package path, for a part no other argument builds, and ``master_rels``
        are added to the master's own relationships.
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
        if theme:
            entries += relationship("rIdTheme", THEME_TYPE, "theme/theme1.xml")
        if master:
            entries += relationship(
                "rIdMaster", MASTER_TYPE, "slideMasters/slideMaster1.xml"
            )
        entries += presentation_rels
        if "ppt/presProps.xml" in (parts or {}):
            entries += relationship("rIdProps", f"{R}/presProps", "presProps.xml")
        layouts = layouts or []
        with zipfile.ZipFile(path, "w") as archive:
            master_ids = (
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" '
                'r:id="rIdMaster"/></p:sldMasterIdLst>'
                if master
                else ""
            )
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {NAMESPACES}{presentation_attributes}>{master_ids}"
                f"<p:sldIdLst>{slide_ids}</p:sldIdLst>"
                f'{presentation_body}<p:sldSz cx="{width}" cy="{height}"/>'
                "</p:presentation>",
            )
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships(entries))
            for index, body in enumerate(slides, start=1):
                attributes = ""
                if slide_attributes and index <= len(slide_attributes):
                    attributes = " " + slide_attributes[index - 1]
                archive.writestr(
                    f"ppt/slides/slide{index}.xml",
                    f"<p:sld {NAMESPACES}{attributes}>{body}</p:sld>",
                )
                rels = ""
                if slide_rels and index <= len(slide_rels):
                    rels += slide_rels[index - 1]
                if layouts:
                    number = min(index, len(layouts))
                    rels += relationship(
                        "rIdLayout",
                        LAYOUT_TYPE,
                        f"../slideLayouts/slideLayout{number}.xml",
                    )
                if notes and index in notes:
                    rels += relationship(
                        "rIdNotes", NOTES_TYPE, f"../notesSlides/notesSlide{index}.xml"
                    )
                if comments and index in comments:
                    rels += relationship(
                        "rIdComments", COMMENTS_TYPE, f"../comments/comment{index}.xml"
                    )
                archive.writestr(
                    f"ppt/slides/_rels/slide{index}.xml.rels", relationships(rels)
                )
            for number, layout in enumerate(layouts, start=1):
                archive.writestr(
                    f"ppt/slideLayouts/slideLayout{number}.xml",
                    f"<p:sldLayout {NAMESPACES}>{layout}</p:sldLayout>",
                )
                archive.writestr(
                    f"ppt/slideLayouts/_rels/slideLayout{number}.xml.rels",
                    relationships(
                        relationship(
                            "rIdMaster", MASTER_TYPE, "../slideMasters/slideMaster1.xml"
                        )
                        if master
                        else ""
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
                        (
                            relationship("rIdTheme", THEME_TYPE, "../theme/theme1.xml")
                            if theme
                            else ""
                        )
                        + master_rels
                    ),
                )
            if theme:
                archive.writestr(
                    "ppt/theme/theme1.xml", f"<a:theme {NAMESPACES}>{theme}</a:theme>"
                )
            for number, body in (notes_masters or {}).items():
                archive.writestr(
                    f"ppt/notesMasters/notesMaster{number}.xml",
                    f"<p:notesMaster {NAMESPACES}>{body}</p:notesMaster>",
                )
            for number, body in (notes or {}).items():
                archive.writestr(
                    f"ppt/notesSlides/notesSlide{number}.xml",
                    f"<p:notes {NAMESPACES}>{body}</p:notes>",
                )
            if comment_authors:
                archive.writestr(
                    "ppt/commentAuthors.xml",
                    f"<p:cmAuthorLst {NAMESPACES}>{comment_authors}</p:cmAuthorLst>",
                )
            for number, body in (comments or {}).items():
                archive.writestr(
                    f"ppt/comments/comment{number}.xml",
                    f"<p:cmLst {NAMESPACES}>{body}</p:cmLst>",
                )
            for name, body in (diagrams or {}).items():
                archive.writestr(
                    f"ppt/diagrams/{name}", f"<dgm:dataModel {NAMESPACES} "
                    f'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
                    f"{body}</dgm:dataModel>",
                )
            for name, body in (parts or {}).items():
                archive.writestr(name, body)
        return OpenXmlPackage(path)

    def check(
        self, doc: OpenXmlPackage, name: str, *, seed: OpenXmlPackage | None = None, **params: object
    ) -> bool:
        spec = next(spec for spec in text_slide.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, SeedContext(seed))


class TextContentTests(TextSlideCase):
    def test_slide_text_is_found_across_runs_and_whitespace(self) -> None:
        split = (
            "<a:p><a:r><a:rPr/><a:t>先看</a:t></a:r>"
            "<a:r><a:rPr/><a:t> 结论</a:t></a:r></a:p>"
        )
        doc = self.presentation([tree(shape(paragraphs=split))])
        self.assertTrue(
            self.check(doc, "ppt_shape_text", slide=1, expected_texts=["先看结论"])
        )

    def test_text_absent_from_a_slide_needs_the_slide_kept(self) -> None:
        def deck(*slides: tuple[str, str]) -> OpenXmlPackage:
            return self.presentation(
                [tree(shape(title, identifier="2") + shape(text, identifier="3")) for title, text in slides]
            )

        first, last = ("Slide 1", "Agenda"), ("Slide 3", "Close")
        seed = deck(first, ("Slide 2", "Charge nightly, when time permits."), last)
        rule = {"slide": 2, "expected_texts": ["when time permits"], "relation": "absent"}
        edited = deck(first, ("Slide 2", "Charge nightly."), last)
        self.assertTrue(self.check(edited, "ppt_shape_text", seed=seed, **rule))
        self.assertFalse(self.check(edited, "ppt_shape_text", **rule))
        self.assertFalse(self.check(seed, "ppt_shape_text", seed=seed, **rule))
        # Deleting the slide moves the next one into its position.
        self.assertFalse(self.check(deck(first, last), "ppt_shape_text", seed=seed, **rule))
        # Without a slide the whole deck answers, every seed slide followed: deleting the slide saying
        # the phrase takes it away with everything else, clearing it removes it.
        deck_wide = {"expected_texts": ["when time permits"], "relation": "absent"}
        self.assertFalse(self.check(deck(first, last), "ppt_shape_text", seed=seed, **deck_wide))
        self.assertTrue(self.check(edited, "ppt_shape_text", seed=seed, **deck_wide))
        self.assertTrue(self.check(deck(("Slide 0", "Cover"), first, ("Slide 2", "Charge nightly."), last), "ppt_shape_text", seed=seed, **deck_wide))
        self.assertFalse(self.check(edited, "ppt_shape_text", **deck_wide))
        # A seed slide deleted that never said the phrase took none of it away.
        self.assertTrue(self.check(deck(("Slide 2", "Charge nightly."), last), "ppt_shape_text", seed=seed, **deck_wide))
        self.assertFalse(self.check(deck(first, ("Slide 2", "Charge nightly, when time permits.")), "ppt_shape_text", seed=seed, **deck_wide))
        count = {"expected_text": "when time permits", "expected_count": 0}
        self.assertFalse(self.check(deck(first, last), "ppt_slide_text_count", seed=seed, **count))
        self.assertTrue(self.check(edited, "ppt_slide_text_count", seed=seed, **count))
        self.assertTrue(self.check(deck(("Slide 2", "Charge nightly."), last), "ppt_slide_text_count", seed=seed, **count))

    def test_shape_name_selects_without_reading_the_text(self) -> None:
        doc = self.presentation(
            [tree(shape("旧表述", name="风险处理") + shape("立即隔离", name="备注"))]
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_shape_text",
                slide=1,
                shape_name="风险处理",
                expected_texts=["立即隔离"],
                relation="absent",
                seed=doc,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_shape_text",
                slide=1,
                expected_texts=["立即隔离"],
                relation="absent",
            )
        )

    def test_contains_all_needs_one_shape_holding_every_phrase(self) -> None:
        together = self.presentation([tree(shape("数据先行｜尊重对手"))])
        apart = self.presentation([tree(shape("数据先行") + shape("尊重对手"))])
        for doc, expected in ((together, True), (apart, False)):
            self.assertIs(
                self.check(
                    doc,
                    "ppt_shape_text",
                    slide=1,
                    expected_texts=["数据先行", "尊重对手"],
                    relation="contains_all",
                ),
                expected,
            )

    def test_equals_rejects_a_shape_that_only_contains_the_phrase(self) -> None:
        doc = self.presentation([tree(shape("今日农务安排表"))])
        self.assertTrue(
            self.check(doc, "ppt_shape_text", slide=1, expected_texts=["今日农务安排表"], relation="equals")
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_text", slide=1, expected_texts=["今日农务安排"], relation="equals")
        )

    def test_absent_fails_when_the_scope_holds_no_text_box(self) -> None:
        doc = self.presentation([tree(picture("图片"))])
        self.assertFalse(
            self.check(doc, "ppt_shape_text", slide=1, expected_texts=["草稿版"], relation="absent")
        )

    def test_an_object_hidden_in_the_selection_pane_shows_no_text(self) -> None:
        bold = '<a:p><a:r><a:rPr b="1"/><a:t>Confidential draft</a:t></a:r></a:p>'
        hidden = shape(paragraphs=bold, name="Stamp").replace('name="Stamp"', 'name="Stamp" hidden="1"')
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="Group" hidden="1"/>'
            "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
            f'{shape(paragraphs=bold, identifier="31")}</p:grpSp>'
        )
        visible = shape("Agenda", identifier="11")
        for doc in (
            self.presentation([tree(hidden + visible)]),
            self.presentation([tree(group + visible)]),
        ):
            rule = {"slide": 1, "expected_texts": ["Confidential draft"]}
            self.assertFalse(self.check(doc, "ppt_shape_text", **rule))
            self.assertTrue(self.check(doc, "ppt_shape_text", relation="absent", seed=doc, **rule))
            self.assertFalse(self.check(doc, "ppt_text_bold", slide=1, text="Confidential draft"))
        self.assertFalse(self.check(self.presentation([tree(hidden)]), "ppt_slide_has_text", slide=1))
        shown = self.presentation([tree(hidden.replace(' hidden="1"', ' hidden="0"'))])
        self.assertTrue(self.check(shown, "ppt_shape_text", slide=1, expected_texts=["Confidential draft"]))
        self.assertTrue(self.check(shown, "ppt_text_bold", slide=1, text="Confidential draft"))

    def test_without_a_slide_every_slide_answers(self) -> None:
        doc = self.presentation([tree(shape("封面")), tree(shape("结语页"))])
        self.assertTrue(self.check(doc, "ppt_shape_text", expected_texts=["结语页"]))
        self.assertFalse(
            self.check(doc, "ppt_shape_text", expected_texts=["草稿版"], relation="contains_any")
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_text", expected_texts=["草稿版"], relation="absent", seed=doc)
        )

    def test_layout_part_reads_the_shared_label(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            layouts=[tree(shape("阶段标签｜赛季节点"))],
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_shape_text",
                slide=1,
                part="layout",
                expected_texts=["阶段标签", "赛季节点"],
                relation="contains_all",
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_text", slide=1, expected_texts=["赛季节点"])
        )

    def test_master_part_reads_the_deck_wide_shape(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            layouts=[tree("")],
            master=tree(shape("统一页脚")),
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_text", part="master", expected_texts=["统一页脚"])
        )

    def test_title_answers_by_placeholder_and_by_name(self) -> None:
        placeholder = self.presentation(
            [tree(shape("流媒体平台数据安全评估", placeholder='<p:ph type="title"/>'))]
        )
        named = self.presentation([tree(shape("数据治理与隐私安全", name="标题标签"))])
        for doc, phrase in ((placeholder, "数据安全评估"), (named, "数据治理与隐私安全")):
            self.assertTrue(
                self.check(doc, "ppt_title_text", slide=1, expected_text=phrase)
            )

    def test_subtitle_name_never_answers_for_the_title(self) -> None:
        doc = self.presentation([tree(shape("从采集边界到删除验证", name="副标题 1"))])
        self.assertTrue(
            self.check(
                doc, "ppt_title_text", slide=1, title_kind="subtitle",
                expected_text="从采集边界到删除验证",
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_title_text", slide=1, expected_text="从采集边界到删除验证")
        )

    def test_title_relation_equals_rejects_a_longer_title(self) -> None:
        doc = self.presentation(
            [tree(shape("数据治理与隐私安全 / 2026", placeholder='<p:ph type="ctrTitle"/>'))]
        )
        self.assertTrue(
            self.check(doc, "ppt_title_text", slide=1, expected_text="数据治理与隐私安全")
        )
        self.assertFalse(
            self.check(
                doc, "ppt_title_text", slide=1, expected_text="数据治理与隐私安全",
                relation="equals",
            )
        )


    def test_slide_text_count_compares_the_number_of_slides(self) -> None:
        doc = self.presentation(
            [tree(shape("目录")), tree(shape("目录")), tree(shape("正文"))]
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_text_count", expected_text="目录", expected_count=2)
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_text_count", expected_text="目录", expected_count=3)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_text_count", expected_text="目录", expected_count=1,
                count_comparison="greater_or_equal",
            )
        )

    def test_a_phrase_is_shown_by_one_object(self) -> None:
        doc = self.presentation(
            [tree(shape("季度", identifier="2") + shape("报告", identifier="3")), tree(shape("季度报告"))],
            notes={1: tree(shape("第一页备注")), 2: tree(shape("第二页备注"))},
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_text_count", expected_text="季度报告", expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_notes_text", slide_text="季度报告", expected_text="第二页备注")
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_notes_text", slide_text="季度报告", expected_text="第一页备注")
        )

    def test_header_and_footer_text_is_not_the_slides_text(self) -> None:
        number = f'<a:p>{NUMBER_FIELD.replace("&lt;#&gt;", "3")}</a:p>'
        furniture = (
            shape(paragraphs=number, placeholder='<p:ph type="sldNum" idx="12"/>', identifier="20")
            + shape("Confidential", placeholder='<p:ph type="ftr" idx="11"/>', identifier="21")
            + shape("2026-10-07", placeholder='<p:ph type="dt" idx="10"/>', identifier="22")
        )
        table = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="表格"/><p:cNvGraphicFramePr/>'
            "<p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData "
            'uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid>'
            '<a:gridCol w="100"/></a:tblGrid><a:tr h="100"><a:tc><a:txBody><a:bodyPr/><a:p><a:r>'
            "<a:t>单元格</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic>"
            "</p:graphicFrame>"
        )
        doc = self.presentation(
            [tree(furniture), tree(shape(paragraphs=number, identifier="5")), tree(furniture + table)]
        )
        self.assertFalse(self.check(doc, "ppt_slide_has_text", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_has_text", slide=2))
        self.assertTrue(self.check(doc, "ppt_slide_has_text", slide=3))

    def test_date_and_text_presence(self) -> None:
        doc = self.presentation([tree(shape("2026 年 8 月 30 日")), tree(shape(""))])
        self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_shows_date", slide=2))
        self.assertTrue(self.check(doc, "ppt_slide_has_text", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_has_text", slide=2))


class TextFormatTests(TextSlideCase):
    THEME = (
        "<a:themeElements><a:fontScheme>"
        '<a:majorFont><a:latin typeface="Calibri Light"/>'
        '<a:ea typeface="等线 Light"/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/>'
        '<a:ea typeface="宋体"/></a:minorFont>'
        "</a:fontScheme></a:themeElements>"
    )

    def test_font_reads_the_face_the_run_states(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs="<a:p><a:r>"
                        '<a:rPr lang="zh-CN"><a:ea typeface="微软雅黑"/></a:rPr>'
                        "<a:t>主标题</a:t></a:r></a:p>"
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font", slide=1, text="主标题",
                expected_fonts=["Microsoft YaHei"], script="east_asian",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_font", slide=1, text="主标题",
                expected_fonts=["宋体"], script="east_asian",
            )
        )

    SCRIPT_THEME = (
        "<a:themeElements><a:fontScheme>"
        '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/>'
        '<a:font script="Hans" typeface="黑体"/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/>'
        '<a:font script="Hans" typeface="宋体"/><a:font script="Hant" typeface="新細明體"/>'
        "</a:minorFont></a:fontScheme></a:themeElements>"
    )

    def script_deck(self, run_properties: str, text: str = "封面主标题") -> OpenXmlPackage:
        return self.presentation(
            [tree(shape(paragraphs=f"<a:p><a:r><a:rPr {run_properties}</a:rPr><a:t>{text}</a:t></a:r></a:p>"))],
            layouts=[tree("")],
            master=tree(""),
            theme=self.SCRIPT_THEME,
        )

    def test_a_latin_face_does_not_set_east_asian_text(self) -> None:
        doc = self.script_deck('lang="zh-CN"><a:latin typeface="Microsoft YaHei"/>')

        def set_in(fonts: list[str], script: str = "") -> bool:
            params = {"script": script} if script else {}
            return self.check(
                doc, "ppt_text_font", slide=1, text="封面主标题", expected_fonts=fonts, **params
            )

        self.assertFalse(set_in(["Microsoft YaHei"], "east_asian"))
        self.assertTrue(set_in(["宋体"], "east_asian"))
        self.assertTrue(set_in(["Microsoft YaHei"], "latin"))
        self.assertFalse(set_in(["Microsoft YaHei"]))
        self.assertTrue(set_in(["宋体"]))

    def test_east_asian_text_takes_the_theme_face_for_its_language(self) -> None:
        traditional = self.script_deck('lang="en-US" altLang="zh-TW">')
        self.assertTrue(
            self.check(traditional, "ppt_text_font", slide=1, text="封面主标题", expected_fonts=["新細明體"])
        )
        latin = self.script_deck('lang="zh-CN">', text="Report")
        self.assertTrue(self.check(latin, "ppt_text_font", slide=1, text="Report", expected_fonts=["Calibri"]))
        self.assertFalse(self.check(latin, "ppt_text_font", slide=1, text="Report", expected_fonts=["宋体"]))

    def test_a_run_mixing_scripts_is_set_in_a_face_only_where_every_script_is(self) -> None:
        title = "2026年度工作总结"

        def set_in(doc: OpenXmlPackage, fonts: list[str], script: str = "") -> bool:
            params = {"script": script} if script else {}
            return self.check(doc, "ppt_text_font", slide=1, text=title, expected_fonts=fonts, **params)

        # python-pptx's font.name: the digits in 微软雅黑, the Chinese in the theme's 宋体.
        latin_only = self.script_deck('lang="zh-CN"><a:latin typeface="微软雅黑"/>', text=title)
        self.assertFalse(set_in(latin_only, ["微软雅黑", "Microsoft YaHei"]))
        self.assertFalse(set_in(latin_only, ["宋体"]))
        self.assertTrue(set_in(latin_only, ["微软雅黑"], "latin"))
        self.assertTrue(set_in(latin_only, ["宋体"], "east_asian"))
        both = self.script_deck(
            'lang="zh-CN"><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/>', text=title
        )
        self.assertTrue(set_in(both, ["Microsoft YaHei"]))
        self.assertFalse(set_in(both, ["宋体"]))
        # A theme naming no Chinese face leaves the Chinese characters in no face that can be told.
        unnamed = self.presentation(
            [tree(shape(paragraphs=f'<a:p><a:r><a:rPr lang="zh-CN"><a:latin typeface="微软雅黑"/></a:rPr>'
                                   f"<a:t>{title}</a:t></a:r></a:p>"))],
            layouts=[tree("")],
            master=tree(""),
            theme=self.SCRIPT_THEME.replace('<a:font script="Hans" typeface="宋体"/>', ""),
        )
        self.assertFalse(set_in(unnamed, ["微软雅黑"]))
        self.assertFalse(set_in(unnamed, ["宋体"]))
        self.assertTrue(set_in(unnamed, ["微软雅黑"], "latin"))

    def test_a_theme_slot_naming_its_east_asian_face_outranks_the_script_list(self) -> None:
        named = self.presentation(
            [tree(shape(paragraphs='<a:p><a:r><a:rPr lang="zh-CN"/><a:t>季度报告</a:t></a:r></a:p>'))],
            layouts=[tree("")],
            master=tree(""),
            theme=self.SCRIPT_THEME.replace('<a:ea typeface=""/>', '<a:ea typeface="微软雅黑"/>'),
        )
        self.assertTrue(self.check(named, "ppt_text_font", slide=1, text="季度报告", expected_fonts=["微软雅黑"]))
        self.assertFalse(self.check(named, "ppt_text_font", slide=1, text="季度报告", expected_fonts=["宋体"]))

    def test_a_theme_reference_names_its_own_slot(self) -> None:
        doc = self.script_deck('lang="zh-CN"><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/>')
        self.assertTrue(
            self.check(
                doc, "ppt_text_font", slide=1, text="封面主标题", expected_fonts=["黑体"], script="east_asian"
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font", slide=1, text="封面主标题",
                expected_fonts=["Calibri Light"], script="latin",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_font_differs", slide=1, text="封面主标题", expected_fonts=["黑体"],
                script="east_asian",
            )
        )

    def test_font_inherits_the_master_text_style_and_the_theme(self) -> None:
        master = (
            tree("")
            + "<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr>"
            '<a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
            "<p:bodyStyle><a:lvl1pPr><a:defRPr>"
            '<a:ea typeface="楷体"/></a:defRPr></a:lvl1pPr></p:bodyStyle>"'
            "</p:txStyles>"
        ).replace('</p:bodyStyle>"', "</p:bodyStyle>")
        doc = self.presentation(
            [
                tree(
                    shape("章节标题", placeholder='<p:ph type="title"/>')
                    + shape("正文内容", placeholder='<p:ph type="body"/>')
                )
            ],
            layouts=[tree("")],
            master=master,
            theme=self.THEME,
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font", slide=1, text="章节标题",
                expected_fonts=["等线 Light"], script="east_asian",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font", slide=1, text="正文内容",
                expected_fonts=["楷体"], script="east_asian",
            )
        )

    def test_font_differs_needs_every_run_to_answer(self) -> None:
        both = (
            "<a:p>"
            '<a:r><a:rPr><a:ea typeface="楷体"/></a:rPr><a:t>红色</a:t></a:r>'
            '<a:r><a:rPr><a:ea typeface="微软雅黑"/></a:rPr><a:t>信号</a:t></a:r>'
            "</a:p>"
        )
        mixed = self.presentation([tree(shape(paragraphs=both))])
        changed = self.presentation(
            [
                tree(
                    shape(
                        paragraphs="<a:p><a:r>"
                        '<a:rPr><a:ea typeface="楷体"/></a:rPr>'
                        "<a:t>红色信号</a:t></a:r></a:p>"
                    )
                )
            ]
        )
        self.assertFalse(
            self.check(
                mixed, "ppt_text_font_differs", slide=1, text="红色信号",
                expected_fonts=["微软雅黑"], script="east_asian",
            )
        )
        self.assertTrue(
            self.check(
                changed, "ppt_text_font_differs", slide=1, text="红色信号",
                expected_fonts=["微软雅黑"], script="east_asian",
            )
        )

    def test_font_size_reads_hundredths_of_a_point(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs='<a:p><a:r><a:rPr sz="3200"/>'
                        "<a:t>小标题</a:t></a:r></a:p>"
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font_size", slide=1, text="小标题", expected_size_pt=32
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_font_size", slide=1, text="小标题", expected_size_pt=28
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font_size", slide=1, text="小标题",
                expected_size_pt=28, size_comparison="greater_or_equal",
            )
        )

    def test_font_size_is_inherited_from_the_list_style(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        "继承标题",
                        list_style='<a:lstStyle><a:lvl1pPr><a:defRPr sz="4000"/>'
                        "</a:lvl1pPr></a:lstStyle>",
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_font_size", slide=1, text="继承标题", expected_size_pt=40
            )
        )

    def test_bold_is_asserted_over_every_run_and_denied_over_all(self) -> None:
        def split(first: str, second: str) -> OpenXmlPackage:
            return self.presentation(
                [
                    tree(
                        shape(
                            paragraphs="<a:p>"
                            f'<a:r><a:rPr b="{first}"/><a:t>稳定</a:t></a:r>'
                            f'<a:r><a:rPr b="{second}"/><a:t>执行</a:t></a:r>'
                            "</a:p>"
                        )
                    )
                ]
            )

        mixed = split("1", "0")
        bold = split("1", "1")
        plain = self.presentation([tree(shape("稳定执行"))])
        self.assertTrue(self.check(bold, "ppt_text_bold", slide=1, text="稳定执行"))
        self.assertFalse(self.check(mixed, "ppt_text_bold", slide=1, text="稳定执行"))
        self.assertFalse(
            self.check(mixed, "ppt_text_bold", slide=1, text="稳定执行", expected_bold=False)
        )
        self.assertFalse(self.check(plain, "ppt_text_bold", slide=1, text="稳定执行"))
        self.assertTrue(
            self.check(plain, "ppt_text_bold", slide=1, text="稳定执行", expected_bold=False)
        )

    def test_color_reads_the_nearest_fill(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs="<a:p><a:r><a:rPr>"
                        '<a:solidFill><a:srgbClr val="C87932"/></a:solidFill>'
                        "</a:rPr><a:t>转折词</a:t></a:r></a:p>"
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_color", slide=1, text="转折词", expected_color="C87932"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_color", slide=1, text="转折词", expected_color="000000"
            )
        )


    def test_vertical_text_reads_the_writing_direction(self) -> None:
        doc = self.presentation(
            [tree(shape("像素锚点", body='vert="eaVert"') + shape("横排文字"))]
        )
        self.assertTrue(self.check(doc, "ppt_text_vertical", slide=1, text="像素锚点"))
        self.assertFalse(self.check(doc, "ppt_text_vertical", slide=1, text="横排文字"))

    def test_stacked_text_is_vertical(self) -> None:
        doc = self.presentation([tree(shape("堆积文字", body='vert="wordArtVert"'))])
        self.assertTrue(self.check(doc, "ppt_text_vertical", slide=1, text="堆积文字"))

    def test_shadow_answers_for_shapes_and_pictures(self) -> None:
        shadow = "<a:effectLst><a:outerShdw blurRad=\"50800\"/></a:effectLst>"
        doc = self.presentation(
            [tree(shape("摘要卡", properties=shadow) + shape("普通卡"))]
        )
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1))
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1, text="摘要卡"))
        self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=1, text="普通卡"))


class ParagraphTests(TextSlideCase):
    def test_alignment_defaults_to_left_when_nothing_states_one(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(paragraphs=paragraph("居中收束", properties='<a:pPr algn="ctr"/>'))
                    + shape("默认段落")
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="居中收束",
                expected_alignment="center",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="默认段落",
                expected_alignment="left",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="默认段落",
                expected_alignment="center",
            )
        )

    def test_distributed_alignment_is_not_justified(self) -> None:
        doc = self.presentation(
            [tree(shape(paragraphs=paragraph("分散对齐", properties='<a:pPr algn="dist"/>')))]
        )

        def aligned(expected: str) -> bool:
            return self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="分散对齐",
                expected_alignment=expected,
            )

        self.assertTrue(aligned("distributed"))
        self.assertFalse(aligned("justified"))
        self.assertFalse(aligned("left"))

    def test_alignment_is_inherited_from_the_master_text_style(self) -> None:
        master = tree("") + (
            "<p:txStyles><p:bodyStyle>"
            '<a:lvl1pPr algn="ctr"><a:defRPr/></a:lvl1pPr>'
            "</p:bodyStyle></p:txStyles>"
        )
        doc = self.presentation(
            [tree(shape("继承对齐", placeholder='<p:ph type="body"/>'))],
            layouts=[tree("")],
            master=master,
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="继承对齐",
                expected_alignment="center",
            )
        )

    def test_level_counts_from_one(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph("顶级条目")
                        + paragraph("二级条目", properties='<a:pPr lvl="1"/>')
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(doc, "ppt_paragraph_level", slide=1, text="二级条目", expected_level=2)
        )
        self.assertTrue(
            self.check(doc, "ppt_paragraph_level", slide=1, text="顶级条目", expected_level=1)
        )
        self.assertFalse(
            self.check(doc, "ppt_paragraph_level", slide=1, text="顶级条目", expected_level=2)
        )

    def test_left_indent_reads_emus_as_centimetres(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph("研究注释", properties='<a:pPr marL="270000"/>')
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_left_indent", slide=1, text="研究注释", expected_cm=0.75
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_left_indent", slide=1, text="研究注释", expected_cm=0.64
            )
        )

    def test_special_indent_reads_the_sign_as_the_kind(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph("首行缩进", properties='<a:pPr indent="378000"/>')
                        + paragraph(
                            "悬挂缩进", properties='<a:pPr marL="378000" indent="-378000"/>'
                        )
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_special_indent", slide=1, text="首行缩进", expected_cm=1.05
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_special_indent", slide=1, text="首行缩进",
                expected_cm=1.05, hanging=True,
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_special_indent", slide=1, text="悬挂缩进",
                expected_cm=1.05, hanging=True,
            )
        )

    def test_line_spacing_reads_thousandths_of_a_percent(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph(
                            "政策路径",
                            properties='<a:pPr><a:lnSpc><a:spcPct val="125000"/>'
                            "</a:lnSpc></a:pPr>",
                        )
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_line_spacing", slide=1, text="政策路径",
                expected_multiple=1.25,
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_line_spacing", slide=1, text="政策路径",
                expected_multiple=1.5,
            )
        )

    def test_bullet_none_beats_the_style_it_inherits(self) -> None:
        master = tree("") + (
            "<p:txStyles><p:bodyStyle><a:lvl1pPr>"
            '<a:buChar char="●"/><a:defRPr/></a:lvl1pPr></p:bodyStyle></p:txStyles>'
        )
        doc = self.presentation(
            [
                tree(
                    shape(
                        placeholder='<p:ph type="body"/>',
                        paragraphs=paragraph("继承项目符号")
                        + paragraph("取消项目符号", properties="<a:pPr><a:buNone/></a:pPr>"),
                    )
                )
            ],
            layouts=[tree("")],
            master=master,
        )
        self.assertTrue(
            self.check(doc, "ppt_paragraph_bullet", slide=1, text="继承项目符号")
        )
        self.assertFalse(
            self.check(doc, "ppt_paragraph_bullet", slide=1, text="取消项目符号")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_bullet", slide=1, text="取消项目符号",
                expected_present=False,
            )
        )

    def test_bullet_character_must_match_when_named(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph(
                            "每周仪式", properties='<a:pPr><a:buChar char="▲"/></a:pPr>'
                        )
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_bullet", slide=1, text="每周仪式",
                expected_character="▲",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_bullet", slide=1, text="每周仪式",
                expected_character="●",
            )
        )

    def test_auto_numbering_answers_only_for_the_named_scheme(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph(
                            "基本介绍",
                            properties='<a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>',
                        )
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_auto_numbering", slide=1, text="基本介绍",
                expected_type="ArabicPeriod",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_auto_numbering", slide=1, text="基本介绍",
                expected_type="romanUcPeriod",
            )
        )
        self.assertTrue(self.check(doc, "ppt_paragraph_bullet", slide=1, text="基本介绍"))
        self.assertFalse(
            self.check(
                doc, "ppt_paragraph_bullet", slide=1, text="基本介绍",
                expected_character="●",
            )
        )


class LayoutTests(TextSlideCase):
    def test_position_compares_only_the_stated_coordinates(self) -> None:
        doc = self.presentation(
            [tree(shape("周末试吃台", properties=transform(x=2 * CM, y=int(2.4 * CM))))]
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_position", slide=1, text="周末试吃台", expected_top_cm=2.4)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_position", slide=1, text="周末试吃台",
                expected_left_cm=2, expected_top_cm=2.4,
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_position", slide=1, text="周末试吃台",
                expected_left_cm=4, expected_top_cm=2.4,
            )
        )

    def test_position_finds_a_picture_by_its_recorded_name(self) -> None:
        doc = self.presentation(
            [tree(picture("山脊观鸟路线图", properties=transform(x=int(2.4 * CM), y=int(4.1 * CM))))]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_position", slide=1, text="山脊观鸟路线图",
                expected_left_cm=2.4, expected_top_cm=4.1,
            )
        )

    def test_centered_reads_the_slide_size(self) -> None:
        width = 4 * CM
        doc = self.presentation(
            [
                tree(
                    shape(
                        "居中标题",
                        properties=transform(
                            x=(SLIDE_WIDTH - width) // 2,
                            y=(SLIDE_HEIGHT - CM) // 2,
                            cx=width,
                        ),
                    )
                    + shape("靠左标题", properties=transform(x=CM, cx=width))
                )
            ]
        )
        self.assertTrue(self.check(doc, "ppt_shape_centered", slide=1, text="居中标题"))
        self.assertTrue(
            self.check(doc, "ppt_shape_centered", slide=1, text="居中标题", axis="both")
        )
        self.assertFalse(self.check(doc, "ppt_shape_centered", slide=1, text="靠左标题"))

    def test_a_title_holding_a_bar_is_selected_whole(self) -> None:
        title = "Lumen/Sonic | Field-Ready Technology Partner"
        width = 6 * CM
        doc = self.presentation(
            [
                tree(
                    shape(title, properties=transform(x=CM, y=2 * CM, cx=14 * CM), identifier="2")
                    + shape(
                        "Lumen/Sonic",
                        properties=transform(x=(SLIDE_WIDTH - width) // 2, y=12 * CM, cx=width),
                        identifier="3",
                    )
                )
            ]
        )
        self.assertFalse(self.check(doc, "ppt_shape_centered", slide=1, text=title))
        self.assertTrue(
            self.check(doc, "ppt_shape_position", slide=1, text=title, expected_left_cm=1, expected_top_cm=2)
        )

    def test_geometry_translates_the_ribbon_names(self) -> None:
        doc = self.presentation(
            [tree(shape("了解", geometry="round2DiagRect") + shape("熟悉", geometry="rect"))]
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_geometry", slide=1, text="了解",
                expected_geometry="Round2DiagonalRectangle",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_geometry", slide=1, text="了解",
                expected_geometry="对角圆角矩形",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_geometry", slide=1, text="熟悉",
                expected_geometry="RoundRectangle",
            )
        )

    def test_geometry_reads_the_layout_when_asked(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            layouts=[tree(shape("东港校友视角", geometry="roundRect"))],
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_geometry", slide=1, part="layout", text="东港校友视角",
                expected_geometry="roundRect",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_geometry", slide=1, text="东港校友视角",
                expected_geometry="roundRect",
            )
        )

    def test_columns_and_their_spacing(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape("实测结论", body='numCol="2" spcCol="126000"', geometry="ellipse")
                    + shape("单栏说明")
                )
            ]
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_text_columns", slide=1, text="实测结论", expected_count=2)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_text_columns", slide=1, text="实测结论",
                geometry="ellipse", expected_count=2,
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_text_columns", slide=1, text="实测结论",
                geometry="roundRect", expected_count=2,
            )
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_text_columns", slide=1, text="单栏说明", expected_count=1)
        )

    def test_shape_count_treats_a_group_as_one_object(self) -> None:
        group = (
            "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"30\" name=\"组合\"/>"
            "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
            + shape("组内一", identifier="31")
            + shape("组内二", identifier="32")
            + "</p:grpSp>"
        )
        doc = self.presentation([tree(shape("独立文本") + picture("图片") + group)])
        self.assertTrue(self.check(doc, "ppt_slide_shape_count", slide=1, expected_count=3))
        self.assertTrue(
            self.check(
                doc, "ppt_slide_shape_count", slide=1, shape_kind="shape", expected_count=1
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_shape_count", slide=1, shape_kind="picture", expected_count=1
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_slide_shape_count", slide=1, shape_kind="shape", expected_count=3
            )
        )

    def test_alt_text_requires_every_object_of_the_kind(self) -> None:
        complete = self.presentation(
            [tree(picture("图一", descr="山脊路线") + picture("图二", descr="观鸟点"))]
        )
        partial = self.presentation([tree(picture("图一", descr="山脊路线") + picture("图二"))])
        self.assertTrue(
            self.check(
                complete, "ppt_slide_objects_have_alt_text", slide=1, object_kind="picture"
            )
        )
        self.assertFalse(
            self.check(
                partial, "ppt_slide_objects_have_alt_text", slide=1, object_kind="picture"
            )
        )
        self.assertFalse(
            self.check(
                complete, "ppt_slide_objects_have_alt_text", slide=1,
                object_kind="graphic_frame",
            )
        )

    def test_alt_text_is_asked_of_the_pictures_a_group_holds(self) -> None:
        def group(body: str) -> str:
            return (
                '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="组合"/><p:cNvGrpSpPr/><p:nvPr/>'
                f"</p:nvGrpSpPr><p:grpSpPr/>{body}</p:grpSp>"
            )

        described = self.presentation([tree(group(picture("图一", descr="山脊路线")))])
        undescribed = self.presentation(
            [tree(picture("图一", descr="山脊路线") + group(picture("图二")))]
        )
        self.assertTrue(
            self.check(described, "ppt_slide_objects_have_alt_text", slide=1, object_kind="picture")
        )
        self.assertFalse(
            self.check(undescribed, "ppt_slide_objects_have_alt_text", slide=1, object_kind="picture")
        )

    def test_wordart_needs_an_effect_on_the_text(self) -> None:
        warped = (
            "<p:txBody>"
            '<a:bodyPr><a:prstTxWarp prst="textArchUp"/></a:bodyPr>'
            '<a:p><a:r><a:rPr sz="6600"/><a:t>行动清单</a:t></a:r></a:p>'
            "</p:txBody>"
        )
        doc = self.presentation(
            [
                tree(
                    "<p:sp><p:nvSpPr><p:cNvPr id=\"40\" name=\"艺术字\"/>"
                    "<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>" + warped + "</p:sp>"
                    + shape("行动清单说明")
                )
            ]
        )
        self.assertTrue(self.check(doc, "ppt_wordart_text", slide=1, expected_text="行动清单"))
        self.assertTrue(self.check(doc, "ppt_wordart_text", expected_text="行动清单"))
        self.assertFalse(
            self.check(doc, "ppt_wordart_text", slide=1, expected_text="行动清单说明")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_wordart_font_size", slide=1, text="行动清单", expected_size_pt=66
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_wordart_font_size", slide=1, text="行动清单", expected_size_pt=80
            )
        )


class NotesAndLinkTests(TextSlideCase):
    NOTES = tree(
        shape("", placeholder='<p:ph type="sldImg"/>')
        + shape("2", placeholder='<p:ph type="sldNum" idx="37"/>')
        + shape("先讲逆转一战，再讲全队补位", name="备注占位符")
    )

    def test_notes_skip_the_thumbnail_and_the_furniture(self) -> None:
        doc = self.presentation(
            [tree(shape("正文一")), tree(shape("正文二"))], notes={1: self.NOTES}
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_notes_text", slide=1, expected_text="先讲逆转一战"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_notes_text", slide=1, expected_text="2")
        )
        self.assertFalse(self.check(doc, "ppt_slide_notes_empty", slide=1, seed=doc))
        self.assertTrue(self.check(doc, "ppt_slide_notes_empty", slide=2, seed=doc))

    def test_clearing_notes_holds_on_a_slide_the_task_also_retitles(self) -> None:
        seed = self.presentation(
            [tree(shape("议程")), tree(shape("预算")), tree(shape("结束"))], notes={2: self.NOTES}
        )
        retitled = self.presentation([tree(shape("议程")), tree(shape("2026 预算")), tree(shape("结束"))])
        deleted = self.presentation([tree(shape("议程")), tree(shape("结束"))])
        self.assertTrue(self.check(retitled, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertTrue(
            self.check(
                retitled, "ppt_slide_notes_text", slide=2, expected_text="先讲逆转一战",
                expected_present=False, seed=seed,
            )
        )
        # Deleting the slide moves the next one into its place.
        self.assertFalse(self.check(deleted, "ppt_slide_notes_empty", slide=2, seed=seed))

    def test_notes_can_be_addressed_by_what_the_slide_shows(self) -> None:
        doc = self.presentation(
            [tree(shape("固件调试路径")), tree(shape("现场调试"))],
            notes={2: self.NOTES},
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_notes_text", slide_text="现场调试",
                expected_text="先讲逆转一战",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_slide_notes_text", slide_text="固件调试路径",
                expected_text="先讲逆转一战",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_notes_text", slide_text="固件调试路径",
                expected_text="先讲逆转一战", expected_present=False, seed=doc,
            )
        )

    def test_comments_are_counted_apart_from_the_notes(self) -> None:
        doc = self.presentation(
            [tree(shape("正文一")), tree(shape("正文二"))],
            notes={1: self.NOTES},
            comments={1: '<p:cm authorId="1" idx="1"><p:text>请核对</p:text></p:cm>'},
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_comment_count", slide=2, expected_count=0, seed=doc)
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=0, seed=doc)
        )

    def test_hyperlink_matches_the_destination_across_schemes(self) -> None:
        link = (
            "<p:sp><p:nvSpPr>"
            '<p:cNvPr id="50" name="RegulatorySourceLink"/><p:cNvSpPr/><p:nvPr/>'
            "</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r>"
            '<a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr>'
            "<a:t>研究资料</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        doc = self.presentation(
            [tree(link + shape("普通文字"))],
            slide_rels=[
                relationship(
                    "rIdLink", HYPERLINK_TYPE, "https://www.parliament.uk/", mode="External"
                )
            ],
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_hyperlink", slide=1, shape_name="研究资料",
                expected_url="http://www.parliament.uk",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_hyperlink", slide=1, shape_name="RegulatorySourceLink",
                expected_url="https://www.parliament.uk/",
            )
        )
        self.assertTrue(self.check(doc, "ppt_shape_hyperlink", slide=1))
        self.assertFalse(
            self.check(
                doc, "ppt_shape_hyperlink", slide=1, shape_name="普通文字",
                expected_url="https://www.parliament.uk/",
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_hyperlink", slide=1, expected_present=False)
        )

    def test_hyperlink_action_is_matched_as_a_fragment(self) -> None:
        action = (
            "<p:sp><p:nvSpPr><p:cNvPr id=\"60\" name=\"导航\"/><p:cNvSpPr/><p:nvPr/>"
            "</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r>"
            '<a:rPr><a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/></a:rPr>'
            "<a:t>下一页</a:t></a:r></a:p></p:txBody></p:sp>"
        )
        doc = self.presentation([tree(action)])
        self.assertTrue(
            self.check(doc, "ppt_slide_hyperlink_action", slide=1, expected_action="nextslide")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_hyperlink_action", slide=1,
                expected_action="ppaction://hlinkshowjump?jump=nextslide",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_slide_hyperlink_action", slide=1, expected_action="previousslide"
            )
        )

    def test_theme_hyperlink_color(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            layouts=[tree("")],
            master=tree(""),
            theme="<a:themeElements><a:clrScheme>"
            '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
            "</a:clrScheme></a:themeElements>",
        )
        self.assertTrue(
            self.check(
                doc, "ppt_theme_hyperlink_color", state="unvisited", expected_rgb="0563C1"
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_theme_hyperlink_color", state="visited", expected_rgb="954F72"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_theme_hyperlink_color", state="unvisited", expected_rgb="954F72"
            )
        )


class DeckStructureTests(TextSlideCase):
    SECTIONS = (
        '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
        '<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
        '<p14:section name="标题" id="{7A57E7D4-0000-4000-8000-000000000001}"><p14:sldIdLst>'
        '<p14:sldId id="256"/></p14:sldIdLst></p14:section>'
        '<p14:section name="内容" id="{7A57E7D4-0000-4000-8000-000000000002}"><p14:sldIdLst>'
        '<p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section>'
        "</p14:sectionLst></p:ext></p:extLst>"
    )

    def test_slide_count_reads_the_presentation_list(self) -> None:
        doc = self.presentation([tree(shape("一")), tree(shape("二"))])
        self.assertTrue(self.check(doc, "ppt_slide_count", expected_count=2))
        self.assertFalse(self.check(doc, "ppt_slide_count", expected_count=3))
        self.assertTrue(
            self.check(
                doc, "ppt_slide_count", expected_count=1, count_comparison="greater_or_equal"
            )
        )

    def test_hidden_slide_count_reads_the_show_attribute(self) -> None:
        doc = self.presentation(
            [tree(shape("一")), tree(shape("二")), tree(shape("三"))],
            slide_attributes=['show="0"', "", 'show="0"'],
        )
        self.assertTrue(self.check(doc, "ppt_hidden_slide_count", expected_count=2))
        self.assertFalse(self.check(doc, "ppt_hidden_slide_count", expected_count=3))

    def test_aspect_ratio_is_measured_not_labelled(self) -> None:
        wide = self.presentation([tree(shape("一"))])
        classic = self.presentation(
            [tree(shape("一"))], width=9144000, height=6858000
        )
        self.assertTrue(self.check(wide, "ppt_slide_aspect_ratio", expected_ratio="16:9"))
        self.assertFalse(self.check(wide, "ppt_slide_aspect_ratio", expected_ratio="4:3"))
        self.assertTrue(self.check(classic, "ppt_slide_aspect_ratio", expected_ratio="4:3"))

    def test_show_loop(self) -> None:
        doc = self.presentation(
            [tree(shape("一")), tree(shape("二")), tree(shape("三"))],
            parts={
                "ppt/presProps.xml": ShowModeTests.PROPERTIES.format(
                    '<p:showPr loop="1"><p:browse/><p:sldRg st="1" end="2"/></p:showPr>'
                )
            },
        )
        self.assertTrue(self.check(doc, "ppt_show_loop"))

    def test_show_loop_is_false_without_show_properties(self) -> None:
        doc = self.presentation([tree(shape("一"))])
        self.assertFalse(self.check(doc, "ppt_show_loop"))


    def test_first_slide_slide_number_placeholder(self) -> None:
        numbered = self.presentation(
            [tree(shape("1", placeholder='<p:ph type="sldNum"/>'))]
        )
        plain = self.presentation([tree(shape("封面"))])
        self.assertFalse(self.check(numbered, "ppt_first_slide_hides_slide_number"))
        self.assertTrue(self.check(plain, "ppt_first_slide_hides_slide_number"))

    def test_master_slide_number_position_scales_with_the_slide(self) -> None:
        low = int(SLIDE_HEIGHT * 0.9)
        centred = f'<a:p><a:pPr algn="ctr"/>{NUMBER_FIELD}</a:p>'
        inheriting = tree(
            shape(paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>", placeholder='<p:ph type="sldNum"/>')
        )
        master = tree(
            shape(
                paragraphs=centred,
                placeholder='<p:ph type="sldNum"/>',
                properties=transform(x=(SLIDE_WIDTH - CM) // 2, y=low, cx=CM),
            )
        )
        high = tree(
            shape(
                paragraphs=centred,
                placeholder='<p:ph type="sldNum"/>',
                properties=transform(x=(SLIDE_WIDTH - CM) // 2, y=CM, cx=CM),
            )
        )
        bottom = self.presentation(
            [tree(shape("一"))], layouts=[inheriting], master=master
        )
        top = self.presentation([tree(shape("一"))], layouts=[inheriting], master=high)
        self.assertTrue(self.check(bottom, "ppt_master_slide_number_bottom_center"))
        self.assertFalse(self.check(top, "ppt_master_slide_number_bottom_center"))

def styled_run(text: str, **attributes: str) -> str:
    """One run whose own properties state whatever the test needs."""
    stated = "".join(f' {name}="{value}"' for name, value in attributes.items())
    return f"<a:r><a:rPr{stated}/><a:t>{text}</a:t></a:r>"


class RunFormatTests(TextSlideCase):
    def deck(self) -> OpenXmlPackage:
        body = (
            "<a:p>"
            + styled_run("倾斜", i="1")
            + styled_run("下划线", u="dbl")
            + styled_run("删除线", strike="sngStrike")
            + styled_run("上标", baseline="30000")
            + styled_run("下标", baseline="-25000")
            + styled_run("普通")
            + "</a:p>"
        )
        return self.presentation([tree(shape(paragraphs=body))])

    def test_a_slant_is_read_off_the_run_that_carries_it(self) -> None:
        doc = self.deck()
        self.assertTrue(self.check(doc, "ppt_text_italic", slide=1, text="倾斜"))
        self.assertFalse(self.check(doc, "ppt_text_italic", slide=1, text="普通"))

    def test_a_negative_slant_has_to_hold_for_every_run(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_text_italic", slide=1, text="普通", expected_italic=False
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_italic", slide=1, expected_italic=False
            )
        )

    def test_an_underline_names_its_line_rather_than_switching_on(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_text_underline", slide=1, text="下划线", expected_underline="dbl"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_underline", slide=1, text="下划线", expected_underline="sng"
            )
        )

    def test_a_run_stating_no_underline_is_not_underlined(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_text_underline", slide=1, text="普通", expected_underline="none"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_text_underline", slide=1, expected_underline="none")
        )

    def test_a_strike_is_read_off_the_run_that_carries_it(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_text_strike", slide=1, text="删除线", expected_strike="sngStrike"
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_text_strike", slide=1, text="普通", expected_strike="noStrike"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_text_strike", slide=1, expected_strike="noStrike")
        )

    def test_a_baseline_shift_is_read_by_its_direction(self) -> None:
        doc = self.deck()
        for text, wanted in (("上标", "superscript"), ("下标", "subscript")):
            with self.subTest(text=text):
                self.assertTrue(
                    self.check(
                        doc,
                        "ppt_text_baseline",
                        slide=1,
                        text=text,
                        expected_baseline=wanted,
                    )
                )
        self.assertFalse(
            self.check(
                doc, "ppt_text_baseline", slide=1, text="上标", expected_baseline="subscript"
            )
        )

    def test_a_run_stating_no_shift_sits_on_the_baseline(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_text_baseline", slide=1, text="普通", expected_baseline="baseline"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_text_baseline", slide=1, expected_baseline="baseline")
        )

    def test_a_value_outside_the_enum_is_not_guessed_at(self) -> None:
        doc = self.deck()
        self.assertFalse(
            self.check(
                doc, "ppt_text_underline", slide=1, text="下划线", expected_underline="double"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_baseline", slide=1, text="上标", expected_baseline="super"
            )
        )


class ParagraphSpacingTests(TextSlideCase):
    def deck(self) -> OpenXmlPackage:
        before = (
            '<a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef>'
            '<a:spcAft><a:spcPts val="1200"/></a:spcAft></a:pPr>'
            "<a:r><a:rPr/><a:t>结论</a:t></a:r></a:p>"
        )
        percent = (
            '<a:p><a:pPr><a:spcBef><a:spcPct val="50000"/></a:spcBef></a:pPr>'
            "<a:r><a:rPr/><a:t>按行</a:t></a:r></a:p>"
        )
        return self.presentation([tree(shape(paragraphs=before + percent))])

    def test_each_side_is_read_off_its_own_element(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_spacing",
                slide=1,
                text="结论",
                side="before",
                expected_points=6,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_spacing",
                slide=1,
                text="结论",
                side="after",
                expected_points=12,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_paragraph_spacing",
                slide=1,
                text="结论",
                side="before",
                expected_points=12,
            )
        )

    def test_spacing_stated_as_a_share_of_the_line_is_not_converted(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(),
                "ppt_paragraph_spacing",
                slide=1,
                text="按行",
                side="before",
                expected_points=6,
            )
        )

    def test_a_paragraph_nothing_spaces_leaves_no_space(self) -> None:
        doc = self.presentation([tree(shape("无间距"))])
        for side in ("before", "after"):
            with self.subTest(side=side):
                self.assertTrue(
                    self.check(
                        doc, "ppt_paragraph_spacing", slide=1, text="无间距",
                        side=side, expected_points=0,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "ppt_paragraph_spacing", slide=1, text="无间距",
                        side=side, expected_points=6,
                    )
                )

    def test_an_unstated_side_takes_what_the_shape_inherits(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(
                        "继承",
                        list_style='<a:lstStyle><a:lvl1pPr><a:spcBef><a:spcPts val="600"/>'
                        "</a:spcBef></a:lvl1pPr></a:lstStyle>",
                    )
                )
            ]
        )
        params = {"slide": 1, "text": "继承", "side": "before"}
        self.assertTrue(self.check(doc, "ppt_paragraph_spacing", expected_points=6, **params))
        self.assertFalse(self.check(doc, "ppt_paragraph_spacing", expected_points=0, **params))

    def test_a_side_outside_the_two_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(),
                "ppt_paragraph_spacing",
                slide=1,
                text="结论",
                side="above",
                expected_points=6,
            )
        )


class ShapeTextAnchorTests(TextSlideCase):
    def deck(self) -> OpenXmlPackage:
        return self.presentation(
            [
                tree(
                    shape("居中", body='anchor="ctr"')
                    + shape("底端", body='anchor="b"')
                    + shape("默认")
                )
            ]
        )

    def test_an_anchor_is_read_off_the_body_that_states_it(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_shape_text_anchor", slide=1, text="居中", expected_anchor="center"
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_text_anchor", slide=1, text="底端", expected_anchor="bottom"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_text_anchor", slide=1, text="居中", expected_anchor="top"
            )
        )

    def test_a_body_stating_no_anchor_holds_its_text_at_the_top(self) -> None:
        self.assertTrue(
            self.check(
                self.deck(),
                "ppt_shape_text_anchor",
                slide=1,
                text="默认",
                expected_anchor="top",
            )
        )

    def test_an_anchor_outside_the_three_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(),
                "ppt_shape_text_anchor",
                slide=1,
                text="居中",
                expected_anchor="ctr",
            )
        )


class SlideCommentTextTests(TextSlideCase):
    def deck(self) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("正文"))],
            comments={
                1: '<p:cm authorId="1" idx="1"><p:text>请核对第三段的数据</p:text></p:cm>'
                '<p:cm authorId="2" idx="2"><p:text>图表配色改成主题色</p:text></p:cm>'
            },
            comment_authors='<p:cmAuthor id="1" name="李明"/>'
            '<p:cmAuthor id="2" name="Zhang Wei"/>',
        )

    def test_a_comment_is_found_by_what_it_says(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(doc, "ppt_slide_comment_text", slide=1, expected_text="核对第三段")
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_comment_text", slide=1, expected_text="删除这一页")
        )

    def test_the_author_is_resolved_through_the_author_list(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(doc, "ppt_slide_comment_text", slide=1, expected_author="李明")
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_comment_text", slide=1, expected_author="王芳")
        )

    def test_the_text_and_the_author_have_to_be_the_same_comment(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc,
                "ppt_slide_comment_text",
                slide=1,
                expected_text="图表配色",
                expected_author="Zhang Wei",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_slide_comment_text",
                slide=1,
                expected_text="图表配色",
                expected_author="李明",
            )
        )

    def test_a_rule_stating_neither_asserts_nothing(self) -> None:
        self.assertFalse(self.check(self.deck(), "ppt_slide_comment_text", slide=1))

    def test_a_slide_with_no_comments_part_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.presentation([tree(shape("正文"))]),
                "ppt_slide_comment_text",
                slide=1,
                expected_text="核对",
            )
        )

class TextSpacingAndBodyTests(TextSlideCase):
    def deck(self) -> OpenXmlPackage:
        spaced = "<a:p>" + styled_run("加宽", spc="150") + styled_run("普通") + "</a:p>"
        return self.presentation(
            [
                tree(
                    shape(paragraphs=spaced, body='lIns="180000" tIns="90000"')
                    + shape(
                        "缩排",
                        body_children='<a:normAutofit fontScale="92500"/>',
                    )
                    + shape("自适应", body_children="<a:spAutoFit/>")
                    + shape("默认")
                )
            ]
        )

    def test_the_spacing_is_read_in_points(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(doc, "ppt_text_spacing", slide=1, text="加宽", expected_points=1.5)
        )
        self.assertFalse(
            self.check(doc, "ppt_text_spacing", slide=1, text="加宽", expected_points=150)
        )

    def test_a_run_stating_no_spacing_reads_as_zero(self) -> None:
        self.assertTrue(
            self.check(
                self.deck(), "ppt_text_spacing", slide=1, text="普通", expected_points=0
            )
        )

    def test_each_inset_is_read_off_its_own_attribute(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc,
                "ppt_shape_text_inset",
                slide=1,
                text="加宽",
                side="left",
                expected_cm=0.5,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_shape_text_inset",
                slide=1,
                text="加宽",
                side="top",
                expected_cm=0.25,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_shape_text_inset",
                slide=1,
                text="加宽",
                side="right",
                expected_cm=0.5,
            )
        )

    def test_each_autofit_is_its_own_child(self) -> None:
        doc = self.deck()
        for text, wanted in (("缩排", "shrink_text"), ("自适应", "resize_shape")):
            with self.subTest(text=text):
                self.assertTrue(
                    self.check(
                        doc,
                        "ppt_shape_text_autofit",
                        slide=1,
                        text=text,
                        expected_autofit=wanted,
                    )
                )
        self.assertFalse(
            self.check(
                doc,
                "ppt_shape_text_autofit",
                slide=1,
                text="缩排",
                expected_autofit="resize_shape",
            )
        )

    def test_a_body_stating_no_autofit_does_not_fit_its_text(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(doc, "ppt_shape_text_autofit", slide=1, text="默认", expected_autofit="none")
        )
        self.assertFalse(
            self.check(
                doc, "ppt_shape_text_autofit", slide=1, text="默认", expected_autofit="shrink_text"
            )
        )

    def test_a_placeholder_fitting_its_text_only_as_its_master_does_answers_neither(self) -> None:
        # PowerPoint shrinks a placeholder its master's body shrinks; LibreOffice
        # draws it unshrunk and saves it with a:noAutofit, so neither answer holds.
        def deck(own: str, inherited: str) -> OpenXmlPackage:
            master = tree(
                shape("", placeholder='<p:ph type="body" idx="1"/>', body_children=inherited)
            )
            return self.presentation(
                [tree(shape("要点", placeholder='<p:ph idx="1"/>', body_children=own))],
                layouts=[tree("")],
                master=master,
            )

        def fits(doc: OpenXmlPackage, autofit: str) -> bool:
            return self.check(doc, "ppt_shape_text_autofit", slide=1, text="要点", expected_autofit=autofit)

        for inherited in ("<a:normAutofit/>", "<a:spAutoFit/>"):
            with self.subTest(inherited=inherited):
                inheriting = deck("", inherited)
                for autofit in ("none", "shrink_text", "resize_shape"):
                    self.assertFalse(fits(inheriting, autofit))
        # The box's own statement decides, as LibreOffice saves it on every body.
        stated = deck("<a:normAutofit/>", "<a:noAutofit/>")
        self.assertTrue(fits(stated, "shrink_text"))
        self.assertFalse(fits(stated, "none"))
        saved = deck("<a:noAutofit/>", "<a:normAutofit/>")
        self.assertTrue(fits(saved, "none"))
        self.assertFalse(fits(saved, "shrink_text"))
        # A master that fits nothing lays its placeholders out alike in both.
        unfitted = deck("", "<a:noAutofit/>")
        self.assertTrue(fits(unfitted, "none"))
        self.assertFalse(fits(unfitted, "shrink_text"))

    def test_an_unstated_inset_is_the_schema_default(self) -> None:
        doc = self.deck()

        def inset(side: str, expected_cm: float) -> bool:
            return self.check(
                doc, "ppt_shape_text_inset", slide=1, text="默认", side=side, expected_cm=expected_cm
            )

        self.assertTrue(inset("left", 0.254))
        self.assertTrue(inset("right", 0.254))
        self.assertTrue(inset("top", 0.127))
        self.assertTrue(inset("bottom", 0.127))
        self.assertFalse(inset("left", 0.5))

class HighlightAndBulletTests(TextSlideCase):
    def test_a_highlight_is_a_fill_behind_the_run(self) -> None:
        body = (
            "<a:p>"
            '<a:r><a:rPr><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr>'
            "<a:t>重点</a:t></a:r>"
            '<a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
            "<a:t>红字</a:t></a:r>"
            "</a:p>"
        )
        doc = self.presentation([tree(shape(paragraphs=body))])
        self.assertTrue(
            self.check(
                doc, "ppt_text_highlight", slide=1, text="重点", expected_color="FFFF00"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_text_highlight", slide=1, text="红字", expected_color="FF0000"
            )
        )

    def test_a_highlight_in_a_theme_slot_answers_for_the_hex_libreoffice_saves_it_as(self) -> None:
        for colour in ('<a:schemeClr val="accent2"/>', '<a:srgbClr val="C0504D"/>'):
            body = f"<a:p><a:r><a:rPr><a:highlight>{colour}</a:highlight></a:rPr><a:t>重点</a:t></a:r></a:p>"
            doc = self.presentation(
                [tree(shape(paragraphs=body))],
                layouts=[tree("")],
                master=tree(""),
                theme=BulletFollowsTextTests.SLOT_THEME,
            )
            with self.subTest(colour=colour):
                for expected in ("accent2", "Accent 2", "C0504D"):
                    self.assertTrue(
                        self.check(doc, "ppt_text_highlight", slide=1, text="重点", expected_color=expected),
                        expected,
                    )
                self.assertFalse(
                    self.check(doc, "ppt_text_highlight", slide=1, text="重点", expected_color="accent1")
                )

    def test_the_bullet_colour_and_size_are_read_off_the_paragraph(self) -> None:
        body = (
            '<a:p><a:pPr><a:buClr><a:srgbClr val="0070C0"/></a:buClr>'
            '<a:buSzPct val="75000"/><a:buChar char="•"/></a:pPr>'
            "<a:r><a:rPr/><a:t>要点</a:t></a:r></a:p>"
            "<a:p><a:r><a:rPr/><a:t>普通</a:t></a:r></a:p>"
        )
        doc = self.presentation([tree(shape(paragraphs=body))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_bullet_color",
                slide=1,
                text="要点",
                expected_color="0070C0",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_bullet_size",
                slide=1,
                text="要点",
                expected_percent=75,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_paragraph_bullet_size",
                slide=1,
                text="要点",
                expected_percent=100,
            )
        )

    def test_a_paragraph_stating_no_bullet_colour_matches_nothing(self) -> None:
        doc = self.presentation([tree(shape("普通"))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_paragraph_bullet_color",
                slide=1,
                text="普通",
                expected_color="0070C0",
            )
        )


class ConnectorTests(TextSlideCase):
    ENDS = shape("起点", identifier="30") + shape("终点", identifier="31")
    """The two shapes the connectors snap to, by the ids their ends record."""

    def test_a_connector_records_the_shapes_it_snaps_to(self) -> None:
        attached = (
            "<p:cxnSp><p:nvCxnSpPr>"
            '<p:cNvPr id="40" name="连接符"/>'
            '<p:cNvCxnSpPr><a:stCxn id="30" idx="3"/><a:endCxn id="31" idx="1"/>'
            "</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>"
            '<p:spPr><a:prstGeom prst="straightConnector1"/></p:spPr></p:cxnSp>'
        )
        doc = self.presentation([tree(self.ENDS + attached)])
        self.assertTrue(self.check(doc, "ppt_connector_endpoints", slide=1))
        self.assertFalse(
            self.check(
                doc,
                "ppt_connector_endpoints",
                slide=1,
                expected_end_attached=False,
            )
        )

    def test_a_connector_snapped_at_one_end_only(self) -> None:
        loose = (
            "<p:cxnSp><p:nvCxnSpPr>"
            '<p:cNvPr id="41" name="半连"/>'
            '<p:cNvCxnSpPr><a:stCxn id="30" idx="3"/></p:cNvCxnSpPr><p:nvPr/>'
            "</p:nvCxnSpPr>"
            '<p:spPr><a:prstGeom prst="straightConnector1"/></p:spPr></p:cxnSp>'
        )
        doc = self.presentation([tree(self.ENDS + loose)])
        self.assertTrue(
            self.check(
                doc,
                "ppt_connector_endpoints",
                slide=1,
                expected_end_attached=False,
            )
        )
        self.assertFalse(self.check(doc, "ppt_connector_endpoints", slide=1))

    def test_a_slide_with_no_connector_matches_nothing(self) -> None:
        doc = self.presentation([tree(shape("正文"))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_connector_endpoints",
                slide=1,
                expected_start_attached=False,
                expected_end_attached=False,
            )
        )


class CapsBulletStartAndThemeTests(TextSlideCase):
    def test_the_casing_is_read_off_the_run(self) -> None:
        body = (
            "<a:p>"
            + styled_run("Small caps ", cap="small")
            + styled_run("all caps ", cap="all")
            + styled_run("As typed")
            + "</a:p>"
        )
        doc = self.presentation([tree(shape(paragraphs=body))])
        self.assertTrue(
            self.check(doc, "ppt_text_caps", slide=1, text="Small caps", expected_caps="small")
        )
        self.assertTrue(
            self.check(doc, "ppt_text_caps", slide=1, text="all caps", expected_caps="all")
        )
        self.assertTrue(
            self.check(doc, "ppt_text_caps", slide=1, text="As typed", expected_caps="none")
        )
        self.assertFalse(
            self.check(doc, "ppt_text_caps", slide=1, expected_caps="none")
        )

    def test_letters_typed_as_capitals_are_drawn_in_capitals(self) -> None:
        def caps(body: str, expected: str, text: str = "A good solo") -> bool:
            doc = self.presentation([tree(shape(paragraphs=f"<a:p>{body}</a:p>"))])
            return self.check(doc, "ppt_text_caps", slide=1, text=text, expected_caps=expected)

        for body in (
            styled_run("A GOOD SOLO 2024"),
            styled_run("A GOOD ") + styled_run("SOLO", cap="small"),
            styled_run("A GOOD ") + styled_run("solo", cap="all"),
        ):
            with self.subTest(body=body):
                self.assertTrue(caps(body, "all"))
                self.assertFalse(caps(body, "none"))
                self.assertFalse(caps(body, "small"))
        typed = styled_run("A") + styled_run(" good NASA solo")
        self.assertTrue(caps(typed, "none", "A good NASA solo"))
        self.assertFalse(caps(typed, "all", "A good NASA solo"))
        mixed = styled_run("A good ") + styled_run("solo", cap="all")
        self.assertFalse(caps(mixed, "all"))
        self.assertFalse(caps(mixed, "none"))

    def test_text_without_cased_letters_answers_no_casing(self) -> None:
        for cap in ("all", "none"):
            doc = self.presentation(
                [tree(shape(paragraphs="<a:p>" + styled_run("全大写 2024", cap=cap) + "</a:p>"))]
            )
            for expected in ("all", "none"):
                with self.subTest(cap=cap, expected=expected):
                    self.assertFalse(
                        self.check(doc, "ppt_text_caps", slide=1, text="全大写", expected_caps=expected)
                    )

    def test_a_numbered_list_states_where_it_starts(self) -> None:
        body = (
            '<a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="5"/></a:pPr>'
            "<a:r><a:rPr/><a:t>第五条</a:t></a:r></a:p>"
            '<a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>'
            "<a:r><a:rPr/><a:t>从头</a:t></a:r></a:p>"
        )
        doc = self.presentation([tree(shape(paragraphs=body))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_bullet_start",
                slide=1,
                text="第五条",
                expected_start=5,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_paragraph_bullet_start",
                slide=1,
                text="从头",
                expected_start=1,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_paragraph_bullet_start",
                slide=1,
                text="从头",
                expected_start=5,
            )
        )

    def test_the_colour_scheme_is_read_by_name_and_by_slot(self) -> None:
        theme = (
            '<a:themeElements><a:clrScheme name="办公室">'
            '<a:dk1><a:srgbClr val="000000"/></a:dk1>'
            '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
            "</a:clrScheme></a:themeElements>"
        )
        doc = self.presentation(
            [tree(shape("甲"))], layouts=[tree("")], master=tree(""), theme=theme
        )
        self.assertTrue(
            self.check(doc, "ppt_theme_color_scheme", expected_name="办公室")
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_theme_color_scheme",
                color_slot="accent1",
                expected_color="4F81BD",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_theme_color_scheme",
                color_slot="accent1",
                expected_color="000000",
            )
        )

    def test_a_scheme_rule_stating_neither_asserts_nothing(self) -> None:
        theme = '<a:themeElements><a:clrScheme name="办公室"/></a:themeElements>'
        doc = self.presentation([tree(shape("甲"))], theme=theme)
        self.assertFalse(self.check(doc, "ppt_theme_color_scheme"))
        self.assertFalse(
            self.check(doc, "ppt_theme_color_scheme", color_slot="accent1")
        )


class WrapSizeAndLockTests(TextSlideCase):
    def test_a_body_stating_nothing_wraps(self) -> None:
        doc = self.presentation(
            [tree(shape("换行") + shape("不换行", body='wrap="none"'))]
        )
        self.assertTrue(self.check(doc, "ppt_shape_text_wrap", slide=1, text="换行"))
        self.assertTrue(
            self.check(
                doc,
                "ppt_shape_text_wrap",
                slide=1,
                text="不换行",
                expected_wrap=False,
            )
        )

    def test_the_slide_size_is_read_in_centimetres(self) -> None:
        doc = self.presentation(
            [tree(shape("甲"))], width=int(25.4 * CM), height=int(19.05 * CM)
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_size", expected_width_cm=25.4)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_size", expected_width_cm=25.4, expected_height_cm=19.05
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_slide_size", expected_width_cm=33.87)
        )
        self.assertFalse(self.check(doc, "ppt_slide_size"))


CORE_TYPE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
FONT_TYPE = f"{R}/font"


def core_properties(body: str) -> dict[str, str]:
    """The package parts that give a deck the core properties ``body`` states."""
    return {
        "_rels/.rels": relationships(relationship("rIdCore", CORE_TYPE, "docProps/core.xml")),
        "docProps/core.xml": (
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            f'xmlns:dc="http://purl.org/dc/elements/1.1/">{body}</cp:coreProperties>'
        ),
    }


class DeckPropertyTests(TextSlideCase):
    def test_one_slide_is_hidden_or_shown(self) -> None:
        doc = self.presentation([tree(""), tree("")], slide_attributes=['show="0"', 'show="1"'])
        self.assertTrue(self.check(doc, "ppt_slide_hidden", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_hidden", slide=1, expected_hidden=False, seed=doc))
        self.assertTrue(self.check(doc, "ppt_slide_hidden", slide=2, expected_hidden=False, seed=doc))
        self.assertFalse(self.check(doc, "ppt_slide_hidden", slide=2))
        # A slide the deck does not reach is neither.
        self.assertFalse(self.check(doc, "ppt_slide_hidden", slide=3))
        self.assertFalse(self.check(doc, "ppt_slide_hidden", slide=3, expected_hidden=False, seed=doc))
        spec = next(spec for spec in text_slide.RULE_SPECS if spec.name == "ppt_slide_hidden")
        self.assertFalse(spec.target(doc, RuleDefinition("r", {"slide": 3}, id="t", error_message="t")))
        unstated = self.presentation([tree("")])
        self.assertTrue(self.check(unstated, "ppt_slide_hidden", slide=1, expected_hidden=False, seed=unstated))

    def test_showing_a_slide_is_not_deleting_it(self) -> None:
        slides = [tree(shape(f"第{number}页")) for number in (1, 2, 3)]
        seed = self.presentation(slides, slide_attributes=["", 'show="0"', ""])
        shown = self.presentation(slides)
        deleted = self.presentation([slides[0], slides[2]])
        retitled = self.presentation([slides[0], tree(shape("另一页")), slides[2]])
        rule = {"slide": 2, "expected_hidden": False}
        self.assertTrue(self.check(shown, "ppt_slide_hidden", seed=seed, **rule))
        # Deleting the hidden slide moves a shown one into its place.
        self.assertFalse(self.check(deleted, "ppt_slide_hidden", seed=seed, **rule))
        # The same task may retitle the slide it shows: it is still that slide.
        self.assertTrue(self.check(retitled, "ppt_slide_hidden", seed=seed, **rule))
        # Without the seed what changed cannot be told.
        self.assertFalse(self.check(shown, "ppt_slide_hidden", **rule))
        self.assertFalse(self.check(seed, "ppt_slide_hidden", seed=seed, **rule))
        # Hiding needs no seed.
        self.assertTrue(self.check(seed, "ppt_slide_hidden", slide=2))
        self.assertEqual(
            next(spec for spec in text_slide.RULE_SPECS if spec.name == "ppt_slide_hidden").adapter.value,
            "rule_context",
        )

    def test_a_resaved_slide_is_the_same_slide(self) -> None:
        def slide(number: str, style: str) -> str:
            table = (
                '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="表格"/><p:cNvGraphicFramePr/>'
                "<p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData "
                'uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr>'
                f"<a:tableStyleId>{style}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w=\"100\"/>"
                '</a:tblGrid><a:tr h="100"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>单元格</a:t></a:r>'
                "</a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
            )
            field = f'<a:p>{NUMBER_FIELD.replace("&lt;#&gt;", number)}</a:p>'
            return tree(shape("正文") + shape(paragraphs=field) + table)

        style = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
        seed = self.presentation(
            [slide("1", style), slide("2", style)], slide_attributes=["", 'show="0"']
        )
        resaved = self.presentation([slide("1", ""), slide("2", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}")])
        self.assertTrue(
            self.check(resaved, "ppt_slide_hidden", slide=2, expected_hidden=False, seed=seed)
        )
        self.assertTrue(self.check(resaved, "ppt_slides_duplicate", first_slide=1, second_slide=2))

    def test_a_slide_resaved_with_its_objects_reordered_is_the_same_slide(self) -> None:
        date = shape(
            placeholder='<p:ph type="dt" idx="10"/>',
            paragraphs='<a:p><a:fld id="{559BB7D5-B7E1-41E2-B92C-DC6EA775136C}" type="datetime1">'
            "<a:rPr/><a:t>2026/10/4</a:t></a:fld></a:p>",
            identifier="4",
        )
        number = shape(
            placeholder='<p:ph type="sldNum" idx="12"/>',
            paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>",
            identifier="5",
        )
        title = shape("议程", identifier="2")
        body = shape("第一项", identifier="3")
        first = tree(shape("封面"))
        seed = self.presentation(
            [first, tree(title + date + number + body)], slide_attributes=["", 'show="0"']
        )
        rule = {"slide": 2, "expected_hidden": False}
        # LibreOffice writes the date and slide-number placeholders after the other objects.
        resaved = self.presentation([first, tree(title + body + number + date)])
        self.assertTrue(self.check(resaved, "ppt_slide_hidden", seed=seed, **rule))
        # The footer placeholders an application adds or drops do not tell the slides apart.
        bare = self.presentation([first, tree(body + title)])
        self.assertTrue(self.check(bare, "ppt_slide_hidden", seed=seed, **rule))
        # Rewording one of its objects leaves it the same slide.
        retold = self.presentation([first, tree(title + shape("第二项", identifier="3") + date)])
        self.assertTrue(self.check(retold, "ppt_slide_hidden", seed=seed, **rule))
        copies = self.presentation([tree(title + body + date), tree(body + number + title)])
        self.assertTrue(self.check(copies, "ppt_slides_duplicate", first_slide=1, second_slide=2))

    def test_text_in_a_hidden_object_is_not_on_the_slide(self) -> None:
        hidden = shape("茶点 2026-09-28", identifier="3").replace('descr="">', 'descr="" hidden="1">')
        seed = self.presentation([tree(shape("今天卖饼干", identifier="2"))])
        doc = self.presentation([tree(shape("今天卖", identifier="2") + hidden)])
        self.assertFalse(
            self.check(doc, "ppt_text_replaced", seed=seed, old_text="饼干", new_text="茶点")
        )
        self.assertFalse(self.check(doc, "ppt_slide_shows_date", slide=1, date_order="any"))
        shown = self.presentation([tree(shape("今天卖茶点", identifier="2"))])
        self.assertTrue(
            self.check(shown, "ppt_text_replaced", seed=seed, old_text="饼干", new_text="茶点")
        )

    def test_an_object_powerpoint_does_not_draw_does_not_tell_slides_apart(self) -> None:
        hidden = shape("草稿批注", identifier="6").replace('descr="">', 'descr="" hidden="1">', 1)
        title = shape("议程", identifier="2")
        seed = self.presentation(
            [tree(shape("封面")), tree(title + hidden)], slide_attributes=["", 'show="0"']
        )
        rule = {"slide": 2, "expected_hidden": False}
        cleaned = self.presentation([tree(shape("封面")), tree(title)])
        self.assertTrue(self.check(cleaned, "ppt_slide_hidden", seed=seed, **rule))
        copies = self.presentation([tree(title + hidden), tree(title)])
        self.assertTrue(self.check(copies, "ppt_slides_duplicate", first_slide=1, second_slide=2))
        shown = shape("草稿批注", identifier="6")
        drafted = self.presentation([tree(title + shown), tree(title)])
        self.assertFalse(self.check(drafted, "ppt_slides_duplicate", first_slide=1, second_slide=2))


    def test_document_properties_are_read_from_the_core_part(self) -> None:
        doc = self.presentation(
            [tree("")],
            parts=core_properties(
                "<dc:title>Quarterly Review</dc:title><dc:creator>Li Ming</dc:creator>"
                "<cp:keywords>sales; 2026, review</cp:keywords>"
            ),
        )
        check = self.check
        self.assertTrue(check(doc, "ppt_document_property", property="title", expected_text="quarterly  review"))
        self.assertFalse(check(doc, "ppt_document_property", property="title", expected_text="Review"))
        self.assertTrue(
            check(doc, "ppt_document_property", property="title", expected_text="Review", relation="contains")
        )
        self.assertTrue(check(doc, "ppt_document_property", property="author", expected_text="Li Ming"))
        self.assertFalse(check(doc, "ppt_document_property", property="subject", expected_text="Li Ming"))
        # LibreOffice writes the keywords back separated by spaces: the same keywords.
        self.assertTrue(check(doc, "ppt_document_property", property="keywords", expected_text="review 2026 sales"))
        self.assertTrue(
            check(doc, "ppt_document_property", property="keywords", expected_text="2026", relation="contains")
        )
        self.assertFalse(check(doc, "ppt_document_property", property="keywords", expected_text="sales"))

    def test_a_core_part_nothing_names_is_not_read(self) -> None:
        parts = core_properties("<dc:title>Report</dc:title>")
        del parts["_rels/.rels"]
        doc = self.presentation([tree("")], parts=parts)
        self.assertFalse(self.check(doc, "ppt_document_property", property="title", expected_text="Report"))


class DateUpdateAndPointSpacingTests(TextSlideCase):
    FIELD = '<a:p><a:fld id="{1}" type="datetime1"><a:rPr lang="zh-CN"/><a:t>2026/9/28</a:t></a:fld></a:p>'
    TYPED = "<a:p><a:r><a:rPr/><a:t>2026年9月28日</a:t></a:r></a:p>"

    def test_a_date_field_updates_and_typed_text_stays(self) -> None:
        field = self.presentation([tree(shape(paragraphs=self.FIELD))])
        typed = self.presentation([tree(shape(paragraphs=self.TYPED))])
        both = self.presentation([tree(shape(paragraphs=self.FIELD + self.TYPED))])
        for doc, automatic, fixed in ((field, True, False), (typed, False, True), (both, True, False)):
            with self.subTest(automatic=automatic, fixed=fixed):
                self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1))
                self.assertIs(self.check(doc, "ppt_slide_shows_date", slide=1, update="automatic"), automatic)
                self.assertIs(self.check(doc, "ppt_slide_shows_date", slide=1, update="fixed"), fixed)
        self.assertFalse(self.check(typed, "ppt_slide_shows_date", slide=1, update="sometimes"))

    def test_line_spacing_is_asked_as_a_multiple_or_in_points(self) -> None:
        fixed = paragraph("Exact", properties='<a:pPr><a:lnSpc><a:spcPts val="1800"/></a:lnSpc></a:pPr>')
        relative = paragraph("Relative", properties='<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>')
        doc = self.presentation([tree(shape(paragraphs=fixed + relative) + shape("Plain", identifier="11"))])
        spacing = "ppt_paragraph_line_spacing"
        self.assertTrue(self.check(doc, spacing, slide=1, text="Exact", expected_points=18))
        self.assertFalse(self.check(doc, spacing, slide=1, text="Exact", expected_points=12))
        self.assertFalse(self.check(doc, spacing, slide=1, text="Exact", expected_multiple=1))
        self.assertTrue(self.check(doc, spacing, slide=1, text="Relative", expected_multiple=1.5))
        self.assertFalse(self.check(doc, spacing, slide=1, text="Relative", expected_points=18))
        # A paragraph nothing gives a spacing is single-spaced.
        self.assertTrue(self.check(doc, spacing, slide=1, text="Plain", expected_multiple=1))
        self.assertFalse(self.check(doc, spacing, slide=1, text="Plain", expected_points=12))
        self.assertFalse(self.check(doc, spacing, slide=1, text="Exact", expected_points=18, expected_multiple=1))

    def test_every_paragraph_that_shows_text_has_the_spacing(self) -> None:
        spacing = "ppt_paragraph_line_spacing"
        spaced = paragraph("要点一", properties='<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>')
        seed = self.presentation([tree(shape(paragraphs=spaced))])
        self.assertFalse(self.check(seed, spacing, slide=1, expected_multiple=1))
        # An added empty paragraph draws no spacing, so it neither meets "single" nor spoils "1.5".
        emptied = self.presentation([tree(shape(paragraphs=spaced + "<a:p/>"))])
        self.assertFalse(self.check(emptied, spacing, slide=1, expected_multiple=1))
        self.assertTrue(self.check(emptied, spacing, slide=1, expected_multiple=1.5))
        # An unrelated new text box does not stand for the paragraph left at 1.5.
        boxed = self.presentation([tree(shape(paragraphs=spaced) + shape("备注", identifier="11"))])
        self.assertFalse(self.check(boxed, spacing, slide=1, expected_multiple=1))
        self.assertFalse(self.check(boxed, spacing, slide=1, expected_multiple=1.5))
        # Setting the paragraph single is the edit that is rewarded.
        single = self.presentation([tree(shape(paragraphs=paragraph("要点一") + "<a:p/>") + shape("备注", identifier="11"))])
        self.assertTrue(self.check(single, spacing, slide=1, expected_multiple=1))
        blank = self.presentation([tree(shape(paragraphs="<a:p/>"))])
        self.assertFalse(self.check(blank, spacing, slide=1, expected_multiple=1))


if __name__ == "__main__":
    unittest.main()


def hlink(
    kind: str = "hlinkClick",
    *,
    rid: str = "",
    action: str = "",
    tooltip: str = "",
) -> str:
    """One link element, as PowerPoint writes it on a shape or on a run."""
    attributes = f' r:id="{rid}"' if rid else ""
    attributes += f' action="{action}"' if action else ""
    attributes += f' tooltip="{tooltip}"' if tooltip else ""
    return f"<a:{kind}{attributes}/>"


def linked_run(text: str, link: str) -> str:
    """One run of text carrying a link of its own."""
    return f"<a:r><a:rPr>{link}</a:rPr><a:t>{text}</a:t></a:r>"


SLIDE_JUMP = "ppaction://hlinksldjump"


class HyperlinkCase(TextSlideCase):
    """A three-slide deck whose first slide is a contents page."""

    def deck(
        self,
        shapes: str,
        *,
        rels: str = "",
    ) -> OpenXmlPackage:
        return self.presentation(
            [tree(shapes), tree(shape("第一章")), tree(shape("第二章"))],
            slide_rels=[rels],
        )


class HyperlinkTargetSlideTests(HyperlinkCase):
    def contents(self) -> OpenXmlPackage:
        body = (
            "<a:p>"
            + linked_run("第一章", hlink(rid="rIdA", action=SLIDE_JUMP))
            + "</a:p><a:p>"
            + linked_run("第二章", hlink(rid="rIdB", action=SLIDE_JUMP))
            + "</a:p>"
        )
        return self.deck(
            shape(paragraphs=body),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml")
            + relationship("rIdB", SLIDE_TYPE, "slide3.xml"),
        )

    def test_each_entry_answers_the_slide_it_lands_on(self) -> None:
        doc = self.contents()
        self.assertTrue(
            self.check(doc, "ppt_hyperlink_target_slide", slide=1, expected_slide=2)
        )
        self.assertTrue(
            self.check(doc, "ppt_hyperlink_target_slide", slide=1, expected_slide=3)
        )
        self.assertFalse(
            self.check(doc, "ppt_hyperlink_target_slide", slide=1, expected_slide=1)
        )

    def test_a_slide_past_the_deck_is_not_a_destination(self) -> None:
        self.assertFalse(
            self.check(
                self.contents(), "ppt_hyperlink_target_slide", slide=1, expected_slide=9
            )
        )

    def test_a_link_leaving_the_deck_lands_on_no_slide(self) -> None:
        doc = self.deck(
            shape(name="按钮", hyperlink=hlink(rid="rIdWeb")),
            rels=relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com", mode="External"),
        )
        self.assertFalse(
            self.check(doc, "ppt_hyperlink_target_slide", slide=1, expected_slide=2)
        )

    def test_a_deck_with_no_link_answers_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(shape("目录")),
                "ppt_hyperlink_target_slide",
                slide=1,
                expected_slide=2,
            )
        )


class HyperlinkShowActionTests(HyperlinkCase):
    def book(self, action: str) -> OpenXmlPackage:
        return self.deck(shape(name="按钮", hyperlink=hlink(action=action)))

    def test_each_command_is_read_as_a_whole_word(self) -> None:
        for key, written in (
            ("next", "nextslide"),
            ("previous", "previousslide"),
            ("first", "firstslide"),
            ("last", "lastslide"),
            ("end_show", "endshow"),
        ):
            with self.subTest(key=key):
                doc = self.book(f"ppaction://hlinkshowjump?jump={written}")
                self.assertTrue(
                    self.check(
                        doc, "ppt_hyperlink_show_action", slide=1, expected_action=key
                    )
                )
                self.assertFalse(
                    self.check(
                        doc,
                        "ppt_hyperlink_show_action",
                        slide=1,
                        expected_action="first" if key != "first" else "last",
                    )
                )

    def test_a_slide_jump_is_not_a_show_command(self) -> None:
        self.assertFalse(
            self.check(
                self.book(SLIDE_JUMP),
                "ppt_hyperlink_show_action",
                slide=1,
                expected_action="next",
            )
        )

    def test_a_command_the_rule_cannot_read_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.book("ppaction://hlinkshowjump?jump=endshow"),
                "ppt_hyperlink_show_action",
                slide=1,
                expected_action="__not_a_command__",
            )
        )


class HyperlinkOnTextTests(HyperlinkCase):
    def book(self) -> OpenXmlPackage:
        body = (
            "<a:p>"
            + linked_run("第一章", hlink(rid="rIdA", action=SLIDE_JUMP))
            + "<a:r><a:t>未链接</a:t></a:r></a:p>"
        )
        return self.deck(
            shape(paragraphs=body),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml"),
        )

    def test_the_linked_words_are_the_ones_that_answer(self) -> None:
        doc = self.book()
        self.assertTrue(
            self.check(doc, "ppt_hyperlink_on_text", slide=1, expected_text="第一章")
        )
        self.assertFalse(
            self.check(doc, "ppt_hyperlink_on_text", slide=1, expected_text="未链接")
        )

    def test_a_link_on_the_object_is_not_a_link_on_its_text(self) -> None:
        doc = self.deck(
            shape("第一章", name="按钮", hyperlink=hlink(rid="rIdA", action=SLIDE_JUMP)),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml"),
        )
        self.assertFalse(
            self.check(doc, "ppt_hyperlink_on_text", slide=1, expected_text="第一章")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_hyperlink_on_text", slide=1, expected_text="第一章",
                expected_present=False,
            )
        )


class HyperlinkExternalKindTests(HyperlinkCase):
    def book(self, target: str) -> OpenXmlPackage:
        return self.deck(
            shape(name="按钮", hyperlink=hlink(rid="rIdX")),
            rels=relationship("rIdX", HYPERLINK_TYPE, target, mode="External"),
        )

    def test_the_three_kinds_are_told_apart_by_their_scheme(self) -> None:
        for target, kind in (
            ("https://example.com", "web"),
            ("mailto:teacher@example.com", "email"),
            ("../附件/说明.docx", "file"),
        ):
            with self.subTest(kind=kind):
                doc = self.book(target)
                self.assertTrue(
                    self.check(
                        doc, "ppt_hyperlink_external_kind", slide=1, expected_kind=kind
                    )
                )
                other = "file" if kind != "file" else "web"
                self.assertFalse(
                    self.check(
                        doc, "ppt_hyperlink_external_kind", slide=1, expected_kind=other
                    )
                )

    def test_a_link_inside_the_deck_is_of_no_external_kind(self) -> None:
        doc = self.deck(
            shape(name="按钮", hyperlink=hlink(rid="rIdA", action=SLIDE_JUMP)),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml"),
        )
        for kind in ("web", "email", "file"):
            with self.subTest(kind=kind):
                self.assertFalse(
                    self.check(
                        doc, "ppt_hyperlink_external_kind", slide=1, expected_kind=kind
                    )
                )

    def test_the_destination_itself_can_be_named(self) -> None:
        doc = self.book("https://example.com/")
        self.assertTrue(
            self.check(
                doc, "ppt_hyperlink_external_kind", slide=1, expected_kind="web",
                expected_target="https://example.com",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_hyperlink_external_kind", slide=1, expected_kind="web",
                expected_target="https://other.example",
            )
        )

    def test_a_mail_link_is_named_by_the_address_it_writes_to(self) -> None:
        for target in (
            "mailto:Review@ClearVoice.example",
            "MAILTO:review@clearvoice.example?subject=Draft%20notes",
            "mailto:review%40clearvoice.example",
        ):
            with self.subTest(target=target):
                doc = self.book(target)
                for expected in ("review@clearvoice.example", "mailto:review@clearvoice.example"):
                    self.assertTrue(
                        self.check(
                            doc, "ppt_hyperlink_external_kind", slide=1,
                            expected_kind="email", expected_target=expected,
                        )
                    )

    def test_a_mail_link_to_someone_else_or_to_nobody_is_not_the_address(self) -> None:
        for target in (
            "mailto:other@clearvoice.example",
            "mailto:review@clearvoice.example,other@clearvoice.example",
            "mailto:review@clearvoice.example.org",
            "mailto:",
        ):
            with self.subTest(target=target):
                self.assertFalse(
                    self.check(
                        self.book(target), "ppt_hyperlink_external_kind", slide=1,
                        expected_kind="email", expected_target="review@clearvoice.example",
                    )
                )
        self.assertFalse(
            self.check(
                self.book("mailto:"), "ppt_hyperlink_external_kind", slide=1,
                expected_kind="email", expected_target="mailto:",
            )
        )


class HyperlinkCountTests(HyperlinkCase):
    def contents(self) -> OpenXmlPackage:
        body = (
            "<a:p>"
            + linked_run("第一章", hlink(rid="rIdA", action=SLIDE_JUMP))
            + "</a:p><a:p>"
            + linked_run("第二章", hlink(rid="rIdB", action=SLIDE_JUMP))
            + "</a:p>"
        )
        return self.deck(
            shape(paragraphs=body),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml")
            + relationship("rIdB", SLIDE_TYPE, "slide3.xml"),
        )

    def test_every_clickable_link_is_counted(self) -> None:
        doc = self.contents()
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=2))
        self.assertFalse(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=3))

    def test_a_slide_with_no_link_counts_none(self) -> None:
        self.assertTrue(
            self.check(
                self.deck(shape("目录")), "ppt_hyperlink_count", slide=1, expected_count=0
            )
        )

    def test_a_rule_stating_no_count_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(self.contents(), "ppt_hyperlink_count", slide=1)
        )

    def test_every_comparison_the_contract_offers_is_one_the_rule_reads(self) -> None:
        contracts = json.loads(
            (Path(__file__).parents[2] / "taskgen/core/rule_contracts/contracts/ppt/slide_links_comments.json")
            .read_text(encoding="utf-8")
        )["contracts"]
        contract = next(item for item in contracts if item["name"] == "ppt_hyperlink_count")
        doc = self.contents()
        answers = {"equals": (2, True), "greater_or_equal": (1, True), "less_or_equal": (1, False)}
        for comparison in contract["params_schema"]["properties"]["count_comparison"]["enum"]:
            expected_count, answer = answers[comparison]
            with self.subTest(comparison=comparison):
                self.assertIs(
                    self.check(
                        doc, "ppt_hyperlink_count", slide=1,
                        expected_count=expected_count, count_comparison=comparison,
                    ),
                    answer,
                )


SHOW_JUMP = "ppaction://hlinkshowjump?jump="


class DistinctLinkCountTests(HyperlinkCase):
    """A link is counted once however many runs PowerPoint splits its text into."""

    def test_one_phrase_split_into_runs_is_one_link(self) -> None:
        link = hlink(rid="rIdA", action=SLIDE_JUMP)
        body = "<a:p>" + linked_run("第", link) + linked_run("1", link) + linked_run("章", link) + "</a:p>"
        doc = self.deck(
            shape(paragraphs=body), rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml")
        )
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=1))

    def test_adjacent_runs_going_to_different_places_are_two_links(self) -> None:
        body = (
            "<a:p>" + linked_run("第一章", hlink(rid="rIdA", action=SLIDE_JUMP))
            + linked_run("第二章", hlink(rid="rIdB", action=SLIDE_JUMP)) + "</a:p>"
        )
        doc = self.deck(
            shape(paragraphs=body),
            rels=relationship("rIdA", SLIDE_TYPE, "slide2.xml")
            + relationship("rIdB", SLIDE_TYPE, "slide3.xml"),
        )
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=2))

    def test_a_link_that_does_nothing_is_not_counted(self) -> None:
        doc = self.deck(
            shape("按钮", hyperlink=hlink(action="ppaction://noaction"))
            + shape("下一页", hyperlink=hlink(action=SHOW_JUMP + "nextslide"))
        )
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=1))

    def test_without_a_slide_the_deck_total_is_counted(self) -> None:
        doc = self.presentation(
            [
                tree(shape("下一页", hyperlink=hlink(action=SHOW_JUMP + "nextslide"))),
                tree(shape("下一页", hyperlink=hlink(action=SHOW_JUMP + "nextslide"))),
                tree(shape("结束")),
            ]
        )
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", expected_count=2))
        self.assertFalse(self.check(doc, "ppt_hyperlink_count", expected_count=0))


class ShowJumpLandingTests(HyperlinkCase):
    """A show jump lands on a slide, counted from the slide that shows it."""

    def jump(self, command: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("封面")), tree(shape("跳转", name="跳转", hyperlink=hlink(action=SHOW_JUMP + command))),
             tree(shape("第二章")), tree(shape("结束"))]
        )

    def test_first_last_next_and_previous_land_on_their_slides(self) -> None:
        for command, landing in (("firstslide", 1), ("lastslide", 4), ("nextslide", 3), ("previousslide", 1)):
            with self.subTest(command=command):
                doc = self.jump(command)
                self.assertTrue(
                    self.check(doc, "ppt_hyperlink_target_slide", slide=2, shape_name="跳转", expected_slide=landing)
                )
                self.assertFalse(
                    self.check(doc, "ppt_hyperlink_target_slide", slide=2, shape_name="跳转", expected_slide=2)
                )

    def test_next_and_previous_pass_over_hidden_slides(self) -> None:
        link = hlink(action=SHOW_JUMP + "{command}")
        slides = [tree(shape("封面")), tree(shape("隐藏")), tree(shape("跳转", name="跳转", hyperlink=link)),
                  tree(shape("隐藏")), tree(shape("结束"))]
        hidden = ["", 'show="0"', "", 'show="0"', ""]
        for command, landing in (("nextslide", 5), ("previousslide", 1)):
            with self.subTest(command=command):
                doc = self.presentation(
                    [body.replace("{command}", command) for body in slides], slide_attributes=hidden
                )
                self.assertTrue(
                    self.check(doc, "ppt_hyperlink_target_slide", slide=3, shape_name="跳转", expected_slide=landing)
                )
        doc = self.presentation(
            [tree(shape("封面")), tree(shape("下一页", hyperlink=hlink(action=SHOW_JUMP + "nextslide"))),
             tree(shape("隐藏"))],
            slide_attributes=["", "", 'show="0"'],
        )
        for landing in (1, 2, 3):
            self.assertFalse(self.check(doc, "ppt_hyperlink_target_slide", slide=2, expected_slide=landing))

    def test_a_next_slide_jump_on_the_last_slide_lands_nowhere(self) -> None:
        doc = self.presentation(
            [tree(shape("封面")), tree(shape("下一页", hyperlink=hlink(action=SHOW_JUMP + "nextslide")))]
        )
        for landing in (1, 2, 3):
            self.assertFalse(self.check(doc, "ppt_hyperlink_target_slide", slide=2, expected_slide=landing))

    def test_a_jump_to_the_first_or_last_slide_does_what_first_or_last_does(self) -> None:
        for target, first, last in (("slide1.xml", True, False), ("slide3.xml", False, True), ("slide2.xml", False, False)):
            with self.subTest(target=target):
                doc = self.deck(
                    shape("跳转", hyperlink=hlink(rid="rIdJump", action=SLIDE_JUMP)),
                    rels=relationship("rIdJump", SLIDE_TYPE, target),
                )
                self.assertIs(self.check(doc, "ppt_hyperlink_show_action", slide=1, expected_action="first"), first)
                self.assertIs(self.check(doc, "ppt_hyperlink_show_action", slide=1, expected_action="last"), last)
                self.assertFalse(self.check(doc, "ppt_hyperlink_show_action", slide=1, expected_action="next"))


MASTER_BUTTON = (
    '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Action Button: Forward or Next 1">'
    '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr>'
    "<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>"
    '<a:prstGeom prst="actionButtonForwardNext"><a:avLst/></a:prstGeom></p:spPr></p:sp>'
)
"""An action button placed on the slide master, as PowerPoint writes one."""


class MasterLinkTests(HyperlinkCase):
    """A link on the layout's or master's background graphics is clicked on the slide."""

    def deck_with_master(self, master_shapes: str, *, slide_attributes: list[str] | None = None,
                         master_rels: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("第一页")), tree(shape("第二页")), tree(shape("第三页"))],
            layouts=[tree("")],
            master=tree(master_shapes),
            master_rels=master_rels,
            slide_attributes=slide_attributes,
        )

    def test_a_master_action_button_is_on_every_slide_showing_the_master(self) -> None:
        doc = self.deck_with_master(MASTER_BUTTON)
        self.assertTrue(self.check(doc, "ppt_hyperlink_show_action", slide=2, expected_action="next"))
        self.assertTrue(self.check(doc, "ppt_hyperlink_target_slide", slide=2, expected_slide=3))
        self.assertTrue(self.check(doc, "ppt_slide_hyperlink_action", slide=2, expected_action="nextslide"))
        self.assertTrue(self.check(doc, "ppt_shape_hyperlink", slide=2))
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=2, expected_count=1))

    def test_a_slide_hiding_background_graphics_shows_no_master_button(self) -> None:
        doc = self.deck_with_master(MASTER_BUTTON, slide_attributes=["", 'showMasterSp="0"'])
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=2, expected_count=0))

    def test_a_master_link_is_resolved_through_the_masters_relationships(self) -> None:
        button = MASTER_BUTTON.replace(
            'r:id="" action="ppaction://hlinkshowjump?jump=nextslide"',
            f'r:id="rIdJump" action="{SLIDE_JUMP}"',
        )
        doc = self.deck_with_master(
            button, master_rels=relationship("rIdJump", SLIDE_TYPE, "../slides/slide3.xml")
        )
        self.assertTrue(self.check(doc, "ppt_hyperlink_target_slide", slide=1, expected_slide=3))
        self.assertTrue(self.check(doc, "ppt_hyperlink_show_action", slide=1, expected_action="last"))


class HyperlinkNegationTests(HyperlinkCase):
    """Removing a link is not answered by deleting what carried it."""

    def test_unlinking_text_requires_the_text_to_be_shown(self) -> None:
        unlinked = self.deck(shape("官网"))
        self.assertTrue(self.check(unlinked, "ppt_hyperlink_on_text", slide=1, expected_text="官网", expected_present=False))
        deleted = self.deck(shape("目录"))
        self.assertFalse(self.check(deleted, "ppt_hyperlink_on_text", slide=1, expected_text="官网", expected_present=False))

    def test_unlinking_an_object_requires_the_object_to_be_drawn(self) -> None:
        unlinked = self.deck(shape("去第三页", name="跳转"))
        self.assertTrue(
            self.check(unlinked, "ppt_shape_hyperlink", slide=1, shape_name="跳转", expected_present=False, seed=unlinked)
        )
        deleted = self.deck(shape("目录", name="目录"))
        self.assertFalse(
            self.check(deleted, "ppt_shape_hyperlink", slide=1, shape_name="跳转", expected_present=False, seed=deleted)
        )


class LinkAddressSpellingTests(HyperlinkCase):
    """An address is compared as a reader sees it, however the file spells it."""

    def linked(self, target: str) -> OpenXmlPackage:
        return self.deck(
            shape(paragraphs="<a:p>" + linked_run("链接", hlink(rid="rIdWeb")) + "</a:p>"),
            rels=relationship("rIdWeb", HYPERLINK_TYPE, target, mode="External"),
        )

    def test_percent_escapes_are_decoded(self) -> None:
        doc = self.linked("https://example.com/%E4%B8%AD%E6%96%87%E9%A1%B5")
        self.assertTrue(self.check(doc, "ppt_shape_hyperlink", slide=1, expected_url="https://example.com/中文页"))
        spaced = self.linked("https://example.com/my%20page")
        self.assertTrue(self.check(spaced, "ppt_shape_hyperlink", slide=1, expected_url="example.com/my page"))

    def test_a_mail_link_is_its_recipients(self) -> None:
        doc = self.linked("mailto:boss@example.com?subject=Hi")
        self.assertTrue(self.check(doc, "ppt_shape_hyperlink", slide=1, expected_url="boss@example.com"))
        self.assertFalse(self.check(doc, "ppt_shape_hyperlink", slide=1, expected_url="boss@example.org"))

    def test_a_relative_file_link_rewritten_absolute_by_libreoffice_still_names_the_file(self) -> None:
        doc = self.linked("file:///tmp/out/docs/report.docx")
        for expected in ("report.docx", "docs/report.docx", "/tmp/out/docs/report.docx"):
            with self.subTest(expected=expected):
                self.assertTrue(
                    self.check(doc, "ppt_hyperlink_external_kind", slide=1, expected_kind="file", expected_target=expected)
                )
        self.assertFalse(
            self.check(doc, "ppt_hyperlink_external_kind", slide=1, expected_kind="file", expected_target="port.docx")
        )
        self.assertFalse(self.check(doc, "ppt_shape_hyperlink", slide=1, expected_url="https://report.docx"))


class HyperlinkScopeTests(HyperlinkCase):
    """A name narrows the links to the object that answers to it."""

    def test_a_named_object_answers_only_for_its_own_links(self) -> None:
        shapes = (
            shape("开始探索", name="TextBox 2", identifier="2")
            + shape(
                "返回目录",
                name="TextBox 3",
                identifier="3",
                hyperlink=hlink(rid="rIdA", action=SLIDE_JUMP, tooltip="打开目录"),
            )
            + shape(
                "简介",
                name="TextBox 4",
                identifier="4",
                hyperlink=hlink(rid="rIdWeb"),
            )
        )
        doc = self.deck(
            shapes,
            rels=relationship("rIdA", SLIDE_TYPE, "slide3.xml")
            + relationship(
                "rIdWeb", HYPERLINK_TYPE, "https://example.com/brief", mode="External"
            ),
        )
        for name, params in (
            ("ppt_hyperlink_target_slide", {"expected_slide": 3}),
            ("ppt_hyperlink_external_kind", {"expected_kind": "web"}),
        ):
            with self.subTest(rule=name):
                self.assertFalse(
                    self.check(doc, name, slide=1, shape_name="开始探索", **params)
                )
        self.assertTrue(
            self.check(
                doc, "ppt_hyperlink_target_slide", slide=1, shape_name="返回目录",
                expected_slide=3,
            )
        )

    def test_a_link_to_the_site_root_or_to_nowhere_is_not_the_address(self) -> None:
        wanted = "https://github.com/asteria-lab/orbit-sandbox"
        dangling = self.deck(shape("沙盒", name="沙盒", hyperlink=hlink(rid="rId99")))
        root = self.deck(
            shape("沙盒", name="沙盒", hyperlink=hlink(rid="rIdWeb")),
            rels=relationship("rIdWeb", HYPERLINK_TYPE, "https://github.com/", mode="External"),
        )
        exact = self.deck(
            shape("沙盒", name="沙盒", hyperlink=hlink(rid="rIdWeb")),
            rels=relationship(
                "rIdWeb", HYPERLINK_TYPE, "http://GitHub.com/asteria-lab/orbit-sandbox/",
                mode="External",
            ),
        )
        for doc, found in ((dangling, False), (root, False), (exact, True)):
            with self.subTest(found=found):
                self.assertIs(
                    self.check(
                        doc, "ppt_shape_hyperlink", slide=1, shape_name="沙盒",
                        expected_url=wanted,
                    ),
                    found,
                )
                self.assertIs(
                    self.check(
                        doc, "ppt_hyperlink_external_kind", slide=1, shape_name="沙盒",
                        expected_kind="web", expected_target=wanted,
                    ),
                    found,
                )


class WordArtEffectTests(TextSlideCase):
    TEXT = "感谢聆听"

    def wordart(self, run_properties: str = "", *, name: str = "TextBox 3", body: str = "") -> OpenXmlPackage:
        paragraphs = (
            f"<a:p><a:r><a:rPr sz=\"3600\">{run_properties}</a:rPr>"
            f"<a:t>{self.TEXT}</a:t></a:r></a:p>"
        )
        return self.presentation(
            [tree(shape(name=name, paragraphs=paragraphs, body_children=body))]
        )

    def test_markup_that_draws_nothing_is_plain_text(self) -> None:
        for label, doc in (
            ("empty effect list", self.wordart("<a:effectLst/>")),
            (
                "glow of radius 0",
                self.wordart('<a:effectLst><a:glow rad="0"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>'),
            ),
            (
                "transparent shadow",
                self.wordart(
                    '<a:effectLst><a:outerShdw blurRad="38100" dist="38100"><a:srgbClr val="000000">'
                    '<a:alpha val="0"/></a:srgbClr></a:outerShdw></a:effectLst>'
                ),
            ),
            ("recorded name", self.wordart(name="WordArt 1")),
            ("invisible outline", self.wordart('<a:ln w="12700"><a:noFill/></a:ln>')),
            ("no transform", self.wordart(body='<a:prstTxWarp prst="textNoShape"/>')),
        ):
            with self.subTest(label):
                self.assertFalse(
                    self.check(doc, "ppt_wordart_text", slide=1, expected_text=self.TEXT)
                )
                self.assertFalse(
                    self.check(
                        doc, "ppt_wordart_font_size", slide=1, text=self.TEXT,
                        expected_size_pt=36,
                    )
                )

    def test_an_effect_the_letters_show_is_wordart(self) -> None:
        for label, doc in (
            (
                "shadow",
                self.wordart(
                    '<a:effectLst><a:outerShdw blurRad="38100" dist="38100">'
                    '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>'
                ),
            ),
            (
                "outline",
                self.wordart(
                    '<a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/>'
                    "</a:solidFill></a:ln>"
                ),
            ),
            ("warp", self.wordart(body='<a:prstTxWarp prst="textWave1"/>')),
        ):
            with self.subTest(label):
                self.assertTrue(
                    self.check(doc, "ppt_wordart_text", slide=1, expected_text=self.TEXT)
                )

    def test_a_gradient_of_one_colour_draws_solid_text(self) -> None:
        def gradient(*colours: str) -> str:
            stops = "".join(
                f'<a:gs pos="{index * 100000}"><a:srgbClr val="{colour}"/></a:gs>'
                for index, colour in enumerate(colours)
            )
            return f'<a:gradFill><a:gsLst>{stops}</a:gsLst><a:lin ang="0"/></a:gradFill>'

        for colours, shown in ((("FF0000", "FF0000"), False), (("FF0000", "0000FF"), True)):
            with self.subTest(colours=colours):
                doc = self.wordart(gradient(*colours))
                self.assertIs(
                    self.check(doc, "ppt_wordart_text", slide=1, expected_text=self.TEXT), shown
                )
                self.assertIs(
                    self.check(
                        doc, "ppt_wordart_font_size", slide=1, text=self.TEXT, expected_size_pt=36
                    ),
                    shown,
                )

    def test_run_properties_out_of_schema_order_carry_no_effect(self) -> None:
        shadow = (
            '<a:effectLst><a:outerShdw blurRad="38100" dist="38100">'
            '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>'
        )
        latin = '<a:latin typeface="Arial"/>'
        for label, properties, shown in (
            ("effects before the typeface", shadow + latin, True),
            ("effects after the typeface", latin + shadow, False),
            ("a child the schema lacks", '<a:spc val="100"/>' + shadow, False),
        ):
            with self.subTest(label):
                self.assertIs(
                    self.check(
                        self.wordart(properties), "ppt_wordart_text", slide=1, expected_text=self.TEXT
                    ),
                    shown,
                )


class ObjectEffectTests(TextSlideCase):
    SHADOW = (
        '<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000">'
        '<a:srgbClr val="000000"><a:alpha val="43137"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    )

    def test_a_text_shadow_is_not_a_shadow_on_the_object(self) -> None:
        text_shadow = (
            f"<a:p><a:r><a:rPr>{self.SHADOW}</a:rPr><a:t>投资卡片</a:t></a:r></a:p>"
        )
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=text_shadow,
                        properties=transform()
                        + '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
                    )
                    + shape("阴影卡片", properties=transform() + self.SHADOW)
                )
            ]
        )
        self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=1, text="投资卡片"))
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1, text="阴影卡片"))

    def test_a_shadow_that_draws_nothing_is_no_shadow(self) -> None:
        for label, effects in (
            (
                "transparent",
                '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000">'
                '<a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:outerShdw></a:effectLst>',
            ),
            ("lying under the object", "<a:effectLst><a:outerShdw/></a:effectLst>"),
        ):
            with self.subTest(label):
                doc = self.presentation([tree(shape("阴影卡片", properties=transform() + effects))])
                self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=1, text="阴影卡片"))


class RenderedColorTests(TextSlideCase):
    THEME = (
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
        '<a:accent2><a:srgbClr val="F28C00"/></a:accent2>'
        "</a:clrScheme></a:themeElements>"
    )
    MASTER = tree("") + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'

    def colored(self, color: str) -> OpenXmlPackage:
        paragraphs = (
            f"<a:p><a:r><a:rPr><a:solidFill>{color}</a:solidFill></a:rPr>"
            "<a:t>彩色文字</a:t></a:r></a:p>"
        )
        return self.presentation(
            [tree(shape(paragraphs=paragraphs))],
            layouts=[tree("")],
            master=self.MASTER,
            theme=self.THEME,
        )

    def text_color(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(
            doc, "ppt_text_color", slide=1, text="彩色文字", expected_color=expected
        )

    def test_a_darkened_colour_is_not_the_colour_it_started_from(self) -> None:
        darkened = self.colored('<a:srgbClr val="F28C00"><a:lumMod val="25000"/></a:srgbClr>')
        self.assertFalse(self.text_color(darkened, "F28C00"))
        lighter = self.colored(
            '<a:srgbClr val="4472C4"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:srgbClr>'
        )
        self.assertTrue(self.text_color(lighter, "8FAADC"))
        self.assertFalse(self.text_color(lighter, "4472C4"))

    def test_a_modified_slot_is_not_the_slot(self) -> None:
        darker = self.colored('<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>')
        plain = self.colored('<a:schemeClr val="accent1"/>')
        self.assertFalse(self.text_color(darker, "Accent 1"))
        self.assertTrue(self.text_color(plain, "Accent 1"))
        self.assertTrue(
            self.text_color(self.colored('<a:schemeClr val="tx1"/>'), "Text 1")
        )

    def test_a_scheme_colour_resolves_through_the_colour_map_and_theme(self) -> None:
        from officerl_rules.ooxml import first_descendant
        from officerl_rules.ppt_rules.ppt_dom import (
            compare_ooxml_color,
            ppt_color_values,
            ppt_slide_master_path,
        )

        for color, expected in (
            ('<a:schemeClr val="accent2"/>', "F28C00"),
            ('<a:schemeClr val="tx1"/>', "000000"),
            ('<a:schemeClr val="bg2"/>', "E7E6E6"),
            ('<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>', "2F5597"),
        ):
            with self.subTest(color=color):
                doc = self.colored(color)
                fill = first_descendant(doc.xml(doc.ppt_slide_path(1)), "solidFill")
                values = ppt_color_values(
                    fill, doc=doc, master_path=ppt_slide_master_path(doc, 1)
                )
                self.assertTrue(
                    any(compare_ooxml_color(value, expected) for value in values),
                    values,
                )
                self.assertFalse(
                    any(compare_ooxml_color(value, expected) for value in ppt_color_values(fill))
                )

    def test_a_colour_that_names_nothing_fails_both_relations(self) -> None:
        from officerl_rules.ooxml import Compare
        from officerl_rules.ppt_rules.ppt_dom import compare_ooxml_color

        for actual, expected in (("", "FF0000"), (None, "FF0000"), ("GG0000", "GG0000"), ("FF0000", "")):
            with self.subTest(actual=actual, expected=expected):
                self.assertFalse(compare_ooxml_color(actual, expected))
                self.assertFalse(compare_ooxml_color(actual, expected, Compare.NOT_EQUALS))
        self.assertTrue(compare_ooxml_color("00FF00", "FF0000", Compare.NOT_EQUALS))
        self.assertTrue(compare_ooxml_color("accent1:lumMod=75000", "Accent 1", Compare.NOT_EQUALS))
        self.assertTrue(compare_ooxml_color("tx1", "Text 1"))

    def test_tint_and_shade_mix_in_linear_light(self) -> None:
        import xml.etree.ElementTree as ET

        from officerl_rules.ppt_rules.ppt_dom import (
            ppt_rendered_rgb,
            ppt_rgb_close,
        )

        for modifier, painted in (
            ('<a:shade val="50000"/>', (0x32, 0x54, 0x90)),
            ('<a:tint val="50000"/>', (0xC0, 0xC8, 0xE3)),
        ):
            with self.subTest(modifier=modifier):
                color = ET.fromstring(
                    f'<a:srgbClr xmlns:a="{A}" val="4472C4">{modifier}</a:srgbClr>'
                )
                self.assertTrue(
                    ppt_rgb_close(ppt_rendered_rgb(None, "", color), painted, 1)
                )

    def test_saturation_modifiers_move_hls_saturation(self) -> None:
        import xml.etree.ElementTree as ET

        from officerl_rules.ppt_rules.ppt_dom import (
            ppt_rendered_rgb,
        )

        for modifier, painted in (
            ('<a:sat val="0"/>', (132, 132, 132)),
            ('<a:satMod val="0"/>', (132, 132, 132)),
            ('<a:satOff val="-100000"/>', (132, 132, 132)),
            ('<a:satMod val="100000"/>', (0x44, 0x72, 0xC4)),
        ):
            with self.subTest(modifier=modifier):
                color = ET.fromstring(
                    f'<a:srgbClr xmlns:a="{A}" val="4472C4">{modifier}</a:srgbClr>'
                )
                self.assertEqual(ppt_rendered_rgb(None, "", color), painted)

    def linked(self, run_properties: str, link: str = '<a:hlinkClick r:id="rIdLink"/>') -> OpenXmlPackage:
        paragraphs = f"<a:p><a:r><a:rPr {run_properties}{link}</a:rPr><a:t>立即报名</a:t></a:r></a:p>"
        return self.presentation(
            [tree(shape(paragraphs=paragraphs))],
            slide_rels=[relationship("rIdLink", HYPERLINK_TYPE, "https://example.org", mode="External")],
            layouts=[tree("")],
            master=self.MASTER,
            theme=self.THEME.replace(
                "</a:clrScheme>", '<a:hlink><a:srgbClr val="0563C1"/></a:hlink></a:clrScheme>'
            ),
        )

    def test_a_link_is_drawn_in_the_hyperlink_colour_and_underlined(self) -> None:
        red = '><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
        link = self.linked(red)
        params = {"slide": 1, "text": "立即报名"}
        self.assertTrue(self.check(link, "ppt_text_color", expected_color="0563C1", **params))
        self.assertFalse(self.check(link, "ppt_text_color", expected_color="FF0000", **params))
        self.assertTrue(self.check(link, "ppt_text_underline", expected_underline="sng", **params))
        self.assertFalse(self.check(link, "ppt_text_underline", expected_underline="none", **params))
        double = self.linked('u="dbl"' + red)
        self.assertTrue(self.check(double, "ppt_text_underline", expected_underline="dbl", **params))
        # A link whose run removes the underline is drawn bare by LibreOffice only.
        bare = self.linked('u="none"' + red)
        for line in ("none", "sng"):
            self.assertFalse(self.check(bare, "ppt_text_underline", expected_underline=line, **params))
        # Both applications keep the run's own colour for a link marked to keep it.
        text_coloured = self.linked(
            red,
            '<a:hlinkClick r:id="rIdLink"><a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}">'
            '<ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/>'
            "</a:ext></a:extLst></a:hlinkClick>",
        )
        self.assertTrue(self.check(text_coloured, "ppt_text_color", expected_color="FF0000", **params))
        # A link element leading nowhere leaves the run plain.
        plain = self.linked(red, '<a:hlinkClick r:id=""/>')
        self.assertTrue(self.check(plain, "ppt_text_color", expected_color="FF0000", **params))
        self.assertTrue(self.check(plain, "ppt_text_underline", expected_underline="none", **params))

    def test_a_theme_swatch_matches_the_hex_it_shows(self) -> None:
        def painted(text: str, color: str) -> str:
            return shape(
                paragraphs=f"<a:p><a:r><a:rPr><a:solidFill>{color}</a:solidFill></a:rPr><a:t>{text}</a:t></a:r></a:p>"
            )

        grey = '<a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr>'
        doc = self.presentation(
            [
                tree(
                    painted("主题灰", grey)
                    + painted("十六进制灰", '<a:srgbClr val="7F7F7F"/>')
                    + painted("深灰", '<a:srgbClr val="7A7A7A"/>')
                )
            ],
            layouts=[tree("")],
            master=self.MASTER,
            theme=self.THEME,
        )
        params = {"slide": 1, "reference_text": "主题灰", "properties": ["color"]}
        self.assertTrue(self.check(doc, "ppt_format_matches_reference", text="十六进制灰", **params))
        self.assertFalse(self.check(doc, "ppt_format_matches_reference", text="深灰", **params))

    def test_a_system_colour_slot_is_read_off_its_last_colour(self) -> None:
        doc = self.presentation(
            [tree(shape("甲"))], layouts=[tree("")], master=self.MASTER, theme=self.THEME
        )
        self.assertTrue(
            self.check(
                doc, "ppt_theme_color_scheme", color_slot="dk1", expected_color="000000"
            )
        )


class PlaceholderInheritanceTests(TextSlideCase):
    def test_every_content_placeholder_inherits_the_master_body(self) -> None:
        master = tree(
            shape(
                "母版正文",
                placeholder='<p:ph type="body" idx="1"/>',
                list_style='<a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>',
            )
        )
        doc = self.presentation(
            [tree(shape("第二栏", placeholder='<p:ph idx="2"/>'))],
            layouts=[tree(shape("", placeholder='<p:ph idx="2"/>'))],
            master=master,
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="第二栏",
                expected_alignment="center",
            )
        )

    def test_a_centred_title_inherits_the_master_title(self) -> None:
        master = tree(
            shape(
                "母版标题",
                placeholder='<p:ph type="title"/>',
                list_style='<a:lstStyle><a:lvl1pPr algn="r"/></a:lstStyle>',
            )
        )
        doc = self.presentation(
            [tree(shape("封面标题", placeholder='<p:ph type="ctrTitle"/>'))],
            layouts=[tree(shape("", placeholder='<p:ph type="ctrTitle"/>'))],
            master=master,
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="封面标题",
                expected_alignment="right",
            )
        )

    def test_a_typed_content_placeholder_reads_the_body_style(self) -> None:
        master = tree("") + (
            "<p:txStyles><p:bodyStyle>"
            '<a:lvl1pPr algn="just"><a:defRPr/></a:lvl1pPr>'
            "</p:bodyStyle></p:txStyles>"
        )
        doc = self.presentation(
            [tree(shape("内容占位", placeholder='<p:ph type="obj" idx="1"/>'))],
            layouts=[tree("")],
            master=master,
        )
        self.assertTrue(
            self.check(
                doc, "ppt_paragraph_alignment", slide=1, text="内容占位",
                expected_alignment="justify",
            )
        )


def formatted_run(text: str, properties: str = "", children: str = "") -> str:
    """One run stating the given ``a:rPr`` attributes and child elements."""
    return f"<a:r><a:rPr {properties}>{children}</a:rPr><a:t>{text}</a:t></a:r>"


class PhraseCoverageTests(TextSlideCase):
    """A run rule answers for a phrase only when every run drawing it does."""

    PHRASE = "Human judgment is not a technical switch."
    ORANGE = '<a:solidFill><a:srgbClr val="F28C00"/></a:solidFill>'
    FORMATS = (
        ('b="1"', "", "ppt_text_bold", {"expected_bold": True}),
        ('i="1"', "", "ppt_text_italic", {"expected_italic": True}),
        ('u="sng"', "", "ppt_text_underline", {"expected_underline": "sng"}),
        ('sz="3600"', "", "ppt_text_font_size", {"expected_size_pt": 36}),
        ('strike="sngStrike"', "", "ppt_text_strike", {"expected_strike": "sngStrike"}),
        ('cap="all"', "", "ppt_text_caps", {"expected_caps": "all"}),
        ('spc="300"', "", "ppt_text_spacing", {"expected_points": 3}),
        ('baseline="30000"', "", "ppt_text_baseline", {"expected_baseline": "superscript"}),
        ("", ORANGE, "ppt_text_color", {"expected_color": "F28C00"}),
    )

    def deck(self, paragraphs: str) -> OpenXmlPackage:
        return self.presentation([tree(shape(paragraphs=paragraphs))])

    def test_formatting_one_letter_does_not_format_the_phrase(self) -> None:
        for properties, children, name, params in self.FORMATS:
            with self.subTest(rule=name):
                doc = self.deck(
                    "<a:p>"
                    + formatted_run("H", properties, children)
                    + formatted_run(self.PHRASE[1:])
                    + "</a:p>"
                )
                self.assertFalse(
                    self.check(doc, name, slide=1, text=self.PHRASE, **params)
                )

    def test_a_phrase_split_across_runs_is_formatted_once_every_run_is(self) -> None:
        for properties, children, name, params in self.FORMATS:
            with self.subTest(rule=name):
                doc = self.deck(
                    "<a:p>"
                    + formatted_run("Human judgment ", properties, children)
                    + formatted_run("is not a technical switch.", properties, children)
                    + "</a:p>"
                    + paragraph("A second paragraph left plain.")
                )
                self.assertTrue(
                    self.check(doc, name, slide=1, text=self.PHRASE, **params)
                )
                self.assertTrue(
                    self.check(doc, name, slide=1, text="judgment", **params)
                )

    def test_a_fragment_said_elsewhere_in_the_box_draws_none_of_the_phrase(self) -> None:
        doc = self.deck(
            "<a:p>" + formatted_run(self.PHRASE) + "</a:p>"
            + "<a:p>" + formatted_run("is", 'b="1"') + "</a:p>"
        )
        self.assertFalse(self.check(doc, "ppt_text_bold", slide=1, text=self.PHRASE))
        self.assertTrue(
            self.check(doc, "ppt_text_bold", slide=1, text=self.PHRASE, expected_bold=False)
        )

    def test_one_place_formatted_whole_answers_for_the_phrase(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape(paragraphs="<a:p>" + formatted_run("目录页", 'b="1"') + "</a:p>")
                    + shape("目录页")
                )
            ]
        )
        self.assertTrue(self.check(doc, "ppt_text_bold", slide=1, text="目录页"))
        self.assertFalse(
            self.check(doc, "ppt_text_bold", slide=1, text="目录页", expected_bold=False)
        )


class ParagraphSpacingPointTests(TextSlideCase):
    def test_no_space_and_less_than_a_point_are_spacings(self) -> None:
        text = "A clear law can still feel costly"
        for value, points in (("0", 0), ("50", 0.5), ("1200", 12)):
            with self.subTest(value=value):
                doc = self.presentation(
                    [
                        tree(
                            shape(
                                paragraphs=paragraph(
                                    text,
                                    properties=f'<a:pPr><a:spcAft><a:spcPts val="{value}"/>'
                                    "</a:spcAft></a:pPr>",
                                )
                            )
                        )
                    ]
                )
                self.assertTrue(
                    self.check(
                        doc, "ppt_paragraph_spacing", slide=1, text=text,
                        side="after", expected_points=points,
                    )
                )
                self.assertFalse(
                    self.check(
                        doc, "ppt_paragraph_spacing", slide=1, text=text,
                        side="after", expected_points=points + 6,
                    )
                )


class InheritedBodyTests(TextSlideCase):
    TITLE = '<p:ph type="title"/>'

    def deck(self, master_body: str, slide_body: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("Cataloging status", placeholder=self.TITLE, body=slide_body))],
            layouts=[tree(shape("", placeholder=self.TITLE))],
            master=tree(shape("Master title", placeholder=self.TITLE, body=master_body)),
        )

    def test_a_title_sits_where_its_master_anchors_it(self) -> None:
        doc = self.deck('anchor="ctr"')
        params = {"slide": 1, "text": "Cataloging status"}
        self.assertTrue(
            self.check(doc, "ppt_shape_text_anchor", expected_anchor="center", **params)
        )
        self.assertFalse(
            self.check(doc, "ppt_shape_text_anchor", expected_anchor="top", **params)
        )
        overridden = self.deck('anchor="ctr"', slide_body='anchor="b"')
        self.assertTrue(
            self.check(overridden, "ppt_shape_text_anchor", expected_anchor="bottom", **params)
        )

    def test_other_body_settings_are_inherited_the_same_way(self) -> None:
        params = {"slide": 1, "text": "Cataloging status"}
        for master_body, name, extra in (
            ('vert="eaVert"', "ppt_text_vertical", {}),
            ('wrap="none"', "ppt_shape_text_wrap", {"expected_wrap": False}),
            ('numCol="2"', "ppt_shape_text_columns", {"expected_count": 2}),
            ('lIns="360000"', "ppt_shape_text_inset", {"side": "left", "expected_cm": 1}),
        ):
            with self.subTest(rule=name):
                self.assertTrue(self.check(self.deck(master_body), name, **params, **extra))
                self.assertFalse(self.check(self.deck(""), name, **params, **extra))


class ConnectorTargetTests(TextSlideCase):
    def test_an_end_naming_no_object_on_the_slide_is_not_attached(self) -> None:
        def connector(start: str, end: str) -> str:
            return (
                '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="Connector 6"/>'
                f'<p:cNvCxnSpPr><a:stCxn id="{start}" idx="3"/><a:endCxn id="{end}" idx="1"/>'
                "</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>"
                '<p:spPr><a:prstGeom prst="straightConnector1"/></p:spPr></p:cxnSp>'
            )

        ends = shape("A", identifier="2") + shape("B", identifier="3")
        guessed = self.presentation([tree(ends + connector("999", "998"))])
        looped = self.presentation([tree(ends + connector("7", "3"))])
        snapped = self.presentation([tree(ends + connector("2", "3"))])
        self.assertFalse(self.check(guessed, "ppt_connector_endpoints", slide=1))
        self.assertTrue(
            self.check(
                guessed, "ppt_connector_endpoints", slide=1,
                expected_start_attached=False, expected_end_attached=False,
            )
        )
        self.assertFalse(self.check(looped, "ppt_connector_endpoints", slide=1))
        self.assertTrue(self.check(snapped, "ppt_connector_endpoints", slide=1))


class DrawnPlacementTests(TextSlideCase):
    CHILD_WIDTH = 4000000

    def grouped(
        self, *, group_x: int, scale: int = 1, child_x: int | None = None
    ) -> OpenXmlPackage:
        """A grouped shape at ``child_x`` in its group's child box, the group placed at ``group_x``.

        The child box starts where the shape does, so the shape fills it and
        is drawn wherever the group is; by default it is stated centred.
        """
        width = self.CHILD_WIDTH
        child_x = (SLIDE_WIDTH - width) // 2 if child_x is None else child_x
        child = shape(
            "War timeline ribbon",
            identifier="5",
            properties=transform(x=child_x, y=CM, cx=width, cy=CM),
        )
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group 3"/><p:cNvGrpSpPr/>'
            "<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"
            f'<a:off x="{group_x}" y="{CM}"/><a:ext cx="{width * scale}" cy="{CM * scale}"/>'
            f'<a:chOff x="{child_x}" y="{CM}"/><a:chExt cx="{width}" cy="{CM}"/>'
            f"</a:xfrm></p:grpSpPr>{child}</p:grpSp>"
        )
        return self.presentation([tree(group)])

    def test_a_grouped_shape_is_where_its_group_draws_it(self) -> None:
        params = {"slide": 1, "text": "War timeline ribbon"}
        flush_left = self.grouped(group_x=0)
        self.assertFalse(self.check(flush_left, "ppt_shape_centered", **params))
        self.assertTrue(
            self.check(flush_left, "ppt_shape_position", expected_left_cm=0, **params)
        )
        centred = self.grouped(group_x=(SLIDE_WIDTH - self.CHILD_WIDTH) // 2)
        self.assertTrue(self.check(centred, "ppt_shape_centered", **params))

    def test_a_group_scales_the_shapes_inside_it(self) -> None:
        params = {"slide": 1, "text": "War timeline ribbon"}
        doubled = self.grouped(
            group_x=(SLIDE_WIDTH - 2 * self.CHILD_WIDTH) // 2, scale=2, child_x=0
        )
        self.assertTrue(self.check(doubled, "ppt_shape_centered", **params))
        self.assertFalse(
            self.check(doubled, "ppt_shape_position", expected_left_cm=0, **params)
        )

    def test_a_placeholder_is_where_its_layout_puts_it(self) -> None:
        body = '<p:ph type="body" idx="1"/>'
        doc = self.presentation(
            [tree(shape("正文内容", placeholder=body))],
            layouts=[
                tree(
                    shape(
                        "",
                        placeholder=body,
                        properties=transform(x=2 * CM, y=3 * CM, cx=4 * CM, cy=CM),
                    )
                )
            ],
            master=tree(""),
        )
        self.assertTrue(
            self.check(
                doc, "ppt_shape_position", slide=1, text="正文内容",
                expected_left_cm=2, expected_top_cm=3,
            )
        )


class SharedTopTests(TextSlideCase):
    def test_one_box_saying_both_phrases_is_not_level_with_itself(self) -> None:
        first = shape("Measurement chain", identifier="2", properties=transform(y=CM))
        second = shape("Calibration note", identifier="3", properties=transform(y=8 * CM))
        summary = shape(
            "The measurement chain feeds the calibration note",
            identifier="4",
            properties=transform(y=14 * CM),
        )
        params = {
            "slide": 1, "first_text": "Measurement chain", "second_text": "Calibration note"
        }
        crowded = self.presentation([tree(first + second + summary)])
        self.assertFalse(self.check(crowded, "ppt_shapes_share_top", **params))
        level = shape("Calibration note", identifier="3", properties=transform(x=5 * CM, y=CM))
        side_by_side = self.presentation([tree(first + level)])
        self.assertTrue(self.check(side_by_side, "ppt_shapes_share_top", **params))


class MasterNumberAlignmentTests(TextSlideCase):
    def deck(
        self,
        *,
        paragraph_alignment: str = "",
        list_alignment: str = "",
        width: int = SLIDE_WIDTH // 2,
        body: str = "",
        placeholder: str = '<p:ph type="sldNum" sz="quarter" idx="4"/>',
    ) -> OpenXmlPackage:
        field = NUMBER_FIELD
        own = f'<a:pPr algn="{paragraph_alignment}"/>' if paragraph_alignment else ""
        styled = (
            f'<a:lstStyle><a:lvl1pPr algn="{list_alignment}"/></a:lstStyle>'
            if list_alignment
            else ""
        )
        number = shape(
            paragraphs=f"<a:p>{own}{field}</a:p>",
            list_style=styled,
            placeholder=placeholder,
            body=body,
            properties=transform(
                x=(SLIDE_WIDTH - width) // 2, y=int(SLIDE_HEIGHT * 0.93), cx=width, cy=CM
            ),
        )
        return self.presentation(
            [tree(shape("一"))], layouts=[tree(number)], master=tree(number)
        )

    def test_a_number_right_aligned_in_a_centred_box_is_not_centred(self) -> None:
        for doc in (
            self.deck(paragraph_alignment="r"),
            self.deck(list_alignment="r"),
            self.deck(),
        ):
            self.assertFalse(self.check(doc, "ppt_master_slide_number_bottom_center"))

    def test_a_centred_number_is_centred_by_its_paragraph_or_its_list_style(self) -> None:
        for doc in (
            self.deck(paragraph_alignment="ctr"),
            self.deck(list_alignment="ctr"),
            self.deck(paragraph_alignment="ctr", list_alignment="r"),
        ):
            self.assertTrue(self.check(doc, "ppt_master_slide_number_bottom_center"))

    def test_a_number_against_one_side_of_a_narrow_centred_box_is_still_centred(self) -> None:
        narrow = SLIDE_WIDTH // 5
        for doc in (
            self.deck(paragraph_alignment="r", width=narrow),
            self.deck(list_alignment="r", width=narrow),
            self.deck(width=narrow),
            self.deck(paragraph_alignment="just", width=narrow),
            self.deck(paragraph_alignment="dist", width=narrow),
        ):
            self.assertTrue(self.check(doc, "ppt_master_slide_number_bottom_center"))

    def test_the_insets_move_where_a_side_aligned_number_is_printed(self) -> None:
        inset = SLIDE_WIDTH // 5
        self.assertTrue(
            self.check(
                self.deck(paragraph_alignment="r", body=f'rIns="{inset}"'),
                "ppt_master_slide_number_bottom_center",
            )
        )
        self.assertTrue(
            self.check(self.deck(body=f'lIns="{inset}"'), "ppt_master_slide_number_bottom_center")
        )
        self.assertFalse(
            self.check(
                self.deck(paragraph_alignment="r", body=f'lIns="{inset}"'),
                "ppt_master_slide_number_bottom_center",
            )
        )

    def test_a_distributed_number_spreads_across_the_whole_box(self) -> None:
        for alignment in ("dist", "thaiDist"):
            with self.subTest(alignment=alignment):
                self.assertFalse(
                    self.check(
                        self.deck(paragraph_alignment=alignment),
                        "ppt_master_slide_number_bottom_center",
                    )
                )

    def test_an_inset_that_is_no_measurement_fails(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(paragraph_alignment="ctr", body='lIns="wide"'),
                "ppt_master_slide_number_bottom_center",
            )
        )

    def test_a_placeholder_marker_outside_the_non_visual_properties_is_no_placeholder(
        self,
    ) -> None:
        marker = '<p:ph type="sldNum"/>'
        position = transform(
            x=SLIDE_WIDTH * 2 // 5, y=int(SLIDE_HEIGHT * 0.93), cx=SLIDE_WIDTH // 5, cy=CM
        )

        def master(**where: str) -> OpenXmlPackage:
            number = shape(paragraphs=f'<a:p><a:pPr algn="ctr"/>{NUMBER_FIELD}</a:p>', **where)
            return self.presentation(
                [tree(shape("一"))], layouts=[tree(number)], master=tree(number)
            )

        self.assertTrue(
            self.check(
                master(placeholder=marker, properties=position),
                "ppt_master_slide_number_bottom_center",
            )
        )
        self.assertFalse(
            self.check(
                master(properties=position + marker), "ppt_master_slide_number_bottom_center"
            )
        )


class ShowModeTests(TextSlideCase):
    PROPERTIES = (
        '<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "{}</p:presentationPr>"
    )

    def deck(self, show: str | None) -> OpenXmlPackage:
        parts = {} if show is None else {"ppt/presProps.xml": self.PROPERTIES.format(show)}
        return self.presentation([tree(shape("一"))], parts=parts)

    def test_a_show_stating_no_mode_does_not_loop(self) -> None:
        for show in (None, "", '<p:showPr showNarration="1"><p:sldAll/></p:showPr>'):
            with self.subTest(show=show):
                doc = self.deck(show)
                self.assertFalse(self.check(doc, "ppt_show_loop"))

    def test_a_kiosk_show_loops(self) -> None:
        doc = self.deck("<p:showPr><p:kiosk/><p:sldAll/></p:showPr>")
        self.assertTrue(self.check(doc, "ppt_show_loop"))


class DateSpellingTests(TextSlideCase):
    OTHER_ORDERS = (
        "9/28/2026",
        "28.09.2026",
        "September 28, 2026",
        "Monday, September 28, 2026",
        "28 September 2026",
        "Sep. 28, 2026",
        "28-Sep-26",
    )
    YEAR_FIRST = ("2026-09-28", "2026/9/28", "2026. 9. 28", "2026年9月28日", "Reviewed 2026-09-28.")

    def field(self, kind: str, *, cached: str = "cached", language: str = "") -> OpenXmlPackage:
        lang = f' lang="{language}"' if language else ""
        fld = (
            f'<a:p><a:fld id="{{B3A6F1C2-0000-4000-8000-000000000001}}" type="{kind}">'
            f"<a:rPr{lang}/><a:t>{cached}</a:t></a:fld></a:p>"
        )
        return self.presentation(
            [tree(shape(paragraphs=fld, placeholder='<p:ph type="dt" sz="half" idx="10"/>'))]
        )

    def test_dates_the_header_and_footer_dialog_and_authors_write(self) -> None:
        for said in self.OTHER_ORDERS + self.YEAR_FIRST:
            with self.subTest(said=said):
                doc = self.presentation([tree(shape(said))])
                self.assertTrue(
                    self.check(doc, "ppt_slide_shows_date", slide=1, date_order="any")
                )

    def test_a_date_is_asked_for_year_first_unless_any_order_is_stated(self) -> None:
        for said in self.YEAR_FIRST:
            with self.subTest(said=said):
                doc = self.presentation([tree(shape(said))])
                self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1))
                self.assertTrue(
                    self.check(doc, "ppt_slide_shows_date", slide=1, date_order="year_month_day")
                )
        for said in self.OTHER_ORDERS:
            with self.subTest(said=said):
                doc = self.presentation([tree(shape(said))])
                self.assertFalse(self.check(doc, "ppt_slide_shows_date", slide=1))

    def test_an_order_the_rule_cannot_read_fails(self) -> None:
        doc = self.presentation([tree(shape("2026-09-28"))])
        self.assertFalse(
            self.check(doc, "ppt_slide_shows_date", slide=1, date_order="day_month_year")
        )

    def test_what_is_not_a_calendar_date(self) -> None:
        for said in (
            "Version 1.2.3", "September 2026", "Q3 2026", "10:17 AM", "Ref 12026-09-281",
        ):
            for order in ("any", "year_month_day"):
                with self.subTest(said=said, order=order):
                    doc = self.presentation([tree(shape(said))])
                    self.assertFalse(
                        self.check(doc, "ppt_slide_shows_date", slide=1, date_order=order)
                    )

    def test_each_paragraph_and_line_is_read_on_its_own(self) -> None:
        for body in (
            "<a:p><a:r><a:t>01</a:t></a:r></a:p><a:p><a:r><a:t>2026-09-17</a:t></a:r></a:p>",
            "<a:p><a:r><a:t>Issue 01</a:t></a:r><a:br/><a:r><a:t>2026-09-17</a:t></a:r></a:p>",
            "<a:p><a:r><a:t>2026-</a:t></a:r><a:r><a:t>09-17</a:t></a:r></a:p>",
        ):
            with self.subTest(body=body):
                doc = self.presentation([tree(shape(paragraphs=body))])
                self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1))
        doc = self.presentation([tree(shape("01") + shape("2026-09-17", identifier="11"))])
        self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1))

    def test_a_date_field_shows_the_day_the_deck_is_opened(self) -> None:
        for kind, shows in (
            ("datetime1", True),
            ("datetimeFigureOut", True),
            ("datetime3", True),
            ("datetime10", False),
            ("slidenum", False),
        ):
            with self.subTest(kind=kind):
                self.assertEqual(
                    self.check(self.field(kind), "ppt_slide_shows_date", slide=1, date_order="any"),
                    shows,
                )

    def test_a_field_prints_year_first_only_in_a_language_that_writes_dates_so(self) -> None:
        for kind, language, shows in (
            ("datetime1", "zh-CN", True),
            ("datetimeFigureOut", "ja-JP", True),
            ("datetime8", "ko-KR", True),
            ("datetime1", "en-US", False),
            ("datetime1", "", False),
            # Every full-date format of a year-first language is year first (2026年9月28日星期一).
            ("datetime2", "zh-CN", True),
            ("datetime3", "zh-CN", True),
            ("datetime5", "ja-JP", True),
            ("datetime3", "en-US", False),
            ("datetime10", "zh-CN", False),
        ):
            with self.subTest(kind=kind, language=language):
                doc = self.field(kind, language=language)
                self.assertEqual(self.check(doc, "ppt_slide_shows_date", slide=1), shows)

    def test_the_text_a_field_cached_is_not_what_it_shows(self) -> None:
        for kind in ("datetime1", "datetime10", "slidenum"):
            with self.subTest(kind=kind):
                doc = self.field(kind, cached="2026-09-28", language="en-US")
                self.assertFalse(self.check(doc, "ppt_slide_shows_date", slide=1))


class TitleSelectionTests(TextSlideCase):
    EXPECTED = "Rain-Ready Hardware for Sao Paulo"

    def test_a_box_named_title_does_not_stand_in_for_the_title_placeholder(self) -> None:
        real = shape("Old Deck Title", name="Title 1", placeholder='<p:ph type="ctrTitle"/>')
        note = shape(self.EXPECTED, name="Title note", identifier="9")
        doc = self.presentation([tree(real + note)])
        self.assertFalse(
            self.check(
                doc, "ppt_title_text", slide=1, expected_text=self.EXPECTED, relation="equals"
            )
        )
        self.assertTrue(
            self.check(doc, "ppt_title_text", slide=1, expected_text="Old Deck Title")
        )

    def test_a_named_box_is_the_title_on_a_slide_without_a_placeholder(self) -> None:
        doc = self.presentation(
            [tree(shape(self.EXPECTED, name="Title note") + shape("正文", name="Body"))]
        )
        self.assertTrue(
            self.check(doc, "ppt_title_text", slide=1, expected_text=self.EXPECTED)
        )

    def test_a_non_title_placeholder_named_title_is_not_the_slide_title(self) -> None:
        # A card's heading dropped into a content/body placeholder carries "title" in its
        # name, but a placeholder of another kind is never the slide title, so the slide
        # that states no title of its own has none.
        card = shape(self.EXPECTED, name="Card title 1", placeholder='<p:ph type="body" idx="1"/>')
        doc = self.presentation([tree(card + shape("正文", name="Body"))])
        self.assertFalse(
            self.check(doc, "ppt_title_text", slide=1, expected_text=self.EXPECTED)
        )
        # A plain box named "Title 1", laid out by hand, still answers.
        hand = shape(self.EXPECTED, name="Title 1")
        self.assertTrue(
            self.check(self.presentation([tree(hand)]), "ppt_title_text", slide=1, expected_text=self.EXPECTED)
        )


class FirstSlideNumberTests(TextSlideCase):
    def test_a_number_field_in_a_text_box_prints_the_number(self) -> None:
        field = (
            '<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
            "<a:rPr/><a:t>1</a:t></a:fld></a:p>"
        )
        doc = self.presentation(
            [tree(shape("Welcome") + shape(paragraphs=field, name="TextBox 9", identifier="9")),
             tree(shape("two"))]
        )
        self.assertFalse(self.check(doc, "ppt_first_slide_hides_slide_number"))


MODERN_COMMENTS_TYPE = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
MODERN_AUTHORS_TYPE = "http://schemas.microsoft.com/office/2018/10/relationships/authors"
P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main"


class ModernCommentTests(TextSlideCase):
    THREAD = (
        f'<p188:cmLst xmlns:p188="{P188}" xmlns:a="{A}">'
        '<p188:cm id="{A1B2C3D4-0000-4000-8000-000000000001}" '
        'authorId="{A1B2C3D4-0000-4000-8000-0000000000AA}" created="2026-09-01T10:00:00.000">'
        "<p188:replyLst>"
        '<p188:reply id="{A1B2C3D4-0000-4000-8000-000000000002}" '
        'authorId="{A1B2C3D4-0000-4000-8000-0000000000BB}" created="2026-09-01T11:00:00.000">'
        "<p188:txBody><a:bodyPr/><a:p><a:r><a:t>Checked, it is right.</a:t></a:r></a:p>"
        "</p188:txBody></p188:reply></p188:replyLst>"
        "<p188:txBody><a:bodyPr/><a:p><a:r><a:t>Please double-check this figure.</a:t></a:r>"
        "</a:p></p188:txBody></p188:cm></p188:cmLst>"
    )
    AUTHORS = (
        f'<p188:authorLst xmlns:p188="{P188}">'
        '<p188:author id="{A1B2C3D4-0000-4000-8000-0000000000AA}" name="Li Ming" '
        'initials="LM" userId="Li Ming" providerId="None"/>'
        '<p188:author id="{A1B2C3D4-0000-4000-8000-0000000000BB}" name="Wang Fang" '
        'initials="WF" userId="Wang Fang" providerId="None"/>'
        "</p188:authorLst>"
    )

    def deck(self) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape("Slide")), tree(shape("Other"))],
            slide_rels=[
                relationship(
                    "rIdMC", MODERN_COMMENTS_TYPE, "../comments/modernComment_100_ABCDEF01.xml"
                )
            ],
            presentation_rels=relationship("rIdAuthors", MODERN_AUTHORS_TYPE, "authors.xml"),
            parts={
                "ppt/comments/modernComment_100_ABCDEF01.xml": self.THREAD,
                "ppt/authors.xml": self.AUTHORS,
            },
        )

    def test_a_thread_is_one_comment_on_its_slide(self) -> None:
        doc = self.deck()
        self.assertFalse(self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=0, seed=doc))
        self.assertTrue(self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_comment_count", slide=2, expected_count=0, seed=doc))

    def test_a_comment_and_its_replies_are_read_with_their_authors(self) -> None:
        doc = self.deck()
        self.assertTrue(
            self.check(
                doc, "ppt_slide_comment_text", slide=1,
                expected_text="double-check this figure", expected_author="Li Ming",
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_slide_comment_text", slide=1,
                expected_text="it is right", expected_author="Wang Fang",
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_slide_comment_text", slide=1,
                expected_text="it is right", expected_author="Li Ming",
            )
        )


class MasterThemeTests(TextSlideCase):
    @staticmethod
    def theme(name: str, accent: str, link: str) -> str:
        return (
            f"<a:theme {NAMESPACES}><a:themeElements><a:clrScheme name=\"{name}\">"
            f'<a:accent1><a:srgbClr val="{accent}"/></a:accent1>'
            f'<a:hlink><a:srgbClr val="{link}"/></a:hlink>'
            "</a:clrScheme></a:themeElements></a:theme>"
        )

    def test_the_theme_is_the_one_the_master_applies(self) -> None:
        # presentation.xml relates theme1, which no master applies.
        doc = self.presentation(
            [tree(shape("甲"))],
            layouts=[tree("")],
            master=tree(""),
            master_rels=relationship("rIdTheme", THEME_TYPE, "../theme/theme2.xml"),
            presentation_rels=relationship("rIdTheme", THEME_TYPE, "theme/theme1.xml"),
            parts={
                "ppt/theme/theme1.xml": self.theme("Equity Forward", "2F75B5", "2F75B5"),
                "ppt/theme/theme2.xml": self.theme("Office", "4472C4", "0563C1"),
            },
        )
        self.assertFalse(
            self.check(
                doc, "ppt_theme_color_scheme", expected_name="Equity Forward",
                color_slot="accent1", expected_color="2F75B5",
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_theme_hyperlink_color", state="unvisited", expected_rgb="2F75B5")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_theme_color_scheme", expected_name="Office",
                color_slot="accent1", expected_color="4472C4",
            )
        )
        self.assertTrue(
            self.check(doc, "ppt_theme_hyperlink_color", state="unvisited", expected_rgb="0563C1")
        )


class LinkThatActsTests(HyperlinkCase):
    NONE_ACTION = '<a:hlinkClick r:id="" action="ppaction://noaction" highlightClick="1"/>'

    def test_the_none_action_is_no_link(self) -> None:
        doc = self.deck(shape(name="按钮", geometry="actionButtonHome", hyperlink=self.NONE_ACTION))
        self.assertFalse(self.check(doc, "ppt_shape_hyperlink", slide=1, shape_name="按钮"))


class SplitLinkedTextTests(HyperlinkCase):
    def book(self, second: str) -> OpenXmlPackage:
        body = "<a:p>" + linked_run("Open the ", hlink(rid="rIdW")) + second + "</a:p>"
        return self.deck(
            shape(paragraphs=body),
            rels=relationship("rIdW", HYPERLINK_TYPE, "https://example.com/guide", "External"),
        )

    def test_a_phrase_linked_across_runs_is_linked(self) -> None:
        doc = self.book(
            '<a:r><a:rPr b="1"><a:hlinkClick r:id="rIdW"/></a:rPr><a:t>dialogue guide</a:t></a:r>'
        )
        self.assertTrue(
            self.check(
                doc, "ppt_hyperlink_on_text", slide=1, expected_text="Open the dialogue guide"
            )
        )

    def test_a_phrase_linked_in_part_is_neither_linked_nor_free_of_links(self) -> None:
        doc = self.book("<a:r><a:rPr/><a:t>dialogue guide</a:t></a:r>")
        for present in (True, False):
            with self.subTest(present=present):
                self.assertFalse(
                    self.check(
                        doc, "ppt_hyperlink_on_text", slide=1,
                        expected_text="Open the dialogue guide", expected_present=present,
                    )
                )


class BulletStartTests(TextSlideCase):
    def test_a_paragraph_switching_its_bullet_off_starts_nowhere(self) -> None:
        text = "Visibility is negotiated through rituals"
        numbered = (
            '<a:lstStyle><a:lvl1pPr><a:buAutoNum type="arabicPeriod" startAt="4"/>'
            "</a:lvl1pPr></a:lstStyle>"
        )
        off = self.presentation(
            [
                tree(
                    shape(
                        list_style=numbered,
                        paragraphs=paragraph(text, properties="<a:pPr><a:buNone/></a:pPr>"),
                    )
                )
            ]
        )
        inherited = self.presentation(
            [tree(shape(list_style=numbered, paragraphs=paragraph(text)))]
        )
        self.assertFalse(
            self.check(off, "ppt_paragraph_bullet_start", slide=1, text=text, expected_start=4)
        )
        self.assertTrue(
            self.check(
                inherited, "ppt_paragraph_bullet_start", slide=1, text=text, expected_start=4
            )
        )


class ThemeResolvedRunColorTests(TextSlideCase):
    def test_a_theme_swatch_answers_to_the_hex_it_renders(self) -> None:
        paragraphs = (
            '<a:p><a:pPr><a:buClr><a:schemeClr val="accent1"/></a:buClr>'
            '<a:buChar char="•"/></a:pPr>'
            '<a:r><a:rPr><a:ln><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>'
            '<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'
            '<a:highlight><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>'
            "</a:highlight>"
            "</a:rPr><a:t>彩色文字</a:t></a:r></a:p>"
        )
        doc = self.presentation(
            [tree(shape(paragraphs=paragraphs))],
            layouts=[tree("")],
            master=RenderedColorTests.MASTER,
            theme=RenderedColorTests.THEME,
        )
        params = {"slide": 1, "text": "彩色文字"}
        self.assertTrue(self.check(doc, "ppt_text_color", expected_color="F28C00", **params))
        self.assertTrue(self.check(doc, "ppt_text_color", expected_color="accent2", **params))
        self.assertTrue(self.check(doc, "ppt_text_highlight", expected_color="2F5597", **params))
        self.assertTrue(
            self.check(doc, "ppt_paragraph_bullet_color", expected_color="4472C4", **params)
        )
        self.assertFalse(self.check(doc, "ppt_text_color", expected_color="4472C4", **params))


def number_placeholder(
    *,
    position: str = "",
    alignment: str = "",
    list_alignment: str = "",
    content: str = NUMBER_FIELD,
) -> str:
    """A slide-number placeholder; with no ``position`` it takes its master's."""
    own = f'<a:pPr algn="{alignment}"/>' if alignment else ""
    styled = (
        f'<a:lstStyle><a:lvl1pPr algn="{list_alignment}"/></a:lstStyle>' if list_alignment else ""
    )
    return shape(
        paragraphs=f"<a:p>{own}{content}</a:p>",
        list_style=styled,
        placeholder='<p:ph type="sldNum" sz="quarter" idx="12"/>',
        properties=position,
    )


class MasterNumberLayoutTests(TextSlideCase):
    WIDE = SLIDE_WIDTH // 2
    NARROW = SLIDE_WIDTH // 12
    LOW = int(SLIDE_HEIGHT * 0.93)

    def centred(self, width: int) -> str:
        return transform(x=(SLIDE_WIDTH - width) // 2, y=self.LOW, cx=width, cy=CM)

    def check_deck(self, layouts: list[str], master: str, slides: int = 1) -> bool:
        doc = self.presentation(
            [tree(shape("一"))] * slides, layouts=layouts, master=master
        )
        return self.check(doc, "ppt_master_slide_number_bottom_center")

    def test_a_layout_stating_no_position_prints_where_the_master_does(self) -> None:
        master = tree(number_placeholder(position=self.centred(self.WIDE), list_alignment="ctr"))
        self.assertTrue(self.check_deck([tree(number_placeholder())], master))

    def test_a_layout_moving_the_number_moves_it_on_its_slides(self) -> None:
        master = tree(number_placeholder(position=self.centred(self.WIDE), list_alignment="ctr"))
        left = transform(x=CM, y=self.LOW, cx=self.NARROW, cy=CM)
        self.assertFalse(self.check_deck([tree(number_placeholder(position=left))], master))
        self.assertFalse(
            self.check_deck(
                [tree(number_placeholder()), tree(number_placeholder(position=left))],
                master,
                slides=2,
            )
        )

    def test_a_layout_carrying_no_number_is_not_judged_but_one_has_to(self) -> None:
        master = tree(number_placeholder(position=self.centred(self.WIDE), list_alignment="ctr"))
        self.assertTrue(
            self.check_deck([tree(number_placeholder()), tree("")], master, slides=2)
        )
        self.assertFalse(self.check_deck([tree("")], master))

    def test_the_master_paragraph_is_its_own_text_and_aligns_no_layout(self) -> None:
        master = tree(number_placeholder(position=self.centred(self.WIDE), alignment="ctr"))
        self.assertFalse(self.check_deck([tree(number_placeholder())], master))
        self.assertTrue(
            self.check_deck([tree(number_placeholder(alignment="ctr"))], master)
        )

    def test_libreoffice_states_every_placeholder_on_the_layouts(self) -> None:
        """LibreOffice writes an empty master and repeats its placeholders on each layout."""
        centred = number_placeholder(position=self.centred(self.WIDE), list_alignment="ctr")
        left_in_narrow = number_placeholder(position=self.centred(self.NARROW), alignment="l")
        self.assertTrue(self.check_deck([tree(centred)], tree("")))
        self.assertTrue(self.check_deck([tree(left_in_narrow)], tree("")))
        self.assertFalse(self.check_deck([tree(number_placeholder())], tree("")))

    def test_typed_text_is_no_slide_number(self) -> None:
        typed = "<a:r><a:rPr/><a:t>1</a:t></a:r>"
        position = self.centred(self.NARROW)
        master = tree(number_placeholder(position=position, content=typed))
        self.assertFalse(self.check_deck([tree(number_placeholder(content=typed))], master))
        self.assertFalse(
            self.check_deck([tree(number_placeholder(position=position, content=typed))], tree(""))
        )


P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


class SymbolBulletTests(TextSlideCase):
    def bulleted(self, bullet: str, list_style: str = "") -> bool:
        doc = self.presentation(
            [
                tree(
                    shape(
                        paragraphs=paragraph(
                            "要点", properties=f'<a:pPr marL="342900" indent="-342900">{bullet}</a:pPr>'
                        ),
                        list_style=list_style,
                    )
                )
            ]
        )
        return self.check(doc, "ppt_paragraph_bullet", slide=1, text="要点", expected_character="•")

    def test_the_symbol_fonts_bullet_is_the_round_bullet(self) -> None:
        for bullet in (
            '<a:buFont typeface="Symbol" charset="2"/><a:buChar char=""/>',
            '<a:buFont typeface="Symbol" pitchFamily="18" charset="2"/><a:buChar char="·"/>',
            '<a:buFont typeface="Arial"/><a:buChar char="•"/>',
            '<a:buChar char="•"/>',
        ):
            with self.subTest(bullet=bullet):
                self.assertTrue(self.bulleted(bullet))
        self.assertTrue(
            self.bulleted(
                '<a:buChar char=""/>',
                list_style='<a:lstStyle><a:lvl1pPr><a:buFont typeface="Symbol"/></a:lvl1pPr></a:lstStyle>',
            )
        )

    def test_the_wingdings_gallery_bullets_are_the_shapes_they_draw(self) -> None:
        def drawn(bullet: str, character: str) -> bool:
            doc = self.presentation(
                [tree(shape(paragraphs=paragraph("要点", properties=f"<a:pPr>{bullet}</a:pPr>")))]
            )
            return self.check(doc, "ppt_paragraph_bullet", slide=1, text="要点", expected_character=character)

        wingdings = '<a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/>'
        for stored, character in (("§", "■"), ("Ø", "➢"), ("ü", "✓"), ("q", "❑"), ("v", "❖"), ("\uf0a7", "■")):
            with self.subTest(stored=stored):
                self.assertTrue(drawn(f'{wingdings}<a:buChar char="{stored}"/>', character))
                self.assertFalse(drawn(f'{wingdings}<a:buChar char="{stored}"/>', "•"))
        self.assertFalse(drawn('<a:buFont typeface="Arial"/><a:buChar char="§"/>', "■"))

    def test_a_round_bullet_of_any_size_is_the_round_bullet(self) -> None:
        for bullet in (
            '<a:buFont typeface="Wingdings" charset="2"/><a:buChar char=""/>',
            '<a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="l"/>',
            '<a:buFont typeface="OpenSymbol"/><a:buChar char="●"/>',
            '<a:buChar char="∙"/>',
        ):
            with self.subTest(bullet=bullet):
                self.assertTrue(self.bulleted(bullet))
        for bullet in (
            '<a:buFont typeface="Wingdings" charset="2"/><a:buChar char=""/>',
            '<a:buChar char="○"/>',
            '<a:buChar char="■"/>',
        ):
            with self.subTest(bullet=bullet):
                self.assertFalse(self.bulleted(bullet))

    def test_a_picture_bullet_is_a_bullet(self) -> None:
        doc = self.presentation(
            [tree(shape(paragraphs=paragraph(
                "图片符号", properties='<a:pPr><a:buBlip><a:blip r:embed="rIdImage"/></a:buBlip></a:pPr>'
            )))]
        )
        self.assertTrue(self.check(doc, "ppt_paragraph_bullet", slide=1, text="图片符号"))
        self.assertFalse(self.check(doc, "ppt_paragraph_bullet", slide=1, text="图片符号", expected_present=False))

    def test_an_empty_paragraph_draws_no_bullet(self) -> None:
        master = tree(
            shape(
                "", placeholder='<p:ph type="body" idx="1"/>',
                list_style='<a:lstStyle><a:lvl1pPr><a:buChar char="•"/></a:lvl1pPr></a:lstStyle>',
            )
        )
        lines = (
            paragraph("第一行", properties="<a:pPr><a:buNone/></a:pPr>")
            + paragraph("第二行", properties="<a:pPr><a:buNone/></a:pPr>")
            + "<a:p><a:endParaRPr/></a:p>"
        )
        doc = self.presentation(
            [tree(shape(placeholder='<p:ph idx="1"/>', paragraphs=lines))],
            layouts=[tree("")],
            master=master,
        )
        self.assertTrue(self.check(doc, "ppt_paragraph_bullet", slide=1, expected_present=False))
        self.assertFalse(self.check(doc, "ppt_paragraph_bullet", slide=1, expected_present=True))

    def test_a_code_is_read_through_the_font_that_draws_it(self) -> None:
        for bullet in (
            '<a:buFont typeface="Arial"/><a:buChar char=""/>',
            '<a:buFont typeface="Wingdings" charset="2"/><a:buChar char=""/>',
            '<a:buFont typeface="Symbol" charset="2"/><a:buChar char=""/>',
        ):
            with self.subTest(bullet=bullet):
                self.assertFalse(self.bulleted(bullet))


class HangingIndentMarginTests(TextSlideCase):
    def hangs(self, properties: str, list_style: str = "") -> bool:
        doc = self.presentation(
            [tree(shape(paragraphs=paragraph("悬挂", properties=properties), list_style=list_style))]
        )
        return self.check(
            doc, "ppt_paragraph_special_indent", slide=1, text="悬挂", expected_cm=0.8, hanging=True
        )

    def test_the_lines_hang_only_as_far_as_the_margin_lets_them(self) -> None:
        self.assertTrue(self.hangs('<a:pPr marL="288000" indent="-288000"/>'))
        self.assertTrue(self.hangs('<a:pPr marL="432000" indent="-288000"/>'))
        self.assertTrue(
            self.hangs(
                '<a:pPr indent="-288000"/>',
                list_style='<a:lstStyle><a:lvl1pPr marL="288000"/></a:lstStyle>',
            )
        )
        self.assertFalse(self.hangs('<a:pPr indent="-288000"/>'))
        self.assertFalse(self.hangs('<a:pPr algn="l" marL="0" indent="-288000"/>'))
        self.assertFalse(self.hangs('<a:pPr marL="144000" indent="-288000"/>'))


class BulletSizeNeedsBulletTests(TextSlideCase):
    def sized(self, properties: str) -> bool:
        doc = self.presentation(
            [tree(shape(paragraphs=paragraph("护照", properties=f"<a:pPr>{properties}</a:pPr>")))]
        )
        return self.check(doc, "ppt_paragraph_bullet_size", slide=1, text="护照", expected_percent=75)

    def test_a_size_on_a_drawn_bullet_is_read(self) -> None:
        for bullet in (
            '<a:buChar char="•"/>',
            '<a:buAutoNum type="arabicPeriod"/>',
            '<a:buBlip><a:blip r:embed="rIdBullet"/></a:buBlip>',
        ):
            with self.subTest(bullet=bullet):
                self.assertTrue(self.sized(f'<a:buSzPct val="75000"/>{bullet}'))

    def test_a_paragraph_drawing_no_bullet_shows_no_bullet_size(self) -> None:
        self.assertFalse(self.sized('<a:buSzPct val="75000"/>'))
        self.assertFalse(self.sized('<a:buSzPct val="75000"/><a:buNone/>'))


class BulletFollowsTextTests(TextSlideCase):
    LIST_STYLE = (
        '<a:lstStyle><a:lvl1pPr><a:buClr><a:srgbClr val="FF0000"/></a:buClr>'
        '<a:buSzPct val="75000"/><a:buChar char="•"/></a:lvl1pPr></a:lstStyle>'
    )
    RUN = (
        '<a:r><a:rPr sz="1800"><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill></a:rPr>'
        "<a:t>要点</a:t></a:r>"
    )

    def deck(self, properties: str, list_style: str = LIST_STYLE) -> OpenXmlPackage:
        body = f"<a:p><a:pPr>{properties}</a:pPr>{self.RUN}</a:p>"
        return self.presentation([tree(shape(paragraphs=body, list_style=list_style))])

    def colour(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "ppt_paragraph_bullet_color", slide=1, text="要点", expected_color=expected)

    def size(self, doc: OpenXmlPackage, expected: float) -> bool:
        return self.check(doc, "ppt_paragraph_bullet_size", slide=1, text="要点", expected_percent=expected)

    def test_a_bullet_nothing_sizes_is_the_size_of_its_text(self) -> None:
        doc = self.deck('<a:buChar char="•"/>', list_style="")
        self.assertTrue(self.size(doc, 100))
        self.assertFalse(self.size(doc, 75))

    def test_a_bullet_nothing_colours_is_the_colour_of_its_text(self) -> None:
        doc = self.deck('<a:buChar char="•"/>', list_style="")
        self.assertTrue(self.colour(doc, "0070C0"))
        self.assertFalse(self.colour(doc, "FF0000"))

    def test_following_the_text_overrides_what_the_shape_inherits(self) -> None:
        inherited = self.deck("")
        self.assertTrue(self.colour(inherited, "FF0000"))
        self.assertTrue(self.size(inherited, 75))
        follows = self.deck("<a:buClrTx/><a:buSzTx/>")
        self.assertTrue(self.colour(follows, "0070C0"))
        self.assertFalse(self.colour(follows, "FF0000"))
        self.assertTrue(self.size(follows, 100))
        self.assertFalse(self.size(follows, 75))

    def test_a_size_in_points_is_read_against_the_text(self) -> None:
        doc = self.deck('<a:buSzPts val="900"/>')
        self.assertTrue(self.size(doc, 50))
        self.assertFalse(self.size(doc, 75))

    def test_a_picture_bullet_shows_no_colour(self) -> None:
        doc = self.deck(
            '<a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buBlip><a:blip r:embed="rIdBullet"/></a:buBlip>'
        )
        self.assertFalse(self.colour(doc, "FF0000"))

    SLOT_THEME = (
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
        "</a:clrScheme></a:themeElements>"
    )

    def test_a_theme_slot_answers_for_the_hex_libreoffice_saves_it_as(self) -> None:
        def themed(properties: str, run: str = self.RUN) -> OpenXmlPackage:
            body = f'<a:p><a:pPr>{properties}<a:buChar char="•"/></a:pPr>{run}</a:p>'
            return self.presentation(
                [tree(shape(paragraphs=body))], layouts=[tree("")], master=tree(""), theme=self.SLOT_THEME
            )

        slot_run = self.RUN.replace('<a:srgbClr val="0070C0"/>', '<a:srgbClr val="C0504D"/>')
        for doc in (
            themed('<a:buClr><a:schemeClr val="accent2"/></a:buClr>'),
            themed('<a:buClr><a:srgbClr val="C0504D"/></a:buClr>'),
            themed("<a:buClrTx/>", slot_run),
        ):
            for expected in ("accent2", "Accent 2", "C0504D"):
                self.assertTrue(self.colour(doc, expected), expected)
            self.assertFalse(self.colour(doc, "accent1"))
        darker = themed('<a:buClr><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:buClr>')
        self.assertFalse(self.colour(darker, "accent2"))


class InheritedTextStyleTests(TextSlideCase):
    THEME = (
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
        "</a:clrScheme><a:fontScheme>"
        '<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/></a:minorFont>'
        "</a:fontScheme><a:fmtScheme><a:effectStyleLst>"
        "<a:effectStyle><a:effectLst/></a:effectStyle>"
        '<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="23000">'
        '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:effectStyle>'
        "</a:effectStyleLst></a:fmtScheme></a:themeElements>"
    )
    MASTER = (
        tree("")
        + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'
        + '<p:txStyles><p:otherStyle><a:lvl1pPr><a:defRPr sz="4000" i="1"/></a:lvl1pPr>'
        + "</p:otherStyle></p:txStyles>"
    )
    DEFAULT_TEXT_STYLE = (
        "<p:defaultTextStyle>"
        '<a:defPPr><a:defRPr sz="2000" lang="zh-CN"/></a:defPPr>'
        '<a:lvl1pPr algn="ctr"><a:defRPr sz="2400" b="1">'
        '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        '<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>'
        "</p:defaultTextStyle>"
    )
    SHAPE_STYLE = (
        '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
        '<a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef>'
        '<a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef>'
        '<a:fontRef idx="{font}"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
    )

    def deck(self, shapes: str, *, slide_extra: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(shapes) + slide_extra],
            layouts=[tree("")],
            master=self.MASTER,
            theme=self.THEME,
            presentation_body=self.DEFAULT_TEXT_STYLE,
        )

    def styled(self, text: str, font: str = "minor", **options: str) -> str:
        return shape(text, **options).replace(
            "</p:spPr>", "</p:spPr>" + self.SHAPE_STYLE.format(font=font)
        )

    def test_a_text_box_draws_from_the_presentations_default_text_style(self) -> None:
        doc = self.deck(shape("文本框") + shape("第二级", paragraphs=paragraph("第二级", properties='<a:pPr lvl="1"/>')))
        self.assertTrue(self.check(doc, "ppt_text_font_size", slide=1, text="文本框", expected_size_pt=24))
        self.assertFalse(self.check(doc, "ppt_text_font_size", slide=1, text="文本框", expected_size_pt=40))
        self.assertTrue(self.check(doc, "ppt_text_bold", slide=1, text="文本框"))
        self.assertFalse(self.check(doc, "ppt_text_italic", slide=1, text="文本框"))
        self.assertTrue(
            self.check(doc, "ppt_paragraph_alignment", slide=1, text="文本框", expected_alignment="center")
        )
        self.assertTrue(self.check(doc, "ppt_text_color", slide=1, text="文本框", expected_color="000000"))
        self.assertTrue(self.check(doc, "ppt_text_font_size", slide=1, text="第二级", expected_size_pt=20))

    def test_an_inserted_shape_paints_its_text_in_its_style_colour(self) -> None:
        doc = self.deck(
            self.styled("白字")
            + self.styled(
                "红字",
                paragraphs="<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>"
                "</a:rPr><a:t>红字</a:t></a:r></a:p>",
            )
            + self.styled("标题字体", font="major")
        )
        self.assertTrue(self.check(doc, "ppt_text_color", slide=1, text="白字", expected_color="FFFFFF"))
        self.assertFalse(self.check(doc, "ppt_text_color", slide=1, text="白字", expected_color="000000"))
        self.assertTrue(self.check(doc, "ppt_text_color", slide=1, text="红字", expected_color="FF0000"))
        self.assertTrue(
            self.check(doc, "ppt_text_font", slide=1, text="标题字体", expected_fonts=["Cambria"], script="latin")
        )
        self.assertTrue(
            self.check(doc, "ppt_text_font", slide=1, text="白字", expected_fonts=["Calibri"], script="latin")
        )
        self.assertTrue(
            self.check(
                doc, "ppt_format_matches_reference", slide=1, text="标题字体", reference_text="白字",
                properties=["color"],
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_format_matches_reference", slide=1, text="红字", reference_text="白字",
                properties=["color"],
            )
        )

    def test_a_face_matches_its_reference_however_the_face_is_spelled(self) -> None:
        def typed(text: str, face: str) -> str:
            return shape(
                text,
                paragraphs=(
                    f'<a:p><a:r><a:rPr><a:latin typeface="{face}"/><a:ea typeface="{face}"/>'
                    f"</a:rPr><a:t>{text}</a:t></a:r></a:p>"
                ),
            )

        doc = self.deck(typed("参考", "SimSun") + typed("宋体字", "宋体") + typed("黑体字", "黑体"))
        params = {"slide": 1, "reference_text": "参考", "properties": ["font"]}
        self.assertTrue(self.check(doc, "ppt_format_matches_reference", text="宋体字", **params))
        self.assertFalse(self.check(doc, "ppt_format_matches_reference", text="黑体字", **params))

    def test_a_shape_style_draws_the_theme_shadow(self) -> None:
        doc = self.deck(
            self.styled("样式阴影")
            + self.styled("无阴影", properties="<a:effectLst/>")
            + shape("文本框")
        )
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1, text="样式阴影"))
        self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=1, text="无阴影"))
        self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=1, text="文本框"))

    def test_a_placeholder_its_master_style_does_not_size_is_set_at_18_points(self) -> None:
        doc = self.deck(shape("无字号标题", placeholder='<p:ph type="title"/>'))
        self.assertTrue(self.check(doc, "ppt_text_font_size", slide=1, text="无字号标题", expected_size_pt=18))
        self.assertFalse(self.check(doc, "ppt_text_font_size", slide=1, text="无字号标题", expected_size_pt=24))
        self.assertTrue(self.check(doc, "ppt_text_font_size", slide=1, expected_size_pt=18))

    def test_the_nearest_fill_of_any_kind_decides_the_text_colour(self) -> None:
        gradient = (
            '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="00B050"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="0070C0"/></a:gs></a:gsLst></a:gradFill>'
        )

        def painted(text: str, fill: str) -> str:
            return shape(text, paragraphs=f"<a:p><a:r><a:rPr>{fill}</a:rPr><a:t>{text}</a:t></a:r></a:p>")

        doc = self.deck(
            painted("渐变字", gradient) + painted("渐变字二", gradient) + painted("无填充", "<a:noFill/>")
            + shape("默认字")
        )
        for text in ("渐变字", "无填充"):
            self.assertFalse(self.check(doc, "ppt_text_color", slide=1, text=text, expected_color="000000"))
        self.assertTrue(self.check(doc, "ppt_text_color", slide=1, text="默认字", expected_color="000000"))
        params = {"slide": 1, "properties": ["color"]}
        self.assertFalse(
            self.check(doc, "ppt_format_matches_reference", text="渐变字", reference_text="默认字", **params)
        )
        self.assertTrue(
            self.check(doc, "ppt_format_matches_reference", text="渐变字二", reference_text="渐变字", **params)
        )
        numbered = self.deck(
            shape(paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>")
            + shape(paragraphs=f"<a:p>{NUMBER_FIELD.replace('<a:rPr/>', '<a:rPr><a:noFill/></a:rPr>')}</a:p>")
        )
        self.assertFalse(self.check(numbered, "ppt_slide_number_color", slide=1, expected_color="000000"))
        plain = self.deck(shape(paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>"))
        self.assertTrue(self.check(plain, "ppt_slide_number_color", slide=1, expected_color="000000"))

    def test_a_placeholder_draws_the_effects_of_the_placeholder_it_fills(self) -> None:
        shadow = '<a:effectLst><a:outerShdw dist="190500"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>'
        title, body = '<p:ph type="title"/>', '<p:ph type="body" idx="1"/>'
        doc = self.presentation(
            [
                tree(
                    shape("版式阴影", placeholder=title)
                    + shape("母版阴影", placeholder=body, identifier="11")
                ),
                tree(shape("取消阴影", placeholder=title, properties="<a:effectLst/>")),
            ],
            layouts=[tree(shape(placeholder=title, properties=shadow) + shape(placeholder=body, identifier="11"))],
            master=self.MASTER.replace(
                tree(""), tree(shape(placeholder='<p:ph type="body"/>', properties=shadow))
            ),
            theme=self.THEME,
        )
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1, text="版式阴影"))
        self.assertTrue(self.check(doc, "ppt_shape_shadow", slide=1, text="母版阴影"))
        self.assertFalse(self.check(doc, "ppt_shape_shadow", slide=2, text="取消阴影"))

    def test_a_slides_colour_map_override_repaints_its_scheme_colours(self) -> None:
        run = (
            '<a:p><a:r><a:rPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:rPr>'
            "<a:t>背景色文字</a:t></a:r></a:p>"
        )
        dark = self.deck(
            shape("背景色文字", paragraphs=run),
            slide_extra='<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" '
            'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" '
            'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>',
        )
        self.assertTrue(self.check(dark, "ppt_text_color", slide=1, text="背景色文字", expected_color="000000"))
        self.assertFalse(self.check(dark, "ppt_text_color", slide=1, text="背景色文字", expected_color="FFFFFF"))
        kept = self.deck(
            shape("背景色文字", paragraphs=run),
            slide_extra="<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>",
        )
        self.assertTrue(self.check(kept, "ppt_text_color", slide=1, text="背景色文字", expected_color="FFFFFF"))


def group(members: str, *, name: str = "组合 1", identifier: str = "3") -> str:
    """A group whose child box is the slide's own, so its members are drawn where they say."""
    return (
        f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvGrpSpPr/>'
        "<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"
        f'<a:off x="0" y="0"/><a:ext cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>'
        f'<a:chOff x="0" y="0"/><a:chExt cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>'
        f"</a:xfrm></p:grpSpPr>{members}</p:grpSp>"
    )


def alternate(choice: str, fallback: str) -> str:
    """An mc:AlternateContent whose choice PowerPoint takes, the way it writes an equation box."""
    return (
        f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:a14="{A14}">'
        f'<mc:Choice Requires="a14">{choice}</mc:Choice>'
        f"<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"
    )


class GroupedObjectTests(TextSlideCase):
    def test_a_group_does_not_answer_for_its_members_text(self) -> None:
        banner = shape("横幅", identifier="4", properties=transform(x=2 * CM, cx=20 * CM), geometry="rect")
        button = shape("按钮", identifier="5", properties=transform(x=24 * CM, cx=4 * CM), geometry="ellipse")
        doc = self.presentation([tree(group(banner + button))])
        self.assertFalse(self.check(doc, "ppt_shape_position", slide=1, text="按钮", expected_left_cm=0))
        self.assertTrue(self.check(doc, "ppt_shape_position", slide=1, text="按钮", expected_left_cm=24))
        self.assertTrue(self.check(doc, "ppt_shape_geometry", slide=1, text="按钮", expected_geometry="ellipse"))
        self.assertFalse(self.check(doc, "ppt_shape_geometry", slide=1, text="按钮", expected_geometry="rect"))
        self.assertTrue(self.check(doc, "ppt_shape_position", slide=1, text="组合 1", expected_left_cm=0))

    def test_the_ribbon_names_of_the_common_presets(self) -> None:
        doc = self.presentation(
            [tree(shape("甲", geometry="rect") + shape("乙", geometry="ellipse") + shape("丙", geometry="triangle"))]
        )
        for text, names in (
            ("甲", ("Rectangle", "矩形", "rect")),
            ("乙", ("Oval", "椭圆", "ellipse")),
            ("丙", ("Isosceles Triangle", "等腰三角形", "triangle")),
        ):
            for name in names:
                self.assertTrue(self.check(doc, "ppt_shape_geometry", slide=1, text=text, expected_geometry=name))
        self.assertFalse(self.check(doc, "ppt_shape_geometry", slide=1, text="甲", expected_geometry="椭圆"))
        self.assertTrue(
            self.check(doc, "ppt_shape_text_columns", slide=1, text="乙", geometry="Oval", expected_count=1)
        )

    def test_a_placeholder_stating_no_geometry_is_drawn_as_its_layout_says(self) -> None:
        title = '<p:ph type="title"/>'
        master = tree(shape("", placeholder=title, geometry="roundRect"))
        doc = self.presentation(
            [tree(shape("年度计划", placeholder=title))],
            layouts=[tree(shape("", placeholder=title))],
            master=master,
        )
        self.assertTrue(self.check(doc, "ppt_shape_geometry", slide=1, text="年度计划", expected_geometry="roundRect"))
        plain = self.presentation(
            [tree(shape("年度计划", placeholder=title))], layouts=[tree(shape("", placeholder=title))]
        )
        self.assertTrue(self.check(plain, "ppt_shape_geometry", slide=1, text="年度计划", expected_geometry="矩形"))

    def test_a_connector_inside_a_group_is_on_the_slide(self) -> None:
        connector = (
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="连接符 8"/><p:cNvCxnSpPr>'
            '<a:stCxn id="4" idx="3"/><a:endCxn id="5" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
            f"<p:spPr>{transform()}</p:spPr></p:cxnSp>"
        )
        doc = self.presentation(
            [tree(group(shape("提交", identifier="4") + shape("审批", identifier="5") + connector))]
        )
        self.assertTrue(self.check(doc, "ppt_connector_endpoints", slide=1))


class GroupedLinkTests(HyperlinkCase):
    """A grouped navigation bar: each button answers for its own link, the group by its name."""

    BUTTONS = (
        shape("首页", identifier="4", hyperlink=hlink(rid="rIdA", action=SLIDE_JUMP))
        + shape("末页", identifier="5", hyperlink=hlink(rid="rIdB", action=SLIDE_JUMP))
        + shape("官网", identifier="6", hyperlink=hlink(rid="rIdWeb"))
        + shape("帮助", identifier="7")
    )
    RELS = (
        relationship("rIdA", SLIDE_TYPE, "slide2.xml")
        + relationship("rIdB", SLIDE_TYPE, "slide3.xml")
        + relationship("rIdWeb", HYPERLINK_TYPE, "https://www.example.com/", mode="External")
    )

    def test_a_button_in_a_group_answers_for_its_own_link_alone(self) -> None:
        for grouped in (False, True):
            with self.subTest(grouped=grouped):
                buttons = group(self.BUTTONS, name="导航栏") if grouped else self.BUTTONS
                doc = self.deck(buttons, rels=self.RELS)
                self.assertTrue(
                    self.check(doc, "ppt_hyperlink_target_slide", slide=1, shape_name="首页", expected_slide=2)
                )
                self.assertFalse(
                    self.check(doc, "ppt_hyperlink_target_slide", slide=1, shape_name="首页", expected_slide=3)
                )
                self.assertFalse(
                    self.check(doc, "ppt_hyperlink_show_action", slide=1, shape_name="首页", expected_action="last")
                )
                self.assertFalse(self.check(doc, "ppt_shape_hyperlink", slide=1, shape_name="帮助"))
                self.assertTrue(
                    self.check(
                        doc, "ppt_shape_hyperlink", slide=1, shape_name="帮助", expected_present=False, seed=doc
                    )
                )
                self.assertFalse(
                    self.check(doc, "ppt_hyperlink_external_kind", slide=1, shape_name="帮助", expected_kind="web")
                )
                self.assertTrue(
                    self.check(doc, "ppt_hyperlink_external_kind", slide=1, shape_name="官网", expected_kind="web")
                )

    def test_a_group_answers_by_its_name_for_every_link_inside(self) -> None:
        doc = self.deck(group(self.BUTTONS, name="导航栏"), rels=self.RELS)
        self.assertTrue(
            self.check(doc, "ppt_hyperlink_target_slide", slide=1, shape_name="导航栏", expected_slide=3)
        )
        self.assertTrue(
            self.check(doc, "ppt_hyperlink_external_kind", slide=1, shape_name="导航栏", expected_kind="web")
        )


class NegatedBodyStateTests(TextSlideCase):

    def test_a_default_or_negated_body_state_holds_for_every_box(self) -> None:
        doc = self.presentation(
            [
                tree(
                    shape("甲", body='wrap="none" anchor="ctr" numCol="2" lIns="0"', body_children="<a:spAutoFit/>")
                    + shape("乙")
                )
            ]
        )
        # Each rule's state that one box shows, then the state asking for which
        # has to hold for every box: the default, or for wrap the negation.
        for name, one, everywhere, holder in (
            ("ppt_shape_text_wrap", {"expected_wrap": True}, {"expected_wrap": False}, "甲"),
            ("ppt_shape_text_columns", {"expected_count": 2}, {"expected_count": 1}, "乙"),
            ("ppt_shape_text_autofit", {"expected_autofit": "resize_shape"}, {"expected_autofit": "none"}, "乙"),
            ("ppt_shape_text_inset", {"side": "left", "expected_cm": 0}, {"side": "left", "expected_cm": 0.254}, "乙"),
        ):
            with self.subTest(name):
                self.assertTrue(self.check(doc, name, slide=1, **one))
                self.assertFalse(self.check(doc, name, slide=1, **everywhere))
                self.assertTrue(self.check(doc, name, slide=1, text=holder, **everywhere))
        # The anchor is asked of paragraphs: without text every box on the slide
        # has to hold its text so, whichever anchor is asked.
        with self.subTest("ppt_shape_text_anchor"):
            for anchor, holder in (("center", "甲"), ("top", "乙")):
                self.assertFalse(self.check(doc, "ppt_shape_text_anchor", slide=1, expected_anchor=anchor))
                self.assertTrue(self.check(doc, "ppt_shape_text_anchor", slide=1, text=holder, expected_anchor=anchor))

    def test_the_branch_powerpoint_passes_over_is_not_a_box(self) -> None:
        choice = shape("公式", identifier="9", body='wrap="none"')
        fallback = shape("公式", identifier="9")
        doc = self.presentation([tree(alternate(choice, fallback))])
        self.assertTrue(self.check(doc, "ppt_shape_text_wrap", slide=1, expected_wrap=False))


class SlideObjectCountTests(TextSlideCase):
    def test_an_equation_box_is_one_object(self) -> None:
        equation = alternate(shape("公式", identifier="9"), shape("公式", identifier="9"))
        doc = self.presentation([tree(shape("标题") + equation)])
        self.assertTrue(self.check(doc, "ppt_slide_shape_count", slide=1, expected_count=2))
        self.assertFalse(self.check(doc, "ppt_slide_shape_count", slide=1, expected_count=1))
        self.assertTrue(self.check(doc, "ppt_slide_shape_count", slide=1, shape_kind="shape", expected_count=2))
        self.assertTrue(self.check(doc, "ppt_shape_z_order", slide=1, text="公式", position="front"))
        self.assertFalse(self.check(doc, "ppt_shape_z_order", slide=1, text="标题", position="front"))


P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
THREADING_URI = "{C676402C-5697-4E1C-873F-D02D1690AC5C}"


def legacy_comment(author: str, text: str, parent: str = "") -> str:
    """One legacy p:cm, as PowerPoint 2013-2019 writes it, a reply naming the comment it answers."""
    threading = f'<p15:parentCm authorId="{parent}" idx="1"/>' if parent else ""
    return (
        f'<p:cm authorId="{author}" idx="1"><p:pos x="10" y="10"/><p:text>{text}</p:text>'
        f'<p:extLst><p:ext uri="{THREADING_URI}"><p15:threadingInfo xmlns:p15="{P15}" timeZoneBias="-480">'
        f"{threading}</p15:threadingInfo></p:ext></p:extLst></p:cm>"
    )


class LegacyCommentThreadTests(TextSlideCase):
    def test_a_legacy_reply_belongs_to_its_thread(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            comments={1: legacy_comment("0", "请核对数据") + legacy_comment("1", "已核对", parent="0")},
        )
        self.assertTrue(self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=1))
        self.assertFalse(self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=2))

    def test_two_legacy_comments_without_a_parent_are_two(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))],
            comments={1: legacy_comment("0", "请核对数据") + legacy_comment("1", "第二条")},
        )
        self.assertTrue(self.check(doc, "ppt_slide_comment_count", slide=1, expected_count=2))


class MasterTextBoxNumberTests(TextSlideCase):
    """A slide-number field in an ordinary text box on the master numbers every slide."""

    THEME = (
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
        "</a:clrScheme></a:themeElements>"
    )

    def deck(self, number_properties: str = "", *, slide_attributes: list[str] | None = None) -> OpenXmlPackage:
        field = NUMBER_FIELD.replace("<a:rPr/>", f"<a:rPr>{number_properties}</a:rPr>")
        master = tree(shape(paragraphs=f"<a:p>{field}</a:p>", name="TextBox 9", identifier="9")) + (
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'
        )
        return self.presentation(
            [tree(shape("封面")), tree(shape("正文"))],
            layouts=[tree("")],
            master=master,
            theme=self.THEME,
            slide_attributes=slide_attributes,
        )

    def test_the_number_is_shown_on_every_slide(self) -> None:
        doc = self.deck()
        self.assertTrue(self.check(doc, "ppt_slide_number_present"))
        self.assertFalse(self.check(doc, "ppt_slide_number_present", expected_present=False))
        self.assertFalse(self.check(doc, "ppt_first_slide_hides_slide_number"))

    def test_a_slide_hiding_background_graphics_hides_it(self) -> None:
        doc = self.deck(slide_attributes=['showMasterSp="0"'])
        self.assertTrue(self.check(doc, "ppt_first_slide_hides_slide_number"))
        self.assertTrue(self.check(doc, "ppt_slide_number_present", slide=1, expected_present=False, seed=doc))
        self.assertTrue(self.check(doc, "ppt_slide_number_present", slide=2))

    def test_a_theme_slot_names_the_colour_it_paints(self) -> None:
        doc = self.deck('<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>')
        for expected in ("accent1", "Accent 1", "4F81BD"):
            with self.subTest(expected=expected):
                self.assertTrue(self.check(doc, "ppt_slide_number_color", expected_color=expected))
        self.assertFalse(self.check(doc, "ppt_slide_number_color", expected_color="Text 1"))
        plain = self.deck()
        self.assertTrue(self.check(plain, "ppt_slide_number_color", expected_color="Text 1"))
        self.assertTrue(self.check(plain, "ppt_slide_number_color", expected_color="tx1"))


class AbsentSlideSizeTests(TextSlideCase):
    def test_a_deck_stating_no_slide_size_fails(self) -> None:
        doc = self.presentation([tree(shape("甲"))])
        root = self.root / f"deck{self._count}.pptx"
        stripped = self.root / "no_size.pptx"
        with zipfile.ZipFile(root) as source, zipfile.ZipFile(stripped, "w") as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "ppt/presentation.xml":
                    data = data.replace(f'<p:sldSz cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>'.encode(), b"")
                target.writestr(item, data)
        self.assertTrue(self.check(doc, "ppt_slide_size", expected_width_cm=33.867))
        self.assertFalse(self.check(OpenXmlPackage(stripped), "ppt_slide_size", expected_width_cm=25.4))


class DoubleStrikeTests(TextSlideCase):
    def test_a_double_strike_is_its_own_state(self) -> None:
        body = "<a:p>" + styled_run("双删除线", strike="dblStrike") + styled_run("单删除线", strike="sngStrike") + "</a:p>"
        doc = self.presentation([tree(shape(paragraphs=body))])
        self.assertTrue(self.check(doc, "ppt_text_strike", slide=1, text="双删除线", expected_strike="dblStrike"))
        self.assertFalse(self.check(doc, "ppt_text_strike", slide=1, text="双删除线", expected_strike="sngStrike"))
        self.assertFalse(self.check(doc, "ppt_text_strike", slide=1, text="单删除线", expected_strike="dblStrike"))


class AlternateContentReadingTests(TextSlideCase):
    """The helpers read only the mc:AlternateContent branch PowerPoint takes."""

    def test_text_shapes_and_runs_come_from_the_taken_branch(self) -> None:
        doc = self.presentation([tree(alternate(shape("选中分支", identifier="9"), shape("后备分支", identifier="9")))])
        texts = [ppt_shape_text(found) for found in ppt_text_shapes(ppt_shape_tree(doc, 1))]
        self.assertEqual(texts, ["选中分支"])
        root = ppt_slide_root(doc, 1)
        self.assertIsNotNone(ppt_run_with_text(root, "选中分支"))
        self.assertIsNone(ppt_run_with_text(root, "后备分支"))
        self.assertTrue(self.check(doc, "ppt_shape_text", slide=1, expected_texts=["选中分支"]))
        self.assertFalse(self.check(doc, "ppt_shape_text", slide=1, expected_texts=["后备分支"]))

    def test_slide_timing_is_read_from_the_taken_branch(self) -> None:
        timing = '<p:timing><p:tnLst><p:par><p:cTn id="1"/></p:par></p:tnLst></p:timing>'
        body = tree(shape("甲")) + (
            f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:p14="{POWERPOINT_2010}">'
            f'<mc:Choice Requires="p14">{timing}</mc:Choice><mc:Fallback/></mc:AlternateContent>'
        )
        doc = self.presentation([body])
        self.assertIsNotNone(ppt_slide_timing(doc, 1))

    def test_an_unstated_rotation_is_upright(self) -> None:
        upright = ET.fromstring(f"<p:sp {NAMESPACES}><p:spPr>{transform()}</p:spPr></p:sp>")
        turned = ET.fromstring(
            f'<p:sp {NAMESPACES}><p:spPr><a:xfrm rot="5400000"/></p:spPr></p:sp>'
        )
        self.assertEqual(ppt_rotation_degrees(upright), 0.0)
        self.assertEqual(ppt_rotation_degrees(turned), 90.0)


class PhraseScopedLinkTests(TextSlideCase):
    """A contents box whose two entries jump to different slides (bug item 1)."""

    def contents(self, first_target: str, second_target: str) -> OpenXmlPackage:
        body = (
            "<a:p>" + linked_run("第一章", hlink(rid="rIdA", action=SLIDE_JUMP)) + "</a:p>"
            "<a:p>" + linked_run("第二章", hlink(rid="rIdB", action=SLIDE_JUMP)) + "</a:p>"
        )
        return self.presentation(
            [tree(shape(name="目录", paragraphs=body)), tree(shape("第一章")), tree(shape("第二章"))],
            slide_rels=[
                relationship("rIdA", SLIDE_TYPE, first_target)
                + relationship("rIdB", SLIDE_TYPE, second_target),
                "",
                "",
            ],
        )

    def target(self, doc: OpenXmlPackage, phrase: str, expected: int) -> bool:
        return self.check(
            doc, "ppt_hyperlink_target_slide", slide=1, shape_name=phrase, expected_slide=expected
        )

    def test_a_phrase_reads_only_the_link_on_its_own_run(self) -> None:
        doc = self.contents("slide2.xml", "slide3.xml")
        self.assertTrue(self.target(doc, "第一章", 2))
        self.assertFalse(self.target(doc, "第一章", 3))
        self.assertTrue(self.target(doc, "第二章", 3))
        self.assertFalse(self.target(doc, "第二章", 2))
        # Naming the box itself still takes every link it draws.
        self.assertTrue(self.target(doc, "目录", 2))
        self.assertTrue(self.target(doc, "目录", 3))

    def test_swapping_the_two_targets_follows_the_phrase(self) -> None:
        swapped = self.contents("slide3.xml", "slide2.xml")
        self.assertTrue(self.target(swapped, "第一章", 3))
        self.assertFalse(self.target(swapped, "第一章", 2))
        self.assertTrue(self.target(swapped, "第二章", 2))
        self.assertFalse(self.target(swapped, "第二章", 3))


class ThemeSlotTextColorTests(TextSlideCase):
    """A run painted a scheme slot answers to the colour the clrMap paints it (bug item 2)."""

    THEME = (
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '</a:clrScheme></a:themeElements>'
    )
    MASTER = tree("") + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'

    def painted(self, slot: str) -> OpenXmlPackage:
        run = (
            f'<a:p><a:r><a:rPr><a:solidFill><a:schemeClr val="{slot}"/></a:solidFill></a:rPr>'
            "<a:t>配色文字</a:t></a:r></a:p>"
        )
        return self.presentation(
            [tree(shape(paragraphs=run))], layouts=[tree("")], master=self.MASTER, theme=self.THEME
        )

    def color(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "ppt_text_color", slide=1, text="配色文字", expected_color=expected)

    def test_a_light_run_answers_background_one_through_the_map(self) -> None:
        light = self.painted("lt1")
        for expected in ("bg1", "背景1", "white", "白色", "FFFFFF"):
            self.assertTrue(self.color(light, expected), expected)
        for expected in ("tx1", "文字1", "black", "黑色"):
            self.assertFalse(self.color(light, expected), expected)

    def test_a_dark_run_answers_text_one_through_the_map(self) -> None:
        dark = self.painted("dk1")
        for expected in ("tx1", "文字1", "black", "黑色", "000000"):
            self.assertTrue(self.color(dark, expected), expected)
        self.assertFalse(self.color(dark, "背景1"))


class SlideNumberColorToleranceTests(TextSlideCase):
    """The slide-number colour rule allows the usual per-channel window by default (bug item 9)."""

    def numbered(self, color: str) -> OpenXmlPackage:
        field = (
            '<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
            f'<a:rPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr>'
            "<a:t>1</a:t></a:fld></a:p>"
        )
        return self.presentation([tree(shape(paragraphs=field))])

    def test_a_shade_a_channel_off_still_answers_without_an_explicit_tolerance(self) -> None:
        close = self.numbered("FEFEFE")
        self.assertTrue(self.check(close, "ppt_slide_number_color", slide=1, expected_color="FFFFFF"))
        self.assertFalse(
            self.check(close, "ppt_slide_number_color", slide=1, expected_color="FFFFFF", tolerance=0)
        )
        far = self.numbered("F0F0F0")
        self.assertFalse(self.check(far, "ppt_slide_number_color", slide=1, expected_color="FFFFFF"))


class SeedSlideFollowingTests(TextSlideCase):
    """A seed slide is followed into the submission by what the slides say, not by p:sldId."""

    AGENDA = tree(shape("Agenda"))
    BUDGET = tree(shape("Budget") + shape("Draft stamp", identifier="11"))
    CLOSE = tree(shape("Close"))

    def test_the_slide_is_found_where_it_moved(self) -> None:
        seed = self.presentation([self.AGENDA, self.BUDGET, self.CLOSE])
        # The builder numbers ids 256 on in show order, as a LibreOffice save does.
        first_deleted = self.presentation([self.BUDGET, self.CLOSE])
        self.assertEqual(ppt_matching_slide_position(seed, first_deleted, 2), 1)
        reordered = self.presentation([self.CLOSE, self.AGENDA, self.BUDGET])
        self.assertEqual(ppt_matching_slide_position(seed, reordered, 2), 3)
        self.assertEqual(ppt_matching_slide_position(seed, seed, 2), 2)

    def test_an_edited_slide_is_the_one_left_where_it_was(self) -> None:
        seed = self.presentation([self.AGENDA, self.BUDGET, self.CLOSE])
        edited = self.presentation([self.AGENDA, tree(shape("Budget")), self.CLOSE])
        self.assertEqual(ppt_matching_slide_position(seed, edited, 2), 2)
        moved_and_edited = self.presentation([tree(shape("Budget")), self.CLOSE])
        self.assertEqual(ppt_matching_slide_position(seed, moved_and_edited, 2), 1)

    def test_a_deleted_slide_is_not_found(self) -> None:
        seed = self.presentation([self.AGENDA, self.BUDGET, self.CLOSE])
        deleted = self.presentation([self.AGENDA, self.CLOSE])
        self.assertIsNone(ppt_matching_slide_position(seed, deleted, 2))

    def test_a_slide_put_in_anothers_place_is_not_it(self) -> None:
        seed = self.presentation([self.AGENDA, self.BUDGET, self.CLOSE])
        for second in (tree(""), tree(shape("Forecast"))):
            with self.subTest(second=second):
                replaced = self.presentation([self.AGENDA, second, self.CLOSE])
                self.assertIsNone(ppt_matching_slide_position(seed, replaced, 2))
        # A slide that drew one object shows, once it is removed, what a slide put in its place does.
        stamp = self.presentation([self.AGENDA, tree(shape("Draft stamp")), self.CLOSE])
        self.assertEqual(
            ppt_matching_slide_position(stamp, self.presentation([self.AGENDA, tree(""), self.CLOSE]), 2), 2
        )

    def test_an_object_left_in_place_keeps_the_slide(self) -> None:
        placed = picture("Chart", properties=transform(CM, CM, 8 * CM, 5 * CM))
        seed = self.presentation([self.AGENDA, tree(placed + shape("Draft stamp", identifier="11")), self.CLOSE])
        kept = self.presentation([self.AGENDA, tree(placed + shape("Final", identifier="11")), self.CLOSE])
        self.assertEqual(ppt_matching_slide_position(seed, kept, 2), 2)
        moved = picture("Chart", properties=transform(10 * CM, CM, 8 * CM, 5 * CM))
        elsewhere = self.presentation([self.AGENDA, tree(moved + shape("Final", identifier="11")), self.CLOSE])
        self.assertIsNone(ppt_matching_slide_position(seed, elsewhere, 2))


class ReplacedLayoutSlideTests(TextSlideCase):
    """A new slide of the seed slide's layout draws its placeholders where the seed slide's were."""

    TITLE = '<p:ph type="title"/>'
    BODY = '<p:ph idx="1"/>'
    TITLE_PLACE = transform(CM, CM, 20 * CM, 2 * CM)
    BODY_PLACE = transform(CM, 4 * CM, 20 * CM, 10 * CM)
    LAYOUT = tree(
        shape("", placeholder=TITLE, properties=TITLE_PLACE, identifier="2")
        + shape("", placeholder=BODY, properties=BODY_PLACE, identifier="3")
    )

    def slide(self, title: str, body: str, *, title_place: str = "", body_place: str = "") -> str:
        return tree(
            shape(title, placeholder=self.TITLE, properties=title_place, identifier="2")
            + shape(body, placeholder=self.BODY, properties=body_place, identifier="3")
        )

    def deck(self, second: str, *, hidden: bool = False, notes: bool = False) -> OpenXmlPackage:
        return self.presentation(
            [self.slide("项目背景", "项目背景的详细说明"), second, self.slide("实施计划", "实施计划的详细说明")],
            slide_attributes=["", 'show="0"' if hidden else "", ""],
            layouts=[self.LAYOUT],
            master=tree(""),
            notes={2: NotesAndLinkTests.NOTES} if notes else None,
        )

    def negations_hold(self, doc: OpenXmlPackage, seed: OpenXmlPackage) -> list[bool]:
        return [
            self.check(doc, "ppt_slide_hidden", slide=2, expected_hidden=False, seed=seed),
            self.check(doc, "ppt_slide_notes_empty", slide=2, seed=seed),
            self.check(doc, "ppt_shape_text", slide=2, expected_texts=["保密"], relation="absent", seed=seed),
        ]

    def test_a_new_slide_of_the_layout_is_not_the_slide_it_replaced(self) -> None:
        for places in ({}, {"title_place": self.TITLE_PLACE, "body_place": self.BODY_PLACE}):
            with self.subTest(stated=bool(places)):
                # Stating the layout's rectangle, as LibreOffice writes every placeholder, is the same place.
                seed = self.deck(self.slide("保密附录", "保密附录的详细说明", **places), hidden=True, notes=True)
                replaced = self.deck(self.slide("新增页面", "随便写点", **places))
                self.assertIsNone(ppt_matching_slide_position(seed, replaced, 2))
                self.assertEqual(self.negations_hold(replaced, seed), [False, False, False])

    def test_an_object_in_a_place_of_its_own_keeps_the_slide(self) -> None:
        moved = transform(3 * CM, CM, 16 * CM, 2 * CM)
        seed = self.deck(self.slide("保密附录", "保密附录的详细说明", title_place=moved), hidden=True, notes=True)
        edited = self.deck(self.slide("附录", "附录的详细说明", title_place=moved))
        self.assertEqual(ppt_matching_slide_position(seed, edited, 2), 2)
        self.assertEqual(self.negations_hold(edited, seed), [True, True, True])
        # A frame still saying what it said keeps the slide too.
        unplaced = self.deck(self.slide("保密附录", "保密附录的详细说明"))
        kept = self.deck(self.slide("保密附录", "附录的详细说明"))
        self.assertEqual(ppt_matching_slide_position(unplaced, kept, 2), 2)


class SlideNegationSeedTests(TextSlideCase):
    """Asking a slide to be without something is not answered by deleting the slide."""

    def decks(self, second: str, **seeded: object) -> tuple[OpenXmlPackage, OpenXmlPackage]:
        """The seed, whose slide 2 carries something, and a submission deleting slide 2."""
        slides = [tree(shape("Agenda")), second, tree(shape("Close"))]
        return self.presentation(slides, **seeded), self.presentation([slides[0], slides[2]])

    def test_notes(self) -> None:
        seed, deleted = self.decks(tree(shape("Budget")), notes={2: NotesAndLinkTests.NOTES})
        cleared = self.presentation([tree(shape("Agenda")), tree(shape("Budget")), tree(shape("Close"))])
        notes = {"slide": 2, "expected_text": "先讲逆转一战", "expected_present": False}
        self.assertFalse(self.check(deleted, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertFalse(self.check(deleted, "ppt_slide_notes_text", seed=seed, **notes))
        self.assertTrue(self.check(cleared, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertTrue(self.check(cleared, "ppt_slide_notes_text", seed=seed, **notes))
        self.assertFalse(self.check(seed, "ppt_slide_notes_empty", slide=2, seed=seed))
        # A slide the task adds after it leaves slide 2 the seed's slide.
        appended = self.presentation(
            [tree(shape("Agenda")), tree(shape("Budget")), tree(shape("Close")), tree(shape("Appendix"))]
        )
        self.assertTrue(self.check(appended, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertTrue(self.check(appended, "ppt_slide_notes_text", seed=seed, **notes))
        # Without the seed what changed cannot be told.
        self.assertFalse(self.check(cleared, "ppt_slide_notes_empty", slide=2))

    def test_comments(self) -> None:
        seed, deleted = self.decks(
            tree(shape("Budget") + '<p:contentPart r:id="rIdInk"/>'),
            slide_rels=["", relationship("rIdInk", CUSTOM_XML_TYPE, "../ink/ink1.xml")],
            parts={"ppt/ink/ink1.xml": INK_PART},
            comments={2: '<p:cm authorId="1" idx="1"><p:text>请核对</p:text></p:cm>'},
        )
        cleaned = self.presentation([tree(shape("Agenda")), tree(shape("Budget")), tree(shape("Close"))])
        for doc, verdict in ((deleted, False), (cleaned, True)):
            self.assertIs(self.check(doc, "ppt_slide_comment_count", slide=2, expected_count=0, seed=seed), verdict)
        # A count no slide meets without comments needs no seed.
        self.assertTrue(self.check(seed, "ppt_slide_comment_count", slide=2, expected_count=1))


    def test_a_hyperlink_and_a_slide_number(self) -> None:
        linked = shape("官网", name="链接", hyperlink=hlink(rid="rIdL"))
        number = shape(paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>", placeholder='<p:ph type="sldNum"/>', identifier="13")
        seed, deleted = self.decks(
            tree(shape("Budget") + linked + number),
            slide_rels=["", relationship("rIdL", HYPERLINK_TYPE, "https://example.com/", "External")],
        )
        plain = self.presentation(
            [tree(shape("Agenda")), tree(shape("Budget") + shape("官网", name="链接")), tree(shape("Close"))]
        )
        link = {"slide": 2, "expected_present": False}
        self.assertFalse(self.check(deleted, "ppt_shape_hyperlink", seed=seed, **link))
        self.assertFalse(self.check(deleted, "ppt_slide_number_present", seed=seed, **link))
        self.assertFalse(self.check(seed, "ppt_shape_hyperlink", seed=seed, **link))
        self.assertFalse(self.check(seed, "ppt_slide_number_present", seed=seed, **link))
        self.assertTrue(self.check(plain, "ppt_shape_hyperlink", seed=seed, **link))
        self.assertTrue(self.check(plain, "ppt_slide_number_present", seed=seed, **link))


class LibreOfficeTextBoxTests(TextSlideCase):
    """A text box LibreOffice saved carries a p:style that selects nothing."""

    @staticmethod
    def box(properties: str, style: str) -> str:
        return (
            '<p:sp><p:nvSpPr><p:cNvPr id="5" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform()}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{properties}</p:spPr>'
            f"{style}<p:txBody><a:bodyPr/>{paragraph('Plain note')}</p:txBody></p:sp>"
        )

    def test_references_selecting_nothing_paint_nothing(self) -> None:
        unpainted = (
            '<p:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/>'
            '<a:fontRef idx="minor"/></p:style>'
        )
        painted = (
            '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
            '<a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef>'
            '<a:fontRef idx="minor"/></p:style>'
        )
        cases = (
            ('<a:noFill/><a:ln w="0"><a:noFill/></a:ln>', unpainted, True),
            ("", unpainted, True),
            ("", painted, False),
            ('<a:noFill/><a:ln><a:noFill/></a:ln>', painted, True),
            ('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', unpainted, False),
        )
        for properties, style, text_box in cases:
            with self.subTest(properties=properties, style=style[:30]):
                doc = self.presentation([tree(self.box(properties, style))])
                self.assertIs(self.check(doc, "ppt_slide_shape_count", slide=1, expected_count=1), True)
                (found,) = ppt_text_shapes(ppt_shape_tree(doc, 1))
                self.assertIs(ppt_shape_matches_type(found, "textbox"), text_box)
                self.assertIs(ppt_shape_matches_type(found, "rect"), not text_box)


class FrontPastFurnitureTests(TextSlideCase):
    def test_the_footer_placeholders_written_last_do_not_cover_the_front(self) -> None:
        furniture = (
            shape("", placeholder='<p:ph type="dt" idx="10"/>', identifier="20")
            + shape("", placeholder='<p:ph type="ftr" idx="11"/>', identifier="21")
            + shape("", placeholder='<p:ph type="sldNum" idx="12"/>', identifier="22")
        )
        title = shape("标题", placeholder='<p:ph type="title"/>', identifier="2")
        front = self.presentation([tree(title + shape("Key message", identifier="6") + furniture)])
        self.assertTrue(self.check(front, "ppt_shape_z_order", slide=1, text="Key message", position="front"))
        self.assertFalse(self.check(front, "ppt_shape_z_order", slide=1, text="标题", position="front"))
        self.assertTrue(self.check(front, "ppt_shape_z_order", slide=1, text="标题", position="back"))
        behind = self.presentation([tree(shape("Key message", identifier="6") + title + furniture)])
        self.assertFalse(self.check(behind, "ppt_shape_z_order", slide=1, text="Key message", position="front"))
        self.assertTrue(self.check(behind, "ppt_shape_z_order", slide=1, text="Key message", position="back"))


class WholeWordShapeNameTests(TextSlideCase):
    def test_a_name_inside_another_word_is_not_the_name(self) -> None:
        doc = self.presentation(
            [tree(shape("Quarterly Review", name="Title 1") + shape("Draft", name="Subtitle 2", identifier="11"))]
        )
        rule = {"slide": 1, "shape_name": "Title", "expected_texts": ["Draft"]}
        self.assertFalse(self.check(doc, "ppt_shape_text", relation="equals", **rule))
        self.assertTrue(self.check(doc, "ppt_shape_text", relation="absent", seed=doc, **rule))
        self.assertTrue(
            self.check(doc, "ppt_shape_text", slide=1, shape_name="Title", expected_texts=["Quarterly Review"], relation="equals")
        )
        chinese = self.presentation(
            [tree(shape("年度回顾", name="标题 1") + shape("草稿", name="副标题 2", identifier="11"))]
        )
        self.assertTrue(
            self.check(chinese, "ppt_shape_text", slide=1, shape_name="标题", expected_texts=["草稿"], relation="absent",
                       seed=chinese)
        )

    def test_an_exact_name_wins(self) -> None:
        doc = self.presentation(
            [tree(shape("甲", name="Note") + shape("乙", name="Note 2", identifier="11"))]
        )
        self.assertTrue(
            self.check(doc, "ppt_shape_text", slide=1, shape_name="Note", expected_texts=["乙"], relation="absent", seed=doc)
        )

    def test_a_placeholder_libreoffice_renamed_answers_to_its_kinds_name(self) -> None:
        def deck(title_name: str, body_name: str) -> OpenXmlPackage:
            return self.presentation(
                [
                    tree(
                        shape("Artist talk", name=title_name, placeholder='<p:ph type="title"/>', identifier="2")
                        + shape("Material as argument", name=body_name, placeholder="<p:ph/>", identifier="3")
                        + shape("A good solo", name="Pull quote", identifier="4")
                    )
                ]
            )

        def says(doc: OpenXmlPackage, name: str, text: str) -> bool:
            return self.check(doc, "ppt_shape_text", slide=1, shape_name=name, expected_texts=[text])

        for doc in (deck("Title 1", "Content Placeholder 2"), deck("PlaceHolder 1", "PlaceHolder 2")):
            self.assertTrue(says(doc, "Title 1", "Artist talk"))
            self.assertTrue(says(doc, "Content Placeholder 2", "Material as argument"))
            self.assertFalse(says(doc, "Content Placeholder 2", "Artist talk"))
            self.assertFalse(says(doc, "Content Placeholder 2", "A good solo"))
        # A name of a placeholder's own does not survive a LibreOffice save, so it
        # never answers, before the save or after; the name of its kind does.
        named = deck("Agenda Heading", "Artist Statement")
        self.assertFalse(says(named, "Artist Statement", "Material as argument"))
        self.assertFalse(says(named, "Agenda Heading", "Artist talk"))
        self.assertFalse(says(deck("PlaceHolder 1", "PlaceHolder 2"), "PlaceHolder 2", "Material as argument"))
        self.assertTrue(says(named, "Content Placeholder 2", "Material as argument"))
        self.assertTrue(says(named, "Title 1", "Artist talk"))
        # An object filling no placeholder still answers to its own name.
        self.assertTrue(says(named, "Pull quote", "A good solo"))

    def test_name_levels(self) -> None:
        for key, name, level in (
            ("Title", "Title", 2),
            ("title", "Title 1", 1),
            ("Title", "Main Title", 1),
            ("Title", "Subtitle 2", 0),
            ("Title 1", "Title 10", 0),
            ("Title1", "Title 1", 2),
            ("Box", "Box2", 1),
            ("标题", "标题 1", 1),
            ("标题", "副标题 2", 0),
            ("", "Title", 0),
        ):
            with self.subTest(key=key, name=name):
                self.assertEqual(ppt_name_level(key, name), level)


class ExactLabelPreferenceTests(TextSlideCase):

    def test_an_object_named_exactly_is_the_one_stacked(self) -> None:
        doc = self.presentation(
            [tree(shape("", name="Box", identifier="5") + shape("", name="Box 2", identifier="6"))]
        )
        self.assertFalse(self.check(doc, "ppt_shape_z_order", slide=1, text="Box", position="front"))
        self.assertTrue(self.check(doc, "ppt_shape_z_order", slide=1, text="Box", position="back"))
        self.assertTrue(self.check(doc, "ppt_shape_z_order", slide=1, text="Box 2", position="front"))


class SchemelessSiteTargetTests(unittest.TestCase):
    def test_a_stored_target_without_a_scheme_is_a_file_not_the_site(self) -> None:
        self.assertTrue(ppt_link_reaches("https://www.who.int/news", "who.int"))
        self.assertTrue(ppt_link_reaches("http://data.who.int", "who.int"))
        self.assertFalse(ppt_link_reaches("www.who.int", "who.int"))
        self.assertFalse(ppt_link_reaches("who.int/news", "who.int"))
        self.assertFalse(ppt_link_reaches("mailto:info@who.int", "who.int"))
        self.assertFalse(ppt_link_reaches("https://notwho.int/", "who.int"))


class LibreOfficeFontCloneTests(TextSlideCase):
    """LibreOffice saves its metric clones of the Office faces under the face each stands in for."""

    def deck(self, face: str) -> OpenXmlPackage:
        paragraphs = (
            f'<a:p><a:r><a:rPr><a:latin typeface="{face}"/></a:rPr><a:t>Quarterly outlook</a:t></a:r></a:p>'
            '<a:p><a:r><a:rPr><a:latin typeface="Arial"/></a:rPr><a:t>Footnote</a:t></a:r></a:p>'
        )
        return self.presentation([tree(shape(paragraphs=paragraphs))])

    def test_a_clone_and_the_face_it_stands_in_for_are_one_face(self) -> None:
        params = {"slide": 1, "text": "Quarterly outlook"}
        for face, clone in (
            ("Arial", "Liberation Sans"),
            ("Times New Roman", "Liberation Serif"),
            ("Courier New", "Liberation Mono"),
            ("Calibri", "Carlito"),
            ("Cambria", "Caladea"),
        ):
            for written, asked in ((clone, face), (face, clone)):
                with self.subTest(written=written, asked=asked):
                    doc = self.deck(written)
                    self.assertTrue(self.check(doc, "ppt_text_font", expected_fonts=[asked], **params))
                    self.assertFalse(self.check(doc, "ppt_text_font_differs", expected_fonts=[asked], **params))
        matched = {"slide": 1, "text": "Quarterly outlook", "reference_text": "Footnote", "properties": ["font"]}
        self.assertTrue(self.check(self.deck("Liberation Sans"), "ppt_format_matches_reference", **matched))
        self.assertFalse(self.check(self.deck("Liberation Serif"), "ppt_format_matches_reference", **matched))


class SplitPhraseParagraphTests(TextSlideCase):
    """LibreOffice saves a line feed typed inside a run as a paragraph break."""

    PHRASE = "Contamination stays unseen."

    def deck(self, first: str, second: str) -> OpenXmlPackage:
        paragraphs = (
            paragraph("Contamination", properties=first)
            + paragraph("stays unseen.", properties=second)
            + paragraph("Filter weekly", properties='<a:pPr lvl="2"/>')
        )
        return self.presentation([tree(shape(paragraphs=paragraphs))])

    def test_a_phrase_split_across_paragraphs_is_laid_out_as_all_of_them_are(self) -> None:
        params = {"slide": 1, "text": self.PHRASE}
        both = self.deck('<a:pPr algn="r"/>', '<a:pPr algn="r"/>')
        self.assertTrue(self.check(both, "ppt_paragraph_alignment", expected_alignment="right", **params))
        # The place is the two paragraphs the phrase runs through, not the third.
        self.assertTrue(self.check(both, "ppt_paragraph_level", expected_level=1, **params))
        one = self.deck('<a:pPr algn="r"/>', '<a:pPr algn="ctr"/>')
        for alignment in ("right", "center"):
            self.assertFalse(self.check(one, "ppt_paragraph_alignment", expected_alignment=alignment, **params))
        wide = '<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buChar char="•"/></a:pPr>'
        spaced = self.deck(wide, wide)
        self.assertTrue(self.check(spaced, "ppt_paragraph_line_spacing", expected_multiple=1.5, **params))
        self.assertTrue(self.check(spaced, "ppt_paragraph_bullet", expected_present=True, **params))
        half = self.deck(wide, "")
        for multiple in (1.0, 1.5):
            self.assertFalse(self.check(half, "ppt_paragraph_line_spacing", expected_multiple=multiple, **params))
        for present in (True, False):
            self.assertFalse(self.check(half, "ppt_paragraph_bullet", expected_present=present, **params))

    def test_a_split_phrase_sits_where_its_paragraphs_do(self) -> None:
        doc = self.deck("", "")

        def sits(text: str, position: str, anchor: str = "") -> bool:
            params = {"anchor_text": anchor} if anchor else {}
            return self.check(doc, "ppt_paragraph_position", slide=1, text=text, position=position, **params)

        self.assertTrue(sits(self.PHRASE, "first"))
        self.assertFalse(sits(self.PHRASE, "last"))
        self.assertTrue(sits(self.PHRASE, "before", "Filter weekly"))
        self.assertTrue(sits("Filter weekly", "after", self.PHRASE))
        self.assertFalse(sits("stays unseen.", "after", self.PHRASE))


class WholeSlideParagraphTests(TextSlideCase):
    """A paragraph rule naming no text asks about every paragraph the slide shows."""

    def test_every_paragraph_has_to_answer_when_no_text_is_named(self) -> None:
        title = shape(
            identifier="2", body='anchor="ctr"', paragraphs=paragraph("Agenda", properties='<a:pPr algn="ctr"/>')
        )
        body = shape(
            identifier="3",
            paragraphs=paragraph(
                "First point",
                properties='<a:pPr lvl="1" marL="342900"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="•"/></a:pPr>',
            ),
        )
        mixed = self.presentation([tree(title + body)])
        for name, params in (
            ("ppt_paragraph_alignment", {"expected_alignment": "center"}),
            ("ppt_paragraph_alignment", {"expected_alignment": "left"}),
            ("ppt_paragraph_level", {"expected_level": 1}),
            ("ppt_paragraph_level", {"expected_level": 2}),
            ("ppt_paragraph_left_indent", {"expected_cm": 0}),
            ("ppt_paragraph_left_indent", {"expected_cm": 0.9525}),
            ("ppt_paragraph_spacing", {"side": "before", "expected_points": 6}),
            ("ppt_paragraph_bullet", {"expected_present": True}),
            ("ppt_paragraph_bullet", {"expected_present": False}),
            ("ppt_shape_text_anchor", {"expected_anchor": "center"}),
            ("ppt_shape_text_anchor", {"expected_anchor": "top"}),
        ):
            with self.subTest(name=name, params=params):
                self.assertFalse(self.check(mixed, name, slide=1, **params))
        # Once every paragraph agrees the rule holds; an empty paragraph shows nothing to ask.
        uniform = self.presentation(
            [
                tree(
                    title
                    + shape(
                        identifier="3",
                        body='anchor="ctr"',
                        paragraphs=paragraph("Next steps", properties='<a:pPr algn="ctr"/>') + paragraph(""),
                    )
                )
            ]
        )
        self.assertTrue(self.check(uniform, "ppt_paragraph_alignment", slide=1, expected_alignment="center"))
        self.assertTrue(self.check(uniform, "ppt_shape_text_anchor", slide=1, expected_anchor="center"))
        self.assertFalse(self.check(uniform, "ppt_paragraph_alignment", slide=1, expected_alignment="left"))


class PartialPlaceholderTransformTests(TextSlideCase):
    """python-pptx moves an inheriting placeholder by writing a:off alone."""

    LAYOUT_X = (SLIDE_WIDTH - 20 * CM) // 2

    def deck(self, own: str) -> OpenXmlPackage:
        title = '<p:ph type="title"/>'
        first = shape("First point", identifier="11", properties=transform(x=2 * CM, y=5 * CM, cx=10 * CM, cy=2 * CM))
        return self.presentation(
            [tree(shape("Agenda", placeholder=title, properties=own) + first)],
            layouts=[tree(shape("", placeholder=title, properties=transform(x=self.LAYOUT_X, y=CM, cx=20 * CM, cy=3 * CM)))],
            master=tree(""),
        )

    def test_a_placeholder_takes_what_its_transform_leaves_unstated_from_its_layout(self) -> None:
        params = {"slide": 1, "text": "Agenda"}
        moved = self.deck(f'<a:xfrm><a:off x="{2 * CM}" y="{12 * CM}"/></a:xfrm>')
        self.assertTrue(self.check(moved, "ppt_shape_position", expected_left_cm=2, expected_top_cm=12, **params))
        self.assertFalse(self.check(moved, "ppt_shape_position", expected_left_cm=self.LAYOUT_X / CM, expected_top_cm=1, **params))
        self.assertTrue(
            self.check(moved, "ppt_shape_relative_position", anchor_text="First point", relation="below", **params)
        )
        # The extent alone keeps the layout's offset, so the narrower title is no longer centred.
        resized = self.deck(f'<a:xfrm><a:ext cx="{4 * CM}" cy="{CM}"/></a:xfrm>')
        self.assertTrue(
            self.check(resized, "ppt_shape_position", expected_left_cm=self.LAYOUT_X / CM, expected_top_cm=1, **params)
        )
        self.assertFalse(self.check(resized, "ppt_shape_centered", **params))
        self.assertTrue(self.check(self.deck(""), "ppt_shape_centered", **params))


class MirroredGroupPlacementTests(TextSlideCase):
    """A group mirrored or turned draws its members mirrored and turned about its centre."""

    def grouped(self, attributes: str) -> OpenXmlPackage:
        # The group covers 1-5 cm across and 1-3 cm down; its member fills its top-left centimetre.
        member = shape("Icon", identifier="5", properties=transform(cx=CM, cy=CM))
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group 3"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm{attributes}><a:off x="{CM}" y="{CM}"/><a:ext cx="{4 * CM}" cy="{2 * CM}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{4 * CM}" cy="{2 * CM}"/></a:xfrm></p:grpSpPr>{member}</p:grpSp>'
        )
        return self.presentation([tree(group)])

    def test_a_member_is_drawn_where_the_groups_mirror_and_turn_take_it(self) -> None:
        for attributes, left, top in (
            ("", 1, 1),
            (' flipH="1"', 4, 1),
            (' flipV="1"', 1, 2),
            (' rot="5400000"', 3, 0),
            (' rot="10800000"', 4, 2),
            (' flipH="1" rot="5400000"', 3, 3),
        ):
            with self.subTest(attributes=attributes):
                doc = self.grouped(attributes)
                self.assertTrue(
                    self.check(doc, "ppt_shape_position", slide=1, text="Icon", expected_left_cm=left, expected_top_cm=top)
                )
                if attributes:
                    self.assertFalse(
                        self.check(doc, "ppt_shape_position", slide=1, text="Icon", expected_left_cm=1, expected_top_cm=1)
                    )


class LayoutPlaceholderFallbackTests(TextSlideCase):
    """LibreOffice lays out a Title Slide's subtitle as a body and its centred title as a title."""

    def test_a_subtitle_takes_the_layouts_body_and_a_centred_title_its_title(self) -> None:
        layout = tree(
            shape(
                "",
                placeholder='<p:ph type="title"/>',
                list_style='<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"/></a:lvl1pPr></a:lstStyle>',
            )
            + shape(
                "",
                identifier="11",
                placeholder='<p:ph type="body"/>',
                list_style='<a:lstStyle><a:lvl1pPr algn="l"><a:buChar char="•"/><a:defRPr sz="3200"/></a:lvl1pPr></a:lstStyle>',
            )
        )
        slide = tree(
            shape("Prepared by Treasury", placeholder='<p:ph type="subTitle" idx="1"/>')
            + shape("Budget 2027", identifier="12", placeholder='<p:ph type="ctrTitle"/>')
        )
        doc = self.presentation([slide], layouts=[layout], master=tree(""))
        subtitle = {"slide": 1, "text": "Prepared by Treasury"}
        self.assertTrue(self.check(doc, "ppt_text_font_size", expected_size_pt=32, **subtitle))
        self.assertFalse(self.check(doc, "ppt_text_font_size", expected_size_pt=18, **subtitle))
        self.assertTrue(self.check(doc, "ppt_paragraph_bullet", expected_present=True, **subtitle))
        self.assertTrue(self.check(doc, "ppt_paragraph_alignment", expected_alignment="left", **subtitle))
        title = {"slide": 1, "text": "Budget 2027"}
        self.assertTrue(self.check(doc, "ppt_text_font_size", expected_size_pt=44, **title))
        self.assertTrue(self.check(doc, "ppt_paragraph_alignment", expected_alignment="center", **title))


class UnstatedTextColorTests(TextSlideCase):
    """Letters nothing gives a fill are drawn in the theme's text colour."""

    PARAGRAPHS = (
        '<a:p><a:pPr><a:buChar char="•"/></a:pPr><a:r><a:rPr/><a:t>Source: survey</a:t></a:r></a:p>'
        '<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>Footnote</a:t></a:r></a:p>'
        '<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>Warning</a:t></a:r></a:p>'
    )

    def deck(self, master: str = RenderedColorTests.MASTER) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape(paragraphs=self.PARAGRAPHS))],
            layouts=[tree("")],
            master=master,
            theme=RenderedColorTests.THEME,
        )

    def test_letters_nothing_colours_are_drawn_in_the_text_colour(self) -> None:
        doc = self.deck()
        params = {"slide": 1, "text": "Source: survey"}
        for color in ("black", "000000", "Text 1", "tx1"):
            with self.subTest(color=color):
                self.assertTrue(self.check(doc, "ppt_text_color", expected_color=color, **params))
        self.assertFalse(self.check(doc, "ppt_text_color", expected_color="FF0000", **params))
        self.assertTrue(self.check(doc, "ppt_paragraph_bullet_color", expected_color="000000", **params))
        reference = {"slide": 1, "text": "Source: survey", "properties": ["color"]}
        self.assertTrue(self.check(doc, "ppt_format_matches_reference", reference_text="Footnote", **reference))
        self.assertFalse(self.check(doc, "ppt_format_matches_reference", reference_text="Warning", **reference))
        # The slide's colour map decides which theme colour that is.
        light = self.deck(tree("") + '<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"/>')
        self.assertTrue(self.check(light, "ppt_text_color", expected_color="FFFFFF", **params))
        self.assertFalse(self.check(light, "ppt_text_color", expected_color="000000", **params))


class UnreadableSlideInputTests(TextSlideCase):
    """What Office and LibreOffice do not read alike fails a rule and its negation as unreadable."""

    def verdict(self, doc: OpenXmlPackage, name: str, **params: object) -> tuple[bool, str | None]:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        result = evaluate_rule("PPT", doc, rule, SeedContext(doc))
        return result.passed, result.error_code

    def test_a_slide_in_an_encoding_office_refuses_is_unreadable(self) -> None:
        doc = self.presentation([tree(shape("会议日期：2026年9月28日"))])
        path = Path(doc.zip.filename)
        doc.close()
        with zipfile.ZipFile(path) as archive:
            entries = {name: archive.read(name) for name in archive.namelist()}
        slide = entries["ppt/slides/slide1.xml"].decode("utf-8")
        entries["ppt/slides/slide1.xml"] = ('<?xml version="1.0" encoding="GBK"?>' + slide).encode("gbk")
        with zipfile.ZipFile(path, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        gbk = OpenXmlPackage(path)
        self.addCleanup(gbk.close)
        with self.assertRaises(UnreadablePart):
            gbk.xml("ppt/slides/slide1.xml")
        self.assertEqual(self.verdict(gbk, "ppt_slide_shows_date", slide=1), (False, "unreadable"))

    def test_a_switch_spelled_outside_the_schema_is_unreadable(self) -> None:
        member = shape("Icon", identifier="5", properties=transform(cx=CM, cy=CM))
        group = (
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group 3"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm flipH="True"><a:off x="0" y="0"/><a:ext cx="{4 * CM}" cy="{CM}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{4 * CM}" cy="{CM}"/></a:xfrm></p:grpSpPr>{member}</p:grpSp>'
        )
        bold = shape(identifier="6", paragraphs='<a:p><a:r><a:rPr b="True"/><a:t>Heavy</a:t></a:r></a:p>')
        browse = {
            "ppt/presProps.xml": ShowModeTests.PROPERTIES.format(
                '<p:showPr><p:browse showScrollbar="True"/><p:sldAll/></p:showPr>'
            )
        }
        for doc, name, params in (
            (self.presentation([tree(group)]), "ppt_shape_position", {"slide": 1, "text": "Icon", "expected_left_cm": 0}),
            (self.presentation([tree(group)]), "ppt_shape_position", {"slide": 1, "text": "Icon", "expected_left_cm": 3}),
            (self.presentation([tree(bold)]), "ppt_text_bold", {"slide": 1, "text": "Heavy", "expected_bold": True}),
            (self.presentation([tree(bold)]), "ppt_text_bold", {"slide": 1, "text": "Heavy", "expected_bold": False}),
            (
                self.presentation([tree(shape("一"))], slide_attributes=['show="True"']),
                "ppt_slide_hidden",
                {"slide": 1, "expected_hidden": True},
            ),
            (
                self.presentation([tree(shape("一"))], slide_attributes=['show="True"']),
                "ppt_slide_hidden",
                {"slide": 1, "expected_hidden": False},
            ),
            (self.presentation([tree(shape("一"))], parts=browse), "ppt_show_loop", {}),
        ):
            with self.subTest(name=name, params=params):
                self.assertEqual(self.verdict(doc, name, **params), (False, "unreadable"))


class LibreOfficeSymbolBulletTests(TextSlideCase):
    """LibreOffice saves a bullet character in a symbol font that draws it, by that font's code."""

    def drawn(self, typeface: str, stored: str, character: str) -> bool:
        bullet = f'<a:pPr><a:buFont typeface="{typeface}"/><a:buChar char="{stored}"/></a:pPr>'
        doc = self.presentation([tree(shape(paragraphs=paragraph("要点", properties=bullet)))])
        return self.check(doc, "ppt_paragraph_bullet", slide=1, text="要点", expected_character=character)

    def test_the_codes_libreoffice_saves_bullets_as_draw_those_bullets(self) -> None:
        for typeface, stored, character in (
            ("Wingdings 2", "", "○"),
            ("Monotype Sorts", "", "★"),
            ("Monotype Sorts", "", "➤"),
            ("MT Extra", "", "□"),
            ("Wingdings", "", "➔"),
            ("Wingdings", "", "✗"),
            ("Symbol", "", "–"),
        ):
            with self.subTest(typeface=typeface, character=character):
                self.assertTrue(self.drawn(typeface, stored, character))
                self.assertFalse(self.drawn(typeface, stored, "•"))
        # Any other font draws the code as it is stored.
        self.assertFalse(self.drawn("Arial", "", "★"))


RED_BOLD = '<a:rPr b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
"""Run properties setting a run in red bold."""


def styled_paragraph(*runs: tuple[str, str]) -> str:
    """One paragraph of runs, each its text and its a:rPr."""
    return "<a:p>" + "".join(f"<a:r>{properties}<a:t>{text}</a:t></a:r>" for text, properties in runs) + "</a:p>"


def rotated(x: int, y: int, cx: int, cy: int, rot: int) -> str:
    return f'<a:xfrm rot="{rot}"><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'


class OffSlideObjectTests(TextSlideCase):
    """An object lying wholly beyond the slide's edges is shown by neither application, so it answers for nothing."""

    TITLE = shape("年度工作总结", properties=transform(2 * CM, 2 * CM, 20 * CM, 2 * CM))

    def copy_at(self, properties: str) -> OpenXmlPackage:
        copy = shape(paragraphs=styled_paragraph(("年度工作总结。", RED_BOLD)), identifier="11", properties=properties)
        return self.presentation([tree(self.TITLE + copy)])

    def formatted(self, doc: OpenXmlPackage) -> list[bool]:
        return [
            self.check(doc, "ppt_text_color", slide=1, text="年度工作总结", expected_color="FF0000"),
            self.check(doc, "ppt_text_bold", slide=1, text="年度工作总结", expected_bold=True),
        ]

    def test_a_copy_beyond_an_edge_formats_nothing(self) -> None:
        for x, y in ((SLIDE_WIDTH + CM, 2 * CM), (2 * CM, SLIDE_HEIGHT + CM), (-9 * CM, 2 * CM), (2 * CM, -3 * CM)):
            with self.subTest(x=x, y=y):
                self.assertEqual(self.formatted(self.copy_at(transform(x, y, 8 * CM, 2 * CM))), [False, False])
        # A copy reaching onto the slide is shown, and so is one touching its edge.
        for x in (SLIDE_WIDTH - CM, SLIDE_WIDTH):
            with self.subTest(x=x):
                self.assertEqual(self.formatted(self.copy_at(transform(x, 2 * CM, 8 * CM, 2 * CM))), [True, True])

    def test_a_turned_object_is_off_the_slide_only_when_no_turn_brings_it_on(self) -> None:
        beyond = (SLIDE_WIDTH + CM // 10, 2 * CM, 4 * CM, 4 * CM)
        self.assertEqual(self.formatted(self.copy_at(transform(*beyond))), [False, False])
        # Turned by 45 degrees, its corner reaches back over the edge.
        self.assertEqual(self.formatted(self.copy_at(rotated(*beyond, 45 * 60000))), [True, True])

    def test_a_group_carries_its_members_off_the_slide(self) -> None:
        member = shape(
            paragraphs=styled_paragraph(("年度工作总结。", RED_BOLD)), identifier="11", properties=transform(0, 0, CM, CM)
        )

        def grouped(x: int) -> OpenXmlPackage:
            box = (
                '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="组合 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{CM}" cy="{CM}"/>'
                f'<a:chOff x="0" y="0"/><a:chExt cx="{CM}" cy="{CM}"/></a:xfrm></p:grpSpPr>{member}</p:grpSp>'
            )
            return self.presentation([tree(self.TITLE + box)])

        self.assertEqual(self.formatted(grouped(SLIDE_WIDTH + CM)), [False, False])
        self.assertEqual(self.formatted(grouped(CM)), [True, True])

    def test_an_object_off_the_slide_has_no_place_on_it(self) -> None:
        doc = self.copy_at(transform(SLIDE_WIDTH + 5 * CM, 2 * CM, 8 * CM, 2 * CM))
        params = {"slide": 1, "text": "年度工作总结。"}
        self.assertFalse(self.check(doc, "ppt_shape_position", expected_left_cm=(SLIDE_WIDTH + 5 * CM) / CM, **params))


class AddedCopyTests(TextSlideCase):
    """A copy of the phrase or label the submission adds answers as much as the original, so neither does."""

    TITLE = transform(2 * CM, 2 * CM, 20 * CM, 2 * CM)
    SPEAKER = transform(2 * CM, 8 * CM, 20 * CM, 2 * CM)

    def deck(self, title: str = "<a:rPr/>", *, added_run: str = "", copy: str = "") -> OpenXmlPackage:
        """The title 年度工作总结 in ``title``'s run properties and a speaker line, with what a submission adds."""
        speaker = [("汇报人：张三", "<a:rPr/>")] + ([("年度工作总结", added_run)] if added_run else [])
        return self.presentation(
            [
                tree(
                    shape(paragraphs=styled_paragraph(("年度工作总结", title)), properties=self.TITLE)
                    + shape(paragraphs=styled_paragraph(*speaker), identifier="11", properties=self.SPEAKER)
                    + copy
                )
            ]
        )

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def test_a_formatted_copy_of_the_phrase_formats_nothing(self) -> None:
        seed = self.deck()
        tiny = '<a:rPr sz="100" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
        decoy = self.deck(added_run=tiny)
        formatted = self.deck(RED_BOLD)
        bold = {"slide": 1, "text": "年度工作总结"}
        for doc, verdicts in ((decoy, [False, False, False]), (formatted, [True, False, True]), (seed, [False, True, False])):
            with self.subTest(verdicts=verdicts):
                self.assertEqual(
                    [
                        self.verdict(doc, seed, "ppt_text_bold", expected_bold=True, **bold),
                        self.verdict(doc, seed, "ppt_text_bold", expected_bold=False, **bold),
                        self.verdict(doc, seed, "ppt_text_color", expected_color="FF0000", **bold),
                    ],
                    verdicts,
                )
        # Without the seed what was added cannot be told, and any place answers.
        self.assertTrue(self.check(decoy, "ppt_text_bold", expected_bold=True, **bold))

    def test_a_paragraph_copy_lays_out_nothing(self) -> None:
        seed = self.deck()
        centred = '<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="100"/><a:t>年度工作总结</a:t></a:r></a:p>'
        decoy = self.deck(copy=shape(paragraphs=centred, identifier="12", properties=transform(CM, CM, CM, CM)))
        aligned = self.presentation(
            [
                tree(
                    shape(paragraphs='<a:p><a:pPr algn="ctr"/><a:r><a:rPr/><a:t>年度工作总结</a:t></a:r></a:p>', properties=self.TITLE)
                    + shape("汇报人：张三", identifier="11", properties=self.SPEAKER)
                )
            ]
        )
        params = {"slide": 1, "text": "年度工作总结"}
        for doc, verdicts in ((decoy, [False, False]), (aligned, [True, False]), (seed, [False, True])):
            with self.subTest(verdicts=verdicts):
                self.assertEqual(
                    [
                        self.verdict(doc, seed, "ppt_paragraph_alignment", expected_alignment="center", **params),
                        self.verdict(doc, seed, "ppt_paragraph_alignment", expected_alignment="left", **params),
                    ],
                    verdicts,
                )

    def test_a_copy_of_a_label_is_placed_nowhere(self) -> None:
        seed = self.deck()
        decoy = self.deck(copy=shape("年度工作总结", identifier="12", properties=transform(5 * CM, 2 * CM, CM, CM)))
        moved = self.presentation(
            [tree(shape("年度工作总结", properties=transform(5 * CM, 2 * CM, 20 * CM, 2 * CM)) + shape("汇报人：张三", identifier="11", properties=self.SPEAKER))]
        )
        params = {"slide": 1, "text": "年度工作总结"}
        for doc, verdicts in ((decoy, [False, False]), (moved, [True, False]), (seed, [False, True])):
            with self.subTest(verdicts=verdicts):
                self.assertEqual(
                    [
                        self.verdict(doc, seed, "ppt_shape_position", expected_left_cm=5, **params),
                        self.verdict(doc, seed, "ppt_shape_position", expected_left_cm=2, **params),
                    ],
                    verdicts,
                )

    def test_a_shape_named_like_the_one_asked_about_says_nothing_for_it(self) -> None:
        def deck(title: str, copy: bool) -> OpenXmlPackage:
            named = shape(title, name="标题框", properties=self.TITLE)
            extra = shape("2026年度工作总结", name="标题框", identifier="12", properties=transform(CM, CM, CM, CM))
            return self.presentation([tree(named + (extra if copy else ""))])

        seed = deck("年度总结", False)
        params = {"slide": 1, "shape_name": "标题框", "expected_texts": ["2026年度工作总结"]}
        self.assertFalse(self.verdict(deck("年度总结", True), seed, "ppt_shape_text", **params))
        self.assertTrue(self.verdict(deck("2026年度工作总结", False), seed, "ppt_shape_text", **params))
        self.assertFalse(self.verdict(seed, seed, "ppt_shape_text", **params))

    def test_a_linked_copy_of_the_text_links_nothing(self) -> None:
        def deck(*runs: str, rels: str = "") -> OpenXmlPackage:
            return self.presentation(
                [tree(shape(paragraphs="".join(f"<a:p>{run}</a:p>" for run in runs), properties=self.TITLE))],
                slide_rels=[rels],
            )

        web = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/", "External")
        plain = "<a:r><a:rPr/><a:t>官网</a:t></a:r>"
        seed = deck(plain)
        params = {"slide": 1, "expected_text": "官网"}
        decoy = deck(plain, linked_run("官网", hlink(rid="rIdWeb")), rels=web)
        linked = deck(linked_run("官网", hlink(rid="rIdWeb")), rels=web)
        for doc, verdicts in ((decoy, [False, False]), (linked, [True, False]), (seed, [False, True])):
            with self.subTest(verdicts=verdicts):
                self.assertEqual(
                    [
                        self.verdict(doc, seed, "ppt_hyperlink_on_text", expected_present=True, **params),
                        self.verdict(doc, seed, "ppt_hyperlink_on_text", expected_present=False, **params),
                    ],
                    verdicts,
                )

    def test_a_linked_copy_of_a_named_object_links_nothing(self) -> None:
        web = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/", "External")

        def deck(link: bool, copy: bool) -> OpenXmlPackage:
            button = shape("官网", name="官网按钮", properties=self.TITLE, hyperlink=hlink(rid="rIdWeb") if link else "")
            extra = shape("官网", name="官网按钮", identifier="12", properties=transform(CM, CM, CM, CM), hyperlink=hlink(rid="rIdWeb"))
            return self.presentation([tree(button + (extra if copy else ""))], slide_rels=[web])

        seed = deck(False, False)
        params = {"slide": 1, "shape_name": "官网按钮", "expected_kind": "web"}
        self.assertFalse(self.verdict(deck(False, True), seed, "ppt_hyperlink_external_kind", **params))
        self.assertTrue(self.verdict(deck(True, False), seed, "ppt_hyperlink_external_kind", **params))
        self.assertFalse(self.verdict(seed, seed, "ppt_hyperlink_external_kind", **params))

    def test_an_object_added_with_the_label_inside_a_longer_name_is_not_a_copy(self) -> None:
        web = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/", "External")

        def button(link: bool) -> OpenXmlPackage:
            under = shape(
                "", name="Explore the route button", properties=self.TITLE,
                hyperlink=hlink(rid="rIdWeb") if link else "",
            )
            title = shape("Explore the route", name="Explore the route button title", identifier="12", properties=self.TITLE)
            return self.presentation([tree(under + title)], slide_rels=[web])

        # A link is read from every object answering to the name: a button drawn as a shape
        # named after it under a text box saying it is linked by its shape.
        unlinked = button(False)
        params = {"slide": 1, "shape_name": "Explore the route", "expected_url": "https://example.com/"}
        self.assertTrue(self.verdict(button(True), unlinked, "ppt_shape_hyperlink", **params))
        self.assertFalse(self.verdict(unlinked, unlinked, "ppt_shape_hyperlink", **params))

        def headline(text: str, extra: bool) -> OpenXmlPackage:
            named = shape(text, name="Cover headline", properties=self.TITLE)
            mark = shape("", name="Cover headline punctuation", identifier="12", properties=self.SPEAKER)
            return self.presentation([tree(named + (mark if extra else ""))])

        text = {"slide": 1, "shape_name": "Cover headline", "expected_texts": ["New headline"], "relation": "equals"}
        old = headline("Old headline", False)
        self.assertTrue(self.verdict(headline("New headline", True), old, "ppt_shape_text", **text))
        self.assertFalse(self.verdict(old, old, "ppt_shape_text", **text))


class PhraseScriptTests(TextSlideCase):
    """A run is set in a face for the scripts the characters drawing the phrase are drawn in."""

    @staticmethod
    def zh_paragraph(text: str, faces: str) -> str:
        return f'<a:p><a:r><a:rPr lang="zh-CN" altLang="en-US">{faces}</a:rPr><a:t>{text}</a:t></a:r></a:p>'

    def font(self, text: str, faces: str, phrase: str = "") -> bool:
        doc = self.presentation([tree(shape(paragraphs=self.zh_paragraph(text, faces)))])
        return self.check(doc, "ppt_text_font", slide=1, text=phrase or text, expected_fonts=["Noto Serif CJK SC"])

    def test_punctuation_of_no_script_is_drawn_in_the_face_of_the_text_beside_it(self) -> None:
        east_asian = '<a:latin typeface="DejaVu Sans Mono"/><a:ea typeface="Noto Serif CJK SC"/>'
        for text in ("“智慧城市”建设方案", "智慧城市——建设方案", "第三季度销售报告……"):
            with self.subTest(text=text):
                self.assertTrue(self.font(text, east_asian))
        # The middle dot of Latin-1 and the digits are Latin, drawn in the Latin face.
        for text in ("项目·进度", "第3季度", "Q3季度"):
            with self.subTest(text=text):
                self.assertFalse(self.font(text, east_asian))
        self.assertEqual(text_slide.text_scripts("“Hello”"), ["latin"])
        self.assertEqual(text_slide.text_scripts("——"), ["latin"])

    def test_only_the_characters_drawing_the_phrase_are_asked(self) -> None:
        east_asian = '<a:ea typeface="Noto Serif CJK SC"/>'
        self.assertTrue(self.font("2026年度工作总结", east_asian, "年度工作总结"))
        self.assertFalse(self.font("2026年度工作总结", east_asian, "2026年度"))
        both = '<a:latin typeface="DejaVu Sans Mono"/><a:ea typeface="Noto Serif CJK SC"/>'
        differs = self.presentation([tree(shape(paragraphs=self.zh_paragraph("2026年度工作总结", both)))])
        params = {"slide": 1, "text": "年度工作总结"}
        self.assertTrue(self.check(differs, "ppt_text_font_differs", expected_fonts=["DejaVu Sans Mono"], **params))
        self.assertFalse(self.check(differs, "ppt_text_font_differs", expected_fonts=["Noto Serif CJK SC"], **params))


class FollowedSeedSlideTests(TextSlideCase):
    """A negation guarded by the seed reads the submission's slide at its position, the seed's slide there kept."""

    TITLES = ["概述", "背景", "计划"]

    def deck(self, titles: list[str], noted: dict[str, bool]) -> OpenXmlPackage:
        return self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in titles],
            notes={index: NotesAndLinkTests.NOTES for index, title in enumerate(titles, start=1) if noted.get(title)},
        )

    def test_a_slide_added_before_the_seed_slide_moves_it_on(self) -> None:
        seed = self.deck(self.TITLES, {"计划": True})
        front = self.deck(["封面", *self.TITLES], {})
        # Position 4 is the seed's slide 3 moved down by the cover, read as the assertion reads it.
        self.assertTrue(self.check(front, "ppt_slide_notes_empty", slide=4, seed=seed))
        self.assertFalse(self.check(self.deck(["封面", *self.TITLES], {"计划": True}), "ppt_slide_notes_empty", slide=4, seed=seed))
        notes = {"slide": 4, "expected_text": "先讲逆转一战", "expected_present": False}
        self.assertTrue(self.check(front, "ppt_slide_notes_text", seed=seed, **notes))
        self.assertTrue(self.check(front, "ppt_slide_comment_count", slide=4, expected_count=0, seed=seed))
        # Position 3 is the seed's slide 2 moved down, the seed's slide 3 still in the deck.
        self.assertTrue(self.check(front, "ppt_slide_notes_empty", slide=3, seed=seed))
        # A position the deck does not reach is no slide.
        self.assertFalse(self.check(front, "ppt_slide_notes_empty", slide=5, seed=seed))

    def test_a_seed_slide_deleted_with_another_fails(self) -> None:
        seed = self.deck(self.TITLES, {"背景": True})
        self.assertFalse(self.check(self.deck(["概述", "计划"], {}), "ppt_slide_notes_empty", slide=2, seed=seed))
        # A slide deleted before it moves the seed's slide out of the position and a later one into
        # it: both are read, and the seed's slide 1, deleted, leaves nothing to read.
        moved_up = self.deck(["背景", "计划"], {})
        self.assertTrue(self.check(moved_up, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertFalse(self.check(self.deck(["背景", "计划"], {"背景": True}), "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertFalse(self.check(moved_up, "ppt_slide_notes_empty", slide=1, seed=seed))
        self.assertTrue(self.check(self.deck(self.TITLES, {}), "ppt_slide_notes_empty", slide=2, seed=seed))

    def test_a_slide_put_in_front_of_the_seed_slide_leaves_it_read(self) -> None:
        """The seed's slide at the position is read wherever it now sits, besides the submission's slide there."""
        seed = self.deck(["概述", "背景", "计划", "预算", "总结"], {"计划": True})
        edits = {
            "inserted at the start": ["封面", "概述", "背景", "计划", "预算", "总结"],
            "inserted before it": ["概述", "背景", "过渡", "计划", "预算", "总结"],
            "moved up": ["概述", "计划", "背景", "预算", "总结"],
            "last moved to the front": ["总结", "概述", "背景", "计划", "预算"],
            "the one before it copied": ["概述", "背景", "背景", "计划", "预算", "总结"],
            "a copy of it put in front of it": ["概述", "背景", "计划", "计划", "预算", "总结"],
        }
        for name, titles in edits.items():
            with self.subTest(name):
                noted = self.deck(titles, {"计划": True}) if titles.count("计划") == 1 else self.presentation(
                    [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in titles],
                    notes={titles.index("计划") + 2: NotesAndLinkTests.NOTES},
                )
                self.assertFalse(self.check(noted, "ppt_slide_notes_empty", slide=3, seed=seed))
                self.assertTrue(self.check(self.deck(titles, {}), "ppt_slide_notes_empty", slide=3, seed=seed))
        # The slide put in front is read too: notes on it fail the negation as well.
        front = self.deck(["封面", "概述", "背景", "计划", "预算", "总结"], {"背景": True})
        self.assertFalse(self.check(front, "ppt_slide_notes_empty", slide=3, seed=seed))
        # A slide shown again where it moved down is not hidden; the slide put in front of it is read too.
        hidden = self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in ["概述", "背景", "计划"]],
            slide_attributes=["", "", 'show="0"'],
        )
        inserted = self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in ["概述", "背景", "过渡", "计划"]],
            slide_attributes=["", "", 'show="0"', ""],
        )
        self.assertFalse(self.check(inserted, "ppt_slide_hidden", slide=3, expected_hidden=False, seed=hidden))
        kept = self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in ["概述", "背景", "过渡", "计划"]],
            slide_attributes=["", "", "", 'show="0"'],
        )
        self.assertFalse(self.check(kept, "ppt_slide_hidden", slide=3, expected_hidden=False, seed=hidden))
        shown = self.deck(["概述", "背景", "过渡", "计划"], {})
        self.assertTrue(self.check(shown, "ppt_slide_hidden", slide=3, expected_hidden=False, seed=hidden))

    def test_the_whole_deck_keeps_every_seed_slide_and_reads_the_added_ones(self) -> None:
        seed = self.deck(self.TITLES, {"概述": True, "计划": True})
        self.assertTrue(self.check(self.deck(["封面", *self.TITLES, "总结"], {}), "ppt_slide_notes_empty", seed=seed))
        self.assertFalse(self.check(self.deck(["封面", *self.TITLES], {"封面": True}), "ppt_slide_notes_empty", seed=seed))
        # Deleting the last slide, notes and all, does not clear the deck's notes.
        self.assertFalse(self.check(self.deck(["概述", "背景"], {}), "ppt_slide_notes_empty", seed=seed))

    def test_a_hidden_slide_is_shown_where_it_moved_down(self) -> None:
        seed = self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in self.TITLES],
            slide_attributes=["", "", 'show="0"'],
        )
        after = self.deck(["封面", *self.TITLES], {})
        self.assertTrue(self.check(after, "ppt_slide_hidden", slide=4, expected_hidden=False, seed=seed))
        still = self.presentation(
            [tree(shape(title) + shape(f"{title}正文", identifier="11")) for title in ["封面", *self.TITLES]],
            slide_attributes=["", "", "", 'show="0"'],
        )
        self.assertFalse(self.check(still, "ppt_slide_hidden", slide=4, expected_hidden=False, seed=seed))
        # Deleting the hidden slide moves none into its place: past the deck's end there is none.
        self.assertFalse(self.check(self.deck(["概述", "背景"], {}), "ppt_slide_hidden", slide=3, expected_hidden=False, seed=seed))

    def test_text_absent_from_a_followed_slide(self) -> None:
        def deck(*slides: tuple[str, ...]) -> OpenXmlPackage:
            return self.presentation(
                [tree("".join(shape(text, identifier=str(10 + order)) for order, text in enumerate(texts))) for texts in slides]
            )

        cover, overview, plan = ("封面", "封面正文"), ("概述", "概述正文"), ("计划", "计划正文")
        seed = deck(overview, ("内部数据", "内部数据正文", "保密等级说明"), plan)
        params = {"slide": 3, "expected_texts": ["内部数据"], "relation": "absent"}
        cleaned = deck(cover, overview, ("附录", "附录正文", "保密等级说明"), plan)
        self.assertTrue(self.check(cleaned, "ppt_shape_text", seed=seed, **params))
        kept = deck(cover, overview, ("内部数据", "内部数据正文", "保密等级说明"), plan)
        self.assertFalse(self.check(kept, "ppt_shape_text", seed=seed, **params))
        self.assertFalse(self.check(deck(overview, plan), "ppt_shape_text", seed=seed, **{**params, "slide": 2}))


class SharedPlaceTests(TextSlideCase):
    """A place every slide of a hand-laid deck draws an object in tells no slide from another."""

    BACKGROUND = picture("背景", properties=transform(0, 0, SLIDE_WIDTH, SLIDE_HEIGHT))

    def slide(self, title: str, extra: str = "") -> str:
        return tree(
            self.BACKGROUND
            + shape(title, identifier="11", properties=transform(2 * CM, CM, 20 * CM, 2 * CM))
            + shape(f"{title}：要点说明", identifier="12", properties=transform(2 * CM, 4 * CM, 20 * CM, 6 * CM))
            + extra
        )

    def test_a_copy_of_another_slide_put_in_its_place_is_not_it(self) -> None:
        seed = self.presentation([self.slide(title) for title in ("开场", "内部数据", "结论")], notes={2: NotesAndLinkTests.NOTES})
        copied = self.presentation([self.slide(title) for title in ("开场", "结论", "结论")])
        self.assertIsNone(ppt_matching_slide_position(seed, copied, 2))
        self.assertFalse(self.check(copied, "ppt_slide_notes_empty", slide=2, seed=seed))
        # Kept text, or an object in a place no other slide uses, keeps the slide.
        edited = self.presentation([self.slide(title) for title in ("开场", "内部数据", "结论")])
        self.assertTrue(self.check(edited, "ppt_slide_notes_empty", slide=2, seed=seed))
        stamp = picture("印章", properties=transform(30 * CM, 15 * CM, 2 * CM, 2 * CM))
        own = self.presentation([self.slide("开场"), self.slide("内部数据", stamp), self.slide("结论")])
        rewritten = self.presentation([self.slide("开场"), self.slide("附录", stamp), self.slide("结论")])
        self.assertEqual(ppt_matching_slide_position(own, rewritten, 2), 2)


class SlideJumpTests(HyperlinkCase):
    """A slide jump is the jump action through a slide relationship inside the package."""

    def target(self, action: str, rels: str) -> bool:
        doc = self.deck(shape("下一节", name="按钮", hyperlink=hlink(rid="rIdA", action=action)), rels=rels)
        return self.check(doc, "ppt_hyperlink_target_slide", slide=1, shape_name="按钮", expected_slide=3)

    def test_a_file_named_like_a_slide_is_a_file(self) -> None:
        self.assertTrue(self.target(SLIDE_JUMP, relationship("rIdA", SLIDE_TYPE, "slide3.xml")))
        self.assertFalse(self.target("", relationship("rIdA", HYPERLINK_TYPE, "slide3.xml", "External")))
        self.assertFalse(self.target(SLIDE_JUMP, relationship("rIdA", SLIDE_TYPE, "slide3.xml", "External")))
        # LibreOffice opens a slide relationship carrying no jump action as a document.
        self.assertFalse(self.target("", relationship("rIdA", SLIDE_TYPE, "slide3.xml")))

    def test_a_link_to_a_file_is_not_the_last_slide(self) -> None:
        doc = self.deck(
            shape("末页", name="按钮", hyperlink=hlink(rid="rIdA")),
            rels=relationship("rIdA", HYPERLINK_TYPE, "slide3.xml", "External"),
        )
        self.assertFalse(self.check(doc, "ppt_hyperlink_show_action", slide=1, shape_name="按钮", expected_action="last"))


class BackgroundGraphicTextTests(TextSlideCase):
    """A text box on a layout or master is drawn on every slide showing its background graphics."""

    def deck(self, *, layout_box: bool = True, slide_attributes: list[str] | None = None, placeholder: bool = False) -> OpenXmlPackage:
        note = shape("FIELD NOTE", identifier="9", placeholder='<p:ph type="body" idx="1"/>' if placeholder else "")
        return self.presentation(
            [tree(shape(f"Body of slide {index}")) for index in (1, 2, 3)],
            layouts=[tree(note if layout_box else "")],
            master=tree("" if layout_box else note),
            slide_attributes=slide_attributes,
        )

    def test_the_text_is_counted_on_each_slide_drawing_it(self) -> None:
        for layout_box in (True, False):
            with self.subTest(layout_box=layout_box):
                doc = self.deck(layout_box=layout_box)
                self.assertTrue(self.check(doc, "ppt_slide_text_count", expected_text="FIELD NOTE", expected_count=3))
                self.assertFalse(self.check(doc, "ppt_slide_text_count", expected_text="FIELD NOTE", expected_count=0))
        hidden = self.deck(slide_attributes=['showMasterSp="0"'])
        self.assertTrue(self.check(hidden, "ppt_slide_text_count", expected_text="FIELD NOTE", expected_count=2))
        # A placeholder on the layout is the pattern for the slides' own and is not drawn.
        pattern = self.deck(placeholder=True)
        self.assertTrue(self.check(pattern, "ppt_slide_text_count", expected_text="FIELD NOTE", expected_count=0, seed=pattern))

    def test_a_date_typed_on_the_master_is_on_every_slide(self) -> None:
        doc = self.presentation(
            [tree(shape("正文"))], layouts=[tree("")], master=tree(shape("2026年9月28日", identifier="9"))
        )
        self.assertTrue(self.check(doc, "ppt_slide_shows_date", slide=1, update="fixed"))


class DemotedPlaceholderNameTests(TextSlideCase):
    """A placeholder LibreOffice saves as an ordinary shape answers to the name it keeps through the save."""

    def deck(self, geometry: str, kind: str = '<p:ph idx="1"/>') -> OpenXmlPackage:
        panel = shape("Key results", name="Results Panel", descr="成绩面板", placeholder=kind, geometry=geometry)
        return self.presentation([tree(panel)])

    def answers(self, doc: OpenXmlPackage, name: str) -> bool:
        return self.check(doc, "ppt_shape_text", slide=1, shape_name=name, expected_texts=["Key results"])

    def test_a_content_placeholder_given_another_shape_answers_to_its_own_name(self) -> None:
        rounded = self.deck("roundRect")
        self.assertTrue(self.answers(rounded, "Results Panel"))
        self.assertTrue(self.answers(rounded, "成绩面板"))
        self.assertFalse(self.answers(rounded, "Content Placeholder 2"))
        # As LibreOffice saves it.
        saved = self.presentation([tree(shape("Key results", name="Results Panel", descr="成绩面板", geometry="roundRect"))])
        self.assertTrue(self.answers(saved, "Results Panel"))
        self.assertFalse(self.answers(saved, "Content Placeholder 2"))

    def test_a_placeholder_libreoffice_keeps_answers_to_its_kind(self) -> None:
        for geometry, placeholder, kind in (
            ("rect", '<p:ph idx="1"/>', "Content Placeholder 2"),
            ("", '<p:ph idx="1"/>', "Content Placeholder 2"),
            ("roundRect", '<p:ph type="title"/>', "Title 1"),
        ):
            with self.subTest(geometry=geometry, kind=kind):
                doc = self.deck(geometry, placeholder)
                self.assertTrue(self.answers(doc, kind))
                self.assertFalse(self.answers(doc, "Results Panel"))


IMAGE_TYPE = f"{R}/image"


class KeptOriginalTests(TextSlideCase):
    """An original made to stop answering while it looks the same still stands for itself beside a copy."""

    TITLE = transform(2 * CM, 2 * CM, 20 * CM, 2 * CM)
    TINY = '<a:rPr sz="100" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def heading(self, *runs: tuple[str, str], copy: str = "") -> OpenXmlPackage:
        return self.presentation([tree(shape(paragraphs=styled_paragraph(*runs), properties=self.TITLE) + copy)])

    def test_a_disabled_original_and_a_formatted_copy_format_nothing(self) -> None:
        seed = self.heading(("Annual Report 2026", "<a:rPr/>"))
        copy = shape(
            paragraphs=styled_paragraph(("Annual Report", self.TINY)),
            identifier="12",
            properties=transform(5 * CM // 2, 5 * CM // 2, 3 * CM // 2, 6 * CM // 10),
        )
        params = {"slide": 1, "text": "Annual Report"}
        for label, doc, verdicts in (
            ("look-alike letter", self.heading(("\u0410nnual Report 2026", "<a:rPr/>"), copy=copy), [False, False, False]),
            (
                "1 pt letter slipped in",
                self.heading(("Annu", "<a:rPr/>"), ("x", '<a:rPr sz="100"/>'), ("al Report 2026", "<a:rPr/>"), copy=copy),
                [False, False, False],
            ),
            ("formatted", self.heading(("Annual Report 2026", RED_BOLD)), [True, False, True]),
            ("seed", seed, [False, True, False]),
        ):
            with self.subTest(label):
                self.assertEqual(
                    [
                        self.verdict(doc, seed, "ppt_text_bold", expected_bold=True, **params),
                        self.verdict(doc, seed, "ppt_text_bold", expected_bold=False, **params),
                        self.verdict(doc, seed, "ppt_text_color", expected_color="FF0000", **params),
                    ],
                    verdicts,
                )

    def test_a_renamed_original_beside_a_copy_under_its_name_names_nothing(self) -> None:
        def deck(name: str, text: str, copy: bool) -> OpenXmlPackage:
            quote = shape(text, name=name, properties=self.TITLE)
            extra = shape(
                "A good solo leaves room.", name="Pull quote", identifier="12", properties=transform(CM, 12 * CM, 4 * CM, CM)
            )
            return self.presentation([tree(quote + (extra if copy else ""))])

        seed = deck("Pull quote", "An old line", False)
        params = {"slide": 1, "shape_name": "Pull quote", "expected_texts": ["A good solo leaves room."], "relation": "equals"}
        self.assertFalse(self.verdict(deck("TextBox 25", "An old line", True), seed, "ppt_shape_text", **params))
        self.assertTrue(self.verdict(deck("Pull quote", "A good solo leaves room.", False), seed, "ppt_shape_text", **params))
        self.assertFalse(self.verdict(seed, seed, "ppt_shape_text", **params))

    def test_a_renamed_object_is_known_by_its_place_or_its_picture(self) -> None:
        def mark(name: str, x: int, copy: bool) -> OpenXmlPackage:
            original = shape(name=name, properties=transform(x, 2 * CM, 3 * CM, 3 * CM), geometry="ellipse")
            extra = shape(name="Logo mark", identifier="12", properties=transform(20 * CM, 10 * CM, 3 * CM, 3 * CM))
            return self.presentation([tree(original + (extra if copy else ""))])

        seed = mark("Logo mark", 2 * CM, False)
        params = {"slide": 1, "text": "Logo mark", "expected_left_cm": 20}
        self.assertFalse(self.verdict(mark("Oval 5", 2 * CM, True), seed, "ppt_shape_position", **params))
        self.assertTrue(self.verdict(mark("Logo mark", 20 * CM, False), seed, "ppt_shape_position", **params))

        def logo(name: str, x: int, copy: bool) -> OpenXmlPackage:
            def placed(label: str, left: int, identifier: str) -> str:
                return picture(label, properties=transform(left, 2 * CM, 3 * CM, 3 * CM)).replace('id="20"', f'id="{identifier}"')

            body = placed(name, x, "20") + (placed("Logo", 20 * CM, "21") if copy else "")
            return self.presentation(
                [tree(body)],
                slide_rels=[relationship("rIdImage", IMAGE_TYPE, "../media/image1.png")],
                parts={"ppt/media/image1.png": "logo image bytes"},
            )

        seed = logo("Logo", 2 * CM, False)
        params = {"slide": 1, "text": "Logo", "expected_left_cm": 20}
        # Renamed and moved aside, the original still draws the seed's picture.
        self.assertFalse(self.verdict(logo("Picture 9", 10 * CM, True), seed, "ppt_shape_position", **params))
        self.assertTrue(self.verdict(logo("Logo", 20 * CM, False), seed, "ppt_shape_position", **params))

    def test_the_seed_slide_now_at_the_position_is_the_one_weighed(self) -> None:
        def slide(title: str, body: str, run: str = "<a:rPr/>") -> str:
            return tree(
                shape(paragraphs=styled_paragraph((title, run)), properties=self.TITLE)
                + shape(body, identifier="11", properties=transform(2 * CM, 6 * CM, 20 * CM, 6 * CM))
            )

        seed = self.presentation([slide("Overview", "Revenue up 5%"), slide("Revenue", "Revenue by region")])
        # Deleting the overview moves the revenue slide, which always said the word twice, to slide 1.
        done = self.presentation([slide("Revenue", "Revenue by region", '<a:rPr b="1"/>')])
        params = {"slide": 1, "text": "Revenue"}
        self.assertTrue(self.verdict(done, seed, "ppt_text_bold", expected_bold=True, **params))
        self.assertFalse(self.verdict(done, seed, "ppt_text_bold", expected_bold=False, **params))
        # A slide the task added is weighed against nothing.
        added = self.presentation([slide("Overview", "Revenue up 5%"), slide("Revenue", "Revenue by region"), slide("Revenue", "Revenue", '<a:rPr b="1"/>')])
        self.assertTrue(self.verdict(added, seed, "ppt_text_bold", expected_bold=True, slide=3, text="Revenue"))

    def test_a_linked_copy_beside_a_disabled_original_links_nothing(self) -> None:
        web = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/", "External")

        def deck(*runs: str) -> OpenXmlPackage:
            return self.presentation(
                [tree(shape(paragraphs="".join(f"<a:p>{run}</a:p>" for run in runs), properties=self.TITLE))],
                slide_rels=[web],
            )

        seed = deck("<a:r><a:rPr/><a:t>Visit the portal</a:t></a:r>")
        params = {"slide": 1, "expected_text": "the portal"}
        copy = shape(
            paragraphs=f"<a:p>{linked_run('the portal', hlink(rid='rIdWeb'))}</a:p>",
            identifier="12",
            properties=transform(CM, 12 * CM, 2 * CM, CM),
        )
        decoy = self.presentation(
            [tree(shape(paragraphs="<a:p><a:r><a:rPr/><a:t>Visit the p\u043ertal</a:t></a:r></a:p>", properties=self.TITLE) + copy)],
            slide_rels=[web],
        )
        self.assertFalse(self.verdict(decoy, seed, "ppt_hyperlink_on_text", expected_present=True, **params))
        linked = deck("<a:r><a:rPr/><a:t>Visit </a:t></a:r>" + linked_run("the portal", hlink(rid="rIdWeb")))
        self.assertTrue(self.verdict(linked, seed, "ppt_hyperlink_on_text", expected_present=True, **params))

    def test_a_renamed_button_beside_a_linked_copy_links_nothing(self) -> None:
        web = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/", "External")

        def deck(name: str, link: bool, copy: bool) -> OpenXmlPackage:
            button = shape(name=name, properties=self.TITLE, geometry="roundRect", hyperlink=hlink(rid="rIdWeb") if link else "")
            extra = shape(name="Portal button", identifier="12", properties=transform(CM, 12 * CM, CM, CM), hyperlink=hlink(rid="rIdWeb"))
            return self.presentation([tree(button + (extra if copy else ""))], slide_rels=[web])

        seed = deck("Portal button", False, False)
        params = {"slide": 1, "shape_name": "Portal button", "expected_url": "https://example.com/"}
        self.assertFalse(self.verdict(deck("Rounded Rectangle 4", False, True), seed, "ppt_shape_hyperlink", **params))
        self.assertTrue(self.verdict(deck("Portal button", True, False), seed, "ppt_shape_hyperlink", **params))

    def test_a_copy_of_a_slides_title_moves_no_notes_rule(self) -> None:
        def notes(text: str) -> str:
            return tree(shape("", placeholder='<p:ph type="sldImg"/>') + shape(text, name="备注占位符"))

        def deck(first: str, notes_by_slide: dict[int, str], extra: str = "") -> OpenXmlPackage:
            return self.presentation(
                [tree(shape(first, properties=self.TITLE)), tree(shape("Timeline", properties=self.TITLE) + extra)],
                notes={index: notes(text) for index, text in notes_by_slide.items()},
            )

        seed = deck("Budget", {1: "Mention the overrun"})
        params = {"slide_text": "Budget", "expected_text": "Thank the finance team"}
        copy = shape("Budget", identifier="12", properties=transform(CM, 15 * CM, CM, CM))
        decoy = deck("\u0412udget", {1: "Mention the overrun", 2: "Thank the finance team"}, copy)
        self.assertFalse(self.verdict(decoy, seed, "ppt_slide_notes_text", **params))
        self.assertTrue(self.verdict(deck("Budget", {1: "Thank the finance team"}), seed, "ppt_slide_notes_text", **params))

    def test_copies_wired_behind_the_flowchart_join_nothing(self) -> None:
        def step(text: str, identifier: str, x: int, size: int = 4 * CM) -> str:
            return shape(text, identifier=identifier, properties=transform(x, 5 * CM, size, 2 * CM))

        def connector(start: str, end: str) -> str:
            return (
                '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="Connector 30"/><p:cNvCxnSpPr>'
                f'<a:stCxn id="{start}" idx="3"/><a:endCxn id="{end}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
                f'<p:spPr>{transform(6 * CM, 6 * CM, 4 * CM, 0)}<a:prstGeom prst="straightConnector1"/>'
                '<a:ln><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>'
            )

        seed = self.presentation([tree(step("Plan", "10", 2 * CM) + step("Build", "11", 10 * CM))])
        params = {"slide": 1, "texts": ["Plan", "Build"]}
        copies = step("Plan", "12", 2 * CM, CM // 2) + step("Build", "13", 3 * CM, CM // 2) + connector("12", "13")
        decoy = self.presentation([tree(step("\u0420lan", "10", 2 * CM) + step("Build", "11", 10 * CM) + copies)])
        self.assertFalse(self.verdict(decoy, seed, "ppt_connected_sequence", **params))
        wired = self.presentation([tree(step("Plan", "10", 2 * CM) + step("Build", "11", 10 * CM) + connector("10", "11"))])
        self.assertTrue(self.verdict(wired, seed, "ppt_connected_sequence", **params))


class WordArtPhraseTests(TextSlideCase):
    """WordArt formatting shows on the letters a run draws, and a copy given it turns nothing into WordArt."""

    PHRASE = "SHINE WITH PURPOSE"
    BOX = transform(2 * CM, 2 * CM, 20 * CM, 3 * CM)
    GLOW = '<a:rPr sz="4000"><a:effectLst><a:glow rad="63500"><a:srgbClr val="FFC000"/></a:glow></a:effectLst></a:rPr>'

    def deck(self, *runs: tuple[str, str], copy: str = "") -> OpenXmlPackage:
        return self.presentation([tree(shape(paragraphs=styled_paragraph(*runs), properties=self.BOX) + copy)])

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None = None) -> bool:
        rule = RuleDefinition("ppt_wordart_text", {"slide": 1, "expected_text": self.PHRASE}, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def test_an_effect_on_a_run_that_draws_nothing_is_not_wordart(self) -> None:
        plain = (self.PHRASE, '<a:rPr sz="4000"/>')
        self.assertFalse(self.verdict(self.deck(plain, ("", self.GLOW))))
        self.assertFalse(self.verdict(self.deck(plain, ("   ", self.GLOW))))
        # A glow on one word does not make the phrase WordArt; on every run drawing it, it does.
        self.assertFalse(self.verdict(self.deck(("SHINE ", self.GLOW), ("WITH PURPOSE", '<a:rPr sz="4000"/>'))))
        self.assertTrue(self.verdict(self.deck(("SHINE ", self.GLOW), ("WITH PURPOSE", self.GLOW))))
        self.assertTrue(self.verdict(self.deck((self.PHRASE + " ", self.GLOW))))

    def test_a_paragraph_default_reaches_the_runs_that_state_none(self) -> None:
        paragraph = (
            '<a:p><a:pPr><a:defRPr><a:effectLst><a:glow rad="63500"><a:srgbClr val="FFC000"/></a:glow></a:effectLst>'
            f"</a:defRPr></a:pPr><a:r><a:rPr/><a:t>{self.PHRASE}</a:t></a:r></a:p>"
        )
        self.assertTrue(self.verdict(self.presentation([tree(shape(paragraphs=paragraph, properties=self.BOX))])))
        # A run setting its own effects aside draws none of the default's.
        cleared = paragraph.replace("<a:rPr/>", "<a:rPr><a:effectLst/></a:rPr>")
        self.assertFalse(self.verdict(self.presentation([tree(shape(paragraphs=cleared, properties=self.BOX))])))

    def test_a_glowing_copy_behind_the_phrase_is_not_its_wordart(self) -> None:
        seed = self.deck((self.PHRASE, '<a:rPr sz="4000"/>'))
        copy = shape(
            paragraphs=styled_paragraph((self.PHRASE + ".", self.GLOW.replace('sz="4000"', 'sz="100"'))),
            identifier="12",
            properties=transform(3 * CM, 3 * CM, 2 * CM, CM),
        )
        self.assertFalse(self.verdict(self.deck((self.PHRASE, '<a:rPr sz="4000"/>'), copy=copy), seed))
        self.assertTrue(self.verdict(self.deck((self.PHRASE, self.GLOW)), seed))


class DroppedSeedSlideTests(TextSlideCase):
    """A whole-deck negation takes no credit from a deleted slide, nor is failed by one that held nothing it forbids."""

    TITLES = ["Kickoff", "Budget", "Timeline", "Appendix"]
    WEB = relationship("rIdWeb", HYPERLINK_TYPE, "https://example.com/docs", "External")

    def deck(self, titles: list[str], *, noted: str = "", linked: str = "", commented: str = "") -> OpenXmlPackage:
        notes_tree = tree(shape("", placeholder='<p:ph type="sldImg"/>') + shape("Mention the overrun", name="备注占位符"))
        comment = legacy_comment("Ana", "Check the totals")
        return self.presentation(
            [
                tree(
                    shape(title, properties=transform(2 * CM, CM, 20 * CM, 2 * CM))
                    + shape(
                        "Docs",
                        identifier="11",
                        properties=transform(2 * CM, 15 * CM, 6 * CM, CM),
                        hyperlink=hlink(rid="rIdWeb") if title == linked else "",
                    )
                )
                for title in titles
            ],
            slide_rels=[self.WEB] * len(titles),
            notes={index: notes_tree for index, title in enumerate(titles, start=1) if title == noted},
            comments={index: comment for index, title in enumerate(titles, start=1) if title == commented},
            comment_authors='<p:cmAuthor id="0" name="Ana" initials="A" lastIdx="1" clrIdx="0"/>',
        )

    def negations(self, doc: OpenXmlPackage, seed: OpenXmlPackage) -> list[bool]:
        return [
            self.check(doc, "ppt_slide_notes_empty", seed=seed),
            self.check(doc, "ppt_slide_notes_text", seed=seed, expected_text="overrun", expected_present=False),
            self.check(doc, "ppt_slide_comment_count", seed=seed, expected_count=0),
            self.check(doc, "ppt_shape_hyperlink", seed=seed, shape_name="Docs", expected_present=False),
        ]

    def test_deleting_a_slide_that_held_nothing_forbidden_clears_the_rest(self) -> None:
        seed = self.deck(self.TITLES, noted="Budget", linked="Budget", commented="Budget")
        self.assertEqual(self.negations(self.deck(self.TITLES[:3]), seed), [True] * 4)
        self.assertEqual(self.negations(self.deck(self.TITLES), seed), [True] * 4)
        self.assertEqual(self.negations(seed, seed), [False] * 4)

    def test_deleting_the_slide_that_held_it_clears_nothing(self) -> None:
        seed = self.deck(self.TITLES, noted="Appendix", linked="Appendix", commented="Appendix")
        self.assertEqual(self.negations(self.deck(self.TITLES[:3]), seed), [False] * 4)
        self.assertEqual(self.negations(self.deck(self.TITLES), seed), [True] * 4)

    def test_a_deleted_slide_without_a_number_takes_none_away(self) -> None:
        def numbered(titles: list[str], with_number: set[str]) -> OpenXmlPackage:
            return self.presentation(
                [
                    tree(
                        shape(title)
                        + (shape(paragraphs=f"<a:p>{NUMBER_FIELD}</a:p>", identifier="12") if title in with_number else "")
                    )
                    for title in titles
                ]
            )

        seed = numbered(self.TITLES, {"Budget"})
        absent = {"expected_present": False}
        self.assertTrue(self.check(numbered(self.TITLES[:3], set()), "ppt_slide_number_present", seed=seed, **absent))
        self.assertFalse(self.check(numbered(self.TITLES[:3], {"Budget"}), "ppt_slide_number_present", seed=seed, **absent))
        seed = numbered(self.TITLES, {"Appendix"})
        self.assertFalse(self.check(numbered(self.TITLES[:3], set()), "ppt_slide_number_present", seed=seed, **absent))


class OverflowingTextTests(TextSlideCase):
    """Text overflowing a frame that starts off the slide is drawn on the slide when it reaches it."""

    def deck(self, y: int, anchor: str, *, height: int = CM // 10, wrap: str = "") -> OpenXmlPackage:
        label = shape(
            paragraphs=styled_paragraph(("DRAFT - internal", '<a:rPr sz="4000"/>')),
            identifier="11",
            properties=transform(2 * CM, y, 12 * CM, height),
            body=f'anchor="{anchor}" {wrap}',
        )
        return self.presentation([tree(shape("Quarterly figures", properties=transform(2 * CM, 2 * CM, 20 * CM, 2 * CM)) + label)])

    def shown(self, doc: OpenXmlPackage) -> bool:
        return not self.check(doc, "ppt_shape_text", slide=1, expected_texts=["DRAFT"], relation="absent", seed=doc)

    def test_text_reaching_onto_the_slide_is_on_it(self) -> None:
        for label, doc, shown in (
            ("rising from just below", self.deck(SLIDE_HEIGHT + CM // 20, "b"), True),
            ("centred just below", self.deck(SLIDE_HEIGHT + CM // 20, "ctr"), True),
            ("falling from just above", self.deck(-CM // 5, "t"), True),
            ("falling from just below", self.deck(SLIDE_HEIGHT + CM // 20, "t"), False),
            ("rising from far below", self.deck(SLIDE_HEIGHT + 5 * CM, "b"), False),
            ("fitting its frame below", self.deck(SLIDE_HEIGHT + CM // 20, "b", height=6 * CM), False),
        ):
            with self.subTest(label):
                self.assertIs(self.shown(doc), shown)


class OffSlideFrameTests(TextSlideCase):
    """Text in a frame drawn wholly off the slide is read by none of the rules reading the slide's text frames."""

    def test_a_member_of_a_group_stating_no_box_is_drawn_where_it_says(self) -> None:
        def deck(x: int) -> OpenXmlPackage:
            member = shape("Confidential", identifier="11", properties=transform(x, 2 * CM, 6 * CM, 2 * CM))
            box = (
                '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="组合 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f"<p:grpSpPr/>{member}</p:grpSp>"
            )
            return self.presentation([tree(shape("Quarterly figures") + box)])

        off = deck(SLIDE_WIDTH + 2 * CM)
        self.assertTrue(self.check(off, "ppt_slide_text_count", expected_text="Confidential", expected_count=0, seed=off))
        self.assertTrue(self.check(deck(2 * CM), "ppt_slide_text_count", expected_text="Confidential", expected_count=1))

    def test_a_date_typed_off_the_slide_is_not_shown(self) -> None:
        def deck(x: int) -> OpenXmlPackage:
            return self.presentation([tree(shape("正文") + shape("2026年9月28日", identifier="11", properties=transform(x, 2 * CM, 6 * CM, CM)))])

        self.assertFalse(self.check(deck(SLIDE_WIDTH + CM), "ppt_slide_shows_date", slide=1, update="fixed"))
        self.assertTrue(self.check(deck(2 * CM), "ppt_slide_shows_date", slide=1, update="fixed"))

    def test_an_old_phrase_parked_off_the_slide_is_replaced(self) -> None:
        def deck(*boxes: tuple[str, int]) -> OpenXmlPackage:
            return self.presentation(
                [tree("".join(shape(text, identifier=str(10 + order), properties=transform(x, 2 * CM, 6 * CM, CM)) for order, (text, x) in enumerate(boxes)))]
            )

        seed = deck(("旧品牌名", 2 * CM))
        params = {"old_text": "旧品牌名", "new_text": "新品牌名"}
        self.assertTrue(self.check(deck(("新品牌名", 2 * CM), ("旧品牌名", SLIDE_WIDTH + CM)), "ppt_text_replaced", seed=seed, **params))
        self.assertFalse(self.check(deck(("新品牌名", 2 * CM), ("旧品牌名", 10 * CM)), "ppt_text_replaced", seed=seed, **params))


class SlidePutInFrontTests(TextSlideCase):
    """A slide put in front of the seed's slide at a position, answering the rule there, does not stand for it."""

    TITLES = ["概述", "背景", "路线图"]

    def slide(self, title: str, title_run: str = "<a:rPr/>") -> str:
        return tree(
            shape(paragraphs=styled_paragraph((title, title_run)), properties=transform(2 * CM, CM, 20 * CM, 2 * CM))
            + shape(f"{title}要点", identifier="11", properties=transform(2 * CM, 4 * CM, 20 * CM, 6 * CM))
        )

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def test_a_formatted_slide_put_in_front_formats_nothing(self) -> None:
        seed = self.presentation([self.slide(title) for title in self.TITLES])
        bold = {"slide": 3, "text": "路线图", "expected_bold": True}
        formatted = self.presentation([self.slide("概述"), self.slide("背景"), self.slide("路线图", '<a:rPr b="1"/>')])
        self.assertTrue(self.verdict(formatted, seed, "ppt_text_bold", **bold))
        # A new slide saying the title in bold, and a bold copy of the slide (numbered by position, as
        # LibreOffice saves it), each put in front of the untouched slide.
        new = self.presentation(
            [self.slide("概述"), self.slide("背景"), tree(shape(paragraphs=styled_paragraph(("路线图", '<a:rPr b="1"/>')))), self.slide("路线图")]
        )
        copied = self.presentation(
            [self.slide("概述"), self.slide("背景"), self.slide("路线图", '<a:rPr b="1"/>'), self.slide("路线图")]
        )
        for decoy in (new, copied):
            with self.subTest(slides=decoy.ppt_slide_count()):
                self.assertFalse(self.verdict(decoy, seed, "ppt_text_bold", **bold))
                self.assertFalse(self.verdict(decoy, seed, "ppt_text_bold", **{**bold, "expected_bold": False}))
        # A seed slide moved into the position by a slide added at the start is read there.
        moved = self.presentation(
            [tree(shape("封面")), self.slide("概述"), self.slide("背景", '<a:rPr b="1"/>'), self.slide("路线图")]
        )
        self.assertTrue(self.verdict(moved, seed, "ppt_text_bold", slide=3, text="背景", expected_bold=True))

    def test_a_hidden_or_noted_slide_put_in_front_is_not_the_slide(self) -> None:
        seed = self.presentation([self.slide(title) for title in self.TITLES])
        slides = [self.slide("概述"), self.slide("背景"), tree(shape("路线图")), self.slide("路线图")]
        hidden = self.presentation(slides, slide_attributes=["", "", 'show="0"', ""])
        self.assertFalse(self.verdict(hidden, seed, "ppt_slide_hidden", slide=3, expected_hidden=True))
        noted = self.presentation(slides, notes={3: NotesAndLinkTests.NOTES})
        notes = {"slide": 3, "expected_text": "先讲逆转一战", "expected_present": True}
        self.assertFalse(self.verdict(noted, seed, "ppt_slide_notes_text", **notes))
        # The seed's slide itself hidden, or carrying the note, answers.
        own = [self.slide(title) for title in self.TITLES]
        self.assertTrue(
            self.verdict(self.presentation(own, slide_attributes=["", "", 'show="0"']), seed, "ppt_slide_hidden", slide=3, expected_hidden=True)
        )
        self.assertTrue(self.verdict(self.presentation(own, notes={3: NotesAndLinkTests.NOTES}), seed, "ppt_slide_notes_text", **notes))
        # So does a seed slide moved down into the position by a slide added at the start.
        moved = self.presentation([tree(shape("封面")), *own], slide_attributes=["", "", 'show="0"', ""])
        self.assertTrue(self.verdict(moved, seed, "ppt_slide_hidden", slide=3, expected_hidden=True))


class UnseenTextGuardTests(TextSlideCase):
    """What nobody sees -- a 1 pt or white letter, text in an extension list -- does not make an original another."""

    TITLE = transform(2 * CM, 2 * CM, 20 * CM, 2 * CM)
    PHRASE = "年度工作总结"

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def heading(self, *runs: tuple[str, str], copy: str = "", background: str = "") -> OpenXmlPackage:
        return self.presentation([background + tree(shape(paragraphs=styled_paragraph(*runs), properties=self.TITLE) + copy)])

    def test_unseen_letters_slipped_into_the_original_leave_it_standing(self) -> None:
        plain = '<a:rPr sz="2400"/>'
        seed = self.heading((self.PHRASE, plain))
        bold = {"slide": 1, "text": self.PHRASE, "expected_bold": True}
        copy = shape(
            paragraphs=styled_paragraph((self.PHRASE, '<a:rPr sz="100" b="1"/>')),
            identifier="12",
            properties=transform(CM, 15 * CM, CM, CM),
        )
        padding = "注" * 30
        for unseen in ('<a:rPr sz="100"/>', '<a:rPr sz="2400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'):
            with self.subTest(unseen=unseen):
                decoy = self.heading(("年度", plain), (padding, unseen), ("工作总结", plain), copy=copy)
                self.assertFalse(self.verdict(decoy, seed, "ppt_text_bold", **bold))
        # White letters on a dark slide are seen: the heading then says something else, and the copy is the phrase.
        dark = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="1F1F1F"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        white = '<a:rPr sz="2400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'
        seen = self.heading(("年度", white), (padding, white), ("工作总结", white), copy=copy, background=dark)
        dark_seed = self.heading((self.PHRASE, white), background=dark)
        self.assertTrue(self.verdict(seen, dark_seed, "ppt_text_bold", **bold))
        self.assertTrue(self.verdict(self.heading((self.PHRASE, '<a:rPr sz="2400" b="1"/>')), seed, "ppt_text_bold", **bold))

    def test_text_in_an_extension_list_does_not_make_the_original_another(self) -> None:
        def card(name: str, x: int, identifier: str = "10", unseen: str = "") -> str:
            extension = (
                f'<a:extLst><a:ext uri="{{6C1A3B52-0000-4000-8000-000000000001}}"><x:note xmlns:x="urn:example:notes">{unseen}</x:note></a:ext></a:extLst>'
                if unseen
                else ""
            )
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr>{transform(x, 4 * CM, 6 * CM, 3 * CM)}<a:prstGeom prst="rect"/>'
                f'<a:solidFill><a:srgbClr val="E7F0F8"/></a:solidFill>{extension}</p:spPr></p:sp>'
            )

        seed = self.presentation([tree(card("Impact card", 2 * CM))])
        params = {"slide": 1, "text": "Impact card", "expected_left_cm": 12}
        decoy = self.presentation([tree(card("Card 8", 2 * CM, unseen="q" * 40) + card("Impact card", 12 * CM, "11"))])
        self.assertFalse(self.verdict(decoy, seed, "ppt_shape_position", **params))
        moved = self.presentation([tree(card("Impact card", 12 * CM, unseen="q" * 40))])
        self.assertTrue(self.verdict(moved, seed, "ppt_shape_position", **params))


class UnclickableLinkTests(HyperlinkCase):
    """A link element marking no text nor the object -- an end mark's, a style default's, an empty run's -- links nothing."""

    WEB = relationship("rIdWeb", HYPERLINK_TYPE, "https://www.mta.info/", "External")

    def button(self, paragraph: str, *, own: str = "") -> OpenXmlPackage:
        return self.deck(shape(name="Live rail status", paragraphs=paragraph, hyperlink=own), rels=self.WEB)

    def test_a_link_marking_no_text_is_no_link(self) -> None:
        link = hlink(rid="rIdWeb")
        params = {"slide": 1, "shape_name": "Live rail status", "expected_url": "https://www.mta.info/"}
        unclickable = {
            "end mark": f'<a:p><a:r><a:rPr/><a:t>Live rail status</a:t></a:r><a:endParaRPr lang="en-US">{link}</a:endParaRPr></a:p>',
            "paragraph default": f'<a:p><a:pPr><a:defRPr>{link}</a:defRPr></a:pPr><a:r><a:rPr/><a:t>Live rail status</a:t></a:r></a:p>',
            "empty run": f"<a:p><a:r><a:rPr/><a:t>Live rail status</a:t></a:r>{linked_run('', link)}</a:p>",
        }
        for name, unmarked in unclickable.items():
            with self.subTest(name):
                doc = self.button(unmarked)
                self.assertFalse(self.check(doc, "ppt_shape_hyperlink", **params))
                self.assertFalse(self.check(doc, "ppt_hyperlink_external_kind", slide=1, shape_name="Live rail status", expected_kind="web"))
                self.assertTrue(self.check(doc, "ppt_hyperlink_count", slide=1, expected_count=0))
        # The link on the words, or on the button itself, is clicked.
        self.assertTrue(self.check(self.button(f"<a:p>{linked_run('Live rail status', link)}</a:p>"), "ppt_shape_hyperlink", **params))
        self.assertTrue(self.check(self.button(paragraph("Live rail status"), own=link), "ppt_shape_hyperlink", **params))
        self.assertTrue(self.check(self.button(paragraph("Live rail status"), own=link), "ppt_hyperlink_count", slide=1, expected_count=1))


class InertWordArtMarkupTests(TextSlideCase):
    """Markup drawing the letters as plain text would -- a front camera, near-identical stops, a hair-thin glow -- is no WordArt."""

    PHRASE = "Annual Report"
    BOX = transform(2 * CM, 2 * CM, 20 * CM, 3 * CM)

    def deck(self, run_properties: str = '<a:rPr sz="4000"/>', body: str = "", *, runs: str = "") -> OpenXmlPackage:
        paragraph = f"<a:p><a:r>{run_properties}<a:t>{self.PHRASE}</a:t></a:r>{runs}</a:p>"
        return self.presentation(
            [tree(shape(paragraphs=paragraph, properties=self.BOX, body_children=body))],
            layouts=[tree("")],
            master=RenderedColorTests.MASTER,
            theme=RenderedColorTests.THEME,
        )

    def wordart(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "ppt_wordart_text", slide=1, expected_text=self.PHRASE)

    def test_a_three_d_body_drawing_nothing_is_not_wordart(self) -> None:
        front = '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
        self.assertFalse(self.wordart(self.deck(body=front + "<a:sp3d/>")))
        self.assertTrue(self.wordart(self.deck(body=front + '<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>')))
        turned = '<a:scene3d><a:camera prst="perspectiveRelaxed"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
        self.assertTrue(self.wordart(self.deck(body=turned)))

    def test_a_gradient_of_stops_rendering_alike_is_solid(self) -> None:
        def gradient(*colors: str) -> str:
            stops = "".join(f'<a:gs pos="{100000 * order // max(len(colors) - 1, 1)}">{color}</a:gs>' for order, color in enumerate(colors))
            return f'<a:rPr sz="4000"><a:gradFill><a:gsLst>{stops}</a:gsLst><a:lin ang="5400000"/></a:gradFill></a:rPr>'

        alike = {
            "a shade apart": gradient('<a:srgbClr val="1D4260"/>', '<a:srgbClr val="1D4261"/>'),
            "a theme colour beside its hex": gradient('<a:schemeClr val="accent1"/>', '<a:srgbClr val="4472C4"/>'),
        }
        for name, properties in alike.items():
            with self.subTest(name):
                self.assertFalse(self.wordart(self.deck(properties)))
        self.assertTrue(self.wordart(self.deck(gradient('<a:srgbClr val="1D4260"/>', '<a:srgbClr val="C9A227"/>'))))
        faded = gradient('<a:srgbClr val="1D4260"/>', '<a:srgbClr val="1D4260"><a:alpha val="20000"/></a:srgbClr>')
        self.assertTrue(self.wordart(self.deck(faded)))

    def test_an_effect_a_hair_wide_is_not_wordart(self) -> None:
        glow = '<a:rPr sz="4000"><a:effectLst><a:glow rad="{}"><a:srgbClr val="FFC000"/></a:glow></a:effectLst></a:rPr>'
        self.assertFalse(self.wordart(self.deck(glow.format(1))))
        self.assertTrue(self.wordart(self.deck(glow.format(139700))))

    def test_wordart_beside_the_phrase_does_not_size_it(self) -> None:
        outlined = '<a:rPr sz="4000"><a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></a:rPr>'
        size = {"slide": 1, "text": self.PHRASE, "expected_size_pt": 40}
        beside = self.deck(runs=f"<a:r>{outlined}<a:t> *</a:t></a:r>")
        self.assertFalse(self.check(beside, "ppt_wordart_font_size", **size))
        self.assertTrue(self.check(self.deck(outlined, runs=f"<a:r>{outlined}<a:t> *</a:t></a:r>"), "ppt_wordart_font_size", **size))


class ConnectorEndShapeTests(TextSlideCase):
    """A connector's ends are snapped to two objects, the ones the rule names when it names them."""

    def card(self, title: str, identifier: int, x: int) -> str:
        """A card laid out by hand: a rounded rectangle, and a text box saying its title on top."""
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="Rounded Rectangle {identifier}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform(x, 4 * CM, 6 * CM, 4 * CM)}<a:prstGeom prst="roundRect"/></p:spPr></p:sp>'
            + shape(title, identifier=str(identifier + 1), properties=transform(x + CM // 2, 5 * CM, 5 * CM, CM))
        )

    def deck(self, start: str, end: str) -> OpenXmlPackage:
        background = (
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Background"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform(0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)}<a:prstGeom prst="rect"/></p:spPr></p:sp>'
        )
        triangle = (
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Triangle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{transform(28 * CM, 15 * CM, CM, CM)}<a:prstGeom prst="triangle"/></p:spPr></p:sp>'
        )
        connector = (
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="Connector 30"/><p:cNvCxnSpPr>'
            f'<a:stCxn id="{start}" idx="3"/><a:endCxn id="{end}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
            f'<p:spPr>{transform(8 * CM, 6 * CM, 4 * CM, 0)}<a:prstGeom prst="straightConnector1"/></p:spPr></p:cxnSp>'
        )
        return self.presentation(
            [tree(background + triangle + self.card("Funds arrive", 10, 2 * CM) + self.card("Treatment plan", 20, 12 * CM) + connector)]
        )

    def test_both_ends_on_one_shape_join_nothing(self) -> None:
        self.assertFalse(self.check(self.deck("3", "3"), "ppt_connector_endpoints", slide=1))
        self.assertTrue(self.check(self.deck("10", "20"), "ppt_connector_endpoints", slide=1))

    def test_the_ends_join_the_named_cards(self) -> None:
        named = {"slide": 1, "start_shape": "Funds arrive", "end_shape": "Treatment plan"}
        for start, end in (("10", "20"), ("20", "10"), ("11", "21")):
            with self.subTest(start=start, end=end):
                self.assertTrue(self.check(self.deck(start, end), "ppt_connector_endpoints", **named))
        # Snapped to other shapes -- the full-slide background holding every card included -- it joins neither card.
        for start, end in (("2", "3"), ("2", "20"), ("10", "3")):
            with self.subTest(start=start, end=end):
                self.assertFalse(self.check(self.deck(start, end), "ppt_connector_endpoints", **named))
                self.assertTrue(self.check(self.deck(start, end), "ppt_connector_endpoints", slide=1))
        sequence = {"slide": 1, "texts": ["Funds arrive", "Treatment plan"]}
        self.assertTrue(self.check(self.deck("10", "20"), "ppt_connected_sequence", **sequence))
        self.assertFalse(self.check(self.deck("2", "20"), "ppt_connected_sequence", **sequence))


class PhotoSlideIdentityTests(TextSlideCase):
    """Slides saying nothing are told apart by the pictures they draw, whatever ids the slides carry."""

    def deck(self, photos: list[str], *, noted: str = "") -> OpenXmlPackage:
        """A cover, a slide per photo, and a closing slide, numbered by position as LibreOffice saves them."""
        slides = [tree(shape("Field trip gallery"))] + [tree(picture(f"Photo {name}")) for name in photos] + [tree(shape("Thank you"))]
        rels = [""] + [relationship("rIdImage", IMAGE_TYPE, f"../media/{name}.png") for name in photos] + [""]
        return self.presentation(
            slides,
            slide_rels=rels,
            parts={f"ppt/media/{name}.png": f"{name} photo bytes" for name in photos},
            notes={photos.index(noted) + 2: NotesAndLinkTests.NOTES} if noted else None,
        )

    def test_deleting_a_photo_slide_moves_no_other_into_its_identity(self) -> None:
        seed = self.deck(["red", "blue", "green"], noted="red")
        deleted = self.deck(["blue", "green"])
        self.assertFalse(self.check(deleted, "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertTrue(self.check(self.deck(["red", "blue", "green"]), "ppt_slide_notes_empty", slide=2, seed=seed))
        self.assertEqual(ppt_matching_slide_position(seed, self.deck(["blue", "red", "green"]), 2), 3)

    def test_a_photo_slide_shows_no_text(self) -> None:
        deck = self.deck(["red"])
        self.assertFalse(self.check(deck, "ppt_slide_has_text", slide=2))
        self.assertTrue(self.check(deck, "ppt_slide_has_text", slide=1))


class SlideOwnNumberTests(TextSlideCase):
    """A slide's own slide-number placeholder prints where it says, whatever the master and layout say."""

    def test_a_slide_numbered_where_it_says_is_judged_too(self) -> None:
        low = MasterNumberLayoutTests.LOW
        centre = transform(x=SLIDE_WIDTH // 4, y=low, cx=SLIDE_WIDTH // 2, cy=CM)
        master = tree(number_placeholder(position=centre, list_alignment="ctr"))
        right = transform(x=SLIDE_WIDTH - 3 * CM, y=low, cx=2 * CM, cy=CM)

        def deck(own: str) -> OpenXmlPackage:
            return self.presentation(
                [tree(shape("一") + own)], layouts=[tree(number_placeholder())], master=master
            )

        self.assertFalse(self.check(deck(number_placeholder(position=right, alignment="r")), "ppt_master_slide_number_bottom_center"))
        self.assertTrue(self.check(deck(number_placeholder(position=centre)), "ppt_master_slide_number_bottom_center"))
        self.assertTrue(self.check(deck(number_placeholder()), "ppt_master_slide_number_bottom_center"))
        self.assertTrue(self.check(deck(""), "ppt_master_slide_number_bottom_center"))


class ContinuedNumberingTests(TextSlideCase):
    """A numbered paragraph continues the count of the numbered paragraphs before it."""

    NUMBERED = '<a:pPr marL="457200" indent="-457200"><a:buAutoNum type="arabicPeriod"{}/></a:pPr>'

    def deck(self, numbered: set[int], start: str = "") -> OpenXmlPackage:
        texts = ["Next steps for the launch:", "Confirm the venue booking", "Send invitations"]
        paragraphs = "".join(
            paragraph(text, properties=self.NUMBERED.format(start) if order in numbered else "")
            for order, text in enumerate(texts)
        )
        return self.presentation([tree(shape(paragraphs=paragraphs))])

    def test_the_paragraph_starts_at_the_number_it_draws(self) -> None:
        params = {"slide": 1, "text": "Confirm the venue booking"}
        self.assertTrue(self.check(self.deck({1, 2}), "ppt_paragraph_bullet_start", expected_start=1, **params))
        # The introduction numbered too draws "1.", so the paragraph draws "2.".
        self.assertFalse(self.check(self.deck({0, 1, 2}), "ppt_paragraph_bullet_start", expected_start=1, **params))
        self.assertTrue(self.check(self.deck({0, 1, 2}), "ppt_paragraph_bullet_start", expected_start=2, **params))
        self.assertTrue(self.check(self.deck({1, 2}, ' startAt="3"'), "ppt_paragraph_bullet_start", expected_start=3, **params))
        self.assertFalse(self.check(self.deck(set()), "ppt_paragraph_bullet_start", expected_start=1, **params))


class LookAlikePlaceTests(TextSlideCase):
    """A place drawing the phrase with a look-alike letter still shows it, for a negation as for an assertion."""

    def deck(self, first: tuple[str, str], second: tuple[str, str]) -> OpenXmlPackage:
        return self.presentation(
            [
                tree(
                    shape(paragraphs=styled_paragraph(first), properties=transform(2 * CM, 2 * CM, 20 * CM, 2 * CM))
                    + shape(paragraphs=styled_paragraph(second), identifier="11", properties=transform(2 * CM, 6 * CM, 20 * CM, 2 * CM))
                )
            ]
        )

    def verdict(self, doc: OpenXmlPackage, seed: OpenXmlPackage, **params: object) -> bool:
        rule = RuleDefinition("ppt_text_bold", {"slide": 1, "text": "Total", **params}, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def test_a_disabled_place_left_bold_fails_not_bold(self) -> None:
        bold, plain = '<a:rPr b="1"/>', '<a:rPr b="0"/>'
        seed = self.deck(("Total 2025", bold), ("Total revenue", bold))
        disabled = self.deck(("Total 2025", plain), ("Tоtal revenue", bold))
        self.assertFalse(self.verdict(disabled, seed, expected_bold=False))
        self.assertTrue(self.verdict(self.deck(("Total 2025", plain), ("Total revenue", plain)), seed, expected_bold=False))


class UnwrappedOverflowSideTests(TextSlideCase):
    """Text that does not wrap runs past the side its alignment grows it towards, at the size it is drawn."""

    def deck(self, x: int, alignment: str = "", autofit: str = "") -> OpenXmlPackage:
        own = f'<a:pPr algn="{alignment}"/>' if alignment else ""
        label = shape(
            paragraphs=f'<a:p>{own}<a:r><a:rPr sz="2400"/><a:t>CONFIDENTIAL DRAFT VERSION</a:t></a:r></a:p>',
            identifier="11",
            properties=transform(x, 8 * CM, 2 * CM, CM),
            body='wrap="none"',
            body_children=autofit,
        )
        return self.presentation([tree(shape("Quarterly figures", properties=transform(2 * CM, 2 * CM, 20 * CM, 2 * CM)) + label)])

    def shown(self, doc: OpenXmlPackage) -> bool:
        return self.check(doc, "ppt_slide_text_count", expected_text="CONFIDENTIAL", expected_count=1)

    def test_a_line_runs_past_the_side_its_alignment_grows(self) -> None:
        beyond_right = SLIDE_WIDTH + CM // 2
        self.assertFalse(self.shown(self.deck(beyond_right)))
        self.assertTrue(self.shown(self.deck(beyond_right, "r")))
        self.assertTrue(self.shown(self.deck(beyond_right, "ctr")))
        # Left of the slide, a left-aligned line runs onto it, a right-aligned one away from it.
        beyond_left = -3 * CM
        self.assertTrue(self.shown(self.deck(beyond_left)))
        self.assertFalse(self.shown(self.deck(beyond_left, "r")))
        # Shrunk to a tenth to fit, the right-aligned line no longer reaches the slide.
        self.assertFalse(self.shown(self.deck(SLIDE_WIDTH + 2 * CM, "r", '<a:normAutofit fontScale="10000"/>')))
        self.assertTrue(self.shown(self.deck(SLIDE_WIDTH + 2 * CM, "r")))


class DrawnEffectReadingTests(TextSlideCase):
    """Small readings that follow what the slide draws rather than how the markup is spelled."""

    def test_a_date_field_in_any_language_is_no_fixed_date(self) -> None:
        field = '<a:fld id="{B1}" type="datetime1"><a:rPr lang="en-US"/><a:t>9/28/2026</a:t></a:fld>'
        typed = shape("2026年9月28日")
        both = self.presentation([tree(typed + shape(paragraphs=f"<a:p>{field}</a:p>", identifier="11"))])
        self.assertFalse(self.check(both, "ppt_slide_shows_date", slide=1, update="fixed"))
        self.assertTrue(self.check(self.presentation([tree(typed)]), "ppt_slide_shows_date", slide=1, update="fixed"))

    def test_capitals_are_read_off_the_phrase_alone(self) -> None:
        typed = self.presentation([tree(shape(paragraphs=styled_paragraph(("URGENT notice for all staff", "<a:rPr/>"))))])
        self.assertTrue(self.check(typed, "ppt_text_caps", slide=1, text="Urgent", expected_caps="all"))
        self.assertFalse(self.check(typed, "ppt_text_caps", slide=1, text="Urgent", expected_caps="none"))
        self.assertTrue(self.check(typed, "ppt_text_caps", slide=1, text="notice", expected_caps="none"))

    def test_an_action_is_matched_whole(self) -> None:
        def deck(jump: str) -> OpenXmlPackage:
            link = hlink(action=f"ppaction://hlinkshowjump?jump={jump}")
            return self.presentation([tree(shape("Back", hyperlink=link))])

        viewed, last = deck("lastslideviewed"), deck("lastslide")
        self.assertFalse(self.check(viewed, "ppt_slide_hyperlink_action", slide=1, expected_action="lastslide"))
        for expected in ("lastslide", "ppaction://hlinkshowjump?jump=lastslide", "hlinkshowjump"):
            with self.subTest(expected=expected):
                self.assertTrue(self.check(last, "ppt_slide_hyperlink_action", slide=1, expected_action=expected))

    def test_an_ole_objects_preview_picture_is_not_an_object(self) -> None:
        ole = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Object 4" descr="Donation tally"/>'
            "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
            f"<p:xfrm><a:off x=\"{CM}\" y=\"{CM}\"/><a:ext cx=\"{4 * CM}\" cy=\"{3 * CM}\"/></p:xfrm>"
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
            '<p:oleObj progId="Excel.Sheet.12" r:id="rIdOle"><p:embed/>'
            + picture("")
            + "</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>"
        )
        doc = self.presentation([tree(shape("Tally") + ole)])
        self.assertTrue(self.check(doc, "ppt_slide_shape_count", slide=1, shape_kind="picture", expected_count=0))
        self.assertTrue(self.check(doc, "ppt_slide_shape_count", slide=1, expected_count=2))

    def test_a_turned_object_is_placed_where_it_is_drawn(self) -> None:
        rail = shape("Timeline rail", identifier="11", properties=rotated(10 * CM, 9 * CM, 10 * CM, CM, 5400000))
        card = shape("Milestone card", identifier="12", properties=transform(int(13.5 * CM), int(11.5 * CM), 3 * CM, 2 * CM))
        doc = self.presentation([tree(rail + card)])
        self.assertFalse(self.check(doc, "ppt_shapes_no_overlap", slide=1, texts=["Timeline rail", "Milestone card"]))
        upright = shape("Timeline rail", identifier="11", properties=transform(10 * CM, 9 * CM, 10 * CM, CM))
        self.assertTrue(self.check(self.presentation([tree(upright + card)]), "ppt_shapes_no_overlap", slide=1, texts=["Timeline rail", "Milestone card"]))

    def test_bullets_drawn_as_the_text_shows_them(self) -> None:
        def deck(bullet: str) -> OpenXmlPackage:
            return self.presentation([tree(shape(paragraphs=paragraph("Confirm the venue", properties=f"<a:pPr>{bullet}</a:pPr>")))])

        params = {"slide": 1, "text": "Confirm the venue", "expected_character": "•"}
        self.assertFalse(self.check(deck('<a:buFont typeface="Arial"/><a:buChar char=""/>'), "ppt_paragraph_bullet", **params))
        self.assertTrue(self.check(deck('<a:buFont typeface="Arial"/><a:buChar char="•"/>'), "ppt_paragraph_bullet", **params))
        # Drawn in the text's font, a stored "§" is a section sign, not Wingdings' square.
        square = {**params, "expected_character": "■"}
        self.assertTrue(self.check(deck('<a:buFont typeface="Wingdings"/><a:buChar char="§"/>'), "ppt_paragraph_bullet", **square))
        self.assertFalse(self.check(deck('<a:buFontTx/><a:buChar char="§"/>'), "ppt_paragraph_bullet", **square))

    def test_none_of_a_spacing_or_an_indent_holds_everywhere(self) -> None:
        def deck(first: str, second: str) -> OpenXmlPackage:
            return self.presentation(
                [tree(shape(paragraphs=paragraph("Revenue", properties=first)) + shape(paragraphs=paragraph("Revenue note", properties=second), identifier="11"))]
            )

        indented, plain = '<a:pPr indent="360000"/>', "<a:pPr/>"
        indent = {"slide": 1, "text": "Revenue", "expected_cm": 0}
        self.assertFalse(self.check(deck(plain, indented), "ppt_paragraph_special_indent", **indent))
        self.assertTrue(self.check(deck(plain, plain), "ppt_paragraph_special_indent", **indent))
        self.assertTrue(self.check(deck(plain, plain), "ppt_paragraph_special_indent", **{**indent, "hanging": True}))
        no_space = '<a:pPr><a:spcBef><a:spcPct val="0"/></a:spcBef></a:pPr>'
        self.assertTrue(self.check(deck(no_space, no_space), "ppt_paragraph_spacing", slide=1, text="Revenue", side="before", expected_points=0))
        spaced = self.presentation(
            [tree(shape(paragraphs=styled_paragraph(("Revenue", '<a:rPr spc="300"/>'))) + shape(paragraphs=styled_paragraph(("Revenue note", "<a:rPr/>")), identifier="11"))]
        )
        self.assertFalse(self.check(spaced, "ppt_text_spacing", slide=1, text="Revenue", expected_points=0))
        self.assertTrue(self.check(spaced, "ppt_text_spacing", slide=1, text="Revenue", expected_points=3))


class TableGridPlacementTests(TextSlideCase):
    """A table is drawn from its grid, so a frame reaching onto the slide past columns lying off it draws nothing there."""

    def deck(self, grid_width: int) -> OpenXmlPackage:
        table = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table 3"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{-12 * CM}" y="{2 * CM}"/><a:ext cx="{14 * CM}" cy="{CM}"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>'
            f'<a:tblGrid><a:gridCol w="{grid_width}"/></a:tblGrid><a:tr h="{CM}"><a:tc><a:txBody><a:bodyPr/>'
            "<a:p><a:r><a:t>Draft figure</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic>"
            "</p:graphicFrame>"
        )
        return self.presentation([tree(shape("Quarterly figures") + table)])

    def test_columns_lying_off_the_slide_draw_nothing_on_it(self) -> None:
        count = {"expected_text": "Draft figure", "expected_count": 1}
        self.assertFalse(self.check(self.deck(5 * CM), "ppt_slide_text_count", **count))
        self.assertTrue(self.check(self.deck(14 * CM), "ppt_slide_text_count", **count))
