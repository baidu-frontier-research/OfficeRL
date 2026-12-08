"""The texts a slide shows (:meth:`OpenXmlPackage.ppt_slide_shape_texts`): what lies wholly beyond the slide is not on it."""

from __future__ import annotations

import io

from pptx import Presentation
from pptx.util import Cm

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def deck(build) -> OpenXmlPackage:
    """A one-slide title-and-content deck titled "Quarterly Review", with ``build(slide, width)`` adding to it."""
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "Quarterly Review"
    build(slide, presentation.slide_width)
    out = io.BytesIO()
    presentation.save(out)
    return OpenXmlPackage(out.getvalue())


def parked_in_group(slide, width, rot: int | None = None, drop_transform: bool = False) -> None:
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(width + Cm(2), Cm(2), Cm(6), Cm(2)).text_frame.text = "Confidential"
    transform = group._element.grpSpPr.find(f"{A}xfrm")
    if rot is not None:
        transform.set("rot", str(rot))
    if drop_transform:
        group._element.grpSpPr.remove(transform)


def test_an_object_wholly_beyond_the_slide_is_not_read():
    def build(slide, width):
        slide.shapes.add_textbox(width + Cm(2), Cm(2), Cm(6), Cm(2)).text_frame.text = "Confidential"
        slide.shapes.add_textbox(Cm(1), Cm(17), Cm(6), Cm(2)).text_frame.text = "Shown note"
        # Partly on the slide: the part on it is drawn.
        slide.shapes.add_textbox(width - Cm(1), Cm(5), Cm(6), Cm(2)).text_frame.text = "Edge note"

    texts = deck(build).ppt_slide_shape_texts(1)
    assert "Confidential" not in texts
    assert {"Quarterly Review", "Shown note", "Edge note"} <= set(texts)


def test_a_groups_member_is_judged_where_its_group_draws_it():
    for rot in (None, 60000):
        assert "Confidential" not in deck(lambda slide, width, rot=rot: parked_in_group(slide, width, rot)).ppt_slide_shape_texts(1)

    def drawn_on_the_slide(slide, width):
        group = slide.shapes.add_group_shape()
        group.shapes.add_textbox(Cm(2), Cm(12), Cm(6), Cm(2)).text_frame.text = "Confidential"
        group._element.grpSpPr.find(f"{A}xfrm").set("rot", "60000")

    assert "Confidential" in deck(drawn_on_the_slide).ppt_slide_shape_texts(1)


def test_a_phrase_parked_beside_the_slide_does_not_count_for_the_slide():
    rule = RuleDefinition(
        "ppt_slide_text_count", {"expected_text": "Confidential", "expected_count": 1}, id="t", error_message="t"
    )

    def passes(doc: OpenXmlPackage) -> bool:
        return evaluate_rule("PPT", doc, rule, ScoreContext("/tmp", {})).passed

    def shown(slide, width):
        slide.shapes.add_textbox(Cm(1), Cm(17), Cm(6), Cm(2)).text_frame.text = "Confidential"

    assert not passes(deck(lambda slide, width: parked_in_group(slide, width, 60000)))
    assert passes(deck(shown))
