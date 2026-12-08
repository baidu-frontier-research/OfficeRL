#!/usr/bin/env python3
"""PresentationML text, layout, and presentation-wide rules.

A slide is addressed by ``slide``, its one-based position in presentation
order. A rule that names no slide addresses every slide, so it asks whether
the deck says or does something anywhere.

Two kinds of rule live here and they name the shape they speak about
differently:

* A rule that asserts *what the deck says* names the shape by ``shape_name``,
  matched against the name the file records for it and its alternative text.
  The shape's text is the assertion, so it cannot also be the selector.
* A rule that asserts *how something looks* names the shape, the paragraph, or
  the run by ``text``, the text it shows, because that is how a task points at
  a text box the author never named. Where the object may be a picture or a
  diagram rather than a text box, its recorded name answers as well.

Text is always compared with whitespace removed and letter case folded: a
phrase the author typed once is stored as however many runs PowerPoint chose
to split it into, and the spacing that reintroduces is not something a task
means to assert.

Every measurement states its unit and converts from what the file stores:

* ``a:off``/``a:ext``, ``a:pPr@marL``/``@indent`` and ``a:bodyPr@spcCol`` are
  EMUs, 360000 to the centimetre.
* ``a:rPr@sz`` is hundredths of a point.
* ``a:lnSpc/a:spcPct@val`` is thousandths of one percent, so single line
  spacing - one times the line height - is written 100000.

A run states only what it overrides. Everything else it renders with comes
from its own shape's list style, then from the same placeholder on the layout
the slide applies and on the master behind it, then from the shape's style
(the colour and theme font of ``p:style/a:fontRef``), then from the master's
text style for that kind of placeholder - the presentation's default text
style for a shape that fills none - and last - for a typeface - from the
theme's font scheme. The font, size, weight, colour, and paragraph rules all
read that one chain, so none of them takes a parameter naming which source to
look in.
"""
from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Callable, Iterable, Iterator, Sequence
from urllib.parse import unquote

from ..models import RuleDefinition
from ..ooxml import (
    dml_text_spacing_point_value,
    POWERPOINT_2010_NS,
    THOUSANDTHS_PER_PERCENT,
    child_elements,
    Compare,
    compare_number,
    dml_coordinate_value,
    descendants,
    DIAGRAM_NS,
    dml_percentage_value,
    dml_positive_percentage_value,
    dml_text_column_count_value,
    dml_text_font_size_value,
    dml_text_indent_value,
    dml_text_margin_value,
    DRAWINGML_CHART_NS,
    DRAWINGML_NS,
    EMU_PER_CENTIMETER,
    first_child,
    first_descendant,
    HUNDREDTHS_PER_POINT,
    local_name,
    ns_attr,
    OpenXmlPackage,
    ppt_holds_as_shown,
    PRESENTATIONML_NS,
    REL_NS,
    relationship_uri,
    text_of_xml,
    THOUSANDTHS_PER_MULTIPLE,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    RuleContext,
    SYMBOL_FONT_CODES,
    stated_choice,
    WHOLE_PERCENT_TOLERANCE,
    CENTIMETER_TOLERANCE,
    compare_font,
    compare_text,
    drawn_key,
    font_identity,
    MULTIPLE_TOLERANCE,
    norm_key,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleSpec,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
    SeenObject,
    TextSegments,
    TEXT_RELATIONS,
    TINTED_COLOR_CHANNEL_TOLERANCE,
)
from .ppt_dom import (
    EXTERNAL_LINK_KINDS,
    FURNITURE_PLACEHOLDERS,
    HYPERLINK_TRIGGERS,
    SHOW_ACTIONS,
    compare_ooxml_color,
    ppt_action_uri_parts,
    ppt_external_link_kind,
    ppt_hyperlink_relationship,
    ppt_hyperlink_target_slide,
    ppt_show_jump_landing,
    ppt_slide_drawn_parts,
    ppt_slide_links,
    PptLink,
    PPT_TEXT_ANCHORS,
    DRAWN_RUN_TAGS,
    REFRESHED_FIELDS,
    RENDERED_RUNS,
    ppt_alignment_value,
    ppt_alternatives,
    ppt_character_properties_in_order,
    ppt_color_elements,
    ppt_color_values,
    ppt_rule_count_matches,
    ppt_layout_path,
    ppt_level_properties,
    ppt_master_theme_root,
    ppt_notes_text,
    ppt_paragraph_level,
    ppt_paragraph_properties,
    ppt_parent_index,
    ppt_part_shape_tree,
    ppt_placeholder,
    ppt_placeholder_shape,
    ppt_preset_key,
    ppt_related_part_path,
    ppt_resolved_attr,
    ppt_resolved_typeface,
    ppt_rotation_degrees,
    ppt_run_properties,
    ppt_shape_answer_level,
    ppt_object_answers_to,
    ppt_shape_answers_to,
    ppt_shapes_answering,
    ppt_shape_effect_list,
    ppt_shape_has_wordart_effect,
    ppt_shape_labels,
    ppt_shape_text,
    ppt_shape_tree,
    ppt_show_pr,
    ppt_slide_index,
    ppt_slide_indices,
    ppt_slide_present,
    ppt_slide_size,
    ppt_text_keys,
    ppt_text_shapes,
    ppt_theme_typeface,
    ppt_transform,
    ppt_url_matches,
    ppt_drawn_rectangle,
    ppt_slide_text_frames,
    ppt_drawn_text_frames,
    ppt_effect_shows,
    ppt_backdrop_rgb,
    ppt_fill_opacities,
    ppt_expected_rgb,
    _frame_signature,
    _hex_rgb,
    paragraph_pieces,
    phrase_occurrence_spans,
    phrase_occurrences,
    ppt_nearest_ancestor,
    ppt_shown_by_powerpoint,
    ppt_shown_objects,
    ppt_rendered_rgb,
    ppt_rgb_close,
    ppt_slide_color_map,
    ppt_slide_master_path,
    ppt_object_media,
    ppt_drawn_words,
    ppt_part_drawn_rectangle,
    ppt_slide_says_text,
    ppt_slide_signature,
    ppt_guard_slides,
    ppt_seed_guarded_slides,
    ppt_seed_slide_at,
    ppt_slide_put_before_seed,
    SCRIPT_TAGS,
    SHAPE_FILL_ELEMENTS,
    SHAPE_KINDS,
    TEXT_INSET_DEFAULTS,
    VERTICAL_TEXT,
)

CENTER_TOLERANCE_EMU = 36000
"""A tenth of a centimetre: a shape the author centred sits this close to the
middle of the slide once the centimetres it was placed at are stored as EMUs."""
ASPECT_TOLERANCE = 0.03

PARTS = ("slide", "layout", "master")
TITLE_NAMES = {"title": ("标题", "title"), "subtitle": ("副标题", "subtitle")}
"""What a text box calls itself when it is the slide's title or subtitle. A
deck laid out by hand carries no title placeholder, so the name is all that
says which text box the audience reads as the title."""
OBJECT_KINDS = ("sp", "pic", "graphicFrame", "cxnSp", "grpSp")
SHADOW_EFFECTS = ("outerShdw", "innerShdw", "prstShdw")
BULLET_ELEMENTS = ("buNone", "buChar", "buAutoNum", "buBlip")
DRAWN_BULLET_ELEMENTS = ("buChar", "buAutoNum", "buBlip")
"""The bullets a paragraph draws: a character, a number, or a picture."""
CENTER_AXES = ("horizontal", "vertical", "both")
ASPECT_RATIOS = {"4:3": 4 / 3, "16:9": 16 / 9, "16:10": 16 / 10}
HYPERLINK_COLORS = {"unvisited": "hlink", "visited": "folHlink"}
GEOMETRY_NAMES = {
    "rect": ("Rectangle", "矩形"),
    "roundRect": ("Rectangle: Rounded Corners", "Rounded Rectangle", "Round Rectangle", "矩形: 圆角", "圆角矩形"),
    "round2DiagRect": (
        "Rectangle: Diagonal Corners Rounded", "Round Diagonal Corner Rectangle",
        "Round 2 Diagonal Rectangle", "矩形: 对角圆角", "对角圆角矩形",
    ),
    "snip1Rect": ("Rectangle: Single Corner Snipped", "Snip Single Corner Rectangle", "矩形: 剪去单角", "剪去单角的矩形"),
    "foldedCorner": ("Rectangle: Folded Corner", "Folded Corner", "矩形: 折角", "折角形"),
    "bevel": ("Rectangle: Beveled", "Bevel", "矩形: 棱台", "棱台"),
    "ellipse": ("Oval", "Circle", "椭圆", "圆形"),
    "triangle": ("Isosceles Triangle", "Triangle", "等腰三角形", "三角形"),
    "rtTriangle": ("Right Triangle", "直角三角形"),
    "parallelogram": ("Parallelogram", "平行四边形"),
    "trapezoid": ("Trapezoid", "梯形"),
    "diamond": ("Diamond", "菱形"),
    "pentagon": ("Regular Pentagon", "正五边形"),
    "hexagon": ("Hexagon", "六边形"),
    "octagon": ("Octagon", "八边形"),
    "plus": ("Cross", "十字形"),
    "can": ("Cylinder", "Can", "圆柱体", "圆柱形"),
    "cube": ("Cube", "立方体"),
    "donut": ("Circle: Hollow", "Donut", "圆: 空心", "同心圆"),
    "smileyFace": ("Smiley Face", "笑脸"),
    "heart": ("Heart", "心形"),
    "lightningBolt": ("Lightning Bolt", "闪电形"),
    "sun": ("Sun", "太阳形"),
    "moon": ("Moon", "新月形"),
    "cloud": ("Cloud", "云形"),
    "star4": ("Star: 4 Points", "4-Point Star", "星形: 四角", "十字星"),
    "star5": ("Star: 5 Points", "5-Point Star", "星形: 五角", "五角星"),
    "star6": ("Star: 6 Points", "6-Point Star", "星形: 六角", "六角星"),
    "rightArrow": ("Arrow: Right", "Right Arrow", "箭头: 右", "右箭头"),
    "leftArrow": ("Arrow: Left", "Left Arrow", "箭头: 左", "左箭头"),
    "upArrow": ("Arrow: Up", "Up Arrow", "箭头: 上", "上箭头"),
    "downArrow": ("Arrow: Down", "Down Arrow", "箭头: 下", "下箭头"),
    "leftRightArrow": ("Arrow: Left-Right", "Left-Right Arrow", "箭头: 左右", "左右箭头"),
    "upDownArrow": ("Arrow: Up-Down", "Up-Down Arrow", "箭头: 上下", "上下箭头"),
    "homePlate": ("Arrow: Pentagon", "箭头: 五边形"),
    "chevron": ("Arrow: Chevron", "Chevron", "箭头: V 形", "燕尾形"),
    "wedgeRectCallout": ("Speech Bubble: Rectangle", "Rectangular Callout", "对话气泡: 矩形", "矩形标注"),
    "wedgeRoundRectCallout": (
        "Speech Bubble: Rectangle with Corners Rounded", "Rounded Rectangular Callout",
        "对话气泡: 圆角矩形", "圆角矩形标注",
    ),
    "wedgeEllipseCallout": ("Speech Bubble: Oval", "Oval Callout", "对话气泡: 椭圆", "椭圆形标注"),
    "cloudCallout": ("Thought Bubble: Cloud", "Cloud Callout", "思想气泡: 云", "云形标注"),
    "flowChartProcess": ("Flowchart: Process", "流程图: 过程"),
    "flowChartAlternateProcess": ("Flowchart: Alternate Process", "流程图: 可选过程"),
    "flowChartDecision": ("Flowchart: Decision", "流程图: 决策"),
    "flowChartTerminator": ("Flowchart: Terminator", "流程图: 终止"),
    "flowChartInputOutput": ("Flowchart: Data", "流程图: 数据"),
    "flowChartDocument": ("Flowchart: Document", "流程图: 文档"),
    "flowChartConnector": ("Flowchart: Connector", "流程图: 接点"),
    "line": ("Line", "直线"),
    "straightConnector1": ("Straight Arrow Connector", "直线箭头连接符"),
}
"""The names the Insert > Shapes gallery of English and Chinese PowerPoint
shows for the common presets, current and older wording, with the preset each
stands for. A task names a shape the way the ribbon labels it; a name the
gallery gives some other preset is spelled as DrawingML spells that preset."""


def geometry_spelling(value: object) -> str:
    """One spelling of a shape name, with case, spacing and punctuation folded."""
    return re.sub(r"[\W_]+", "", norm_key(value))


GEOMETRY_ALIASES = {
    **{
        geometry_spelling(name): preset.casefold()
        for preset, names in GEOMETRY_NAMES.items()
        for name in names
    },
    "round2diagonalrectangle": "round2diagrect",
}
"""The DrawingML preset each folded spelling of a shape name stands for: the
ribbon's names, and the native scorer's own words the older rules used."""
MONTH_NAME = (
    r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?"
    r"|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?"
)
YEAR_FIRST_DATE = (
    r"\d+\s*年\s*\d+\s*月\s*\d+\s*日"
    r"|(?<!\d)\d{4}\s*[-/.]\s*\d{1,2}\s*[-/.]\s*\d{1,2}(?!\d)"
)
YEAR_FIRST_DATE_PATTERN = re.compile(YEAR_FIRST_DATE)
"""A date written year, month, day: with the Chinese units, or in figures
with separators (``2026-09-28``, ``2026/9/28``, ``2026. 9. 28``)."""
DATE_PATTERN = re.compile(
    YEAR_FIRST_DATE
    + r"|\b\d{1,2}\s*[-/.]\s*\d{1,2}\s*[-/.]\s*\d{4}\b"
    rf"|\b{MONTH_NAME}\s+\d{{1,2}}(?:st|nd|rd|th)?,?\s+\d{{4}}\b"
    rf"|\b\d{{1,2}}(?:st|nd|rd|th)?\s+{MONTH_NAME},?\s+\d{{4}}\b"
    rf"|\b\d{{1,2}}-{MONTH_NAME}-\d{{2,4}}\b",
    re.IGNORECASE,
)
"""A calendar date in any order a slide may spell it: year first, day and
month first as the en-US and European date fields print it (``9/28/2026``),
or with the month written out (``September 28, 2026``, ``28 September 2026``,
``28-Sep-26``)."""
DATE_FIELDS = frozenset(
    {
        "datetime", "datetimefigureout",
        "datetime1", "datetime2", "datetime3", "datetime4", "datetime5",
        "datetime8", "datetime9",
    }
)
"""The ``a:fld@type`` values that print a day, month and year. PowerPoint's
Header and Footer dialog inserts one of these for "Date and time, update
automatically", and the application fills in the day the deck is opened, so
the field shows a date whatever text it last cached. ``datetime6`` and
``datetime7`` print only a month and year, and ``datetime10`` to
``datetime13`` only a time."""
YEAR_FIRST_LANGUAGES = frozenset({"zh", "ja", "ko"})
"""The languages, by their primary subtag, that write every full date year
first: a date field in one of them prints ``2026/9/28`` or ``2026年9月28日``
whichever of its formats it is, where an en-US one prints ``9/28/2026``."""
DATE_ORDERS = ("year_month_day", "any")
"""The orders ``ppt_slide_shows_date`` may ask a date to be written in."""
PPT_DATE_UPDATES = ("automatic", "fixed", "any")
"""Whether ``ppt_slide_shows_date`` asks for a date that updates itself, one
that stays as typed, or either."""


# ---------------------------------------------------------------------------
# Parameters
# ---------------------------------------------------------------------------


def boolean_value(value: str | None) -> bool | None:
    """One ``xsd:boolean`` attribute's value, or None when nothing states it.

    A stated value is read as Office and LibreOffice both read it
    (:func:`xsd_boolean_value`), so a spelling the two may read differently
    raises :class:`~.ooxml.UnreadableValue` and fails the rule and its negation.
    """
    return None if value is None else xsd_boolean_value(value)


def geometry_key(value: object) -> str:
    """The DrawingML preset one spelling of a geometry name stands for (:func:`ppt_preset_key`)."""
    key = geometry_spelling(value)
    return ppt_preset_key(GEOMETRY_ALIASES.get(key, key))


INHERITED_PARTS = {"sld": "slideLayout", "sldLayout": "slideMaster"}
"""The part a slide or a layout takes what its placeholders leave unstated from."""


def inherited_part_path(doc: OpenXmlPackage, part_path: str) -> str:
    """The layout a slide applies, or the master a layout does; "" for a master."""
    root = doc.xml(part_path) if part_path else None
    relationship = INHERITED_PARTS.get(local_name(root.tag)) if root is not None else None
    return ppt_related_part_path(doc, part_path, relationship) if relationship else ""


def object_geometry(doc: OpenXmlPackage, part_path: str, shape: ET.Element) -> str:
    """The DrawingML preset an object is drawn as, or "" when it is drawn as none.

    Only the object's own ``p:spPr`` is read: a group draws no outline of its
    own, and the presets inside it are its members'. A placeholder whose
    properties state no geometry is drawn as the same placeholder on its
    layout and then its master is, and as a rectangle when none of them
    states one; a custom geometry is no preset. The straight-line presets
    are one (:func:`ppt_preset_key`): LibreOffice saves PowerPoint's ``line``
    as ``straightConnector1``.
    """
    kind, index = ppt_placeholder(shape) if local_name(shape.tag) != "grpSp" else ("", "")
    source: ET.Element | None = shape
    while True:
        if source is not None:
            properties = first_child(source, "spPr", ns=PRESENTATIONML_NS)
            preset = first_child(properties, "prstGeom", ns=DRAWINGML_NS)
            if preset is not None:
                return ppt_preset_key(norm_key(unqualified_attr(preset, "prst", "")))
            if not kind or first_child(properties, "custGeom", ns=DRAWINGML_NS) is not None:
                return ""
        part_path = inherited_part_path(doc, part_path)
        if not part_path:
            return "rect"
        source = ppt_placeholder_shape(doc, part_path, kind, index)


def object_alt_text(shape: ET.Element) -> str:
    """The alternative text an object records for a reader who cannot see it."""
    properties = first_descendant(shape, "cNvPr")
    return " ".join(
        value
        for name in ("descr", "title")
        if (value := unqualified_attr(properties, name, ""))
    )


# ---------------------------------------------------------------------------
# Selection
#
# One selector per rule family rather than one that reads every key, so a
# rule accepts exactly the parameters its contract declares.
#
# A selector finding its object by the text it shows or the label it answers
# to takes any object that answers, so a copy the submission adds -- the
# phrase again in a 1 pt run, a box saying the label tucked in a corner --
# would answer in place of the object the task is about, and making the
# original stop answering while it looks the same -- renamed, a letter
# swapped for a look-alike -- would leave the copy the only one that does.
# Where more places or objects stand for it in the submission than did on the
# seed's slides now at the addressed positions, the seed's ones kept counted
# however they were edited, which one the task means is not settled and the
# selector selects nothing (:func:`phrase_outgrows_seed`,
# :func:`label_outgrows_seed`).
# ---------------------------------------------------------------------------


def guarded_slide_indices(
    package: OpenXmlPackage,
    doc: OpenXmlPackage,
    slide: object,
    slides: Iterable[int] | None = None,
) -> list[int]:
    """The slides a seed guard reads in one package: the submission's, or the seed's they are.

    ``doc`` is the submission and ``slides`` the slides of it the rule
    reads, by default the ones ``slide`` addresses
    (:func:`~.ppt_dom.ppt_slide_indices`), weighed together with the places
    the seed's slide at ``slide`` now sits (:func:`~.ppt_dom.ppt_guard_slides`):
    a slide put in front of it that answers the rule at its position stands
    beside it, so a copy is weighed against what that slide showed before
    the task. A rule naming no slide speaks about the whole deck, and so
    does the seed: every slide of it is read.
    """
    return ppt_guard_slides(package, doc, slide, slides)


def shown_box_texts(doc: OpenXmlPackage, slide: int) -> list[str | TextSegments]:
    """What each text box one slide draws says (:func:`shown_text_boxes`), the way the phrase selectors read it,
    as its runs with whether anyone sees them (:func:`box_text_segments`)."""
    return [box_text_segments(doc, slide, shape) for shape in shown_text_boxes(doc, slide)]


UNSEEN_TEXT_SIZE = 200
"""Letters set under 2 pt, in hundredths of a point (``a:rPr@sz``), are specks nobody reads."""

UNSEEN_TEXT_CONTRAST = 24
"""How close, on every channel 0-255, letters may come to the colour they are drawn over before
they vanish into it: white or near-white type on a white slide."""


def run_letters_shown(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    backdrop: tuple[int, int, int] | None,
) -> bool:
    """Whether anyone sees the letters one run draws.

    Letters under 2 pt (:data:`UNSEEN_TEXT_SIZE`) are specks; letters given no
    fill, or a colour let wholly through, draw nothing; and letters painted
    in the colour they are drawn over (:data:`UNSEEN_TEXT_CONTRAST`) vanish
    into it -- white type on a white slide or a white box -- unless an
    outline of another colour, a highlight or an effect shows them.
    ``backdrop`` is that colour (:func:`~.ppt_dom.ppt_backdrop_rgb`): None,
    a picture or a gradient behind the text, leaves its letters seen. A
    dark slide makes white letters seen. A link's letters are painted in
    the theme's hyperlink colour (:func:`run_fill_colors`).
    """
    holders = ppt_run_properties(doc, slide, shape, paragraph, run)
    size = dml_text_font_size_value(ppt_resolved_attr(holders, "sz") or DEFAULT_TEXT_SIZE)
    if size is not None and size < UNSEEN_TEXT_SIZE:
        return False
    if link_letter_color(run) is None:
        fill = stated_fill(holders)
        if fill is not None and (
            local_name(fill.tag) == "noFill" or max(ppt_fill_opacities(fill), default=100.0) <= 0
        ):
            return False
    if backdrop is None or any(first_child(holder, "highlight", ns=DRAWINGML_NS) is not None for holder in holders):
        return True
    effects = next((found for holder in holders if (found := first_child(holder, "effectLst", ns=DRAWINGML_NS)) is not None), None)
    if effects is not None and any(ppt_effect_shows(effect) for effect in effects):
        return True
    painted = {
        element: [rgb for value in run_fill_colors(doc, slide, shape, paragraph, run, element) if (rgb := _hex_rgb(value))]
        for element in ("fill", "ln")
    }
    if not painted["fill"]:
        return True
    return not all(ppt_rgb_close(rgb, backdrop, UNSEEN_TEXT_CONTRAST) for rgb in painted["fill"] + painted["ln"])


def box_text_segments(doc: OpenXmlPackage, slide: int, shape: ET.Element) -> str | TextSegments:
    """What a text box says, as the phrase guards weigh it: each run's text with whether anyone sees it.

    A run (or field) is drawn unless its letters vanish (:func:`run_letters_shown`),
    so a 1 pt or white-on-white letter slipped into a heading is seen
    through, and a copy set in such type is a place that draws nothing
    (:func:`~..rules_common.phrase_places_outgrow_seed`). Should the runs not
    make up the text the selector reads (:func:`~.ppt_dom.ppt_shape_text`) --
    text held where no run draws it -- the box is read as that text whole.
    """
    said = ppt_shape_text(shape)
    backdrop = ppt_backdrop_rgb(doc, slide, shape)
    segments: list[tuple[str, bool]] = []
    for paragraph in child_elements(first_child(shape, "txBody", ns=PRESENTATIONML_NS), "p", ns=DRAWINGML_NS):
        for piece in child_elements(paragraph):
            if not piece.tag.startswith(f"{{{DRAWINGML_NS}}}"):
                continue
            if local_name(piece.tag) in RENDERED_RUNS:
                segments.append(
                    (
                        text_of_xml(first_child(piece, "t", ns=DRAWINGML_NS)),
                        run_letters_shown(doc, slide, shape, paragraph, piece, backdrop),
                    )
                )
            elif local_name(piece.tag) == "br":
                segments.append(("\n", True))
        segments.append(("\n", True))
    if norm_key("".join(text for text, _drawn in segments)) != norm_key(said):
        return said
    return segments


def phrase_outgrows_seed(
    doc: OpenXmlPackage,
    text: object,
    slide: object,
    read: Callable[[OpenXmlPackage, int], Iterable[str | TextSegments]] = shown_box_texts,
) -> bool:
    """Whether the slides a rule reads show its phrase in more places than the seed's did.

    ``read`` gives the texts one slide of a package shows, the way the
    selector reads them -- one per text box by default, as its runs with
    whether anyone sees them (:func:`box_text_segments`) -- and the slides
    are the submission's the rule reads, with the places the seed's slide
    there now sits, and the seed's slides they are
    (:func:`guarded_slide_indices`). A text of the seed's that an
    edit made stop showing the phrase while it looks the same counts as well
    (:func:`~..rules_common.phrase_places_outgrow_seed`). A rule naming no
    phrase speaks about everything the slides show and selects nothing by it.
    """
    return phrase_places_outgrow_seed(
        doc,
        text,
        lambda package: [
            said for index in guarded_slide_indices(package, doc, slide) for said in read(package, index)
        ],
    )


def seen_ppt_object(
    doc: OpenXmlPackage,
    part_path: str,
    shape: ET.Element,
    parents: dict[ET.Element, ET.Element],
    level: int,
) -> SeenObject:
    """What one object of a part shows, for telling a seed object kept from a copy
    (:class:`~..rules_common.SeenObject`): how closely it answers (``level``), its kind, the
    rectangle it is drawn in, the words it draws (:func:`~.ppt_dom.ppt_drawn_words`: not its name, alternative
    text or anything else nobody sees) and the images it draws (:func:`~.ppt_dom.ppt_object_media`)."""
    return SeenObject(
        level,
        local_name(shape.tag),
        ppt_part_drawn_rectangle(doc, part_path, shape, parents),
        ppt_drawn_words(doc, part_path, shape),
        ppt_object_media(doc, part_path, shape),
    )


def rule_part_paths(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    slides: list[int] | None = None,
) -> list[str]:
    """The slide, layout, or master parts a content rule reads.

    ``part`` says whether the text belongs to the addressed slides, to the
    layouts they apply, or to the masters behind those layouts: a header a
    task speaks about is often shared by the layout rather than repeated on
    every slide. ``slides`` are the slides read in place of the ones the
    rule addresses.
    """
    part = str(rule.params.get("part", "slide"))
    if part not in PARTS:
        return []
    paths: list[str] = []
    for index in ppt_slide_indices(doc, rule.params.get("slide")) if slides is None else slides:
        if part == "slide":
            path = doc.ppt_slide_path(index) or ""
        elif part == "layout":
            path = ppt_layout_path(doc, index)
        else:
            path = ppt_related_part_path(doc, ppt_layout_path(doc, index), "slideMaster")
        if path and path not in paths:
            paths.append(path)
    return paths


def rule_text_boxes(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    slides: list[int] | None = None,
) -> list[ET.Element]:
    """The text boxes the parts a content rule reads draw (:func:`rule_part_paths`, :func:`part_text_boxes`)."""
    return [shape for path in rule_part_paths(doc, rule, slides) for shape in part_text_boxes(doc, path)]


def selected_shapes(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[tuple[int, ET.Element]]:
    """The slide and each text box showing the text a rule names.

    Only the text boxes the slide draws are read (:func:`shown_text_boxes`).
    More boxes showing the text than the seed had select none
    (:func:`phrase_outgrows_seed`).
    """
    slide, text = rule.params.get("slide"), rule.params.get("text")
    if phrase_outgrows_seed(doc, text, slide):
        return []
    return text_boxes_saying(doc, slide, text)


def text_boxes_saying(doc: OpenXmlPackage, slide: object, text: object) -> list[tuple[int, ET.Element]]:
    """The slide and each text box on the addressed slides whose text holds a phrase; every box without one."""
    wanted = norm_key(text)
    return [
        (index, shape)
        for index in ppt_slide_indices(doc, slide)
        for shape in shown_text_boxes(doc, index)
        if not wanted or wanted in norm_key(ppt_shape_text(shape))
    ]


def shown_text_boxes(doc: OpenXmlPackage, slide: int) -> list[ET.Element]:
    """The text boxes one slide draws, groups' members included (:func:`part_text_boxes`)."""
    return part_text_boxes(doc, doc.ppt_slide_path(slide) or "")


def part_text_boxes(doc: OpenXmlPackage, part_path: str) -> list[ET.Element]:
    """The text boxes a slide, layout or master part draws, groups' members included.

    These are the shapes among :func:`ppt_shown_objects`: not one hidden in
    the Selection Pane, in an ``mc:AlternateContent`` branch PowerPoint
    passes over, or lying wholly off the slide.
    """
    return [shape for shape in ppt_shown_objects(doc, part_path)[0] if local_name(shape.tag) == "sp"]


def objects_answer(states: list[object], expected: object, everywhere: object) -> bool:
    """Whether the states of the selected objects answer a rule.

    ``everywhere`` is the state that has to hold for every selected object
    when it is the one asked for: the state an object is in when nothing sets
    it, or the negation of the one a rule sets. One object left otherwise
    still shows it, so a rule and its negation are never both true of one
    slide. Any other state holds when one selected object is in it. Nothing
    selected answers nothing.
    """
    if not states:
        return False
    if expected == everywhere:
        return all(state == everywhere for state in states)
    return any(state == expected for state in states)


def encloses(outer: ET.Element, inner: ET.Element, parents: dict[ET.Element, ET.Element]) -> bool:
    """Whether ``outer`` is a group ``inner`` is drawn inside."""
    ancestor = parents.get(inner)
    while ancestor is not None:
        if ancestor is outer:
            return True
        ancestor = parents.get(ancestor)
    return False


def answering_objects(
    doc: OpenXmlPackage,
    part_path: str,
    descriptor: object,
    *,
    closest: bool = True,
) -> tuple[list[ET.Element], dict[ET.Element, ET.Element]]:
    """The objects a part draws that answer to a label, and the part's parent index.

    The members of groups are candidates as much as the objects the tree
    places directly (:func:`ppt_shown_objects`), and where both a group and
    an object inside it answer, the object is the one meant, because it is
    what shows the text or carries the name. An object whose text, name or
    alternative text *is* the label is the one meant over one that only says
    it, so "Arrow" means the object named "Arrow", not "Arrow 2" beside it
    (:func:`ppt_shape_answer_level`; a group answers by its name alone, as
    :func:`ppt_object_answers_to` reads it); ``closest`` false keeps every
    object answering at all. Without a descriptor every drawn object answers.
    """
    shapes, parents = ppt_shown_objects(doc, part_path)
    if not descriptor:
        return shapes, parents
    levels = {
        shape: ppt_shape_answer_level(shape, descriptor, named_only=local_name(shape.tag) == "grpSp")
        for shape in shapes
    }
    best = max(levels.values(), default=0)
    found = [shape for shape in shapes if levels[shape] and (not closest or levels[shape] == best)]
    return [
        shape
        for shape in found
        if not any(other is not shape and encloses(shape, other, parents) for other in found)
    ], parents


def label_outgrows_seed(doc: OpenXmlPackage, rule: RuleDefinition, descriptor: object) -> bool:
    """Whether more objects stand for the one a label names on the parts a rule reads than did in the seed.

    Every object the parts draw is weighed (:func:`~..rules_common.objects_outgrow_seed`):
    one answering the label as closely as the seed's object did
    (:func:`answering_objects`) counts -- a copy saying the label exactly,
    which would be preferred over an original saying it inside more,
    included -- and so does one that can be the seed's object kept: of its
    kind, and drawing its image, saying what it said or drawn where it was
    (:func:`seen_ppt_object`), so renaming the original, which nobody sees,
    leaves it counted beside a copy carrying its name. An object answering
    less closely, which is never picked in the seed object's place, counts
    only as such a keeper. The seed's parts are the ones its slides now at
    the addressed positions read (:func:`guarded_slide_indices`).
    """
    if not norm_key(descriptor):
        return False

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        slides = guarded_slide_indices(package, doc, rule.params.get("slide"))
        seen = []
        for path in rule_part_paths(package, rule, slides):
            shapes, parents = ppt_shown_objects(package, path)
            answering = set(answering_objects(package, path, descriptor, closest=False)[0])
            seen.extend(
                seen_ppt_object(
                    package,
                    path,
                    shape,
                    parents,
                    ppt_shape_answer_level(shape, descriptor, named_only=local_name(shape.tag) == "grpSp")
                    if shape in answering
                    else 0,
                )
                for shape in shapes
            )
        return seen

    return objects_outgrow_seed(doc, objects)


def drawn_objects(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[tuple[ET.Element, tuple[int, int, int, int]]]:
    """Yield each object answering to a rule's text, with the rectangle it is drawn in.

    More objects answering than the seed had select none (:func:`label_outgrows_seed`).
    """
    if label_outgrows_seed(doc, rule, rule.params.get("text")):
        return
    for index in ppt_slide_indices(doc, rule.params.get("slide")):
        shapes, parents = answering_objects(
            doc, doc.ppt_slide_path(index) or "", rule.params.get("text")
        )
        for shape in shapes:
            rectangle = ppt_drawn_rectangle(doc, index, shape, parents)
            if rectangle is not None:
                yield shape, rectangle


def selected_objects(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    paths: list[str],
) -> Iterator[tuple[str, ET.Element]]:
    """Yield each part and object on it answering to the text a rule names.

    The caller decides which parts to look in, so a rule accepts a ``part``
    only where its contract offers one. See :func:`answering_objects`; more
    objects answering than the seed had select none (:func:`label_outgrows_seed`).
    """
    if label_outgrows_seed(doc, rule, rule.params.get("text")):
        return
    for path in paths:
        for shape in answering_objects(doc, path, rule.params.get("text"))[0]:
            yield path, shape


FoundParagraph = tuple[int, ET.Element, ET.Element]
"""A paragraph as the paragraph rules read it: its slide, text box, and itself."""


def selected_paragraph_groups(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[list[FoundParagraph]]:
    """The paragraphs showing each place a rule's text is shown, one list per place.

    A place is the consecutive paragraphs of one text box whose joined text
    holds the phrase, each showing some of it, and no other. LibreOffice
    opens a line feed typed inside one ``a:t`` as a paragraph break, so a
    phrase a seed shows in one paragraph spans two once LibreOffice has
    saved it, and the two answer for it together. Without ``text`` the rule
    speaks about every paragraph of a slide, so each slide's paragraphs form
    one list. A paragraph showing no text -- the empty line a text box ends
    with -- shows no layout and is never selected. Only the text boxes the
    slide draws are read (:func:`shown_text_boxes`), and more places than the
    seed showed the text in select none (:func:`phrase_outgrows_seed`).
    """
    slide, text = rule.params.get("slide"), rule.params.get("text")
    if phrase_outgrows_seed(doc, text, slide):
        return []
    return phrase_paragraph_places(doc, slide, text)


def phrase_paragraph_places(doc: OpenXmlPackage, slide: object, text: object) -> list[list[FoundParagraph]]:
    """The paragraphs showing each place the slides show a text, whatever the seed showed (:func:`selected_paragraph_groups`)."""
    wanted = norm_key(text)
    groups: list[list[FoundParagraph]] = []
    for index in ppt_slide_indices(doc, slide):
        everything: list[FoundParagraph] = []
        for shape in shown_text_boxes(doc, index):
            shown = [
                (paragraph, key)
                for paragraph in descendants(shape, "p")
                if (key := norm_key(text_of_xml(paragraph)))
            ]
            if not wanted:
                everything.extend((index, shape, paragraph) for paragraph, _key in shown)
                continue
            groups.extend(
                [(index, shape, paragraph) for paragraph, _key in shown[first : last + 1]]
                for first, last in phrase_paragraph_spans([key for _paragraph, key in shown], wanted)
            )
        if everything:
            groups.append(everything)
    return groups


def phrase_paragraph_spans(keys: list[str], wanted: str) -> list[tuple[int, int]]:
    """The first and last paragraph of each place a phrase runs through.

    ``keys`` are the folded texts of a text box's paragraphs, in order and
    none of them empty, read as one text; ``wanted`` is folded already. A
    place starts in the paragraph holding its first character and ends in
    the one holding its last (:func:`selected_paragraph_groups`).
    """
    ends: list[int] = []
    for key in keys:
        ends.append((ends[-1] if ends else 0) + len(key))
    said = "".join(keys)
    spans = []
    start = said.find(wanted) if wanted else -1
    while start >= 0:
        end = start + len(wanted)
        spans.append(
            (
                next(order for order, last in enumerate(ends) if last > start),
                next(order for order, last in enumerate(ends) if last >= end),
            )
        )
        start = said.find(wanted, start + 1)
    return spans


def paragraphs_answer(
    groups: list[list[FoundParagraph]],
    answers: Callable[[int, ET.Element, ET.Element], bool],
) -> bool:
    """Whether every paragraph of some place a rule's text is shown answers.

    ``groups`` are :func:`selected_paragraph_groups`; ``answers`` judges one
    paragraph. A phrase is laid out as asked when each paragraph drawing it
    is, and a slide when each of its paragraphs is. Nothing selected answers
    nothing.
    """
    return any(group and all(answers(*found) for found in group) for group in groups)


FoundRun = tuple[int, ET.Element, ET.Element, ET.Element]
"""A run as the text rules read it: its slide, text box, paragraph, and itself."""

FoundSpan = tuple[int, ET.Element, ET.Element, ET.Element, int, int]
"""A run as the typeface rules read it (:data:`FoundRun`), with the start and
end of the stretch of its folded text that draws the phrase."""


def phrase_run_groups(
    doc: OpenXmlPackage,
    slide: object,
    text: object,
) -> list[list[FoundRun]]:
    """The runs rendering each place the slides show a text, one list per place.

    A phrase the author typed once may be split across runs, and a task may
    name only part of what one run says, so a place the text box shows the
    phrase is answered by the runs that draw it and by no other: a run
    elsewhere in the box that happens to say a fragment of the phrase draws
    none of it. Without ``text`` the rule speaks about all of a slide's text,
    so each slide's runs form one list.

    Only the text boxes the slides draw are read (:func:`shown_text_boxes`),
    and where the slides show the phrase in more places than the seed did,
    no place answers (:func:`phrase_outgrows_seed`): formatting a copy the
    submission added leaves the text the task is about as it was.
    """
    return [[found[:4] for found in group] for group in phrase_span_groups(doc, slide, text)]


def phrase_span_groups(doc: OpenXmlPackage, slide: object, text: object) -> list[list[FoundSpan]]:
    """The runs rendering each place the slides show a text (:func:`phrase_run_groups`), each with the stretch drawing it."""
    if phrase_outgrows_seed(doc, text, slide):
        return []
    return phrase_run_spans(doc, slide, text)


def phrase_run_spans(doc: OpenXmlPackage, slide: object, text: object) -> list[list[FoundSpan]]:
    """The runs rendering each place the slides show a text, whatever the seed showed (:func:`phrase_span_groups`)."""
    wanted = norm_key(text)
    groups: list[list[FoundSpan]] = []
    for index in ppt_slide_indices(doc, slide):
        everything: list[FoundSpan] = []
        for shape in shown_text_boxes(doc, index):
            paragraphs = descendants(shape, "p")
            if not wanted:
                everything.extend(
                    (index, shape, paragraph, run, 0, last - first)
                    for first, last, paragraph, run in paragraph_pieces(paragraphs)[1]
                )
                continue
            groups.extend(
                [(index, shape, paragraph, run, start, end) for paragraph, run, start, end in occurrence]
                for occurrence in phrase_occurrence_spans(paragraphs, wanted)
            )
        if everything:
            groups.append(everything)
    return groups


def selected_run_groups(doc: OpenXmlPackage, rule: RuleDefinition) -> list[list[FoundRun]]:
    """The runs rendering each place a rule's text is shown; see :func:`phrase_run_groups`."""
    return phrase_run_groups(doc, rule.params.get("slide"), rule.params.get("text"))


def selected_span_groups(doc: OpenXmlPackage, rule: RuleDefinition) -> list[list[FoundSpan]]:
    """The runs rendering each place a rule's text is shown, with the stretch drawing it; see :func:`phrase_span_groups`."""
    return phrase_span_groups(doc, rule.params.get("slide"), rule.params.get("text"))


def selected_runs(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[FoundRun]:
    """Yield the slide, text box, paragraph, and each run rendering the text.

    See :func:`runs_showing`.
    """
    yield from runs_showing(doc, rule.params.get("slide"), rule.params.get("text"))


def shown_throughout(
    groups: list[list[FoundRun]],
    renders: Callable[[int, ET.Element, ET.Element, ET.Element], bool],
) -> bool:
    """Whether some place the text is shown renders every one of its runs as asked.

    ``renders`` answers for one run. Formatting one letter or one word of a
    phrase does not format the phrase, so every run drawing it has to answer.
    """
    return any(group and all(renders(*found) for found in group) for group in groups)


def states_answer(groups: list[list[object]], expected: object, neutral: object) -> bool:
    """Whether the states the runs rendering a text are in answer a rule.

    ``groups`` holds one state per run, one list per place the text is shown.
    Asking for the neutral state -- not bold, no underline -- has to hold for
    every run anywhere the text is shown, because one run left formatted
    still shows. Asking for any other state has to hold for every run of one
    place, because formatting one letter of a phrase does not format it.
    """
    if not any(groups):
        return False
    if expected == neutral:
        return all(state == neutral for group in groups for state in group)
    return any(group and all(state == expected for state in group) for group in groups)


# ---------------------------------------------------------------------------
# What the deck says
# ---------------------------------------------------------------------------


def check_ppt_shape_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check what the text boxes of a slide, layout, or master say.

    ``shape_name`` selects by recorded name or alternative text, a shape
    named exactly that winning over one whose longer name carries it, and
    offers alternatives separated by ``|`` when no shape carries it whole
    (:func:`ppt_shapes_answering`); more text boxes standing for the seed's
    shape than the seed had -- answering to the name as closely as it did,
    or being it kept, renamed or not (:func:`seen_ppt_object`) -- select none
    (:func:`~..rules_common.objects_outgrow_seed`).
    Text being absent from an addressed slide needs the seed: deleting the
    slide moves the next one into its position, so the submission's slide
    at that position is read, and the seed's slide there wherever it now
    sits (:func:`ppt_seed_guarded_slides`). Text absent from the whole deck's
    slides needs it too, since deleting the slides showing it takes it away
    with everything else: every seed slide is followed to wherever it sits,
    and one the submission no longer carries has to have shown none of the
    text in the boxes the rule reads. A layout or master stays whatever
    slides are deleted, and is read as it is. A named shape has to still be drawn,
    since deleting it removes no text from it.
    """
    wanted = ppt_text_keys(rule, "expected_texts")
    relation = str(rule.params.get("relation", "contains_any"))
    if not wanted or relation not in TEXT_RELATIONS:
        return False
    slide = rule.params.get("slide")
    name = str(rule.params.get("shape_name") or "")
    labels = [name, *ppt_alternatives(name)] if name else []

    def selected(package: OpenXmlPackage, slides: list[int] | None) -> list[ET.Element]:
        shapes = rule_text_boxes(package, rule, slides)
        return ppt_shapes_answering(shapes, name, named_only=True) if name else shapes

    slides = None
    if relation == "absent" and (slide is not None or str(rule.params.get("part", "slide")) == "slide"):
        slides = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: not any(
                value in norm_key(ppt_shape_text(shape)) for shape in selected(seed, [index]) for value in wanted
            ),
        )
        if not slides:
            return False
    shapes = rule_text_boxes(doc, rule, slides)
    if name:

        def boxes(package: OpenXmlPackage) -> list[SeenObject]:
            seen = []
            for path in rule_part_paths(package, rule, guarded_slide_indices(package, doc, slide, slides)):
                drawn, parents = ppt_shown_objects(package, path)
                seen.extend(
                    seen_ppt_object(
                        package,
                        path,
                        shape,
                        parents,
                        max(ppt_shape_answer_level(shape, label, named_only=True) for label in labels),
                    )
                    for shape in drawn
                    if local_name(shape.tag) == "sp"
                )
            return seen

        if objects_outgrow_seed(doc, boxes):
            return False
        shapes = selected(doc, slides)
    actuals = [norm_key(ppt_shape_text(shape)) for shape in shapes]
    if not actuals:
        return False
    if relation == "absent":
        return all(all(value not in actual for value in wanted) for actual in actuals)
    if relation == "contains_all":
        return any(all(value in actual for value in wanted) for actual in actuals)
    if relation == "equals":
        return any(actual in wanted for actual in actuals)
    return any(any(value in actual for value in wanted) for actual in actuals)


TITLE_PLACEHOLDERS = {"title": ("title", "ctrTitle"), "subtitle": ("subTitle",)}
"""The placeholders that hold a slide's title and its subtitle."""


def named_as_title(shape: ET.Element, kind: str) -> bool:
    """Whether a text box's name says it is the title or the subtitle.

    A name that says subtitle never answers for the title. A placeholder of
    another kind -- a body or content box, say -- is never the title or
    subtitle whatever its name reads, so a card's "title" label dropped into a
    content placeholder does not stand in for the slide's own title; only a box
    filling no placeholder, laid out by hand, is read by its name.
    """
    placeholder = ppt_placeholder(shape)[0]
    if placeholder and placeholder not in TITLE_PLACEHOLDERS["title"] + TITLE_PLACEHOLDERS["subtitle"]:
        return False
    name = norm_key(ppt_shape_labels(shape)[0])
    subtitle = any(token in name for token in TITLE_NAMES["subtitle"])
    if kind == "subtitle":
        return subtitle
    return not subtitle and any(token in name for token in TITLE_NAMES["title"])


def title_shapes(shapes: list[ET.Element], kind: str) -> list[ET.Element]:
    """The shapes presenting a slide's title or subtitle.

    A deck built from a template puts the title in a placeholder; one laid out
    by hand says so in the text box's name instead, and both are the title the
    audience reads. A name answers only on a slide with no such placeholder:
    where the placeholder is there, it is the title, and a box named "title
    note" beside it that says something else is not.
    """
    placeholders = [
        shape for shape in shapes if ppt_placeholder(shape)[0] in TITLE_PLACEHOLDERS[kind]
    ]
    return placeholders or [shape for shape in shapes if named_as_title(shape, kind)]


def check_ppt_title_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a slide's title or subtitle says."""
    kind = str(rule.params.get("title_kind", "title"))
    expected = norm_key(rule.params.get("expected_text"))
    relation = str(rule.params.get("relation", "contains"))
    if kind not in TITLE_NAMES or not expected or relation not in ("contains", "equals"):
        return False
    for index in ppt_slide_indices(doc, rule.params.get("slide")):
        for shape in title_shapes(shown_text_boxes(doc, index), kind):
            actual = norm_key(ppt_shape_text(shape))
            if actual == expected if relation == "equals" else expected in actual:
                return True
    return False


def check_ppt_slide_text_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how many slides show a phrase.

    A slide shows the phrase when one object on it does (:func:`slide_shows`).
    A count no slide showing it meets -- none, or at most some -- is met by
    deleting the slides that show it too, so it needs the seed: every seed
    slide is followed to wherever it sits, and one the submission no longer
    carries has to have shown none of the phrase on objects of its own
    (:func:`slide_own_shows`; the layout's and master's are read on the
    slides still using them) (:func:`ppt_seed_guarded_slides`).
    """
    wanted = norm_key(rule.params.get("expected_text"))
    if not wanted:
        return False
    if ppt_rule_count_matches(0, rule) and not ppt_seed_guarded_slides(
        doc,
        context,
        None,
        ppt_slide_indices,
        dropped_ok=lambda seed, index: not slide_own_shows(seed, index, wanted),
    ):
        return False
    return ppt_rule_count_matches(
        sum(1 for index in range(1, doc.ppt_slide_count() + 1) if slide_shows(doc, index, wanted)),
        rule,
    )


def slide_shows(doc: OpenXmlPackage, slide: int, wanted: str) -> bool:
    """Whether one object the slide draws shows a folded phrase.

    Each object is read on its own (:meth:`OpenXmlPackage.ppt_slide_shape_texts`):
    folding drops the whitespace between them, so reading the slide as one
    text would let the end of one box and the start of the next make a
    phrase neither shows.
    """
    return any(wanted in norm_key(text) for text in doc.ppt_slide_shape_texts(slide))


def slide_own_shows(doc: OpenXmlPackage, slide: int, wanted: str) -> bool:
    """Whether one object of the slide's own -- not its layout's or master's -- shows a folded phrase.

    Its text boxes and table cells (:func:`ppt_drawn_text_frames`), and its
    SmartArt graphics' shapes and charts' titles, are each read on their own.
    """
    path = doc.ppt_slide_path(slide) or ""
    if any(wanted in norm_key(text_of_xml(body)) for _holder, body in ppt_drawn_text_frames(doc, path)):
        return True
    shown = ppt_shown_objects(doc, path)[0]
    return any(
        wanted in norm_key(text)
        for frame in shown
        if local_name(frame.tag) == "graphicFrame"
        and unqualified_attr(first_descendant(frame, "graphicData"), "uri", "") in TEXT_GRAPHICS
        for text in doc._ppt_graphic_frame_texts(path, frame)
    )


def check_ppt_slide_shows_date(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a slide shows a calendar date, and whether it updates itself.

    The date is either written out in the slide's text or printed by a date
    field. A field shows the day the deck is opened, in a format of its own,
    so the text a date, time or slide-number field cached is not what the
    audience reads. Each paragraph is read on its own, with a line break
    between the lines it breaks into, and only in the text frames the slide
    shows (:func:`ppt_slide_text_frames`): a date in an object hidden in the
    Selection Pane is not shown, and one in a text box on the layout or the
    master is shown on every slide drawing its background graphics.

    ``date_order`` defaults to year, month, day, which a field prints in
    every format of a language that writes dates year first; ``any``
    accepts every spelling of a full date and every field printing one.

    ``update`` is the Header and Footer dialog's choice: ``automatic`` is a
    date a field prints, ``fixed`` a date written out as text on a slide that
    prints none, which stays the day it was typed, and ``any`` either. A
    slide showing a date field prints a date that updates, in whichever
    order its language writes it, so it shows no fixed date.
    """
    order = stated_choice(rule.params.get("date_order"), DATE_ORDERS, "year_month_day")
    update = stated_choice(rule.params.get("update"), PPT_DATE_UPDATES, "any")
    indices = ppt_slide_indices(doc, rule.params.get("slide"))
    if not order or not update or not indices:
        return False
    pattern = DATE_PATTERN if order == "any" else YEAR_FIRST_DATE_PATTERN

    def prints_date(field: ET.Element, kind: str) -> bool:
        if order == "any":
            return True
        language = unqualified_attr(first_child(field, "rPr", ns=DRAWINGML_NS), "lang", "")
        return language.split("-", 1)[0].casefold() in YEAR_FIRST_LANGUAGES

    for index in indices:
        printed = updating = written_date = False
        paragraphs = [
            paragraph
            for _holder, body in ppt_slide_text_frames(doc, index)
            for paragraph in descendants(body, "p")
        ]
        for paragraph in paragraphs:
            written = []
            for piece in child_elements(paragraph):
                tag = local_name(piece.tag)
                kind = norm_key(unqualified_attr(piece, "type", "")) if tag == "fld" else ""
                if kind in DATE_FIELDS:
                    updating = True
                    printed = printed or prints_date(piece, kind)
                if tag == "br":
                    written.append("\n")
                elif tag == "r" or (tag == "fld" and not kind.startswith(REFRESHED_FIELDS)):
                    written.append(text_of_xml(piece))
            if pattern.search("".join(written)) is not None:
                written_date = True
        if update == "automatic" and printed:
            return True
        if update == "fixed" and written_date and not updating:
            return True
        if update == "any" and (printed or written_date):
            return True
    return False


def check_ppt_slide_has_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a slide shows text of its own.

    The text a slide's objects show, not the images they draw, is what is read
    (:func:`ppt_slide_says_text`): the date, footer, slide-number and header
    placeholders Header and Footer switches on, and the date and slide-number
    fields the application fills in, are not text anyone typed on the slide.
    """
    indices = ppt_slide_indices(doc, rule.params.get("slide"))
    return bool(indices) and any(ppt_slide_says_text(doc, index) for index in indices)


# ---------------------------------------------------------------------------
# How the text is set
# ---------------------------------------------------------------------------


def script_typeface(
    doc: OpenXmlPackage,
    slide: int,
    placeholder_kind: str,
    holders: list[ET.Element],
    script: str,
    languages: tuple[str | None, ...] = (),
) -> str:
    """The typeface one script's text renders in, or "" when nothing names one.

    A face spelled ``+mj-ea`` or ``+mn-lt`` names a slot of the theme's font
    scheme, and is resolved by the slot it names, whatever placeholder the
    run sits in; ``languages`` pick the face the scheme lists for East Asian
    or complex-script text (:func:`ppt_resolved_typeface`). A face nothing
    states at all comes from the theme as well: the major font for a title,
    the minor font for everything else.
    """
    tag = SCRIPT_TAGS[script]
    stated = next(
        (
            face
            for holder in holders
            if (
                face := unqualified_attr(
                    first_child(holder, tag, ns=DRAWINGML_NS), "typeface", ""
                )
            )
        ),
        "",
    )
    if stated:
        return ppt_resolved_typeface(doc, ppt_slide_master_path(doc, slide), stated, languages)
    return ppt_theme_typeface(doc, slide, placeholder_kind, script, languages)


EAST_ASIAN_CHARACTERS = re.compile(
    "[\u1100-\u11ff\u2e80-\u9fff\ua960-\ua97f\uac00-\ud7ff"
    "\uf900-\ufaff\ufe30-\ufe4f\uff00-\uffef\U00020000-\U0003ffff]"
)
COMPLEX_SCRIPT_CHARACTERS = re.compile(
    "[\u0590-\u08ff\u0900-\u0dff\u0e00-\u0eff\ufb1d-\ufdff\ufe70-\ufeff]"
)
SCRIPTLESS_CHARACTERS = re.compile("[\\s\u0300-\u036f\u2000-\u2bff\u2e00-\u2e7f]")
"""The characters of no script of their own: white space, combining accents,
and the punctuation and symbol blocks from General Punctuation (curly quotes,
dashes, the ellipsis) to Miscellaneous Symbols and Arrows, and Supplemental
Punctuation. Latin-1's own punctuation, the middle dot among it, and the
digits are Latin."""
SCRIPT_ORDER = ("latin", "east_asian", "complex_script")


def character_script(character: str) -> str:
    """The script, as :data:`SCRIPT_TAGS` names it, one character is written in, "" for one of none."""
    if SCRIPTLESS_CHARACTERS.match(character):
        return ""
    if EAST_ASIAN_CHARACTERS.match(character):
        return "east_asian"
    if COMPLEX_SCRIPT_CHARACTERS.match(character):
        return "complex_script"
    return "latin"


def drawn_character_scripts(text: str) -> list[str]:
    """The script whose face draws each character of a paragraph's text.

    A run is drawn in its East Asian face for Chinese, Japanese and Korean
    characters and full-width punctuation, in its complex-script face for
    right-to-left and South-East Asian scripts, and in its Latin face for
    the rest of the letters, digits included. A character of no script of
    its own (:data:`SCRIPTLESS_CHARACTERS`) is drawn in the script of the
    text before it, and at the start of the paragraph in that of the text
    after it -- LibreOffice draws the quotes of “智慧城市” in the East Asian
    face -- and a paragraph with no letters at all reads as Latin.
    """
    own = [character_script(character) for character in text]
    current = next((script for script in own if script), "latin")
    drawn = []
    for script in own:
        current = script or current
        drawn.append(current)
    return drawn


def text_scripts(text: str) -> list[str]:
    """The scripts, as :data:`SCRIPT_TAGS` names them, whose faces draw a text read as one paragraph.

    Each visible character is drawn in the face :func:`drawn_character_scripts`
    gives it; text drawing no visible character reads as Latin.
    """
    found = {
        script
        for character, script in zip(text, drawn_character_scripts(text))
        if not character.isspace()
    }
    return [script for script in SCRIPT_ORDER if script in found] or ["latin"]


def drawn_scripts(paragraph: ET.Element, run: ET.Element, span: tuple[int, int] | None = None) -> list[str]:
    """The scripts, as :data:`SCRIPT_TAGS` names them, whose faces draw a run or a stretch of it.

    ``span`` is the start and end of the stretch of the run's folded text a
    phrase covers (:func:`phrase_occurrence_spans`); without it the whole run
    is read. Each character is drawn in the script its paragraph gives it
    (:func:`drawn_character_scripts`), so punctuation of no script of its own
    takes the script of the text beside it, in the run or out of it. A
    stretch of a run that folding does not map back to its characters
    character by character is read as the whole run.
    """
    pieces = [piece for piece in paragraph if local_name(piece.tag) in RENDERED_RUNS]
    texts = [text_of_xml(piece) for piece in pieces]
    if not any(piece is run for piece in pieces):
        return text_scripts(text_of_xml(run))
    place = next(order for order, piece in enumerate(pieces) if piece is run)
    offset = sum(len(text) for text in texts[:place])
    own = texts[place]
    scripts = drawn_character_scripts("".join(texts))[offset : offset + len(own)]
    first, last = 0, len(own)
    if span is not None:
        ends = []
        for character in own:
            ends.append((ends[-1] if ends else 0) + len(drawn_key(character)))
        if ends and ends[-1] == len(drawn_key(own)):
            start, end = span
            first = next((order for order, folded in enumerate(ends) if folded > start), len(own))
            last = next((order + 1 for order, folded in enumerate(ends) if folded >= end), len(own))
    found = {script for character, script in zip(own[first:last], scripts[first:last]) if not character.isspace()}
    return [script for script in SCRIPT_ORDER if script in found] or ["latin"]


def script_typefaces(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    script: str,
    span: tuple[int, int] | None = None,
) -> list[str]:
    """The typeface each script a run is drawn in renders in, "" for one nothing names a face for.

    A run may state an East Asian face, a Latin face, both, or neither, and
    ``script`` says which of them a task speaks about; without it the faces
    of the scripts the run's characters are drawn in answer
    (:func:`drawn_scripts`), only those of the stretch ``span`` covers when
    a phrase is part of the run. Each script resolves on its own
    (:func:`script_typeface`): Chinese text in a run that states only a
    Latin face is set in the theme's face for Chinese, not in that Latin
    face, and in no face that can be told when the theme names none.
    """
    holders = ppt_run_properties(doc, slide, shape, paragraph, run)
    kind = ppt_placeholder(shape)[0]
    languages = (ppt_resolved_attr(holders, "lang"), ppt_resolved_attr(holders, "altLang"))
    wanted = [script] if script in SCRIPT_TAGS else drawn_scripts(paragraph, run, span)
    return [script_typeface(doc, slide, kind, holders, name, languages) for name in wanted]


def resolved_typefaces(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    script: str,
    span: tuple[int, int] | None = None,
) -> list[str]:
    """The typefaces a run renders in (:func:`script_typefaces`), leaving out a script nothing names a face for."""
    return [face for face in script_typefaces(doc, slide, shape, paragraph, run, script, span) if face]


def check_ppt_text_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the typeface a slide's text renders in.

    Every run rendering the text has to be set in one of the typefaces, in
    the face of every script the characters drawing the phrase are drawn in
    (:func:`script_typefaces`): a title whose digits are set in the face and
    whose Chinese characters are drawn in the theme's is not set in it, a
    script whose face cannot be told sets the run in no face, and the "2026"
    a run holds beside the phrase 年度工作总结 asks nothing of the phrase.
    """
    wanted = ppt_alternatives(rule.params.get("expected_fonts"))
    script = str(rule.params.get("script") or "")

    def renders(
        slide: int, shape: ET.Element, paragraph: ET.Element, run: ET.Element, start: int, end: int
    ) -> bool:
        faces = script_typefaces(doc, slide, shape, paragraph, run, script, (start, end))
        return bool(faces) and all(
            face and any(compare_font(face, expected) for expected in wanted) for face in faces
        )

    return bool(wanted) and any(
        group and all(renders(*found) for found in group) for group in selected_span_groups(doc, rule)
    )


def check_ppt_text_font_differs(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a slide's text renders in none of the named typefaces.

    Every run rendering the text has to answer, because text still shown in a
    typeface a task asked the author to leave behind has not left it behind;
    a run answers for the characters drawing the phrase (:func:`script_typefaces`).
    """
    wanted = ppt_alternatives(rule.params.get("expected_fonts"))
    script = str(rule.params.get("script") or "")
    resolved = [
        resolved_typefaces(doc, slide, shape, paragraph, run, script, (start, end))
        for group in selected_span_groups(doc, rule)
        for slide, shape, paragraph, run, start, end in group
    ]
    if not wanted or not resolved or not all(resolved):
        return False
    return not any(
        compare_font(actual, expected)
        for faces in resolved
        for actual in faces
        for expected in wanted
    )


def check_ppt_text_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the size a slide's text renders at, in points.

    Text nothing in its chain of properties sizes is set at 18 points
    (:data:`DEFAULT_TEXT_SIZE`).
    """
    expected = rule.number("expected_size_pt")
    if expected is None:
        return False
    comparison = rule.params.get("size_comparison", "equals")

    def renders(slide: int, shape: ET.Element, paragraph: ET.Element, run: ET.Element) -> bool:
        holders = ppt_run_properties(doc, slide, shape, paragraph, run)
        raw = dml_text_font_size_value(ppt_resolved_attr(holders, "sz") or DEFAULT_TEXT_SIZE)
        return raw is not None and compare_number(
            raw / HUNDREDTHS_PER_POINT, expected, comparison, POINT_TOLERANCE
        )

    return shown_throughout(selected_run_groups(doc, rule), renders)


def check_ppt_text_bold(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the weight a slide's text renders at.

    ``expected_bold`` false has to hold for every run rendering the text: one
    run left bold still reads as bold on the slide. True has to hold for every
    run of the phrase, since one bold letter does not make it bold.
    """
    expected = rule.boolean("expected_bold", default=True)
    if expected is None:
        return False
    return states_answer(run_attribute_states(doc, rule, "b", switch=True), expected, False)


def run_attribute_states(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    name: str,
    *,
    switch: bool = False,
    neutral: str = "",
) -> list[list[object]]:
    """The value each run rendering a rule's text resolves one ``a:rPr`` attribute to.

    One list per place the text is shown. A ``switch`` attribute reads as
    whether it is on; any other reads as its value, or ``neutral`` where
    nothing the run inherits states it.
    """
    groups = []
    for group in selected_run_groups(doc, rule):
        states: list[object] = []
        for slide, shape, paragraph, run in group:
            holders = ppt_run_properties(doc, slide, shape, paragraph, run)
            value = ppt_resolved_attr(holders, name)
            states.append(boolean_value(value) is True if switch else value or neutral)
        groups.append(states)
    return groups


def run_fill_colors(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    element: str,
    *,
    as_link: bool = True,
) -> list[str]:
    """The colours a run's letters, or their outline (``element`` ``ln``), are painted in.

    The nearest run properties stating a fill decide (:func:`stated_fill`),
    so a run of its own set to a gradient or to No Fill is not painted in
    the solid colour its paragraph or placeholder would lend it; only a
    solid fill paints one colour, and anything else answers none. Letters
    nothing along the chain gives a fill are painted in the theme's text
    colour (:data:`DEFAULT_TEXT_COLOR`), which is what both applications draw
    them in, and LibreOffice writes that colour on the run when it saves; an
    outline nothing states is not drawn. A theme colour is resolved through the
    slide's colour map and its master's theme, so a run painted with the
    accent that renders a task's hex answers to that hex. The letters of a
    link are painted in the theme's hyperlink colour instead, whatever the
    run states (:func:`link_letter_color`); ``as_link`` false reads the
    colour the run states all the same, which is what a bullet following its
    text is drawn in.
    """
    if as_link and element != "ln" and (link_color := link_letter_color(run)) is not None:
        return ppt_color_values(
            link_color,
            doc=doc,
            master_path=ppt_slide_master_path(doc, slide),
            color_map=ppt_slide_color_map(doc, slide),
        )
    holders = ppt_run_properties(doc, slide, shape, paragraph, run)
    if element == "ln":
        holders = [
            first_child(holder, "ln", ns=DRAWINGML_NS)
            for holder in holders
            if ppt_character_properties_in_order(holder)
        ]
    fill = stated_fill(holders)
    if fill is None and element != "ln":
        fill = DEFAULT_TEXT_COLOR
    if fill is None or local_name(fill.tag) != "solidFill":
        return []
    return ppt_color_values(
        fill,
        doc=doc,
        master_path=ppt_slide_master_path(doc, slide),
        color_map=ppt_slide_color_map(doc, slide),
    )


LINK_ELEMENTS = ("hlinkClick", "hlinkMouseOver")
"""The run properties that make a run a link."""

HYPERLINK_COLOR = ET.Element(f"{{{DRAWINGML_NS}}}schemeClr", {"val": "hlink"})
"""The theme's hyperlink colour, which a link's letters are painted in."""

DEFAULT_TEXT_COLOR = ET.fromstring(
    f'<a:solidFill xmlns:a="{DRAWINGML_NS}"><a:schemeClr val="tx1"/></a:solidFill>'
)
"""The fill letters are painted with when nothing along their chain states
one: the theme's text colour ``tx1``, mapped through the slide's colour map
(black under the usual map)."""


def run_link(run: ET.Element) -> ET.Element | None:
    """The link a run's own properties make it, or None when it is not one.

    An ``a:hlinkClick`` or ``a:hlinkMouseOver`` stating an action or a
    relationship makes the run a link, which both applications draw in the
    theme's hyperlink colour and underlined, whatever the action does; one
    stating neither leads nowhere, and LibreOffice draws its run as plain text.
    """
    return next(
        (
            link
            for link in child_elements(first_child(run, "rPr", ns=DRAWINGML_NS))
            if local_name(link.tag) in LINK_ELEMENTS
            and (unqualified_attr(link, "action", "").strip() or ns_attr(link, REL_NS, "id", ""))
        ),
        None,
    )


def link_letter_color(run: ET.Element) -> ET.Element | None:
    """The colour a link's letters are painted in, or None when the run's own colour paints them.

    A link is painted in the theme's hyperlink colour (:data:`HYPERLINK_COLOR`),
    not the colour its run states: LibreOffice writes that colour on the run
    when it saves, and draws a link in it on opening whatever the run says.
    PowerPoint keeps the run's colour only for a link marked
    ``ahyp:hlinkClr val="tx"``, which LibreOffice honours too.
    """
    link = run_link(run)
    if link is None or any(
        local_name(mark.tag) == "hlinkClr" and unqualified_attr(mark, "val", "") == "tx"
        for mark in link.iter()
    ):
        return None
    return HYPERLINK_COLOR


def run_underline(holders: list[ET.Element], run: ET.Element) -> str:
    """The line a run is drawn underlined with, as ``a:rPr@u`` spells it, ``none`` for no line.

    ``holders`` are the run's properties, nearest first; a run nothing
    underlines reads ``none``. A link (:func:`run_link`) is underlined with
    the line its own properties name, and with a single line when they name
    none, as both applications draw it. A link whose own properties say
    ``none`` cannot be told and reads "": LibreOffice draws it bare, while
    PowerPoint underlines every link.
    """
    if run_link(run) is None:
        return ppt_resolved_attr(holders, "u") or "none"
    own = unqualified_attr(first_child(run, "rPr", ns=DRAWINGML_NS), "u", "")
    return "" if own == "none" else own or "sng"


def stated_fill(holders: list[ET.Element | None]) -> ET.Element | None:
    """The fill the nearest of some run property holders (or of their ``a:ln``) states, of any kind.

    A holder stating ``a:gradFill`` or ``a:noFill`` decides as much as one
    stating ``a:solidFill``: the letters show what the nearest statement
    says, never a solid colour stated further off.
    """
    for holder in holders:
        fill = next(
            (child for child in child_elements(holder) if local_name(child.tag) in SHAPE_FILL_ELEMENTS),
            None,
        )
        if fill is not None:
            return fill
    return None


def run_color_matches(values: list[str], expected: str) -> bool:
    """Whether one of the colours a run states is a task's colour."""
    return any(
        compare_ooxml_color(
            value, expected, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE
        )
        for value in values
    )


def painted_color_matches(doc: OpenXmlPackage, slide: int, values: list[str], expected: str) -> bool:
    """Whether one of the colours something on a slide is painted in is a task's colour, by name or as painted.

    ``values`` are spelled as :func:`ppt_color_values` spells them. They
    answer by their spelling (:func:`run_color_matches`) and by the colour
    they paint: a theme slot a task names is the colour it renders on the
    slide (:func:`ppt_expected_rgb`), as for the text's own colour
    (:func:`run_renders_color`), since LibreOffice writes a colour picked
    from the theme back as the hex that slot paints.
    """
    painted = ppt_expected_rgb(expected, doc, slide)
    return run_color_matches(values, expected) or any(
        ppt_rgb_close(_hex_rgb(value), painted, TINTED_COLOR_CHANNEL_TOLERANCE) for value in values
    )


TEXT_UNDERLINES = ("none", "sng", "dbl", "heavy", "dotted", "dash", "wavy")
"""The lines text is underlined with, as ``a:rPr@u`` spells them."""

TEXT_STRIKES = ("noStrike", "sngStrike", "dblStrike")
"""Whether and how text is struck through, as ``a:rPr@strike`` spells it."""

TEXT_BASELINES = ("superscript", "subscript", "baseline")
"""Where text sits against the baseline, which ``a:rPr@baseline`` states as a
signed percentage rather than as one of these three words."""


def check_ppt_text_italic(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's text is slanted.

    ``expected_italic`` false has to hold for every run rendering the text,
    the way it does for bold: one run left italic still reads as italic.
    """
    expected = rule.boolean("expected_italic", default=True)
    if expected is None:
        return False
    return states_answer(run_attribute_states(doc, rule, "i", switch=True), expected, False)


def check_ppt_text_underline(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which line a slide's text is underlined with.

    Unlike bold, an underline is not a switch: the attribute names the line,
    and a run that states nothing is not underlined, unless it is a link
    (:func:`run_underline`). Asking for ``none`` therefore has to hold for
    every run anywhere the text is shown, while asking for a line has to
    hold for every run of the phrase.
    """
    expected = str(rule.params.get("expected_underline") or "")
    if expected not in TEXT_UNDERLINES:
        return False
    groups = [
        [
            run_underline(ppt_run_properties(doc, slide, shape, paragraph, run), run)
            for slide, shape, paragraph, run in group
        ]
        for group in selected_run_groups(doc, rule)
    ]
    return states_answer(groups, expected, "none")


def check_ppt_text_strike(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's text is struck through, and with how many lines.

    ``noStrike`` has to hold for every run, the same way an absent underline
    does: one run left struck through still reads as struck through.
    """
    expected = str(rule.params.get("expected_strike") or "")
    if expected not in TEXT_STRIKES:
        return False
    return states_answer(
        run_attribute_states(doc, rule, "strike", neutral="noStrike"),
        expected,
        "noStrike",
    )


def check_ppt_text_baseline(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's text is raised or lowered off the baseline.

    The format states no two words here: it stores how far the text is moved,
    as a signed percentage, so any raise is a superscript and any drop a
    subscript. A run stating nothing, or stating no shift at all, sits on the
    baseline.
    """
    expected = str(rule.params.get("expected_baseline") or "")
    if expected not in TEXT_BASELINES:
        return False
    groups = []
    for group in run_attribute_states(doc, rule, "baseline"):
        shifts = [dml_percentage_value(str(value) or None) or 0 for value in group]
        groups.append(
            [
                "superscript" if shift > 0 else "subscript" if shift < 0 else "baseline"
                for shift in shifts
            ]
        )
    return states_answer(groups, expected, "baseline")


TEXT_CAPS = ("none", "small", "all")
"""How a run's letters are cased, as ``a:rPr@cap`` spells it."""


def declared_placeholder(shape: ET.Element) -> ET.Element | None:
    """The ``p:ph`` an object declares in its own non-visual properties, or None."""
    names = next((child for child in shape if local_name(child.tag).startswith("nv")), None)
    return first_child(
        first_child(names, "nvPr", ns=PRESENTATIONML_NS), "ph", ns=PRESENTATIONML_NS
    )


def check_ppt_text_caps(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's text is drawn in capitals.

    What the slide shows decides, so each place the text is shown is read
    as a whole (:func:`drawn_casing`), its own letters and none of the rest
    of a run holding it (:func:`run_stretch`): letters typed as capitals, as
    LibreOffice's Format > Text > UPPERCASE rewrites them, are drawn in
    capitals as much as letters ``a:rPr@cap`` sets in them, and a run
    stating no casing is drawn as typed. A place showing no letter that has
    a case looks the same however it is cased, so it answers no casing.
    """
    expected = stated_choice(rule.params.get("expected_caps"), TEXT_CAPS)
    if not expected:
        return False
    groups = []
    for group in selected_span_groups(doc, rule):
        letters = []
        for slide, shape, paragraph, run, start, end in group:
            cap = ppt_resolved_attr(ppt_run_properties(doc, slide, shape, paragraph, run), "cap") or "none"
            letters.extend(
                (letter, cap)
                for letter in run_stretch(text_of_xml(run), start, end)
                if letter.lower() != letter.upper()
            )
        if letters:
            groups.append([drawn_casing(letters)])
    return states_answer(groups, expected, "none")


def run_stretch(text: str, start: int, end: int) -> str:
    """The characters of a run's text drawing the stretch ``start`` to ``end`` of its folded text.

    The stretch is where a phrase lies in the run (:func:`~.ppt_dom.phrase_occurrence_spans`),
    in the folded text (:func:`~..rules_common.drawn_key`), so a phrase inside a run that says
    more is read alone. A text folding does not map back character by character is read whole.
    """
    ends: list[int] = []
    for character in text:
        ends.append((ends[-1] if ends else 0) + len(drawn_key(character)))
    if not ends or ends[-1] != len(drawn_key(text)):
        return text
    first = next((order for order, folded in enumerate(ends) if folded > start), len(text))
    last = next((order + 1 for order, folded in enumerate(ends) if folded >= end), len(text))
    return text[first:last]


def drawn_casing(letters: list[tuple[str, str]]) -> str:
    """How one place's letters are drawn, from each letter as typed and its run's ``cap``.

    Every letter drawn as a full capital -- typed upper case, or set in
    capitals -- is ``all``, whatever the runs state: small capitals draw a
    letter typed upper case at full size. Every letter drawn as a capital
    with the lower-case ones small is ``small``, and letters drawn as typed
    with some lower case among them are ``none``. A place mixing these is
    none of them.
    """
    if all(cap == "all" or letter.isupper() for letter, cap in letters):
        return "all"
    if all(cap == "small" or letter.isupper() for letter, cap in letters):
        return "small"
    if all(cap == "none" for _letter, cap in letters):
        return "none"
    return "mixed"


def check_ppt_paragraph_bullet_start(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the number a slide's automatically numbered paragraph starts at.

    A list stating no start begins at one, which is what PowerPoint numbers
    a new list from. The paragraph's own bullet decides whether it is
    numbered at all, so one that switches its bullet off, or bullets with a
    character, starts nowhere whatever numbering its list style offers. A
    numbered paragraph continues the count of the numbered paragraphs just
    before it in its text box (:func:`drawn_number`), so the first paragraph
    of one place the text is shown has to draw the number, and every
    paragraph of the place has to be numbered in that same list
    (:func:`paragraphs_answer`).
    """
    expected = rule.integer("expected_start", minimum=1)
    if expected is None:
        return False
    return any(
        group
        and drawn_number(doc, *group[0]) == expected
        and len({numbering(doc, *found) for found in group} - {None}) == 1
        and all(numbering(doc, *found) is not None for found in group)
        for group in selected_paragraph_groups(doc, rule)
    )


def numbering(doc: OpenXmlPackage, slide: int, shape: ET.Element, paragraph: ET.Element) -> tuple[str, int, int] | None:
    """The list a paragraph is numbered in -- its scheme, level and start -- or None when it is not numbered.

    The paragraph's own bullet decides (:func:`nearest_bullet`): only an
    ``a:buAutoNum`` numbers it, starting at its ``startAt``, one by default.
    """
    bullet = nearest_bullet(ppt_paragraph_properties(doc, slide, shape, paragraph))
    if bullet is None or local_name(bullet.tag) != "buAutoNum":
        return None
    start = xsd_int_value(unqualified_attr(bullet, "startAt", "1"))
    if start is None:
        return None
    return unqualified_attr(bullet, "type", ""), ppt_paragraph_level(paragraph), start


def drawn_number(doc: OpenXmlPackage, slide: int, shape: ET.Element, paragraph: ET.Element) -> int | None:
    """The number a numbered paragraph draws, or None when it draws none.

    A numbered paragraph continues the count of the paragraphs just before it
    in its text box numbered in the same list -- the same scheme and start
    at the same level -- as PowerPoint and LibreOffice both draw it: "1.",
    "2.", "3.". Paragraphs at a deeper level in between neither count nor
    break the run; a paragraph at its level numbered otherwise, or not at
    all, or one at a shallower level, starts the count afresh.
    """
    own = numbering(doc, slide, shape, paragraph)
    if own is None:
        return None
    paragraphs = [
        found
        for found in descendants(first_child(shape, "txBody", ns=PRESENTATIONML_NS), "p")
        if norm_key(text_of_xml(found)) or found is paragraph
    ]
    if paragraph not in paragraphs:
        return own[2]
    before = 0
    for earlier in reversed(paragraphs[: paragraphs.index(paragraph)]):
        level = ppt_paragraph_level(earlier)
        if level > own[1]:
            continue
        if level < own[1] or numbering(doc, slide, shape, earlier) != own:
            break
        before += 1
    return own[2] + before


def check_ppt_theme_color_scheme(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a presentation theme's colour scheme, by name or by one slot.

    The scheme is what the ribbon's colour gallery picks; the colours a
    shape actually draws with are asked with ``ppt_shape_style`` and the
    fill rules, which read the accent a shape *references*.
    """
    expected_name = str(rule.params.get("expected_name") or "")
    slot = stated_choice(rule.params.get("color_slot"), THEME_COLOR_SLOTS)
    expected_color = str(rule.params.get("expected_color") or "")
    if not expected_name and not (slot and expected_color):
        return False
    for master_path, scheme in master_color_schemes(doc):
        if expected_name and not compare_text(
            unqualified_attr(scheme, "name", ""), expected_name
        ):
            continue
        if not slot or run_color_matches(
            ppt_color_values(
                first_child(scheme, slot, ns=DRAWINGML_NS),
                doc=doc,
                master_path=master_path,
            ),
            expected_color,
        ):
            return True
    return False


def master_color_schemes(doc: OpenXmlPackage) -> list[tuple[str, ET.Element]]:
    """Each master the deck applies, with the colour scheme of its theme.

    A theme colours slides only through a master that applies it.
    ``presentation.xml`` relates a theme of its own too, but a theme no master
    applies paints nothing, so editing it changes nothing the audience sees.
    """
    found = []
    for master_path in presentation_masters(doc):
        scheme = first_child(
            first_child(
                ppt_master_theme_root(doc, master_path), "themeElements", ns=DRAWINGML_NS
            ),
            "clrScheme",
            ns=DRAWINGML_NS,
        )
        if scheme is not None:
            found.append((master_path, scheme))
    return found


THEME_COLOR_SLOTS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)
"""The twelve slots a DrawingML colour scheme fills."""


def check_ppt_text_highlight(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The colour a slide's text is highlighted in.

    Highlighting is a fill behind the run, not the run's own colour, so a
    run painted in red text is not highlighted red. A theme slot a task
    names answers for the hex it renders (:func:`painted_color_matches`).
    """
    expected = str(rule.params.get("expected_color") or "")
    if not expected:
        return False

    def renders(slide: int, _shape: ET.Element, _paragraph: ET.Element, run: ET.Element) -> bool:
        highlight = first_child(
            first_child(run, "rPr", ns=DRAWINGML_NS), "highlight", ns=DRAWINGML_NS
        )
        return painted_color_matches(
            doc,
            slide,
            ppt_color_values(
                highlight,
                doc=doc,
                master_path=ppt_slide_master_path(doc, slide),
                color_map=ppt_slide_color_map(doc, slide),
            ),
            expected,
        )

    return shown_throughout(selected_run_groups(doc, rule), renders)


def run_renders_color(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    element: str,
    expected: object,
) -> bool:
    """Whether a run's fill or outline renders as the colour a task names.

    The task's colour is resolved to the sRGB it paints on the slide
    (:func:`ppt_expected_rgb`) and the comparison is of rendered triples, so a
    run painted with the scheme slot the slide's colour map sends ``背景1``,
    ``bg1`` or ``white`` to answers to that name, the way
    :func:`check_ppt_slide_number_color` reads a number's colour.
    """
    wanted = ppt_expected_rgb(expected, doc, slide)
    if wanted is None:
        return False
    return any(
        (rgb := _hex_rgb(value)) is not None
        and ppt_rgb_close(rgb, wanted, TINTED_COLOR_CHANNEL_TOLERANCE)
        for value in run_fill_colors(doc, slide, shape, paragraph, run, element)
    )


def check_ppt_text_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour a slide's text renders in (:func:`run_renders_color`)."""
    expected = str(rule.params.get("expected_color") or "")
    return bool(expected) and shown_throughout(
        selected_run_groups(doc, rule),
        lambda *found: run_renders_color(doc, *found, "solidFill", expected),
    )


def body_properties(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
) -> list[ET.Element]:
    """The ``a:bodyPr`` elements that decide how a text body is laid out, nearest first.

    A placeholder's body states only what it overrides. What it leaves
    unstated -- where a title sits down its box, how far its text is inset,
    whether it shrinks to fit -- comes from the same placeholder on the
    layout and then on the master, the way its paragraphs inherit their list
    style.
    """
    sources = [shape]
    kind, index = ppt_placeholder(shape)
    if kind:
        layout_path = ppt_layout_path(doc, slide)
        master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
        sources.extend(
            inherited
            for path in (layout_path, master_path)
            if (inherited := ppt_placeholder_shape(doc, path, kind, index)) is not None
        )
    return [body for source in sources if (body := first_descendant(source, "bodyPr")) is not None]


def body_attribute(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    name: str,
) -> str | None:
    """The value a text body renders one ``a:bodyPr`` attribute with, or None.

    See :func:`body_properties` for where an unstated value comes from.
    """
    return ppt_resolved_attr(body_properties(doc, slide, shape), name)


def check_ppt_text_vertical(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a slide's text is set on its side rather than across."""
    return any(
        body_attribute(doc, slide, shape, "vert") in VERTICAL_TEXT
        for slide, shape in selected_shapes(doc, rule)
    )


def check_ppt_shape_shadow(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that an object on a slide is drawn with a shadow.

    The object's own effects decide, and one stating none is drawn with its
    shape style's theme effects, or for a placeholder with the effects of
    the placeholder it fills on the layout or master
    (:func:`ppt_shape_effect_list`). A shadow on
    the object's text is a shadow on the letters, not on the object. The
    shadow has to show (:func:`ppt_effect_shows`): one in a fully transparent
    colour, or with no blur, distance, scaling or skew, lies unseen under the
    object.
    """
    for slide in ppt_slide_indices(doc, rule.params.get("slide")):
        path = doc.ppt_slide_path(slide) or ""
        for _path, shape in selected_objects(doc, rule, [path]):
            effects = ppt_shape_effect_list(doc, slide, shape)
            if effects is not None and any(
                local_name(effect.tag) in SHADOW_EFFECTS and ppt_effect_shows(effect)
                for effect in effects.iter()
            ):
                return True
    return False


# ---------------------------------------------------------------------------
# How the paragraphs are laid out
# ---------------------------------------------------------------------------


def check_ppt_paragraph_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how a slide's paragraphs are aligned.

    A paragraph that inherits no alignment is left-aligned, which is what
    DrawingML's own default for ``a:pPr@algn`` states. Every paragraph of
    one place the text is shown has to be aligned so (:func:`paragraphs_answer`).
    """
    expected = ppt_alignment_value(str(rule.params.get("expected_alignment") or ""))
    if not expected:
        return False

    def aligned(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        return ppt_alignment_value(ppt_resolved_attr(holders, "algn") or "l") == expected

    return paragraphs_answer(selected_paragraph_groups(doc, rule), aligned)


def check_ppt_paragraph_level(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the outline level of a slide's paragraphs, counting from one.

    Every paragraph of one place the text is shown has to sit at the level
    (:func:`paragraphs_answer`).
    """
    expected = rule.integer("expected_level", minimum=1)
    return expected is not None and paragraphs_answer(
        selected_paragraph_groups(doc, rule),
        lambda _slide, _shape, paragraph: ppt_paragraph_level(paragraph) == expected - 1,
    )


def check_ppt_paragraph_left_indent(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far a slide's paragraphs are indented from the left, in centimetres.

    Every paragraph of one place the text is shown has to be indented so
    (:func:`paragraphs_answer`).
    """
    expected = rule.number("expected_cm")
    if expected is None:
        return False

    def indented(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        raw = dml_text_margin_value(ppt_resolved_attr(holders, "marL")) or 0
        return abs(raw / EMU_PER_CENTIMETER - expected) <= CENTIMETER_TOLERANCE

    return paragraphs_answer(selected_paragraph_groups(doc, rule), indented)


def check_ppt_paragraph_special_indent(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a slide's first-line or hanging paragraph indent, in centimetres.

    A hanging indent is stored as a negative ``a:pPr@indent``, so the sign
    decides which of the two a paragraph carries. The first line of a
    hanging paragraph starts ``indent`` before the left margin ``a:pPr@marL``,
    and never before the text box's own edge, so the lines after it hang
    only as far as the margin lets them: a margin narrower than the indent
    leaves no hanging indent to see. Every paragraph of one place the text is
    shown has to be indented so (:func:`paragraphs_answer`). An indent of
    zero is none, first-line or hanging, which is what a paragraph stating
    no indent has; asking for none has to hold everywhere the text is shown,
    since one place left indented still shows the indent.
    """
    expected = rule.number("expected_cm")
    hanging = rule.boolean("hanging", default=False)
    if expected is None or hanging is None:
        return False

    def indented(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        raw = dml_text_indent_value(ppt_resolved_attr(holders, "indent") or "0")
        if raw is None:
            return False
        if abs(expected) <= CENTIMETER_TOLERANCE:
            return abs(raw) / EMU_PER_CENTIMETER <= CENTIMETER_TOLERANCE
        if (raw < 0) is not hanging:
            return False
        if hanging:
            margin = dml_text_margin_value(ppt_resolved_attr(holders, "marL") or "0")
            if margin is None or margin + raw < 0:
                return False
        return abs(abs(raw) / EMU_PER_CENTIMETER - expected) <= CENTIMETER_TOLERANCE

    groups = selected_paragraph_groups(doc, rule)
    if abs(expected) <= CENTIMETER_TOLERANCE:
        return bool(groups) and all(group and all(indented(*found) for found in group) for group in groups)
    return paragraphs_answer(groups, indented)


def check_ppt_paragraph_line_spacing(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a slide's line spacing, as a multiple of the line height or in points.

    The nearest ``a:lnSpc`` a paragraph states or inherits decides: a
    multiple is its ``a:spcPct``, in thousandths of one percent, and a fixed
    height its ``a:spcPts``, in hundredths of a point, which is what
    PowerPoint's "Exactly" and LibreOffice's "Fixed" write. A paragraph whose
    chain states no spacing at all is single-spaced. Asking for a multiple is
    not met by a fixed height, nor the other way round.

    Every selected paragraph that draws text has to match, and one that draws
    none is left out: an empty paragraph shows no spacing, and because an
    unstated spacing reads as single, counting it -- or letting one matching
    paragraph stand for the rest -- would let an added empty line or an
    unrelated new text box meet "single". Every paragraph of every place the
    text is shown is selected (:func:`selected_paragraph_groups`).
    """
    multiple = rule.number("expected_multiple")
    points = rule.number("expected_points")
    if (multiple is None) == (points is None):
        return False
    verdicts = []
    for slide, shape, paragraph in (
        found for group in selected_paragraph_groups(doc, rule) for found in group
    ):
        if not paragraph_pieces([paragraph])[0]:
            continue
        spacing = next(
            (
                found
                for holder in ppt_paragraph_properties(doc, slide, shape, paragraph)
                if (found := first_child(holder, "lnSpc", ns=DRAWINGML_NS)) is not None
            ),
            None,
        )
        if multiple is not None:
            if spacing is None:
                actual = 1.0
            else:
                percent = dml_positive_percentage_value(
                    unqualified_attr(first_child(spacing, "spcPct", ns=DRAWINGML_NS), "val", None)
                )
                actual = None if percent is None else float(percent) / THOUSANDTHS_PER_MULTIPLE
            verdicts.append(actual is not None and abs(actual - multiple) <= MULTIPLE_TOLERANCE)
            continue
        raw = dml_text_spacing_point_value(
            unqualified_attr(first_child(spacing, "spcPts", ns=DRAWINGML_NS), "val", None)
        )
        verdicts.append(raw is not None and abs(raw / HUNDREDTHS_PER_POINT - points) <= POINT_TOLERANCE)
    return bool(verdicts) and all(verdicts)


PARAGRAPH_SPACING_SIDES = {"before": "spcBef", "after": "spcAft"}
"""The space above and below a paragraph, as ``a:pPr`` stores each of them."""

def check_ppt_paragraph_spacing(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the space a slide's paragraph leaves above or below itself.

    PowerPoint's paragraph dialog states this in points and writes
    ``a:spcPts``. The nearest source stating the side decides it, and a
    paragraph that nothing gives a spacing leaves none: the schema's default
    is zero, and LibreOffice never writes a zero spacing. A deck that states
    it as a percentage of the line instead cannot be converted without the
    font size, so it matches nothing rather than being guessed at -- but
    for none, ``spcPct`` 0, which leaves no space whatever the size. Every
    paragraph of one place the text is shown has to leave the space
    (:func:`paragraphs_answer`).
    """
    child_name = PARAGRAPH_SPACING_SIDES.get(str(rule.params.get("side") or ""))
    expected = rule.number("expected_points")
    if child_name is None or expected is None or expected < 0:
        return False
    comparison = rule.params.get("spacing_comparison", "equals")

    def spaced(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        spacing = next(
            (
                found
                for holder in ppt_paragraph_properties(doc, slide, shape, paragraph)
                if (found := first_child(holder, child_name, ns=DRAWINGML_NS)) is not None
            ),
            None,
        )
        percent = dml_percentage_value(unqualified_attr(first_child(spacing, "spcPct", ns=DRAWINGML_NS), "val", None))
        raw = (
            0
            if spacing is None or percent == 0
            else dml_text_spacing_point_value(
                unqualified_attr(first_child(spacing, "spcPts", ns=DRAWINGML_NS), "val", None)
            )
        )
        return raw is not None and compare_number(
            raw / HUNDREDTHS_PER_POINT, expected, comparison, POINT_TOLERANCE
        )

    return paragraphs_answer(selected_paragraph_groups(doc, rule), spaced)


def check_ppt_shape_text_anchor(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check where a slide's text sits down the box holding it.

    A placeholder that states no anchor sits its text where the layout or
    the master places that placeholder's text -- a template's title is
    usually centred -- and a body nothing anchors holds its text at the top,
    which is what PowerPoint inserts a text box with. Asking for the top is
    asking for that default, so it holds for every box holding a paragraph
    the rule selects; any other anchor holds for every box of one place the
    text is shown, which without ``text`` is every box on one slide
    (:func:`selected_paragraph_groups`, :func:`states_answer`).
    """
    expected = PPT_TEXT_ANCHORS.get(str(rule.params.get("expected_anchor") or ""))
    if expected is None:
        return False
    groups: list[list[object]] = []
    for group in selected_paragraph_groups(doc, rule):
        boxes: list[tuple[int, ET.Element]] = []
        for slide, shape, _paragraph in group:
            if (slide, shape) not in boxes:
                boxes.append((slide, shape))
        groups.append([body_attribute(doc, slide, shape, "anchor") or "t" for slide, shape in boxes])
    return states_answer(groups, expected, "t")


COLORED_BULLET_ELEMENTS = ("buChar", "buAutoNum")
"""The bullets drawn as text, which take a colour; a picture bullet shows its picture."""


def drawn_bullet(holders: list[ET.Element], kinds: tuple[str, ...]) -> bool:
    """Whether the nearest bullet source of a paragraph draws one of these kinds of bullet."""
    bullet = nearest_bullet(holders, DRAWN_BULLET_ELEMENTS + ("buNone",))
    return bullet is not None and local_name(bullet.tag) in kinds


def bulleted_run(paragraph: ET.Element) -> ET.Element | None:
    """The run a paragraph's bullet stands before: the first that draws text."""
    pieces = paragraph_pieces([paragraph])[1]
    return pieces[0][3] if pieces else None


def check_ppt_paragraph_bullet_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The colour a slide's paragraph draws its bullet in.

    The nearest source stating the bullet's colour decides it: ``a:buClr``
    names one, and ``a:buClrTx`` -- like a chain stating neither -- draws the
    bullet in the colour of the text it stands before, the paragraph's first
    run (:func:`run_fill_colors`): the colour the run states, even where the
    run is a link drawn in the hyperlink colour, as LibreOffice draws it. A
    paragraph that draws no bullet, or a picture for one, shows no bullet
    colour. Every paragraph of one place the text is shown has to draw its
    bullet in the colour (:func:`paragraphs_answer`).

    The colour answers by its spelling and by the colour it paints
    (:func:`painted_color_matches`): LibreOffice writes a bullet coloured
    with a theme slot back as the hex that slot paints.
    """
    expected = str(rule.params.get("expected_color") or "")
    if not expected:
        return False

    def colored(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        if not drawn_bullet(holders, COLORED_BULLET_ELEMENTS):
            return False
        colour = nearest_bullet(holders, ("buClr", "buClrTx"))
        if colour is not None and local_name(colour.tag) == "buClr":
            values = ppt_color_values(
                colour,
                doc=doc,
                master_path=ppt_slide_master_path(doc, slide),
                color_map=ppt_slide_color_map(doc, slide),
            )
        else:
            run = bulleted_run(paragraph)
            values = (
                []
                if run is None
                else run_fill_colors(doc, slide, shape, paragraph, run, "solidFill", as_link=False)
            )
        return painted_color_matches(doc, slide, values, expected)

    return paragraphs_answer(selected_paragraph_groups(doc, rule), colored)


def check_ppt_paragraph_bullet_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """How large a slide's paragraph draws its bullet, against its text.

    The nearest source stating the bullet's size decides it: ``a:buSzPct``
    is a share of the text, ``a:buSzTx`` -- like a chain stating none -- is
    the text's own size, 100%, and ``a:buSzPts`` is a size in points, read
    against the size of the paragraph's first run. A paragraph that draws no
    bullet -- one whose nearest bullet source is ``a:buNone``, or that
    inherits none, as a text box does -- shows no size whatever it states.
    Every paragraph of one place the text is shown has to draw its bullet at
    the size (:func:`paragraphs_answer`).
    """
    expected = rule.number("expected_percent")
    if expected is None:
        return False

    def sized(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        if not drawn_bullet(holders, DRAWN_BULLET_ELEMENTS):
            return False
        size = nearest_bullet(holders, ("buSzPct", "buSzTx", "buSzPts"))
        kind = local_name(size.tag) if size is not None else "buSzTx"
        if kind == "buSzTx":
            actual: float | None = 100.0
        elif kind == "buSzPct":
            percent = dml_positive_percentage_value(unqualified_attr(size, "val", None))
            actual = None if percent is None else float(percent) / THOUSANDTHS_PER_PERCENT
        else:
            actual = None
            points = dml_text_font_size_value(unqualified_attr(size, "val", None))
            run = bulleted_run(paragraph)
            if points is not None and run is not None:
                text = dml_text_font_size_value(
                    ppt_resolved_attr(ppt_run_properties(doc, slide, shape, paragraph, run), "sz")
                    or DEFAULT_TEXT_SIZE
                )
                actual = None if not text else 100.0 * points / text
        return actual is not None and abs(actual - expected) <= WHOLE_PERCENT_TOLERANCE

    return paragraphs_answer(selected_paragraph_groups(doc, rule), sized)


CONNECTED_KINDS = ("sp", "pic", "graphicFrame")
"""The objects a connector's ends are snapped to: a shape, a picture, a table, chart or diagram frame."""


def connected_step_objects(
    doc: OpenXmlPackage, slide: object, label: object
) -> Callable[[OpenXmlPackage], list[SeenObject]]:
    """What each object a connector may join shows, for a package, with how closely it answers a label
    (:func:`~..rules_common.objects_outgrow_seed`): the submission's slide at ``slide`` and the seed's
    slides it is (:func:`guarded_slide_indices`)."""

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        found = []
        for index in guarded_slide_indices(package, doc, slide):
            part = package.ppt_slide_path(index) or ""
            shapes, parents = ppt_shown_objects(package, part)
            found.extend(
                seen_ppt_object(package, part, shape, parents, ppt_shape_answer_level(shape, label))
                for shape in shapes
                if local_name(shape.tag) in CONNECTED_KINDS
            )
        return found

    return objects


CARRIER_AREA_SLACK = 1.01
"""How much larger than the least object holding a label's centre another may be and still carry it:
a card and the shadow copy laid under it are one size."""

CARRIER_SLIDE_SHARE = 0.5
"""The most of the slide's area an object carrying a label may cover: a card does, a full-slide
background or a panel behind the whole flow does not."""


def label_carriers(
    doc: OpenXmlPackage,
    slide: int,
    shapes: Sequence[ET.Element],
    parents: dict[ET.Element, ET.Element],
    label: object,
) -> set[str]:
    """The ids of the objects a connector joining a label's object may be snapped to.

    These are the objects answering the label (:func:`~.ppt_dom.ppt_shapes_answering`)
    and the ones carrying them: a card laid out by hand is a rounded
    rectangle with a text box saying its title on top, and a connector is
    snapped to the rectangle. An object carries a label's object when it
    draws no words of its own, holds that object's centre and is the
    smallest such object -- the card, and a shadow the size of the card --
    covering at most half the slide (:data:`CARRIER_SLIDE_SHARE`), so a
    full-slide background, which holds every centre, carries nothing.
    """
    candidates = [shape for shape in shapes if local_name(shape.tag) in CONNECTED_KINDS]
    answering = ppt_shapes_answering(candidates, label, alternatives=False)
    path = doc.ppt_slide_path(slide) or ""
    size = ppt_slide_size(doc)
    largest = size[0] * size[1] * CARRIER_SLIDE_SHARE if size else 0
    rectangles = {
        id(shape): ppt_drawn_rectangle(doc, slide, shape, parents)
        for shape in candidates
        if shape in answering or not norm_key(ppt_drawn_words(doc, path, shape))
    }
    found = {object_id(shape) for shape in answering}
    for shape in answering:
        own = rectangles.get(id(shape))
        if own is None:
            continue
        centre = (own[0] + own[2] / 2, own[1] + own[3] / 2)
        holding = [
            (area, other)
            for other in candidates
            if other not in answering
            and (rectangle := rectangles.get(id(other))) is not None
            and rectangle[0] <= centre[0] <= rectangle[0] + rectangle[2]
            and rectangle[1] <= centre[1] <= rectangle[1] + rectangle[3]
            and own[2] * own[3] <= (area := rectangle[2] * rectangle[3]) <= largest
        ]
        least = min((area for area, _other in holding), default=0)
        found.update(object_id(other) for area, other in holding if area <= least * CARRIER_AREA_SLACK)
    return found - {""}


def check_ppt_connector_endpoints(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A connector on a slide is attached to the shapes at its two ends.

    A connector merely drawn between two shapes stores only its own
    position; one snapped to them records the id of each, which is what
    keeps it attached when either is moved. An end counts as attached only
    when its id names another object the slide draws: an id naming nothing,
    or an object nobody sees, holds the end to nothing, and the line stays
    where it was drawn. Two attached ends have to be snapped to two objects:
    both ends on one shape join nothing. A connector inside a group is as
    much on the slide as one beside it.

    ``start_shape`` and ``end_shape`` name the objects the ends join, by what
    they say or their name, or the card a text saying it is laid on
    (:func:`label_carriers`): with both ends attached either end may join
    either one, since which way the line was drawn does not show, and an end
    left free names nothing. One more objects stand for than did on the
    seed's slide now at that position -- a copy of the card's title, a
    connector wired to it behind the chart -- means none
    (:func:`~..rules_common.objects_outgrow_seed`). Without them any
    connector on the slide answers.
    """
    expected_start = rule.params.get("expected_start_attached", True)
    expected_end = rule.params.get("expected_end_attached", True)
    if type(expected_start) is not bool or type(expected_end) is not bool:
        return False
    labels = [rule.params.get("start_shape"), rule.params.get("end_shape")]
    slide = rule.params.get("slide")
    if any(norm_key(label) and objects_outgrow_seed(doc, connected_step_objects(doc, slide, label)) for label in labels):
        return False
    for index in ppt_slide_indices(doc, slide):
        drawn, parents = ppt_shown_objects(doc, doc.ppt_slide_path(index) or "")
        ids = {object_id(shape) for shape in drawn} - {""}
        named = [label_carriers(doc, index, drawn, parents, label) if norm_key(label) else None for label in labels]
        for connector in drawn:
            if local_name(connector.tag) != "cxnSp":
                continue
            ends = connector_ends(connector)
            attached = [bool(target) and target != object_id(connector) and target in ids for target in ends]
            if attached != [expected_start, expected_end] or (all(attached) and ends[0] == ends[1]):
                continue
            orders = [(0, 1), (1, 0)] if all(attached) else [(0, 1)]
            if any(
                all(
                    not attached[end] or named[label] is None or ends[end] in named[label]
                    for end, label in zip((0, 1), order)
                )
                for order in orders
            ):
                return True
    return False


def connector_ends(connector: ET.Element) -> list[str]:
    """The object ids a connector's start and end are attached to, or "" for a free end.

    The schema keeps them in ``a:stCxn`` and ``a:endCxn`` inside the
    connector's ``p:nvCxnSpPr/p:cNvCxnSpPr``; the same elements written
    anywhere else, such as among the geometry in ``p:spPr``, attach nothing.
    """
    drawing = first_child(
        first_child(connector, "nvCxnSpPr", ns=PRESENTATIONML_NS),
        "cNvCxnSpPr",
        ns=PRESENTATIONML_NS,
    )
    return [
        unqualified_attr(first_child(drawing, end, ns=DRAWINGML_NS), "id", "")
        for end in ("stCxn", "endCxn")
    ]


def object_id(shape: ET.Element) -> str:
    """The id an object records for itself in its own non-visual properties."""
    return unqualified_attr(first_descendant(shape, "cNvPr"), "id", "")


def nearest_bullet(
    holders: list[ET.Element],
    names: tuple[str, ...] = BULLET_ELEMENTS,
) -> ET.Element | None:
    """The bullet a paragraph renders with, from the nearest source stating one.

    A paragraph that switches its own bullet off with ``a:buNone`` states one
    too, so it is not bulleted by the style it would otherwise inherit.
    ``names`` are the bullet elements read.
    """
    for holder in holders:
        for name in names:
            bullet = first_child(holder, name, ns=DRAWINGML_NS)
            if bullet is not None:
                return bullet
    return None


def paragraph_bullet_matches(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    character: str,
) -> bool:
    """Whether one paragraph is bulleted, with the named character when named.

    A bullet character that is empty or blank draws no bullet.
    """
    holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
    bullet = nearest_bullet(holders)
    if bullet is None:
        return False
    kind = local_name(bullet.tag)
    if kind == "buChar":
        stored = unqualified_attr(bullet, "char", "")
        if not stored.strip():
            return False
        shown = symbol_font_characters(stored, bullet_typeface(holders)) or stored
        return (
            not character
            or character == stored
            or not bullet_glyphs(character).isdisjoint(bullet_glyphs(shown))
        )
    return kind in ("buAutoNum", "buBlip") and not character


def bullet_typeface(holders: list[ET.Element]) -> str:
    """The typeface a paragraph draws its bullet character in, from the nearest ``a:buFont`` or ``a:buFontTx``.

    The bullet's typeface is inherited on its own, apart from the bullet
    character, so the nearest source stating one decides. ``a:buFontTx``
    draws the bullet in the text's own font, which is no symbol font: a
    stored character is then drawn as itself, answering "".
    """
    for holder in holders:
        font = next(
            (child for child in child_elements(holder) if local_name(child.tag) in ("buFont", "buFontTx")),
            None,
        )
        if font is not None:
            return unqualified_attr(font, "typeface", "") if local_name(font.tag) == "buFont" else ""
    return ""


WINGDINGS_CHARACTERS = {
    0x6C: "●", 0x6D: "❍", 0x6E: "■", 0x6F: "□", 0x70: "◻", 0x71: "❑",
    0x72: "❒", 0x75: "◆", 0x76: "❖", 0x77: "⬥", 0x9F: "•", 0xA1: "○",
    0xA7: "▪", 0xA8: "◻", 0xD8: "➢", 0xE8: "➔", 0xFB: "✗", 0xFC: "✓",
}
"""What Wingdings draws at the codes a bullet is set with: those of
PowerPoint's bullet gallery -- the filled square ``§``, the hollow square
``q``, the star ``v``, the arrowhead ``Ø`` and the check mark ``ü`` -- the
round bullet ``l`` LibreOffice saves its default bullet as, the arrow and
the ballot cross LibreOffice saves its ``➔`` and ``✗`` bullets as, and the
other shapes the Customize dialog offers."""

LIBREOFFICE_SYMBOL_FONT_BULLETS = {
    "wingdings2": {0x81: "○"},
    "monotypesorts": {0x48: "★", 0xE4: "➤"},
    "mtextra": {0x57: "□"},
}
"""What the other symbol-encoded fonts LibreOffice saves bullets in draw at
the codes it writes: it saves a bullet ``○`` as Wingdings 2 ``U+F081``,
``★`` and ``➤`` as Monotype Sorts ``U+F048`` and ``U+F0E4``, and ``□`` as
MT Extra ``U+F057``."""

BULLET_GLYPH_FAMILIES = ("•●∙", "■▪", "□◻", "◆⬥", "✓✔", "–−")
"""Characters that name one bullet shape drawn at different sizes: a solid
round bullet, a solid square, a hollow square, a diamond, a check mark and a
dash. Fonts draw a bullet at the size the paragraph sets, so which of them a
file stores, or a task names, does not change the shape the slide shows;
LibreOffice saves an en dash bullet as the Symbol font's minus sign
(``U+F02D``)."""


def bullet_glyphs(character: str) -> frozenset[str]:
    """The characters naming the same bullet shape as one character, itself included."""
    for family in BULLET_GLYPH_FAMILIES:
        if character in family:
            return frozenset(family)
    return frozenset((character,))


SYMBOL_FONTS = {
    "symbol": {
        start + offset: glyph
        for start, glyphs in SYMBOL_FONT_CODES
        for offset, glyph in enumerate(glyphs)
        if glyph != "\0"
    },
    "wingdings": WINGDINGS_CHARACTERS,
    **LIBREOFFICE_SYMBOL_FONT_BULLETS,
}
"""The characters each symbol-encoded bullet font draws, by code."""


def symbol_font_characters(stored: str, typeface: str) -> str:
    """The character a bullet stored in a symbol font draws, or "" for another font.

    Symbol, Wingdings and the other fonts of :data:`SYMBOL_FONTS` are
    symbol-encoded: they draw their glyphs by their code, which a file
    stores either as the code itself or moved to ``U+F000`` upwards, as
    LibreOffice writes a Symbol bullet (``U+F0B7`` draws the round bullet
    ``•``). A code the font draws no named character at is returned as
    stored.
    """
    characters = SYMBOL_FONTS.get(norm_key(typeface))
    if characters is None or len(stored) != 1:
        return ""
    code = ord(stored)
    if 0xF020 <= code <= 0xF0FF:
        code -= 0xF000
    return characters.get(code, stored)


def check_ppt_paragraph_bullet(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's paragraphs are bulleted.

    A paragraph that shows no text draws no bullet, whatever it inherits: the
    empty paragraph a text box ends with would otherwise answer for a body
    placeholder's bullet on a slide whose every line has it switched off. A
    picture bullet is a bullet as much as a character is. Asking for a
    bullet holds when every paragraph of one place the text is shown draws
    it, and asking for none when no selected paragraph anywhere does
    (:func:`selected_paragraph_groups`).
    """
    expected = rule.boolean("expected_present", default=True)
    character = str(rule.params.get("expected_character") or "")
    groups = selected_paragraph_groups(doc, rule)
    if expected is None or not groups:
        return False

    def bulleted(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        return paragraph_bullet_matches(doc, slide, shape, paragraph, character)

    if expected:
        return paragraphs_answer(groups, bulleted)
    return not any(bulleted(*found) for group in groups for found in group)


def check_ppt_paragraph_auto_numbering(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the automatic numbering a slide's paragraphs are numbered with.

    Every paragraph of one place the text is shown has to be numbered so
    (:func:`paragraphs_answer`).
    """
    expected = norm_key(rule.params.get("expected_type"))
    if not expected:
        return False

    def numbered(slide: int, shape: ET.Element, paragraph: ET.Element) -> bool:
        bullet = nearest_bullet(ppt_paragraph_properties(doc, slide, shape, paragraph))
        return (
            bullet is not None
            and local_name(bullet.tag) == "buAutoNum"
            and norm_key(unqualified_attr(bullet, "type", "")) == expected
        )

    return paragraphs_answer(selected_paragraph_groups(doc, rule), numbered)


# ---------------------------------------------------------------------------
# Where the objects sit
# ---------------------------------------------------------------------------


def coordinate_matches(actual_emu: int, expected_cm: object) -> bool:
    """Whether a coordinate matches, when the rule states one to match."""
    if expected_cm is None:
        return True
    if isinstance(expected_cm, bool) or not isinstance(expected_cm, (int, float)):
        return False
    return abs(actual_emu / EMU_PER_CENTIMETER - float(expected_cm)) <= CENTIMETER_TOLERANCE


def check_ppt_shape_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where an object sits on its slide, in centimetres from the corner.

    The position is where the object is drawn: a placeholder stating none sits
    where its layout puts it, and a shape inside a group where the group's
    scaling puts it.
    """
    left = rule.params.get("expected_left_cm")
    top = rule.params.get("expected_top_cm")
    if rule.number("expected_left_cm") is None and rule.number("expected_top_cm") is None:
        return False
    return any(
        coordinate_matches(x, left) and coordinate_matches(y, top)
        for _shape, (x, y, _width, _height) in drawn_objects(doc, rule)
    )


def check_ppt_shape_centered(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that an object sits at the middle of its slide, as it is drawn."""
    axis = str(rule.params.get("axis", "horizontal"))
    size = ppt_slide_size(doc)
    if axis not in CENTER_AXES or size is None:
        return False
    slide_width, slide_height = size
    for _shape, (x, y, width, height) in drawn_objects(doc, rule):
        horizontal = abs(2 * x + width - slide_width) <= 2 * CENTER_TOLERANCE_EMU
        vertical = abs(2 * y + height - slide_height) <= 2 * CENTER_TOLERANCE_EMU
        if axis == "horizontal" and horizontal:
            return True
        if axis == "vertical" and vertical:
            return True
        if axis == "both" and horizontal and vertical:
            return True
    return False


def check_ppt_shapes_share_top(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that two text boxes on a slide start at the same height.

    Each is named by what it says, and the two are level when their top edges
    sit within a tenth of a centimetre of each other, which is as close as the
    centimetres the author placed them at can be stored. They have to be two
    boxes on one slide: one box saying both phrases is not level with
    anything. More boxes saying a phrase than the seed had select none
    (:func:`phrase_outgrows_seed`).
    """
    slide = rule.params.get("slide")
    texts = (rule.params.get("first_text"), rule.params.get("second_text"))
    if not all(norm_key(text) for text in texts) or any(phrase_outgrows_seed(doc, text, slide) for text in texts):
        return False
    parents: dict[int, dict[ET.Element, ET.Element]] = {}

    def tops(text: object) -> list[tuple[int, ET.Element, int]]:
        found = []
        for index, shape in text_boxes_saying(doc, slide, text):
            if index not in parents:
                parents[index] = ppt_parent_index(ppt_shape_tree(doc, index))
            rectangle = ppt_drawn_rectangle(doc, index, shape, parents[index])
            if rectangle is not None:
                found.append((index, shape, rectangle[1]))
        return found

    return any(
        index == other_index and one is not other and abs(one_top - other_top) <= CENTER_TOLERANCE_EMU
        for index, one, one_top in tops(texts[0])
        for other_index, other, other_top in tops(texts[1])
    )


def check_ppt_shape_geometry(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the preset shape an object is drawn as (:func:`object_geometry`).

    ``part`` reads the layout or the master instead of the slide, because a
    label the whole deck shares is drawn once on the layout. The preset may be
    named as DrawingML spells it or as the ribbon labels it
    (:data:`GEOMETRY_NAMES`).
    """
    expected = geometry_key(rule.params.get("expected_geometry"))
    return bool(expected) and any(
        object_geometry(doc, path, shape) == expected
        for path, shape in selected_objects(doc, rule, rule_part_paths(doc, rule))
    )


def check_ppt_shape_text_columns(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many columns a slide's text is set in.

    A body stating no count is set in one column, and asking for one column
    is asking for that default, so it holds for every selected box
    (:func:`objects_answer`).
    """
    expected = rule.integer("expected_count", minimum=1)
    geometry = geometry_key(rule.params.get("geometry"))
    if expected is None:
        return False
    return objects_answer(
        [
            dml_text_column_count_value(body_attribute(doc, slide, shape, "numCol")) or 1
            for slide, shape in selected_shapes(doc, rule)
            if not geometry
            or object_geometry(doc, doc.ppt_slide_path(slide) or "", shape) == geometry
        ],
        expected,
        1,
    )


TEXT_INSET_SIDES = {"left": "lIns", "top": "tIns", "right": "rIns", "bottom": "bIns"}
"""The four margins inside a text box, as ``a:bodyPr`` stores each of them."""

TEXT_AUTOFITS = {
    "none": "noAutofit",
    "shrink_text": "normAutofit",
    "resize_shape": "spAutoFit",
}
"""What a text box does when its text overflows, as the body states it."""


def check_ppt_text_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far apart a slide's characters are set, in points.

    The spacing is an adjustment either side of the typeface's own, so a
    negative value tightens the text and a run stating nothing is set at the
    typeface's spacing, which the rule reads as zero. Asking for exactly
    zero -- the typeface's own spacing -- has to hold everywhere the text is
    shown, as asking for any neutral state does: one place left spaced out
    still shows it.
    """
    expected = rule.number("expected_points")
    if expected is None:
        return False
    comparison = rule.params.get("spacing_comparison", "equals")

    def renders(slide: int, shape: ET.Element, paragraph: ET.Element, run: ET.Element) -> bool:
        holders = ppt_run_properties(doc, slide, shape, paragraph, run)
        raw = xsd_int_value(ppt_resolved_attr(holders, "spc") or "0")
        return raw is not None and compare_number(
            raw / HUNDREDTHS_PER_POINT, expected, comparison, POINT_TOLERANCE
        )

    groups = selected_run_groups(doc, rule)
    if comparison == "equals" and abs(expected) <= POINT_TOLERANCE:
        return any(groups) and all(group and all(renders(*found) for found in group) for group in groups)
    return shown_throughout(groups, renders)


def check_ppt_shape_text_wrap(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a slide's text wraps inside its shape or runs past it.

    A body stating nothing wraps, which is what PowerPoint inserts a text
    box with; turning it off lets a long line run outside the shape. Asking
    for text that does not wrap holds for every selected box, so the rule
    and its negation are never both true (:func:`objects_answer`).
    """
    expected = rule.boolean("expected_wrap", default=True)
    if expected is None:
        return False
    return objects_answer(
        [
            (body_attribute(doc, slide, shape, "wrap") or "square") == "square"
            for slide, shape in selected_shapes(doc, rule)
        ],
        expected,
        False,
    )


def check_ppt_slide_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The size of a presentation's slides, in centimetres.

    ``ppt_slide_aspect_ratio`` recognises the three shapes PowerPoint
    offers; this reads the measurement itself, which is what a task
    setting a custom size asks for. A presentation stating no ``p:sldSz``
    has no size the schema defines, so the rule cannot read one and fails.
    """
    size = ppt_slide_size(doc)
    expected_width = rule.number("expected_width_cm")
    expected_height = rule.number("expected_height_cm")
    if size is None or (expected_width is None and expected_height is None):
        return False
    width, height = size
    for expected, actual in ((expected_width, width), (expected_height, height)):
        if expected is None:
            continue
        if abs(actual / EMU_PER_CENTIMETER - expected) > CENTIMETER_TOLERANCE:
            return False
    return True


def check_ppt_shape_text_inset(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the margin between a slide's text and the edge of its box.

    A side that neither the body nor, for a placeholder, the placeholder it
    fills states is inset by the schema default (:data:`TEXT_INSET_DEFAULTS`).
    Asking for exactly that default holds for every selected box, the way
    asking for any other state an object is in when nothing sets it does
    (:func:`objects_answer`); any other inset holds for one.
    """
    attribute = TEXT_INSET_SIDES.get(str(rule.params.get("side") or ""))
    expected = rule.number("expected_cm")
    if attribute is None or expected is None:
        return False
    comparison = rule.params.get("inset_comparison", "equals")
    matches = []
    for slide, shape in selected_shapes(doc, rule):
        stated = body_attribute(doc, slide, shape, attribute)
        raw = TEXT_INSET_DEFAULTS[attribute] if stated is None else dml_coordinate_value(stated)
        matches.append(
            raw is not None
            and compare_number(
                raw / EMU_PER_CENTIMETER, expected, comparison, CENTIMETER_TOLERANCE
            )
        )
    default = comparison == "equals" and compare_number(
        TEXT_INSET_DEFAULTS[attribute] / EMU_PER_CENTIMETER, expected, "equals", CENTIMETER_TOLERANCE
    )
    return bool(matches) and (all(matches) if default else any(matches))


def body_autofit(doc: OpenXmlPackage, slide: int, shape: ET.Element) -> str:
    """The autofit child a text body is laid out with, as ``a:bodyPr`` names it, or "" when the two applications differ.

    The box's own body decides when it states one of the three. A body
    nothing states one for does not fit its text at all, which is the
    schema's reading of an ``a:bodyPr`` with no autofit child. A placeholder
    that states none and inherits one that fits its text
    (:func:`body_properties`) is laid out two ways: PowerPoint shrinks or
    grows it as its layout or master says, while LibreOffice draws it as a
    body that fits nothing and saves it with ``a:noAutofit``. Such a box
    answers neither way, so no rule about it holds before a LibreOffice save
    and its opposite after.
    """
    own = first_descendant(shape, "bodyPr")
    for body in body_properties(doc, slide, shape):
        for child in body:
            name = local_name(child.tag)
            if name in TEXT_AUTOFITS.values():
                return name if body is own or name == TEXT_AUTOFITS["none"] else ""
    return TEXT_AUTOFITS["none"]


def check_ppt_shape_text_autofit(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a slide's text box does when its text overflows.

    Asking for no autofit is asking for what a body nothing fits is laid out
    with, so it holds for every selected box (:func:`objects_answer`). A
    placeholder fitting its text only by inheritance answers neither
    (:func:`body_autofit`).
    """
    child_name = TEXT_AUTOFITS.get(str(rule.params.get("expected_autofit") or ""))
    if child_name is None:
        return False
    return objects_answer(
        [body_autofit(doc, slide, shape) for slide, shape in selected_shapes(doc, rule)],
        child_name,
        TEXT_AUTOFITS["none"],
    )


def slide_objects(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    kind: str,
    *,
    grouped: bool = False,
) -> list[ET.Element]:
    """The objects the addressed slides place directly on their shape trees.

    With ``grouped`` the objects inside groups are listed as well, each in
    its own right. An object PowerPoint writes inside an ``mc:AlternateContent`` -- an
    equation box, ink, newer media -- is placed by the branch PowerPoint
    takes (:func:`ppt_shown_by_powerpoint`), and the branch it passes over
    places nothing. Ink is a ``p:contentPart``, counted when no kind is named.
    The preview picture an embedded OLE object carries inside its graphic
    frame is the frame's drawing, not an object of its own.
    """
    wanted = SHAPE_KINDS.get(kind, "")
    kinds = (wanted,) if wanted else COUNTED_OBJECTS
    found = []
    for index in ppt_slide_indices(doc, rule.params.get("slide")):
        path = doc.ppt_slide_path(index) or ""
        tree = ppt_part_shape_tree(doc, path)
        if tree is None:
            continue
        parents = ppt_parent_index(tree)
        found.extend(
            element
            for element in tree.iter()
            if local_name(element.tag) in kinds
            and element.tag.startswith((f"{{{PRESENTATIONML_NS}}}", f"{{{POWERPOINT_2010_NS}}}"))
            and (grouped or ppt_nearest_ancestor(element, parents, "grpSp") is None)
            and ppt_nearest_ancestor(element, parents, "graphicFrame") is None
            and ppt_shown_by_powerpoint(element, parents)
        )
    return found


COUNTED_OBJECTS = (*OBJECT_KINDS, "contentPart")
"""What a slide counts as its objects: its shapes, and the ink it anchors."""


def check_ppt_slide_shape_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many objects a slide holds.

    A group counts as the one object the audience sees, not as the shapes
    inside it.
    """
    kind = str(rule.params.get("shape_kind") or "")
    if kind and kind not in SHAPE_KINDS:
        return False
    return ppt_rule_count_matches(len(slide_objects(doc, rule, kind)), rule)


def check_ppt_slide_objects_have_alt_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that every object of one kind on a slide records alternative text.

    A picture a group holds is read out by a screen reader in its own right,
    so the objects inside groups are asked as well.
    """
    kind = str(rule.params.get("object_kind") or "")
    if kind not in SHAPE_KINDS:
        return False
    objects = slide_objects(doc, rule, kind, grouped=True)
    return bool(objects) and all(
        norm_key(object_alt_text(element)) for element in objects
    )


def check_ppt_wordart_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the text a slide shows as WordArt.

    The phrase is WordArt where the text box showing it warps or extrudes its
    text, or where every run drawing some place it is shown carries WordArt
    formatting (:func:`~.ppt_dom.ppt_shape_has_wordart_effect`): a glow on an
    empty run beside it draws nothing. The text boxes the slides draw are
    read (:func:`shown_text_boxes`), and more boxes showing the phrase than
    the seed's slides did select none (:func:`phrase_outgrows_seed`): a copy
    given a glow and tucked behind the original turns nothing into WordArt.
    """
    wanted = norm_key(rule.params.get("expected_text"))
    slide = rule.params.get("slide")
    if not wanted or phrase_outgrows_seed(doc, wanted, slide):
        return False
    return any(
        ppt_shape_has_wordart_effect(shape, [run for _paragraph, run in occurrence], doc=doc, slide=index)
        for index in ppt_slide_indices(doc, slide)
        for shape in shown_text_boxes(doc, index)
        for occurrence in phrase_occurrences(descendants(shape, "p"), wanted)
    )


def check_ppt_wordart_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the size a slide's WordArt is set at, in points (18 when nothing sizes it).

    A place the text is shown is WordArt when its own runs are drawn so
    (:func:`~.ppt_dom.ppt_shape_has_wordart_effect`, as ``ppt_wordart_text``
    reads it): an outline on a run beside the phrase does not make the
    phrase WordArt. Without ``text`` the runs of the text boxes drawn as
    WordArt are read.
    """
    expected = rule.number("expected_size_pt")
    if expected is None:
        return False

    def renders(slide: int, shape: ET.Element, paragraph: ET.Element, run: ET.Element) -> bool:
        holders = ppt_run_properties(doc, slide, shape, paragraph, run)
        raw = dml_text_font_size_value(ppt_resolved_attr(holders, "sz") or DEFAULT_TEXT_SIZE)
        return raw is not None and abs(raw / HUNDREDTHS_PER_POINT - expected) <= POINT_TOLERANCE

    def by_shape(group: list[FoundRun]) -> list[list[FoundRun]]:
        shapes: dict[int, list[FoundRun]] = {}
        for found in group:
            shapes.setdefault(id(found[1]), []).append(found)
        return list(shapes.values())

    phrase = bool(norm_key(rule.params.get("text")))
    groups = selected_run_groups(doc, rule)
    wordart = [
        [
            found
            for runs in by_shape(group)
            if ppt_shape_has_wordart_effect(
                runs[0][1], [found[3] for found in runs] if phrase else None, doc=doc, slide=runs[0][0]
            )
            for found in runs
        ]
        for group in groups
    ]
    if phrase:
        wordart = [kept for kept, group in zip(wordart, groups) if len(kept) == len(group)]
    return shown_throughout(wordart, renders)


# ---------------------------------------------------------------------------
# Speaker notes
# ---------------------------------------------------------------------------


def notes_slide_indices(doc: OpenXmlPackage, rule: RuleDefinition) -> list[int]:
    """The slides a notes rule addresses, by position or by what they show.

    A slide shows ``slide_text`` when one object on it does (:func:`slide_shows`).
    Where the slides show it in more places than the seed's did
    (:func:`slide_text_outgrows_seed`), which slide the task means is not
    settled and none is addressed.
    """
    shown = norm_key(rule.params.get("slide_text"))
    indices = ppt_slide_indices(doc, rule.params.get("slide"))
    if not shown:
        return indices
    if slide_text_outgrows_seed(doc, rule):
        return []
    return [index for index in indices if slide_shows(doc, index, shown)]


def slide_text_outgrows_seed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the slides a notes rule reads show its ``slide_text`` in more places than the seed's did.

    Each object a slide shows is one place (:meth:`OpenXmlPackage.ppt_slide_shape_texts`),
    weighed as :func:`phrase_outgrows_seed` weighs a phrase: a copy of the
    slide's title added to another slide, or the title itself made to stop
    saying it while it looks the same, would otherwise move the notes rule
    onto a slide the task is not about.
    """
    return phrase_outgrows_seed(
        doc,
        rule.params.get("slide_text"),
        rule.params.get("slide"),
        lambda package, index: package.ppt_slide_shape_texts(index),
    )


def check_ppt_slide_notes_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check what a slide's speaker notes say.

    Asking for the text to be absent needs the seed, since deleting the
    slide moves another into its position: the submission's slide at the
    addressed position is read only where it is the seed's slide there,
    edited or not, a slide the task added, or the seed's slide moved down by
    slides added before it, and a rule naming no slide follows every seed
    slide it addresses to wherever it now sits (:func:`ppt_seed_guarded_slides`);
    a seed slide deleted whose notes never said the text took none of it
    away. Asking for it to be there is not met by a slide carrying the note
    put in front of the seed's slide at that position
    (:func:`~.ppt_dom.ppt_slide_put_before_seed`). ``slide_text`` shown in
    more places than on the seed's slides addresses no slide either way
    (:func:`slide_text_outgrows_seed`).
    """
    wanted = norm_key(rule.params.get("expected_text"))
    expected = rule.boolean("expected_present", default=True)
    if not wanted or expected is None:
        return False
    if norm_key(rule.params.get("slide_text")) and slide_text_outgrows_seed(doc, rule):
        return False
    if expected:
        indices = [index for index in notes_slide_indices(doc, rule) if not ppt_slide_put_before_seed(doc, index)]
    else:
        indices = ppt_seed_guarded_slides(
            doc,
            context,
            rule.params.get("slide"),
            lambda package: notes_slide_indices(package, rule),
            dropped_ok=lambda seed, index: wanted not in norm_key(ppt_notes_text(seed, index)),
        )
    if not indices:
        return False
    found = any(wanted in norm_key(ppt_notes_text(doc, index)) for index in indices)
    return found is expected


def check_ppt_slide_comment_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how many comments a slide carries.

    A reviewer's comment is not a speaker note: it lives in its own part, and
    a task that asks for the comments to be cleared asks for none of them. A
    thread counts once, however many replies it holds, which is how the
    Comments pane lists it: a modern thread holds its replies inside its
    ``p188:cm``, and a legacy reply is a ``p:cm`` of its own that names the
    comment it answers in ``p15:threadingInfo/p15:parentCm``, so it is not
    counted.

    A count a slide without comments meets -- none, or at most some -- is
    met by deleting the slide too, since the next one moves into its
    position, so it needs the seed: the submission's slide at the addressed
    position is counted only where it is the seed's slide there, edited or
    not, a slide the task added, or the seed's slide moved down by slides
    added before it, and a rule naming no slide follows every seed slide to
    wherever it now sits (:func:`ppt_seed_guarded_slides`); a seed slide
    deleted that carried no comments took none away. A slide put in front of
    the seed's slide at that position, carrying comments or not, leaves which
    slide is meant unsettled (:func:`~.ppt_dom.ppt_slide_put_before_seed`).
    """
    slide = rule.params.get("slide")
    indices = ppt_slide_indices(doc, slide)
    if slide is not None and ppt_slide_put_before_seed(doc, slide):
        return False
    if indices and ppt_rule_count_matches(0, rule):
        indices = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: not slide_comment_count(seed, index),
        )
    if not indices:
        return False
    return ppt_rule_count_matches(sum(slide_comment_count(doc, index) for index in indices), rule)


def slide_comment_count(doc: OpenXmlPackage, slide: int) -> int:
    """How many comment threads one slide carries, as the Comments pane lists them (:func:`check_ppt_slide_comment_count`)."""
    return sum(
        1
        for root, modern in slide_comment_parts(doc, slide)
        for comment in descendants(root, "cm")
        if modern or first_descendant(comment, "parentCm") is None
    )


MODERN_COMMENTS_TYPE = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
MODERN_AUTHORS_TYPE = "http://schemas.microsoft.com/office/2018/10/relationships/authors"
"""The relationships PowerPoint 365 writes for threaded comments: from a
slide to its ``p188:cmLst``, and from the presentation to the ``p188:authorLst``
naming everyone who commented."""


def slide_comment_parts(
    doc: OpenXmlPackage,
    slide: int,
) -> list[tuple[ET.Element, bool]]:
    """The comment parts one slide relates to, each with whether it is modern.

    A deck may carry legacy comments (``p:cmLst``, authors in
    ``ppt/commentAuthors.xml``), the threaded comments PowerPoint 365 writes
    (``p188:cmLst``), or both, and every one of them is a comment a reviewer
    left on the slide.
    """
    slide_path = doc.ppt_slide_path(slide)
    if not slide_path:
        return []
    legacy = relationship_uri("comments")
    parts = []
    for relationship in doc.rels(slide_path).values():
        kind = relationship.get("type")
        path = relationship.get("path", "")
        if kind not in (legacy, MODERN_COMMENTS_TYPE) or not doc.has(path):
            continue
        root = doc.xml(path)
        if root is not None:
            parts.append((root, kind == MODERN_COMMENTS_TYPE))
    return parts


def slide_comments(doc: OpenXmlPackage, slide: int) -> list[tuple[str, str]]:
    """What each comment on one slide says, with its author's name.

    A reply in a modern thread is a comment of its own here, with its own
    author, because a task may ask about what the reply says.
    """
    legacy_authors = ppt_comment_authors(doc)
    modern_authors = ppt_modern_comment_authors(doc)
    found = []
    for root, modern in slide_comment_parts(doc, slide):
        for comment in descendants(root, "cm"):
            if not modern:
                found.append(
                    (
                        text_of_xml(first_child(comment, "text")),
                        legacy_authors.get(unqualified_attr(comment, "authorId", ""), ""),
                    )
                )
                continue
            for entry in [comment, *descendants(comment, "reply")]:
                found.append(
                    (
                        text_of_xml(first_child(entry, "txBody")),
                        modern_authors.get(unqualified_attr(entry, "authorId", ""), ""),
                    )
                )
    return found


def check_ppt_slide_comment_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a comment on a slide says, and optionally who left it.

    An author is recorded once for the presentation and referred to from each
    comment by id, so the name is resolved through the presentation's author
    list -- ``ppt/commentAuthors.xml`` for a legacy comment, the related
    ``p188:authorLst`` for a modern one -- rather than read off the comment.
    A slide carrying the comment put in front of the seed's slide at the
    position does not answer for it (:func:`~.ppt_dom.ppt_slide_put_before_seed`).
    """
    expected_text = str(rule.params.get("expected_text") or "")
    expected_author = str(rule.params.get("expected_author") or "")
    if not expected_text and not expected_author:
        return False
    slide = rule.params.get("slide")
    if slide is not None and ppt_slide_put_before_seed(doc, slide):
        return False
    for index in ppt_slide_indices(doc, slide):
        for said, author in slide_comments(doc, index):
            if expected_text and not compare_text(said, expected_text, Compare.CONTAINS):
                continue
            if expected_author and not compare_text(author, expected_author):
                continue
            return True
    return False


def ppt_comment_authors(doc: OpenXmlPackage) -> dict[str, str]:
    """The people a presentation records as legacy comment authors, by their id."""
    return {
        unqualified_attr(author, "id", ""): unqualified_attr(author, "name", "")
        for author in descendants(doc.xml("ppt/commentAuthors.xml"), "cmAuthor")
    }


def ppt_modern_comment_authors(doc: OpenXmlPackage) -> dict[str, str]:
    """The people a presentation records as modern comment authors, by their id."""
    return {
        unqualified_attr(author, "id", ""): unqualified_attr(author, "name", "")
        for relationship in doc.rels("ppt/presentation.xml").values()
        if relationship.get("type") == MODERN_AUTHORS_TYPE
        and doc.has(path := relationship.get("path", ""))
        for author in descendants(doc.xml(path), "author")
    }


def check_ppt_slide_notes_empty(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a slide carries no speaker notes.

    This needs the seed, since deleting a slide with notes moves another
    into its position: the submission's slide at the addressed position is
    read only where it is the seed's slide there, edited or not, a slide the
    task added, or the seed's slide moved down by slides added before it,
    and a rule naming no slide follows every seed slide to wherever it now
    sits (:func:`ppt_seed_guarded_slides`); a seed slide deleted that
    carried no notes took none away, while deleting the one that had them
    clears nothing.
    """
    slide = rule.params.get("slide")
    indices = ppt_seed_guarded_slides(
        doc,
        context,
        slide,
        lambda package: ppt_slide_indices(package, slide),
        dropped_ok=lambda seed, index: not norm_key(ppt_notes_text(seed, index)),
    )
    return bool(indices) and all(not norm_key(ppt_notes_text(doc, index)) for index in indices)


# ---------------------------------------------------------------------------
# Hyperlinks
# ---------------------------------------------------------------------------


def link_acts(link: ET.Element, rels: dict[str, dict[str, str]]) -> bool:
    """Whether clicking a link does anything.

    PowerPoint's Action Settings "None" still writes the link element, with
    the action ``ppaction://noaction`` and an empty id, and a link naming a
    relationship the slide does not have goes nowhere either.
    """
    if ppt_action_uri_parts(link)[0] == "noaction":
        return False
    return bool(unqualified_attr(link, "action", "").strip()) or bool(
        rels.get(ns_attr(link, REL_NS, "id", ""))
    )


def shown_link_acts(doc: OpenXmlPackage, link: PptLink) -> bool:
    """Whether clicking a shown link does anything (:func:`link_acts`), in the part holding it."""
    return link_acts(link.element, doc.rels(link.part.path))


def slide_draws_object(doc: OpenXmlPackage, slide: int, name: str) -> bool:
    """Whether a slide draws an object answering to a name; any slide does when none is named."""
    if not name:
        return ppt_slide_present(doc, slide)
    return any(
        local_name(element.tag) in OBJECT_KINDS
        and ppt_shape_answers_to(element, name)
        and ppt_shown_by_powerpoint(element, part.parents)
        for part in ppt_slide_drawn_parts(doc, slide)
        for root in part.objects
        for element in root.iter()
    )


def slide_hyperlink_matches(
    doc: OpenXmlPackage,
    slide: int,
    name: str,
    url: str,
) -> bool:
    """Whether one slide shows the wanted hyperlink on the wanted object.

    An address outside the deck is compared as the relationship records it;
    a target inside the package may also be named by its resolved part path.
    """
    for link in ppt_slide_links(doc, slide, shape_name=name, trigger="click"):
        if not url:
            if shown_link_acts(doc, link):
                return True
            continue
        target = ppt_hyperlink_relationship(doc, link)
        if ppt_url_matches(target.get("target", ""), url) or (
            target.get("mode") != "External"
            and ppt_url_matches(target.get("path", ""), url)
        ):
            return True
    return False


def check_ppt_shape_hyperlink(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the hyperlink an object on a slide carries.

    Without ``expected_url`` any destination answers, which is how a task that
    only asks for a clickable link reads. With ``expected_present`` false the
    named object has to still be drawn: deleting it removes no link from it.
    Nor does deleting the slide, which moves the next one into its position,
    so a link being absent also needs the seed: the submission's slide at the
    addressed position is read only where it is the seed's slide there,
    edited or not, a slide the task added, or the seed's slide moved down by
    slides added before it, and a rule naming no slide follows every seed
    slide to wherever it now sits (:func:`ppt_seed_guarded_slides`); a seed
    slide deleted that showed no such link took none away.
    """
    expected = rule.boolean("expected_present", default=True)
    slide = rule.params.get("slide")
    indices = ppt_slide_indices(doc, slide)
    if expected is None or not indices:
        return False
    name = str(rule.params.get("shape_name") or "")
    url = str(rule.params.get("expected_url") or "")
    if not expected:
        indices = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: not slide_hyperlink_matches(seed, index, name, url),
        )
        if not any(slide_draws_object(doc, index, name) for index in indices):
            return False
    if link_label_outgrows_seed(doc, name, slide, indices):
        return False
    found = any(slide_hyperlink_matches(doc, index, name, url) for index in indices)
    return found is expected


def link_label_outgrows_seed(
    doc: OpenXmlPackage,
    name: str,
    slide: object,
    slides: Iterable[int] | None = None,
) -> bool:
    """Whether more objects on the slides a link rule reads stand for the ones its shape name names than in the seed.

    The objects are the ones whose links :func:`ppt_slide_links` reads for
    the name, on the slides ``slides`` of the submission (by default the
    ones ``slide`` addresses) and on the seed's slides now at those positions
    (:func:`guarded_slide_indices`); a rule naming no shape selects no object
    by its name. Every object answering at all is counted, as closely or
    not: a link is read from each of them, so a button drawn from a shape
    named "Explore the route button" under a text box saying "Explore the
    route" is linked by either. So is every object that can be one of the
    seed's that answered, kept (:func:`seen_ppt_object`): renaming the button
    and adding a linked copy under its name leaves two
    (:func:`~..rules_common.objects_outgrow_seed`).
    """
    if not norm_key(name):
        return False

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        return [
            seen_ppt_object(package, part.path, element, part.parents, int(ppt_object_answers_to(element, name)))
            for index in guarded_slide_indices(package, doc, slide, slides)
            for part in ppt_slide_drawn_parts(package, index)
            for root in part.objects
            for element in root.iter()
            if local_name(element.tag) in OBJECT_KINDS
        ]

    return objects_outgrow_seed(doc, objects, closest=False)


def check_ppt_slide_hyperlink_action(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the show action a click on a slide runs.

    ``expected_action`` names the whole ``ppaction://`` URI, the action
    alone (``hlinkshowjump``) or its jump alone (``nextslide``), each matched
    whole (:func:`~.ppt_dom.ppt_action_uri_parts`): ``lastslide`` is not
    the Last Slide Viewed jump ``lastslideviewed``.
    """
    wanted = norm_key(rule.params.get("expected_action")).removeprefix("ppaction://")
    if not wanted:
        return False

    def names(link: ET.Element) -> set[str]:
        action = norm_key(unqualified_attr(link, "action", "")).removeprefix("ppaction://")
        name, argument = ppt_action_uri_parts(link)
        return {action, name, argument, f"jump={argument}" if argument else ""} - {""}

    return any(
        wanted in names(link.element)
        for index in ppt_slide_indices(doc, rule.params.get("slide"))
        for link in ppt_slide_links(doc, index, trigger="click")
    )


def selected_links(doc: OpenXmlPackage, rule: RuleDefinition) -> list[tuple[int, PptLink]]:
    """The links every selected slide shows, narrowed by shape and trigger.

    More objects answering to the shape name than the seed had select none
    (:func:`link_label_outgrows_seed`).
    """
    trigger = stated_choice(
        rule.params.get("trigger"), tuple(HYPERLINK_TRIGGERS), default="click"
    )
    if not trigger:
        return []
    name = str(rule.params.get("shape_name") or "")
    if link_label_outgrows_seed(doc, name, rule.params.get("slide")):
        return []
    return [
        (index, link)
        for index in ppt_slide_indices(doc, rule.params.get("slide"))
        for link in ppt_slide_links(doc, index, shape_name=name, trigger=trigger)
    ]


def check_ppt_hyperlink_target_slide(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Which slide in the deck a link jumps to.

    This is the commonest link a deck carries -- a contents page whose
    entries jump to the sections they name -- and it has no address at all:
    the element says only that it is a slide jump, and the slide is the
    relationship it points through. ``ppt_shape_hyperlink`` compares
    addresses, so it can say that such a link exists but not where it lands.
    A show jump to the first, last, next or previous slide lands on a slide
    as well (:func:`ppt_hyperlink_target_slide`).
    """
    expected = rule.integer("expected_slide", minimum=1)
    links = selected_links(doc, rule)
    if expected is None or not links:
        return False
    return any(
        ppt_hyperlink_target_slide(doc, index, link) == expected
        for index, link in links
    )


LANDING_SHOW_ACTIONS = ("first", "last")
"""The show commands that land on a fixed slide, so a jump to that slide
does what they do: "First Slide" and a jump to slide 1 open the same slide."""


def check_ppt_hyperlink_show_action(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The show command a click runs: next slide, end show, and the rest.

    The command is the ``jump`` argument of a ``hlinkshowjump`` action, read
    as a whole word here. ``ppt_slide_hyperlink_action`` matches a fragment
    of the action anywhere on the slide, which answers "some jump exists";
    this answers which one, on the object the task names. A jump to the
    deck's first or last slide does what "first" or "last" does
    (:data:`LANDING_SHOW_ACTIONS`).
    """
    expected = stated_choice(rule.params.get("expected_action"), tuple(SHOW_ACTIONS))
    links = selected_links(doc, rule)
    if not expected or not links:
        return False
    wanted = SHOW_ACTIONS[expected]
    for index, link in links:
        action = ppt_action_uri_parts(link.element)
        if action == ("hlinkshowjump", wanted):
            return True
        if expected in LANDING_SHOW_ACTIONS and action[0] == "hlinksldjump":
            landing = ppt_show_jump_landing(doc, index, wanted)
            if landing is not None and ppt_hyperlink_target_slide(doc, index, link) == landing:
                return True
    return False


def check_ppt_hyperlink_on_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A run of text on the slide is itself the link.

    Linking selected words and linking the whole object are different
    operations that read the same on the slide, and a task naming the words
    means the first: the link then sits in the run's own properties rather
    than on the shape. ``expected_text`` is the text that has to be
    clickable: every run drawing it has to carry a link, so a phrase already
    split across runs is linked once each of its runs is. With
    ``expected_present`` false the text has to be shown and no run drawing
    it may carry one, so deleting the text does not unlink it. Text on the
    layout's or master's background graphics the slide draws is on the slide.
    The text shown in more places than the seed's slides showed it selects
    nothing (:func:`phrase_outgrows_seed`).
    """
    expected = norm_key(rule.params.get("expected_text"))
    present = rule.boolean("expected_present", default=True)
    slide = rule.params.get("slide")
    if not expected or present is None or not ppt_slide_indices(doc, slide):
        return False

    def bodies(package: OpenXmlPackage, index: int) -> Iterator[tuple[list[ET.Element], dict[str, dict[str, str]]]]:
        for part in ppt_slide_drawn_parts(package, index):
            rels = package.rels(part.path)
            for root in part.objects:
                for element in root.iter():
                    if local_name(element.tag) == "txBody" and ppt_shown_by_powerpoint(element, part.parents):
                        yield child_elements(element, "p", ns=DRAWINGML_NS), rels

    if phrase_outgrows_seed(
        doc,
        expected,
        slide,
        lambda package, index: [paragraph_pieces(paragraphs)[0] for paragraphs, _rels in bodies(package, index)],
    ):
        return False
    occurrences = [
        [
            any(
                link_acts(link, rels)
                for link in child_elements(first_child(run, "rPr", ns=DRAWINGML_NS), "hlinkClick")
            )
            for _paragraph, run in occurrence
        ]
        for index in ppt_slide_indices(doc, slide)
        for paragraphs, rels in bodies(doc, index)
        for occurrence in phrase_occurrences(paragraphs, expected)
    ]
    if present:
        return any(occurrence and all(occurrence) for occurrence in occurrences)
    return bool(occurrences) and not any(any(occurrence) for occurrence in occurrences)


def check_ppt_hyperlink_external_kind(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """What a link outside the deck points at: a page, an address, a file.

    The three are told apart by the scheme the relationship records, so a
    mail link is not answered by "file" merely because it is not a web page.
    ``expected_target`` additionally compares the destination itself, with
    the scheme and any trailing slash ignored; a mail link is compared by the
    address it writes to, as :func:`external_target_matches` spells it.
    """
    kind = stated_choice(rule.params.get("expected_kind"), EXTERNAL_LINK_KINDS)
    target = str(rule.params.get("expected_target") or "")
    links = selected_links(doc, rule)
    if not kind or not links:
        return False
    for _index, link in links:
        relationship = ppt_hyperlink_relationship(doc, link)
        if ppt_external_link_kind(relationship) != kind:
            continue
        if target and not external_target_matches(
            kind, relationship.get("target", ""), target
        ):
            continue
        return True
    return False


def external_target_matches(kind: str, actual: object, expected: object) -> bool:
    """Whether a link outside the deck goes where a task names.

    A page or a file is compared whole by :func:`ppt_url_matches`. A mail link
    is compared by the recipients it writes to: without the ``mailto:``
    scheme, without the query that prefills a subject or body, with
    percent-escapes decoded and case folded, since mail is delivered to an
    address whatever its case. A link writing to nobody matches nothing.
    """
    if kind != "email":
        return ppt_url_matches(actual, expected)

    def recipients(value: object) -> str:
        text = re.sub(r"(?i)^mailto:", "", str(value or "").strip())
        return unquote(text.split("?", 1)[0]).strip().casefold()

    address = recipients(actual)
    return bool(address) and address == recipients(expected)


CLICKED_RUNS = ("r", "fld")
"""The text a link in run properties makes clickable: a run or a field. A
link in a paragraph's end mark or a list style's defaults marks no text."""


def link_destination(doc: OpenXmlPackage, link: PptLink) -> tuple[str, str, str]:
    """What a link does, as its action and the destination its relationship records."""
    relationship = ppt_hyperlink_relationship(doc, link)
    return (
        unqualified_attr(link.element, "action", "").strip().lower(),
        relationship.get("mode", ""),
        relationship.get("path", "") or relationship.get("target", ""),
    )


def slide_link_count(doc: OpenXmlPackage, slide: int) -> int:
    """How many links a reader can click on one slide.

    A link on an object is one link. Links in run properties are counted by
    the text they make clickable: PowerPoint splits one linked phrase into a
    run per language or format, each carrying its own copy of the link, so
    runs next to each other in a paragraph that go to the same place are one
    link. A link that does nothing (:func:`link_acts`) is not counted.
    """
    count = 0
    run_destinations: dict[ET.Element, tuple[str, str, str]] = {}
    for link in ppt_slide_links(doc, slide, trigger="click"):
        if not shown_link_acts(doc, link):
            continue
        holder = link.part.parents.get(link.element)
        holder_name = local_name(holder.tag) if holder is not None else ""
        if holder_name == "cNvPr":
            count += 1
            continue
        run = link.part.parents.get(holder) if holder_name == "rPr" else None
        if run is None or local_name(run.tag) not in CLICKED_RUNS:
            continue
        destination = link_destination(doc, link)
        paragraph = link.part.parents.get(run)
        siblings = list(paragraph) if paragraph is not None else []
        position = siblings.index(run) if run in siblings else 0
        previous = siblings[position - 1] if position else None
        if previous is None or run_destinations.get(previous) != destination:
            count += 1
        run_destinations[run] = destination
    return count


def check_ppt_hyperlink_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """How many links a slide carries, or the deck when no slide is named.

    A contents page is asked for this way: every entry has to be clickable,
    which is a count rather than any one destination. Links on the objects
    and links on the text inside them are counted alike, because both are
    what a reader can click, and they are counted as :func:`slide_link_count`
    does. Naming no slide counts the links of every slide together.
    """
    if rule.params.get("expected_count") is None:
        return False
    indices = ppt_slide_indices(doc, rule.params.get("slide"))
    return bool(indices) and ppt_rule_count_matches(
        sum(slide_link_count(doc, index) for index in indices), rule
    )


def check_ppt_theme_hyperlink_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colour the presentation's theme paints hyperlinks in."""
    element = HYPERLINK_COLORS.get(str(rule.params.get("state") or ""))
    expected = str(rule.params.get("expected_rgb") or "")
    if element is None or not expected:
        return False
    return any(
        run_color_matches(
            ppt_color_values(
                first_child(scheme, element, ns=DRAWINGML_NS),
                doc=doc,
                master_path=master_path,
            ),
            expected,
        )
        for master_path, scheme in master_color_schemes(doc)
    )


# ---------------------------------------------------------------------------
# Sections
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# The presentation and its show
# ---------------------------------------------------------------------------


def check_ppt_slide_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many slides a presentation holds."""
    return ppt_rule_count_matches(doc.ppt_slide_count(), rule)


def check_ppt_hidden_slide_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many slides a presentation keeps out of its show."""
    hidden = sum(
        1
        for path in doc.ppt_slide_paths()
        if boolean_value(unqualified_attr(doc.xml(path), "show", None)) is False
    )
    return ppt_rule_count_matches(hidden, rule)


def check_ppt_slide_hidden(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether one slide is kept out of the slide show.

    ``p:sld@show`` false hides the slide, and a slide stating nothing is
    shown. A position the deck does not reach is neither hidden nor shown.

    Asking for the slide to be shown also needs the seed, since deleting the
    hidden slide moves a shown one into its place, and putting a shown slide
    in front of it does too: the submission's slide at that position and the
    seed's slide there, wherever it now sits, all have to be shown
    (:func:`ppt_seed_guarded_slides`); the seed's slide there deleted or
    another put in its place leaves nothing to read. Asking for it to be
    hidden is not met by a hidden slide put in front of the seed's slide
    there (:func:`~.ppt_dom.ppt_slide_put_before_seed`).
    """
    expected = rule.boolean("expected_hidden", default=True)
    index = ppt_slide_index(rule.params.get("slide"))
    if expected is None or index is None:
        return False
    indices = [index]
    if expected and ppt_slide_put_before_seed(doc, index):
        return False
    if not expected:
        indices = ppt_seed_guarded_slides(doc, context, index, lambda package: ppt_slide_indices(package, index))
    if not indices or not all(ppt_slide_present(doc, position) for position in indices):
        return False
    return all(
        (boolean_value(unqualified_attr(doc.xml(doc.ppt_slide_path(position) or ""), "show", None)) is False)
        is expected
        for position in indices
    )


def addressed_slide_exists(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the deck reaches the slide the rule addresses: the slide it shows or hides."""
    return ppt_slide_present(doc, rule.params.get("slide"))


PPT_CORE_PROPERTIES_RELATIONSHIP = (
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
)
PPT_CORE_PROPERTIES = {
    "title": "title",
    "author": "creator",
    "subject": "subject",
    "keywords": "keywords",
}
"""The File > Info properties a task can name, as ``docProps/core.xml`` writes each:
the author is ``dc:creator``."""
PPT_KEYWORD_SEPARATORS = re.compile(r"[;,；，、\s]+")
"""What separates keywords: PowerPoint keeps the author's semicolons or commas,
and LibreOffice writes them back separated by spaces."""
PPT_DOCUMENT_PROPERTY_RELATIONS = ("equals", "contains")


def core_properties_root(doc: OpenXmlPackage) -> ET.Element | None:
    """The core properties part the package's own relationships name."""
    relationships = doc.xml("_rels/.rels")
    for relationship in relationships if relationships is not None else ():
        if relationship.attrib.get("Type", "") == PPT_CORE_PROPERTIES_RELATIONSHIP:
            return doc.xml(relationship.attrib.get("Target", "").lstrip("/"))
    return None


def check_ppt_document_property(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a document property the File > Info pane shows: title, author, subject, keywords.

    Keywords are compared as a set, split wherever a separator stands, so
    ``a; b`` and ``a b`` are the same two keywords; ``contains`` asks that
    the named keywords are among them. Every other property is compared as
    text, ``contains`` finding the text anywhere in it.
    """
    name = PPT_CORE_PROPERTIES.get(str(rule.params.get("property") or ""))
    expected = str(rule.params.get("expected_text") or "")
    relation = stated_choice(rule.params.get("relation"), PPT_DOCUMENT_PROPERTY_RELATIONS, "equals")
    if name is None or not norm_key(expected) or not relation:
        return False
    element = next(
        (child for child in child_elements(core_properties_root(doc)) if local_name(child.tag) == name),
        None,
    )
    actual = text_of_xml(element)
    if name == "keywords":
        stated = {key for part in PPT_KEYWORD_SEPARATORS.split(actual) if (key := norm_key(part))}
        wanted = {key for part in PPT_KEYWORD_SEPARATORS.split(expected) if (key := norm_key(part))}
        return bool(wanted) and (wanted == stated if relation == "equals" else wanted <= stated)
    return compare_text(actual, expected, Compare.EQUALS if relation == "equals" else Compare.CONTAINS)


def check_ppt_slide_aspect_ratio(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the shape of a presentation's slides."""
    expected = ASPECT_RATIOS.get(str(rule.params.get("expected_ratio") or "").strip())
    size = ppt_slide_size(doc)
    if expected is None or size is None:
        return False
    width, height = size
    return abs(width / height - expected) <= ASPECT_TOLERANCE


SHOW_MODE_ATTRIBUTES: dict[str, dict[str, Callable[[str], object]]] = {
    "browse": {"showScrollbar": xsd_boolean_value},
    "kiosk": {"restart": xsd_unsigned_int_value},
}
"""The attributes each show mode's element may carry, with the reader that
accepts a valid value of each; a ``showScrollbar`` spelled so that Office and
LibreOffice may read it differently is unreadable (:func:`xsd_boolean_value`)."""


def show_mode(doc: OpenXmlPackage) -> str:
    """How a presentation's show runs: ``present``, ``browse`` or ``kiosk``.

    The show properties state browsing or a kiosk with a child of their own;
    a deck stating neither, or no show properties at all, is presented by a
    speaker, which is the schema's default and what PowerPoint's Set Up Show
    dialog starts from.

    ``p:browse`` may state only ``showScrollbar`` and ``p:kiosk`` only
    ``restart``; one carrying anything else -- the show's own ``loop`` or
    ``showNarration``, which belong on ``p:showPr`` -- is not valid markup,
    and PowerPoint repairs the file rather than running the show that way.
    """
    show = ppt_show_pr(doc)
    for mode, attributes in SHOW_MODE_ATTRIBUTES.items():
        element = first_child(show, mode, ns=PRESENTATIONML_NS)
        if element is None:
            continue
        if all(
            name in attributes and attributes[name](value) is not None
            for name, value in element.attrib.items()
        ):
            return mode
    return "present"


def check_ppt_show_loop(doc: OpenXmlPackage) -> bool:
    """Check that a presentation's show repeats until it is stopped.

    A show browsed at a kiosk always loops -- PowerPoint greys out the loop
    option and restarts the show after the last slide -- so it repeats
    whether or not ``loop`` is also stated.
    """
    return (
        boolean_value(unqualified_attr(ppt_show_pr(doc), "loop", None)) is True
        or show_mode(doc) == "kiosk"
    )


def check_ppt_first_slide_hides_slide_number(doc: OpenXmlPackage) -> bool:
    """Check that the first slide shows no slide number.

    PowerPoint prints the number where the slide itself carries the
    slide-number placeholder or a slide-number field, so a first slide
    without either shows none however its layout's placeholders are set up.
    A field typed into an ordinary text box prints the number as surely as
    the placeholder does, and one in a text box on the layout or master is
    printed on the slide unless it hides background graphics
    (:func:`slide_number_fields`).
    """
    tree = ppt_shape_tree(doc, 1)
    return (
        tree is not None
        and not any(
            ppt_placeholder(shape)[0] == "sldNum" for shape in ppt_text_shapes(tree)
        )
        and next(slide_number_fields(doc, 1), None) is None
    )


def presentation_masters(doc: OpenXmlPackage) -> list[str]:
    """The master parts a presentation applies, in the order it lists them."""
    root = doc.xml("ppt/presentation.xml")
    rels = doc.rels("ppt/presentation.xml")
    paths = []
    for entry in child_elements(first_child(root, "sldMasterIdLst"), "sldMasterId"):
        path = rels.get(ns_attr(entry, REL_NS, "id", ""), {}).get("path", "")
        if path and doc.has(path):
            paths.append(path)
    return paths


def check_ppt_master_slide_number_bottom_center(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that a master puts its slide number at the bottom centre.

    A slide prints its number where the slide-number placeholder of the
    layout it applies sits, and a layout placeholder that states no position
    or alignment takes the master's. So the layouts the deck's slides apply
    are what is judged: every one of them carrying a slide-number
    placeholder has to print it at the bottom centre, and at least one has to
    carry one, since a slide whose layout has none shows no number. A layout
    moving the number elsewhere moves it on every slide built from it,
    whatever the master says. LibreOffice writes a master with no
    placeholders at all and states each one on every layout instead, which
    this reads the same way. Only when no slide applies a layout of the
    master is the master's own placeholder judged. A slide carrying a
    slide-number placeholder of its own prints the number where that one
    says, taking from its layout's and the master's what it leaves
    unstated, so each of those has to print it at the bottom centre too:
    moving the master's alone leaves such slides numbered where they were.

    Bottom centre is read against the slide's own size rather than a fixed
    measurement, so it means the same thing on a 4:3 and on a 16:9 deck: the
    placeholder's middle sits in the lowest third and across the middle third.
    The number itself has to be printed across the middle third too, which
    depends on how its paragraph aligns it: PowerPoint's own master
    right-aligns it, so a wide box moved to the middle still prints the
    number against its right edge. The placeholder has to hold a
    ``slidenum`` field, because typed text prints the same figure on every
    slide. Only a ``p:ph`` in the shape's ``p:nvSpPr/p:nvPr`` makes it a
    slide-number placeholder; one written anywhere else is not read by
    PowerPoint or LibreOffice.
    """
    index = ppt_slide_index(rule.params.get("master_index") or 1)
    masters = presentation_masters(doc)
    size = ppt_slide_size(doc)
    if index is None or size is None or index > len(masters):
        return False
    master_path = masters[index - 1]
    master_numbers = number_placeholders(ppt_part_shape_tree(doc, master_path))
    layouts = master_layouts_in_use(doc, master_path)
    if not layouts:
        return any(
            number_at_bottom_centre(doc, master_path, shape, [], size)
            for shape in master_numbers
        )
    inherited = master_numbers[:1]
    verdicts = [
        any(
            number_at_bottom_centre(doc, master_path, shape, inherited, size)
            for shape in numbers
        )
        for layout_path in layouts
        if (numbers := number_placeholders(ppt_part_shape_tree(doc, layout_path)))
    ]
    slides = [
        (number_placeholders(ppt_shape_tree(doc, slide)), number_placeholders(ppt_part_shape_tree(doc, layout_path)))
        for slide in range(1, doc.ppt_slide_count() + 1)
        if (layout_path := ppt_layout_path(doc, slide)) in layouts
    ]
    return (
        bool(verdicts)
        and all(verdicts)
        and all(
            number_at_bottom_centre(doc, master_path, shape, [*layout_numbers[:1], *inherited], size)
            for numbers, layout_numbers in slides
            for shape in numbers
            if number_fields(shape)
        )
    )


def number_placeholders(tree: ET.Element | None) -> list[ET.Element]:
    """The shapes of a layout or master that are its slide-number placeholder."""
    found = []
    for shape in ppt_text_shapes(tree):
        names = first_child(shape, "nvSpPr", ns=PRESENTATIONML_NS)
        declared = first_child(
            first_child(names, "nvPr", ns=PRESENTATIONML_NS), "ph", ns=PRESENTATIONML_NS
        )
        if declared is not None and unqualified_attr(declared, "type", "body") == "sldNum":
            found.append(shape)
    return found


def master_layouts_in_use(doc: OpenXmlPackage, master_path: str) -> list[str]:
    """The layouts of one master that the deck's slides apply, in slide order."""
    paths: list[str] = []
    for slide in range(1, doc.ppt_slide_count() + 1):
        layout_path = ppt_layout_path(doc, slide)
        if (
            layout_path
            and layout_path not in paths
            and ppt_related_part_path(doc, layout_path, "slideMaster") == master_path
        ):
            paths.append(layout_path)
    return paths


def number_fields(shape: ET.Element) -> list[ET.Element]:
    """The paragraphs of a placeholder that hold a ``slidenum`` field."""
    return [
        paragraph
        for paragraph in descendants(shape, "p")
        if any(
            unqualified_attr(field, "type", "") == "slidenum"
            for field in child_elements(paragraph, "fld", ns=DRAWINGML_NS)
        )
    ]


def number_at_bottom_centre(
    doc: OpenXmlPackage,
    master_path: str,
    shape: ET.Element,
    inherited: Sequence[ET.Element],
    size: tuple[int, int],
) -> bool:
    """Whether one slide-number placeholder prints its number at the bottom centre.

    ``inherited`` are the placeholders it takes what it leaves unstated from
    -- its position, its insets and its list style -- nearest first: a
    slide's takes from its layout's and the master's, a layout's from the
    master's, and the master's own from none.
    """
    slide_width, slide_height = size
    paragraphs = number_fields(shape)
    transform = next(
        (found for source in (shape, *inherited) if (found := ppt_transform(source)) is not None), None
    )
    if not paragraphs or transform is None:
        return False
    x, y, width, height = transform
    printed = number_extent(doc, master_path, shape, inherited, paragraphs, x, width)
    return (
        abs(2 * x + width - slide_width) <= slide_width / 3
        and 2 * y + height > slide_height * 4 / 3
        and printed is not None
        and all(slide_width <= 3 * edge <= 2 * slide_width for edge in printed)
    )


DEFAULT_SIDE_INSET = 91440
"""The left and right text inset ``a:bodyPr`` implies when it states none."""


def number_extent(
    doc: OpenXmlPackage,
    master_path: str,
    shape: ET.Element,
    inherited: Sequence[ET.Element],
    paragraphs: list[ET.Element],
    x: int,
    width: int,
) -> list[float] | None:
    """Where across the slide a slide-number placeholder prints its number.

    A number is short, so a paragraph aligned to one side prints it against
    that side of the text area inside the box's insets, a centred one at the
    area's middle, and a distributed one spreads it over the whole area, whose
    two edges are then both returned. An inset the placeholder leaves
    unstated is the nearest inherited placeholder's stating one. A text inset
    that is not a valid measurement answers None.
    """
    bodies = [
        first_child(
            first_child(source, "txBody", ns=PRESENTATIONML_NS), "bodyPr", ns=DRAWINGML_NS
        )
        for source in (shape, *inherited)
    ]
    insets = []
    for side in ("lIns", "rIns"):
        raw = next(
            (value for body in bodies if (value := unqualified_attr(body, side, None)) is not None),
            None,
        )
        inset = DEFAULT_SIDE_INSET if raw is None else dml_text_margin_value(raw)
        if inset is None:
            return None
        insets.append(inset)
    left, right = x + insets[0], x + width - insets[1]
    edges: list[float] = []
    for alignment in number_alignments(doc, master_path, shape, inherited, paragraphs):
        if alignment == "ctr":
            edges.append((left + right) / 2)
        elif alignment == "r":
            edges.append(right)
        elif alignment in ("dist", "thaidist"):
            edges.extend((left, right))
        else:
            edges.append(left)
    return edges


def number_alignments(
    doc: OpenXmlPackage,
    master_path: str,
    shape: ET.Element,
    inherited: Sequence[ET.Element],
    paragraphs: list[ET.Element],
) -> set[str]:
    """How the paragraphs holding a placeholder's slide-number field are aligned.

    Each resolves its alignment from its own properties, then the
    placeholder's list style, then the list styles of the placeholders it
    inherits from, nearest first, then the master's ``p:otherStyle``, and is
    left-aligned where none of them states one. The paragraphs of an
    inherited placeholder are its own text, not a style, so they align
    nothing on the placeholder taking from it.
    """
    list_styles = [
        first_child(
            first_child(source, "txBody", ns=PRESENTATIONML_NS), "lstStyle", ns=DRAWINGML_NS
        )
        for source in (shape, *inherited)
    ]
    other_style = first_child(
        first_child(doc.xml(master_path), "txStyles", ns=PRESENTATIONML_NS),
        "otherStyle",
        ns=PRESENTATIONML_NS,
    )
    alignments = set()
    for paragraph in paragraphs:
        level = ppt_paragraph_level(paragraph)
        holders = [
            holder
            for holder in (
                first_child(paragraph, "pPr", ns=DRAWINGML_NS),
                *(ppt_level_properties(style, level) for style in list_styles),
                ppt_level_properties(other_style, level),
            )
            if holder is not None
        ]
        alignments.add(ppt_alignment_value(ppt_resolved_attr(holders, "algn") or "l"))
    return alignments


# ---------------------------------------------------------------------------
# Where objects sit against each other and against the slide
#
# These compare the rectangle an object is drawn in, so a placeholder that
# keeps its layout's position is still somewhere, and a shape inside a group is
# where every enclosing group maps it (:func:`ppt_drawn_rectangle`). The shape
# itself answers for its text, not the group around it
# (:func:`answering_objects`).
# ---------------------------------------------------------------------------

RELATIVE_SIDES = ("above", "below", "left_of", "right_of")
SLIDE_REGIONS = (
    "top", "bottom", "left", "right",
    "top_left", "top_right", "bottom_left", "bottom_right", "center",
)
"""Where on a slide an object may be asked to sit. For a side, the object's
centre is past the midline and its edge on that side is within a quarter of the
slide of the slide's own edge -- it sits against that side, not merely on its
half. A corner is two sides at once, and the centre is the object's centre in
the middle third across and down."""
EDGE_REACH = 4
"""The fraction of the slide, one over this, an object's edge may stand from the
slide edge it is placed against."""
Z_ORDER_POSITIONS = ("back", "front", "behind", "in_front_of")


def placed_rectangles(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    descriptor: object,
) -> list[tuple[ET.Element, tuple[int, int, int, int]]]:
    """The objects a rule's slide draws that answer to a label, each with the area it covers on the slide.

    The area is the rectangle the object is drawn in, turned by the
    object's own ``rot`` (:func:`turned_bounds`): a bar turned upright covers
    an upright strip, wherever its unturned box would lie. A label naming
    nothing selects nothing, and nor does one more objects answer to than
    did in the seed (:func:`label_outgrows_seed`).
    """
    slide = ppt_slide_index(rule.params.get("slide"))
    if slide is None or not norm_key(descriptor) or label_outgrows_seed(doc, rule, descriptor):
        return []
    shapes, parents = answering_objects(doc, doc.ppt_slide_path(slide) or "", descriptor)
    return [
        (shape, turned_bounds(rectangle, ppt_rotation_degrees(shape) or 0.0))
        for shape in shapes
        if (rectangle := ppt_drawn_rectangle(doc, slide, shape, parents)) is not None
    ]


def turned_bounds(rectangle: tuple[int, int, int, int], degrees: float) -> tuple[int, int, int, int]:
    """The upright box a rectangle covers once turned ``degrees`` about its centre."""
    x, y, width, height = rectangle
    angle = math.radians(degrees)
    turned_width = abs(width * math.cos(angle)) + abs(height * math.sin(angle))
    turned_height = abs(width * math.sin(angle)) + abs(height * math.cos(angle))
    return (
        round(x + width / 2 - turned_width / 2),
        round(y + height / 2 - turned_height / 2),
        round(turned_width),
        round(turned_height),
    )


def nested(one: ET.Element, other: ET.Element, doc: OpenXmlPackage, slide: int) -> bool:
    """Whether one of two objects on a slide is a group the other is drawn inside."""
    parents = ppt_parent_index(ppt_shape_tree(doc, slide))
    return encloses(one, other, parents) or encloses(other, one, parents)


def side_gap(
    subject: tuple[int, int, int, int],
    anchor: tuple[int, int, int, int],
    side: str,
) -> int | None:
    """How far ``subject`` stands beyond ``anchor`` on one side, or None when it is not there.

    Being below something means starting under its bottom edge and overlapping
    it across, the way a caption sits under a picture; the same holds for the
    other three sides with the axes exchanged.
    """
    sx, sy, sw, sh = subject
    ax, ay, aw, ah = anchor
    if side in ("above", "below"):
        if not (sx < ax + aw and ax < sx + sw):
            return None
        gap = sy - (ay + ah) if side == "below" else ay - (sy + sh)
    else:
        if not (sy < ay + ah and ay < sy + sh):
            return None
        gap = sx - (ax + aw) if side == "right_of" else ax - (sx + sw)
    return max(gap, 0) if gap >= -CENTER_TOLERANCE_EMU else None


def check_ppt_shape_relative_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that one object sits above, below, or beside another."""
    side = stated_choice(rule.params.get("relation"), RELATIVE_SIDES)
    slide = ppt_slide_index(rule.params.get("slide"))
    max_gap = rule.number("max_gap_cm")
    if not side or slide is None or ("max_gap_cm" in rule.params and max_gap is None):
        return False
    anchors = placed_rectangles(doc, rule, rule.params.get("anchor_text"))
    for subject_shape, subject in placed_rectangles(doc, rule, rule.params.get("text")):
        for anchor_shape, anchor in anchors:
            if subject_shape is anchor_shape or nested(subject_shape, anchor_shape, doc, slide):
                continue
            gap = side_gap(subject, anchor, side)
            if gap is not None and (
                max_gap is None or gap <= max_gap * EMU_PER_CENTIMETER + CENTER_TOLERANCE_EMU
            ):
                return True
    return False


def check_ppt_shape_in_region(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which part of the slide an object sits in."""
    region = stated_choice(rule.params.get("region"), SLIDE_REGIONS)
    slide = ppt_slide_index(rule.params.get("slide"))
    size = ppt_slide_size(doc)
    if not region or slide is None or size is None:
        return False
    slide_width, slide_height = size
    for _shape, (x, y, width, height) in placed_rectangles(doc, rule, rule.params.get("text")):
        across = 2 * x + width - slide_width
        down = 2 * y + height - slide_height
        against = {
            "left": across < 0 and x <= slide_width / EDGE_REACH,
            "right": across > 0 and slide_width - (x + width) <= slide_width / EDGE_REACH,
            "top": down < 0 and y <= slide_height / EDGE_REACH,
            "bottom": down > 0 and slide_height - (y + height) <= slide_height / EDGE_REACH,
        }
        if region == "center":
            placed = abs(across) <= slide_width / 3 and abs(down) <= slide_height / 3
        else:
            placed = all(against[side] for side in region.split("_"))
        if placed:
            return True
    return False


def rectangles_overlap(
    one: tuple[int, int, int, int],
    other: tuple[int, int, int, int],
) -> bool:
    """Whether two rectangles share more than a tenth of a centimetre each way."""
    ox, oy, ow, oh = one
    px, py, pw, ph = other
    across = min(ox + ow, px + pw) - max(ox, px)
    down = min(oy + oh, py + ph) - max(oy, py)
    return across > CENTER_TOLERANCE_EMU and down > CENTER_TOLERANCE_EMU


def check_ppt_shapes_no_overlap(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that the named objects on a slide do not cover one another."""
    labels = rule.params.get("texts")
    slide = ppt_slide_index(rule.params.get("slide"))
    if slide is None or not isinstance(labels, list) or len(labels) < 2:
        return False
    named = [placed_rectangles(doc, rule, label) for label in labels]
    if not all(named):
        return False
    return not any(
        one_shape is not other_shape
        and not nested(one_shape, other_shape, doc, slide)
        and rectangles_overlap(one, other)
        for first, objects in enumerate(named)
        for later in named[first + 1:]
        for one_shape, one in objects
        for other_shape, other in later
    )


def check_ppt_shape_z_order(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where an object sits in the slide's stacking order.

    The shape tree lists objects back to front, and a group draws its members,
    in their own order, at its place in that list, so the tree read in
    document order is the order the slide is painted in
    (:func:`ppt_shown_objects`). An object is at the back when nothing but the
    groups it is drawn inside is painted before it, and at the front when
    nothing but its own members is painted after it; a group and a member of
    it are never stacked against each other.

    The slide's date, footer, slide-number and header placeholders
    (:data:`FURNITURE_PLACEHOLDERS`) are left out of back and front:
    LibreOffice writes them after every other object whatever was brought to
    the front, and they sit in the slide's margins, clear of its content.
    """
    position = stated_choice(rule.params.get("position"), Z_ORDER_POSITIONS)
    slide = ppt_slide_index(rule.params.get("slide"))
    relative = position in ("behind", "in_front_of")
    if not position or slide is None or relative != ("anchor_text" in rule.params):
        return False
    path = doc.ppt_slide_path(slide) or ""
    painted, parents = ppt_shown_objects(doc, path)
    order = {shape: place for place, shape in enumerate(painted)}

    def named(descriptor: object) -> list[ET.Element]:
        if not norm_key(descriptor) or label_outgrows_seed(doc, rule, descriptor):
            return []
        return answering_objects(doc, path, descriptor)[0]

    def stacked(others: list[ET.Element]) -> list[ET.Element]:
        return [
            other
            for other in others
            if unqualified_attr(declared_placeholder(other), "type", "") not in FURNITURE_PLACEHOLDERS
        ]

    subjects = named(rule.params.get("text"))
    if position == "back":
        return any(
            all(encloses(other, subject, parents) for other in stacked(painted[: order[subject]]))
            for subject in subjects
        )
    if position == "front":
        return any(
            all(encloses(subject, other, parents) for other in stacked(painted[order[subject] + 1:]))
            for subject in subjects
        )
    return any(
        (order[subject] < order[anchor]) if position == "behind" else (order[subject] > order[anchor])
        for subject in subjects
        for anchor in named(rule.params.get("anchor_text"))
        if subject is not anchor
        and not encloses(subject, anchor, parents)
        and not encloses(anchor, subject, parents)
    )


def check_ppt_connected_sequence(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that connectors join the named shapes one after another, like a flowchart.

    A connector counts only when it is attached to both shapes, which is what
    records the ids at its ends; one merely drawn between them stores only its
    own position. The way it leads is the way its arrow points
    (:func:`connector_flow`). Connectors and shapes inside groups count, and
    the copies in an ``mc:AlternateContent`` branch PowerPoint passes over do
    not. A label means the shape that says or is named exactly it, when one
    does, rather than every shape saying it as part of more
    (:func:`ppt_shapes_answering`), or the card such a text is laid on
    (:func:`label_carriers`), and one more shapes stand for than did
    on the seed's slide now at that position -- a copy saying it, wired to a
    copy of the next step behind the chart -- means none
    (:func:`~..rules_common.objects_outgrow_seed`).
    """
    labels = rule.params.get("texts")
    directed = rule.boolean("directed", default=True)
    slide = ppt_slide_index(rule.params.get("slide"))
    path = (doc.ppt_slide_path(slide) or "") if slide is not None else ""
    drawn = ppt_shown_objects(doc, path)[0]
    if not drawn or directed is None or not isinstance(labels, list) or len(labels) < 2:
        return False

    if any(norm_key(label) and objects_outgrow_seed(doc, connected_step_objects(doc, slide, label)) for label in labels):
        return False
    parents = ppt_shown_objects(doc, path)[1]
    ids = [label_carriers(doc, slide, drawn, parents, label) for label in labels]
    links = {
        connector_flow(doc, slide, connector)
        for connector in drawn
        if local_name(connector.tag) == "cxnSp"
    }
    return all(
        any(
            (start, end) in links or (not directed and (end, start) in links)
            for start in ids[step]
            for end in ids[step + 1]
        )
        for step in range(len(labels) - 1)
    )


def connector_flow(doc: OpenXmlPackage, slide: int, connector: ET.Element) -> tuple[str, str]:
    """The ids of the objects a connector leads from and to.

    A connector leads from its start (``a:stCxn``) to its end (``a:endCxn``),
    unless an arrowhead says otherwise: ``a:headEnd`` decorates the start and
    ``a:tailEnd`` the end, and an arrowhead on one end only points the flow
    into that end, whichever way the line was drawn. An end the connector's
    own ``a:ln`` does not state is the theme line's its ``p:style`` names.
    """
    start, end = connector_ends(connector)
    head, tail = (connector_arrowhead(doc, slide, connector, name) for name in ("headEnd", "tailEnd"))
    return (end, start) if head and not tail else (start, end)


def connector_arrowhead(doc: OpenXmlPackage, slide: int, connector: ET.Element, end: str) -> bool:
    """Whether one end of a connector's line is drawn with an arrowhead."""
    stated = first_child(
        first_child(first_child(connector, "spPr", ns=PRESENTATIONML_NS), "ln", ns=DRAWINGML_NS),
        end,
        ns=DRAWINGML_NS,
    )
    if stated is None:
        reference = first_child(
            first_child(connector, "style", ns=PRESENTATIONML_NS), "lnRef", ns=DRAWINGML_NS
        )
        index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
        master_path = ppt_slide_master_path(doc, slide) if index else ""
        styles = first_descendant(
            ppt_master_theme_root(doc, master_path) if master_path else None, "lnStyleLst"
        )
        lines = [child for child in (styles if styles is not None else ()) if local_name(child.tag) == "ln"]
        if index and index <= len(lines):
            stated = first_child(lines[index - 1], end, ns=DRAWINGML_NS)
    return unqualified_attr(stated, "type", "none") != "none"


# ---------------------------------------------------------------------------
# Where a paragraph sits in its text box
# ---------------------------------------------------------------------------

PARAGRAPH_POSITIONS = ("after", "before", "first", "last")


def check_ppt_paragraph_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where a paragraph sits among the paragraphs of its text box.

    Empty paragraphs are skipped, so a blank line left between two bullets
    does not separate them. The text, and the anchor text, may run through
    consecutive paragraphs, as a line feed typed inside a run does once
    LibreOffice saves it as a paragraph break (:func:`phrase_paragraph_spans`):
    such a place is first when its first paragraph is, last when its last
    one is, and follows the anchor when the anchor ends in the paragraph
    before its first. The text boxes the slide draws are read
    (:func:`shown_text_boxes`), and the text or the anchor shown in more
    places than the seed showed it selects nothing (:func:`phrase_outgrows_seed`).
    """
    position = stated_choice(rule.params.get("position"), PARAGRAPH_POSITIONS)
    slide = rule.params.get("slide")
    wanted = norm_key(rule.params.get("text"))
    anchor = norm_key(rule.params.get("anchor_text"))
    if not position or not wanted or (position in ("after", "before")) != bool(anchor):
        return False
    if any(phrase_outgrows_seed(doc, text, slide) for text in (wanted, anchor)):
        return False
    for index in ppt_slide_indices(doc, slide):
        for shape in shown_text_boxes(doc, index):
            said = [
                key for paragraph in descendants(shape, "p")
                if (key := norm_key(text_of_xml(paragraph)))
            ]
            anchors = phrase_paragraph_spans(said, anchor) if anchor else []
            for first, last in phrase_paragraph_spans(said, wanted):
                if (
                    (position == "first" and first == 0)
                    or (position == "last" and last == len(said) - 1)
                    or (position == "after" and any(end == first - 1 for _start, end in anchors))
                    or (position == "before" and any(start == last + 1 for start, _end in anchors))
                ):
                    return True
    return False


# ---------------------------------------------------------------------------
# What the deck says compared with the file it started from
#
# These read the seed through the rule context and fail without it: a rule
# about what an edit changed cannot be answered from the result alone.
# ---------------------------------------------------------------------------


TEXT_GRAPHICS = (DIAGRAM_NS, DRAWINGML_CHART_NS)
"""The graphic frames whose text is in a part they relate: a SmartArt graphic and a chart."""


def deck_paragraphs(doc: OpenXmlPackage) -> list[tuple[str, str]]:
    """Every paragraph every slide shows, as what it says (folded) and what it draws (:func:`~..rules_common.drawn_key`).

    The text boxes and table cells a slide shows are read paragraph by
    paragraph (:func:`ppt_slide_text_frames`) -- text in an object hidden in
    the Selection Pane is not on the slide, and a text box on the layout or
    the master is read on each slide drawing it -- and so are the shapes of
    a SmartArt graphic and a chart's titles, each line its own paragraph. A
    text box's runs nobody sees (:func:`run_letters_shown`), set at 1 pt or
    white on white, are left out of what it draws, and look-alike letters
    are read as the letters they draw.
    """
    found: list[tuple[str, str]] = []
    for index in range(1, doc.ppt_slide_count() + 1):
        for holder, body in ppt_slide_text_frames(doc, index):
            backdrop = ppt_backdrop_rgb(doc, index, holder) if local_name(holder.tag) == "sp" else None
            for paragraph in child_elements(body, "p", ns=DRAWINGML_NS):
                pieces = [piece for piece in child_elements(paragraph) if piece.tag in DRAWN_RUN_TAGS]
                said = norm_key("".join(text_of_xml(first_child(piece, "t", ns=DRAWINGML_NS)) for piece in pieces))
                drawn = "".join(
                    text_of_xml(first_child(piece, "t", ns=DRAWINGML_NS))
                    for piece in pieces
                    if local_name(holder.tag) != "sp" or run_letters_shown(doc, index, holder, paragraph, piece, backdrop)
                )
                if said:
                    found.append((said, drawn_key(drawn)))
        for part in ppt_slide_drawn_parts(doc, index):
            shown = set(ppt_shown_objects(doc, part.path)[0])
            for root in part.objects:
                for frame in root.iter(f"{{{PRESENTATIONML_NS}}}graphicFrame"):
                    data = first_descendant(frame, "graphicData")
                    if frame not in shown or unqualified_attr(data, "uri", "") not in TEXT_GRAPHICS:
                        continue
                    found.extend(
                        (key, drawn_key(line))
                        for text in doc._ppt_graphic_frame_texts(part.path, frame)
                        for line in text.split("\n")
                        if (key := norm_key(line))
                    )
    return found


def phrase_count(paragraphs: list[str], phrase: str, masked: str = "") -> int:
    """How many times a phrase occurs, not counting occurrences inside ``masked``."""
    return sum(
        (paragraph.replace(masked, "\0") if masked else paragraph).count(phrase)
        for paragraph in paragraphs
    )


def check_ppt_text_replaced(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a phrase was replaced by another everywhere the seed said it.

    Every paragraph the slides show is read (:func:`deck_paragraphs`), a
    chart's titles and a SmartArt graphic's shapes included, under both
    applications' readings of the graphics (:func:`~..ooxml.ppt_holds_as_shown`).
    The old phrase is left wherever a paragraph says it or draws it -- a
    letter swapped for a look-alike still draws it -- and the new phrase
    counts only where it is drawn, not in a 1 pt or white run nobody sees.
    """
    old = norm_key(rule.params.get("old_text"))
    new = norm_key(rule.params.get("new_text"))
    seed = context.seed_document() if context is not None else None
    if not old or not new or old == new or seed is None:
        return False
    # "cat" -> "cats" leaves "cat" inside every replacement, so what the new phrase
    # covers is not an occurrence left behind; "cats" -> "cat" has the seed say
    # "cat" inside every phrase to be replaced, which is not one it already said.
    masked = new if old in new else ""
    drawn_old, drawn_new = drawn_key(old), drawn_key(new)
    drawn_masked = drawn_new if drawn_old in drawn_new else ""
    seed_said = [said for said, _drawn in deck_paragraphs(seed)]
    replaced = phrase_count(seed_said, old, masked)
    already_said = phrase_count(seed_said, new, old if new in old else "")

    def done() -> bool:
        paragraphs = deck_paragraphs(doc)
        said = [key for key, _drawn in paragraphs]
        drawn = [key for _said, key in paragraphs]
        return (
            phrase_count(said, old, masked) == 0
            and phrase_count(drawn, drawn_old, drawn_masked) == 0
            and phrase_count(drawn, drawn_new) >= already_said + replaced
        )

    return replaced > 0 and ppt_holds_as_shown(doc, done)


DIGITS = re.compile(r"\d+")


def check_ppt_original_slides_retained(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a slide saying a text was added while the seed's slides were kept, in order.

    A slide is new when its text is the text of no slide in the seed and it is
    no seed slide edited (:func:`~.ppt_dom.ppt_seed_slide_at`) -- a seed slide
    outside ``seed_slides`` that another edit retitled is still that slide --
    and one of the new slides has to show ``new_slide_text``: that is what the
    task asked the added slide to say, and without it any blank slide would
    do. Slides are inserted, none deleted, so the deck has to hold the seed's
    slides and the added ones besides. Without the added slides the rule
    would hold for the seed itself, so it could not tell an edit from no
    edit. A slide's text is what each object on it says, in any
    order and without its footer placeholders (:func:`ppt_slide_signature`),
    so ``new_slide_text`` has to be shown by one object. Slides are matched
    with their numbers masked: a
    typed page counter reading "2 / 5" is rightly renumbered "2 / 6" once a
    slide is inserted, and that slide is still the seed's slide 2.
    """
    seed = context.seed_document() if context is not None else None
    added = rule.integer("min_added_slides", minimum=1) if "min_added_slides" in rule.params else 1
    new_text = norm_key(rule.params.get("new_slide_text"))
    if seed is None or added is None or not new_text:
        return False
    count = seed.ppt_slide_count()
    wanted = rule.params.get("seed_slides")
    if wanted is None:
        indices = list(range(1, count + 1))
    elif (
        isinstance(wanted, list)
        and wanted
        and all(type(index) is int and 1 <= index <= count for index in wanted)
    ):
        indices = sorted(set(wanted))
    else:
        return False
    said = [ppt_slide_signature(doc, index) for index in range(1, doc.ppt_slide_count() + 1)]
    slides = [DIGITS.sub("#", signature) for signature in said]
    seed_slides = {DIGITS.sub("#", ppt_slide_signature(seed, index)) for index in range(1, count + 1)}
    new_slides = [
        text
        for position, (text, signature) in enumerate(zip(said, slides), start=1)
        if signature not in seed_slides and ppt_seed_slide_at(seed, doc, position) is None
    ]
    if len(new_slides) < added or not any(new_text in text for text in new_slides):
        return False
    position = 0
    for index in indices:
        signature = DIGITS.sub("#", ppt_slide_signature(seed, index))
        while position < len(slides) and slides[position] != signature:
            position += 1
        if position == len(slides):
            return False
        position += 1
    return True


def check_ppt_slide_inserted_at(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a new slide showing a text stands at a position, the seed's slides kept in order around it.

    The deck is the seed with one slide inserted: it holds one slide more than
    the seed, the slide at ``position`` is no seed slide, edited or not
    (:func:`~.ppt_dom.ppt_seed_slide_at`), and shows ``new_slide_text``
    (:func:`~.ppt_dom.ppt_slide_signature`), and every other position holds a
    seed slide, the seed's slides in the seed's order. A slide added
    elsewhere, one put in place of a seed slide, or the other slides
    reordered fails. Without the seed the rule fails.
    """
    seed = context.seed_document() if context is not None else None
    position = rule.integer("position", minimum=1)
    new_text = norm_key(rule.params.get("new_slide_text"))
    if seed is None or position is None or not new_text:
        return False
    count = doc.ppt_slide_count()
    if count != seed.ppt_slide_count() + 1 or position > count:
        return False
    if ppt_seed_slide_at(seed, doc, position) is not None or new_text not in ppt_slide_signature(doc, position):
        return False
    origins = [ppt_seed_slide_at(seed, doc, place) for place in range(1, count + 1) if place != position]
    return origins == list(range(1, count))


def check_ppt_slide_moved(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that the seed slide showing a text was moved to a position, the other slides kept in order.

    The moved slide is the one seed slide that shows ``slide_text``
    (:func:`~.ppt_dom.ppt_slide_signature`). The deck holds as many slides as
    the seed, the slide at ``position`` is that seed slide, edited or not
    (:func:`~.ppt_dom.ppt_seed_slide_at`), and the other positions hold the
    seed's other slides in the seed's order. A text that no seed slide, or
    more than one, shows names no slide; a slide already at ``position`` in
    the seed is no move; a slide added, removed or copied fails. Without the
    seed the rule fails.
    """
    seed = context.seed_document() if context is not None else None
    position = rule.integer("position", minimum=1)
    wanted = norm_key(rule.params.get("slide_text"))
    if seed is None or position is None or not wanted:
        return False
    count = seed.ppt_slide_count()
    if doc.ppt_slide_count() != count or position > count:
        return False
    showing = [index for index in range(1, count + 1) if wanted in ppt_slide_signature(seed, index)]
    if len(showing) != 1 or showing[0] == position:
        return False
    moved = showing[0]
    expected = [index for index in range(1, count + 1) if index != moved]
    expected.insert(position - 1, moved)
    return [ppt_seed_slide_at(seed, doc, place) for place in range(1, count + 1)] == expected


def slide_drawing(doc: OpenXmlPackage, slide: int) -> list[tuple[str, str, str, str]]:
    """What each object a slide draws shows, in a stable order, for telling a copy of the slide from another.

    Each object the slide shows (:func:`~.ppt_dom.ppt_shown_objects`) but a
    group, whose members are read themselves, the date, footer and number
    placeholders (:data:`FURNITURE_PLACEHOLDERS`) and an empty placeholder:
    its kind, the words it draws (:func:`~.ppt_dom.ppt_drawn_words`, a
    chart's titles and a SmartArt graphic's shapes included, the slide
    number and date fields an application fills in left out), the images it
    draws (:func:`~.ppt_dom.ppt_object_media`) and, for a graphic frame, the
    kind of graphic and what its chart part caches -- so a copy that lost
    its chart, or whose chart names a part it does not have, draws
    something else.
    """
    path = doc.ppt_slide_path(slide) or ""
    found = []
    for shape in ppt_shown_objects(doc, path)[0]:
        kind = local_name(shape.tag)
        placeholder = ppt_placeholder(shape)[0]
        if kind == "grpSp" or placeholder in FURNITURE_PLACEHOLDERS:
            continue
        words = (
            drawn_key(_frame_signature(first_child(shape, "txBody", ns=PRESENTATIONML_NS)))
            if kind == "sp"
            else drawn_key(ppt_drawn_words(doc, path, shape))
        )
        if placeholder and kind == "sp" and not words:
            continue
        graphic = ""
        if kind == "graphicFrame":
            data = first_descendant(shape, "graphicData")
            chart = first_child(data, "chart", ns=DRAWINGML_CHART_NS)
            target = doc.rels(path).get(ns_attr(chart, REL_NS, "id", ""), {}).get("path", "") if chart is not None else ""
            graphic = unqualified_attr(data, "uri", "") + "\n" + (norm_key(text_of_xml(doc.xml(target))) if target and doc.has(target) else "")
        found.append((kind, words, ppt_object_media(doc, path, shape) or "", graphic))
    return sorted(found)


def check_ppt_slides_duplicate(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that two slides show the same text, pictures and graphics (:func:`slide_drawing`)."""
    first = rule.integer("first_slide", minimum=1)
    second = rule.integer("second_slide", minimum=1)
    count = doc.ppt_slide_count()
    if first is None or second is None or first == second or max(first, second) > count:
        return False
    drawing = slide_drawing(doc, first)
    return bool(drawing) and drawing == slide_drawing(doc, second)


# ---------------------------------------------------------------------------
# One piece of text formatted like another
# ---------------------------------------------------------------------------

FORMAT_PROPERTIES = (
    "font", "size", "bold", "italic", "underline", "color", "alignment", "bullet", "indent",
)
DEFAULT_TEXT_SIZE = "1800"
"""DrawingML's size for text nothing sizes: 18 points."""


def runs_showing(
    doc: OpenXmlPackage,
    slide: object,
    text: object,
) -> Iterator[FoundRun]:
    """Yield the slide, text box, paragraph, and each run rendering the text.

    Every run drawing some place the slides show the text, each once; see
    :func:`phrase_run_groups` for which runs those are.
    """
    seen: set[int] = set()
    for group in phrase_run_groups(doc, slide, text):
        for found in group:
            if id(found[3]) not in seen:
                seen.add(id(found[3]))
                yield found


def rendered_format(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
    name: str,
) -> object:
    """One property a run renders with, spelled so that equal renderings compare equal."""
    if name in ("alignment", "bullet", "indent"):
        holders = ppt_paragraph_properties(doc, slide, shape, paragraph)
        if name == "alignment":
            return ppt_alignment_value(ppt_resolved_attr(holders, "algn") or "l")
        if name == "indent":
            return (
                ppt_paragraph_level(paragraph),
                dml_text_indent_value(ppt_resolved_attr(holders, "marL")) or 0,
            )
        bullet = nearest_bullet(holders)
        if bullet is None:
            return None
        return local_name(bullet.tag), unqualified_attr(bullet, "char", ""), unqualified_attr(bullet, "type", "")
    holders = ppt_run_properties(doc, slide, shape, paragraph, run)
    if name == "font":
        # Both faces, whatever script the run's own text is in: two runs are
        # set alike when each would draw Latin and Chinese text in one face,
        # however the face is spelled (:func:`font_identity`).
        faces = [
            face
            for script in ("latin", "east_asian")
            for face in resolved_typefaces(doc, slide, shape, paragraph, run, script) or [""]
        ]
        return tuple(font_identity(face) for face in faces)
    if name == "size":
        return ppt_resolved_attr(holders, "sz") or DEFAULT_TEXT_SIZE
    if name in ("bold", "italic"):
        return boolean_value(ppt_resolved_attr(holders, name[0])) is True
    if name == "underline":
        return run_underline(holders, run)
    master_path, color_map = ppt_slide_master_path(doc, slide), ppt_slide_color_map(doc, slide)
    link_color = link_letter_color(run)
    if link_color is not None:
        return ppt_rendered_rgb(doc, master_path, link_color, color_map=color_map)
    fill = stated_fill(holders)
    if fill is None:
        # Letters nothing gives a fill are drawn in the theme's text colour.
        fill = DEFAULT_TEXT_COLOR
    if local_name(fill.tag) != "solidFill":
        # A gradient, a picture or No Fill on the letters: two runs look alike
        # when they state the same kind of fill in the same colours.
        return local_name(fill.tag), tuple(
            ppt_rendered_rgb(doc, master_path, color, color_map=color_map)
            for color in ppt_color_elements(fill)
        )
    color = next(iter(fill), None)
    return ppt_rendered_rgb(doc, master_path, color, color_map=color_map)


def formats_match(name: str, actual: object, expected: object) -> bool:
    """Whether a run renders one property the way the reference run does (:func:`rendered_format`).

    Colours agree within the tolerance every colour rule allows a channel
    (:data:`TINTED_COLOR_CHANNEL_TOLERANCE`): a theme swatch and the hex
    value it shows are one colour, though the two are rounded apart.
    """
    if name != "color":
        return actual == expected
    return colors_alike(actual, expected)


def colors_alike(actual: object, expected: object) -> bool:
    """Whether two rendered colours, or two fills of one kind in such colours, look alike."""
    if not isinstance(actual, tuple) or not isinstance(expected, tuple):
        return actual == expected
    fills = [bool(value) and isinstance(value[0], str) for value in (actual, expected)]
    if any(fills):
        return (
            all(fills)
            and actual[0] == expected[0]
            and len(actual[1]) == len(expected[1])
            and all(colors_alike(one, other) for one, other in zip(actual[1], expected[1]))
        )
    return ppt_rgb_close(actual, expected, TINTED_COLOR_CHANNEL_TOLERANCE)


def check_ppt_format_matches_reference(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a piece of text renders the way a reference piece does.

    Every run rendering the text has to match, because one run left in the
    old formatting still looks inconsistent. The reference is the first run
    rendering its own text.
    """
    names = rule.params.get("properties")
    slide = ppt_slide_index(rule.params.get("slide"))
    reference_slide = rule.params.get("reference_slide", slide)
    if (
        slide is None
        or not isinstance(names, list)
        or not names
        or not all(name in FORMAT_PROPERTIES for name in names)
        or not norm_key(rule.params.get("text"))
        or not norm_key(rule.params.get("reference_text"))
    ):
        return False
    reference = next(runs_showing(doc, reference_slide, rule.params.get("reference_text")), None)
    targets = list(runs_showing(doc, slide, rule.params.get("text")))
    if reference is None or not targets:
        return False
    expected = {name: rendered_format(doc, *reference, name) for name in names}
    return all(
        formats_match(name, rendered_format(doc, *target, name), expected[name])
        for target in targets
        if target[3] is not reference[3]
        for name in names
    )


# ---------------------------------------------------------------------------
# Footers and slide numbers the slides show
# ---------------------------------------------------------------------------

FOOTER_RELATIONS = ("contains", "equals")


def footer_slides(doc: OpenXmlPackage, rule: RuleDefinition) -> list[int] | None:
    """The slides a footer or slide-number rule addresses, or None when it cannot say."""
    skip_first = rule.boolean("skip_first_slide", default=False)
    if skip_first is None:
        return None
    return [
        index
        for index in ppt_slide_indices(doc, rule.params.get("slide"))
        if not (skip_first and index == 1)
    ]


def check_ppt_footer_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that every addressed slide shows a footer saying the text."""
    expected = norm_key(rule.params.get("expected_text"))
    relation = stated_choice(rule.params.get("relation"), FOOTER_RELATIONS, "contains")
    slides = footer_slides(doc, rule)
    if not expected or not relation or not slides:
        return False

    def shows_footer(index: int) -> bool:
        for shape in shown_text_boxes(doc, index):
            said = norm_key(ppt_shape_text(shape))
            if ppt_placeholder(shape)[0] == "ftr" and (
                said == expected if relation == "equals" else expected in said
            ):
                return True
        return False

    return all(shows_footer(index) for index in slides)


def slide_number_fields(
    doc: OpenXmlPackage,
    slide: int,
) -> Iterator[tuple[ET.Element, ET.Element, ET.Element]]:
    """Yield the text box, paragraph, and each slide-number field a slide shows.

    A field in a text box on the layout's or master's background graphics
    is drawn on the slide too (:func:`ppt_slide_drawn_parts`): a number
    typed into a text box on the master numbers every slide showing the
    master's graphics.
    """
    for part in ppt_slide_drawn_parts(doc, slide):
        for root in part.objects:
            for shape in root.iter(f"{{{PRESENTATIONML_NS}}}sp"):
                for paragraph in descendants(shape, "p"):
                    for field in child_elements(paragraph, "fld"):
                        if unqualified_attr(field, "type", "") == "slidenum":
                            yield shape, paragraph, field


def check_ppt_slide_number_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether the addressed slides each show their number.

    Asking for no number needs the seed, since deleting a numbered slide
    moves the next one into its position: the submission's slide at the
    addressed position is read only where it is the seed's slide there,
    edited or not, a slide the task added, or the seed's slide moved down by
    slides added before it, and a rule naming no slide follows every seed
    slide it addresses to wherever it now sits
    (:func:`ppt_seed_guarded_slides`), while deleting a text box holding the
    number may take the text around it too. A seed slide deleted that showed
    no number took none away.
    """
    expected = rule.boolean("expected_present", default=True)
    slides = footer_slides(doc, rule)
    if expected is None or not slides:
        return False
    if not expected:
        slides = ppt_seed_guarded_slides(
            doc,
            context,
            rule.params.get("slide"),
            lambda package: footer_slides(package, rule) or [],
            dropped_ok=lambda seed, index: next(slide_number_fields(seed, index), None) is None,
        )
        if not slides:
            return False
    return all(
        (next(slide_number_fields(doc, index), None) is not None) is expected
        for index in slides
    )


def check_ppt_slide_number_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour every slide number on the addressed slides renders in.

    A number whose colour nothing states renders in the theme's text colour.
    A theme slot the task names is the colour it paints on each slide
    (:func:`ppt_expected_rgb`). ``tolerance`` defaults to the per-channel
    window every other PPT colour rule allows, so a theme swatch a resave
    rounds a shade differently still answers.
    """
    tolerance = (
        rule.number("tolerance")
        if "tolerance" in rule.params
        else float(TINTED_COLOR_CHANNEL_TOLERANCE)
    )
    if tolerance is None or tolerance < 0:
        return False
    colors = []
    for index in ppt_slide_indices(doc, rule.params.get("slide")):
        expected = ppt_expected_rgb(rule.params.get("expected_color"), doc, index)
        if expected is None:
            return False
        master_path = ppt_slide_master_path(doc, index)
        color_map = ppt_slide_color_map(doc, index)
        for shape, paragraph, field in slide_number_fields(doc, index):
            fill = stated_fill(ppt_run_properties(doc, index, shape, paragraph, field))
            if fill is None:
                color = ET.Element(f"{{{DRAWINGML_NS}}}schemeClr", {"val": "tx1"})
            else:
                # A number set to a gradient or No Fill renders in no one colour.
                color = next(iter(fill), None) if local_name(fill.tag) == "solidFill" else None
            colors.append((ppt_rendered_rgb(doc, master_path, color, color_map=color_map), expected))
    return bool(colors) and all(ppt_rgb_close(color, wanted, tolerance) for color, wanted in colors)


RULE_SPECS: list[RuleSpec] = [
    # What the deck says
    RuleSpec("ppt_shape_text", check_ppt_shape_text, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_title_text", check_ppt_title_text),
    RuleSpec("ppt_slide_text_count", check_ppt_slide_text_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_shows_date", check_ppt_slide_shows_date),
    RuleSpec("ppt_slide_has_text", check_ppt_slide_has_text),
    # How the text is set
    RuleSpec("ppt_text_font", check_ppt_text_font),
    RuleSpec("ppt_text_font_differs", check_ppt_text_font_differs),
    RuleSpec("ppt_text_font_size", check_ppt_text_font_size),
    RuleSpec("ppt_text_bold", check_ppt_text_bold),
    RuleSpec("ppt_text_italic", check_ppt_text_italic),
    RuleSpec("ppt_text_underline", check_ppt_text_underline),
    RuleSpec("ppt_text_strike", check_ppt_text_strike),
    RuleSpec("ppt_text_baseline", check_ppt_text_baseline),
    RuleSpec("ppt_text_color", check_ppt_text_color),
    RuleSpec("ppt_text_highlight", check_ppt_text_highlight),
    RuleSpec("ppt_text_caps", check_ppt_text_caps),
    RuleSpec("ppt_text_vertical", check_ppt_text_vertical),
    RuleSpec("ppt_shape_shadow", check_ppt_shape_shadow),
    # How the paragraphs are laid out
    RuleSpec("ppt_paragraph_alignment", check_ppt_paragraph_alignment),
    RuleSpec("ppt_paragraph_level", check_ppt_paragraph_level),
    RuleSpec("ppt_paragraph_left_indent", check_ppt_paragraph_left_indent),
    RuleSpec("ppt_paragraph_special_indent", check_ppt_paragraph_special_indent),
    RuleSpec("ppt_paragraph_line_spacing", check_ppt_paragraph_line_spacing),
    RuleSpec("ppt_paragraph_spacing", check_ppt_paragraph_spacing),
    RuleSpec("ppt_shape_text_anchor", check_ppt_shape_text_anchor),
    RuleSpec("ppt_paragraph_bullet_color", check_ppt_paragraph_bullet_color),
    RuleSpec("ppt_paragraph_bullet_size", check_ppt_paragraph_bullet_size),
    RuleSpec("ppt_paragraph_bullet_start", check_ppt_paragraph_bullet_start),
    RuleSpec("ppt_theme_color_scheme", check_ppt_theme_color_scheme),
    RuleSpec("ppt_connector_endpoints", check_ppt_connector_endpoints),
    RuleSpec("ppt_paragraph_bullet", check_ppt_paragraph_bullet),
    RuleSpec("ppt_paragraph_auto_numbering", check_ppt_paragraph_auto_numbering),
    # Where the objects sit
    RuleSpec("ppt_shape_position", check_ppt_shape_position),
    RuleSpec("ppt_shape_centered", check_ppt_shape_centered),
    RuleSpec("ppt_shapes_share_top", check_ppt_shapes_share_top),
    RuleSpec("ppt_shape_geometry", check_ppt_shape_geometry),
    RuleSpec("ppt_shape_text_columns", check_ppt_shape_text_columns),
    RuleSpec("ppt_text_spacing", check_ppt_text_spacing),
    RuleSpec("ppt_shape_text_wrap", check_ppt_shape_text_wrap),
    RuleSpec("ppt_slide_size", check_ppt_slide_size),
    RuleSpec("ppt_shape_text_inset", check_ppt_shape_text_inset),
    RuleSpec("ppt_shape_text_autofit", check_ppt_shape_text_autofit),
    RuleSpec("ppt_slide_shape_count", check_ppt_slide_shape_count),
    RuleSpec("ppt_slide_objects_have_alt_text", check_ppt_slide_objects_have_alt_text),
    RuleSpec("ppt_wordart_text", check_ppt_wordart_text),
    RuleSpec("ppt_wordart_font_size", check_ppt_wordart_font_size),
    # Speaker notes
    RuleSpec("ppt_slide_notes_text", check_ppt_slide_notes_text, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_notes_empty", check_ppt_slide_notes_empty, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_comment_count", check_ppt_slide_comment_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_comment_text", check_ppt_slide_comment_text),
    # Hyperlinks
    RuleSpec("ppt_shape_hyperlink", check_ppt_shape_hyperlink, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_hyperlink_action", check_ppt_slide_hyperlink_action),
    RuleSpec("ppt_hyperlink_target_slide", check_ppt_hyperlink_target_slide),
    RuleSpec("ppt_hyperlink_show_action", check_ppt_hyperlink_show_action),
    RuleSpec("ppt_hyperlink_on_text", check_ppt_hyperlink_on_text),
    RuleSpec(
        "ppt_hyperlink_external_kind",
        check_ppt_hyperlink_external_kind,
    ),
    RuleSpec("ppt_hyperlink_count", check_ppt_hyperlink_count),
    RuleSpec("ppt_theme_hyperlink_color", check_ppt_theme_hyperlink_color),
    # Sections
    # The presentation and its show
    RuleSpec("ppt_slide_count", check_ppt_slide_count),
    RuleSpec("ppt_hidden_slide_count", check_ppt_hidden_slide_count),
    RuleSpec(
        "ppt_slide_hidden",
        check_ppt_slide_hidden,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=addressed_slide_exists,
    ),
    RuleSpec("ppt_document_property", check_ppt_document_property),
    RuleSpec("ppt_slide_aspect_ratio", check_ppt_slide_aspect_ratio),
    RuleSpec("ppt_show_loop", check_ppt_show_loop, adapter=RuleAdapter.DOCUMENT),
    RuleSpec(
        "ppt_first_slide_hides_slide_number",
        check_ppt_first_slide_hides_slide_number,
        adapter=RuleAdapter.DOCUMENT,
    ),
    RuleSpec(
        "ppt_master_slide_number_bottom_center",
        check_ppt_master_slide_number_bottom_center,
    ),
    # Where objects sit against each other and against the slide
    RuleSpec("ppt_shape_relative_position", check_ppt_shape_relative_position),
    RuleSpec("ppt_shape_in_region", check_ppt_shape_in_region),
    RuleSpec("ppt_shapes_no_overlap", check_ppt_shapes_no_overlap),
    RuleSpec("ppt_shape_z_order", check_ppt_shape_z_order),
    RuleSpec("ppt_connected_sequence", check_ppt_connected_sequence),
    RuleSpec("ppt_paragraph_position", check_ppt_paragraph_position),
    # Compared with the seed
    RuleSpec("ppt_text_replaced", check_ppt_text_replaced, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "ppt_original_slides_retained",
        check_ppt_original_slides_retained,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_inserted_at", check_ppt_slide_inserted_at, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_moved", check_ppt_slide_moved, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slides_duplicate", check_ppt_slides_duplicate),
    RuleSpec("ppt_format_matches_reference", check_ppt_format_matches_reference),
    # Footers and slide numbers
    RuleSpec("ppt_footer_text", check_ppt_footer_text),
    RuleSpec(
        "ppt_slide_number_present",
        check_ppt_slide_number_present,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_number_color", check_ppt_slide_number_color),
]
