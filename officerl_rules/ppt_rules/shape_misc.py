#!/usr/bin/env python3
"""Presentation shape geometry, formatting, and relationship rules.

Every rule in this module selects an OOXML object first and then reads one
property from that object. Historical scorer method names, gallery labels,
and positional parameter layouts are translated only by the frozen-corpus
snapshot tool; they are not part of the live rule interface.
"""
from __future__ import annotations

import colorsys
import operator
import xml.etree.ElementTree as ET
from collections.abc import Callable
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    DRAWINGML_NS,
    EMU_PER_CENTIMETER,
    EMU_PER_DEGREE,
    EMU_PER_POINT,
    PRESENTATIONML_NS,
    REL_NS,
    Compare,
    OpenXmlPackage,
    _ppt_hidden,
    child_elements,
    descendants,
    dml_text_font_size_value,
    first_child,
    first_descendant,
    local_name,
    numbers_close,
    text_of_xml,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    CENTIMETER_TOLERANCE,
    DEGREE_TOLERANCE,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    THOUSANDTH_PERCENT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    check_office_student_file_exists,
    compare_color,
    compare_font,
    compare_text,
    norm_key,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
    SeenObject,
    stated_choice,
)
from .ppt_dom import (
    paragraph_pieces,
    phrase_occurrences,
    placeholder_kind_level,
    PPT_LINE_DASHES,
    COLOR_CHANGING_MODIFIERS,
    ppt_slide_present,
    ppt_blip_transparency_percent,
    ppt_color_elements,
    ppt_color_values,
    ppt_colors_answer,
    ppt_body_words,
    ppt_drawn_rectangle,
    ppt_drawn_words,
    ppt_effect_shows,
    ppt_fill_opacities,
    ppt_label_level,
    ppt_name_level,
    ppt_object_media,
    ppt_layout_path,
    ppt_link_reaches,
    ppt_master_theme_root,
    ppt_parent_index,
    ppt_placeholder,
    ppt_placeholder_shape,
    ppt_related_part_path,
    ppt_paint_color_values,
    ppt_rendered_rgb,
    ppt_rgb_close,
    ppt_resolved_attr,
    ppt_seed_guarded_slides,
    ppt_slide_indices,
    ppt_run_properties,
    ppt_scene_turned,
    ppt_shape_matches_type,
    ppt_shape_answers_to,
    ppt_shape_effect_list,
    ppt_shape_own_labels,
    ppt_shape_property_holders,
    ppt_shown_by_powerpoint,
    ppt_shown_objects,
    ppt_slide_color_map,
    ppt_slide_index,
    ppt_slide_links,
    ppt_hyperlink_relationship,
    ppt_slide_master_path,
    ppt_slide_root,
    VISIBLE_FILL_ELEMENTS,
)
from .text_slide import DEFAULT_TEXT_SIZE, guarded_slide_indices, resolved_typefaces, run_fill_colors, text_scripts


FILL_TAGS = {
    "solid": "solidFill",
    "gradient": "gradFill",
    "pattern": "pattFill",
    "picture": "blipFill",
    "none": "noFill",
}

EFFECT_TAGS = {
    "shadow": {"outerShdw", "innerShdw", "prstShdw"},
    "reflection": {"reflection"},
    "glow": {"glow"},
    "soft_edge": {"softEdge"},
    "bevel": {"bevelT", "bevelB"},
    "three_d": {"scene3d", "sp3d"},
}


SHAPE_FILL_CHOICES = (*VISIBLE_FILL_ELEMENTS, "noFill", "grpFill")
"""Every fill a shape's ``p:spPr`` can state; any one of them replaces the
fill its style reference would give."""

STYLE_NO_FILL_INDICES = (0, 1000)
"""The ``a:fillRef@idx`` values that name no theme fill; ``a:lnRef@idx`` 0 names
no theme line."""


# ---------------------------------------------------------------------------
# Finding shapes
# ---------------------------------------------------------------------------


def _slide_colors_match(
    doc: OpenXmlPackage,
    slide: object,
    element: ET.Element | None,
    expected: object,
    placeholder: ET.Element | None = None,
) -> bool:
    """Whether a colour under an element on a slide renders as the expected one.

    A theme colour is resolved through the slide master's colour map and
    theme, with its lightening and darkening applied, so a swatch picked from
    the theme answers to the hex value it shows; and a task naming a theme
    slot is answered by the hex that slot renders as (:func:`ppt_colors_answer`).

    ``placeholder`` is the colour a style reference names, when ``element``
    is the theme style it selects. A ``phClr`` colour of that style renders as
    ``placeholder`` with the style's modifiers applied, and answers to that
    rendered colour alone: a theme line shaded to 95% is not the accent it
    shades, and a theme gradient's colours are its stops' tints. Those are
    the colours LibreOffice writes out as ``a:srgbClr`` when it saves a
    shape drawn from its style, so either encoding of one look answers
    alike. (Which accent a style is coloured by is :func:`check_ppt_shape_style`'s
    question.)
    """
    master_path = ppt_slide_master_path(doc, slide)
    color_map = _slide_color_map(doc, slide)
    values: list[str] = []
    for color in ppt_color_elements(element):
        if local_name(color.tag) == "schemeClr" and unqualified_attr(color, "val", "") == "phClr":
            values.extend(
                ppt_paint_color_values(doc, master_path, color, placeholder, color_map=color_map)
            )
        else:
            values.extend(
                ppt_color_values(color, doc=doc, master_path=master_path, color_map=color_map)
            )
    return ppt_colors_answer(values, expected, doc, master_path, color_map=color_map)


def _slide_color_map(doc: OpenXmlPackage, slide: object) -> ET.Element | None:
    """The colour map a slide's scheme colours go through (:func:`ppt_slide_color_map`)."""
    index = ppt_slide_index(slide)
    return ppt_slide_color_map(doc, index) if index is not None else None


def _shape_candidates(
    doc: OpenXmlPackage,
    slide: object,
    label: object = "",
) -> list[ET.Element]:
    """Return the objects a slide draws, or the one a label names (:func:`_unique_shape`)."""
    shapes = _slide_shown_shapes(doc, slide)
    wanted = str(label or "").strip()
    if not wanted:
        return shapes
    shape = _labelled_among(doc, slide, shapes, wanted)
    return [shape] if shape is not None else []


def _unique_shape(doc: OpenXmlPackage, slide: object, label: object) -> ET.Element | None:
    """Return the one object a slide draws that a label names, by its own text before its name.

    Only the objects the slide shows are candidates (:func:`ppt_shown_objects`):
    the copy of an object in an ``mc:AlternateContent`` branch PowerPoint passes
    over is not on the slide, and would otherwise make its name ambiguous.
    """
    return _labelled_among(doc, slide, _slide_shown_shapes(doc, slide), label)


def _label_rank(shape: ET.Element, wanted: str) -> int:
    """How closely a shape answers to a folded label: 4 its visible text is the
    label, 3 its name is, 2 both its text and its name say it, 1 one of them
    does, 0 neither.

    Its text (:func:`ppt_body_words`) says the label as a phrase inside it
    (:func:`ppt_label_level`), its name as whole words of the name as
    recorded (:func:`ppt_name_level`), so "Title" is not said by "Subtitle 2";
    its alternative text counts as a name. A placeholder's name is the one
    PowerPoint gives its kind (:func:`placeholder_kind_level`), never the name
    it records, which LibreOffice replaces with "PlaceHolder N" when it saves
    (:func:`ppt_shape_own_labels`).
    """
    text = norm_key(ppt_body_words(first_child(shape, "txBody", ns=PRESENTATIONML_NS)))
    text_level = ppt_label_level(wanted, text) if text else 0
    name_level = max(
        (ppt_name_level(wanted, name) for name in ppt_shape_own_labels(shape) if name),
        default=0,
    )
    name_level = max(name_level, placeholder_kind_level(shape, wanted))
    if text_level == 2:
        return 4
    if name_level == 2:
        return 3
    return bool(text_level) + bool(name_level)


def _unique_among(shapes: list[ET.Element], label: object) -> ET.Element | None:
    """The one shape of ``shapes`` a label names, or ``None`` when it names none or several.

    A shape whose own visible text is the label is the one meant, then a shape
    whose name is the label, and only then a shape whose text or name says it
    as part of a longer label -- so "Logo" is the shape named "Logo", not the
    caption "New logo unveiled", and "Gate A" is the shape that says exactly
    that, not the text box "Gate A opens at 9:00" beside it. Among partial
    matches a shape both named and labelled with it is meant over one that
    only mentions it: "Port City" is the card named "Supporter card Port City"
    whose text says it, not its shadow shape named "... Port City shadow". A
    partial match never cuts a number short ("Box 1" is not "Box 10",
    :func:`ppt_label_level`). The best level must be held by one shape alone.
    """
    wanted = norm_key(label)
    if not wanted:
        return None
    ranked = [(shape, _label_rank(shape, wanted)) for shape in shapes]
    best = max((rank for _shape, rank in ranked), default=0)
    if not best:
        return None
    winners = [shape for shape, rank in ranked if rank == best]
    return winners[0] if len(winners) == 1 else None


def _labelled_among(
    doc: OpenXmlPackage, slide: object, shapes: list[ET.Element], label: object
) -> ET.Element | None:
    """The one shape of ``shapes``, the objects ``slide`` draws, that a label names
    (:func:`_unique_among`), unless the submission added objects answering it.

    A shape whose text is exactly the label outranks one whose text only
    mentions it, so a 1 pt text box saying the label, added beside the callout
    the task is about, would be the shape every property is read from while the
    callout is left as it was; and a copy drawn behind the card under the
    card's name is picked once the card is renamed, which nobody sees, or once
    a letter of its text is swapped for a look-alike. So the objects standing
    for the seed's shape are counted (:func:`objects_outgrow_seed`): each one
    answering the label as closely as the seed's shape did, by its text or its
    name, and each one that is a seed shape that answered, kept -- saying what
    it said, or drawn where it was (:func:`_seen_objects`). Where the slide has
    more of them than the seed's slide now at that position did, which one the
    task means is not settled and the label names none. An object added with
    the label inside a longer name answers less closely and, saying and placed
    otherwise, is never counted in the seed's shape's place.
    """
    shape = _unique_among(shapes, label)
    if shape is None or objects_outgrow_seed(doc, _seen_objects(doc, slide, norm_key(label))):
        return None
    return shape


def _seen_objects(doc: OpenXmlPackage, slide: object, wanted: str) -> Callable[[OpenXmlPackage], list[SeenObject]]:
    """What each object a slide draws shows, for a package, with how closely it answers a folded label.

    The submission's slide at ``slide`` is read in ``doc``, with the places the seed's slide there
    now sits, and in the seed the seed's slides they are (:func:`guarded_slide_indices`): a copy of
    the slide put in front of it is weighed with the slide it copies. Each object is its kind, the
    rectangle it is drawn in (:func:`ppt_drawn_rectangle`), the words it draws
    (:func:`ppt_drawn_words`) and the images it draws (:func:`ppt_object_media`).
    """

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        if ppt_slide_index(slide) is None:
            return []
        found: list[SeenObject] = []
        for index in guarded_slide_indices(package, doc, slide):
            drawn = _slide_drawn_objects(package, index)
            if drawn is None:
                continue
            shapes, parents = drawn
            path = package.ppt_slide_path(index) or ""
            found.extend(
                SeenObject(
                    _label_rank(shape, wanted),
                    local_name(shape.tag),
                    _seen_place(ppt_drawn_rectangle(package, index, shape, parents)),
                    ppt_drawn_words(package, path, shape),
                    ppt_object_media(package, path, shape),
                )
                for shape in shapes
            )
        return found

    return objects


def _seen_place(rectangle: tuple[int, int, int, int] | None) -> tuple[int, int, int, int] | None:
    """The rectangle an object is drawn in, for telling where it is: a straight line, drawn in a
    rectangle with no height or no width, is given a point's thickness, so a line left where it
    was is told to be there as a box is."""
    if rectangle is None:
        return None
    x, y, width, height = rectangle
    return x, y, max(width, EMU_PER_POINT), max(height, EMU_PER_POINT)


RECTANGLE_MEASURES = {
    "left": ((1, 0), (0, 0)),
    "top": ((0, 0), (1, 0)),
    "width": ((0, 1), (0, 0)),
    "height": ((0, 0), (0, 1)),
    "right": ((1, 1), (0, 0)),
    "bottom": ((0, 0), (1, 1)),
    "horizontal_center": ((1, 0.5), (0, 0)),
    "vertical_center": ((0, 0), (1, 0.5)),
}
"""Each measure a rule names, as how much of a drawn rectangle's
``((x, cx), (y, cy))`` it adds up: its left edge is ``x``, its right edge
``x + cx``, its horizontal centre ``x + cx / 2``. These are the edges and
centres PowerPoint's Align commands line objects up by."""


def _drawn_measure_cm(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    parents: dict[ET.Element, ET.Element],
    measure: object,
) -> float | None:
    """One measure of the rectangle a shape is drawn in on the slide, in centimetres.

    A shape inside a group states its rectangle in the group's child
    coordinates, and a placeholder may state none and take its layout's, so
    the measure is of the rectangle :func:`ppt_drawn_rectangle` resolves --
    where the audience sees the shape -- not of the numbers its own
    ``a:xfrm`` holds.
    """
    weights = RECTANGLE_MEASURES.get(str(measure).strip().lower())
    rectangle = ppt_drawn_rectangle(doc, slide, shape, parents)
    if weights is None or rectangle is None:
        return None
    x, y, width, height = rectangle
    (x_weight, width_weight), (y_weight, height_weight) = weights
    total = x_weight * x + width_weight * width + y_weight * y + height_weight * height
    return total / EMU_PER_CENTIMETER


# ---------------------------------------------------------------------------
# Size and distribution
# ---------------------------------------------------------------------------


def check_ppt_shape_measure(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one uniquely named shape measure in centimeters."""
    slide = rule.params["slide"]
    root = ppt_slide_root(doc, slide)
    shape = _unique_shape(doc, slide, rule.params["shape_name"])
    if shape is None:
        return False
    actual = _drawn_measure_cm(
        doc, slide, shape, ppt_parent_index(root), rule.params["measure"]
    )
    expected = rule.params["expected_cm"]
    return actual is not None and numbers_close(
        actual,
        expected,
        CENTIMETER_TOLERANCE,
    )


def _named_shape_measures(
    doc: OpenXmlPackage,
    slide: int,
    names: object,
    measure: str,
) -> list[float] | None:
    """Return one measure for each unique shape name, preserving name order.

    None unless every name names one shape and each names a different one:
    two names that land on the same shape measure it against itself, which
    lines up nothing.
    """
    if not isinstance(names, list) or not names:
        return None
    root = ppt_slide_root(doc, slide)
    parents = ppt_parent_index(root)
    shapes = [_unique_shape(doc, slide, name) for name in names]
    if len({id(shape) for shape in shapes}) != len(shapes):
        return None
    values: list[float] = []
    for shape in shapes:
        actual = (
            _drawn_measure_cm(doc, slide, shape, parents, measure)
            if shape is not None
            else None
        )
        if actual is None:
            return None
        values.append(actual)
    return values


def check_ppt_shapes_same_measure(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that every named shape has the same requested measure."""
    values = _named_shape_measures(
        doc,
        rule.params["slide"],
        rule.params["shape_names"],
        rule.params["measure"],
    )
    return (
        values is not None
        and len(values) >= 2
        and max(values) - min(values) <= CENTIMETER_TOLERANCE
    )


def check_ppt_shapes_evenly_distributed(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check equal edge-to-edge gaps between named shapes on one axis.

    The shapes have to be laid out side by side: shapes stacked over one
    another overlap by the same amount, but they are piled up, not
    distributed, so a negative gap fails.
    """
    measures = {
        "horizontal": ("left", "width"),
        "vertical": ("top", "height"),
    }.get(rule.params["axis"])
    names = rule.params["shape_names"]
    if measures is None or not isinstance(names, list) or len(names) < 3:
        return False
    position_measure, extent_measure = measures
    slide = rule.params["slide"]
    root = ppt_slide_root(doc, slide)
    parents = ppt_parent_index(root)
    bounds: list[tuple[float, float]] = []
    for name in names:
        shape = _unique_shape(doc, slide, name)
        if shape is None:
            return False
        position = _drawn_measure_cm(doc, slide, shape, parents, position_measure)
        extent = _drawn_measure_cm(doc, slide, shape, parents, extent_measure)
        if position is None or extent is None:
            return False
        bounds.append((position, position + extent))
    ordered = sorted(bounds)
    gaps = [
        ordered[index + 1][0] - ordered[index][1]
        for index in range(len(ordered) - 1)
    ]
    return (
        min(gaps) >= -CENTIMETER_TOLERANCE
        and max(gaps) - min(gaps) <= CENTIMETER_TOLERANCE
    )


# ---------------------------------------------------------------------------
# Comparing two runs of text
# ---------------------------------------------------------------------------


class _ComparedRun(NamedTuple):
    """One run a comparison rule names, with what decides how it renders."""

    slide: int
    shape: ET.Element
    paragraph: ET.Element
    run: ET.Element


def _slide_paragraphs(doc: OpenXmlPackage, slide: int) -> list[tuple[ET.Element, ET.Element]]:
    """The paragraphs a slide draws, each with the text shape it is in, or the
    graphic frame of the table whose cell holds it.

    The shape has to be one the slide draws (:func:`_slide_drawn_objects`), and
    the paragraph one PowerPoint draws in it (:func:`ppt_shown_by_powerpoint`).
    """
    root = ppt_slide_root(doc, slide)
    if root is None:
        return []
    parents = ppt_parent_index(root)
    drawn = {id(shape) for shape in _slide_shown_shapes(doc, slide)}
    paragraphs = []
    for paragraph in descendants(root, "p"):
        shape = parents.get(paragraph)
        while shape is not None and local_name(shape.tag) not in ("sp", "graphicFrame"):
            shape = parents.get(shape)
        if shape is not None and id(shape) in drawn and ppt_shown_by_powerpoint(paragraph, parents):
            paragraphs.append((shape, paragraph))
    return paragraphs


def _phrase_places(
    paragraphs: list[tuple[ET.Element, ET.Element]], wanted: str
) -> list[list[tuple[ET.Element, ET.Element, ET.Element]]]:
    """Each place a folded text is shown among some paragraphs, as the shape, paragraph
    and run drawing each part of it (:func:`phrase_occurrences`)."""
    return [
        [(shape, paragraph, run) for paragraph, run in occurrence]
        for shape, paragraph in paragraphs
        for occurrence in (phrase_occurrences([paragraph], wanted) if wanted else [])
    ]


def _two_phrases(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> tuple[list[_ComparedRun], list[_ComparedRun]] | None:
    """Return the runs drawing each of the two texts a comparison rule names, each with its slide, shape and paragraph.

    A text is found within one paragraph, across however many runs draw it
    (:func:`phrase_occurrences`): PowerPoint splits a phrase where its
    formatting changes, and LibreOffice saves text mixing Chinese and Latin
    as one run per script, so ``2024年销售额`` comes back as ``2024`` and
    ``年销售额``. The first place whose runs say exactly the text, folded for
    case and whitespace, names it, and only when none does the first place
    showing it among more; otherwise a label such as ``BRIEF`` would select
    an earlier sentence that merely mentions "briefs". Only paragraphs the
    slide draws are read (:func:`_slide_paragraphs`).

    A text shown in more places on the slide than on the seed's slide now at
    that position names none (:func:`phrase_places_outgrow_seed`, over the
    slides :func:`guarded_slide_indices` weighs): a 1 pt copy
    of it, run by run exactly the text, would otherwise be read in place of the
    sentence the task is about, and setting the copy would compare as setting
    the text. A sentence of the seed's that stopped saying the text while
    looking the same -- a letter swapped for a look-alike -- still counts.
    """
    slide = ppt_slide_index(rule.params["slide"])
    if slide is None or ppt_slide_root(doc, slide) is None:
        return None
    paragraphs = _slide_paragraphs(doc, slide)

    def texts(package: OpenXmlPackage) -> list[str]:
        return [
            paragraph_pieces([paragraph])[0]
            for position in guarded_slide_indices(package, doc, slide)
            for _shape, paragraph in _slide_paragraphs(package, position)
        ]

    def located(text: object) -> list[_ComparedRun] | None:
        wanted = norm_key(text)
        places = [
            [_ComparedRun(slide, shape, paragraph, run) for shape, paragraph, run in place]
            for place in _phrase_places(paragraphs, wanted)
        ]
        if places and phrase_places_outgrow_seed(doc, wanted, texts):
            return None
        exact = (
            place for place in places
            if "".join(norm_key(text_of_xml(found.run)) for found in place) == wanted
        )
        return next(exact, places[0] if places else None)

    first, second = located(rule.params["first_text"]), located(rule.params["second_text"])
    return (first, second) if first and second else None


def _phrase_value(values: list[object], same: Callable[[object, object], bool]) -> object | None:
    """The one value every run drawing a text renders it with, or None.

    A text whose runs are set differently -- one word enlarged, the rest
    not -- is set in no one way, so it is neither the same as another text
    nor different from it; nor is one whose run has no value to read.
    """
    if not values or any(value is None or value == "" for value in values):
        return None
    return values[0] if all(same(values[0], value) for value in values[1:]) else None


def _same_font(first: object, second: object) -> bool:
    """Whether two typefaces are one face, however each is spelled (:func:`compare_font`)."""
    return compare_font(str(first), str(second), Compare.EQUALS)


def _same_color(first: object, second: object) -> bool:
    """Whether two rendered colours are one, within :data:`TINTED_COLOR_CHANNEL_TOLERANCE` per channel."""
    return norm_key(first) == norm_key(second) or compare_color(
        str(first), str(second), channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE
    )


def check_ppt_two_run_font_same(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether two texts render one script's characters in the same typeface.

    Each run's face is the one it renders in (:func:`resolved_typefaces`):
    the nearest of its own properties, its paragraph's, its shape's and
    placeholders' list styles and the deck's text styles to state one, else
    the theme font its placeholder takes. A face naming a theme font
    (``+mn-lt``) is the face the slide master's theme puts in that slot, so
    a run set in the theme's body font and one naming that font outright are
    set alike. A run's face for a script draws only that script's
    characters, so the runs of a text holding such characters answer
    (:func:`text_scripts`): the ``年销售额`` LibreOffice splits from
    ``2024年销售额`` shows no Latin face. A text with none of them is read in
    every run. The runs that answer have to agree (:func:`_phrase_value`).
    """
    phrases = _two_phrases(doc, rule)
    if phrases is None:
        return False
    script = rule.params["font_script"]

    def phrase_font(found: list[_ComparedRun]) -> object | None:
        drawing = [entry for entry in found if script in text_scripts(text_of_xml(entry.run))] or found
        return _phrase_value(
            [next(iter(resolved_typefaces(doc, *entry, script)), "") for entry in drawing], _same_font
        )

    first_font, second_font = (phrase_font(found) for found in phrases)
    if first_font is None or second_font is None:
        return False
    return _same_font(first_font, second_font) is rule.params["expected_same"]


def check_ppt_two_run_font_size_same(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether two texts render at the same size.

    Each run's size is the nearest its chain of properties states
    (:func:`ppt_run_properties`), and 18 points when nothing along it does
    (:data:`DEFAULT_TEXT_SIZE`). Every run drawing a text has to render it
    at one size (:func:`_phrase_value`).
    """
    phrases = _two_phrases(doc, rule)
    if phrases is None:
        return False
    first_size, second_size = (
        _phrase_value(
            [
                dml_text_font_size_value(
                    ppt_resolved_attr(ppt_run_properties(doc, *entry), "sz") or DEFAULT_TEXT_SIZE
                )
                for entry in found
            ],
            operator.eq,
        )
        for found in phrases
    )
    if first_size is None or second_size is None:
        return False
    return (first_size == second_size) is rule.params["expected_same"]


def check_ppt_two_run_scheme_color_same(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether two texts render in the same colour.

    Each run's colour is the solid fill the nearest of its chain of
    properties states (:func:`run_fill_colors`), resolved to the colour it
    renders as, through the slide's colour map and its master's theme, with
    its modifiers applied: ``accent1`` darkened 25% is not ``accent1``, and a
    theme swatch is the same colour as the hex value it shows. Two rendered
    colours are the same within :data:`TINTED_COLOR_CHANNEL_TOLERANCE` per
    channel, as every other PPT colour rule reads them, since Office and
    LibreOffice round a theme swatch's modifiers differently: ``tx1``
    lightened 50% computes to ``808080`` and PowerPoint shows ``7F7F7F``. A
    colour that cannot be resolved is compared as its slot and modifiers.
    Every run drawing a text has to render it in one colour (:func:`_phrase_value`).
    """
    phrases = _two_phrases(doc, rule)
    if phrases is None:
        return False

    def run_color(entry: _ComparedRun) -> str:
        values = run_fill_colors(doc, *entry, "solidFill")
        return values[0] if values else ""

    first_color, second_color = (
        _phrase_value([run_color(entry) for entry in found], _same_color) for found in phrases
    )
    if first_color is None or second_color is None:
        return False
    return _same_color(first_color, second_color) is rule.params["expected_same"]


# ---------------------------------------------------------------------------
# Presence, fill, and outline colour
# ---------------------------------------------------------------------------


def check_ppt_shape_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether a slide draws a structurally selected shape.

    With ``expected_present`` false the rule asserts the slide shows no such
    object. Deleting the whole slide, which slides another into its
    position, is not making the object absent from a slide the deck still
    shows, and neither is putting another slide in front of it. So when the
    seed the task started from is given the negation reads the slides the
    seed settles (:func:`ppt_seed_guarded_slides`) -- the submission's slide
    at that position and the seed's slide there wherever it now sits, a copy
    of it included -- and has to hold on every one. Without the seed the
    submission's slide at that position answers.
    """
    expected = rule.params["expected_present"]
    slide = rule.params["slide"]
    seed = context.seed_document() if context is not None else None
    positions: list[object] = [slide]
    if not expected and seed is not None:
        positions = list(
            ppt_seed_guarded_slides(doc, context, slide, lambda package: ppt_slide_indices(package, slide))
        )
    if not positions or not all(ppt_slide_present(doc, position) for position in positions):
        return False
    text = str(rule.params.get("text") or "")

    def shows(position: object) -> bool:
        return any(
            ppt_shape_matches_type(shape, rule.params["shape_type"])
            and (not text or compare_text(text_of_xml(shape), text, Compare.CONTAINS))
            for shape in _slide_shown_shapes(doc, position)
        )

    if expected:
        return shows(slide)
    return not any(shows(position) for position in positions)


def _style_reference(shape: ET.Element | None, name: str) -> ET.Element | None:
    """One reference of a shape's ``p:style``: ``a:fillRef``, ``a:lnRef`` or ``a:effectRef``."""
    return first_child(first_child(shape, "style", ns=PRESENTATIONML_NS), name, ns=DRAWINGML_NS)


def _reference_color(reference: ET.Element | None) -> ET.Element | None:
    """The colour a style reference names: what ``phClr`` stands for in the theme style it selects."""
    return next(iter(reference), None) if reference is not None else None


def _placeholder_chain(doc: OpenXmlPackage, slide: object, shape: ET.Element | None) -> list[ET.Element]:
    """The same placeholder on the layout then the master, nearest first.

    A placeholder that states no fill or line of its own inherits it from the
    same placeholder on its layout, then on its master, the way its transform
    is (:func:`_drawn_transform_element`). An object that fills no placeholder
    inherits nothing and the chain is empty.
    """
    kind, index = ppt_placeholder(shape)
    if not kind:
        return []
    layout_path = ppt_layout_path(doc, slide)
    chain = []
    for path in (layout_path, ppt_related_part_path(doc, layout_path, "slideMaster")):
        inherited = ppt_placeholder_shape(doc, path, kind, index)
        if inherited is not None:
            chain.append(inherited)
    return chain


def _placeholder_own_fill(
    doc: OpenXmlPackage, master_path: str, placeholder: ET.Element
) -> tuple[ET.Element | None, ET.Element | None] | None:
    """The fill a layout or master placeholder states of its own, or None when it states none.

    A direct fill or an explicit ``a:noFill`` is drawn; otherwise the theme
    fill its ``p:style`` fill reference selects, coloured by the reference's
    colour. The result is None, not ``(None, None)``, when the placeholder
    states nothing, so the caller falls through to the next in the chain;
    ``(None, None)`` is a stated "no fill" that stops the search.
    """
    holders = ppt_shape_property_holders(placeholder)
    fill = _first_fill(holders[0]) if holders else None
    if fill is not None and local_name(fill.tag) == "grpFill":
        return None
    if fill is not None:
        return fill, None
    reference = _style_reference(placeholder, "fillRef")
    if reference is None:
        return None
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    if index is None or index in STYLE_NO_FILL_INDICES:
        return None, None
    return _referenced_theme_fill(doc, master_path, reference), _reference_color(reference)


def _placeholder_own_outline(
    doc: OpenXmlPackage, slide: object, placeholder: ET.Element
) -> tuple[ET.Element | None, ET.Element | None] | None:
    """The outline fill a layout or master placeholder states of its own, or None when it states none."""
    holders = ppt_shape_property_holders(placeholder)
    fill = _first_fill(first_child(holders[0] if holders else None, "ln", ns=DRAWINGML_NS))
    if fill is not None:
        return fill, None
    reference = _style_reference(placeholder, "lnRef")
    if reference is None:
        return None
    return _first_fill(_theme_line(doc, slide, placeholder)), _reference_color(reference)


def _drawn_fill(
    doc: OpenXmlPackage,
    slide: object,
    shape: ET.Element | None,
) -> tuple[ET.Element | None, ET.Element | None]:
    """The fill an object's body is painted with, and the colour ``phClr`` stands for in it.

    The fill the object's own properties state is drawn, and ``a:grpFill``
    is the fill of the group the object is in. An object stating none is
    painted by its ``p:style`` fill reference: the theme fill style the
    reference selects (:func:`_referenced_theme_fill`), coloured in with the
    reference's colour. That is how PowerPoint's Shape Styles fill a shape,
    and how every shape PowerPoint or python-pptx inserts is filled. A
    placeholder stating neither a fill nor a style reference inherits the fill
    of the same placeholder on its layout, then on its master
    (:func:`_placeholder_chain`), so a red fill a built-in layout gives a
    placeholder is seen. The fill is None when nothing paints the body.
    """
    holders = ppt_shape_property_holders(shape) if shape is not None else []
    fill = _first_fill(holders[0]) if holders else None
    if fill is not None and local_name(fill.tag) == "grpFill":
        index = ppt_slide_index(slide)
        groups = _enclosing_groups(
            shape, ppt_parent_index(ppt_slide_root(doc, index) if index is not None else None)
        )
        return _drawn_fill(doc, slide, groups[0]) if groups else (None, None)
    if fill is not None:
        return fill, None
    reference = _style_reference(shape, "fillRef")
    if reference is None:
        master_path = ppt_slide_master_path(doc, slide)
        for placeholder in _placeholder_chain(doc, slide, shape):
            resolved = _placeholder_own_fill(doc, master_path, placeholder)
            if resolved is not None:
                return resolved
        return None, None
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    if index is None or index in STYLE_NO_FILL_INDICES:
        return None, None
    theme_fill = _referenced_theme_fill(doc, ppt_slide_master_path(doc, slide), reference)
    return theme_fill, _reference_color(reference)


def _drawn_fill_kind(doc: OpenXmlPackage, slide: object, shape: ET.Element) -> str:
    """The kind of fill an object's body is painted with (:data:`FILL_TAGS`), or "" when unreadable.

    A body nothing paints is ``none``. A graphic frame -- a table, chart or
    SmartArt -- has no fill of its own and answers "".
    """
    if not ppt_shape_property_holders(shape):
        return ""
    fill, _ = _drawn_fill(doc, slide, shape)
    tag = local_name(fill.tag) if fill is not None else "noFill"
    return next((kind for kind, name in FILL_TAGS.items() if name == tag), "")


def _drawn_outline(
    doc: OpenXmlPackage,
    slide: object,
    shape: ET.Element | None,
) -> tuple[ET.Element | None, ET.Element | None]:
    """The fill an object's outline is drawn with, and the colour ``phClr`` stands for in it.

    It is the fill the object's own ``a:ln`` states, else the fill of the
    theme line its ``p:style`` line reference selects (:func:`_theme_line`),
    coloured in with the reference's colour. A placeholder stating neither
    inherits the outline of the same placeholder on its layout, then on its
    master (:func:`_placeholder_chain`), so a blue line a built-in layout gives
    a placeholder is seen. None when nothing states one.
    """
    holders = ppt_shape_property_holders(shape) if shape is not None else []
    fill = _first_fill(first_child(holders[0] if holders else None, "ln", ns=DRAWINGML_NS))
    if fill is not None:
        return fill, None
    reference = _style_reference(shape, "lnRef")
    if reference is not None:
        return _first_fill(_theme_line(doc, slide, shape)), _reference_color(reference)
    for placeholder in _placeholder_chain(doc, slide, shape):
        resolved = _placeholder_own_outline(doc, slide, placeholder)
        if resolved is not None:
            return resolved
    return None, None


def _visible(fill: ET.Element | None) -> bool:
    """Whether a fill paints something (:data:`VISIBLE_FILL_ELEMENTS`)."""
    return fill is not None and local_name(fill.tag) in VISIBLE_FILL_ELEMENTS


def check_ppt_slide_shape_fill_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a fill colour on a named shape or anywhere on one slide.

    The fill is the one the shape is drawn with (:func:`_drawn_fill`): its
    own, or the theme fill style its ``p:style`` references.
    """
    slide = rule.params["slide"]
    for shape in _shape_candidates(doc, slide, rule.params.get("shape_name", "")):
        fill, placeholder = _drawn_fill(doc, slide, shape)
        if (
            fill is not None
            and local_name(fill.tag) in ("solidFill", "gradFill", "pattFill")
            and _slide_colors_match(doc, slide, fill, rule.params["expected_color"], placeholder)
        ):
            return True
    return False


def check_ppt_slide_shape_outline_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colour a shape's outline is drawn in, on one slide.

    The outline is the one the shape is drawn with (:func:`_drawn_outline`):
    its own ``a:ln`` fill, or the theme line its ``p:style`` references. An
    outline filled with nothing draws no colour.
    """
    slide = rule.params["slide"]
    for shape in _shape_candidates(doc, slide, rule.params.get("shape_name", "")):
        fill, placeholder = _drawn_outline(doc, slide, shape)
        if _visible(fill) and _slide_colors_match(
            doc, slide, fill, rule.params["expected_color"], placeholder
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Opacity and transparency
# ---------------------------------------------------------------------------


def _first_fill(holder: ET.Element | None) -> ET.Element | None:
    """The fill an element states among its own children, if any."""
    return next(
        (
            child
            for child in (holder if holder is not None else ())
            if local_name(child.tag) in SHAPE_FILL_CHOICES
        ),
        None,
    )


def _picture_opacity(blip: ET.Element | None) -> float | None:
    """The opacity percentage a picture is drawn at, or None when there is no picture.

    PowerPoint's picture transparency is ``a:alphaModFix@amt`` on the
    ``a:blip``, the opacity that survives; a picture stating none, or an
    ``a:alphaModFix`` stating no amount, is opaque.
    """
    if blip is None:
        return None
    alpha = first_child(blip, "alphaModFix", ns=DRAWINGML_NS)
    if alpha is None or unqualified_attr(alpha, "amt", None) is None:
        return 100.0
    transparency = ppt_blip_transparency_percent(blip)
    return None if transparency is None else 100.0 - transparency


def _shape_opacities(doc: OpenXmlPackage, slide: object, shape: ET.Element) -> list[float]:
    """Return the opacity percentages the visible body of a shape paints at.

    A filled shape answers the colours of the fill it is drawn with
    (:func:`_drawn_fill`), its own or its style's: the alpha every preset
    shadow colour carries, an outline's alpha and a text colour's alpha say
    nothing about how transparent the shape is. A picture, and a shape
    filled with a picture, answer the picture's transparency. A shape
    painting no fill shows only what is drawn on it, so it answers its drawn
    outline (:func:`_drawn_outline`) when there is one, and otherwise the
    colour of every visible run of its text. A colour stating no alpha is
    opaque.
    """
    if local_name(shape.tag) == "pic":
        opacity = _picture_opacity(
            first_child(first_child(shape, "blipFill", ns=PRESENTATIONML_NS), "blip", ns=DRAWINGML_NS)
        )
        return [] if opacity is None else [opacity]
    fill, _ = _drawn_fill(doc, slide, shape)
    if fill is not None and local_name(fill.tag) == "blipFill":
        opacity = _picture_opacity(first_child(fill, "blip", ns=DRAWINGML_NS))
        return [] if opacity is None else [opacity]
    if _visible(fill):
        return ppt_fill_opacities(fill)
    outline, _ = _drawn_outline(doc, slide, shape)
    values = ppt_fill_opacities(outline) if _visible(outline) else []
    if values:
        return values
    for run in descendants(first_child(shape, "txBody", ns=PRESENTATIONML_NS), "r"):
        if not text_of_xml(run).strip():
            continue
        run_fill = _first_fill(first_child(run, "rPr", ns=DRAWINGML_NS))
        if run_fill is None:
            values.append(100.0)
        else:
            values.extend(ppt_fill_opacities(run_fill))
    return values


def check_ppt_shape_opacity(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check an explicitly written shape opacity percentage."""
    expected = rule.params["expected_opacity_percent"]
    if (
        isinstance(expected, bool)
        or not isinstance(expected, (int, float))
        or not 0 <= expected <= 100
    ):
        return False
    return any(
        numbers_close(actual, expected, THOUSANDTH_PERCENT_TOLERANCE)
        for shape in _shape_candidates(doc, rule.params["slide"], rule.params.get("shape_name", ""))
        for actual in _shape_opacities(doc, rule.params["slide"], shape)
    )


def check_ppt_shape_transparency_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that a named shape explicitly has opacity below one hundred."""
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    return shape is not None and any(
        value < 100.0 for value in _shape_opacities(doc, rule.params["slide"], shape)
    )


LINKED_MEDIA_ELEMENTS = ("blip", "videoFile", "audioFile", "quickTimeFile", "media")
"""The elements that draw or play a file their ``r:link`` (or ``r:embed``) names: a picture, a
video, a sound."""


# ---------------------------------------------------------------------------
# External relationships and fill
# ---------------------------------------------------------------------------


def _reached_relationships(doc: OpenXmlPackage, slide: object) -> list[dict[str, str]]:
    """The relationships a slide's audience reaches: those its clickable links point through
    (:func:`ppt_slide_links`), and those the media it draws link to.

    A link counts only where it makes something clickable -- an object, or a
    run or field drawing text -- so one on a paragraph's end mark or a run
    drawing nothing, which no one can click, reaches nothing, and LibreOffice
    drops it when it saves. A picture, video or sound the slide draws reaches
    the file it links to.
    """
    found = [ppt_hyperlink_relationship(doc, link) for link in ppt_slide_links(doc, slide)]
    drawn = _slide_drawn_objects(doc, slide)
    index = ppt_slide_index(slide)
    path = doc.ppt_slide_path(index) if index is not None else None
    if drawn is not None and path:
        relationships = doc.rels(path)
        found.extend(
            relationships[identifier]
            for shape in drawn[0]
            for element in shape.iter()
            if local_name(element.tag) in LINKED_MEDIA_ELEMENTS
            for name in ("link", "embed")
            if (identifier := element.get(f"{{{REL_NS}}}{name}", "")) in relationships
        )
    return found


def check_ppt_external_relationship_uri(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check an external relationship one slide's audience reaches.

    Only a relationship the slide reaches counts (:func:`_reached_relationships`):
    one left behind after its link was removed, added with nothing that uses
    it, or named by a link nobody can click leads nowhere the audience can
    reach. The target is read by :func:`ppt_link_reaches`: a site named
    without a scheme is reached by any page on it, and an address is
    compared whole.
    """
    expected = rule.params["expected_uri"]
    index = ppt_slide_index(rule.params["slide"])
    if index is None or not doc.ppt_slide_path(index) or not expected:
        return False
    return any(
        relationship.get("mode", "").lower() == "external"
        and ppt_link_reaches(relationship.get("target", ""), expected)
        for relationship in _reached_relationships(doc, rule.params["slide"])
    )


def check_ppt_shape_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the kind of fill one uniquely named shape is drawn with (:func:`_drawn_fill_kind`)."""
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    return shape is not None and rule.params["fill_kind"] in FILL_TAGS and (
        _drawn_fill_kind(doc, rule.params["slide"], shape) == rule.params["fill_kind"]
    )


def check_ppt_slide_has_shape_fill(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that at least one shape on a slide is drawn with the requested fill kind."""
    return rule.params["fill_kind"] in FILL_TAGS and any(
        _drawn_fill_kind(doc, rule.params["slide"], shape) == rule.params["fill_kind"]
        for shape in _slide_shown_shapes(doc, rule.params["slide"])
    )


THREE_D_ELEMENTS = ("scene3d", "sp3d")
"""The two parts of an object's 3-D look besides its effect list: its camera and
lighting, and its bevels and depth. Each one an object's own properties state
replaces the same part of its style's effect."""


# ---------------------------------------------------------------------------
# Effects
# ---------------------------------------------------------------------------


def _drawn_effects(doc: OpenXmlPackage, slide: object, shape: ET.Element) -> list[ET.Element]:
    """The effect containers an object is drawn with.

    The effect list is :func:`ppt_shape_effect_list`'s: the object's own, an
    empty ``a:effectLst`` being "No shadow", else the theme effect style's
    its ``p:style`` effect reference selects, and for a placeholder stating
    neither, the same placeholder's on its layout, then on its master. Each
    of the 3-D parts (:data:`THREE_D_ELEMENTS`) is the object's own when its
    properties state it, and otherwise its effect style's.
    """
    index = ppt_slide_index(slide)
    if index is None:
        return []
    effects = ppt_shape_effect_list(doc, index, shape)
    drawn = [effects] if effects is not None else []
    holders = ppt_shape_property_holders(shape)
    own = list(holders[0]) if holders else []
    reference = xsd_unsigned_int_value(
        unqualified_attr(_style_reference(shape, "effectRef"), "idx", "")
    )
    styles = (
        _theme_style_entries(doc, ppt_slide_master_path(doc, index), "effectStyleLst")
        if reference
        else []
    )
    styled = list(styles[reference - 1]) if reference and reference <= len(styles) else []
    for name in THREE_D_ELEMENTS:
        stated = [child for child in own if local_name(child.tag) == name]
        drawn.extend(stated or [child for child in styled if local_name(child.tag) == name])
    return drawn


def ppt_camera_turned(scene: ET.Element | None) -> bool:
    """Whether an ``a:scene3d`` shows its object turned in three dimensions (:func:`ppt_scene_turned`)."""
    return ppt_scene_turned(scene)


def check_ppt_shape_effect(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one named shape for a concrete effect family it is drawn with (:func:`_drawn_effects`).

    The effect has to show (:func:`ppt_effect_shows`): markup that draws
    nothing, such as a glow of radius 0 or a front-facing camera alone, is
    not an effect on the slide.
    """
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    tags = EFFECT_TAGS.get(rule.params["effect_kind"])
    if shape is None or tags is None:
        return False
    containers = _drawn_effects(doc, rule.params["slide"], shape)
    turned = any(
        local_name(container.tag) == "scene3d" and ppt_camera_turned(container)
        for container in containers
    )
    return any(
        local_name(element.tag) in tags and ppt_effect_shows(element, turned)
        for container in containers
        for element in container.iter()
    )


TRANSLUCENT_ALPHA_MODIFIERS = ("alpha", "alphaMod")
"""The colour modifiers that paint a colour below full opacity when under 100%."""


# ---------------------------------------------------------------------------
# Shape style
# ---------------------------------------------------------------------------


def _opaque(color: ET.Element) -> bool:
    """Whether a DrawingML colour paints at full opacity."""
    for modifier in color:
        name = local_name(modifier.tag)
        value = xsd_int_value(unqualified_attr(modifier, "val", None))
        if name in TRANSLUCENT_ALPHA_MODIFIERS and (value is None or value < 100000):
            return False
        if name == "alphaOff" and (value is None or value < 0):
            return False
    return True


STYLE_HUE_TOLERANCE_DEGREES = 12.0
"""How far apart, in degrees, the hue of a theme style colour and of the colour
written out for it may lie.

A theme style lightens, darkens and saturates the colour its reference names
(``a:tint``, ``a:shade``, ``a:lumMod``, ``a:satMod``), none of which moves the
colour's hue. LibreOffice writes a referenced style back as the fill it
resolves to, computing those modifiers with its own arithmetic, so the
lightness and saturation it writes need not be what the modifiers compute
here while the hue stays that of the style's colour."""

ACHROMATIC_CHANNEL_SPREAD = 0.05
"""Below this spread between a colour's strongest and weakest channel, on a
0-1 scale, the colour is a grey whose hue says nothing."""

NEAR_GREY_CHANNEL_SPREAD = 2 * ACHROMATIC_CHANNEL_SPREAD
"""Below this channel spread a colour is close enough to grey that a resave's
arithmetic can tip it either side of :data:`ACHROMATIC_CHANNEL_SPREAD`."""

GREY_LIGHTNESS_TOLERANCE = 0.2
"""How far apart, on a 0-1 lightness scale, two greys standing for one theme
style colour may lie: a style's tint or shade of a grey is a lighter or
darker grey, computed by each application in its own way."""


def _channel_spread(rgb: tuple[int, int, int]) -> float:
    """The spread between a colour's strongest and weakest channel, on a 0-1 scale."""
    return (max(rgb) - min(rgb)) / 255


def _hue_degrees(rgb: tuple[int, int, int]) -> float | None:
    """A colour's hue in degrees, or None for a grey that has none."""
    if _channel_spread(rgb) < ACHROMATIC_CHANNEL_SPREAD:
        return None
    red, green, blue = (channel / 255 for channel in rgb)
    return colorsys.rgb_to_hls(red, green, blue)[0] * 360


HUE_KEEPING_MODIFIERS = frozenset(
    {"tint", "shade", "lum", "lumOff", "lumMod", "sat", "satOff", "satMod", "gamma", "invGamma"}
)
"""The colour modifiers that lighten, darken, saturate or desaturate a colour
without moving its hue."""


def _style_hue_source(
    doc: OpenXmlPackage,
    master_path: str,
    styled: ET.Element,
    placeholder: ET.Element | None,
    color_map: ET.Element | None = None,
) -> tuple[int, int, int] | None:
    """The colour whose hue a theme style colour paints in.

    A style colour modified only by :data:`HUE_KEEPING_MODIFIERS` keeps the
    hue of the colour it modifies -- the reference's colour, for ``phClr`` --
    while its own rendering, pushed towards white or black, can come out too
    pale or dark to carry a readable hue. A colour whose hue its modifiers
    move is its own source.
    """
    modifiers = {local_name(modifier.tag) for modifier in styled} & COLOR_CHANGING_MODIFIERS
    source = styled if not modifiers <= HUE_KEEPING_MODIFIERS else ET.Element(styled.tag, styled.attrib)
    return ppt_rendered_rgb(doc, master_path, source, placeholder, color_map=color_map)


def _style_color_agrees(
    doc: OpenXmlPackage,
    master_path: str,
    stated: ET.Element | None,
    styled: ET.Element | None,
    placeholder: ET.Element | None,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether a stated colour paints what one colour of a theme style does.

    ``styled`` is the theme style's colour, whose ``phClr`` is
    ``placeholder``, the colour the style reference names. The two agree
    when they render alike, or, when the style modifies that colour, when
    the stated colour has the hue of the colour the style modifies
    (:func:`_style_hue_source`) or of the style's own rendering
    (:func:`_hues_agree`). Either both are opaque or neither is.
    """
    if stated is None or styled is None or _opaque(stated) != _opaque(styled):
        return False
    actual = ppt_rendered_rgb(doc, master_path, stated, color_map=color_map)
    expected = ppt_rendered_rgb(doc, master_path, styled, placeholder, color_map=color_map)
    if actual is None or expected is None:
        return False
    if ppt_rgb_close(actual, expected, TINTED_COLOR_CHANNEL_TOLERANCE):
        return True
    if not any(local_name(modifier.tag) in COLOR_CHANGING_MODIFIERS for modifier in styled):
        return False
    source = _style_hue_source(doc, master_path, styled, placeholder, color_map)
    return any(_hues_agree(actual, reference) for reference in (source, expected) if reference is not None)


def _hues_agree(actual: tuple[int, int, int], expected: tuple[int, int, int]) -> bool:
    """Whether two colours share one hue (:data:`STYLE_HUE_TOLERANCE_DEGREES`).

    A grey has no hue: it agrees only with a colour that is nearly grey too
    (:data:`NEAR_GREY_CHANNEL_SPREAD`) and about as light
    (:data:`GREY_LIGHTNESS_TOLERANCE`).
    """
    actual_hue, expected_hue = _hue_degrees(actual), _hue_degrees(expected)
    if actual_hue is None or expected_hue is None:
        return (
            max(_channel_spread(actual), _channel_spread(expected)) < NEAR_GREY_CHANNEL_SPREAD
            and abs(sum(actual) - sum(expected)) / (3 * 255) <= GREY_LIGHTNESS_TOLERANCE
        )
    distance = abs(actual_hue - expected_hue) % 360
    return min(distance, 360 - distance) <= STYLE_HUE_TOLERANCE_DEGREES


def _gradient_stops(fill: ET.Element) -> list[tuple[str, ET.Element | None]]:
    """A gradient's stops, as their position and their colour, in order."""
    return [
        (unqualified_attr(stop, "pos", ""), next(iter(stop), None))
        for stop in child_elements(
            first_child(fill, "gsLst", ns=DRAWINGML_NS), "gs", ns=DRAWINGML_NS
        )
    ]


def _gradient_shading(fill: ET.Element) -> tuple[str, str]:
    """How a gradient runs: along a line at an angle, or out along a path."""
    line = first_child(fill, "lin", ns=DRAWINGML_NS)
    if line is not None:
        return "lin", unqualified_attr(line, "ang", "0")
    path = first_child(fill, "path", ns=DRAWINGML_NS)
    return ("path", unqualified_attr(path, "path", "")) if path is not None else ("", "")


def _pattern_colors(fill: ET.Element) -> list[ET.Element | None]:
    """A pattern's foreground and background colours."""
    return [
        next(iter(holder), None) if (holder := first_child(fill, name, ns=DRAWINGML_NS)) is not None else None
        for name in ("fgClr", "bgClr")
    ]


def _reproduces_style_fill(
    doc: OpenXmlPackage,
    master_path: str,
    stated: ET.Element,
    styled: ET.Element | None,
    placeholder: ET.Element | None,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether a stated fill is the theme style fill a reference selects, written out.

    It is the same kind of fill; a gradient has the same stops at the same
    positions and runs the same way, and a pattern is the same pattern; and
    every colour agrees with the style's (:func:`_style_color_agrees`).
    """
    if styled is None or stated.tag != styled.tag:
        return False
    kind = local_name(stated.tag)

    def agree(one: ET.Element | None, other: ET.Element | None) -> bool:
        return _style_color_agrees(doc, master_path, one, other, placeholder, color_map)

    if kind == "solidFill":
        return agree(next(iter(stated), None), next(iter(styled), None))
    if kind == "gradFill":
        stops, styled_stops = _gradient_stops(stated), _gradient_stops(styled)
        return (
            bool(stops)
            and len(stops) == len(styled_stops)
            and _gradient_shading(stated) == _gradient_shading(styled)
            and all(
                position == styled_position and agree(color, styled_color)
                for (position, color), (styled_position, styled_color) in zip(
                    stops, styled_stops, strict=True
                )
            )
        )
    if kind == "pattFill":
        return unqualified_attr(stated, "prst", "") == unqualified_attr(styled, "prst", "") and all(
            agree(color, styled_color)
            for color, styled_color in zip(
                _pattern_colors(stated), _pattern_colors(styled), strict=True
            )
        )
    return False


def _theme_style_entries(doc: OpenXmlPackage, master_path: str, name: str) -> list[ET.Element]:
    """The entries of one of the master theme's style lists."""
    theme = ppt_master_theme_root(doc, master_path) if master_path else None
    styles = first_descendant(theme, name)
    return list(styles) if styles is not None else []


def _referenced_theme_fill(
    doc: OpenXmlPackage,
    master_path: str,
    reference: ET.Element | None,
) -> ET.Element | None:
    """The theme fill an ``a:fillRef`` selects.

    ``idx`` counts the theme's fill styles from one, and from 1001 its
    background fill styles.
    """
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    if index is None:
        return None
    name, position = (
        ("bgFillStyleLst", index - 1001) if index > 1000 else ("fillStyleLst", index - 1)
    )
    entries = _theme_style_entries(doc, master_path, name)
    return entries[position] if 0 <= position < len(entries) else None


def _referenced_theme_line(
    doc: OpenXmlPackage,
    master_path: str,
    reference: ET.Element | None,
) -> ET.Element | None:
    """The theme line an ``a:lnRef`` selects, counted from one."""
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    lines = [
        entry
        for entry in _theme_style_entries(doc, master_path, "lnStyleLst")
        if local_name(entry.tag) == "ln"
    ]
    return lines[index - 1] if index and index <= len(lines) else None


def _shares_reference_hue(
    doc: OpenXmlPackage,
    master_path: str,
    fill: ET.Element,
    reference_color: ET.Element,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether a stated solid, opaque fill is in the hue of a style reference's colour."""
    color = next(iter(fill), None)
    if local_name(fill.tag) != "solidFill" or color is None or not _opaque(color):
        return False
    actual = ppt_rendered_rgb(doc, master_path, color, color_map=color_map)
    expected = ppt_rendered_rgb(doc, master_path, reference_color, color_map=color_map)
    return actual is not None and expected is not None and _hues_agree(actual, expected)


def _paints_style_color(
    doc: OpenXmlPackage,
    master_path: str,
    holder: ET.Element | None,
    reference: ET.Element | None,
    expected: ET.Element,
    empty_indices: tuple[int, ...],
    styled: ET.Element | None,
    colorless_style: bool = False,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether a fill holder paints the theme style a reference selects, in the expected colour.

    ``expected`` is the scheme colour asked for. A holder stating no fill
    shows the reference, which has to name a theme style rather than an
    index that paints nothing, and has to name that colour. A fill the
    holder states itself replaces the reference's, colour and all, so the
    reference's colour is not seen and only the stated fill is judged: it
    answers when it is a solid, opaque fill rendering as the expected
    colour, or when it is ``styled`` -- the theme style fill the reference
    selects -- written out with the expected colour in place of ``phClr``,
    which is how LibreOffice saves a shape drawn from a style reference.
    LibreOffice also writes its theme's line styles with no fill, and
    ``colorless_style`` says the referenced style is one of those: with no
    style colour to compare with, a solid line in the hue of the expected
    colour is the style written out.
    """
    fill = _first_fill(holder)
    if fill is None:
        index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
        return (
            index is not None
            and index not in empty_indices
            and _scheme_token(_reference_color(reference)) == _scheme_token(expected)
        )
    color = next(iter(fill), None)
    rendered = ppt_rendered_rgb(doc, master_path, expected, color_map=color_map)
    if (
        local_name(fill.tag) == "solidFill"
        and color is not None
        and _opaque(color)
        and rendered is not None
        and ppt_rendered_rgb(doc, master_path, color, color_map=color_map) == rendered
    ):
        return True
    if colorless_style:
        return _shares_reference_hue(doc, master_path, fill, expected, color_map)
    return _reproduces_style_fill(doc, master_path, fill, styled, expected, color_map)


def _scheme_token(color: ET.Element | None) -> str:
    """The slot an ``a:schemeClr`` names, or empty for any other colour."""
    if color is None or local_name(color.tag) != "schemeClr":
        return ""
    return unqualified_attr(color, "val", "")


EFFECT_OVERRIDES = {"effectLst": ("effectLst", "effectDag"), "effectDag": ("effectLst", "effectDag")}
"""The parts of a theme effect style a shape's own properties replace, keyed by the
part, with what the properties state to replace it. Each 3-D part
(:data:`THREE_D_ELEMENTS`) is replaced by its own namesake."""


def _effect_reference_paints(
    doc: OpenXmlPackage, master_path: str, properties: ET.Element | None, reference: ET.Element | None
) -> bool:
    """Whether the colour an ``a:effectRef`` names is seen on its shape.

    The reference selects a theme effect style, counted from one, and its
    colour stands for ``phClr`` in it. It is seen only through a part of
    that style -- the effect list, or a 3-D part -- that colours something
    ``phClr`` and that the shape's own properties do not replace.
    """
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    styles = _theme_style_entries(doc, master_path, "effectStyleLst") if index else []
    if not index or index > len(styles):
        return False
    stated = {local_name(child.tag) for child in (properties if properties is not None else ())}
    return any(
        not stated.intersection(EFFECT_OVERRIDES.get(local_name(part.tag), (local_name(part.tag),)))
        and any(
            local_name(color.tag) == "schemeClr" and unqualified_attr(color, "val", "") == "phClr"
            for color in part.iter()
        )
        for part in styles[index - 1]
    )


def check_ppt_shape_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that one shape shows its line, fill, and effect style references in the expected colour.

    A style reference paints the shape only while ``p:spPr`` does not state
    that property itself: a direct fill, or an outline stating its own fill,
    replaces what the reference gives, colour and all, and so does a stated
    effect list the effect style's. A reference that paints has to name the
    expected colour, and a fill or line reference whose index paints
    nothing shows nothing; an overriding fill answers only when it is a
    solid, opaque fill rendering as that same colour -- a theme swatch or
    its hex -- or when it is the referenced theme style written out in that
    colour (:func:`_paints_style_color`). The colour of an effect reference
    is seen only where its effect style paints ``phClr``
    (:func:`_effect_reference_paints`). A shape with no ``p:style``, or
    stating more than one, which the schema does not allow, fails.
    """
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    styles = [
        child for child in (shape if shape is not None else ())
        if child.tag == f"{{{PRESENTATIONML_NS}}}style"
    ]
    if len(styles) != 1:
        return False
    style = styles[0]
    expected = ET.Element(f"{{{DRAWINGML_NS}}}schemeClr", {"val": str(rule.params["expected_scheme_color"])})
    master_path = ppt_slide_master_path(doc, rule.params["slide"])
    color_map = _slide_color_map(doc, rule.params["slide"])
    properties = first_child(shape, "spPr", ns=PRESENTATIONML_NS)
    effect_reference = first_child(style, "effectRef", ns=DRAWINGML_NS)
    if _effect_reference_paints(doc, master_path, properties, effect_reference) and (
        _scheme_token(_reference_color(effect_reference)) != _scheme_token(expected)
    ):
        return False
    outline = first_child(properties, "ln", ns=DRAWINGML_NS)
    fill_reference = first_child(style, "fillRef", ns=DRAWINGML_NS)
    line_reference = first_child(style, "lnRef", ns=DRAWINGML_NS)
    theme_line = _referenced_theme_line(doc, master_path, line_reference)
    theme_line_fill = _first_fill(theme_line)
    return _paints_style_color(
        doc, master_path, properties, fill_reference, expected, STYLE_NO_FILL_INDICES,
        _referenced_theme_fill(doc, master_path, fill_reference), color_map=color_map,
    ) and _paints_style_color(
        doc, master_path, outline, line_reference, expected, (0,),
        theme_line_fill, colorless_style=theme_line is not None and theme_line_fill is None,
        color_map=color_map,
    )


# ---------------------------------------------------------------------------
# Outline width and text warp
# ---------------------------------------------------------------------------


def _theme_line(
    doc: OpenXmlPackage,
    slide: object,
    shape: ET.Element | None,
) -> ET.Element | None:
    """The theme line a shape's ``p:style`` line reference draws its outline with.

    ``a:lnRef@idx`` counts the theme's line styles from one; zero, or a shape
    with no style, draws no line from the theme.
    """
    reference = first_child(
        first_child(shape, "style", ns=PRESENTATIONML_NS), "lnRef", ns=DRAWINGML_NS
    )
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    if not index:
        return None
    master_path = ppt_slide_master_path(doc, slide)
    theme = ppt_master_theme_root(doc, master_path) if master_path else None
    styles = first_descendant(theme, "lnStyleLst")
    lines = [
        child
        for child in (styles if styles is not None else ())
        if local_name(child.tag) == "ln"
    ]
    return lines[index - 1] if index <= len(lines) else None


def _outline_chain(doc: OpenXmlPackage, slide: object, shape: ET.Element | None) -> list[ET.Element]:
    """The ``a:ln`` elements an object's outline is drawn from, nearest first.

    They are the object's own ``a:ln``, then the theme line its ``p:style``
    line reference selects (:func:`_theme_line`); a placeholder with no style
    reference goes on to the same placeholder on its layout, then on its
    master (:func:`_placeholder_chain`), each answering the same way, as
    :func:`_drawn_outline` finds the outline's fill. Each attribute and the
    fill are the nearest element's to state them.
    """
    chain: list[ET.Element] = []
    for source in [shape, *_placeholder_chain(doc, slide, shape)]:
        holders = ppt_shape_property_holders(source) if source is not None else []
        outline = first_child(holders[0] if holders else None, "ln", ns=DRAWINGML_NS)
        if outline is not None:
            chain.append(outline)
        if _style_reference(source, "lnRef") is not None:
            theme_line = _theme_line(doc, slide, source)
            if theme_line is not None:
                chain.append(theme_line)
            break
    return chain


def check_ppt_shape_outline_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the width one named shape's outline is drawn at, in points.

    The outline has to be drawn: by the fill the nearest line of its chain
    states (:func:`_outline_chain`), its own ``a:ln``, the theme line its
    ``p:style`` line reference names, or for a placeholder the outline of
    the same placeholder on its layout or master. A width on an outline
    filled with nothing, or on a text box with no line, draws nothing. A
    width the shape leaves unstated is the nearest line's that states one.
    """
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    chain = _outline_chain(doc, rule.params["slide"], shape)
    fill = next(
        (
            child
            for outline in chain
            for child in outline
            if local_name(child.tag) in SHAPE_FILL_CHOICES
        ),
        None,
    )
    drawn = fill is not None and local_name(fill.tag) in VISIBLE_FILL_ELEMENTS
    raw = next((value for outline in chain if (value := unqualified_attr(outline, "w", None)) is not None), "")
    width = xsd_unsigned_int_value(raw)
    return drawn and width is not None and numbers_close(
        width / EMU_PER_POINT,
        rule.params["expected_width_points"],
        POINT_TOLERANCE,
    )


def check_ppt_text_warp(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one named text shape's DrawingML text-warp preset.

    Text whose body states no ``a:prstTxWarp`` is not warped, which is the
    ``textNoShape`` preset: either spelling answers to it. A shape holding
    no text body has no text to warp and answers to none.
    """
    shape = _unique_shape(doc, rule.params["slide"], rule.params["shape_name"])
    text_body = first_child(shape, "txBody", ns=PRESENTATIONML_NS)
    if text_body is None:
        return False
    body_properties = first_child(text_body, "bodyPr", ns=DRAWINGML_NS)
    warp = first_child(body_properties, "prstTxWarp", ns=DRAWINGML_NS)
    preset = unqualified_attr(warp, "prst", "") if warp is not None else "textNoShape"
    return bool(preset) and preset == rule.params["expected_preset"]


# ---------------------------------------------------------------------------
# Groups and removed shapes
# ---------------------------------------------------------------------------


def _draws_something(doc: OpenXmlPackage, slide: object, shape: ET.Element) -> bool:
    """Whether a shape draws anything: paints its body or its outline, or shows text."""
    return (
        _visible(_drawn_fill(doc, slide, shape)[0])
        or _visible(_drawn_outline(doc, slide, shape)[0])
        or bool(ppt_body_words(first_child(shape, "txBody", ns=PRESENTATIONML_NS)).strip())
    )


def _drawn_groups(doc: OpenXmlPackage, slide: object) -> list[tuple[ET.Element, list[ET.Element]]]:
    """Each group a slide draws at its top level, with the shapes directly in it that draw something.

    A group the slide does not draw (:func:`_slide_drawn_objects`) -- hidden in
    the Selection Pane, in an ``mc:AlternateContent`` branch PowerPoint passes
    over, beyond the slide -- is not on it, and neither is a member hidden on its
    own. A shape painting neither body nor outline and showing no text draws
    nothing (:func:`_draws_something`), and a group of only such shapes is none
    anyone sees.
    """
    drawn = _slide_drawn_objects(doc, slide)
    if drawn is None:
        return []
    shapes, parents = drawn
    shown = set(shapes)

    def top_level(element: ET.Element) -> bool:
        ancestor = parents.get(element)
        while ancestor is not None:
            if local_name(ancestor.tag) == "grpSp":
                return False
            ancestor = parents.get(ancestor)
        return True

    groups = []
    for group in shapes:
        if local_name(group.tag) != "grpSp" or not top_level(group):
            continue
        members = [
            child
            for child in group
            if child.tag == f"{{{PRESENTATIONML_NS}}}sp" and child in shown and _draws_something(doc, slide, child)
        ]
        if members:
            groups.append((group, members))
    return groups


def _groups_outgrow_seed(doc: OpenXmlPackage, slide: object) -> bool:
    """Whether a slide draws more groups (:func:`_drawn_groups`) than the seed's slide now at its position did.

    Where the seed's slide held a group, a task about it is met by that
    group: one the submission adds beside it -- of copies, or of shapes painting
    nothing -- leaves which group the task means unsettled
    (:func:`~..rules_common.objects_outgrow_seed`, every group answering). A
    group of the seed's edited is still one of them, and a group added to a
    slide whose seed held none is read as it is.
    """

    def groups(package: OpenXmlPackage) -> list[SeenObject]:
        found: list[SeenObject] = []
        for index in guarded_slide_indices(package, doc, slide):
            drawn = _slide_drawn_objects(package, index)
            parents = drawn[1] if drawn is not None else {}
            path = package.ppt_slide_path(index) or ""
            found.extend(
                SeenObject(
                    1,
                    "grpSp",
                    _seen_place(ppt_drawn_rectangle(package, index, group, parents)),
                    ppt_drawn_words(package, path, group),
                )
                for group, _members in _drawn_groups(package, index)
            )
        return found

    return ppt_slide_index(slide) is not None and objects_outgrow_seed(doc, groups, closest=False)


def check_ppt_group_shape_child_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether a group the slide draws at its top level has the expected number of shapes directly in it.

    Only the groups the slide draws count, and in each the ``p:sp`` directly
    in it that draw something (:func:`_drawn_groups`): a hidden group, or one
    of shapes painting nothing, changes nothing anyone sees. Where the seed's
    slide held a group, a slide holding more fails (:func:`_groups_outgrow_seed`).
    """
    slide = rule.params["slide"]
    expected = rule.params["expected_count"]
    if type(expected) is not int or expected < 0 or _groups_outgrow_seed(doc, slide):
        return False
    return any(len(members) == expected for _group, members in _drawn_groups(doc, slide))


def check_ppt_shape_removed(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that an object the seed showed on a slide is no longer on it.

    The object is named by what it says, its recorded name, or its alternative
    text, so a picture is named the way a text box is. The seed has to show it,
    or there was nothing to remove.

    ``slide`` is the submission's position, as every other rule reads it.
    The seed's slide at that position has to have shown the object, and the
    object has to be gone from every slide the seed settles
    (:func:`ppt_seed_guarded_slides`): the submission's slide at that
    position and the seed's slide there wherever it now sits, a copy of it
    included, since either may be the slide the task meant. Deleting the
    whole slide takes the object away with everything else, which is not
    removing it from a slide the deck still shows: the seed's slide there
    deleted, or another put in its place, leaves nothing removed.
    """
    seed = context.seed_document() if context is not None else None
    slide = rule.params.get("slide")
    descriptor = rule.params.get("text")
    index = ppt_slide_index(slide)
    if seed is None or index is None or not norm_key(descriptor):
        return False
    kept = ppt_seed_guarded_slides(doc, context, index, lambda package: ppt_slide_indices(package, index))
    if not kept:
        return False

    def shows(document: OpenXmlPackage, position: object) -> bool:
        return any(
            ppt_shape_answers_to(shape, descriptor)
            for shape in _slide_shown_shapes(document, position)
        )

    return shows(seed, index) and not any(shows(doc, position) for position in kept)


LINE_GEOMETRIES = ("line", "straightConnector1", "arc")
"""The presets drawn as an open stroke that PowerPoint puts arrowheads on: a line and an arc
drawn as an ordinary shape, besides every connector preset; a connector is a line whatever its
preset."""
LINE_ENDS = {"head": ("headEnd",), "tail": ("tailEnd",), "either": ("headEnd", "tailEnd")}
ARROWHEAD_TYPES = ("triangle", "stealth", "diamond", "oval", "arrow")


# ---------------------------------------------------------------------------
# Lines and arrowheads
# ---------------------------------------------------------------------------


def _draws_open_path(shape: ET.Element) -> bool:
    """Whether a freeform's own geometry strokes a path it leaves open.

    An arrowhead goes on the ends of an open stroke: a freeform, curve or
    scribble whose ``a:custGeom`` path has no ``a:close``. A closed path has
    no ends, and a path stating ``stroke="0"`` draws no stroke to end.
    """
    geometry = first_child(first_child(shape, "spPr", ns=PRESENTATIONML_NS), "custGeom", ns=DRAWINGML_NS)
    return any(
        str(unqualified_attr(path, "stroke", "1")).strip() not in ("0", "false")
        and first_child(path, "close", ns=DRAWINGML_NS) is None
        and len(path)
        for path in child_elements(first_child(geometry, "pathLst", ns=DRAWINGML_NS), "path", ns=DRAWINGML_NS)
    )


def slide_lines(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """Every object a slide draws as an open stroke, groups included.

    That is every connector, every shape of a line, arc or connector preset,
    and every freeform whose path is open (:func:`_draws_open_path`).
    """
    lines = []
    for shape in _slide_shown_shapes(doc, slide):
        kind = local_name(shape.tag)
        preset = unqualified_attr(first_descendant(shape, "prstGeom"), "prst", "")
        if kind == "cxnSp" or (
            kind == "sp"
            and (preset in LINE_GEOMETRIES or "Connector" in preset or _draws_open_path(shape))
        ):
            lines.append(shape)
    return lines


def check_ppt_line_arrowhead(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a line on a slide ends in an arrowhead.

    The tail is the end a line is drawn towards, which is where PowerPoint's
    "end arrow" goes. The line has to be drawn (:func:`_drawn_outline`): an
    arrowhead on a line filled with nothing shows nothing. An end the line's
    own ``a:ln`` does not state is the theme line's its ``p:style`` names.

    ``shape_name`` selects the one line it names (:func:`_labelled_among`): a
    copy of the line added under its name -- short, tucked behind a shape --
    with the arrowhead on it, or the line renamed beside one, leaves which
    line the task means unsettled, and no line answers.
    """
    ends = LINE_ENDS.get(str(rule.params.get("end") or "tail"))
    expected = str(rule.params.get("expected_type") or "")
    name = rule.params.get("shape_name")
    if ends is None or (expected and expected not in ARROWHEAD_TYPES):
        return False
    if not ppt_slide_present(doc, rule.params.get("slide")):
        return False
    lines = slide_lines(doc, rule.params["slide"])
    if norm_key(name):
        named = _labelled_among(doc, rule.params["slide"], lines, name)
        lines = [named] if named is not None else []
    for line in lines:
        if not _visible(_drawn_outline(doc, rule.params["slide"], line)[0]):
            continue
        outline = first_child(first_child(line, "spPr", ns=PRESENTATIONML_NS), "ln", ns=DRAWINGML_NS)
        theme_line = _theme_line(doc, rule.params["slide"], line)
        for end in ends:
            stated = first_child(outline, end, ns=DRAWINGML_NS)
            if stated is None:
                stated = first_child(theme_line, end, ns=DRAWINGML_NS)
            kind = unqualified_attr(stated, "type", "none")
            if kind != "none" and (not expected or kind == expected):
                return True
    return False


# ---------------------------------------------------------------------------
# Rotation and outline dash
# ---------------------------------------------------------------------------


def _slide_drawn_objects(
    doc: OpenXmlPackage, slide: object
) -> tuple[list[ET.Element], dict[ET.Element, ET.Element]] | None:
    """The objects a slide draws, groups and their members included, with the
    slide's parent index; None when there is no such slide.

    These are :func:`ppt_shown_objects` less what the Selection Pane hides:
    an object marked ``cNvPr@hidden`` is not drawn, and neither is any member
    of a hidden group, so a hidden object is neither one the slide shows nor
    one a label can select.
    """
    index = ppt_slide_index(slide)
    path = doc.ppt_slide_path(index) if index is not None else None
    if not path:
        return None
    shapes, parents = ppt_shown_objects(doc, path)

    def hidden(element: ET.Element) -> bool:
        node: ET.Element | None = element
        while node is not None:
            if _ppt_hidden(node):
                return True
            node = parents.get(node)
        return False

    return [shape for shape in shapes if not hidden(shape)], parents


def _slide_shown_shapes(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """The objects a slide draws, groups and their members included (:func:`_slide_drawn_objects`)."""
    drawn = _slide_drawn_objects(doc, slide)
    return drawn[0] if drawn is not None else []


def _named_slide_shape(doc: OpenXmlPackage, rule: RuleDefinition) -> ET.Element | None:
    """The one object on the addressed slide that ``shape_name`` names (:func:`_labelled_among`)."""
    slide = rule.params.get("slide")
    return _labelled_among(doc, slide, _slide_shown_shapes(doc, slide), rule.params.get("shape_name"))


def named_shape_on_slide(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide draws the one object shape_name names: the object whose
    property the rule sets."""
    return _named_slide_shape(doc, rule) is not None


PPT_SHAPE_FLIPS = {
    "none": (False, False),
    "horizontal": (True, False),
    "vertical": (False, True),
    "both": (True, True),
}
"""How an object can be mirrored, as the ``a:xfrm@flipH`` and ``@flipV`` it takes."""


def _object_transform_element(shape: ET.Element) -> ET.Element | None:
    """The ``a:xfrm`` an object positions itself with, wherever its kind keeps it.

    A graphic frame keeps it as ``p:xfrm``, a group in ``p:grpSpPr`` and every
    other object in ``p:spPr``.
    """
    kind = local_name(shape.tag)
    if kind == "graphicFrame":
        return first_child(shape, "xfrm", ns=PRESENTATIONML_NS)
    holder = first_child(shape, "grpSpPr" if kind == "grpSp" else "spPr", ns=PRESENTATIONML_NS)
    return first_child(holder, "xfrm", ns=DRAWINGML_NS)


def _drawn_transform_element(doc: OpenXmlPackage, slide: object, shape: ET.Element) -> ET.Element | None:
    """The ``a:xfrm`` an object is drawn with: its own, or its placeholder's on the layout or master.

    A placeholder that states no transform of its own is drawn where, and
    turned as, the same placeholder on its layout is, or failing that on its
    master.
    """
    own = _object_transform_element(shape)
    if own is not None:
        return own
    kind, index = ppt_placeholder(shape)
    layout_path = ppt_layout_path(doc, slide)
    for path in (layout_path, ppt_related_part_path(doc, layout_path, "slideMaster")):
        inherited = ppt_placeholder_shape(doc, path, kind, index)
        if inherited is not None and (transform := _object_transform_element(inherited)) is not None:
            return transform
    return None


def _rotatable_named_shape(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> tuple[ET.Element, dict[ET.Element, ET.Element]] | None:
    """The one object ``shape_name`` names on the addressed slide, with the slide's parent
    index, when it is an object PowerPoint can turn: None for a graphic frame.

    PowerPoint and LibreOffice draw a table, a chart or a SmartArt frame upright
    and unmirrored whatever its ``p:xfrm`` states, and offer no rotation for one.
    """
    drawn = _slide_drawn_objects(doc, rule.params.get("slide"))
    if drawn is None:
        return None
    shapes, parents = drawn
    shape = _labelled_among(doc, rule.params.get("slide"), shapes, rule.params.get("shape_name"))
    if shape is None or local_name(shape.tag) == "graphicFrame":
        return None
    return shape, parents


def rotatable_shape_on_slide(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide draws the one object shape_name names and it is one
    PowerPoint can turn and mirror, not a table's, chart's or SmartArt's frame.

    A group has to hold members drawn turned and mirrored alike
    (:func:`_shared_member_turn`): LibreOffice saves a group's turn into its
    members and leaves the group unturned, so the turn of a group whose
    members differ cannot be read back from its save (:func:`ppt_drawn_turn`).
    """
    found = _rotatable_named_shape(doc, rule)
    if found is None:
        return False
    shape, parents = found
    return local_name(shape.tag) != "grpSp" or (
        _shared_member_turn(doc, rule.params.get("slide"), shape, parents) is not None
    )


def _transform_turn(transform: ET.Element | None) -> tuple[float, bool, bool] | None:
    """The turn in degrees and the two mirrorings one ``a:xfrm`` states; None when unreadable."""
    raw = xsd_int_value(unqualified_attr(transform, "rot", "0"))
    flips = [xsd_boolean_value(unqualified_attr(transform, name, "0") or "0") for name in ("flipH", "flipV")]
    if raw is None or any(flag is None for flag in flips):
        return None
    return raw / EMU_PER_DEGREE, bool(flips[0]), bool(flips[1])


def _turned_members(group: ET.Element, parents: dict[ET.Element, ET.Element]) -> list[ET.Element]:
    """The turnable objects whose innermost group is this one.

    A graphic frame is drawn upright whatever it states and is passed over,
    and so is a member hidden in the Selection Pane.
    """
    return [
        element
        for element in group.iter()
        if element is not group
        and element.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
        and local_name(element.tag) in ("sp", "pic", "cxnSp", "grpSp")
        and not _ppt_hidden(element)
        and next(iter(_enclosing_groups(element, parents)), None) is group
    ]


def _shared_member_turn(
    doc: OpenXmlPackage,
    slide: object,
    group: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> tuple[float, bool, bool] | None:
    """The drawn turn and mirrorings every object a group directly holds shares, or None.

    The members are :func:`_turned_members`. None when there is no member, a
    member's turn is unreadable, or two members are drawn turned or mirrored
    differently.
    """
    shared: tuple[float, bool, bool] | None = None
    for member in _turned_members(group, parents):
        turn = ppt_drawn_turn(doc, slide, member, parents)
        if turn is None:
            return None
        if shared is None:
            shared = turn
            continue
        distance = abs(turn[0] - shared[0]) % 360
        if min(distance, 360 - distance) > DEGREE_TOLERANCE or turn[1:] != shared[1:]:
            return None
    return shared


def ppt_drawn_turn(
    doc: OpenXmlPackage,
    slide: object,
    shape: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> tuple[float, bool, bool] | None:
    """The turn in degrees and the two mirrorings an object is drawn with on its slide.

    The object's own transform (:func:`_drawn_transform_element`) is turned
    and mirrored by each enclosing group too, innermost first: a group
    mirrors what it holds and then turns it, so a group mirrored one way
    (flipH or flipV, not both) reverses the direction of every turn inside
    it; the drawn turn is each group's own added to that, and the drawn
    mirroring the object's and every group's combined, a second mirroring
    undoing the first. ``parents`` is the parent index of the slide's shape
    tree. None when a transform is unreadable.

    A group that states no turn or mirroring of its own is drawn turned as
    every object in it is (:func:`_shared_member_turn`): LibreOffice saves a
    turned group with an unturned ``a:xfrm`` and carries the turn into each
    member, adding it to the member's own. When the members are turned
    differently the group's turn cannot be told -- a group turned 30 degrees
    holding members turned 10 and 0 is saved as an unturned group holding
    members turned 40 and 30 -- and the answer is None.
    """
    turn = _transform_turn(_drawn_transform_element(doc, slide, shape))
    if turn is None:
        return None
    if local_name(shape.tag) == "grpSp" and turn == (0, False, False) and _turned_members(shape, parents):
        return _shared_member_turn(doc, slide, shape, parents)
    degrees, flip_h, flip_v = turn
    for group in _enclosing_groups(shape, parents):
        outer = _transform_turn(_object_transform_element(group))
        if outer is None:
            return None
        group_degrees, group_h, group_v = outer
        degrees = group_degrees + (-degrees if group_h != group_v else degrees)
        flip_h, flip_v = flip_h != group_h, flip_v != group_v
    return degrees, flip_h, flip_v


def check_ppt_shape_rotation(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far a named object is turned, and whether it is mirrored.

    ``a:xfrm@rot`` is sixty-thousandths of a degree clockwise and
    ``@flipH``/``@flipV`` mirror the object across its vertical and its
    horizontal centre line, all three defaulting to none. A turn is compared
    around the circle, so -30 degrees is 330. A shape, picture, line or group
    answers, and a placeholder stating no transform is turned as its layout's
    is. A table's, chart's or SmartArt's graphic frame fails: PowerPoint and
    LibreOffice draw it upright whatever it states.

    An object inside groups is drawn turned and mirrored by them too
    (:func:`ppt_drawn_turn`). Mirroring both ways is a half turn -- the
    object and its text are drawn exactly as turned 180 degrees -- so the same
    appearance has one other reading: the same turn plus 180 degrees with both
    mirrorings toggled, which LibreOffice saves a line drawn end to start as.
    The object as drawn answers an unstated turn or mirroring with whatever it
    has, but its toggled reading answers one the task leaves unstated only when
    that part is itself untouched there -- no turn, or no mirroring -- so an
    unturned shape fails "turn 180" and a shape mirrored one way fails the
    other mirroring, while a shape mirrored both ways still answers "turn 180".
    """
    expected = rule.number("expected_degrees")
    flip = stated_choice(rule.params.get("expected_flip"), tuple(PPT_SHAPE_FLIPS))
    if ("expected_degrees" in rule.params and expected is None) or (
        "expected_flip" in rule.params and not flip
    ):
        return False
    if expected is None and not flip:
        return False
    found = _rotatable_named_shape(doc, rule)
    if found is None:
        return False
    shape, parents = found
    turn = ppt_drawn_turn(doc, rule.params.get("slide"), shape, parents)
    if turn is None:
        return False
    degrees, flip_h, flip_v = turn
    target_flips = PPT_SHAPE_FLIPS[flip] if flip else None

    def close(drawn: float, wanted: float) -> bool:
        distance = abs(drawn - wanted) % 360
        return min(distance, 360 - distance) <= DEGREE_TOLERANCE

    drawn = (expected is None or close(degrees, expected)) and (
        target_flips is None or (flip_h, flip_v) == target_flips
    )
    toggled = close(degrees + 180, expected if expected is not None else 0) and (
        (not flip_h, not flip_v) == (target_flips if target_flips is not None else (False, False))
    )
    return drawn or toggled


def _line_dash(line: ET.Element | None) -> str | None:
    """The dash one ``a:ln`` states: a preset's name, ``custom``, or None when it states none."""
    preset = first_child(line, "prstDash", ns=DRAWINGML_NS)
    if preset is not None:
        return unqualified_attr(preset, "val", "solid")
    if first_child(line, "custDash", ns=DRAWINGML_NS) is not None:
        return "custom"
    return None


def check_ppt_shape_outline_dash(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the dash a named shape's or line's outline is drawn with.

    The outline has to be drawn, by a fill its ``a:ln`` states or, when it
    states none, by the theme line its ``p:style`` names (as for the outline
    width). The dash is the ``a:prstDash`` the outline states, else the
    referenced theme line's, else solid; a custom dash is none of the presets.
    """
    expected = stated_choice(rule.params.get("expected_dash"), PPT_LINE_DASHES)
    shape = _named_slide_shape(doc, rule) if expected else None
    if shape is None:
        return False
    outline = first_child(first_child(shape, "spPr", ns=PRESENTATIONML_NS), "ln", ns=DRAWINGML_NS)
    theme_line = _theme_line(doc, rule.params.get("slide"), shape)
    fill = _first_fill(outline)
    if fill is not None:
        drawn = local_name(fill.tag) in VISIBLE_FILL_ELEMENTS
    else:
        drawn = theme_line is not None and any(
            local_name(child.tag) in VISIBLE_FILL_ELEMENTS for child in theme_line
        )
    dash = _line_dash(outline) or _line_dash(theme_line) or "solid"
    return drawn and dash == expected


# ---------------------------------------------------------------------------
# Grouping shapes
# ---------------------------------------------------------------------------


def _enclosing_groups(
    shape: ET.Element, parents: dict[ET.Element, ET.Element]
) -> list[ET.Element]:
    """The groups an object is drawn inside, innermost first."""
    groups = []
    ancestor = parents.get(shape)
    while ancestor is not None:
        if ancestor.tag == f"{{{PRESENTATIONML_NS}}}grpSp":
            groups.append(ancestor)
        ancestor = parents.get(ancestor)
    return groups


def _named_slide_shapes(doc: OpenXmlPackage, rule: RuleDefinition) -> tuple[list[ET.Element], dict] | None:
    """The one object each of ``shape_names`` names on the addressed slide (:func:`_labelled_among`),
    all different, with the slide's parent index; None unless every name names one."""
    names = rule.params.get("shape_names")
    drawn = _slide_drawn_objects(doc, rule.params.get("slide"))
    if drawn is None or not isinstance(names, list) or len(names) < 2:
        return None
    shapes, parents = drawn
    found = [_labelled_among(doc, rule.params.get("slide"), shapes, name) for name in names]
    if any(shape is None for shape in found) or len({id(shape) for shape in found}) != len(found):
        return None
    return found, parents


def named_shapes_on_slide(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide draws a different object for each of shape_names: the
    objects the rule groups."""
    return _named_slide_shapes(doc, rule) is not None


def check_ppt_shapes_grouped(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that named objects are grouped together, or that no group holds them all.

    The objects are grouped when one ``p:grpSp`` holds every one of them, at
    any depth, whatever kind each is: shapes, pictures, lines, charts and
    other groups are grouped alike. Each name has to name one object the
    slide draws, and a different one, for either answer.
    """
    expected = rule.boolean("expected_grouped", default=True)
    named = _named_slide_shapes(doc, rule)
    if expected is None or named is None:
        return False
    shapes, parents = named
    common = {id(group) for group in _enclosing_groups(shapes[0], parents)}
    for shape in shapes[1:]:
        common &= {id(group) for group in _enclosing_groups(shape, parents)}
    return bool(common) is expected


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("ppt_shape_measure", check_ppt_shape_measure),
    RuleSpec("ppt_shapes_same_measure", check_ppt_shapes_same_measure, target=named_shapes_on_slide),
    RuleSpec("ppt_shapes_evenly_distributed", check_ppt_shapes_evenly_distributed),
    RuleSpec("ppt_two_run_font_same", check_ppt_two_run_font_same),
    RuleSpec("ppt_two_run_font_size_same", check_ppt_two_run_font_size_same),
    RuleSpec("ppt_two_run_scheme_color_same", check_ppt_two_run_scheme_color_same),
    RuleSpec(
        "office_student_file_exists",
        check_office_student_file_exists,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_shape_presence", check_ppt_shape_presence, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_shape_fill_color", check_ppt_slide_shape_fill_color),
    RuleSpec("ppt_slide_shape_outline_color", check_ppt_slide_shape_outline_color),
    RuleSpec("ppt_shape_opacity", check_ppt_shape_opacity),
    RuleSpec("ppt_shape_transparency_present", check_ppt_shape_transparency_present),
    RuleSpec("ppt_external_uri", check_ppt_external_relationship_uri),
    RuleSpec("ppt_shape_fill", check_ppt_shape_fill),
    RuleSpec("ppt_slide_has_shape_fill", check_ppt_slide_has_shape_fill),
    RuleSpec("ppt_shape_effect", check_ppt_shape_effect),
    RuleSpec("ppt_shape_style", check_ppt_shape_style),
    RuleSpec("ppt_shape_outline_width", check_ppt_shape_outline_width),
    RuleSpec("ppt_text_warp", check_ppt_text_warp),
    RuleSpec("ppt_group_shape_child_count", check_ppt_group_shape_child_count),
    RuleSpec("ppt_shape_removed", check_ppt_shape_removed, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_line_arrowhead", check_ppt_line_arrowhead),
    RuleSpec("ppt_shape_rotation", check_ppt_shape_rotation, target=rotatable_shape_on_slide),
    RuleSpec("ppt_shape_outline_dash", check_ppt_shape_outline_dash, target=named_shape_on_slide),
    RuleSpec("ppt_shapes_grouped", check_ppt_shapes_grouped, target=named_shapes_on_slide),
]
