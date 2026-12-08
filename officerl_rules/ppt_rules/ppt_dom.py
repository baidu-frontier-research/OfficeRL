#!/usr/bin/env python3
"""Presentation helpers shared by the PresentationML rule modules.

The rule modules are split by subject, but the helpers that walk the
document are shared across those subjects. Keeping them here lets each
rule module depend on one layer instead of on its siblings, which is
what previously forced the package into an import cycle.
"""
from __future__ import annotations

import colorsys
import math
import re
import unicodedata
import weakref
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import (
    Callable,
    Iterable,
    Iterator,
    Mapping,
    Sequence,
)
from pathlib import Path
from typing import NamedTuple
from urllib.parse import unquote

from ..models import RuleDefinition
from ..ooxml import (
    _ppt_hidden,
    child_elements,
    Compare,
    descendants,
    dml_coordinate_value,
    dml_positive_coordinate_value,
    dml_positive_fixed_percentage_value,
    dml_text_font_size_value,
    dml_text_indent_level_value,
    dml_text_margin_value,
    DRAWINGML_NS,
    EMU_PER_DEGREE,
    EMU_PER_CENTIMETER,
    EMU_PER_POINT,
    first_child,
    first_descendant,
    image_digest,
    local_name,
    MARKUP_COMPATIBILITY_NS,
    mce_taken_branch,
    ns_attr,
    OpenXmlPackage,
    ppt_table_drawn_cells,
    PRESENTATIONML_NS,
    REL_NS,
    relationship_uri,
    split_values,
    text_of_xml,
    THOUSANDTHS_PER_PERCENT,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
)
from ..rules_common import (
    drawing_system_color_rgb,
    DRAWING_COLOR_GAMMA,
    DRAWING_PRESET_COLORS,
    RuleContext,
    compare_color,
    compare_count,
    compare_text,
    drawing_color_transformed,
    drawn_key,
    norm_key,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    seed_file_bytes,
    seed_in_scope,
    url_key,
    urls_match,
)


SHAPE_KINDS = {
    "shape": "sp",
    "picture": "pic",
    "graphic_frame": "graphicFrame",
    "connector": "cxnSp",
    "group": "grpSp",
}
"""The element each kind of shape on a slide is written as. A task names the
kind the PowerPoint ribbon shows, and a rule that scans a slide for shapes
reads every one of them."""


SCRIPT_TAGS = {
    "east_asian": "ea",
    "latin": "latin",
    "complex_script": "cs",
}


SHAPE_PROPERTY_ELEMENTS = ("spPr", "grpSpPr")
"""The element an object keeps its own fill, outline and effects in. A group
states them in ``p:grpSpPr``; every other object in ``p:spPr``."""

VISIBLE_FILL_ELEMENTS = ("solidFill", "gradFill", "blipFill", "pattFill")
"""The fills that paint something; ``a:noFill`` paints nothing and ``a:grpFill``
defers to the enclosing group."""


def ppt_shape_property_holders(shape: ET.Element) -> list[ET.Element]:
    """The element holding an object's own fill, outline and effects.

    Only the object's ``p:spPr`` (``p:grpSpPr`` for a group) answers. The run
    and list-style properties inside its text carry a fill, an outline and a
    shadow of their own, but those paint the letters, not the object: a red
    font on an unfilled box is not a red box, and a text shadow is not a
    shadow on the shape.
    """
    for name in SHAPE_PROPERTY_ELEMENTS:
        holder = first_child(shape, name, ns=PRESENTATIONML_NS)
        if holder is not None:
            return [holder]
    return []


EFFECT_LIST_ELEMENTS = ("effectLst", "effectDag")
"""The two ways an object's properties or a theme effect style state its effects."""


def ppt_shape_effect_list(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
) -> ET.Element | None:
    """The effect list an object is drawn with, or None when it draws none.

    An object's own ``a:effectLst`` (or ``a:effectDag``) decides, an empty
    one included: that is "No shadow". An object stating none is drawn with
    the effects of the theme effect style its ``p:style/a:effectRef``
    selects, counted from one in the theme's ``a:effectStyleLst``, index 0
    selecting none. Every shape PowerPoint or python-pptx inserts carries
    such a reference, and a theme's stronger styles draw an outer shadow.

    A placeholder stating neither inherits the effects of the same
    placeholder on its layout, then on its master, each answering the same
    way, so a shadow a layout gives its title is drawn on the slide's title.
    """
    sources = [shape]
    kind, index = ppt_placeholder(shape)
    if kind:
        layout_path = ppt_layout_path(doc, slide)
        sources.extend(
            inherited
            for path in (layout_path, ppt_related_part_path(doc, layout_path, "slideMaster"))
            if (inherited := ppt_placeholder_shape(doc, path, kind, index)) is not None
        )
    for source in sources:
        holders = ppt_shape_property_holders(source)
        own = next(
            (child for child in holders[0] if local_name(child.tag) in EFFECT_LIST_ELEMENTS),
            None,
        ) if holders else None
        if own is not None:
            return own
        reference = first_child(
            first_child(source, "style", ns=PRESENTATIONML_NS), "effectRef", ns=DRAWINGML_NS
        )
        if reference is not None:
            return _theme_effect_list(doc, slide, reference)
    return None


def _theme_effect_list(doc: OpenXmlPackage, slide: int, reference: ET.Element) -> ET.Element | None:
    """The effect list of the theme effect style an ``a:effectRef`` selects, or None for none."""
    index = xsd_int_value(unqualified_attr(reference, "idx", None))
    if not index or index < 1:
        return None
    master_path = ppt_slide_master_path(doc, slide)
    styles = first_descendant(
        ppt_master_theme_root(doc, master_path) if master_path else None, "effectStyleLst"
    )
    entries = child_elements(styles, "effectStyle", ns=DRAWINGML_NS) if styles is not None else []
    if index > len(entries):
        return None
    return next(
        (child for child in entries[index - 1] if local_name(child.tag) in EFFECT_LIST_ELEMENTS),
        None,
    )


def _effect_length(element: ET.Element, name: str, default: int = 0) -> int:
    """One integer attribute of an effect -- a length in EMUs, a percentage or an angle --
    with the schema default when it is unstated or unreadable."""
    value = xsd_int_value(unqualified_attr(element, name, None))
    return default if value is None else value


def _effect_color_shows(effect: ET.Element) -> bool:
    """Whether the colour an effect is drawn in is not fully transparent.

    The colour is the effect's own colour child; one stating no ``a:alpha``
    is opaque, the schema default, and ``a:alpha val="0"`` draws nothing.
    An effect stating no colour is drawn in the applications' black.
    """
    for color in child_elements(effect):
        if local_name(color.tag) not in COLOR_ELEMENTS:
            continue
        alpha = first_child(color, "alpha", ns=DRAWINGML_NS)
        return alpha is None or _effect_length(alpha, "val", 100000) > 0
    return True


VISIBLE_EFFECT_EMU = EMU_PER_POINT // 2
"""The least size an effect has to reach to be seen, in EMUs: half a point. A glow, a blur or a
shadow offset a few EMUs wide -- a hair's breadth -- draws the object as it would without it, and
LibreOffice, keeping lengths in hundredths of a millimetre, drops it to nothing on saving."""


def _effect_reaches(effect: ET.Element, name: str, default: int = 0) -> bool:
    """Whether one length of an effect reaches the size that is seen (:data:`VISIBLE_EFFECT_EMU`)."""
    return abs(_effect_length(effect, name, default)) >= VISIBLE_EFFECT_EMU


def ppt_effect_shows(effect: ET.Element, turned: bool = False) -> bool:
    """Whether one effect element draws something the audience sees.

    Each effect is visible only through the parameter that sizes it, at its
    schema default when unstated, and only once that size can be seen
    (:data:`VISIBLE_EFFECT_EMU`): a shadow with no blur, no distance and no
    scaling or skew lies exactly under the object, and a glow, soft edge or
    blur of radius 0 -- or of a few EMUs -- changes nothing, nor does a
    shadow or glow in a fully transparent colour or a reflection that starts
    and ends transparent. A top bevel shows on the object's face; a bottom
    bevel, an extrusion and the scene itself show only when the object is
    ``turned`` (:func:`ppt_scene_turned`). A contour shows as a rim round
    the face.
    """
    name = local_name(effect.tag)
    if name == "outerShdw":
        return _effect_color_shows(effect) and (
            _effect_reaches(effect, "blurRad")
            or _effect_reaches(effect, "dist")
            or _effect_length(effect, "sx", 100000) != 100000
            or _effect_length(effect, "sy", 100000) != 100000
            or _effect_length(effect, "kx") != 0
            or _effect_length(effect, "ky") != 0
        )
    if name == "innerShdw":
        return _effect_color_shows(effect) and (_effect_reaches(effect, "blurRad") or _effect_reaches(effect, "dist"))
    if name == "prstShdw":
        return _effect_color_shows(effect)
    if name == "glow":
        return _effect_color_shows(effect) and _effect_reaches(effect, "rad")
    if name in ("softEdge", "blur"):
        return _effect_reaches(effect, "rad")
    if name == "reflection":
        return max(_effect_length(effect, "stA", 100000), _effect_length(effect, "endA")) > 0 and (
            _effect_length(effect, "endPos", 100000) > _effect_length(effect, "stPos")
        )
    if name in ("bevelT", "bevelB"):
        return (name == "bevelT" or turned) and (
            _effect_reaches(effect, "w", 76200) and _effect_reaches(effect, "h", 76200)
        )
    if name == "scene3d":
        return turned
    if name == "sp3d":
        return (
            any(
                ppt_effect_shows(bevel, turned)
                for bevel in child_elements(effect)
                if local_name(bevel.tag) in ("bevelT", "bevelB")
            )
            or (turned and _effect_reaches(effect, "extrusionH"))
            or _effect_reaches(effect, "contourW")
        )
    return False


FULL_TURN = 21600000
"""A whole turn in ``ST_PositiveFixedAngle`` sixty-thousandths of a degree."""


def ppt_scene_turned(scene: ET.Element | None) -> bool:
    """Whether an ``a:scene3d`` shows what it holds turned in three dimensions.

    A camera preset whose name ends in ``Front`` looks straight at it, which
    then shows as it would without a scene: LibreOffice and PowerPoint write
    ``orthographicFront`` beside every bevel, and LibreOffice keeps that
    camera after the bevel is taken off. A turn is a preset looking from
    another side, or an ``a:rot`` turning the camera.
    """
    camera = first_child(scene, "camera", ns=DRAWINGML_NS)
    if camera is None:
        return False
    rotation = first_child(camera, "rot", ns=DRAWINGML_NS)
    if rotation is not None and any(_effect_length(rotation, name) % FULL_TURN for name in ("lat", "lon", "rev")):
        return True
    preset = unqualified_attr(camera, "prst", "")
    return bool(preset) and not preset.endswith("Front")


def ppt_shape_fill_opacities(shape: ET.Element) -> list[float]:
    """The opacity percentages the colours of an object's own fill paint at.

    Only the colours of the fill ``p:spPr`` states directly are read -- the
    one colour of a solid fill, each stop of a gradient, the two colours of a
    pattern. The alpha on an outline, and the alpha every preset shadow
    colour carries, say nothing about how transparent the object's body is.
    A fill colour stating no ``a:alpha`` is fully opaque, the schema default,
    so it answers 100. An object with no painting fill of its own answers
    nothing.
    """
    return [
        value
        for holder in ppt_shape_property_holders(shape)
        for fill in holder
        for value in ppt_fill_opacities(fill)
    ]


def ppt_fill_opacities(fill: ET.Element | None) -> list[float]:
    """The opacity percentages the colours of one colour-painting fill paint at.

    A solid fill answers its colour, a gradient each stop, a pattern its two
    colours; a colour stating no ``a:alpha`` is fully opaque, the schema
    default. Any other element -- no fill, a picture fill, a group fill, or
    something that is not a fill -- answers nothing.
    """
    if fill is None or local_name(fill.tag) not in ("solidFill", "gradFill", "pattFill"):
        return []
    values: list[float] = []
    for color in ppt_color_elements(fill):
        alpha = first_child(color, "alpha", ns=DRAWINGML_NS)
        if alpha is None:
            values.append(100.0)
            continue
        raw = dml_positive_fixed_percentage_value(unqualified_attr(alpha, "val", None))
        if raw is not None:
            values.append(float(raw) / THOUSANDTHS_PER_PERCENT)
    return values


def ppt_url_matches(actual: object, expected: object) -> bool:
    """Whether a link target is the address a task names.

    The whole address is compared, as :func:`rules_common.urls_match` spells
    it: a missing target, a site root or a truncated address opens a
    different page, so none of them answers for a deep link.
    """
    return urls_match(actual, expected)


URL_SCHEME = re.compile(r"(?i)^[a-z][a-z0-9+.-]*:")
"""The scheme that makes a value an address rather than a site name."""


def ppt_link_reaches(actual: object, expected: object) -> bool:
    """Whether a link target reaches the address or the site a task names.

    A value written without a scheme and with no path, query or fragment,
    such as ``who.int``, names a site: any page on that host or one of its
    subdomains reaches it, and a leading ``www.`` on either side is the same
    site. Only a stored target stating ``http`` or ``https`` is on a site: a
    mail or file link is not, and neither is a target with no scheme, which
    Office and LibreOffice open as a file relative to the deck, as
    :func:`rules_common.urls_match` reads it. Every other value is an address,
    compared whole by :func:`ppt_url_matches`, so ``https://planning.dc.gov/``
    is its root page and not another page of the site.
    """
    site = str(expected or "").strip()
    if not site or URL_SCHEME.match(site) or re.search(r"[/?#]", site.rstrip("/")):
        return ppt_url_matches(actual, expected)
    site = url_key(site).removeprefix("www.")
    target = str(actual or "").strip()
    if not re.match(r"(?i)^https?://", unquote(target)):
        return False
    host = re.match(r"[^/?#]*", url_key(target)).group(0)
    return bool(site) and (host == site or host.endswith("." + site))


def ppt_referenced_relationships(
    doc: OpenXmlPackage,
    part_path: str,
) -> dict[str, dict[str, str]]:
    """The relationships of one part that something in the part actually uses.

    A relationship is live only while an ``r:`` attribute in the part names
    its id -- an ``r:id`` on a link, an ``r:embed`` on a picture. A
    relationship nothing names is left over from an edit, or was added
    without the element that would use it; the audience can never reach its
    target, so it is not returned.
    """
    root = doc.xml(part_path) if part_path else None
    if root is None:
        return {}
    named = {
        value
        for element in root.iter()
        for key, value in element.attrib.items()
        if key.startswith(f"{{{REL_NS}}}")
    }
    return {
        identifier: relationship
        for identifier, relationship in doc.rels(part_path).items()
        if identifier in named
    }


def ppt_shape_has_wordart_effect(
    shape: ET.Element,
    runs: Sequence[ET.Element] | None = None,
    *,
    doc: OpenXmlPackage | None = None,
    slide: int | None = None,
) -> bool:
    """Whether a shape's text is drawn as WordArt rather than as plain text.

    What makes WordArt is something the audience sees on the letters: a warp
    of the text body, a 3-D text body that shows -- turned by its camera, or
    bevelled, contoured or extruded (:func:`ppt_effect_shows`) -- or run
    formatting that plain text does not have -- a gradient fill of colours
    told apart (:func:`ppt_gradient_shows_colours`), a visible outline, an
    effect that shows. Markup that draws nothing does not count: the name a
    shape records, an empty ``a:effectLst`` or one holding only effects that
    draw nothing (a glow of radius 0 or a few EMUs, a fully transparent
    shadow), an outline whose fill is ``a:noFill``, an empty ``a:sp3d`` under
    a camera looking straight at the text, and the ``textNoShape`` warp
    PowerPoint writes for "no transform".

    Run formatting shows only on letters: it is read for the runs that draw
    text (:func:`_run_draws_wordart`), not for an empty run, one of spaces,
    or the properties a paragraph ends with, none of which draws a glyph to
    shadow or outline. ``runs`` narrows the runs read to the ones drawing a
    phrase, and then every one of them has to be drawn so: a glow on one word
    does not make a phrase WordArt. Without it any run drawing text answers.
    A warp or a 3-D body shapes all the text it holds. ``doc`` and ``slide``
    render a gradient's theme colours as the slide paints them.
    """
    warp = first_descendant(shape, "prstTxWarp")
    if warp is not None and unqualified_attr(warp, "prst", "") not in ("", "textNoShape"):
        return True
    if first_descendant(shape, "txSp") is not None:
        return True
    body_pr = first_descendant(shape, "bodyPr")
    turned = ppt_scene_turned(first_child(body_pr, "scene3d", ns=DRAWINGML_NS))
    solid = first_child(body_pr, "sp3d", ns=DRAWINGML_NS)
    if turned or (solid is not None and ppt_effect_shows(solid, turned)):
        return True
    body = first_child(shape, "txBody", ns=PRESENTATIONML_NS)
    paragraphs = {
        run: paragraph
        for paragraph in child_elements(body, "p", ns=DRAWINGML_NS)
        for run in paragraph
        if local_name(run.tag) in RENDERED_RUNS
    }
    list_style = first_child(body, "lstStyle", ns=DRAWINGML_NS)
    if runs is not None:
        return bool(runs) and all(
            run in paragraphs and _run_draws_wordart(run, paragraphs[run], list_style, doc, slide) for run in runs
        )
    return any(
        norm_key(text_of_xml(run)) and _run_draws_wordart(run, paragraph, list_style, doc, slide)
        for run, paragraph in paragraphs.items()
    )


def _run_draws_wordart(
    run: ET.Element,
    paragraph: ET.Element,
    list_style: ET.Element | None,
    doc: OpenXmlPackage | None = None,
    slide: int | None = None,
) -> bool:
    """Whether a run's letters are drawn with WordArt formatting (:func:`ppt_shape_has_wordart_effect`).

    The run's own properties are read, then its paragraph's defaults and its
    text box's list style for the paragraph's level; the nearest stating an
    effect list, a fill or an outline fill decides each, so a run that sets
    its own effects aside draws none of the defaults'. Properties breaking
    the ``CT_TextCharacterProperties`` sequence are not valid markup and
    state nothing, and a gradient whose stops render one colour draws the
    letters solid (:func:`ppt_gradient_shows_colours`).
    """
    holders = [
        holder
        for holder in (
            first_child(run, "rPr", ns=DRAWINGML_NS),
            first_child(first_child(paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS),
            first_child(ppt_level_properties(list_style, ppt_paragraph_level(paragraph)), "defRPr", ns=DRAWINGML_NS),
        )
        if holder is not None and ppt_character_properties_in_order(holder)
    ]

    def nearest(names: Sequence[str], within: str = "") -> ET.Element | None:
        for holder in holders:
            source = first_child(holder, within, ns=DRAWINGML_NS) if within else holder
            found = next((child for child in child_elements(source) if local_name(child.tag) in names), None)
            if found is not None:
                return found
        return None

    effects = nearest(("effectLst",))
    if effects is not None and any(ppt_effect_shows(effect) for effect in effects):
        return True
    fill = nearest(SHAPE_FILL_ELEMENTS)
    if fill is not None and local_name(fill.tag) == "gradFill" and ppt_gradient_shows_colours(fill, doc, slide):
        return True
    outline = nearest(SHAPE_FILL_ELEMENTS, "ln")
    return outline is not None and local_name(outline.tag) in VISIBLE_FILL_ELEMENTS


GRADIENT_CHANNEL_STEP = 12
"""How far apart, on some channel 0-255, two gradient stops must render for the gradient to be seen
as one: stops a shade or two apart draw the letters as a solid colour does."""

GRADIENT_OPACITY_STEP = 10.0
"""How far apart, in percent, the opacities of two gradient stops must lie to be seen."""


def ppt_gradient_shows_colours(
    gradient: ET.Element,
    doc: OpenXmlPackage | None = None,
    slide: int | None = None,
) -> bool:
    """Whether a gradient fill's stops render at least two colours told apart.

    Each stop's colour is its first child, rendered (:func:`ppt_rendered_rgb`)
    with its modifiers -- a theme colour through the slide's theme and colour
    map when ``doc`` and ``slide`` are given -- and two stops are told apart
    when they render :data:`GRADIENT_CHANNEL_STEP` apart on some channel or
    :data:`GRADIENT_OPACITY_STEP` apart in opacity: ``1D4260`` beside
    ``1D4261``, or a theme accent beside the hex it renders, draws the
    letters solid. A stop whose colour cannot be rendered (a theme colour
    without the deck) is told apart by its spelling.
    """
    stops = child_elements(first_child(gradient, "gsLst", ns=DRAWINGML_NS), "gs", ns=DRAWINGML_NS)
    master_path = ppt_slide_master_path(doc, slide) if doc is not None and slide is not None else ""
    color_map = ppt_slide_color_map(doc, slide) if doc is not None and slide is not None else None
    rendered: list[tuple[tuple[int, int, int] | None, object, float]] = [
        (
            ppt_rendered_rgb(doc, master_path, color, color_map=color_map),
            (
                color.tag,
                tuple(sorted(color.attrib.items())),
                tuple((modifier.tag, tuple(sorted(modifier.attrib.items()))) for modifier in color),
            ),
            min(ppt_fill_opacities_of(color), default=100.0),
        )
        for stop in stops
        for color in child_elements(stop)[:1]
    ]

    def apart(one: tuple[tuple[int, int, int] | None, object, float], other: tuple[tuple[int, int, int] | None, object, float]) -> bool:
        if abs(one[2] - other[2]) >= GRADIENT_OPACITY_STEP:
            return True
        if one[0] is not None and other[0] is not None:
            return not ppt_rgb_close(one[0], other[0], GRADIENT_CHANNEL_STEP - 1)
        return one[1] != other[1]

    return any(apart(one, other) for position, one in enumerate(rendered) for other in rendered[position + 1 :])


def ppt_fill_opacities_of(color: ET.Element) -> list[float]:
    """The opacity percentage one colour element paints at, as :func:`ppt_fill_opacities` reads each colour."""
    alpha = first_child(color, "alpha", ns=DRAWINGML_NS)
    if alpha is None:
        return [100.0]
    raw = dml_positive_fixed_percentage_value(unqualified_attr(alpha, "val", None))
    return [] if raw is None else [float(raw) / THOUSANDTHS_PER_PERCENT]


CHARACTER_PROPERTY_ORDER = (
    ("ln",),
    ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"),
    ("effectLst", "effectDag"),
    ("highlight",),
    ("uLnTx", "uLn"),
    ("uFillTx", "uFill"),
    ("latin",),
    ("ea",),
    ("cs",),
    ("sym",),
    ("hlinkClick",),
    ("hlinkMouseOver",),
    ("rtl",),
    ("extLst",),
)
"""The children ``CT_TextCharacterProperties`` allows, in the order it allows
them; each group is one position, holding at most one of its elements."""
CHARACTER_PROPERTY_POSITION = {
    name: position
    for position, group in enumerate(CHARACTER_PROPERTY_ORDER)
    for name in group
}


def ppt_character_properties_in_order(holder: ET.Element) -> bool:
    """Whether run properties hold their children in the schema's sequence.

    The outline is the sequence's first child. Run properties stating it
    after the fill or the typeface, or holding a child the sequence does not
    allow, are not valid markup: PowerPoint repairs the file rather than
    drawing that formatting, and LibreOffice drops it.
    """
    last = -1
    for child in child_elements(holder):
        position = CHARACTER_PROPERTY_POSITION.get(local_name(child.tag))
        if position is None or position <= last or not child.tag.startswith(
            f"{{{DRAWINGML_NS}}}"
        ):
            return False
        last = position
    return True


def ppt_find_source_file(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    wanted: str,
) -> Path | None:
    """Find a referenced source file via context or neighboring question directory."""
    if not wanted:
        return None
    if context:
        source = context.find_question_file(wanted)
        if source:
            return Path(source)
        result_path = getattr(context, "result_path", None)
        if result_path:
            result_dir = Path(result_path).resolve().parent
            source = ppt_find_source_file_in_dir(result_dir, wanted)
            if source:
                return source
            question_dir = result_dir.parent / "question"
            source = ppt_find_source_file_in_dir(question_dir, wanted)
            if source:
                return source
    if not doc.filename:
        return None
    question_dir = Path(doc.filename).resolve().parent.parent / "question"
    source = ppt_find_source_file_in_dir(question_dir, wanted)
    if source:
        return source
    return None


def ppt_find_source_file_in_dir(
    question_dir: Path,
    wanted: str,
) -> Path | None:
    """Return a matching file from a question directory."""
    if not question_dir.is_dir():
        return None
    wanted_key = norm_key(wanted)
    for candidate in question_dir.iterdir():
        if norm_key(candidate.name) == wanted_key:
            return candidate
    return None


def ppt_font_value(rpr: ET.Element | None, kind: str) -> str:
    """Return the direct typeface for one canonical font script."""
    local = SCRIPT_TAGS.get(kind)
    return unqualified_attr(first_child(rpr, local), "typeface", "") if local else ""


PLACEHOLDER_TYPE_NAMES = {
    "title": {"title", "ctrTitle"},
    "ctrtitle": {"ctrTitle"},
    "subtitle": {"subTitle"},
    "body": {"body", "obj"},
    "content": {"body", "obj"},
    "obj": {"obj"},
    "slidenumber": {"sldNum"},
    "sldnum": {"sldNum"},
    "footer": {"ftr"},
    "ftr": {"ftr"},
    "datetime": {"dt"},
    "dt": {"dt"},
    "pic": {"pic"},
    "pictureplaceholder": {"pic"},
}
"""The ``p:ph`` types each placeholder kind a task names answers to. A task
may name the kind in words or by its ``ST_PlaceholderType`` token; a title
answers for a centred title, and a content placeholder is written as
``body`` or ``obj``."""


def ppt_own_placeholder_type(shape: ET.Element) -> str:
    """The placeholder type an object itself fills, or ``""`` when it fills none.

    Only the object's own non-visual properties answer: a group holding a
    placeholder is not one. A ``p:ph`` that states no type is ``obj``, the
    schema default, which is the content placeholder of a Title and Content
    layout.
    """
    for properties in shape:
        if not local_name(properties.tag).startswith("nv"):
            continue
        placeholder = first_child(first_child(properties, "nvPr", ns=PRESENTATIONML_NS), "ph", ns=PRESENTATIONML_NS)
        if placeholder is not None:
            return unqualified_attr(placeholder, "type", "obj")
    return ""


def ppt_is_text_box(shape: ET.Element) -> bool:
    """Whether a shape is a text box, by its flag or, after a resave, its shape.

    PowerPoint marks a text box with ``p:cNvSpPr@txBox="1"``. LibreOffice drops
    that flag on resave, which leaves a text box and an empty rectangle
    inherently ambiguous: both are a ``p:sp`` drawn from the plain ``rect``
    preset. What still tells them apart is that a text box carries text and
    paints nothing -- no fill and no outline, the things that give a rectangle
    its colour -- so a bare ``rect`` that holds text and paints nothing is read
    as the text box it almost certainly is.

    A fill or outline the shape states itself decides. One it leaves unstated
    is the theme's its ``p:style`` reference selects (:func:`_style_paints`):
    LibreOffice writes a ``p:style`` on every shape it saves, a text box's
    with ``idx="0"`` references that select nothing, so the reference's index
    is what tells, not the element being there.
    """
    properties = first_child(first_child(shape, "nvSpPr", ns=PRESENTATIONML_NS), "cNvSpPr", ns=PRESENTATIONML_NS)
    if ppt_switch(properties, "txBox", False):
        return True
    if local_name(shape.tag) != "sp" or ppt_own_placeholder_type(shape):
        return False
    properties = first_child(shape, "spPr", ns=PRESENTATIONML_NS)
    geometry = first_child(properties, "prstGeom", ns=DRAWINGML_NS)
    if unqualified_attr(geometry, "prst", "") != "rect" or not norm_key(ppt_shape_text(shape)):
        return False
    line = first_child(properties, "ln", ns=DRAWINGML_NS)
    style = first_child(shape, "style", ns=PRESENTATIONML_NS)
    paints = _style_paints(properties, style, "fillRef")
    outlines = _style_paints(line, style, "lnRef")
    return not (paints or outlines)


SHAPE_FILL_ELEMENTS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
"""Every fill a shape's ``p:spPr`` or ``a:ln`` may state for itself."""

NO_STYLE_FILLS = (0, 1000)
"""The ``a:fillRef@idx`` values selecting no fill: ``0`` and ``1000`` reference
no fill style (ECMA-376 20.1.4.2.10), ``1`` to ``999`` the theme's
``a:fillStyleLst`` and ``1001`` on its ``a:bgFillStyleLst``. An ``a:lnRef``
of ``0`` selects no line likewise."""


def _style_paints(holder: ET.Element | None, style: ET.Element | None, reference: str) -> bool:
    """Whether a shape's fill (``fillRef``) or outline (``lnRef``) paints something.

    ``holder`` is the shape's ``p:spPr`` for the fill and its ``a:ln`` for
    the outline. A fill it states itself decides, ``a:noFill`` painting
    nothing. Stating none, it takes the theme style its ``p:style`` reference
    selects, which paints unless the reference's index selects nothing
    (:data:`NO_STYLE_FILLS`); with no reference nothing is painted.
    """
    stated = next(
        (child for child in (holder if holder is not None else ()) if local_name(child.tag) in SHAPE_FILL_ELEMENTS),
        None,
    )
    if stated is not None:
        return local_name(stated.tag) in VISIBLE_FILL_ELEMENTS
    selected = first_child(style, reference, ns=DRAWINGML_NS)
    if selected is None:
        return False
    index = xsd_int_value(unqualified_attr(selected, "idx", None))
    return index is None or index not in NO_STYLE_FILLS


STRAIGHT_LINE_PRESETS = frozenset({"line", "straightconnector1"})
"""The presets, folded, that draw one straight line from one corner of their
box to the other. PowerPoint's Insert > Line writes ``line``, and LibreOffice
saves that line as ``straightConnector1``; an arrowhead belongs to the
outline, not to the preset."""


def ppt_preset_key(preset: str) -> str:
    """One spelling of a preset geometry, case folded, for the presets drawing the same outline.

    The straight-line presets are one geometry (:data:`STRAIGHT_LINE_PRESETS`).
    """
    key = str(preset or "").casefold()
    return "line" if key in STRAIGHT_LINE_PRESETS else key


def ppt_shape_matches_type(shape: ET.Element, shape_type: str) -> bool:
    """Return whether an object has the requested structural type.

    A type is an object kind, a placeholder kind (:data:`PLACEHOLDER_TYPE_NAMES`),
    or a preset geometry, the straight-line presets answering for each other
    (:func:`ppt_preset_key`). Everything is read from the object itself, never
    from what it contains, so a group answers only to ``group``. The plain
    rectangle frame of a text box or a picture is not a drawn rectangle: such
    an object answers to a preset geometry only when it has been given one
    other than ``rect``.
    """
    requested = str(shape_type or "").strip()
    if not requested:
        return False
    key = re.sub(r"[^0-9a-z]", "", requested.casefold())
    element_kind = local_name(shape.tag)
    high_level = {
        "shape": "sp",
        "picture": "pic",
        "graphicframe": "graphicFrame",
        "connector": "cxnSp",
        "group": "grpSp",
    }
    if key in high_level:
        return element_kind == high_level[key]
    if element_kind == "grpSp":
        return False

    if key in PLACEHOLDER_TYPE_NAMES:
        return ppt_own_placeholder_type(shape) in PLACEHOLDER_TYPE_NAMES[key]

    if key == "text":
        return first_child(shape, "txBody") is not None
    if key == "textbox":
        return element_kind == "sp" and ppt_is_text_box(shape)
    if key == "table":
        return element_kind == "graphicFrame" and first_descendant(shape, "tbl") is not None
    if key == "chart":
        return element_kind == "graphicFrame" and first_descendant(shape, "chart") is not None
    if key == "smartart":
        return element_kind == "graphicFrame" and first_descendant(shape, "relIds") is not None

    geometry = first_child(first_child(shape, "spPr", ns=PRESENTATIONML_NS), "prstGeom", ns=DRAWINGML_NS)
    preset = unqualified_attr(geometry, "prst", "")
    if preset == "rect" and (element_kind == "pic" or ppt_is_text_box(shape)):
        return False
    return bool(preset) and ppt_preset_key(preset) == ppt_preset_key(requested)


def ppt_shape_elements(root: ET.Element | None) -> list[ET.Element]:
    """Return shape-like elements under a root."""
    if root is None:
        return []
    return [elem for elem in root.iter() if local_name(elem.tag) in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp")]


def ppt_shape_measure_cm(
    shape: ET.Element,
    prop_type: str,
) -> float | None:
    """Return shape width, height, left, or top in centimeters."""
    xfrm = first_descendant(shape, "xfrm")
    if xfrm is None:
        return None
    off = first_child(xfrm, "off")
    ext = first_child(xfrm, "ext")
    key = str(prop_type).strip().lower()
    if key == "width":
        raw = dml_positive_coordinate_value(unqualified_attr(ext, "cx", ""))
    elif key == "height":
        raw = dml_positive_coordinate_value(unqualified_attr(ext, "cy", ""))
    elif key == "left":
        raw = dml_coordinate_value(unqualified_attr(off, "x", ""))
    elif key == "top":
        raw = dml_coordinate_value(unqualified_attr(off, "y", ""))
    else:
        return None
    return raw / EMU_PER_CENTIMETER if raw is not None else None


PPT_LINE_DASHES = (
    "solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash", "lgDashDot", "lgDashDotDot",
)
"""The ``ST_PresetLineDashVal`` presets PowerPoint's Dash type menu offers, in its order.
``dot``, ``sysDashDot`` and ``sysDashDotDot`` are presets no menu item writes."""


def ppt_alignment_value(value: str) -> str:
    """Normalize alignment labels to OOXML values."""
    key = norm_key(value)
    aliases = {
        "left": "l",
        "l": "l",
        "center": "ctr",
        "centre": "ctr",
        "ctr": "ctr",
        "right": "r",
        "r": "r",
        "justify": "just",
        "justified": "just",
        "just": "just",
        "distributed": "dist",
        "dist": "dist",
    }
    return aliases.get(key, key)


COLOR_ELEMENTS = ("srgbClr", "scrgbClr", "hslClr", "sysClr", "prstClr", "schemeClr")
"""The six ways ``a:EG_ColorChoice`` spells one colour."""

COLOR_CHANGING_MODIFIERS = frozenset(
    {
        "tint", "shade", "comp", "inv", "gray",
        "hue", "hueOff", "hueMod", "sat", "satOff", "satMod",
        "lum", "lumOff", "lumMod",
        "red", "redOff", "redMod", "green", "greenOff", "greenMod",
        "blue", "blueOff", "blueMod", "gamma", "invGamma",
    }
)
"""The modifiers that change which colour is painted. The alpha family only
changes how much of it shows through, so a half-transparent red is still red."""


def ppt_color_elements(element: ET.Element | None) -> list[ET.Element]:
    """Every colour element under an element, in document order."""
    if element is None:
        return []
    return [
        color
        for color in element.iter()
        if local_name(color.tag) in COLOR_ELEMENTS
    ]


def _color_token(color: ET.Element) -> str:
    """A scheme colour spelled with the modifiers that change it.

    Without the theme a scheme colour cannot be resolved, but two uses of one
    slot are still told apart by their modifiers: ``accent1`` darkened 25% is
    not ``accent1``. A slot stated with no such modifier is its own name,
    which is what a task naming the slot compares against.
    """
    slot = unqualified_attr(color, "val", "")
    modifiers = [
        f"{local_name(modifier.tag)}={unqualified_attr(modifier, 'val', '')}"
        for modifier in color
        if local_name(modifier.tag) in COLOR_CHANGING_MODIFIERS
    ]
    return ":".join([slot, *modifiers]) if slot else ""


def ppt_color_values(
    element: ET.Element | None,
    *,
    doc: OpenXmlPackage | None = None,
    master_path: str = "",
    color_map: ET.Element | None = None,
) -> list[str]:
    """The colours painted by the colour elements under an element, as text.

    Each colour answers the six-digit hex it renders as, with its lightening
    and darkening modifiers applied, so a red darkened to a quarter of its
    lightness no longer reads as red. A scheme colour is resolved the same
    way through ``master_path``'s colour map and theme when ``doc`` is given;
    either way an unmodified one also answers its slot name (``accent1``),
    and a modified one without ``doc`` answers a token naming the slot and
    its modifiers, which matches no hex and no bare slot. ``color_map`` is
    the colour map of the part the colour is drawn on, when it overrides the
    master's (see :func:`ppt_rendered_rgb`).

    An unmodified theme slot the colour map maps a ribbon name onto also
    answers that name: LibreOffice writes the theme's text colour as ``dk1``
    where PowerPoint writes ``tx1``, and under the usual map both are
    "Text 1".
    """
    values: list[str] = []
    for color in ppt_color_elements(element):
        kind = local_name(color.tag)
        if kind == "schemeClr":
            token = _color_token(color)
            if doc is not None:
                rendered = ppt_rendered_rgb(doc, master_path, color, color_map=color_map)
                if rendered is not None:
                    values.append(_rgb_hex(rendered))
            if token:
                values.append(token)
            if doc is not None and token in DEFAULT_COLOR_MAP.values():
                mapping = color_map
                if mapping is None and master_path:
                    mapping = first_child(doc.xml(master_path), "clrMap", ns=PRESENTATIONML_NS)
                values.extend(
                    slot
                    for slot in COLOR_MAP_SLOTS
                    if unqualified_attr(mapping, slot, DEFAULT_COLOR_MAP[slot]) == token
                )
            continue
        rendered = ppt_rendered_rgb(doc, master_path, color)
        if rendered is not None:
            values.append(_rgb_hex(rendered))
    return values


def compare_ooxml_color(
    actual: str | None,
    expected: str,
    compare_kind: Compare = Compare.EQUALS,
    *,
    channel_tolerance: int = 0,
) -> bool:
    """Compare one colour value with a task's colour, through its aliases.

    Hex values and colour words compare as colours; a scheme slot compares
    with the names a task may use for it (``text1`` for ``tx1``). A slot is
    matched whole, so ``accent1`` darkened is not ``accent1``.
    ``channel_tolerance`` is passed to :func:`rules_common.compare_color` for
    a colour the scorer derived through modifiers.

    A value on either side that names no colour -- empty, or neither a hex
    colour, a colour word nor a scheme slot -- is one the caller could not
    read, so both relations fail on it, as they do in ``compare_color``.
    """
    if not (_names_color(actual) and _names_color(expected)):
        return False
    actual_aliases = ppt_theme_color_aliases(actual) | {norm_key(actual)}
    expected_aliases = ppt_theme_color_aliases(expected) | {norm_key(expected)}
    matched = compare_color(
        actual, expected, channel_tolerance=channel_tolerance
    ) or bool(actual_aliases & expected_aliases)
    if compare_kind == Compare.EQUALS:
        return matched
    if compare_kind == Compare.NOT_EQUALS:
        return not matched
    raise ValueError(f"unsupported color comparison: {compare_kind.value}")


SCHEME_SLOT_TOKEN = re.compile(r"(?i)(accent[1-6]|[dl]k[12]|lt[12]|tx[12]|bg[12]|hlink|folhlink|phclr)(:.+)?")
"""A scheme slot as :func:`ppt_color_values` spells it without the theme: its
name, then the modifiers that change it."""


def _names_color(value: str | None) -> bool:
    """Whether a colour value names a colour :func:`compare_ooxml_color` can compare.

    ``compare_color`` reads a hex colour or a colour word exactly when the
    value equals itself; a scheme slot, bare or modified, names one too.
    """
    text = str(value or "").strip()
    return bool(
        text
        and (
            compare_color(text, text)
            or ppt_theme_color_aliases(text)
            or SCHEME_SLOT_TOKEN.fullmatch(text)
        )
    )


SCHEME_COLOR_ALIASES = {
    "text1": "tx1",
    "tx1": "tx1",
    "text2": "tx2",
    "tx2": "tx2",
    "background1": "bg1",
    "bg1": "bg1",
    "background2": "bg2",
    "bg2": "bg2",
    "背景1": "bg1",
    "背景2": "bg2",
    "文字1": "tx1",
    "文本1": "tx1",
    "文字2": "tx2",
    "文本2": "tx2",
}
"""The names the ribbon and the file use for the four mapped scheme slots, the Chinese ribbon's
(``背景 1`` for Background 1, ``文字 1`` for Text 1) included."""


def ppt_theme_color_aliases(value: str | None) -> set[str]:
    """The scheme slot one whole colour value names, as a set of spellings.

    ``Accent 1`` is ``accent1``, ``Text 1`` and ``文字 1`` are ``tx1``, and
    ``Light 2`` is ``lt2`` (:data:`THEME_SLOT_NAMES`). Nothing is found
    inside a longer value, so a modified slot such as ``accent1:lumMod=75000``
    names no slot. A colour word is not handled here: ``compare_color``
    reads it as the hex it stands for.
    """
    key = norm_key(value)
    aliases = set()
    if re.fullmatch(r"accent[1-6]", key):
        aliases.add(key)
    if key in SCHEME_COLOR_ALIASES:
        aliases.add(SCHEME_COLOR_ALIASES[key])
    if key in THEME_SLOT_NAMES:
        aliases.add(norm_key(THEME_SLOT_NAMES[key]))
    return aliases


PPT_LAYOUT_ALIASES = {
    "titleSlide": {"titleslide", "标题幻灯片"},
    "titleAndContent": {"titleandcontent", "titlecontent", "标题和内容"},
    "sectionHeader": {"sectionheader", "节标题"},
    "twoContent": {"twocontent", "twoobjects", "twocolumn", "title2content", "两栏内容"},
    "comparison": {"comparison", "比较"},
    "titleonly": {"titleonly", "仅标题"},
    "blank": {"blank", "blankslide", "空白"},
    "contentwithcaption": {"contentwithcaption", "内容与标题"},
    "picturewithcaption": {"picturewithcaption", "图片与标题"},
}
"""The names each built-in layout is written under, folded by
:func:`_layout_key`: PowerPoint's English and Chinese names and LibreOffice's
("Title, Content", "Title, 2 Content", "Blank Slide")."""

PPT_LAYOUT_TYPES = {
    "titleSlide": "title",
    "titleAndContent": "obj",
    "sectionHeader": "secHead",
    "twoContent": "twoObj",
    "comparison": "twoTxTwoObj",
    "titleonly": "titleOnly",
    "blank": "blank",
    "contentwithcaption": "objTx",
    "picturewithcaption": "picTx",
}
"""The ``p:sldLayout@type`` each built-in layout is written with. The type
survives a localised or renamed layout, so it identifies the layout as well as
the name does."""


def _layout_key(value: object) -> str:
    """A layout name folded for comparison.

    Case, spacing and punctuation are dropped, and so is the ``1_`` prefix
    PowerPoint gives a layout copied in from another master.
    """
    text = re.sub(r"^\d+_", "", str(value or "").strip())
    return re.sub(r"[\W_]+", "", text.casefold())


def compare_layout_name(actual: str, expected: str, *, layout_type: str = "") -> bool:
    """Whether a layout is the one a task names.

    ``expected`` is a layout name or a built-in layout's key
    (``titleAndContent``); the layout's name answers when it is the same name
    or another name of the same built-in layout, compared whole, so "Title
    Only" is not "Title Slide". ``layout_type`` is the layout's own
    ``p:sldLayout@type`` when the caller has it, and answers for a built-in
    layout under any name.
    """
    expected_key = _layout_key(expected)
    if not expected_key:
        return False
    actual_key = _layout_key(actual)
    if actual_key == expected_key:
        return True
    for layout, names in PPT_LAYOUT_ALIASES.items():
        if expected_key != _layout_key(layout) and expected_key not in names:
            continue
        if actual_key in names or (layout_type and layout_type == PPT_LAYOUT_TYPES[layout]):
            return True
    return False


def ppt_slide_master_path(doc: OpenXmlPackage, slide: int) -> str:
    """Return the slide master path linked from a slide."""
    slide_path = doc.ppt_slide_path(slide)
    if not slide_path:
        return ""
    layout_path = ""
    for rel in doc.rels(slide_path).values():
        if "slidelayout" in rel.get("type", "").lower() and doc.has(rel.get("path", "")):
            layout_path = rel["path"]
            break
    if not layout_path:
        return ""
    for rel in doc.rels(layout_path).values():
        if "slidemaster" in rel.get("type", "").lower() and doc.has(rel.get("path", "")):
            return rel["path"]
    return ""


def ppt_run_scheme_color(rpr: ET.Element | None) -> str:
    """The colour a run's own solid fill states, as :func:`ppt_color_values` spells it.

    Only the fill of the letters is read. A run property element also holds
    the outline, the highlight and the shadow colours, and the outline comes
    first in schema order, so the first colour anywhere under it is often not
    the text colour at all.
    """
    values = ppt_color_values(first_child(rpr, "solidFill", ns=DRAWINGML_NS))
    return values[0] if values else ""


def ppt_show_pr(doc: OpenXmlPackage) -> ET.Element | None:
    """The slide show settings, ``p:showPr``, of the presentation properties part.

    Only the presentation properties part holds them. PowerPoint and
    LibreOffice find that part through ``presentation.xml``'s ``presProps``
    relationship, and ``ppt/presProps.xml`` is where every writer puts it;
    ``CT_Presentation`` has no ``showPr``, so one written into
    ``presentation.xml`` itself is never read.
    """
    path = ppt_related_part_path(doc, "ppt/presentation.xml", "presProps") or "ppt/presProps.xml"
    return first_child(doc.xml(path), "showPr", ns=PRESENTATIONML_NS)


def ppt_slide_present(doc: OpenXmlPackage, slide: object) -> bool:
    """Whether the deck reaches the one-based position a rule addresses.

    The companion to :func:`ppt_slide_indices` for the rules that address one
    slide directly: a position the deck does not reach is a reading the rule
    cannot complete, not a slide that happens to carry nothing.
    """
    index = ppt_slide_index(slide)
    return index is not None and index <= doc.ppt_slide_count()


def ppt_slide_root(doc: OpenXmlPackage, slide: int) -> ET.Element | None:
    """Return the XML root for a one-based slide."""
    path = doc.ppt_slide_path(slide)
    return doc.xml(path) if path else None


def ppt_run_with_text(root: ET.Element | None, text: str) -> ET.Element | None:
    """Return the run a target text names.

    A run whose whole text is the target, folded for case and whitespace, is
    the one it names; only when no run is does the first run containing the
    target answer. Otherwise a label such as ``BRIEF`` would select an earlier
    sentence that merely mentions "briefs".

    Only runs in the ``mc:AlternateContent`` branch that is drawn are read
    (:func:`ppt_taken_branch`).
    """
    if root is None:
        return None
    parents = ppt_parent_index(root)
    runs = [run for run in descendants(root, "r") if ppt_shown_by_powerpoint(run, parents)]
    for kind in (Compare.EQUALS, Compare.CONTAINS):
        for run in runs:
            if compare_text(text_of_xml(run), text, kind):
                return run
    return None


# ---------------------------------------------------------------------------
# Rule parameters and comparison
#
# Every presentation rule reads a slide position, folds text for comparison,
# or compares a measurement or a count against what a task asked for, so the
# readings live here once rather than once per rule module.
# ---------------------------------------------------------------------------


def ppt_slide_index(slide: object) -> int | None:
    """The one-based slide a parameter names, or None when it names none."""
    if slide is None:
        return None
    index = (
        slide
        if isinstance(slide, int) and not isinstance(slide, bool)
        else xsd_int_value(str(slide))
    )
    return index if index is not None and index >= 1 else None


def ppt_alternatives(value: object) -> list[str]:
    """The values a descriptor offers, separated by ``|``."""
    if isinstance(value, (list, tuple)):
        return [str(part) for part in value if str(part).strip()]
    return [part for part in split_values(str(value or "")) if part.strip()]


def ppt_text_keys(rule: RuleDefinition, name: str) -> list[str]:
    """Return the normalized alternatives one text parameter states."""
    return [
        key
        for value in ppt_alternatives(rule.params.get(name))
        if (key := norm_key(value))
    ]


def ppt_rule_count_matches(actual: int, rule: RuleDefinition) -> bool:
    """Compare a count with one presentation rule's count assertion."""
    return compare_count(
        actual,
        rule.params.get("expected_count"),
        rule.params.get("count_comparison", Compare.EQUALS),
    )


# ---------------------------------------------------------------------------
# Slide geometry and media
#
# A slide is addressed by its one-based position in presentation order, and
# every measurement below converts the units the file stores: DrawingML
# coordinates are EMUs, a rotation is sixty-thousandths of a degree, and a
# blip alpha is thousandths of one percent of remaining opacity.
# ---------------------------------------------------------------------------

MEDIA_FILE_ELEMENTS = ("audioFile", "videoFile")

PPT_TEXT_ANCHORS = {"top": "t", "center": "ctr", "bottom": "b"}
"""Where text sits down its box, as ``a:bodyPr@anchor`` spells it.

A table cell and a text box hold their text the same way and are asked about
with the same three words, so the mapping is stated once here.
"""


def ppt_shape_tree(doc: OpenXmlPackage, slide: object) -> ET.Element | None:
    """Return one slide's shape tree, addressed by presentation order."""
    index = xsd_int_value(str(slide)) if not isinstance(slide, int) else slide
    if index is None or index < 1:
        return None
    path = doc.ppt_slide_path(index)
    return ppt_part_shape_tree(doc, path) if path else None


def ppt_part_shape_tree(doc: OpenXmlPackage, part_path: str) -> ET.Element | None:
    """Return the shape tree of a slide, layout, or master part."""
    root = doc.xml(part_path) if part_path else None
    common_slide_data = first_child(root, "cSld", ns=PRESENTATIONML_NS)
    return first_child(common_slide_data, "spTree", ns=PRESENTATIONML_NS)


def ppt_media_kind(
    shape: ET.Element,
    *,
    doc: OpenXmlPackage | None = None,
    part_path: str = "",
) -> str:
    """Return "audio" or "video" when a picture is really a media object.

    PowerPoint stores a sound or a movie as a ``p:pic`` holding an
    ``a:audioFile`` or ``a:videoFile``: the picture is the poster frame the
    audience clicks, not a picture the author placed on the slide.

    Given the package and the part the picture is on, what the element's
    ``r:link`` reaches decides when the package declares it ``audio/*`` or
    ``video/*`` (:func:`ppt_part_content_type`): python-pptx inserts a sound
    only as a movie, an ``a:videoFile`` linking a part declared
    ``audio/wav``, which plays as a sound and which LibreOffice saves as an
    ``a:audioFile``. A file outside the package, or one declared neither,
    is what the element names.
    """
    non_visual = first_child(shape, "nvPicPr", ns=PRESENTATIONML_NS)
    properties = first_child(non_visual, "nvPr", ns=PRESENTATIONML_NS)
    for name in MEDIA_FILE_ELEMENTS:
        element = first_child(properties, name, ns=DRAWINGML_NS)
        if element is None:
            continue
        relationship = (
            doc.rels(part_path).get(ns_attr(element, REL_NS, "link", ""))
            if doc is not None and part_path
            else None
        )
        if relationship is not None and relationship.get("mode", "").lower() != "external":
            declared = ppt_part_content_type(doc, relationship.get("path", ""))
            media = declared.split("/", 1)[0].strip().lower()
            if media in ("audio", "video"):
                return media
        return name.removesuffix("File")
    return ""


def ppt_part_content_type(doc: OpenXmlPackage, path: str) -> str:
    """The content type ``[Content_Types].xml`` declares for one part, or "" when it declares none.

    The part's own ``Override`` decides, else the ``Default`` for its extension.
    """
    name = doc.canonical_name(path) if path else None
    if name is None:
        return ""
    types = doc.xml("[Content_Types].xml")
    declarations = list(types) if types is not None else []
    for declaration in declarations:
        if (
            local_name(declaration.tag) == "Override"
            and str(declaration.get("PartName", "")).lstrip("/").lower() == name.lower()
        ):
            return str(declaration.get("ContentType", ""))
    extension = Path(name).suffix[1:].lower()
    for declaration in declarations:
        if (
            local_name(declaration.tag) == "Default"
            and extension
            and str(declaration.get("Extension", "")).lower() == extension
        ):
            return str(declaration.get("ContentType", ""))
    return ""


def ppt_direct_media_objects(
    shape_tree: ET.Element | None,
    kind: str = "",
) -> list[ET.Element]:
    """Return the sound or movie objects a part places on its shape tree."""
    picture_tag = f"{{{PRESENTATIONML_NS}}}pic"
    return [
        child
        for child in (shape_tree if shape_tree is not None else ())
        if child.tag == picture_tag
        and ppt_media_kind(child) in ((kind,) if kind else ("audio", "video"))
    ]


def ppt_slide_timing(doc: OpenXmlPackage, slide: object) -> ET.Element | None:
    """The ``p:timing`` one slide states, directly or in the ``mc:AlternateContent`` branch PowerPoint takes.

    PowerPoint writes a slide's timing inside ``mc:AlternateContent`` when an
    effect needs a PowerPoint 2010 extension (``p14``), with a plainer copy
    in ``mc:Fallback``; the branch it takes is the one read
    (:func:`ppt_taken_branch`).
    """
    index = xsd_int_value(str(slide)) if not isinstance(slide, int) else slide
    if index is None or index < 1:
        return None
    path = doc.ppt_slide_path(index)
    root = doc.xml(path) if path else None
    if root is None:
        return None
    timing = first_child(root, "timing", ns=PRESENTATIONML_NS)
    if timing is not None:
        return timing
    for alternate in child_elements(root, "AlternateContent", ns=MARKUP_COMPATIBILITY_NS):
        timing = first_child(ppt_taken_branch(alternate), "timing", ns=PRESENTATIONML_NS)
        if timing is not None:
            return timing
    return None


def ppt_transform_parts(
    transform: ET.Element | None,
) -> tuple[tuple[int, int] | None, tuple[int, int] | None]:
    """The offset and the extent one ``a:xfrm`` states, in EMUs, each None where it states none.

    The two are separate children, and a placeholder may state one without
    the other: python-pptx moves a placeholder that inherits its rectangle by
    writing ``a:off`` alone.
    """
    offset = first_child(transform, "off", ns=DRAWINGML_NS)
    extent = first_child(transform, "ext", ns=DRAWINGML_NS)
    x = dml_coordinate_value(unqualified_attr(offset, "x", None))
    y = dml_coordinate_value(unqualified_attr(offset, "y", None))
    width = dml_positive_coordinate_value(unqualified_attr(extent, "cx", None))
    height = dml_positive_coordinate_value(unqualified_attr(extent, "cy", None))
    return (
        None if x is None or y is None else (x, y),
        None if width is None or height is None else (width, height),
    )


def ppt_transform(shape: ET.Element | None) -> tuple[int, int, int, int] | None:
    """Return a shape's offset and extent in EMUs, or None when it has none."""
    properties = first_child(shape, "spPr", ns=PRESENTATIONML_NS)
    offset, extent = ppt_transform_parts(first_child(properties, "xfrm", ns=DRAWINGML_NS))
    if offset is None or extent is None:
        return None
    return *offset, *extent


def ppt_rotation_degrees(shape: ET.Element | None) -> float | None:
    """Return a shape's clockwise rotation in degrees.

    An ``a:xfrm`` stating no ``rot`` is upright, the schema default 0; only
    a ``rot`` that is not an angle reads as None.
    """
    properties = first_child(shape, "spPr", ns=PRESENTATIONML_NS)
    transform = first_child(properties, "xfrm", ns=DRAWINGML_NS)
    stated = unqualified_attr(transform, "rot", None)
    if stated is None:
        return 0.0
    raw = xsd_int_value(stated)
    return None if raw is None else raw / EMU_PER_DEGREE


def ppt_slide_size(doc: OpenXmlPackage) -> tuple[int, int] | None:
    """Return the presentation's slide width and height in EMUs."""
    presentation = doc.xml("ppt/presentation.xml")
    slide_size = first_child(presentation, "sldSz", ns=PRESENTATIONML_NS)
    width = dml_positive_coordinate_value(unqualified_attr(slide_size, "cx", None))
    height = dml_positive_coordinate_value(unqualified_attr(slide_size, "cy", None))
    if not width or not height:
        return None
    return width, height


def ppt_switch(element: ET.Element | None, name: str, default: bool) -> bool:
    """An ``xsd:boolean`` attribute of an element, or ``default`` where it is not stated.

    The value is read as Office and LibreOffice both read it
    (:func:`xsd_boolean_value`): a spelling the two may read differently
    raises :class:`~.ooxml.UnreadableValue`, so the rule reading it fails, and its
    negation with it.
    """
    value = unqualified_attr(element, name, None)
    return default if value is None else xsd_boolean_value(value)


def ppt_shape_labels(shape: ET.Element | None) -> tuple[str, str]:
    """Return the name and the alternative text a shape records for itself."""
    properties = first_descendant(shape, "cNvPr")
    return (
        unqualified_attr(properties, "name", ""),
        unqualified_attr(properties, "descr", ""),
    )


def ppt_source_contents(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    wanted: str,
) -> tuple[bytes, ...]:
    """The contents a source file a rule names can have.

    When the task ships the file, its bytes; otherwise what the seed holds as
    that file (:func:`seed_file_bytes`), and nothing when it holds none.
    """
    source = ppt_find_source_file(doc, context, wanted)
    if source is not None and source.is_file():
        return (source.read_bytes(),)
    return seed_file_bytes(context, wanted)


def ppt_blip_transparency_percent(blip: ET.Element | None) -> float | None:
    """Return how transparent a picture fill is, as a percentage.

    DrawingML stores the surviving opacity in ``a:alphaModFix@amt``, so a
    picture at 35% transparency carries ``amt="65000"``.
    """
    alpha = first_child(blip, "alphaModFix", ns=DRAWINGML_NS)
    amount = dml_positive_fixed_percentage_value(unqualified_attr(alpha, "amt", None))
    return None if amount is None else 100.0 - float(amount) / THOUSANDTHS_PER_PERCENT


def ppt_parent_index(element: ET.Element | None) -> dict[ET.Element, ET.Element]:
    """Return each descendant's parent, so a rule can walk back up the tree."""
    if element is None:
        return {}
    return {child: parent for parent in element.iter() for child in parent}


def ppt_nearest_ancestor(
    element: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
    local: str,
) -> ET.Element | None:
    """Return the nearest enclosing element with the wanted local name."""
    ancestor = parents.get(element)
    while ancestor is not None and local_name(ancestor.tag) != local:
        ancestor = parents.get(ancestor)
    return ancestor


def ppt_layout_path(doc: OpenXmlPackage, slide: object) -> str:
    """Return the layout part one slide applies."""
    index = xsd_int_value(str(slide)) if not isinstance(slide, int) else slide
    if index is None or index < 1:
        return ""
    slide_path = doc.ppt_slide_path(index)
    return ppt_related_part_path(doc, slide_path or "", "slideLayout")


def ppt_related_part_path(
    doc: OpenXmlPackage,
    part_path: str,
    relationship: str,
) -> str:
    """Return the single part one part relates to by typed relationship."""
    if not part_path:
        return ""
    wanted = relationship_uri(relationship)
    return next(
        (
            rel.get("path", "")
            for rel in doc.rels(part_path).values()
            if rel.get("type") == wanted and doc.has(rel.get("path", ""))
        ),
        "",
    )


# ---------------------------------------------------------------------------
# Slide text
#
# Text on a slide is rendered by a chain of parts, not by the slide alone: a
# run states what it wants, and everything it leaves unstated comes from the
# shape's own list style, from the same placeholder on the layout and on the
# master, from the shape's style, from the master's text style for that kind
# of placeholder -- or the presentation's default text style for a shape that
# fills none -- and last from the theme's font scheme. The helpers below
# expose that chain once so a rule asks what a paragraph or a run actually
# renders as, rather than naming the source it hopes to find the answer in.
# ---------------------------------------------------------------------------

MASTER_PLACEHOLDERS = {
    "title": "title",
    "ctrTitle": "title",
    "subTitle": "body",
    "body": "body",
    "obj": "body",
    "chart": "body",
    "tbl": "body",
    "clipArt": "body",
    "dgm": "body",
    "media": "body",
    "pic": "body",
    "dt": "dt",
    "ftr": "ftr",
    "sldNum": "sldNum",
}
"""The master placeholder each kind of placeholder inherits from.

A master holds only a title, a body, and the date, footer and slide-number
furniture: a centred title inherits the title, and a subtitle and every
content placeholder -- ``obj`` and the typed ones for a chart, a table or a
picture -- inherit the body."""

MASTER_TEXT_STYLES = {
    "title": "titleStyle",
    "ctrTitle": "titleStyle",
    **{
        kind: "bodyStyle"
        for kind, master_kind in MASTER_PLACEHOLDERS.items()
        if master_kind == "body"
    },
}
"""The master text style each kind of placeholder inherits from. A placeholder
of any other kind - a footer, a date, a slide number - inherits from
``p:otherStyle``; a shape that fills no placeholder at all inherits from the
presentation's ``p:defaultTextStyle`` instead."""


def ppt_slide_indices(doc: OpenXmlPackage, slide: object = None) -> list[int]:
    """The one-based slide positions a rule addresses.

    ``None`` addresses every slide in presentation order, which is what a rule
    that names no slide means.

    A position the deck does not reach addresses no slide at all. Returning it
    anyway let every rule downstream read the missing slide as an empty one and
    report "this slide carries no notes" about a slide that is not there --
    a correct-looking answer to a question nobody asked. Whether the deck is
    long enough is asked with ``ppt_slide_count``.
    """
    count = doc.ppt_slide_count()
    if slide is None:
        return list(range(1, count + 1))
    index = (
        slide
        if isinstance(slide, int) and not isinstance(slide, bool)
        else xsd_int_value(str(slide))
    )
    return [index] if index is not None and 1 <= index <= count else []


def ppt_text_shapes(shape_tree: ET.Element | None) -> list[ET.Element]:
    """Every shape on a shape tree that can hold text, groups included.

    A shape inside a group is still a shape the audience sees, so it is
    returned alongside the ones the tree places directly. A shape hidden in
    the Selection Pane, or inside a hidden group, is not seen, and neither is
    one in an ``mc:AlternateContent`` branch PowerPoint does not take
    (:func:`ppt_shown_by_powerpoint`).
    """
    if shape_tree is None:
        return []
    parents = ppt_parent_index(shape_tree)
    return [
        element
        for element in shape_tree.iter()
        if local_name(element.tag) == "sp" and ppt_shown_by_powerpoint(element, parents)
    ]


def ppt_shape_text(shape: ET.Element | None) -> str:
    """The text a shape shows, with its runs joined as the audience reads them."""
    return text_of_xml(first_child(shape, "txBody", ns=PRESENTATIONML_NS))


def ppt_key_said(key: str, label: str) -> bool:
    """Whether a folded label says a folded key, without cutting a number short.

    The key may be part of a longer label -- a phrase inside a sentence, a
    name inside "Title 1 copy" -- but "Title 1" is not "Title 10": where the
    key ends or starts with a digit, the label must not carry the number on
    past it.
    """
    if not key:
        return False
    start = label.find(key)
    while start >= 0:
        end = start + len(key)
        if not (
            (key[-1].isdigit() and end < len(label) and label[end].isdigit())
            or (key[0].isdigit() and start > 0 and label[start - 1].isdigit())
        ):
            return True
        start = label.find(key, start + 1)
    return False


def ppt_label_level(key: str, label: str) -> int:
    """How closely a folded label answers to a folded key: 2 it is the key, 1 it says it (:func:`ppt_key_said`), 0 neither."""
    if key and key == label:
        return 2
    return 1 if ppt_key_said(key, label) else 0


def _word_class(char: str) -> str:
    """What kind of word a character belongs to: CJK, other letters, digits, or none.

    Two neighbouring characters of the same class run on as one word. A CJK
    ideograph, kana or hangul syllable runs on into the next one, as the
    script writes words without spaces, so a run of them reads as one word.
    """
    if not char:
        return ""
    if char.isdigit():
        return "digit"
    if char.isalpha():
        code = ord(char)
        cjk = (
            0x2E80 <= code <= 0x9FFF
            or 0xAC00 <= code <= 0xD7AF
            or 0xF900 <= code <= 0xFAFF
            or 0x20000 <= code <= 0x3FFFF
        )
        return "cjk" if cjk else "letter"
    return ""


def ppt_name_level(key: object, name: str) -> int:
    """How closely a recorded name answers to a key: 2 it is the key, 1 it carries it as whole words, 0 neither.

    Both are compared folded, whitespace removed and letter case folded, as
    every label is. A key inside a longer name has to start and end where a
    word of the name, as recorded, does (:func:`_word_class`): "Title" is in
    "Title 1" and "Main Title", but not in "Subtitle 2"; "标题" is in "标题 1"
    but not in "副标题 2"; "Title 1" is not in "Title 10". A shape's name and
    alternative text are words a task quotes, unlike the text it shows, which
    a phrase may sit anywhere inside (:func:`ppt_key_said`).
    """
    wanted = norm_key(key)
    folded: list[str] = []
    places: list[int] = []
    for place, char in enumerate(name):
        if char.isspace():
            continue
        for piece in norm_key(char):
            folded.append(piece)
            places.append(place)
    label = "".join(folded)
    if not wanted:
        return 0
    if wanted == label:
        return 2

    def joins(one: str, other: str) -> bool:
        kind = _word_class(one)
        return bool(kind) and kind == _word_class(other)

    start = label.find(wanted)
    while start >= 0:
        first, last = places[start], places[start + len(wanted) - 1]
        before = name[first - 1] if first else ""
        after = name[last + 1] if last + 1 < len(name) else ""
        if not joins(before, name[first]) and not joins(name[last], after):
            return 1
        start = label.find(wanted, start + 1)
    return 0


PLACEHOLDER_NAME_KINDS = {
    **dict.fromkeys(("title", "verticaltitle", "标题", "竖排标题"), ("title", "ctrTitle")),
    **dict.fromkeys(("subtitle", "副标题"), ("subTitle",)),
    **dict.fromkeys(
        ("textplaceholder", "verticaltextplaceholder", "文本占位符", "竖排文字占位符"), ("body",)
    ),
    **dict.fromkeys(("contentplaceholder", "verticalcontentplaceholder", "内容占位符"), ("body", "obj")),
    **dict.fromkeys(("dateplaceholder", "日期占位符"), ("dt",)),
    **dict.fromkeys(("footerplaceholder", "页脚占位符"), ("ftr",)),
    **dict.fromkeys(("slidenumberplaceholder", "幻灯片编号占位符", "灯片编号占位符"), ("sldNum",)),
    **dict.fromkeys(("headerplaceholder", "页眉占位符"), ("hdr",)),
}
"""The names PowerPoint gives a placeholder it lays out ("Title 1", "Content
Placeholder 2"), less their number and folded, and the ``p:ph@type`` of the
placeholders each names. Only the kinds LibreOffice saves as placeholders are
here (:func:`ppt_placeholder_saved_as_one`)."""

SAVED_PLACEHOLDERS = frozenset({"title", "ctrTitle", "subTitle", "body", "obj", "dt", "ftr", "sldNum", "hdr"})
"""The placeholder kinds LibreOffice saves as placeholders, renamed "PlaceHolder
N". A picture, table, chart, diagram or media placeholder, empty or filled, it
saves as an ordinary picture or frame under the name it had."""

ANY_GEOMETRY_PLACEHOLDERS = frozenset({"title", "ctrTitle", "subTitle"})
"""The placeholders LibreOffice keeps as placeholders whatever preset shape
they are given; it saves any other drawn as a preset other than ``rect`` as an
ordinary shape under the name it had."""


def ppt_placeholder_saved_as_one(shape: ET.Element | None) -> bool:
    """Whether an object fills a placeholder LibreOffice saves as a placeholder.

    It is a shape filling a kind of :data:`SAVED_PLACEHOLDERS`, and other
    than a title or subtitle (:data:`ANY_GEOMETRY_PLACEHOLDERS`) drawn as a
    rectangle or as the shape its layout gives it: a content placeholder
    given rounded corners (Change Shape), a picture placeholder, or a table
    in a content placeholder comes back from a LibreOffice save as an
    ordinary object keeping its own name. Only the object's own preset is
    read; one its layout's placeholder gives it is not.
    """
    if shape is None or local_name(shape.tag) != "sp":
        return False
    kind = ppt_own_placeholder_type(shape)
    if kind not in SAVED_PLACEHOLDERS:
        return False
    geometry = first_child(first_child(shape, "spPr", ns=PRESENTATIONML_NS), "prstGeom", ns=DRAWINGML_NS)
    return kind in ANY_GEOMETRY_PLACEHOLDERS or unqualified_attr(geometry, "prst", "rect") == "rect"


def placeholder_kind_level(shape: ET.Element | None, descriptor: str) -> int:
    """1 when a placeholder answers to a descriptor by the name PowerPoint gives its kind, else 0.

    A placeholder LibreOffice saves as one (:func:`ppt_placeholder_saved_as_one`)
    answers to the name PowerPoint gives a placeholder of its kind
    (:data:`PLACEHOLDER_NAME_KINDS`), number aside: "Content Placeholder 2"
    is a body placeholder whatever the file calls it. It never answers to a
    name of its own (:func:`ppt_shape_own_labels`). A group is no
    placeholder, whatever its members fill, and nor is an object LibreOffice
    saves as an ordinary one, which answers to its own labels.
    """
    if not ppt_placeholder_saved_as_one(shape):
        return 0
    kind = ppt_placeholder(shape)[0]
    return int(bool(kind) and kind in PLACEHOLDER_NAME_KINDS.get(norm_key(descriptor).rstrip("0123456789"), ()))


def ppt_shape_own_labels(shape: ET.Element | None) -> tuple[str, str]:
    """The name and alternative text an object records that a task may call it by; none for a placeholder.

    LibreOffice renames every placeholder "PlaceHolder N" when it saves and
    drops its alternative text, so labels a seed or python-pptx gave one are
    gone after Ctrl+S, and reading them would let a rule hold before the save
    and fail after it, or the other way round. A placeholder answers to the
    name of its kind instead (:func:`placeholder_kind_level`); an object
    filling no placeholder keeps both labels through the save and answers to
    them (:func:`ppt_shape_labels`), and so does one filling a placeholder
    LibreOffice saves as an ordinary object under its own name
    (:func:`ppt_placeholder_saved_as_one`), which is what it answers to
    before the save and after it.
    """
    if shape is None or ppt_placeholder_saved_as_one(shape):
        return "", ""
    return ppt_shape_labels(shape)


def ppt_label_phrases(descriptor: object) -> list[str]:
    """The labels a descriptor names a shape by: a list's entries, or one text whole.

    A text is one label, ``|`` and all: a title such as "Lumen/Sonic | Field
    Notes" is quoted as it is shown, and splitting it would let a shape
    showing only "Lumen/Sonic" answer for it. Only where a rule offers
    alternatives does ``|`` separate them (:func:`ppt_shapes_answering`).
    """
    if isinstance(descriptor, (list, tuple)):
        return ppt_alternatives(descriptor)
    text = str(descriptor or "")
    return [text] if text.strip() else []


def _label_match(shape: ET.Element | None, descriptor: object, *, named_only: bool = False) -> int:
    """How closely a shape's labels answer to a descriptor, the best of them.

    The text it shows answers as :func:`ppt_label_level` reads it, its name
    and alternative text as :func:`ppt_name_level` does, and a placeholder
    by the name of its kind in place of its own labels
    (:func:`placeholder_kind_level`, :func:`ppt_shape_own_labels`);
    ``named_only`` leaves the text out. The descriptor is read as
    :func:`ppt_label_phrases` reads it.
    """
    text = "" if named_only else norm_key(text_of_xml(shape))
    names = [value for value in ppt_shape_own_labels(shape) if value]
    levels = [
        level
        for part in ppt_label_phrases(descriptor)
        for level in (
            *([ppt_label_level(norm_key(part), text)] if text else []),
            *(ppt_name_level(part, value) for value in names),
            placeholder_kind_level(shape, part),
        )
    ]
    return max(levels, default=0)


def ppt_shape_named(shape: ET.Element | None, name: object) -> bool:
    """Whether a shape carries a name, by its own name or its alternative text.

    The text the shape shows is deliberately not consulted: a rule that
    asserts what a shape says cannot also find the shape by what it says. A
    name is one label, ``|`` included (:func:`ppt_label_phrases`), and it
    may be whole words of a longer name (:func:`ppt_name_level`). A
    placeholder carries the name of its kind instead of labels of its own
    (:func:`ppt_shape_own_labels`). Where a
    rule means one shape among several, see :func:`ppt_shapes_answering`,
    which prefers a shape named exactly that.
    """
    return _label_match(shape, name, named_only=True) > 0


def ppt_shape_answers_to(shape: ET.Element, descriptor: object) -> bool:
    """Whether a shape answers to a label a task uses for it.

    A task refers to a shape by what it says, by the name the file records for
    it, or by its alternative text, and a solver who inserts a shape controls
    only the first of those, so all three answer. A descriptor is one label,
    ``|`` included (:func:`ppt_label_phrases`), and it may be part of what
    the shape says (:func:`ppt_key_said`) or whole words of its name or
    alternative text (:func:`ppt_name_level`), a placeholder's by the name of
    its kind (:func:`ppt_shape_own_labels`). Where a task means one shape
    among several, see :func:`ppt_shapes_answering`.
    """
    return _label_match(shape, descriptor) > 0


def ppt_object_answers_to(shape: ET.Element, descriptor: object) -> bool:
    """Whether an object answers to a label a task uses for it (:func:`ppt_shape_answers_to`).

    A group answers only to its own name and alternative text: the text it
    shows is its members', and each member answers for that itself.
    """
    if local_name(shape.tag) == "grpSp":
        return ppt_shape_named(shape, descriptor)
    return ppt_shape_answers_to(shape, descriptor)


def ppt_shape_answer_level(shape: ET.Element | None, descriptor: object, *, named_only: bool = False) -> int:
    """How closely a shape answers to a label: 2 one of its labels is it, 1 one says it, 0 none.

    The text it shows answers as :func:`ppt_shape_answers_to` reads it, its
    name and alternative text as :func:`ppt_shape_named` does; ``named_only``
    leaves the text out. A rule choosing among shapes keeps the best ones
    (:func:`ppt_shapes_answering`).
    """
    return _label_match(shape, descriptor, named_only=named_only)


def ppt_shapes_answering(
    shapes: Sequence[ET.Element],
    descriptor: object,
    *,
    named_only: bool = False,
    alternatives: bool = True,
) -> list[ET.Element]:
    """The shapes a label means, among the shapes it could mean.

    A shape whose text, name or alternative text *is* the label is the one
    meant, so when any shape has it exactly, only those answer: "Arrow"
    means the shape named "Arrow", not "Arrow 2" beside it. Otherwise every
    shape whose labels say it answers (:func:`ppt_shape_answers_to`).
    ``named_only`` reads names and alternative text alone
    (:func:`ppt_shape_named`).

    A label is read whole first (:func:`ppt_label_phrases`). Where a rule
    offers alternatives separated by ``|`` -- an animation's shape sequence
    does -- and no shape answers to the label whole, each alternative is a
    label of its own; ``alternatives`` false keeps the label whole, as a
    rule quoting the text a shape shows does.
    """

    def answering(label: object) -> list[ET.Element]:
        scored = [(shape, ppt_shape_answer_level(shape, label, named_only=named_only)) for shape in shapes]
        best = max((score for _shape, score in scored), default=0)
        return [shape for shape, score in scored if best and score == best]

    found = answering(descriptor)
    if found or not alternatives or isinstance(descriptor, (list, tuple)):
        return found
    return answering(ppt_alternatives(descriptor))


def ppt_placeholder(shape: ET.Element | None) -> tuple[str, str]:
    """The placeholder a shape fills, as its kind and its index.

    A ``p:ph`` that states no kind is a body placeholder, and a shape with no
    ``p:ph`` fills none, which is spelled as an empty kind.
    """
    placeholder = first_descendant(shape, "ph")
    if placeholder is None:
        return "", ""
    return (
        unqualified_attr(placeholder, "type", "body"),
        unqualified_attr(placeholder, "idx", ""),
    )


def ppt_placeholder_shape(
    doc: OpenXmlPackage,
    part_path: str,
    kind: str,
    index: str,
) -> ET.Element | None:
    """The shape on a layout or master that fills one placeholder.

    A layout placeholder is the one of the same kind and index; ``obj`` and
    ``body`` are one kind here, because a content placeholder that states no
    type is written either way. A slide's subtitle or centred title on a
    layout laying out none takes the layout's body or title instead
    (:data:`LAYOUT_PLACEHOLDER_FALLBACKS`). A master placeholder is found by
    kind alone, folded through :data:`MASTER_PLACEHOLDERS`: a master has one
    body, and a layout's second content placeholder (``idx="2"``) inherits it
    as much as the first does.

    A placeholder hidden in Slide Master view still lends its position and
    formatting to the slides' placeholders, so it is found like any other;
    only the ``mc:AlternateContent`` branch PowerPoint takes is read.
    """
    if not kind:
        return None
    root = doc.xml(part_path) if part_path else None
    on_master = root is not None and local_name(root.tag) == "sldMaster"
    if on_master:
        kind = MASTER_PLACEHOLDERS.get(kind, kind)
    tree = ppt_part_shape_tree(doc, part_path)
    if tree is None:
        return None
    parents = ppt_parent_index(tree)
    shapes = [
        (shape, *ppt_placeholder(shape))
        for shape in tree.iter()
        if local_name(shape.tag) == "sp" and ppt_in_taken_branch(shape, parents)
    ]
    if on_master:
        return next(
            (shape for shape, shape_kind, _index in shapes if MASTER_PLACEHOLDERS.get(shape_kind, shape_kind) == kind),
            None,
        )
    for wanted in (kind, LAYOUT_PLACEHOLDER_FALLBACKS.get(kind, "")):
        for shape, shape_kind, shape_index in shapes:
            if not wanted or _layout_placeholder_kind(shape_kind) != _layout_placeholder_kind(wanted):
                continue
            if index and shape_index and shape_index != index:
                continue
            return shape
    return None


LAYOUT_PLACEHOLDER_FALLBACKS = {"subTitle": "body", "ctrTitle": "title"}
"""The layout placeholder a slide's subtitle or centred title takes what it
leaves unstated from when its layout lays out none of its kind. LibreOffice
writes a Title Slide layout's subtitle as a ``body`` and its centred title as
a ``title``, and draws a slide's ``subTitle`` and ``ctrTitle`` from them, so
a placeholder python-pptx or PowerPoint adds to such a slide is drawn in the
layout's body and title formatting."""


def _layout_placeholder_kind(kind: str) -> str:
    return "body" if kind == "obj" else kind


def ppt_paragraph_level(paragraph: ET.Element | None) -> int:
    """A paragraph's zero-based outline level."""
    properties = first_child(paragraph, "pPr", ns=DRAWINGML_NS)
    return dml_text_indent_level_value(unqualified_attr(properties, "lvl", None)) or 0


def ppt_level_properties(
    list_style: ET.Element | None,
    level: int,
) -> ET.Element | None:
    """The paragraph properties one list style states for a zero-based level."""
    if list_style is None or not 0 <= level <= 8:
        return None
    return first_child(list_style, f"lvl{level + 1}pPr", ns=DRAWINGML_NS)


def _shape_list_styles(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    level: int,
) -> tuple[list[ET.Element], list[ET.Element]]:
    """A shape's inherited list-style levels, split where its own shape stops.

    The first list holds what the shape and the placeholders it fills on the
    layout and the master state in their own ``a:lstStyle``; the second what
    the deck's text styles state: the master's style for that kind of
    placeholder, or, for a shape that fills no placeholder, the
    presentation's ``p:defaultTextStyle``. A text box or an inserted shape
    draws from the presentation's default style in PowerPoint and in
    LibreOffice alike -- the master's ``p:otherStyle`` is for the master's own
    furniture -- and that style's ``a:defPPr`` answers what its level leaves
    unstated.
    """
    kind, index = ppt_placeholder(shape)
    layout_path = ppt_layout_path(doc, slide)
    master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    sources = [shape]
    sources.extend(
        inherited
        for path in (layout_path, master_path)
        if (inherited := ppt_placeholder_shape(doc, path, kind, index)) is not None
    )
    own = [
        ppt_level_properties(
            first_child(
                first_child(source, "txBody", ns=PRESENTATIONML_NS),
                "lstStyle",
                ns=DRAWINGML_NS,
            ),
            level,
        )
        for source in sources
    ]
    if kind:
        text_styles = first_child(
            doc.xml(master_path) if master_path else None,
            "txStyles",
            ns=PRESENTATIONML_NS,
        )
        styles = [
            ppt_level_properties(
                first_child(
                    text_styles,
                    MASTER_TEXT_STYLES.get(kind, "otherStyle"),
                    ns=PRESENTATIONML_NS,
                ),
                level,
            )
        ]
    else:
        default_style = ppt_default_text_style(doc)
        styles = [
            ppt_level_properties(default_style, level),
            first_child(default_style, "defPPr", ns=DRAWINGML_NS),
        ]
    return (
        [holder for holder in own if holder is not None],
        [holder for holder in styles if holder is not None],
    )


def ppt_default_text_style(doc: OpenXmlPackage) -> ET.Element | None:
    """The presentation's ``p:defaultTextStyle``, the text style of shapes that fill no placeholder."""
    return first_child(doc.xml("ppt/presentation.xml"), "defaultTextStyle", ns=PRESENTATIONML_NS)


def ppt_inherited_paragraph_properties(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    level: int,
) -> list[ET.Element]:
    """The list-style properties a shape's paragraphs inherit, nearest first."""
    own, styles = _shape_list_styles(doc, slide, shape, level)
    return own + styles


def ppt_paragraph_properties(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
) -> list[ET.Element]:
    """The properties that decide a paragraph's layout, nearest first."""
    own = first_child(paragraph, "pPr", ns=DRAWINGML_NS)
    inherited = ppt_inherited_paragraph_properties(
        doc, slide, shape, ppt_paragraph_level(paragraph)
    )
    return ([own] if own is not None else []) + inherited


THEME_FONT_INDEXES = {"major": "mj", "minor": "mn"}
"""The theme font a shape style's ``a:fontRef@idx`` names; ``none`` names none."""


def ppt_style_font_properties(shape: ET.Element | None) -> ET.Element | None:
    """The character properties a shape's style lends its text, or None.

    An inserted shape carries ``p:style``, whose ``a:fontRef`` names the
    theme font its text is set in and, as its child, the colour: PowerPoint's
    default shape style paints its text ``lt1``, white. Both are read as a
    ``a:defRPr`` stating that fill and the three theme font references, so
    they take their place in the chain of run properties.
    """
    reference = first_child(
        first_child(shape, "style", ns=PRESENTATIONML_NS), "fontRef", ns=DRAWINGML_NS
    )
    if reference is None:
        return None
    properties = ET.Element(f"{{{DRAWINGML_NS}}}defRPr")
    color = next(
        (child for child in reference if local_name(child.tag) in COLOR_ELEMENTS), None
    )
    if color is not None:
        ET.SubElement(properties, f"{{{DRAWINGML_NS}}}solidFill").append(color)
    font = THEME_FONT_INDEXES.get(unqualified_attr(reference, "idx", ""))
    if font:
        for script, tag in (("lt", "latin"), ("ea", "ea"), ("cs", "cs")):
            ET.SubElement(properties, f"{{{DRAWINGML_NS}}}{tag}", {"typeface": f"+{font}-{script}"})
    return properties if len(properties) else None


def ppt_run_properties(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    paragraph: ET.Element,
    run: ET.Element,
) -> list[ET.Element]:
    """The properties that decide how a run is rendered, nearest first.

    The run's own properties, its paragraph's, the list styles of its shape
    and of the placeholders that shape fills, then what the shape's style
    lends its text (:func:`ppt_style_font_properties`), and last the deck's
    text styles: a shape style's white text outranks the presentation's
    black default, and a colour the author set on the text outranks both.
    """
    own, styles = _shape_list_styles(doc, slide, shape, ppt_paragraph_level(paragraph))
    style_font = ppt_style_font_properties(shape)
    holders = [
        first_child(run, "rPr", ns=DRAWINGML_NS),
        *(
            first_child(properties, "defRPr", ns=DRAWINGML_NS)
            for properties in [first_child(paragraph, "pPr", ns=DRAWINGML_NS), *own]
        ),
        style_font,
        *(first_child(properties, "defRPr", ns=DRAWINGML_NS) for properties in styles),
    ]
    return [holder for holder in holders if holder is not None]


def ppt_resolved_attr(
    holders: Sequence[ET.Element],
    name: str,
) -> str | None:
    """The value the nearest holder states for an attribute, or None."""
    for holder in holders:
        value = unqualified_attr(holder, name, None)
        if value is not None:
            return value
    return None


def ppt_master_theme_root(
    doc: OpenXmlPackage,
    master_path: str,
) -> ET.Element | None:
    """The theme a slide master applies."""
    theme_path = ppt_related_part_path(doc, master_path, "theme")
    return doc.xml(theme_path) if theme_path else None


THEME_FONT_REFERENCE = re.compile(r"\+(mj|mn)-(lt|ea|cs)")
"""A typeface that names a theme font: ``+mj-lt`` is the major Latin font."""

THEME_FONT_SLOTS = {"mj": "majorFont", "mn": "minorFont"}
THEME_FONT_SCRIPTS = {"lt": "latin", "ea": "ea", "cs": "cs"}


LANGUAGE_SCRIPTS = {
    "zh": "Hans", "zh-cn": "Hans", "zh-sg": "Hans",
    "zh-tw": "Hant", "zh-hk": "Hant", "zh-mo": "Hant",
    "ja": "Jpan", "ko": "Hang",
    "ar": "Arab", "fa": "Arab", "ur": "Arab", "he": "Hebr", "th": "Thai",
}
"""The ISO 15924 script a language is written in, as a theme's ``a:font@script``
names it, for the languages whose text a theme font may name a face for."""

EAST_ASIAN_SCRIPTS = frozenset({"Hans", "Hant", "Jpan", "Hang"})

DEFAULT_SCRIPTS = {"ea": "Hans"}
"""The script East Asian text is taken to be written in when its run names no
East Asian language: simplified Chinese, which is what these decks hold."""


def ppt_language_script(languages: Sequence[str | None], script: str) -> str:
    """The script a run's text of one kind is written in, from the languages it states.

    ``languages`` are the run's ``lang`` and ``altLang``, nearest first, and
    ``script`` is a theme font reference's ``ea`` or ``cs``; the first
    language written in a script of that kind decides it. Latin text has no
    script of its own to look up.
    """
    if script == "lt":
        return ""
    for language in languages:
        key = str(language or "").casefold()
        found = LANGUAGE_SCRIPTS.get(key) or LANGUAGE_SCRIPTS.get(key.split("-")[0], "")
        if found and (found in EAST_ASIAN_SCRIPTS) == (script == "ea"):
            return found
    return DEFAULT_SCRIPTS.get(script, "")


def ppt_resolved_typeface(
    doc: OpenXmlPackage,
    master_path: str,
    typeface: str,
    languages: Sequence[str | None] = (),
) -> str:
    """A typeface, with a theme font reference (``+mn-lt``) replaced by the face it names.

    A reference names a slot of the font scheme of ``master_path``'s theme,
    and the slot's own face (``a:ea typeface``) decides when it names one:
    LibreOffice draws East Asian text in it and never reads the per-script
    list, and PowerPoint turns to that list only for a slot left empty. Such
    a slot -- Office themes leave ``a:ea`` empty and name the Chinese face
    per script -- sets East Asian and complex-script text in the face the
    scheme lists for its script (``a:font script="Hans"``), read from the
    run's ``languages`` (see :func:`ppt_language_script`). A slot neither
    names, or a master with no theme, names no face at all. Any other
    typeface is returned as it is.
    """
    match = THEME_FONT_REFERENCE.fullmatch(typeface or "")
    if match is None:
        return typeface
    theme = ppt_master_theme_root(doc, master_path) if master_path else None
    fonts = first_child(
        first_child(
            first_child(theme, "themeElements", ns=DRAWINGML_NS),
            "fontScheme",
            ns=DRAWINGML_NS,
        ),
        THEME_FONT_SLOTS[match.group(1)],
        ns=DRAWINGML_NS,
    )
    slot = first_child(fonts, THEME_FONT_SCRIPTS[match.group(2)], ns=DRAWINGML_NS)
    named = unqualified_attr(slot, "typeface", "")
    if named:
        return named
    script = ppt_language_script(languages, match.group(2))
    return next(
        (
            face
            for font in child_elements(fonts, "font", ns=DRAWINGML_NS)
            if script
            and unqualified_attr(font, "script", "") == script
            and (face := unqualified_attr(font, "typeface", ""))
        ),
        "",
    )


THEME_FONT_REFERENCE_SCRIPTS = {"latin": "lt", "east_asian": "ea", "complex_script": "cs"}
"""The theme font reference each of :data:`SCRIPT_TAGS` is spelled with."""


def ppt_theme_typeface(
    doc: OpenXmlPackage,
    slide: int,
    placeholder_kind: str,
    script: str,
    languages: Sequence[str | None] = (),
) -> str:
    """The theme typeface a placeholder's text falls back to.

    A title reads the theme's major font and everything else its minor font,
    which is what ``+mj-ea`` and ``+mn-lt`` stand for in a run; the face is
    resolved as :func:`ppt_resolved_typeface` resolves those references.
    """
    major = MASTER_TEXT_STYLES.get(placeholder_kind, "otherStyle") == "titleStyle"
    reference = f"+{'mj' if major else 'mn'}-{THEME_FONT_REFERENCE_SCRIPTS.get(script, 'lt')}"
    return ppt_resolved_typeface(doc, ppt_slide_master_path(doc, slide), reference, languages)


NOTES_FURNITURE = ("sldImg", "hdr", "ftr", "dt", "sldNum")
"""What a notes page holds besides the note itself: a thumbnail of the slide
and the printed furniture. Everything else on the page is the note, which is
also where PowerPoint puts a notes box the author added by hand."""


def ppt_notes_text(doc: OpenXmlPackage, slide: int) -> str:
    """The speaker notes one slide carries, as the presenter reads them."""
    slide_path = doc.ppt_slide_path(slide) or ""
    notes_path = ppt_related_part_path(doc, slide_path, "notesSlide")
    return "\n".join(
        text
        for shape in ppt_text_shapes(ppt_part_shape_tree(doc, notes_path))
        if ppt_placeholder(shape)[0] not in NOTES_FURNITURE
        and (text := ppt_shape_text(shape))
    )


# ---------------------------------------------------------------------------
# Hyperlinks and actions
#
# A link is one ``a:hlinkClick`` -- or ``a:hlinkHover`` for the mouse-over
# form -- and where it leads is split across two places: the element carries
# the action, and the relationship its ``r:id`` names carries the destination.
# A jump inside the deck has no address at all, only a relationship pointing
# at a slide part, which is why the address rules cannot answer it.
# ---------------------------------------------------------------------------

HYPERLINK_TRIGGERS = {"click": ("hlinkClick",), "hover": ("hlinkHover", "hlinkMouseOver")}
"""What sets a link off. A link made from the Insert tab is a click; the
mouse-over form is the second tab of the same dialog and its own element,
which an object's non-visual properties spell ``a:hlinkHover`` and run
properties spell ``a:hlinkMouseOver``. LibreOffice keeps no mouse-over link:
it drops an object's and saves a run's as a click link, so the rules read
click links and ask about the mouse-over form only to tell when the two
applications disagree."""
LINK_HOLDERS = {"hlinkClick": ("cNvPr", "rPr"), "hlinkHover": ("cNvPr",), "hlinkMouseOver": ("rPr",)}
"""Where each link element makes something clickable: an object's own
``p:cNvPr`` (``CT_NonVisualDrawingProps``, holding ``a:hlinkClick`` and
``a:hlinkHover``) links the object, and the ``a:rPr`` of a run or field
(``CT_TextCharacterProperties``, holding ``a:hlinkClick`` and
``a:hlinkMouseOver``) links the letters it draws. The same element in a
paragraph's end mark (``a:endParaRPr``), a paragraph's or list style's
defaults (``a:defRPr``) marks no text anyone can click -- LibreOffice drops
it on saving -- and anywhere else is not a link either."""


class PptDrawnPart(NamedTuple):
    """The objects one part draws on a slide, with the part they come from.

    ``objects`` are the part's outermost objects the slide draws (a group is
    one of them, its members inside it); ``parents`` indexes the part's
    shape tree, so a rule can walk up from a link or a group's member and
    tell whether it is drawn (:func:`ppt_shown_by_powerpoint`).
    """

    path: str
    objects: list[ET.Element]
    parents: dict[ET.Element, ET.Element]


def ppt_slide_drawn_parts(doc: OpenXmlPackage, slide: object) -> list[PptDrawnPart]:
    """The parts whose objects one slide draws: the slide, its layout and its master.

    The slide draws all of its own objects. It draws the layout's background
    graphics -- the objects that are not placeholders -- unless it hides
    background graphics, and the master's unless it or the layout does
    (:func:`ppt_part_shows_master_shapes`). A layout or master placeholder is
    only the pattern for the slide's own and is not drawn.
    """
    index = ppt_slide_index(slide)
    slide_path = doc.ppt_slide_path(index) if index is not None else None
    if not slide_path:
        return []
    parts = [(slide_path, False)]
    if ppt_part_shows_master_shapes(doc, slide_path):
        layout_path = ppt_layout_path(doc, index)
        if layout_path:
            parts.append((layout_path, True))
            master_path = ppt_slide_master_path(doc, index)
            if master_path and ppt_part_shows_master_shapes(doc, layout_path):
                parts.append((master_path, True))
    drawn = []
    for path, background_only in parts:
        objects, parents = ppt_shown_objects(doc, path)
        outermost = [
            element
            for element in objects
            if not any(local_name(ancestor.tag) in OBJECT_TAGS for ancestor in _ancestors(element, parents))
            and not (background_only and ppt_own_placeholder_type(element))
        ]
        drawn.append(PptDrawnPart(path, outermost, parents))
    return drawn


class PptLink(NamedTuple):
    """One link a slide shows: the element, and the part holding it, whose relationships its ``r:id`` names."""

    part: PptDrawnPart
    element: ET.Element


def ppt_placeholder_object_link(link: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether a link element is one a placeholder carries as an object.

    Such a link stands in the placeholder's own ``p:cNvPr`` -- Insert > Link
    or Action Settings on the placeholder rather than on words of its text.
    PowerPoint follows it; LibreOffice keeps no action on a placeholder, so
    it neither opens nor saves one.
    """
    holder = parents.get(link)
    if holder is None or local_name(holder.tag) != "cNvPr":
        return False
    shape = parents.get(parents.get(holder))
    return shape is not None and bool(ppt_own_placeholder_type(shape))


def _link_answers_to_phrase(
    link: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
    phrase_runs: set[int] | None,
) -> bool:
    """Whether a link answers once a shape was matched by a phrase of its text.

    ``phrase_runs`` is None when the shape was named outright, so every link it
    draws answers; otherwise it is the ids of the runs drawing the phrase
    (:func:`ppt_phrase_link_runs`). A link a run governs answers only when that
    run is one of them; a link no run governs acts on the shape as a whole and
    answers to every phrase the shape shows.
    """
    if phrase_runs is None:
        return True
    node = parents.get(link)
    while node is not None:
        if local_name(node.tag) in RENDERED_RUNS:
            return id(node) in phrase_runs
        node = parents.get(node)
    return True


def ppt_slide_links(
    doc: OpenXmlPackage,
    slide: object,
    *,
    shape_name: str = "",
    trigger: str = "",
) -> list[PptLink]:
    """The links one slide shows, the slide's own first, each in document order.

    The links on the layout's and the master's background graphics the slide
    draws (:func:`ppt_slide_drawn_parts`) are on the slide as much as its own:
    an action button placed on the master is clicked on every slide.

    ``shape_name`` narrows to the objects answering to it; naming none takes
    the links on every object and on the text inside them alike, because a
    task saying "link the title" and one saying "link the word 目录" both
    land here. ``trigger`` narrows to the click or the hover form.

    Only an object answers to a name. The shape tree itself, and the text
    body inside a shape, hold the text of everything beneath them, so asking
    them would hand every link on the slide to whatever name the slide
    shows. A group is such a holder too, so it answers by its own name and
    alternative text alone (:func:`ppt_object_answers_to`): one button of a
    grouped navigation bar does not answer for the links of the others. A
    link inside a group that answers is returned once, even when the shape
    holding it answers too.

    A link element counts only where it makes something clickable
    (:data:`LINK_HOLDERS`): on an object, or on a run or field whose letters
    it links -- not on a paragraph's end mark, a style's defaults or a run
    drawing no text; a field draws the value it stands for whatever text it
    caches -- and a run's ``a:hlinkMouseOver`` only while the run
    properties keep the schema's sequence. A link in an
    ``mc:AlternateContent`` branch PowerPoint does not take is not shown.

    A link a placeholder carries as an object (:func:`ppt_placeholder_object_link`)
    is not returned: LibreOffice neither opens nor saves one, so whether it
    is there is something the two applications disagree on. A link on the
    text inside a placeholder is kept by both.
    """
    wanted = set(
        HYPERLINK_TRIGGERS[trigger]
        if trigger in HYPERLINK_TRIGGERS
        else (name for names in HYPERLINK_TRIGGERS.values() for name in names)
    )
    found: list[PptLink] = []
    for part in ppt_slide_drawn_parts(doc, slide):

        def is_link(element: ET.Element) -> bool:
            name = local_name(element.tag)
            if name not in wanted or not ppt_shown_by_powerpoint(element, part.parents):
                return False
            if ppt_placeholder_object_link(element, part.parents):
                return False
            parent = part.parents.get(element)
            holder = local_name(parent.tag) if parent is not None else ""
            if holder not in LINK_HOLDERS.get(name, ()):
                return False
            if holder == "cNvPr":
                return True
            run = part.parents.get(parent)
            return (
                run is not None
                and run.tag in DRAWN_RUN_TAGS
                and (local_name(run.tag) == "fld" or bool(norm_key(text_of_xml(first_child(run, "t", ns=DRAWINGML_NS)))))
                and (name != "hlinkMouseOver" or ppt_character_properties_in_order(parent))
            )

        seen: set[int] = set()
        for root in part.objects:
            holders = (
                [root]
                if not shape_name
                else [
                    element
                    for element in root.iter()
                    if local_name(element.tag) in OBJECT_TAGS and ppt_object_answers_to(element, shape_name)
                ]
            )
            links: dict[int, ET.Element] = {}
            for holder in holders:
                phrase_runs = None if not shape_name else ppt_phrase_link_runs(holder, shape_name)
                for link in holder.iter():
                    if is_link(link) and _link_answers_to_phrase(link, part.parents, phrase_runs):
                        links[id(link)] = link
            for link in root.iter():
                if id(link) in links and id(link) not in seen:
                    seen.add(id(link))
                    found.append(PptLink(part, link))
    return found


def ppt_hyperlink_relationship(doc: OpenXmlPackage, link: PptLink) -> dict[str, str]:
    """The relationship one link points through, or {} when it names none.

    The ``r:id`` is looked up in the relationships of the part holding the
    link, which for a button on the master is the master's. A link running a
    show command -- next slide, end show -- carries the command in its own
    attribute and needs no relationship, so an empty mapping is a normal
    answer rather than a broken package.
    """
    return doc.rels(link.part.path).get(ns_attr(link.element, REL_NS, "id", ""), {})


def ppt_slide_hidden(doc: OpenXmlPackage, slide: int) -> bool:
    """Whether a slide is hidden from the slide show (``p:sld@show`` false)."""
    path = doc.ppt_slide_path(slide)
    root = doc.xml(path) if path else None
    return not ppt_switch(root, "show", True)


def ppt_show_jump_landing(doc: OpenXmlPackage, slide: object, command: str) -> int | None:
    """The slide a show command run from one slide lands on, one-based, or None.

    ``firstslide`` and ``lastslide`` are the deck's first and last slide.
    ``nextslide`` and ``previousslide`` go to the nearest slide after or
    before the one the link is shown on that the show shows, passing over
    hidden slides (:func:`ppt_slide_hidden`), and lead nowhere when there is
    none.
    """
    index = ppt_slide_index(slide)
    count = doc.ppt_slide_count()
    if index is None or not count:
        return None
    if command == "firstslide":
        return 1
    if command == "lastslide":
        return count
    steps = {"nextslide": range(index + 1, count + 1), "previousslide": range(index - 1, 0, -1)}
    return next(
        (position for position in steps.get(command, ()) if not ppt_slide_hidden(doc, position)),
        None,
    )


def ppt_hyperlink_target_slide(
    doc: OpenXmlPackage,
    slide: object,
    link: PptLink,
) -> int | None:
    """Which slide a link shown on one slide jumps to, one-based, or None when it leaves the deck.

    A slide jump is the ``ppaction://hlinksldjump`` action through a slide
    relationship inside the package, and lands on the slide the relationship
    resolves to, looked up in the deck's own slide order, so a link written
    before the slides were reordered answers where it lands now rather than
    where it was aimed. An address outside the package (``TargetMode``
    External) is a file or a page, whatever it is called -- a link to a file
    named ``slide3.xml`` opens that file -- and a slide relationship without
    the jump action is opened by LibreOffice as a document, and saved as an
    address, so neither jumps to a slide. A show jump to the first, last,
    next or previous slide lands where :func:`ppt_show_jump_landing` says,
    from the slide showing the link.
    """
    action, argument = ppt_action_uri_parts(link.element)
    if action == "hlinkshowjump":
        return ppt_show_jump_landing(doc, slide, argument)
    relationship = ppt_hyperlink_relationship(doc, link)
    if (
        action != "hlinksldjump"
        or relationship.get("mode", "").lower() == "external"
        or relationship.get("type") != relationship_uri("slide")
    ):
        return None
    target = relationship.get("path", "")
    paths = doc.ppt_slide_paths()
    return paths.index(target) + 1 if target in paths else None


SHOW_ACTIONS = {
    "next": "nextslide",
    "previous": "previousslide",
    "first": "firstslide",
    "last": "lastslide",
    "last_viewed": "lastslideviewed",
    "end_show": "endshow",
}
"""The show commands the Action dialog offers, as ``hlinkshowjump`` spells
them. A jump to a particular slide is a ``hlinksldjump`` with a relationship
instead, read by :func:`ppt_hyperlink_target_slide`."""

ACTION_KINDS = {
    "slide": "hlinksldjump",
    "show_command": "hlinkshowjump",
    "file": "hlinkfile",
    "presentation": "hlinkpres",
    "program": "program",
    "macro": "macro",
    "media": "media",
    "none": "noaction",
}
"""What a click does, as the ``ppaction://`` scheme names it."""


def ppt_action_uri_parts(link: ET.Element) -> tuple[str, str]:
    """One link's action and its argument, both lower-cased.

    ``ppaction://hlinkshowjump?jump=nextslide`` parses to
    ``("hlinkshowjump", "nextslide")``; a link with no action at all -- an
    ordinary address -- parses to two empty strings.
    """
    action = unqualified_attr(link, "action", "").strip().lower()
    if not action.startswith("ppaction://"):
        return ("", "")
    body = action[len("ppaction://"):]
    name, _, query = body.partition("?")
    argument = ""
    for pair in query.split("&"):
        key, _, value = pair.partition("=")
        if key == "jump" or (not argument and value):
            argument = value
    return (name, argument)


EXTERNAL_LINK_KINDS = ("web", "email", "file")
"""What an address outside the deck points at.

``file`` is the fallback, because a link to another document is written as a
path with no scheme of its own.
"""


def ppt_external_link_kind(relationship: dict[str, str]) -> str:
    """What one relationship points at, or "" when it stays inside the deck."""
    if relationship.get("mode", "") != "External":
        return ""
    target = relationship.get("target", "").strip().lower()
    if target.startswith(("http://", "https://", "ftp://")):
        return "web"
    if target.startswith("mailto:"):
        return "email"
    return "file" if target else ""


# ---------------------------------------------------------------------------
# Placement
#
# A rule about where an object sits compares rectangles, so it needs the
# rectangle the audience sees. A placeholder that states no position of its own
# is drawn where the same placeholder sits on its layout, or failing that on
# the master, and a table, a chart, or a group keeps its position outside
# ``p:spPr``.
# ---------------------------------------------------------------------------

OBJECT_TAGS = ("sp", "pic", "graphicFrame", "cxnSp", "grpSp")


def _object_xfrm(shape: ET.Element | None) -> ET.Element | None:
    """The ``a:xfrm`` (``p:xfrm`` for a table, chart or diagram frame) an object places itself with."""
    kind = local_name(shape.tag) if shape is not None else ""
    if kind == "graphicFrame":
        return first_child(shape, "xfrm", ns=PRESENTATIONML_NS)
    holder = first_child(shape, "grpSpPr" if kind == "grpSp" else "spPr", ns=PRESENTATIONML_NS)
    return first_child(holder, "xfrm", ns=DRAWINGML_NS)


def ppt_object_transform(shape: ET.Element | None) -> tuple[int, int, int, int] | None:
    """An object's own offset and extent in EMUs, wherever its kind keeps them."""
    offset, extent = ppt_transform_parts(_object_xfrm(shape))
    if offset is None or extent is None:
        return None
    return *offset, *extent


def ppt_effective_transform(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    *,
    inherited_only: bool = False,
) -> tuple[int, int, int, int] | None:
    """The rectangle an object is drawn in, inheriting what it leaves unstated.

    A placeholder takes its offset and its extent each from the nearest of
    itself, the same placeholder on its layout and on its master that states
    it: python-pptx moves a placeholder that inherits its rectangle by writing
    ``a:off`` alone, and LibreOffice draws it at that offset in the size its
    layout gives it, writing both out when it saves. An object filling no
    placeholder -- a group included, whatever its members fill -- has only
    its own. ``inherited_only`` leaves the object's own statement out, giving
    the rectangle its layout and master would draw it in.
    """
    layout_path = ppt_layout_path(doc, slide)
    return _placed_transform(
        doc, (layout_path, ppt_related_part_path(doc, layout_path, "slideMaster")), shape, inherited_only
    )


def _inherited_part_paths(doc: OpenXmlPackage, part_path: str) -> tuple[str, ...]:
    """The parts a part's placeholders take what they leave unstated from, nearest first.

    A slide's placeholders inherit from its layout and then its master, a
    layout's from its master, and a master's from nothing.
    """
    root = doc.xml(part_path) if part_path else None
    kind = local_name(root.tag) if root is not None else ""
    if kind == "sld":
        layout_path = ppt_related_part_path(doc, part_path, "slideLayout")
        return layout_path, ppt_related_part_path(doc, layout_path, "slideMaster")
    if kind == "sldLayout":
        return (ppt_related_part_path(doc, part_path, "slideMaster"),)
    return ()


def _placed_transform(
    doc: OpenXmlPackage,
    inherited_paths: Sequence[str],
    shape: ET.Element,
    inherited_only: bool = False,
) -> tuple[int, int, int, int] | None:
    """The rectangle an object states, a placeholder's taken from ``inherited_paths`` where it states none (:func:`ppt_effective_transform`)."""
    offset, extent = (None, None) if inherited_only else ppt_transform_parts(_object_xfrm(shape))
    kind, index = ppt_placeholder(shape) if local_name(shape.tag) != "grpSp" else ("", "")
    if kind and (offset is None or extent is None):
        for path in inherited_paths:
            inherited = ppt_placeholder_shape(doc, path, kind, index)
            if inherited is None:
                continue
            stated_offset, stated_extent = ppt_transform_parts(_object_xfrm(inherited))
            offset = stated_offset if offset is None else offset
            extent = stated_extent if extent is None else extent
    if offset is None or extent is None:
        return None
    return *offset, *extent


def ppt_group_child_rectangle(
    rectangle: tuple[int, int, int, int],
    group: ET.Element,
) -> tuple[int, int, int, int] | None:
    """Where a rectangle stated in a group's child coordinates is drawn outside it.

    A group maps the box its ``a:chOff``/``a:chExt`` state onto the box its
    ``a:off``/``a:ext`` state, so a child is moved and scaled with the group.
    A group stating no child box draws its children where they say, and so
    does one stating no box of its own, as LibreOffice draws it.

    A group flipped (``flipH``, ``flipV``) or turned (``rot``) mirrors and
    then turns every member about the group's centre. The member keeps its
    size and its centre goes where the mirror and the turn take it, which is
    the rectangle LibreOffice writes for each member when it saves such a
    group, the turn added to the member's own: the member's rectangle is read
    the way an object turned by its own ``rot`` is, unturned about its centre.
    """
    transform = first_child(
        first_child(group, "grpSpPr", ns=PRESENTATIONML_NS), "xfrm", ns=DRAWINGML_NS
    )

    def pair(name: str, first: str, second: str) -> tuple[int | None, int | None]:
        element = first_child(transform, name, ns=DRAWINGML_NS)
        return (
            dml_coordinate_value(unqualified_attr(element, first, None)),
            dml_coordinate_value(unqualified_attr(element, second, None)),
        )

    offset, extent = pair("off", "x", "y"), pair("ext", "cx", "cy")
    if None in offset or None in extent:
        return rectangle
    child_offset, child_extent = pair("chOff", "x", "y"), pair("chExt", "cx", "cy")
    if None in child_offset or None in child_extent:
        child_offset, child_extent = offset, extent
    x, y, width, height = rectangle
    scale_x = extent[0] / child_extent[0] if child_extent[0] else 1.0
    scale_y = extent[1] / child_extent[1] if child_extent[1] else 1.0
    width, height = width * scale_x, height * scale_y
    centre_x = offset[0] + (x - child_offset[0]) * scale_x + width / 2
    centre_y = offset[1] + (y - child_offset[1]) * scale_y + height / 2
    group_x, group_y = offset[0] + extent[0] / 2, offset[1] + extent[1] / 2
    if ppt_switch(transform, "flipH", False):
        centre_x = 2 * group_x - centre_x
    if ppt_switch(transform, "flipV", False):
        centre_y = 2 * group_y - centre_y
    turn = xsd_int_value(unqualified_attr(transform, "rot", None)) or 0
    if turn % round(360 * EMU_PER_DEGREE):
        # ``rot`` turns clockwise on the slide, whose y axis points down.
        angle = math.radians(turn / EMU_PER_DEGREE)
        across, down = centre_x - group_x, centre_y - group_y
        centre_x = group_x + across * math.cos(angle) - down * math.sin(angle)
        centre_y = group_y + across * math.sin(angle) + down * math.cos(angle)
    return (
        round(centre_x - width / 2),
        round(centre_y - height / 2),
        round(width),
        round(height),
    )


def ppt_drawn_rectangle(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> tuple[int, int, int, int] | None:
    """The rectangle an object is drawn in on the slide, in EMUs.

    A placeholder stating no position of its own is drawn where its layout or
    master puts it, and a shape inside a group states its rectangle in the
    group's child coordinates, which every enclosing group maps onto its own
    rectangle before the shape is on the slide. ``parents`` is
    :func:`ppt_parent_index` of the slide's shape tree.
    """
    rectangle = ppt_effective_transform(doc, slide, shape)
    ancestor = parents.get(shape)
    while rectangle is not None and ancestor is not None:
        if local_name(ancestor.tag) == "grpSp":
            rectangle = ppt_group_child_rectangle(rectangle, ancestor)
        ancestor = parents.get(ancestor)
    return rectangle


def _turned(transform: ET.Element | None) -> bool:
    """Whether an ``a:xfrm`` turns what it places by an angle other than a half turn's multiple."""
    turn = xsd_int_value(unqualified_attr(transform, "rot", None)) or 0
    return bool(turn % round(180 * EMU_PER_DEGREE))


def ppt_part_drawn_rectangle(
    doc: OpenXmlPackage,
    part_path: str,
    shape: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
) -> tuple[int, int, int, int] | None:
    """The rectangle an object of a slide, layout or master part is drawn in, in EMUs.

    :func:`ppt_drawn_rectangle` for any part: its placeholders inherit from
    the parts :func:`_inherited_part_paths` gives, and every enclosing group
    maps the object's rectangle onto its own. ``parents`` is
    :func:`ppt_parent_index` of the part's shape tree.
    """
    rectangle = _placed_transform(doc, _inherited_part_paths(doc, part_path), shape)
    ancestor = parents.get(shape)
    while rectangle is not None and ancestor is not None:
        if local_name(ancestor.tag) == "grpSp":
            rectangle = ppt_group_child_rectangle(rectangle, ancestor)
        ancestor = parents.get(ancestor)
    return rectangle


def ppt_object_media(doc: OpenXmlPackage, part_path: str, shape: ET.Element) -> str | None:
    """A digest of the images an object of a part draws -- a picture's, a picture fill's -- or None when it draws none.

    Images are told apart by the pixels they decode to (:func:`~..ooxml.image_digest`),
    not by the part names the relationships of ``part_path`` give them nor by
    their bytes, so a copy carrying its own copy of an image draws the same
    picture, and the image saved again or with bytes appended is still that
    picture. Only the ``a:blip`` of a picture fill (``blipFill``) is drawn.
    """
    relationships = doc.rels(part_path) if part_path else {}
    images = sorted(
        {
            _part_image_digest(doc, target)
            for fill in shape.iter()
            if local_name(fill.tag) == "blipFill"
            for blip in child_elements(fill, "blip", ns=DRAWINGML_NS)
            if (target := relationships.get(ns_attr(blip, REL_NS, "embed", ""), {}).get("path", ""))
            and doc.has(target)
        }
    )
    return " ".join(images) or None


_IMAGE_DIGESTS: weakref.WeakKeyDictionary[OpenXmlPackage, dict[str, str]] = weakref.WeakKeyDictionary()
""":func:`_part_image_digest` of each image part read so far, by package; a package does not change while it is scored."""


def _part_image_digest(doc: OpenXmlPackage, path: str) -> str:
    """The digest of what one image part draws (:func:`~..ooxml.image_digest`), decoded once per package."""
    digests = _IMAGE_DIGESTS.setdefault(doc, {})
    if path not in digests:
        digests[path] = image_digest(doc.read_bytes(path))
    return digests[path]


DRAWN_TEXT_PIECES = ("r", "fld", "br")
"""The children of an ``a:p`` that draw its text: a run, a field and a line break."""


def ppt_body_words(body: ET.Element | None) -> str:
    """The words a text body draws: the ``a:t`` of each run and field of its paragraphs, a line break
    between lines; nothing an ``a:extLst`` or any other element nobody sees holds."""
    return "\n".join(
        "".join(
            "\n" if local_name(piece.tag) == "br" else text_of_xml(first_child(piece, "t", ns=DRAWINGML_NS))
            for piece in child_elements(paragraph)
            if piece.tag.startswith(f"{{{DRAWINGML_NS}}}") and local_name(piece.tag) in DRAWN_TEXT_PIECES
        )
        for paragraph in child_elements(body, "p", ns=DRAWINGML_NS)
    )


def ppt_drawn_words(doc: OpenXmlPackage, part_path: str, shape: ET.Element) -> str:
    """The words an object of a part draws, for telling it from another (:class:`~..rules_common.SeenObject`).

    A shape draws its text body's runs (:func:`ppt_body_words`), a graphic
    frame its table's drawn cells, its SmartArt graphic's shapes or its
    chart's titles, and a group what the members it shows draw. Its name,
    its alternative text and an extension list are not drawn: text put there
    changes nothing anyone sees, so it does not make an object kept from the
    seed another.
    """
    kind = local_name(shape.tag)
    if kind == "graphicFrame":
        return "\n".join(doc._ppt_graphic_frame_texts(part_path, shape)) if part_path else ""
    if kind == "grpSp":
        return "\n".join(
            words
            for member in child_elements(shape)
            if member.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
            and not _ppt_hidden(member)
            and (words := ppt_drawn_words(doc, part_path, member))
        )
    return ppt_body_words(first_child(shape, "txBody", ns=PRESENTATIONML_NS))


def _flipped(transform: ET.Element | None) -> bool:
    """Whether an ``a:xfrm`` mirrors what it places."""
    return ppt_switch(transform, "flipH", False) or ppt_switch(transform, "flipV", False)


def _drawn_beyond_slide(
    doc: OpenXmlPackage,
    inherited_paths: Sequence[str],
    shape: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
    size: tuple[int, int],
) -> bool:
    """Whether an object is drawn wholly beyond an edge of the slide, where neither application shows it.

    The rectangle is the one the object is drawn in (:func:`ppt_drawn_rectangle`),
    read for any slide, layout or master part, ``inherited_paths`` being where
    its placeholders inherit from (:func:`_inherited_part_paths`). A text box
    whose text overflows its frame draws the text past the frame
    (:func:`_text_overflow`): text anchored at the bottom rises above it, so
    a frame starting just below the slide still prints its text on the
    slide. The rectangle grows by the overflow on the side the anchor sends
    it, or on both sides when the object or a group around it is mirrored or
    turned. An object turned by its own ``rot`` or by a group's sweeps at
    most the circle around its rectangle, so it is beyond the slide only when
    that circle is. A table is drawn from its grid, not from its frame's
    ``a:ext`` (:func:`_table_grid_extent`): as wide as its columns and at
    least as tall as its frame and its rows, scaled as the frame is, so a
    frame reaching onto the slide whose columns lie off it draws nothing
    there. An object touching an edge, or whose rectangle cannot be told, is
    on it.
    """
    rectangle = _placed_transform(doc, inherited_paths, shape)
    own = rectangle
    transform = _object_xfrm(shape)
    turned, flipped = _turned(transform), _flipped(transform)
    ancestor = parents.get(shape)
    while rectangle is not None and ancestor is not None:
        if local_name(ancestor.tag) == "grpSp":
            rectangle = ppt_group_child_rectangle(rectangle, ancestor)
            turned = turned or _turned(_object_xfrm(ancestor))
            flipped = flipped or _flipped(_object_xfrm(ancestor))
        ancestor = parents.get(ancestor)
    if rectangle is None or own is None:
        return False
    slide_width, slide_height = size

    def beyond(x: float, y: float, width: float, height: float) -> bool:
        if turned:
            reach = math.hypot(width, height) / 2
            x, y = x + width / 2 - reach, y + height / 2 - reach
            width = height = 2 * reach
        return x + width < 0 or y + height < 0 or x > slide_width or y > slide_height

    x, y, width, height = rectangle
    grid = _table_grid_extent(shape)
    if grid is not None and own[2] and own[3]:
        columns, rows = grid
        width, height = columns * width / own[2], max(height, rows * height / own[3])
    if not beyond(x, y, width, height):
        return False
    overflow = _text_overflow(doc, inherited_paths, shape, own[2], own[3])
    if overflow is None:
        return True
    (left, right), (up, down) = overflow
    if turned or flipped:
        left = right = max(left, right)
        up = down = max(up, down)
    return beyond(x - left, y - up, width + left + right, height + up + down)


def _table_grid_extent(frame: ET.Element) -> tuple[int, int] | None:
    """How wide a graphic frame's table lays out its columns and how tall its rows, in EMUs, or None.

    The width is the sum of the grid's ``a:gridCol@w``, the height the sum of
    the rows' ``a:tr@h``; a frame holding no table, or a grid a column of
    which states no width, answers None and is measured by its frame.
    """
    if local_name(frame.tag) != "graphicFrame":
        return None
    table = first_descendant(frame, "tbl")
    if table is None:
        return None
    columns = [
        dml_positive_coordinate_value(unqualified_attr(column, "w", ""))
        for grid in child_elements(table, "tblGrid", ns=DRAWINGML_NS)
        for column in child_elements(grid, "gridCol", ns=DRAWINGML_NS)
    ]
    if not columns or None in columns:
        return None
    rows = [dml_positive_coordinate_value(unqualified_attr(row, "h", "")) or 0 for row in child_elements(table, "tr", ns=DRAWINGML_NS)]
    return sum(column or 0 for column in columns), sum(rows)


TEXT_INSET_DEFAULTS = {"lIns": 91440, "rIns": 91440, "tIns": 45720, "bIns": 45720}
"""The margins ``a:bodyPr`` gives a side nothing states, in EMUs: 0.25 cm
left and right and 0.13 cm top and bottom, which is what PowerPoint and
LibreOffice draw such a body with."""

LINE_HEIGHT = 1.2
"""A line of text set single-spaced, as a multiple of its font size."""

WIDE_GLYPH = 1.0
NARROW_GLYPH = 0.6
"""The width a character takes, as a multiple of its font size: a CJK or other wide character a
full em, any other at most this much of one (a Latin capital or digit is about half an em)."""

VERTICAL_TEXT = ("vert", "vert270", "eaVert", "mongolianVert", "wordArtVert", "wordArtVertRtl")
"""The ``a:bodyPr@vert`` values that set text on its side or stack it:
``wordArtVert`` is the Stacked direction PowerPoint's Text Direction menu
writes."""


def _text_overflow(
    doc: OpenXmlPackage,
    inherited_paths: Sequence[str],
    shape: ET.Element,
    width: int,
    height: int,
) -> tuple[tuple[int, int], tuple[int, int]] | None:
    """How far a text box's text runs past its ``width`` by ``height`` frame, in EMUs, or None when it does not.

    The answer is ``((left, right), (up, down))``. The body's autofit is not
    trusted to keep the text inside: a shape grown to fit (``a:spAutoFit``)
    is grown only on the next edit, and text shrunk to fit
    (``a:normAutofit``) is shrunk no further than LibreOffice's smallest
    scale, so text in a frame far too small for it still runs past it. Its
    height is estimated from the paragraphs at their full size: each line
    :data:`LINE_HEIGHT` times the largest size its runs render in, with a
    paragraph wrapping into as many lines as its characters, each at most
    :data:`WIDE_GLYPH` or :data:`NARROW_GLYPH` of that size wide, need
    across the frame -- a generous estimate, so text that may reach the slide
    is taken to -- scaled by the ``fontScale`` a body shrinking text to fit
    states, the size PowerPoint draws it at. The overflow goes down from a
    top-anchored body, up from a bottom-anchored one, and half each way from
    a centred one; text that does not wrap (``wrap="none"``) runs past the
    side its paragraph's alignment grows it towards -- right of a
    left-aligned line, left of a right-aligned one, half each way from a
    centred one (:func:`_paragraph_alignment`) -- and vertical text
    (:data:`VERTICAL_TEXT`) stacks its lines across the frame and overflows
    both sides of it. Placeholders take what their body leaves unstated
    from ``inherited_paths``.
    """
    if local_name(shape.tag) != "sp":
        return None
    body = first_child(shape, "txBody", ns=PRESENTATIONML_NS)
    paragraphs = child_elements(body, "p", ns=DRAWINGML_NS)
    if not norm_key(text_of_xml(body)):
        return None
    kind, index = ppt_placeholder(shape)
    sources = [shape, *(
        inherited
        for path in inherited_paths
        if (inherited := ppt_placeholder_shape(doc, path, kind, index)) is not None
    )]
    bodies = [
        properties
        for source in sources
        if (properties := first_child(first_child(source, "txBody", ns=PRESENTATIONML_NS), "bodyPr", ns=DRAWINGML_NS))
        is not None
    ]

    def stated(name: str, default: str) -> str:
        return next((value for properties in bodies if (value := unqualified_attr(properties, name, None))), default)

    def inset(name: str) -> int:
        value = dml_text_margin_value(stated(name, ""))
        return TEXT_INSET_DEFAULTS[name] if value is None else value

    vertical = stated("vert", "horz") in VERTICAL_TEXT
    wraps = stated("wrap", "square") != "none"
    across = (height if vertical else width) - inset("lIns") - inset("rIns")
    down = (width if vertical else height) - inset("tIns") - inset("bIns")
    sizes = _text_sizes(doc, inherited_paths, sources, kind)
    autofit = next(
        (fit for properties in bodies if (fit := first_child(properties, "normAutofit", ns=DRAWINGML_NS)) is not None),
        None,
    )
    stated_scale = dml_positive_fixed_percentage_value(unqualified_attr(autofit, "fontScale", None))
    scale = 1.0 if stated_scale is None else float(stated_scale) / (100 * THOUSANDTHS_PER_PERCENT)
    lines_height = 0.0
    left = right = 0
    for paragraph in paragraphs or [None]:
        size = max(sizes(paragraph)) * scale
        lines = [""]
        for piece in paragraph if paragraph is not None else ():
            name = local_name(piece.tag)
            if name == "br":
                lines.append("")
            elif name in RENDERED_RUNS:
                lines[-1] += re.sub(r"\s+", " ", text_of_xml(piece))
        reach = [
            sum(size * (WIDE_GLYPH if unicodedata.east_asian_width(char) in "WF" else NARROW_GLYPH) for char in line)
            for line in lines
        ]
        count = sum(max(1, math.ceil(line / max(across, size * WIDE_GLYPH))) if wraps else 1 for line in reach)
        lines_height += count * size * LINE_HEIGHT
        wide = 0 if wraps else max(0, round(max(reach) - across))
        alignment = "ctr" if vertical else _paragraph_alignment(paragraph, sources)
        if alignment == "ctr":
            left, right = max(left, wide - wide // 2), max(right, wide // 2)
        elif alignment == "r":
            left = max(left, wide)
        else:
            right = max(right, wide)
    tall = max(0, round(lines_height - down))
    if not (tall or left or right):
        return None
    if vertical:
        return (tall, tall), (left + right, left + right)
    anchor = stated("anchor", "t")
    up, below = (tall, 0) if anchor == "b" else (tall // 2, tall - tall // 2) if anchor == "ctr" else (0, tall)
    return (left, right), (up, below)


def _paragraph_alignment(paragraph: ET.Element | None, sources: Sequence[ET.Element]) -> str:
    """How a paragraph of a text box is aligned (``a:pPr@algn``): its own properties, then the list styles of the
    shape and of the placeholders it fills (``sources``), left when none states one. Text that does not wrap
    runs past the frame on the side its alignment grows it towards (:func:`_text_overflow`)."""
    level = ppt_paragraph_level(paragraph)
    holders = [
        first_child(paragraph, "pPr", ns=DRAWINGML_NS),
        *(
            ppt_level_properties(
                first_child(first_child(source, "txBody", ns=PRESENTATIONML_NS), "lstStyle", ns=DRAWINGML_NS), level
            )
            for source in sources
        ),
    ]
    return next((value for holder in holders if (value := unqualified_attr(holder, "algn", None))), "l")


def _text_sizes(
    doc: OpenXmlPackage,
    inherited_paths: Sequence[str],
    sources: Sequence[ET.Element],
    kind: str,
) -> Callable[[ET.Element | None], list[int]]:
    """For a paragraph of a text box, the sizes its runs render in, in EMUs (:func:`_text_overflow`).

    A run states its own size, or takes it from its paragraph's defaults, then
    the list styles of the shape and of the placeholders it fills
    (``sources``), then the master's text style for its kind of placeholder
    or, filling none, the presentation's default text style; 18 points when
    nothing states one.
    """
    master_path = next(
        (path for path in inherited_paths if local_name(getattr(doc.xml(path), "tag", "")) == "sldMaster"),
        "",
    )
    if kind:
        deck_style = first_child(
            first_child(doc.xml(master_path) if master_path else None, "txStyles", ns=PRESENTATIONML_NS),
            MASTER_TEXT_STYLES.get(kind, "otherStyle"),
            ns=PRESENTATIONML_NS,
        )
    else:
        deck_style = ppt_default_text_style(doc)

    def sizes(paragraph: ET.Element | None) -> list[int]:
        level = ppt_paragraph_level(paragraph)
        holders = [
            first_child(properties, "defRPr", ns=DRAWINGML_NS)
            for properties in (
                first_child(paragraph, "pPr", ns=DRAWINGML_NS),
                *(
                    ppt_level_properties(
                        first_child(first_child(source, "txBody", ns=PRESENTATIONML_NS), "lstStyle", ns=DRAWINGML_NS),
                        level,
                    )
                    for source in sources
                ),
                ppt_level_properties(deck_style, level),
            )
        ]
        default = next(
            (size for holder in holders if (size := dml_text_font_size_value(unqualified_attr(holder, "sz", None)))),
            1800,
        )
        found = [
            dml_text_font_size_value(unqualified_attr(first_child(piece, "rPr", ns=DRAWINGML_NS), "sz", None)) or default
            for piece in (paragraph if paragraph is not None else ())
            if local_name(piece.tag) in RENDERED_RUNS
        ]
        return [round(size / 100 * EMU_PER_POINT) for size in found or [default]]

    return sizes


REFRESHED_FIELDS = ("datetime", "slidenum")
"""The ``a:fld@type`` prefixes of the fields an application fills in itself
when it shows the slide, so their cached text is never what is read."""

RENDERED_RUNS = ("r", "fld")
"""The paragraph children that draw text: a run, and a field such as a slide
number or a date, which draws the value it stands for in run properties of
its own."""

DRAWN_RUN_TAGS = frozenset(f"{{{DRAWINGML_NS}}}{name}" for name in RENDERED_RUNS)
"""The qualified tags of :data:`RENDERED_RUNS`."""


def paragraph_pieces(
    paragraphs: list[ET.Element],
) -> tuple[str, list[tuple[int, int, ET.Element, ET.Element]]]:
    """The folded text some paragraphs draw, and where each run sits in it.

    Each piece is one run that draws text, with the start and end of its
    folded text in the joined text, its paragraph, and the run itself. Text
    is folded as it is drawn (:func:`~..rules_common.drawn_key`): a letter
    swapped for a look-alike draws the letter it looks like, so a heading
    made to stop saying a phrase while it shows it the same is still a
    place the phrase is shown.
    """
    said = ""
    pieces = []
    for paragraph in paragraphs:
        for run in paragraph:
            if local_name(run.tag) not in RENDERED_RUNS:
                continue
            key = drawn_key(text_of_xml(run))
            if key:
                pieces.append((len(said), len(said) + len(key), paragraph, run))
                said += key
    return said, pieces


def phrase_occurrences(
    paragraphs: list[ET.Element],
    wanted: str,
) -> list[list[tuple[ET.Element, ET.Element]]]:
    """The paragraph and run drawing each part of each place a phrase is shown.

    ``wanted`` is folded as :func:`paragraph_pieces` folds what the runs
    draw. An occurrence is answered by every run it overlaps: one run holding
    the phrase and more, or each of the runs PowerPoint split it across.
    """
    return [
        [(paragraph, run) for paragraph, run, _start, _end in occurrence]
        for occurrence in phrase_occurrence_spans(paragraphs, wanted)
    ]


def phrase_occurrence_spans(
    paragraphs: list[ET.Element],
    wanted: str,
) -> list[list[tuple[ET.Element, ET.Element, int, int]]]:
    """Each place a phrase is shown (:func:`phrase_occurrences`), each run with the part of it drawing the phrase.

    The part is the start and end of the stretch of the run's folded text
    (:func:`paragraph_pieces`) the phrase covers: all of it for a run inside
    the phrase, the end of the first run and the start of the last.
    """
    said, pieces = paragraph_pieces(paragraphs)
    wanted = drawn_key(wanted)
    found = []
    start = said.find(wanted) if wanted else -1
    while start >= 0:
        end = start + len(wanted)
        found.append(
            [
                (paragraph, run, max(start, first) - first, min(end, last) - first)
                for first, last, paragraph, run in pieces
                if first < end and start < last
            ]
        )
        start = said.find(wanted, start + 1)
    return found


def ppt_phrase_link_runs(shape: ET.Element, descriptor: object) -> set[int] | None:
    """The runs on a shape that draw a text descriptor, or None when it names the shape.

    A descriptor the shape answers to by its recorded name or alternative text
    selects the whole shape, so every link it draws answers and the result is
    None, meaning "do not narrow". A descriptor that only appears in the text
    means the phrase, so only the runs drawing that phrase
    (:func:`phrase_occurrences`) answer, returned as a set of their ids: a
    run-level link elsewhere in the same box draws a different phrase and is
    not this one. A link no run governs -- one on the shape as a whole -- still
    answers to every phrase the shape shows, which the caller decides.
    """
    if ppt_shape_named(shape, descriptor):
        return None
    text = norm_key(text_of_xml(shape))
    paragraphs = descendants(shape, "p")
    runs: set[int] = set()
    for part in ppt_label_phrases(descriptor):
        key = norm_key(part)
        if not key or key not in text:
            continue
        for occurrence in phrase_occurrences(paragraphs, key):
            runs.update(id(run) for _paragraph, run in occurrence)
    return runs


FURNITURE_PLACEHOLDERS = ("dt", "ftr", "sldNum", "hdr")
"""The ``p:ph@type`` of the placeholders Header and Footer switches on."""

def ppt_drawn_text_frames(
    doc: OpenXmlPackage,
    part_path: str,
) -> list[tuple[ET.Element, ET.Element | None]]:
    """The text frames a part draws, one per shape or table cell, each with the object holding it.

    These are the objects :meth:`OpenXmlPackage.ppt_slide_shape_texts` reads:
    a shape's ``p:txBody``, or each cell of a table, in drawing order. An
    object PowerPoint does not draw is passed over: one marked hidden
    (``cNvPr@hidden``, which hides a group's members too), one in an
    ``mc:AlternateContent`` branch PowerPoint does not take, one lying wholly
    beyond the slide's edges, a group's member judged by where its groups
    draw it (:func:`ppt_shown_objects`), and a table cell a merge swallowed
    (:func:`ppt_table_drawn_cells`).
    """
    tree = ppt_part_shape_tree(doc, part_path)
    return list(
        _text_frames_below(
            [] if tree is None else list(tree),
            frozenset(ppt_shown_objects(doc, part_path)[0]),
        )
    )


def _text_frames_below(
    elements: Sequence[ET.Element],
    shown: frozenset[ET.Element],
) -> Iterator[tuple[ET.Element, ET.Element | None]]:
    """The text frames some objects draw, the members of groups included (:func:`ppt_drawn_text_frames`).

    ``shown`` holds the part's objects the slide draws (:func:`ppt_shown_objects`), a group's
    members among them, and an object not in it is not read.
    """
    for child in elements:
        if child.tag == f"{{{MARKUP_COMPATIBILITY_NS}}}AlternateContent":
            branch = ppt_taken_branch(child)
            yield from _text_frames_below([] if branch is None else list(branch), shown)
            continue
        kind = local_name(child.tag)
        if (
            not child.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
            or kind not in ("sp", "grpSp", "graphicFrame")
            or _ppt_hidden(child)
            or child not in shown
        ):
            continue
        if kind == "grpSp":
            yield from _text_frames_below(list(child), shown)
        elif kind == "sp":
            yield child, first_child(child, "txBody", ns=PRESENTATIONML_NS)
        else:
            for cell in ppt_table_drawn_cells(child):
                yield child, first_child(cell, "txBody", ns=DRAWINGML_NS)


def ppt_slide_text_frames(doc: OpenXmlPackage, slide: int) -> list[tuple[ET.Element, ET.Element | None]]:
    """The text frames one slide shows (:func:`ppt_drawn_text_frames`), the layout's and master's included.

    The objects of the layout and master that are not placeholders are drawn
    on every slide using them, unless the slide or the layout hides
    background graphics (:func:`ppt_slide_drawn_parts`), so a text box placed
    there is text the slide shows. They are drawn first, the master's before
    the layout's, then the slide's own.
    """
    behind = [
        frame
        for part in reversed(ppt_slide_drawn_parts(doc, slide)[1:])
        for frame in _text_frames_below(part.objects, frozenset(ppt_shown_objects(doc, part.path)[0]))
    ]
    return behind + ppt_drawn_text_frames(doc, doc.ppt_slide_path(slide) or "")


def _frame_signature(body: ET.Element | None) -> str:
    """What one text frame's paragraphs show, folded, leaving out the fields an application fills in."""
    pieces = []
    for paragraph in child_elements(body, "p", ns=DRAWINGML_NS):
        for piece in paragraph:
            name = local_name(piece.tag)
            if name not in RENDERED_RUNS:
                continue
            kind = norm_key(unqualified_attr(piece, "type", "")) if name == "fld" else ""
            if kind.startswith(REFRESHED_FIELDS):
                continue
            pieces.extend(
                text_of_xml(text) for text in child_elements(piece, "t", ns=DRAWINGML_NS)
            )
    return norm_key("".join(pieces))


_SLIDE_SIGNATURES: weakref.WeakKeyDictionary[OpenXmlPackage, dict[int, str]] = weakref.WeakKeyDictionary()
""":func:`ppt_slide_signature` of each slide read so far, by package."""


def ppt_slide_signature(doc: OpenXmlPackage, slide: int) -> str:
    """What a slide's objects show, folded, which is what tells one slide from another.

    Each text frame the slide draws (:func:`ppt_drawn_text_frames`) is read
    on its own, and the slide's signature is the sorted collection of what
    they say, one frame per line: the order an application writes the objects
    in does not change what the slide shows, and LibreOffice writes the date,
    footer and slide-number placeholders after the rest. Those placeholders
    (:data:`FURNITURE_PLACEHOLDERS`) are left out, since Header and Footer
    switches them on and an application saving the deck may add or drop
    them, and so are slide-number and date fields anywhere, whose text the
    application fills in each time the slide is shown. Only the runs and
    fields of each ``a:p`` are read: other text the slide part holds, such as
    a table's ``a:tableStyleId``, is never drawn, and an application saving
    the deck may drop or rewrite it.

    The images the slide's own pictures and picture-filled shapes draw
    (:func:`ppt_object_media`) are lines of it too, one per object: a slide
    of photographs says nothing, and without them every such slide would
    read alike, the pairing left to the ``p:sldId@id`` and the position that
    LibreOffice hands to whichever slide sits there when it saves.
    """
    signatures = _SLIDE_SIGNATURES.setdefault(doc, {})
    if slide in signatures:
        return signatures[slide]
    path = doc.ppt_slide_path(slide) or ""
    said = [
        _frame_signature(body)
        for holder, body in ppt_drawn_text_frames(doc, path)
        if ppt_placeholder(holder)[0] not in FURNITURE_PLACEHOLDERS
    ]
    said.extend(
        IMAGE_LINE + media
        for shape in ppt_shown_objects(doc, path)[0]
        if local_name(shape.tag) in ("pic", "sp") and (media := ppt_object_media(doc, path, shape))
    )
    signatures[slide] = "\n".join(sorted(text for text in said if text))
    return signatures[slide]


IMAGE_LINE = "\0image:"
"""What starts a slide signature's line standing for an image (:func:`ppt_slide_signature`), which no folded text does."""


def ppt_slide_says_text(doc: OpenXmlPackage, slide: int) -> bool:
    """Whether a slide shows text of its own: a line of its signature (:func:`ppt_slide_signature`)
    that is text, not an image it draws."""
    return any(line and not line.startswith(IMAGE_LINE) for line in ppt_slide_signature(doc, slide).split("\n"))


def ppt_slide_ids(doc: OpenXmlPackage) -> list[str]:
    """The id ``p:sldId`` gives each slide, in presentation order.

    PowerPoint keeps a slide's ``p:sldId@id`` when the deck is reordered, but
    LibreOffice numbers the slides afresh, 256 on in show order, every time it
    saves a deck. So the id names the same slide only between files PowerPoint
    wrote: it can tell apart slides that say the same thing, never follow a
    slide on its own (:func:`ppt_matching_slide_position`). An entry carrying
    no id answers "", which matches no other slide.
    """
    root = doc.xml("ppt/presentation.xml")
    return [
        unqualified_attr(entry, "id", "")
        for entry in child_elements(first_descendant(root, "sldIdLst"), "sldId")
    ]


_DECK_SLIDES: weakref.WeakKeyDictionary[OpenXmlPackage, list[tuple[str, str]]] = weakref.WeakKeyDictionary()
""":func:`_deck_slides` of each package read so far; a package does not change while it is scored."""


def _deck_slides(doc: OpenXmlPackage) -> list[tuple[str, str]]:
    """Each slide's signature (:func:`ppt_slide_signature`) and ``p:sldId`` id, in presentation order."""
    found = _DECK_SLIDES.get(doc)
    if found is None:
        ids = ppt_slide_ids(doc)
        found = [
            (ppt_slide_signature(doc, index), ids[index - 1] if index <= len(ids) else "")
            for index in range(1, doc.ppt_slide_count() + 1)
        ]
        _DECK_SLIDES[doc] = found
    return found


def _aligned_slides(
    seed: Sequence[tuple[str, str]],
    submission: Sequence[tuple[str, str]],
) -> dict[int, int]:
    """The seed slides paired with the submission slides that say the same, in order, zero-based.

    The pairing keeps the most slides that say what they said, in the order
    they were in -- the longest common run of signatures, the way a reordered
    or shortened deck still reads. Among pairings keeping as many, the one
    pairing the most slides of equal ``p:sldId`` id wins, then the one leaving
    the most at their position, which is how slides saying the same thing,
    such as two untitled picture slides, are told apart.
    """
    count, other = len(seed), len(submission)

    def paired(first: int, second: int) -> tuple[int, int, int]:
        rest = best[first + 1][second + 1]
        seed_id, submission_id = seed[first][1], submission[second][1]
        return (
            rest[0] + 1,
            rest[1] + (bool(seed_id) and seed_id == submission_id),
            rest[2] + (first == second),
        )

    best = [[(0, 0, 0)] * (other + 1) for _ in range(count + 1)]
    for first in range(count - 1, -1, -1):
        for second in range(other - 1, -1, -1):
            options = [best[first + 1][second], best[first][second + 1]]
            if seed[first][0] == submission[second][0]:
                options.append(paired(first, second))
            best[first][second] = max(options)
    pairs: dict[int, int] = {}
    first = second = 0
    while first < count and second < other:
        if seed[first][0] == submission[second][0] and paired(first, second) == best[first][second]:
            pairs[first] = second
            first, second = first + 1, second + 1
        elif best[first + 1][second] == best[first][second]:
            first += 1
        else:
            second += 1
    return pairs


def _shared_frames(one: str, other: str) -> int:
    """How many text frames two slide signatures have in common, each frame counted as often as both show it."""
    frames = [Counter(line for line in text.split("\n") if line) for text in (one, other)]
    return sum((frames[0] & frames[1]).values())


SAME_PLACE_TOLERANCE_EMU = 3600
"""A hundredth of a centimetre: an object saved again stays this close to
where it was, LibreOffice keeping positions in hundredths of a millimetre."""


def _same_place(one: tuple[int, int, int, int], other: tuple[int, int, int, int]) -> bool:
    """Whether two rectangles are one place, within :data:`SAME_PLACE_TOLERANCE_EMU` on every side."""
    return all(abs(first - second) <= SAME_PLACE_TOLERANCE_EMU for first, second in zip(one, other))


def _own_place(
    doc: OpenXmlPackage,
    slide: int,
    shape: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> tuple[int, int, int, int] | None:
    """The rectangle an object is drawn in when the place is its own, None when it is its layout's.

    A placeholder that states no rectangle is drawn where its layout or
    master puts it (:func:`ppt_effective_transform`), and so is one stating
    that same rectangle, as LibreOffice writes every placeholder out when it
    saves: either way it sits where every placeholder of its kind on a slide
    of that layout sits, which says nothing of which slide it is on.
    """
    stated = ppt_effective_transform(doc, slide, shape)
    inherited = ppt_effective_transform(doc, slide, shape, inherited_only=True)
    if stated is None or (inherited is not None and _same_place(stated, inherited)):
        return None
    return ppt_drawn_rectangle(doc, slide, shape, parents)


def _drawn_objects(doc: OpenXmlPackage, slide: int) -> list[tuple[str, tuple[int, int, int, int] | None]]:
    """The objects a slide draws, each as its kind and the place it is drawn in, None when that is not its own.

    Every object the slide shows (:func:`ppt_shown_objects`) but a group,
    whose members are listed themselves, and the placeholders that draw
    nothing: an empty placeholder is the prompt every slide on its layout
    carries, and the date, footer, slide-number and header placeholders
    (:data:`FURNITURE_PLACEHOLDERS`) come and go with Header and Footer. An
    object stating no rectangle, or a placeholder left where its layout puts
    it, has no place of its own (:func:`_own_place`) but is still listed.
    """
    objects, parents = ppt_shown_objects(doc, doc.ppt_slide_path(slide) or "")
    drawn = []
    for shape in objects:
        kind = local_name(shape.tag)
        placeholder = ppt_placeholder(shape)[0]
        if kind == "grpSp" or placeholder in FURNITURE_PLACEHOLDERS:
            continue
        if placeholder and kind == "sp" and not _frame_signature(
            first_child(shape, "txBody", ns=PRESENTATIONML_NS)
        ):
            continue
        drawn.append((kind, _own_place(doc, slide, shape, parents)))
    return drawn


def _may_be_edited_from(
    seed: OpenXmlPackage,
    seed_slide: int,
    submission: OpenXmlPackage,
    slide: int,
) -> bool:
    """Whether a submission slide can be a seed slide edited, rather than another slide put in its place.

    An edited slide keeps something of what it drew: a text frame saying
    what it said, or an object of its kind drawn in a place of its own
    where it was (:func:`_own_place`). A placeholder left where its layout
    puts it is no such object, since a new slide of that layout draws its
    own placeholder there too, and nor is an object of a kind another slide
    of the seed draws in the same place: a deck laid out by hand puts its
    title box and its full-slide background at the same places on every
    slide, so a copy of another slide, or a new one laid out like the rest,
    draws them there as well. A seed slide drawing at most one object, with
    a place of its own or not, is the exception, since removing or
    rewording that one object leaves nothing to keep, and a slide put in its
    place then shows what the edit would -- unless that slide says what
    another of the seed's slides says, being a copy of it. Neither the position nor the
    ``p:sldId@id`` tells the two apart: a slide put in another's place takes
    its position, and LibreOffice numbers the ids by position when it saves
    (:func:`ppt_slide_ids`).
    """
    kept = _drawn_objects(seed, seed_slide)
    signature = ppt_slide_signature(submission, slide)
    if len(kept) <= 1:
        return not any(
            _shared_frames(ppt_slide_signature(seed, other), signature)
            for other in range(1, seed.ppt_slide_count() + 1)
            if other != seed_slide
        )
    if _shared_frames(ppt_slide_signature(seed, seed_slide), signature):
        return True
    elsewhere = [
        (kind, rectangle)
        for other in range(1, seed.ppt_slide_count() + 1)
        if other != seed_slide
        for kind, rectangle in _drawn_objects(seed, other)
        if rectangle is not None
    ]
    own = [
        (kind, rectangle)
        for kind, rectangle in kept
        if rectangle is not None
        and not any(kind == other_kind and _same_place(rectangle, other) for other_kind, other in elsewhere)
    ]
    return any(
        kind == other_kind
        and other_rectangle is not None
        and _same_place(rectangle, other_rectangle)
        for kind, rectangle in own
        for other_kind, other_rectangle in _drawn_objects(submission, slide)
    )


def ppt_matching_slide_position(
    seed: OpenXmlPackage,
    submission: OpenXmlPackage,
    slide: object,
) -> int | None:
    """The submission position of the slide at ``slide`` in ``seed``, followed by what the slides say.

    A rule comparing the seed with the submission reads "slide N" against the
    seed, where the task posed it, and must follow that same slide into the
    submission wherever it moved -- a slide the submission reordered is still
    that slide, and one it deleted is gone. Neither the position nor the
    ``p:sldId@id`` can follow it: deleting another slide moves it, and
    LibreOffice renumbers every id on saving (:func:`ppt_slide_ids`). What the
    slides say does. The seed's slides are paired in order with the
    submission's that say the same (:func:`_aligned_slides`); a slide the task
    edited says something else, so it is the one sitting where it was among
    the paired slides around it. When the slides unpaired between the same two
    neighbours are as many in both decks they correspond in order, provided
    the slide in its place still keeps something the seed's slide drew
    (:func:`_may_be_edited_from`): one deleted and another put in its place is
    not it. When they are not -- a slide was added or deleted there too -- the
    slide is the unpaired slide there sharing the most text frames with it, an
    equal id breaking a tie, and failing any there, such a slide anywhere in
    the submission, since an edited slide may also have moved past the paired
    ones; a slide sharing neither a frame nor the id is not it. Returns the one-based
    position the slide now sits at, or None when the submission no longer
    carries it or which slide it is cannot be told.
    """
    index = ppt_slide_index(slide)
    seed_slides = _deck_slides(seed)
    if index is None or not (1 <= index <= len(seed_slides)):
        return None
    slides = _deck_slides(submission)
    return _followed_position(seed, submission, seed_slides, slides, _aligned_slides(seed_slides, slides), index)


def _followed_position(
    seed: OpenXmlPackage,
    submission: OpenXmlPackage,
    seed_slides: Sequence[tuple[str, str]],
    slides: Sequence[tuple[str, str]],
    pairs: dict[int, int],
    index: int,
) -> int | None:
    """:func:`ppt_matching_slide_position` for the seed's slide at one-based ``index``, the two decks
    (:func:`_deck_slides`) and their pairing (:func:`_aligned_slides`) read already."""
    target = index - 1
    if target in pairs:
        return pairs[target] + 1
    before = max((paired for paired in pairs if paired < target), default=None)
    after = min((paired for paired in pairs if paired > target), default=None)
    seed_gap = range(0 if before is None else before + 1, len(seed_slides) if after is None else after)
    gap = range(0 if before is None else pairs[before] + 1, len(slides) if after is None else pairs[after])
    if len(seed_gap) == len(gap):
        place = gap[seed_gap.index(target)] + 1
        return place if _may_be_edited_from(seed, index, submission, place) else None
    signature, identifier = seed_slides[target]

    def likeliest(places: Sequence[int]) -> int | None:
        scored = [
            ((_shared_frames(signature, slides[place][0]), bool(identifier) and identifier == slides[place][1]), place)
            for place in places
        ]
        scored = [(score, place) for score, place in scored if any(score)]
        if not scored:
            return None
        top = max(score for score, _place in scored)
        best = [place for score, place in scored if score == top]
        return best[0] + 1 if len(best) == 1 else -1

    # -1: several slides are as likely, which no other slide settles.
    found = likeliest(gap)
    if found is None:
        paired = set(pairs.values())
        found = likeliest([place for place in range(len(slides)) if place not in paired])
    return found if found is not None and found > 0 else None


def ppt_seed_slide_at(seed: OpenXmlPackage, submission: OpenXmlPackage, slide: object) -> int | None:
    """The seed's slide that the submission's slide at ``slide`` is, one-based, or None when it is none.

    The reverse of :func:`ppt_matching_slide_position`: the seed slide followed to that position.
    A slide the submission added -- a new one, or a copy of another -- is none of the seed's.
    """
    index = ppt_slide_index(slide)
    return None if index is None else _seed_origins(seed, submission).get(index)


_SEED_ORIGINS: weakref.WeakKeyDictionary[
    OpenXmlPackage, weakref.WeakKeyDictionary[OpenXmlPackage, dict[int, int]]
] = weakref.WeakKeyDictionary()
""":func:`_seed_origins` of each submission and seed read so far."""


def _seed_origins(seed: OpenXmlPackage, submission: OpenXmlPackage) -> dict[int, int]:
    """Each submission position holding a seed slide, with that seed slide, one-based (:func:`ppt_seed_slide_at`).

    Every seed slide is followed once (:func:`_followed_position`); where two
    would land on one position the first is kept.
    """
    by_seed = _SEED_ORIGINS.setdefault(submission, weakref.WeakKeyDictionary())
    found = by_seed.get(seed)
    if found is None:
        seed_slides, slides = _deck_slides(seed), _deck_slides(submission)
        pairs = _aligned_slides(seed_slides, slides)
        found = {}
        for origin in range(1, len(seed_slides) + 1):
            position = _followed_position(seed, submission, seed_slides, slides, pairs, origin)
            if position is not None and 1 <= position <= len(slides):
                found.setdefault(position, origin)
        by_seed[seed] = found
    return found


def ppt_seed_slide_places(seed: OpenXmlPackage, submission: OpenXmlPackage, slide: object) -> list[int]:
    """Every submission position the seed's slide at ``slide`` may now sit at, one-based; none when it is gone.

    The slide is first where it is followed to by what the slides say
    (:func:`ppt_matching_slide_position`). A slide the submission added
    saying just what it said -- a copy of it, or a new slide given the same
    texts -- may be it as well: the two say the same, and which of them the
    pairing takes for the seed's slide comes down to the ``p:sldId@id`` and
    the position, which LibreOffice hands to whichever slide sits there when
    it saves (:func:`ppt_slide_ids`). So each such slide follows, being a
    place the seed's slide may be. A slide saying nothing has no such twin,
    since a blank slide added says what every blank slide says. The seed's
    slide deleted, another put in its place, or which slide it is not
    settled leaves none.
    """
    index = ppt_slide_index(slide)
    seed_slides = _deck_slides(seed)
    if index is None or not (1 <= index <= len(seed_slides)):
        return []
    slides = _deck_slides(submission)
    pairs = _aligned_slides(seed_slides, slides)
    followed = _followed_position(seed, submission, seed_slides, slides, pairs, index)
    if followed is None:
        return []
    signature = seed_slides[index - 1][0]
    paired = set(pairs.values())
    twins = [
        place + 1
        for place, (said, _identifier) in enumerate(slides)
        if signature and said == signature and place not in paired and place + 1 != followed
    ]
    return [followed, *twins]


def ppt_guard_slides(
    package: OpenXmlPackage,
    submission: OpenXmlPackage,
    slide: object,
    slides: Iterable[int] | None = None,
) -> list[int]:
    """The slides of one package a seed guard weighs: the submission's, or the seed's they are, one-based.

    ``slides`` are the submission's slides the rule reads, by default the
    ones ``slide`` addresses (:func:`ppt_slide_indices`). Besides them the
    submission's side weighs every place the seed's slide at ``slide`` may
    now sit (:func:`ppt_seed_slide_places`): a slide put in front of it -- a
    copy recoloured, a hidden copy, a new slide saying its title -- takes its
    position and answers the rule there, while the seed's slide, moved on,
    still shows what the rule is about, so the two stand together against
    what the seed's slide showed. On the seed's side each slide weighed is
    the seed's slide it is (:func:`ppt_seed_slide_at`); a slide the task
    added is none of the seed's. A rule naming no slide speaks about the
    whole deck, and so does the seed: every slide of it is read. ``package``
    is the submission or its seed (:func:`~..rules_common.seed_in_scope`);
    without a seed the submission's side is the rule's slides alone.
    """
    chosen = list(slides) if slides is not None else ppt_slide_indices(submission, slide)
    seed = seed_in_scope(submission) if package is submission else package
    if slide is None:
        return chosen if package is submission else ppt_slide_indices(package, None)
    if seed is None:
        return chosen
    index = ppt_slide_index(slide)
    read = list(dict.fromkeys([*chosen, *ppt_seed_slide_places(seed, submission, index)]))
    if package is submission:
        return read
    return list(
        dict.fromkeys(origin for position in read if (origin := ppt_seed_slide_at(seed, submission, position)) is not None)
    )


def ppt_slide_put_before_seed(doc: OpenXmlPackage, slide: object) -> bool:
    """Whether the submission's slide at ``slide`` may be one put in front of the seed's slide there.

    A rule asking a slide to *show* something of its own -- be hidden, carry
    a note, a comment -- is otherwise met by putting a new slide doing it in
    front of the seed's slide at that position, which then sits one further
    on, untouched: the slide at the position answers, while the slide the
    task is about does not. So when the seed's slide at that position now
    sits elsewhere and the slide there is one the task added
    (:func:`ppt_seed_slide_at`), or when a copy of it saying what it said
    stands beside it so that which of the two is the seed's is not told
    (:func:`ppt_seed_slide_places`), which slide the task means is not
    settled. A seed slide moved into the position by slides added or deleted
    before it is that slide, and a position past the seed's last slide is a
    slide the task added there. Without the seed (:func:`~..rules_common.seed_in_scope`)
    the slide is the one at the position.
    """
    seed = seed_in_scope(doc)
    index = ppt_slide_index(slide)
    if seed is None or index is None or not (1 <= index <= seed.ppt_slide_count()):
        return False
    places = ppt_seed_slide_places(seed, doc, index)
    if not places or places == [index]:
        return False
    return len(places) > 1 or ppt_seed_slide_at(seed, doc, index) is None


def ppt_seed_guarded_slides(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    slide: object,
    addressed: Callable[[OpenXmlPackage], Sequence[int]],
    *,
    dropped_ok: Callable[[OpenXmlPackage, int], bool] | None = None,
) -> list[int]:
    """The submission slides a negation guarded by the seed reads, one-based; none when it cannot be read.

    A rule asking a slide to show nothing of a kind -- no notes, no comments,
    no link -- is otherwise met by deleting the slide, since the next one
    moves into its position, or by moving it elsewhere, or by putting another
    slide in front of it, which then sits at its position. A rule naming
    ``slide`` reads the submission's slide at that position, as the assertion
    does (``addressed`` gives the slides it addresses in one package), and
    the seed's slide at that position wherever it now sits
    (:func:`ppt_seed_slide_places`, a copy of it saying what it said
    included), the place it is followed to first: the negation has to hold
    on each, since either may be the slide the task meant. The seed's slide
    there deleted, or another put in its place, leaves nothing the rule can
    read, since which slide the task meant is not settled; a position past
    the seed's last slide is a slide the task added and is read. A rule
    naming no ``slide`` speaks about the whole deck: the seed slides it
    addresses are each followed to wherever they sit and read there, with
    the slides the submission addresses besides -- the ones the task added.
    A seed slide the submission no longer carries leaves nothing to read,
    unless ``dropped_ok`` says, for the seed and that slide, that it showed
    nothing the negation forbids, so deleting it removed nothing the task
    asked to clear. Without the seed nothing is read.
    """
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return []
    if slide is not None:
        index = ppt_slide_index(slide)
        if index is None:
            return []
        found = list(dict.fromkeys(addressed(doc)))
        if index > seed.ppt_slide_count():
            return found
        places = ppt_seed_slide_places(seed, doc, index)
        if not places:
            return []
        if places[0] == index:
            return list(dict.fromkeys([*found, *places[1:]])) if found else []
        return list(dict.fromkeys([*places, *found]))
    found = []
    for index in addressed(seed):
        followed = ppt_matching_slide_position(seed, doc, index)
        if followed is None:
            if dropped_ok is None or not dropped_ok(seed, index):
                return []
            continue
        found.append(followed)
    found.extend(addressed(doc))
    return sorted(set(found))


# ---------------------------------------------------------------------------
# Images
# ---------------------------------------------------------------------------


def ppt_image_pixel_size(data: bytes) -> tuple[int, int] | None:
    """The width and height in pixels a PNG, JPEG, GIF, or BMP image states.

    A vector image states no pixel size, so it answers None.
    """
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
    if data[:4] in (b"GIF8",) and len(data) >= 10:
        return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
    if data.startswith(b"BM") and len(data) >= 26:
        width = int.from_bytes(data[18:22], "little", signed=True)
        height = int.from_bytes(data[22:26], "little", signed=True)
        return abs(width), abs(height)
    if data.startswith(b"\xff\xd8"):
        position = 2
        while position + 9 <= len(data):
            if data[position] != 0xFF:
                position += 1
                continue
            marker = data[position + 1]
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7 or marker == 0xFF:
                position += 1 if marker == 0xFF else 2
                continue
            length = int.from_bytes(data[position + 2:position + 4], "big")
            if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
                height = int.from_bytes(data[position + 5:position + 7], "big")
                width = int.from_bytes(data[position + 7:position + 9], "big")
                return width, height
            position += 2 + length
    return None


# ---------------------------------------------------------------------------
# Rendered colour
#
# A colour is written as an sRGB value, a system colour, a preset name, or a
# slot of the theme's colour scheme reached through the master's colour map,
# and each may carry modifiers that lighten or darken it. A rule asking what
# colour the audience sees resolves all of that to one sRGB triple and compares
# triples within a tolerance, because a task that says "light blue" is
# satisfied by more than one spelling of it.
# ---------------------------------------------------------------------------

PRESET_COLORS = {name.casefold(): rgb for name, rgb in DRAWING_PRESET_COLORS.items()}
"""The named colours a task or a ``a:prstClr`` may use, as sRGB, keyed by the
case-folded name: every ``ST_PresetColorVal`` (:data:`rules_common.DRAWING_PRESET_COLORS`)."""

COLOR_MAP_SLOTS = ("bg1", "tx1", "bg2", "tx2")
"""The scheme names a master's ``p:clrMap`` redirects; every other slot names itself."""

DEFAULT_COLOR_MAP = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
"""The theme slot each mapped scheme name paints with when a colour map omits it,
which is PowerPoint's usual light-background mapping."""


def ppt_mapped_scheme_slot(value: object, color_map: ET.Element | None) -> str:
    """The theme slot a scheme colour name paints with under a colour map.

    ``bg1``, ``tx1``, ``bg2`` and ``tx2`` (and their ribbon names, such as
    ``Text 1``) are redirected by ``color_map``, a ``p:clrMap`` or an
    ``a:overrideClrMapping``; every other slot names itself. Comparing two
    names through this is comparing the colours they paint, so ``tx1`` and
    ``dk1`` are one slot under the usual map.
    """
    key = norm_key(value)
    slot = SCHEME_COLOR_ALIASES.get(key, key)
    if slot in COLOR_MAP_SLOTS:
        return unqualified_attr(color_map, slot, DEFAULT_COLOR_MAP[slot])
    return slot


def _part_clr_map_override(doc: OpenXmlPackage, part_path: str) -> ET.Element | None:
    """A part's own ``p:clrMapOvr`` override colour map, or None when it keeps its master's.

    ``a:masterClrMapping``, or no ``p:clrMapOvr`` at all, states no override.
    """
    part = doc.xml(part_path) if part_path else None
    return first_descendant(
        first_child(part, "clrMapOvr", ns=PRESENTATIONML_NS), "overrideClrMapping"
    )


def ppt_part_color_map(
    doc: OpenXmlPackage,
    part_path: str,
    master_path: str,
    *,
    layout_path: str = "",
) -> ET.Element | None:
    """The colour map one slide or layout's scheme colours go through.

    A part may override its master's ``p:clrMap`` with
    ``p:clrMapOvr/a:overrideClrMapping``. When a slide states no override, the
    layout it uses may carry one of its own -- LibreOffice writes the deck's
    colour map onto the layout rather than the master on resave -- and only
    when neither the slide nor the layout overrides does the master's
    ``p:clrMap`` apply. The layout step follows documented PowerPoint practice;
    the renderer that would confirm it on this machine is not available, so it
    is annotated rather than observed.
    """
    override = _part_clr_map_override(doc, part_path)
    if override is None and layout_path:
        override = _part_clr_map_override(doc, layout_path)
    if override is not None:
        return override
    master = doc.xml(master_path) if master_path else None
    return first_child(master, "clrMap", ns=PRESENTATIONML_NS)


def ppt_slide_color_map(doc: OpenXmlPackage, slide: int) -> ET.Element | None:
    """The colour map a slide's scheme colours go through; see :func:`ppt_part_color_map`."""
    return ppt_part_color_map(
        doc,
        doc.ppt_slide_path(slide) or "",
        ppt_slide_master_path(doc, slide),
        layout_path=ppt_layout_path(doc, slide),
    )


THEME_SLOT_NAMES = {
    **SCHEME_COLOR_ALIASES,
    **{f"accent{number}": f"accent{number}" for number in range(1, 7)},
    **{f"{word}{number}": f"{slot}{number}" for number in (1, 2)
       for word, slot in (("dark", "dk"), ("dk", "dk"), ("light", "lt"), ("lt", "lt"))},
    **{f"着色{number}": f"accent{number}" for number in range(1, 7)},
    "hyperlink": "hlink",
    "hlink": "hlink",
    "超链接": "hlink",
    "followedhyperlink": "folHlink",
    "folhlink": "folHlink",
    "已访问的超链接": "folHlink",
}
"""The theme colour slots a task may name, folded by :func:`norm_key`, by the
name the ribbon shows (``Accent 1``, ``Text 1``, ``Light 2``) or the one the
file writes (``accent1``, ``tx1``, ``lt2``), including the Chinese ribbon's
names (``背景1`` for Background 1, ``文字1`` for Text 1, ``着色1`` for Accent 1)."""


CJK_COLOR_WORDS = {
    "白": "white", "白色": "white",
    "黑": "black", "黑色": "black",
    "红": "red", "红色": "red", "紅": "red", "紅色": "red",
    "蓝": "blue", "蓝色": "blue", "藍": "blue", "藍色": "blue",
    "绿": "green", "绿色": "green", "綠": "green", "綠色": "green",
    "黄": "yellow", "黄色": "yellow", "黃": "yellow", "黃色": "yellow",
    "灰": "gray", "灰色": "gray",
    "紫": "purple", "紫色": "purple",
    "橙": "orange", "橙色": "orange",
    "粉": "pink", "粉色": "pink", "粉红": "pink", "粉红色": "pink",
}
"""The Chinese colour words a task may use, folded to the English name
:data:`PRESET_COLORS` keys them under, so ``白色`` compares as white does."""


def ppt_expected_rgb(
    value: object,
    doc: OpenXmlPackage | None = None,
    slide: object = None,
) -> tuple[int, int, int] | None:
    """The sRGB triple a task's colour names: six hex digits, a theme slot or a named colour.

    A theme slot (:data:`THEME_SLOT_NAMES`) is the colour it paints on
    ``slide``: the slot in the theme of the slide's master, with ``Text 1``
    and ``Background 1`` going through the slide's colour map. Without a
    slide to paint on a slot names no colour. A Chinese colour word
    (:data:`CJK_COLOR_WORDS`) names the colour its English name does.
    """
    text = str(value or "").strip().lstrip("#")
    if re.fullmatch(r"[0-9A-Fa-f]{6}", text):
        return _hex_rgb(text)
    slot = THEME_SLOT_NAMES.get(norm_key(text))
    if slot:
        index = ppt_slide_index(slide)
        if doc is None or index is None:
            return None
        return ppt_rendered_rgb(
            doc,
            ppt_slide_master_path(doc, index),
            ET.Element(f"{{{DRAWINGML_NS}}}schemeClr", {"val": slot}),
            color_map=ppt_slide_color_map(doc, index),
        )
    word = CJK_COLOR_WORDS.get(norm_key(text)) or re.sub(r"[^a-z]", "", text.casefold())
    named = PRESET_COLORS.get(word)
    return _hex_rgb(named) if named else None


def _hex_rgb(text: str) -> tuple[int, int, int] | None:
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", text or ""):
        return None
    return int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16)


def ppt_rendered_rgb(
    doc: OpenXmlPackage | None,
    master_path: str,
    color: ET.Element | None,
    placeholder_color: ET.Element | None = None,
    *,
    color_map: ET.Element | None = None,
) -> tuple[int, int, int] | None:
    """The sRGB triple one DrawingML colour element renders as.

    ``placeholder_color`` is what ``phClr`` stands for, when the colour comes
    from a theme fill that a reference element colours in. A scheme colour
    needs ``doc`` and the master whose theme it goes through; ``bg1``,
    ``tx1``, ``bg2`` and ``tx2`` go through ``color_map``, the colour map of
    the part the colour is drawn on (:func:`ppt_part_color_map`), which
    defaults to the master's own: a slide that overrides it to a dark
    mapping paints ``bg1`` black. Every other kind is self-contained.
    """
    if color is None:
        return None
    kind = local_name(color.tag)
    if kind == "srgbClr":
        base = _hex_rgb(unqualified_attr(color, "val", ""))
    elif kind == "sysClr":
        base = _hex_rgb(drawing_system_color_rgb(color))
    elif kind == "prstClr":
        base = _hex_rgb(PRESET_COLORS.get(unqualified_attr(color, "val", "").casefold(), ""))
    elif kind == "scrgbClr":
        base = _scrgb_rgb(color)
    elif kind == "hslClr":
        base = _hsl_rgb(color)
    elif kind == "schemeClr":
        slot = unqualified_attr(color, "val", "")
        if slot == "phClr":
            base = ppt_rendered_rgb(doc, master_path, placeholder_color, color_map=color_map)
        elif doc is None:
            base = None
        else:
            base = _scheme_rgb(doc, master_path, slot, color_map)
    else:
        return None
    return None if base is None else _apply_color_modifiers(base, color)


def _rgb_hex(rgb: tuple[int, int, int]) -> str:
    return "".join(f"{channel:02X}" for channel in rgb)


def _percentage(color: ET.Element, name: str) -> float | None:
    raw = xsd_int_value(unqualified_attr(color, name, None))
    return None if raw is None else raw / 100000


def _scrgb_rgb(color: ET.Element) -> tuple[int, int, int] | None:
    """An ``a:scrgbClr``, whose channels are linear-light percentages."""
    channels = [_percentage(color, name) for name in ("r", "g", "b")]
    if None in channels:
        return None
    return tuple(round(_encode_gamma(min(1.0, max(0.0, value))) * 255) for value in channels)


def _hsl_rgb(color: ET.Element) -> tuple[int, int, int] | None:
    """An ``a:hslClr``: hue in 60000ths of a degree, saturation and lightness as percentages."""
    hue = xsd_int_value(unqualified_attr(color, "hue", None))
    saturation = _percentage(color, "sat")
    lightness = _percentage(color, "lum")
    if hue is None or saturation is None or lightness is None:
        return None
    channels = colorsys.hls_to_rgb(
        (hue / EMU_PER_DEGREE / 360) % 1.0,
        min(1.0, max(0.0, lightness)),
        min(1.0, max(0.0, saturation)),
    )
    return tuple(round(channel * 255) for channel in channels)


def _scheme_rgb(
    doc: OpenXmlPackage,
    master_path: str,
    slot: str,
    color_map: ET.Element | None = None,
) -> tuple[int, int, int] | None:
    if slot in COLOR_MAP_SLOTS:
        if color_map is None:
            color_map = first_child(
                doc.xml(master_path) if master_path else None, "clrMap", ns=PRESENTATIONML_NS
            )
        slot = unqualified_attr(color_map, slot, DEFAULT_COLOR_MAP[slot])
    scheme = first_descendant(ppt_master_theme_root(doc, master_path), "clrScheme")
    entry = first_child(scheme, slot, ns=DRAWINGML_NS)
    value = next(iter(entry), None) if entry is not None else None
    if value is None or local_name(value.tag) == "schemeClr":
        return None
    return ppt_rendered_rgb(doc, master_path, value)


RENDERING_GAMMA = DRAWING_COLOR_GAMMA
"""The gamma DrawingML's linear-light values are encoded through: an
``a:scrgbClr``'s channels, and the mix ``a:tint`` and ``a:shade`` make
(:data:`rules_common.DRAWING_COLOR_GAMMA`). LibreOffice uses this single power
curve rather than the piecewise sRGB one, and the colour it paints is the one
a rule is compared against."""


def _encode_gamma(value: float) -> float:
    return value ** (1 / RENDERING_GAMMA)


def _apply_color_modifiers(rgb: tuple[int, int, int], color: ET.Element) -> tuple[int, int, int] | None:
    """Apply the modifiers a colour element carries, in order, or None when one cannot be applied.

    The modifiers are applied by :func:`rules_common.drawing_color_transformed`:
    ``lumMod``/``lumOff``/``lum`` move HLS lightness, which is what the colour
    picker's "Lighter 40%" and "Darker 25%" write; ``satMod``/``satOff``/``sat``
    HLS saturation, which theme styles use; ``tint`` and ``shade`` mix with
    white and black in linear light, ``gamma``, ``inv``, ``comp``, ``gray``
    and the channel steps as LibreOffice paints them, and an alpha sets only
    transparency. The arithmetic stays in floats across the chain and rounds
    once. A modifier the helper does not know, or one whose amount cannot be
    read, leaves the colour unresolved rather than read as the colour it was
    applied to.
    """
    return _hex_rgb(drawing_color_transformed(_rgb_hex(rgb), color))


def ppt_fill_colors(fill: ET.Element | None) -> list[ET.Element]:
    """The colours one fill paints with, in order.

    A solid fill paints its one colour, a gradient the colour of each stop and
    a pattern its foreground and background; any other fill paints none of its
    own.
    """
    if fill is None:
        return []
    kind = local_name(fill.tag)
    if kind == "solidFill":
        holders = [fill]
    elif kind == "gradFill":
        holders = child_elements(first_child(fill, "gsLst", ns=DRAWINGML_NS), "gs", ns=DRAWINGML_NS)
    elif kind == "pattFill":
        holders = [
            holder
            for name in ("fgClr", "bgClr")
            if (holder := first_child(fill, name, ns=DRAWINGML_NS)) is not None
        ]
    else:
        return []
    return [
        color
        for holder in holders
        for color in child_elements(holder)[:1]
        if local_name(color.tag) in COLOR_ELEMENTS
    ]


def ppt_paint_color_values(
    doc: OpenXmlPackage,
    master_path: str,
    color: ET.Element,
    placeholder: ET.Element | None = None,
    *,
    color_map: ET.Element | None = None,
) -> list[str]:
    """The spellings one colour answers to: the hex it renders as, and its slot.

    ``placeholder`` is what ``phClr`` stands for in a theme style a reference
    colours in. The slot answers only for a scheme colour stated without a
    modifier that changes it, so ``accent1`` darkened is not ``accent1``.
    ``color_map`` is as :func:`ppt_rendered_rgb` takes it.
    """
    rendered = ppt_rendered_rgb(doc, master_path, color, placeholder, color_map=color_map)
    values = [] if rendered is None else [_rgb_hex(rendered)]
    if local_name(color.tag) != "schemeClr" or any(
        local_name(modifier.tag) in COLOR_CHANGING_MODIFIERS for modifier in color
    ):
        return values
    slot = unqualified_attr(color, "val", "")
    if slot == "phClr":
        if placeholder is not None:
            values.extend(ppt_paint_color_values(doc, master_path, placeholder, color_map=color_map))
    elif slot:
        values.append(slot)
    return values


def ppt_colors_answer(
    values: Sequence[str],
    expected: object,
    doc: OpenXmlPackage | None = None,
    master_path: str = "",
    *,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether one of a colour's spellings is the colour a task names.

    A task naming a theme slot by any name :data:`THEME_SLOT_NAMES` knows
    (``Accent 1``, ``Text 1``, ``lt1``, ``背景1``) is also answered by the
    colour that slot renders as through ``master_path``'s colour map and
    theme, when ``doc`` is given, as :func:`ppt_expected_rgb` reads it:
    LibreOffice writes a theme swatch back as the hex it paints, which the
    audience sees as the same colour. ``color_map`` is as
    :func:`ppt_rendered_rgb` takes it.
    """
    wanted = str(expected or "")
    if not wanted:
        return False
    spellings = [wanted]
    slot = THEME_SLOT_NAMES.get(norm_key(wanted))
    if doc is not None and slot:
        rendered = ppt_rendered_rgb(
            doc,
            master_path,
            ET.Element(f"{{{DRAWINGML_NS}}}schemeClr", {"val": slot}),
            color_map=color_map,
        )
        if rendered is not None:
            spellings.append(_rgb_hex(rendered))
    return any(
        compare_ooxml_color(value, spelling, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
        for value in values
        for spelling in spellings
    )


WHITE = (255, 255, 255)
"""The colour a slide stating no background anywhere is drawn on, in both applications."""


def ppt_background_rgb(doc: OpenXmlPackage, slide: int) -> tuple[int, int, int] | None:
    """The one colour a slide's background renders as, or None when it is not one colour.

    A slide stating no background (``p:cSld/p:bg``) shows its layout's, and a
    layout stating none its master's; a deck stating none anywhere is drawn
    on white. ``p:bgPr`` states the fill itself, and ``p:bgRef`` selects a
    theme fill style -- from 1001 up the background fills -- colouring the
    ``phClr`` it leaves open. Only a solid fill is one colour: a picture, a
    gradient or a pattern is not.
    """
    layout_path = ppt_layout_path(doc, slide)
    master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    background = None
    for path in (doc.ppt_slide_path(slide) or "", layout_path, master_path):
        background = first_child(first_child(doc.xml(path) if path else None, "cSld"), "bg")
        if background is not None:
            break
    if background is None:
        return WHITE
    color_map = ppt_slide_color_map(doc, slide)
    properties = first_child(background, "bgPr")
    if properties is not None:
        fill = next((child for child in properties if local_name(child.tag) in SHAPE_FILL_ELEMENTS), None)
        if fill is None or local_name(fill.tag) != "solidFill":
            return None
        return ppt_rendered_rgb(doc, master_path, next(iter(fill), None), color_map=color_map)
    reference = first_child(background, "bgRef")
    index = xsd_int_value(unqualified_attr(reference, "idx", None))
    if reference is None or index is None or index < 1:
        return None
    styles = first_descendant(
        ppt_master_theme_root(doc, master_path), "bgFillStyleLst" if index >= 1001 else "fillStyleLst"
    )
    entries = list(styles) if styles is not None else []
    position = index - 1001 if index >= 1001 else index - 1
    fill = entries[position] if 0 <= position < len(entries) else None
    if fill is None or local_name(fill.tag) != "solidFill":
        return None
    return ppt_rendered_rgb(doc, master_path, next(iter(fill), None), next(iter(reference), None), color_map=color_map)


def ppt_backdrop_rgb(doc: OpenXmlPackage, slide: int, shape: ET.Element) -> tuple[int, int, int] | None:
    """The one colour a shape's text is drawn over, or None when it is not one colour.

    A shape painting a fill of its own puts its text on that fill
    (:func:`_painted_rgb`). One painting none puts it on whatever is drawn
    beneath it: the topmost object drawn before it -- on the slide, or among
    the layout's and master's background graphics the slide draws -- that
    paints something where the shape's centre lies, a coloured label pill
    under a text box say, and failing any, the slide's background
    (:func:`ppt_background_rgb`). A fill letting much of what lies behind
    through, a gradient, a picture, a table or a group's fill is no one
    colour.
    """
    beneath = _drawing_order(doc, slide)
    found = next(((place, path, element) for place, (path, element, _rectangle) in enumerate(beneath) if element is shape), None)
    if found is None:
        return None
    place, path, _element = found
    if _object_paints(shape):
        return _painted_rgb(doc, slide, shape)
    rectangle = beneath[place][2]
    if rectangle is None:
        return None
    centre = (rectangle[0] + rectangle[2] / 2, rectangle[1] + rectangle[3] / 2)
    for _path, element, under in reversed(beneath[:place]):
        if (
            under is not None
            and under[0] <= centre[0] <= under[0] + under[2]
            and under[1] <= centre[1] <= under[1] + under[3]
            and _object_paints(element)
        ):
            return _painted_rgb(doc, slide, element) if local_name(element.tag) == "sp" else None
    return ppt_background_rgb(doc, slide)


_DRAWING_ORDERS: weakref.WeakKeyDictionary[
    OpenXmlPackage, dict[int, list[tuple[str, ET.Element, tuple[int, int, int, int] | None]]]
] = weakref.WeakKeyDictionary()
""":func:`_drawing_order` of each slide read so far, by package."""


def _drawing_order(doc: OpenXmlPackage, slide: int) -> list[tuple[str, ET.Element, tuple[int, int, int, int] | None]]:
    """The objects one slide draws, bottom first, each with its part and the rectangle it is drawn in.

    The master's background graphics come first, then the layout's, then the
    slide's own objects (:func:`ppt_slide_drawn_parts`), groups' members
    after their group, as each part's shape tree lists them.
    """
    orders = _DRAWING_ORDERS.setdefault(doc, {})
    if slide not in orders:
        drawn = []
        for part in reversed(ppt_slide_drawn_parts(doc, slide)):
            shown = set(ppt_shown_objects(doc, part.path)[0])
            drawn.extend(
                (part.path, element, ppt_part_drawn_rectangle(doc, part.path, element, part.parents))
                for root in part.objects
                for element in root.iter()
                if element in shown and local_name(element.tag) in ("sp", "pic", "graphicFrame", "cxnSp")
            )
        orders[slide] = drawn
    return orders[slide]


def _object_paints(shape: ET.Element) -> bool:
    """Whether an object paints its area: a picture or a graphic frame always, a shape when its fill paints (:func:`_style_paints`)."""
    kind = local_name(shape.tag)
    if kind in ("pic", "graphicFrame"):
        return True
    if kind != "sp":
        return False
    return _style_paints(
        first_child(shape, "spPr", ns=PRESENTATIONML_NS), first_child(shape, "style", ns=PRESENTATIONML_NS), "fillRef"
    )


def _painted_rgb(doc: OpenXmlPackage, slide: int, shape: ET.Element) -> tuple[int, int, int] | None:
    """The one colour a shape's own fill paints -- stated in ``p:spPr`` or lent by the theme style its
    ``a:fillRef`` selects -- or None when it paints no one opaque colour."""
    properties = first_child(shape, "spPr", ns=PRESENTATIONML_NS)
    style = first_child(shape, "style", ns=PRESENTATIONML_NS)
    master_path = ppt_slide_master_path(doc, slide)
    color_map = ppt_slide_color_map(doc, slide)
    stated = next(
        (child for child in (properties if properties is not None else ()) if local_name(child.tag) in SHAPE_FILL_ELEMENTS),
        None,
    )
    if stated is not None:
        if local_name(stated.tag) != "solidFill" or min(ppt_fill_opacities(stated), default=100.0) < OPAQUE_PERCENT:
            return None
        return ppt_rendered_rgb(doc, master_path, next(iter(stated), None), color_map=color_map)
    reference = first_child(style, "fillRef", ns=DRAWINGML_NS)
    index = xsd_int_value(unqualified_attr(reference, "idx", None))
    styles = first_descendant(ppt_master_theme_root(doc, master_path), "fillStyleLst")
    entries = list(styles) if styles is not None else []
    fill = entries[index - 1] if index is not None and 1 <= index <= len(entries) else None
    if fill is None or local_name(fill.tag) != "solidFill":
        return None
    return ppt_rendered_rgb(doc, master_path, next(iter(fill), None), next(iter(reference), None), color_map=color_map)


OPAQUE_PERCENT = 90.0
"""How opaque, in percent, a fill must be for what it covers to be taken as its colour alone."""


def ppt_rgb_close(
    actual: tuple[int, int, int] | None,
    expected: tuple[int, int, int] | None,
    tolerance: float,
) -> bool:
    """Whether two colours agree within ``tolerance`` on every channel, 0-255."""
    return (
        actual is not None
        and expected is not None
        and all(abs(one - other) <= tolerance for one, other in zip(actual, expected))
    )


def ppt_taken_branch(alternate: ET.Element) -> ET.Element | None:
    """The branch of an ``mc:AlternateContent`` PowerPoint draws (:func:`~.ooxml.mce_taken_branch`)."""
    return mce_taken_branch(alternate, "powerpoint")


def ppt_shown_by_powerpoint(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether an element is drawn, rather than hidden or held in a branch PowerPoint passes over.

    An object marked hidden in the Selection Pane (``cNvPr@hidden``) is not
    drawn, and neither is anything inside it: the members of a hidden group,
    the text and links of a hidden shape. LibreOffice reads the flag the same
    way. :func:`ppt_in_taken_branch` asks the branch alone.
    """
    node: ET.Element | None = element
    while node is not None:
        if _ppt_hidden(node):
            return False
        node = parents.get(node)
    return ppt_in_taken_branch(element, parents)


def ppt_in_taken_branch(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether an element is in the ``mc:AlternateContent`` branch PowerPoint takes, hidden or not."""
    node = parents.get(element)
    while node is not None:
        if node.tag in (
            f"{{{MARKUP_COMPATIBILITY_NS}}}Choice",
            f"{{{MARKUP_COMPATIBILITY_NS}}}Fallback",
        ):
            alternate = parents.get(node)
            if alternate is None or ppt_taken_branch(alternate) is not node:
                return False
        node = parents.get(node)
    return True


def ppt_part_shows_master_shapes(doc: OpenXmlPackage, part_path: str) -> bool:
    """Whether a slide or layout draws the objects of the parts behind it.

    ``showMasterSp`` false is "Hide background graphics": a slide stating it
    draws none of its layout's or master's objects, and a layout stating it
    none of its master's. Placeholders are the part's own and are not hidden.
    """
    return ppt_switch(doc.xml(part_path) if part_path else None, "showMasterSp", True)


def ppt_background_graphics(doc: OpenXmlPackage, part_path: str) -> list[ET.Element]:
    """The objects a layout or master draws that are not placeholders: its background graphics."""
    shapes, parents = ppt_shown_objects(doc, part_path)
    return [
        shape
        for shape in shapes
        if not ppt_placeholder(shape)[0]
        and not any(
            local_name(ancestor.tag) == "grpSp" for ancestor in _ancestors(shape, parents)
        )
    ]


def _ancestors(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> list[ET.Element]:
    found = []
    node = parents.get(element)
    while node is not None:
        found.append(node)
        node = parents.get(node)
    return found


def ppt_shown_objects(
    doc: OpenXmlPackage,
    part_path: str,
) -> tuple[list[ET.Element], dict[ET.Element, ET.Element]]:
    """Every object a slide, layout or master part draws, groups and their members included.

    An object hidden in the Selection Pane (``cNvPr@hidden``), or inside a
    hidden group, is not drawn, and an object in an ``mc:AlternateContent``
    branch PowerPoint does not take is not on the slide
    (:func:`ppt_shown_by_powerpoint`). Nor is an object lying wholly beyond
    the slide's edges (:func:`_drawn_beyond_slide`): the slide show, a print
    and an export show none of it, so a copy of a title parked there says
    nothing on the slide. An object held inside a graphic frame -- the
    preview picture an embedded OLE object carries in its ``p:oleObj`` -- is
    that frame's drawing, not an object of its own anyone selects. The parent
    index of the part's shape tree comes back with the objects, for a rule
    that walks up to a group.
    """
    tree = ppt_part_shape_tree(doc, part_path)
    if tree is None:
        return [], {}
    parents = ppt_parent_index(tree)
    shown = [
        element
        for element in tree.iter()
        if local_name(element.tag) in OBJECT_TAGS
        and element.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
        and ppt_shown_by_powerpoint(element, parents)
        and not any(local_name(ancestor.tag) == "graphicFrame" for ancestor in _ancestors(element, parents))
    ]
    size = ppt_slide_size(doc)
    if size is None:
        return shown, parents
    inherited_paths = _inherited_part_paths(doc, part_path)
    return [
        element
        for element in shown
        if not _drawn_beyond_slide(doc, inherited_paths, element, parents, size)
    ], parents
