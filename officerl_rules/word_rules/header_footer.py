#!/usr/bin/env python3
"""Word header, footer, and watermark rules.

Every rule in this module uses the same part selector. ``part_kind`` chooses
headers or footers. ``section_index`` (one-based, with negative indexes from
the end), ``text``/``occurrence``, or ``section_indexes`` select sections;
``reference_types`` selects effective first, even, or default parts. With no
selector, every effective part of the requested kind is inspected.

The rules describe independent OOXML structures: part state, text, fields,
font properties, paragraph properties, drawings, and VML watermarks. Page
numbering belongs to :mod:`page`, and repeating table rows belong to
:mod:`table`.
"""
from __future__ import annotations

import copy
import functools
import hashlib
import io
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections.abc import Callable, Iterable, Mapping, Sequence
from contextvars import ContextVar
from typing import NamedTuple

try:
    from PIL import Image as PillowImage
except ImportError:  # Without Pillow every image a picture resolves to is taken as drawn.
    PillowImage = None

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    DEFAULT_IGNORABLE_MARKS,
    DRAWINGML_NS,
    OFFICE_NS,
    OpenXmlPackage,
    REL_NS,
    TYPOGRAPHIC_FORMS,
    VML_NS,
    WORDPROCESSING_DRAWING_NS,
    WORD_2010_NS,
    WORDPROCESSINGML_NS,
    compare_number,
    descendants,
    dml_percentage_value,
    first_child,
    image_digest,
    local_name,
    ns_attr,
    numbers_close,
    unqualified_attr,
    word_decimal_number_value,
)
from ..rules_common import (
    stated_choice,
    CENTIMETER_TOLERANCE,
    FRACTION_TOLERANCE,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleSpec,
    SeenObject,
    TextSegments,
    WORD_HIGHLIGHT_COLORS,
    compare_color,
    compare_font,
    norm_key,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
)
from .word_dom import (
    word_alignment_key,
    word_border_drawn,
    word_border_style_key,
    word_element_field_code_list,
    word_field_arguments,
    word_field_name,
    word_field_switches,
    word_field_tokens,
    word_element_text_run_groups,
    word_effective_elements,
    word_element_shown_color,
    word_expected_color,
    word_element_display_text,
    word_paragraph_border,
    word_paragraph_justification,
    word_paragraph_property_sources,
    word_paragraph_has_bottom_border,
    word_paragraph_text,
    word_part_display_text,
    word_part_field_code_list,
    word_reference_type_name,
    word_run_shown_color,
    word_run_font,
    word_run_size,
    word_run_toggle,
    word_font_rule_slot,
    word_run_asked_font_slots,
    word_select_section_indexes,
    word_section_explicit_part_path,
    word_section_has_title_page,
    word_section_reference_part_path,
    word_css_length_cm,
    word_drawing_picture_elements,
    word_element_shows_image,
    word_field_format_runs,
    word_field_result_elements,
    word_sections,
    word_shown_text_pieces,
    word_document_theme,
    word_effective_parent,
    word_near_white,
    word_resolved_element,
    word_run_property_sources,
    word_shading_shown_colors,
    word_page_color,
    word_run_drawn_test,
    word_shown_children,
    word_unlisted_text_places,
    WORD_TABLE_STYLE_READERS,
    WORD_UNDRAWN_POINTS,
)
from .document_misc import field_switch_argument_matches


# ---------------------------------------------------------------------------
# Shared part selection
# ---------------------------------------------------------------------------


def selected_part_paths(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[str]:
    """Return effective header/footer paths selected by one shared contract."""
    return list(selected_part_sections(doc, params))


def selected_part_sections(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> dict[str, list[int]]:
    """Each selected effective header/footer path, with the selected sections showing it."""
    part_kind = norm_key(params["part_kind"])
    if part_kind not in {"header", "footer"}:
        return {}

    raw_reference_types = params.get(
        "reference_types",
        ["first", "even", "default"],
    )
    if not isinstance(raw_reference_types, Sequence) or isinstance(
        raw_reference_types,
        str,
    ):
        return {}
    reference_types = [
        word_reference_type_name(value) for value in raw_reference_types
    ]
    if not reference_types:
        return {}

    paths: dict[str, list[int]] = {}
    for section_index in word_select_section_indexes(doc, params):
        for reference_type in reference_types:
            path = section_part_path(
                doc,
                section_index,
                part_kind,
                reference_type,
            )
            if path and doc.has(path):
                showing = paths.setdefault(path, [])
                if section_index not in showing:
                    showing.append(section_index)
    return paths


PART_KINDS = ("header", "footer")
"""The two parts a page can carry above and below its body."""


_FIRST_PAGE_READER: ContextVar[str] = ContextVar("word_first_page_reader", default="word")
"""Whose reading of a section's first-page header and footer the part
selectors resolve under (:func:`holds_as_both_show_first_pages`)."""


def libreoffice_first_page_part_path(
    doc: OpenXmlPackage,
    section_index: int,
    part_kind: str,
) -> str:
    """The header or footer part LibreOffice shows on the first page of a section with a title page.

    A section's own first-page reference decides. Without one LibreOffice
    carries on what the section before shows on its first page: that
    section's first-page part when it has a title page itself, else its
    default part. Before the first section there is nothing, so the first
    page shows no part. Word instead inherits the nearest earlier
    first-page reference whether or not that section shows it
    (:func:`~.word_dom.word_section_reference_part_path`), so the two
    differ for a later section whose first page Word leaves blank or fills
    from a first-page part an earlier section never shows.
    """
    sections = word_sections(doc)
    index = section_index
    while 1 <= index <= len(sections):
        properties = sections[index - 1]["sectPr"]
        if index < section_index and not word_section_has_title_page(properties):
            return word_section_reference_part_path(doc, index, part_kind, "default")
        explicit = word_section_explicit_part_path(doc, properties, part_kind, "first")
        if explicit is not None:
            return explicit
        index -= 1
    return ""


def section_part_path(
    doc: OpenXmlPackage,
    section_index: int,
    part_kind: str,
    reference_type: object,
) -> str:
    """The header or footer part a section shows for one reference type.

    Word's resolution (:func:`~.word_dom.word_section_reference_part_path`),
    except that a first page under a title page is resolved as LibreOffice
    shows it (:func:`libreoffice_first_page_part_path`) while
    :func:`holds_as_both_show_first_pages` checks that reading.
    """
    sections = word_sections(doc)
    if (
        _FIRST_PAGE_READER.get() == "libreoffice"
        and word_reference_type_name(reference_type) == "first"
        and 1 <= section_index <= len(sections)
        and word_section_has_title_page(sections[section_index - 1]["sectPr"])
    ):
        return libreoffice_first_page_part_path(doc, section_index, part_kind)
    return word_section_reference_part_path(doc, section_index, part_kind, reference_type)


def first_page_readings_differ(doc: OpenXmlPackage) -> bool:
    """Whether Word and LibreOffice show some section's first page under different content.

    The two resolve the first page of a later section with a title page
    differently (:func:`libreoffice_first_page_part_path`); they disagree
    where the parts they land on show different content
    (:func:`part_shown_content`).
    """
    sections = word_sections(doc)
    for index in range(2, len(sections) + 1):
        if not word_section_has_title_page(sections[index - 1]["sectPr"]):
            continue
        for kind in PART_KINDS:
            word_path = word_section_reference_part_path(doc, index, kind, "first")
            libreoffice_path = libreoffice_first_page_part_path(doc, index, kind)
            if word_path != libreoffice_path and part_shown_content(doc, word_path) != part_shown_content(
                doc, libreoffice_path
            ):
                return True
    return False


def holds_as_both_show_first_pages(doc: OpenXmlPackage, check: Callable[[], bool]) -> bool:
    """Whether a check holds both as Word and as LibreOffice show the sections' first pages.

    Where the two show a first page under different headers or footers
    (:func:`first_page_readings_differ`) the check runs under each reading
    (:func:`section_part_path`) and passes only when both pass, so a page
    the applications head differently fails an assertion and its negation
    alike. A document where they agree is checked once.
    """
    if not check():
        return False
    if not first_page_readings_differ(doc):
        return True
    token = _FIRST_PAGE_READER.set("libreoffice")
    try:
        return check()
    finally:
        _FIRST_PAGE_READER.reset(token)


def part_selector_is_valid(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> bool:
    """Return whether the selectors a task states address real parts.

    A ``part_kind`` outside the two the format has is not a header the
    document happens to lack: it is a parameter the rule cannot read, and
    reporting "no such part" for it would answer a question nobody asked.
    The same holds for ``reference_types`` that lists no part type, and for
    a section selector that resolves to no section.
    """
    if "part_kind" in params and not stated_choice(
        params.get("part_kind"), PART_KINDS
    ):
        return False
    if "reference_types" in params and not string_list(params["reference_types"]):
        return False
    return not any(
        name in params
        for name in ("section_index", "section_indexes", "text")
    ) or bool(word_select_section_indexes(doc, params))


def part_section_properties(doc: OpenXmlPackage, path: str) -> list[ET.Element | None]:
    """The ``w:sectPr`` of every section whose pages show one header or footer part.

    A part no section shows is laid out on no page; its objects are then
    placed against every section's page, so one off every page is off.
    """
    sections = word_sections(doc)
    showing = [
        section["sectPr"]
        for index, section in enumerate(sections, start=1)
        if any(
            section_part_path(doc, index, kind, reference_type) == path
            for kind in PART_KINDS
            for reference_type in ("first", "even", "default")
        )
    ]
    return showing or [section["sectPr"] for section in sections]


def part_pages(doc: OpenXmlPackage, path: str) -> Callable[[], list[PageFrame]]:
    """The pages the sections showing one part lay out (:func:`part_section_properties`,
    :func:`section_page_frame`), read once and only when an object's place needs them."""
    return functools.cache(
        lambda: [page for page in map(section_page_frame, part_section_properties(doc, path)) if page is not None]
    )


# ---------------------------------------------------------------------------
# Objects drawn on the page
# ---------------------------------------------------------------------------


MIN_DRAWN_EMU = 36000
"""The least an object measures, in EMUs (a millimetre), to show what it
holds: a speck smaller than that each way is seen by no one, and letters
squeezed under a millimetre high -- a text watermark, WordArt -- are read by
no one."""

MIN_STROKE_EMU = 3175
"""The thinnest a picture or shape can be drawn and still be seen, in EMUs:
the quarter point Word's thinnest line is drawn in. A rule drawn as a thin
picture or rectangle across the header shows at that; a copy squeezed to a
sliver thinner than it shows nothing."""

EMUS_PER_CENTIMETER = 360000
"""The English Metric Units in one centimetre."""

VML_SHAPE_NAMES = frozenset(
    {"shape", "rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "image", "group"}
)
"""The VML elements that draw an object of their own on the page."""

IMAGE_PIXEL_BUDGET = 40_000_000
"""The most pixels a picture's image is decoded for to tell whether it is
wholly transparent; a larger one is taken as drawn."""


class PageFrame(NamedTuple):
    """The page one section lays out, in EMUs: its size and margins."""

    width: float
    height: float
    left: float
    right: float
    top: float
    bottom: float


def section_page_frame(properties: ET.Element | None) -> PageFrame | None:
    """The page ``properties`` (a ``w:sectPr``) lays out, or None when its size or margins cannot be read."""
    size = first_child(properties, "pgSz", ns=WORDPROCESSINGML_NS)
    margins = first_child(properties, "pgMar", ns=WORDPROCESSINGML_NS)
    values = [
        word_decimal_number_value(ns_attr(element, WORDPROCESSINGML_NS, name, ""))
        for element, name in (
            (size, "w"), (size, "h"), (margins, "left"), (margins, "right"), (margins, "top"), (margins, "bottom")
        )
    ]
    if None in values or values[0] <= 0 or values[1] <= 0:
        return None
    return PageFrame(*(abs(value) * EMUS_PER_TWIP for value in values))


DML_FRAME_ORIGINS: dict[str, Callable[[PageFrame], tuple[float, float]]] = {
    "page": lambda page: (0.0, 0.0),
    "margin": lambda page: (page.left, page.left),
    "leftMargin": lambda page: (0.0, 0.0),
    "rightMargin": lambda page: (page.width - page.right,) * 2,
}
"""Where each frame a ``wp:positionH`` offset is measured from starts across
the page; one placed by the text (the column, a character) or by the
binding (inside or outside margin) may start anywhere on it."""

DML_FRAME_ORIGINS_V: dict[str, Callable[[PageFrame], tuple[float, float]]] = {
    "page": lambda page: (0.0, 0.0),
    "margin": lambda page: (page.top, page.top),
    "topMargin": lambda page: (0.0, 0.0),
    "bottomMargin": lambda page: (page.height - page.bottom,) * 2,
}
""":data:`DML_FRAME_ORIGINS` down the page, for ``wp:positionV``; a paragraph
or line frame may start anywhere on it."""

VML_FRAME_ORIGINS = {
    "margin": lambda page: (page.left, page.left),
    "page": lambda page: (0.0, 0.0),
    "left-margin-area": lambda page: (0.0, 0.0),
    "right-margin-area": lambda page: (page.width - page.right,) * 2,
}
"""Where each ``mso-position-horizontal-relative`` frame starts across the page."""

VML_FRAME_ORIGINS_V = {
    "margin": lambda page: (page.top, page.top),
    "page": lambda page: (0.0, 0.0),
    "top-margin-area": lambda page: (0.0, 0.0),
    "bottom-margin-area": lambda page: (page.height - page.bottom,) * 2,
}
"""Where each ``mso-position-vertical-relative`` frame starts down the page."""


def turned_extents(width: float, height: float, degrees: float) -> tuple[float, float]:
    """The width and height of the box an object of this size sweeps turned by ``degrees``."""
    angle = math.radians(degrees)
    return (
        abs(width * math.cos(angle)) + abs(height * math.sin(angle)),
        abs(width * math.sin(angle)) + abs(height * math.cos(angle)),
    )


def lies_off_axis(
    start: float | None,
    origins: tuple[float, float],
    extent: float,
    turned: float,
    limit: float,
) -> bool:
    """Whether an object starting ``start`` into a frame whose origin lies within ``origins`` misses the page.

    The object turns about its centre, so it reaches from half the
    difference between ``turned`` (what it sweeps) and ``extent`` before
    its start; it misses the page when it ends before the near edge from
    the latest origin or starts past the far edge from the earliest.
    """
    if start is None:
        return False
    reach = start + (extent - turned) / 2
    return origins[0] + reach >= limit or origins[1] + reach + turned <= 0


def dml_frame_rotation(frame: ET.Element) -> float:
    """The angle, in degrees, an anchored drawing's own ``a:xfrm`` turns it by."""
    for transform in descendants(frame, "xfrm"):
        rotation = word_decimal_number_value(unqualified_attr(transform, "rot", "0"))
        return (rotation or 0) / 60000.0
    return 0.0


def dml_anchor_off_page(
    anchor: ET.Element,
    size: tuple[float, float],
    pages: Callable[[], Sequence[PageFrame]],
) -> bool:
    """Whether an anchored DrawingML object lies wholly off every page ``pages`` gives.

    Each axis is placed by an offset (``wp:posOffset``) from the frame
    ``relativeFrom`` names, or by ``wp:simplePos`` from the page; an
    aligned axis (``wp:align``) keeps the object on the page.
    """
    if unqualified_attr(anchor, "simplePos", "").strip() in {"1", "true"}:
        point = first_child(anchor, "simplePos", ns=WORDPROCESSING_DRAWING_NS)
        placements = [
            (word_decimal_number_value(unqualified_attr(point, axis, "")), {"page": DML_FRAME_ORIGINS["page"]}, "page")
            for axis in ("x", "y")
        ]
    else:
        placements = []
        for name, origins in (("positionH", DML_FRAME_ORIGINS), ("positionV", DML_FRAME_ORIGINS_V)):
            position = first_child(anchor, name, ns=WORDPROCESSING_DRAWING_NS)
            offset = first_child(position, "posOffset", ns=WORDPROCESSING_DRAWING_NS)
            value = word_decimal_number_value((offset.text or "") if offset is not None else None)
            placements.append((value, origins, unqualified_attr(position, "relativeFrom", "")))
    return placed_off_pages(placements, size, dml_frame_rotation(anchor), pages)


def placed_off_pages(
    placements: Sequence[tuple[float | None, Mapping[str, Callable[[PageFrame], tuple[float, float]]], str]],
    size: tuple[float, float],
    rotation: float,
    pages: Callable[[], Sequence[PageFrame]],
) -> bool:
    """Whether an object placed across and down by ``placements`` -- each an offset (None when
    aligned), the origins of the frames it may be measured from and the frame it is -- lies wholly
    off every page ``pages`` gives (:func:`lies_off_axis`), turned by ``rotation`` degrees."""
    if all(start is None for start, _origins, _frame in placements):
        return False
    laid_out = pages()
    if not laid_out:
        return False
    turned = turned_extents(*size, rotation)

    def off(page: PageFrame) -> bool:
        return any(
            lies_off_axis(start, origins[frame](page) if frame in origins else (0.0, limit), extent, swept, limit)
            for (start, origins, frame), extent, swept, limit in zip(
                placements, size, turned, (page.width, page.height)
            )
        )

    return all(off(page) for page in laid_out)


def vml_off_page(
    style: Mapping[str, str],
    size: tuple[float, float],
    rotation: float,
    pages: Callable[[], Sequence[PageFrame]],
) -> bool:
    """Whether a VML shape its CSS ``style`` places absolutely lies wholly off every page ``pages`` gives.

    Each axis is placed by ``margin-left``/``left`` (``margin-top``/``top``)
    from the frame ``mso-position-*-relative`` names, the text column or
    paragraph when it names none; ``mso-position-horizontal`` (vertical)
    other than ``absolute`` aligns it within that frame, which keeps it on
    the page, and so does a shape laid in the line of text. The shape turns
    by ``rotation`` degrees about its centre.
    """
    if style.get("position", "").lower() != "absolute":
        return False
    placements = []
    for axis, near, origins in (("horizontal", "left", VML_FRAME_ORIGINS), ("vertical", "top", VML_FRAME_ORIGINS_V)):
        if style.get(f"mso-position-{axis}", "absolute").lower() != "absolute":
            placements.append((None, origins, ""))
            continue
        offset = sum(
            word_css_length_cm(f"{name}:{style[name]}", name) or 0.0
            for name in (f"margin-{near}", near)
            if name in style
        ) * EMUS_PER_CENTIMETER
        placements.append((offset, origins, style.get(f"mso-position-{axis}-relative", "text").lower()))
    return placed_off_pages(placements, size, rotation, pages)


def too_thin(width: float, height: float, *, line: bool = False, lettering: bool = False) -> bool:
    """Whether an object of this size shows nothing.

    It does not when it is under :data:`MIN_DRAWN_EMU` both ways. A line or
    connector, drawn by its outline, shows by its length alone; letters
    have to be :data:`MIN_DRAWN_EMU` high to be read, and anything else as
    thick as :data:`MIN_STROKE_EMU`.
    """
    if max(width, height) < MIN_DRAWN_EMU:
        return True
    if line:
        return False
    return min(width, height) < (MIN_DRAWN_EMU if lettering else MIN_STROKE_EMU)


@functools.lru_cache(maxsize=64)
def image_wholly_transparent(data: bytes) -> bool:
    """Whether every pixel of an image is fully transparent, so drawing it shows nothing.

    Only an image with an alpha channel or a transparent colour can be; one
    that cannot be decoded, or is too large to (:data:`IMAGE_PIXEL_BUDGET`),
    is taken as drawn.
    """
    if PillowImage is None:
        return False
    try:
        with PillowImage.open(io.BytesIO(data)) as image:
            if image.width * image.height > IMAGE_PIXEL_BUDGET:
                return False
            if "A" not in image.getbands() and "transparency" not in image.info:
                return False
            return image.convert("RGBA").getchannel("A").getextrema()[1] == 0
    except (OSError, ValueError, SyntaxError, PillowImage.DecompressionBombError):
        return False


def image_element_paints(doc: OpenXmlPackage, path: str, element: ET.Element) -> bool:
    """Whether one ``a:blip`` or ``v:imagedata`` of a part draws a visible image.

    It draws one when it resolves to an image (:func:`~.word_dom.word_element_shows_image`)
    that is not wholly transparent (:func:`image_wholly_transparent`), and,
    for a blip, when no ``a:alphaModFix`` of 0 makes the whole picture
    transparent. A linked image is taken as drawn.
    """
    if not word_element_shows_image(doc, path, element):
        return False
    for modifier in element.iter(f"{{{DRAWINGML_NS}}}alphaModFix"):
        amount = dml_percentage_value(unqualified_attr(modifier, "amt", "100000"))
        if amount is not None and amount <= 0:
            return False
    rels = doc.rels(path)
    for name in ("embed", "link", "id"):
        rel = rels.get(ns_attr(element, REL_NS, name, ""))
        if rel is None or not rel["type"].endswith("/image"):
            continue
        if rel["mode"].lower() == "external" or not doc.has(rel["path"]):
            return True
        return not image_wholly_transparent(doc.read_bytes(rel["path"]))
    return True


def page_is_white(doc: OpenXmlPackage) -> bool:
    """Whether the page a document is shown on is white in Word and in LibreOffice alike
    (:func:`~.word_dom.word_page_color`): on a page coloured otherwise white letters and fills show."""
    return all(word_near_white(word_page_color(doc, reader)) for reader in WORD_TABLE_STYLE_READERS)


def backdrop_white(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element) -> bool:
    """Whether what shows behind a run's text is white: a white page (:func:`page_is_white`) with no
    highlight (:data:`~..rules_common.WORD_HIGHLIGHT_COLORS`) and no run or paragraph shading
    (:func:`~.word_dom.word_shading_shown_colors`) painting behind the run in anything but white or
    nearly. A highlight or shading whose colour cannot be told is taken as one the text shows on."""
    if not page_is_white(doc):
        return False
    sources = word_run_property_sources(doc, run, paragraph)
    highlight = word_resolved_element(sources, "highlight")
    if highlight is not None:
        painted = WORD_HIGHLIGHT_COLORS.get(ns_attr(highlight, WORDPROCESSINGML_NS, "val", "").strip())
        if painted is None or (painted and not word_near_white(painted)):
            return False
    for shading in (
        word_resolved_element(sources, "shd"),
        word_resolved_element(word_paragraph_property_sources(doc, paragraph), "shd"),
    ):
        colors = word_shading_shown_colors(doc, shading)
        if colors is None or not all(word_near_white(color) for color in colors):
            return False
    return True


def w14_paint_shows(effect: ET.Element | None, on_white: Callable[[], bool]) -> bool:
    """Whether a ``w14:textFill`` or ``w14:textOutline`` paints a run's letters.

    It paints none with no fill or a wholly transparent colour, nor in a
    solid colour that is white or nearly (:func:`~.word_dom.word_near_white`)
    where ``on_white`` tells the letters lie on white. A fill whose colour
    is not read here -- a theme colour, a gradient -- is taken as painting.
    """
    children = list(effect) if effect is not None else []
    paint = next((child for child in children if child.tag.startswith(f"{{{WORD_2010_NS}}}")), None)
    if paint is None or local_name(paint.tag) == "noFill":
        return False
    for alpha in paint.iter(f"{{{WORD_2010_NS}}}alpha"):
        transparency = word_decimal_number_value(ns_attr(alpha, WORD_2010_NS, "val", ""))
        if transparency is not None and transparency >= DRAWINGML_ALPHA_UNITS:
            return False
    color = first_child(paint, "srgbClr", ns=WORD_2010_NS) if local_name(paint.tag) == "solidFill" else None
    return not (color is not None and word_near_white(ns_attr(color, WORD_2010_NS, "val", "")) and on_white())


def run_text_painted(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element | None,
    *,
    on_page: bool = True,
) -> bool:
    """Whether a run's letters are painted in a colour that shows.

    They are filled with the run's ``w14:textFill``, else in the colour its
    text shows in Word and in LibreOffice alike (:func:`~.word_dom.word_run_shown_color`),
    and outlined with its ``w14:textOutline``. A fill of no fill or of a
    wholly transparent colour paints nothing (:func:`w14_paint_shows`), and
    nor does one white or nearly over a white backdrop (:func:`backdrop_white`)
    when the text lies ``on_page`` -- not in a table cell or a box whose
    fill is not read here, which may be dark behind white text.
    """
    properties = first_child(run, "rPr", ns=WORDPROCESSINGML_NS)
    fill = first_child(properties, "textFill", ns=WORD_2010_NS)

    def on_white() -> bool:
        return on_page and paragraph is not None and backdrop_white(doc, run, paragraph)

    if fill is None:
        filled = not (word_near_white(word_run_shown_color(doc, run, paragraph)) and on_white())
    else:
        filled = w14_paint_shows(fill, on_white)
    return filled or w14_paint_shows(first_child(properties, "textOutline", ns=WORD_2010_NS), on_white)


def run_drawn(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element | None,
    *,
    on_page: bool = True,
    warped: bool = False,
) -> bool:
    """Whether a run's text is drawn where it can be read: painted (:func:`run_text_painted`) and,
    unless a warp stretches its letters over their shape (``warped``), printed at least
    :data:`~.word_dom.WORD_UNDRAWN_POINTS` high. A run hidden with ``w:vanish`` is read by none of
    the text readers that ask this."""
    if not warped:
        size = word_run_size(doc, run, paragraph)
        if 0 <= size < WORD_UNDRAWN_POINTS:
            return False
    return run_text_painted(doc, run, paragraph, on_page=on_page)


def inside_table_cell(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether an element lies in a table cell, whose shading paints behind its text."""
    return inside_any(element, parents, {"tc"})


def inside_any(element: ET.Element, parents: Mapping[ET.Element, ET.Element], names: set[str]) -> bool:
    """Whether an element lies inside one whose local name is among ``names``."""
    ancestor = parents.get(element)
    while ancestor is not None and local_name(ancestor.tag) not in names:
        ancestor = parents.get(ancestor)
    return ancestor is not None


def part_run_drawn_test(
    doc: OpenXmlPackage,
    root: ET.Element | None,
    shared: Callable[[ET.Element, ET.Element | None], bool] | None = None,
) -> Callable[[ET.Element, ET.Element | None], bool]:
    """A test of whether a run of one header or footer part (``root``) draws letters a reader sees.

    The run has to pass :func:`~.word_dom.word_run_drawn_test` (``shared``,
    read once per document by a caller testing several parts) and be drawn
    as :func:`run_drawn` reads its own size and paint: at least two points
    high, painted, and not white on the white page -- in a table cell or a
    text box, whose background is not read here, its size and paint alone
    tell. It is what a seed guard's places mark undrawn
    (:data:`~..rules_common.TextSegments`) and what a page number's
    decoration is read from.
    """
    shared = shared or word_run_drawn_test(doc)
    parents = {child: parent for parent in root.iter() for child in parent} if root is not None else {}

    def drawn(run: ET.Element, paragraph: ET.Element | None) -> bool:
        on_page = paragraph is not None and not inside_any(paragraph, parents, {"tc", "txbxContent"})
        return shared(run, paragraph) and run_drawn(doc, run, paragraph, on_page=on_page)

    return drawn


def text_warped(element: ET.Element) -> bool:
    """Whether a shape in ``element`` warps its text over its shape: an ``a:prstTxWarp`` other than
    ``textNoShape``, which Word writes in every shape for no warp. Warped letters take the shape's
    size, as LibreOffice saves a text watermark with 1 pt letters stretched across the page."""
    return any(
        unqualified_attr(warp, "prst", "").strip() not in ("", "textNoShape")
        for body in word_effective_elements(element, {"bodyPr"})
        if (warp := first_child(body, "prstTxWarp", ns=DRAWINGML_NS)) is not None
    )


def text_box_paints(doc: OpenXmlPackage, element: ET.Element) -> bool:
    """Whether a text box in ``element`` shows text: a visible run (:func:`~.word_dom.word_element_text_run_groups`)
    of its content saying something, drawn (:func:`run_drawn`).

    This is asked once the box paints no fill or outline of its own, so
    its text lies on the page: letters white or nearly there are seen by
    no one, but in a table cell of the box only their size and paint tell.
    Letters a warp stretches over the shape (:func:`text_warped`) are as
    big as the shape whatever their size.
    """
    warped = text_warped(element)
    for content in word_effective_elements(element, {"txbxContent"}):
        parents = {child: parent for parent in content.iter() for child in parent}
        for group in word_element_text_run_groups(content, "", doc):
            for run, paragraph in group:
                if norm_key(word_element_display_text(run, doc)) and run_drawn(
                    doc, run, paragraph, on_page=not inside_table_cell(paragraph, parents), warped=warped
                ):
                    return True
    return False


def vml_layer_opacity(child: ET.Element | None) -> float | None:
    """The opacity a ``v:fill`` or ``v:stroke`` states (:func:`~.drawing_picture.vml_opacity`: a
    decimal, a percentage or the 16.16 fixed form); 1 when it states none, None when it cannot be
    read."""
    raw = unqualified_attr(child, "opacity")
    return 1.0 if raw is None or not raw.strip() else vml_opacity(raw)


def vml_paint_rgb(root: ET.Element | None, shape: ET.Element, layer: str) -> str:
    """The colour a VML shape paints its fill (``layer`` fill) or outline in, as six hex digits.

    The ``v:fill`` / ``v:stroke`` child's ``color`` states it, else the
    shape's ``fillcolor`` / ``strokecolor``, else its shapetype's, else
    VML's default: white for a fill, black for an outline. "" for a colour
    VML does not read (:func:`vml_color_rgb`).
    """
    attribute, child_name, default = (
        ("fillcolor", "fill", "white") if layer == "fill" else ("strokecolor", "stroke", "black")
    )
    stated = (
        unqualified_attr(first_child(shape, child_name, ns=VML_NS), "color")
        or unqualified_attr(shape, attribute)
        or unqualified_attr(vml_shape_type(root, shape), attribute)
    )
    return vml_color_rgb(stated or default)


def vml_paint_shows(doc: OpenXmlPackage, root: ET.Element | None, shape: ET.Element, layer: str) -> bool:
    """Whether a VML layer turned on shows: its opacity (:func:`vml_layer_opacity`) is not nothing,
    and a solid one is not painted white or nearly (:func:`vml_paint_rgb`,
    :func:`~.word_dom.word_near_white`) on a white page (:func:`page_is_white`). A gradient,
    pattern or picture fill is taken as showing."""
    child = first_child(shape, "fill" if layer == "fill" else "stroke", ns=VML_NS)
    opacity = vml_layer_opacity(child)
    if opacity is not None and opacity <= 0:
        return False
    if layer == "fill" and unqualified_attr(child, "type", "solid").strip().lower() not in ("", "solid"):
        return True
    return not (word_near_white(vml_paint_rgb(root, shape, layer)) and page_is_white(doc))


def vml_layer_paints(doc: OpenXmlPackage, root: ET.Element | None, shape: ET.Element, layer: str) -> bool:
    """Whether a VML shape paints its fill (``layer`` fill) or its outline where it can be seen:
    turned on as :func:`~.drawing_picture.vml_layer_shown` reads its switches, and showing
    (:func:`vml_paint_shows`)."""
    return vml_layer_shown(root, shape, layer) and vml_paint_shows(doc, root, shape, layer)


def vml_text_path_paints(doc: OpenXmlPackage, root: ET.Element | None, shape: ET.Element) -> bool:
    """Whether a VML text-path shape paints its letters: with its fill or its outline.

    The fill is on unless the shape, else its shapetype, turns ``filled``
    off or a ``v:fill`` child is off, and shows unless it is wholly
    transparent or white or nearly on a white page (:func:`vml_paint_shows`)
    -- VML's default fill is white, so letters written with no fill colour
    are white; the outline as :func:`vml_layer_paints` reads it. A text path
    is an open path, so the fill is not read as a shape's.
    """
    filled = unqualified_attr(shape, "filled")
    if filled is None:
        filled = unqualified_attr(vml_shape_type(root, shape), "filled")
    fill = first_child(shape, "fill", ns=VML_NS)
    fill_on = vml_switch_on(filled) and (fill is None or vml_switch_on(unqualified_attr(fill, "on")))
    return (fill_on and vml_paint_shows(doc, root, shape, "fill")) or vml_layer_paints(doc, root, shape, "outline")


def vml_paints(doc: OpenXmlPackage, path: str, shape: ET.Element) -> bool:
    """Whether a VML shape (or a group, by any member) paints something.

    A picture paints its image (:func:`image_element_paints`), a text-path
    watermark its letters (:func:`vml_text_path_paints`), any other shape
    its fill or outline (:func:`vml_layer_paints`), and failing those the
    text of its text box (:func:`text_box_paints`).
    """
    if local_name(shape.tag) == "group":
        return any(vml_paints(doc, path, child) for child in vml_group_members(shape))
    if any(image_element_paints(doc, path, image) for image in child_images(shape)):
        return True
    root = doc.xml(path)
    text_path = first_child(shape, "textpath", ns=VML_NS)
    if text_path is not None and unqualified_attr(text_path, "string", "").strip():
        return vml_text_path_paints(doc, root, shape)
    if local_name(shape.tag) != "image" and (
        vml_layer_paints(doc, root, shape, "fill") or vml_layer_paints(doc, root, shape, "outline")
    ):
        return True
    return text_box_paints(doc, shape)


def vml_group_members(group: ET.Element) -> list[ET.Element]:
    """The VML shapes a ``v:group`` holds at its top level."""
    return [
        child
        for child in group
        if child.tag.startswith(f"{{{VML_NS}}}") and local_name(child.tag) in VML_SHAPE_NAMES
    ]


def child_images(shape: ET.Element) -> list[ET.Element]:
    """The ``v:imagedata`` and ``a:blip`` a shape draws itself, not those of its text box's content."""
    parents = {child: parent for parent in shape.iter() for child in parent}
    images = []
    for element in word_effective_elements(shape, {"imagedata", "blip"}):
        ancestor = parents.get(element)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is None:
            images.append(element)
    return images


def dml_layer_paint(
    doc: OpenXmlPackage,
    frame: ET.Element,
    shape: WordDrawnShape,
    layer: str,
) -> tuple[ET.Element | None, ET.Element | None]:
    """The paint a DrawingML shape fills (``layer`` fill) or outlines with, and the style reference it
    came through: the fill :func:`~.drawing_picture.dml_fill_paint` gives, or the outline's own
    fill, else the theme line its ``lnRef`` points at."""
    theme = word_document_theme(doc)
    if layer == "fill":
        return dml_fill_paint(shape, theme, {child: parent for parent in frame.iter() for child in parent})
    fill = first_fill(first_child(shape.properties, "ln", ns=DRAWINGML_NS), WORD_DML_LINE_FILLS)
    if fill is not None:
        return fill, None
    index, reference = style_reference(shape.element, "lnRef")
    if index == 0:
        return None, None
    theme_fill = first_fill(theme_format_entry(theme, "lnStyleLst", index), WORD_DML_LINE_FILLS)
    return (theme_fill if theme_fill is not None else reference), reference


def dml_paint_white(doc: OpenXmlPackage, paint: ET.Element | None, reference: ET.Element | None) -> bool:
    """Whether a DrawingML paint shows one colour all over (:func:`~.drawing_picture.solid_paint_colors`)
    that is white or nearly (:func:`~.word_dom.word_near_white`)."""
    colors = solid_paint_colors(paint, word_document_theme(doc), reference)
    return bool(colors) and word_near_white(colors[0][0])


def dml_layer_paints(doc: OpenXmlPackage, frame: ET.Element, shape: WordDrawnShape, layer: str) -> bool:
    """Whether a DrawingML shape paints its fill or outline where it can be seen: as the Word drawing
    rules read the layer (:func:`~.drawing_picture.shape_layer_shown`), and not white or nearly
    (:func:`dml_paint_white`) on a white page (:func:`page_is_white`)."""
    if not shape_layer_shown(doc, frame, shape, layer):
        return False
    return not (dml_paint_white(doc, *dml_layer_paint(doc, frame, shape, layer)) and page_is_white(doc))


def dml_frame_paints(doc: OpenXmlPackage, path: str, frame: ET.Element) -> bool:
    """Whether a DrawingML ``wp:inline`` or ``wp:anchor`` paints something.

    A picture paints its image (:func:`image_element_paints`) or its
    outline, a shape its fill or outline (:func:`dml_layer_paints`), a text
    box its text (:func:`text_box_paints`); a chart, SmartArt graphic,
    embedded object or ink paints what it holds. A drawing holding none of
    these -- an empty frame, a rectangle with no fill and no outline or
    painted white on the white page -- paints nothing.
    """
    if frame_painted_layers(doc, path, frame):
        return True
    if text_box_paints(doc, frame):
        return True
    return bool(word_effective_elements(frame, {"chart", "relIds", "OLEObj", "contentPart"}))


def frame_painted_layers(doc: OpenXmlPackage, path: str, frame: ET.Element) -> bool:
    """Whether a DrawingML frame paints an image, or a fill or outline of a shape, anywhere in it --
    what it paints besides the letters of its text boxes."""
    for picture in word_drawing_picture_elements(frame):
        if any(image_element_paints(doc, path, blip) for blip in word_effective_elements(picture, {"blip"})):
            return True
    for shape in drawn_shapes(frame):
        if shape.vml:
            if vml_paints(doc, path, shape.element):
                return True
            continue
        layers = ("outline",) if local_name(shape.element.tag) == "pic" else ("fill", "outline")
        if any(dml_layer_paints(doc, frame, shape, layer) for layer in layers):
            return True
    return False


def dml_frame_line_like(frame: ET.Element) -> bool:
    """Whether a DrawingML drawing is drawn as lines only -- lines, connectors,
    open paths -- which show by their length."""
    shapes = drawn_shapes(frame)
    return bool(shapes) and not word_drawing_picture_elements(frame) and all(
        shape_is_open_path(shape) for shape in shapes
    )


DML_FRAME_TAGS = frozenset(f"{{{WORDPROCESSING_DRAWING_NS}}}{name}" for name in ("inline", "anchor"))
"""The two frames a ``w:drawing`` places its graphic in: in the line of text, or anchored."""


def object_frames(element: ET.Element) -> list[ET.Element]:
    """The frames one ``w:drawing``, ``w:pict`` or ``w:object`` draws: its ``wp:inline`` or
    ``wp:anchor``, or the VML shapes it holds at its top level."""
    if element.tag == f"{{{WORDPROCESSINGML_NS}}}drawing":
        return [child for child in element if child.tag in DML_FRAME_TAGS]
    return [
        child
        for child in element
        if child.tag.startswith(f"{{{VML_NS}}}") and local_name(child.tag) in VML_SHAPE_NAMES
    ]


def frame_placed(frame: ET.Element, pages: Callable[[], Sequence[PageFrame]], *, lettering: bool = False) -> bool:
    """Whether a frame (:func:`object_frames`) is placed where it can be seen on the pages ``pages`` gives.

    A DrawingML frame is not when ``wp:docPr/@hidden`` hides it, when its
    ``wp:extent`` is too small to show anything (:func:`too_thin`, as
    letters when ``lettering`` says it shows letters alone), or when it is
    anchored wholly off the page (:func:`dml_anchor_off_page`). A VML shape
    is not when its style hides it (:func:`vml_placed`); Word's horizontal
    line spans the text column (:func:`horizontal_rule_width_cm`).
    """
    if frame.tag in DML_FRAME_TAGS:
        properties = first_child(frame, "docPr", ns=WORDPROCESSING_DRAWING_NS)
        if unqualified_attr(properties, "hidden", "").strip().lower() in {"1", "true"}:
            return False
        extent = first_child(frame, "extent", ns=WORDPROCESSING_DRAWING_NS)
        size = tuple(word_decimal_number_value(unqualified_attr(extent, name, "")) for name in ("cx", "cy"))
        if None in size:
            return True
        return not too_thin(*size, line=dml_frame_line_like(frame), lettering=lettering) and not (
            local_name(frame.tag) == "anchor" and dml_anchor_off_page(frame, size, pages)
        )
    raw_style = unqualified_attr(frame, "style", "")
    style = vml_style_properties(raw_style)
    width, height = (word_css_length_cm(raw_style, name) for name in ("width", "height"))
    if width is not None and width <= 0 and vml_switch_on(ns_attr(frame, OFFICE_NS, "hr"), False):
        width = horizontal_rule_width_cm(pages)
    size = None if width is None or height is None else (width * EMUS_PER_CENTIMETER, height * EMUS_PER_CENTIMETER)
    return vml_placed(frame, style, size, vml_rotation_degrees(raw_style), pages)


def horizontal_rule_width_cm(pages: Callable[[], Sequence[PageFrame]]) -> float | None:
    """How wide Word's horizontal line (a VML shape with ``o:hr`` on, written ``width:0``) is drawn,
    in centimetres: across the text column of the narrowest page ``pages`` gives, as Word and
    LibreOffice both draw it; None when no page can be read."""
    columns = [page.width - page.left - page.right for page in pages()]
    return max(min(columns), 0.0) / EMUS_PER_CENTIMETER if columns else None


def vml_placed(
    shape: ET.Element,
    style: Mapping[str, str],
    size: tuple[float, float] | None,
    rotation: float,
    pages: Callable[[], Sequence[PageFrame]],
) -> bool:
    """Whether a VML shape its CSS ``style`` places is placed where it can be seen.

    It is not when the style hides it (``visibility:hidden``,
    ``display:none``), when the width and height it is drawn at (``size``,
    in EMUs; None when unread) are too small (a ``v:line`` by its length, a
    text path as letters), or when it is placed wholly off the page
    (:func:`vml_off_page`).
    """
    if vml_style_hides(style):
        return False
    if size is None:
        return True
    lettering = any(unqualified_attr(text_path, "string", "").strip() for text_path in descendants(shape, "textpath"))
    return not too_thin(*size, line=local_name(shape.tag) == "line", lettering=lettering) and not vml_off_page(
        style, size, rotation, pages
    )


def vml_style_hides(style: Mapping[str, str]) -> bool:
    """Whether a VML CSS style hides its shape (``visibility:hidden``, ``display:none``)."""
    return style.get("visibility", "").lower() == "hidden" or style.get("display", "").lower() == "none"


def vml_numbers(value: str, default: str) -> list[float | None]:
    """The two numbers of a VML pair (``coordorigin``, ``coordsize``), ``default`` when unstated."""
    return [vml_coordinate(item) for item in ((value or default).split(",") + default.split(","))[:2]]


def vml_group_placement(
    shape: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
) -> tuple[dict[str, str], tuple[float, float] | None] | None:
    """Where a VML shape inside ``v:group`` elements is drawn: a style placing it on the page, and its size in EMUs.

    A member's ``left``, ``top``, ``width`` and ``height`` are numbers in
    its group's coordinate space (``coordorigin`` and ``coordsize``, 0,0 and
    1000,1000 when unstated), which the group's own box spans: a nested
    group's in its parent's space, the outermost group's in CSS lengths. So
    the member is carried out to the outermost group, whose style it takes
    with that group's offset moved to its own; a group a style hides hides
    its members. None for a shape in no group; a length that cannot be read
    leaves the member aligned where its group is, and its size None.
    """
    group = word_effective_parent(shape, parents)
    if group is None or group.tag != f"{{{VML_NS}}}group":
        return None
    style = vml_style_properties(unqualified_attr(shape, "style", ""))
    names = ("left", "top", "width", "height")
    box = [vml_coordinate(style.get(name, "0" if index < 2 else "")) for index, name in enumerate(names)]
    hidden = vml_style_hides(style)
    while True:
        style = vml_style_properties(unqualified_attr(group, "style", ""))
        hidden = hidden or vml_style_hides(style)
        outer = word_effective_parent(group, parents)
        nested = outer is not None and outer.tag == f"{{{VML_NS}}}group"
        if nested:
            frame = [vml_coordinate(style.get(name, "0" if index < 2 else "")) for index, name in enumerate(names)]
        else:
            raw = unqualified_attr(group, "style", "")
            lengths = [word_css_length_cm(raw, name) for name in ("width", "height")]
            frame = [0.0, 0.0] + [None if length is None else length * EMUS_PER_CENTIMETER for length in lengths]
        origin = vml_numbers(unqualified_attr(group, "coordorigin", ""), "0,0")
        span = vml_numbers(unqualified_attr(group, "coordsize", ""), "1000,1000")
        for axis in (0, 1):
            scale = frame[axis + 2] / span[axis] if frame[axis + 2] is not None and span[axis] else None
            known = None not in (scale, box[axis], frame[axis], origin[axis])
            box[axis] = frame[axis] + (box[axis] - origin[axis]) * scale if known else None
            box[axis + 2] = box[axis + 2] * scale if scale is not None and box[axis + 2] is not None else None
        if not nested:
            break
        group = outer
    placed = dict(style)
    if hidden:
        placed["visibility"] = "hidden"
    for axis, near, direction in ((0, "left", "horizontal"), (1, "top", "vertical")):
        if box[axis] is None:
            placed[f"mso-position-{direction}"] = "center"
            continue
        offset = sum(
            word_css_length_cm(f"{name}:{placed[name]}", name) or 0.0
            for name in (f"margin-{near}", near)
            if name in placed
        )
        placed.pop(near, None)
        placed[f"margin-{near}"] = f"{offset + box[axis] / EMUS_PER_CENTIMETER:.6f}cm"
    size = None if box[2] is None or box[3] is None else (abs(box[2]), abs(box[3]))
    return placed, size


def frame_paints(doc: OpenXmlPackage, path: str, frame: ET.Element) -> bool:
    """Whether a frame (:func:`object_frames`) paints something (:func:`dml_frame_paints`, :func:`vml_paints`)."""
    return dml_frame_paints(doc, path, frame) if frame.tag in DML_FRAME_TAGS else vml_paints(doc, path, frame)


def frame_shown(
    doc: OpenXmlPackage,
    path: str,
    frame: ET.Element,
    pages: Callable[[], Sequence[PageFrame]],
    parents: Mapping[ET.Element, ET.Element] | None = None,
) -> bool:
    """Whether a frame is drawn on the pages ``pages`` gives: painting something (:func:`frame_paints`)
    and placed where it can be seen (:func:`frame_placed`).

    A DrawingML frame painting nothing but the letters of its text boxes --
    WordArt, a text box with no fill or outline -- shows only where they are
    tall enough to read, while a rule drawn as a thin filled bar shows at a
    hairline. A VML shape in a ``v:group`` (found through ``parents``) is
    placed as its group carries it (:func:`vml_group_placement`).
    """
    if frame.tag in DML_FRAME_TAGS:
        if frame_painted_layers(doc, path, frame):
            lettering = False
        elif text_box_paints(doc, frame):
            lettering = True
        elif word_effective_elements(frame, {"chart", "relIds", "OLEObj", "contentPart"}):
            lettering = False
        else:
            return False
        return frame_placed(frame, pages, lettering=lettering)
    if not vml_paints(doc, path, frame):
        return False
    grouped = vml_group_placement(frame, parents) if parents is not None else None
    if grouped is not None:
        style, size = grouped
        return vml_placed(frame, style, size, vml_rotation_degrees(unqualified_attr(frame, "style", "")), pages)
    return frame_placed(frame, pages)


def object_shown(doc: OpenXmlPackage, path: str, element: ET.Element, pages: Callable[[], Sequence[PageFrame]]) -> bool:
    """Whether one ``w:drawing``, ``w:pict`` or ``w:object`` of a part is drawn on its pages (:func:`frame_shown`)."""
    return any(frame_shown(doc, path, frame, pages) for frame in object_frames(element))


def part_objects(doc: OpenXmlPackage, path: str) -> list[ET.Element]:
    """The pictures, shapes, text boxes and embedded objects of one part, as
    its runs hold them in the markup Word shows."""
    return [
        element
        for element in word_effective_elements(doc.xml(path), SHOWN_PART_OBJECTS)
        if element.tag in SHOWN_PART_OBJECT_TAGS
    ]


def part_shows_picture(doc: OpenXmlPackage, path: str) -> bool:
    """Whether a header or footer part shows a picture on its pages.

    A picture is an ``a:blip`` or ``v:imagedata`` drawing a visible image
    (:func:`image_element_paints`) in an object placed where it can be seen
    (:func:`frame_placed`). A picture of a wholly transparent image, or one
    hidden, too small to see or off the page, shows none, and nor does an
    image relationship nothing in the part refers to.
    """
    pages = part_pages(doc, path)
    return any(
        frame_placed(frame, pages)
        and any(
            image_element_paints(doc, path, image) for image in word_effective_elements(frame, {"blip", "imagedata"})
        )
        for element in part_objects(doc, path)
        for frame in object_frames(element)
    )


# ---------------------------------------------------------------------------
# Part state and content
# ---------------------------------------------------------------------------


SHOWN_PART_OBJECTS = {"drawing", "pict", "object"}
"""The run content that draws a picture, shape, text box or embedded object."""

SHOWN_PART_OBJECT_TAGS = frozenset(f"{{{WORDPROCESSINGML_NS}}}{name}" for name in SHOWN_PART_OBJECTS)
""":data:`SHOWN_PART_OBJECTS` as the WordprocessingML elements they are."""

FIELDS_PRINTING_NOTHING = frozenset(
    {"XE", "TC", "TA", "RD", "SET", "ASK", "ADVANCE", "NEXT", "NEXTIF", "SKIPIF", "PRIVATE", "ADDIN"}
)
"""Fields that print no result of their own: index, contents and authority
entries, a referenced document, a bookmark set or asked for, a nudge to the
text after it, mail-merge record steps, and data kept for a converter or an
add-in."""


def field_prints_text(instruction: str) -> bool:
    """Whether a field prints a result on the page.

    Every field but those in :data:`FIELDS_PRINTING_NOTHING` does, whether
    or not its result is stored: Word and LibreOffice compute a PAGE field
    python-docx code writes with no result (an empty ``w:fldSimple``, or a
    ``w:fldChar`` begin and end around the instruction) and print the page
    number, as they print a stored one.
    """
    name = word_field_name(instruction)
    return bool(name) and name not in FIELDS_PRINTING_NOTHING


def paragraph_field_codes(
    paragraph: ET.Element,
    doc: OpenXmlPackage | None = None,
    *,
    disputed: bool = True,
) -> list[str]:
    """The field instructions of one paragraph's own content.

    A text box anchored in the paragraph holds paragraphs of its own, and
    the fields in it are theirs, so the instructions are read
    (:func:`~.word_dom.word_element_field_code_list`, which leaves out a
    field hidden with ``w:vanish``, through the styles with ``doc``) from a
    copy of the paragraph with its text boxes taken out. Without
    ``disputed`` a field Word and LibreOffice do not both print is left out
    too, for a rule asking that it be there.
    """
    own = copy.deepcopy(paragraph)
    for parent in list(own.iter()):
        for child in list(parent):
            if local_name(child.tag) == "txbxContent":
                parent.remove(child)
    return word_element_field_code_list(own, doc, disputed=disputed)


def text_outside_field_results(root: ET.Element | None, doc: OpenXmlPackage, *, nested_paragraphs: bool = True) -> str:
    """The visible text below ``root`` (:func:`~.word_dom.word_shown_text_pieces`) outside the results of its fields.

    A field's result is the field's to show: a field both applications
    print shows it, and one they hide shows none of the text it caches, so
    a field is read by its instruction (:func:`field_prints_text`) and not
    by its cached text. Without ``nested_paragraphs`` a text box's
    paragraphs are left out.
    """
    results = {id(element) for _code, elements in word_field_result_elements(root) for element in elements}
    return "".join(
        piece
        for element, piece in word_shown_text_pieces(root, doc, nested_paragraphs=nested_paragraphs)
        if id(element) not in results
    )


def paragraph_shows_text(doc: OpenXmlPackage, paragraph: ET.Element, *, disputed: bool = True) -> bool:
    """Whether one paragraph shows text of its own: visible text outside field
    results (:func:`text_outside_field_results`), or a field that prints a
    result (:func:`field_prints_text`) in its own content
    (:func:`paragraph_field_codes`). A field Word and LibreOffice do not both
    print counts unless ``disputed`` is false."""
    return bool(norm_key(text_outside_field_results(paragraph, doc, nested_paragraphs=False))) or any(
        field_prints_text(code) for code in paragraph_field_codes(paragraph, doc, disputed=disputed)
    )


def part_shows_text(doc: OpenXmlPackage, path: str, *, disputed: bool = True) -> bool:
    """Whether a header or footer part shows text: visible text outside field
    results (:func:`text_outside_field_results`), or a field that prints a
    result (:func:`field_prints_text`).

    A field hidden with ``w:vanish`` so that neither Word nor LibreOffice
    prints it shows nothing, not even the result it caches
    (:func:`~.word_dom.word_field_hidden`), so a footer holding only a
    hidden PAGE field shows no text. A field only one of them prints
    (:func:`~.word_dom.word_field_shown`) counts unless ``disputed`` is
    false: a part asked to show text leaves it out, a part asked to show
    none counts it, so it fails both.
    """
    root = doc.xml(path)
    return bool(norm_key(text_outside_field_results(root, doc))) or any(
        field_prints_text(code) for code in word_element_field_code_list(root, doc, disputed=disputed)
    )


def part_shows_content(doc: OpenXmlPackage, path: str, *, disputed: bool = True) -> bool:
    """Return whether a header or footer part shows anything on the page.

    A part shows its text -- visible text and the result of a field it
    holds (:func:`part_shows_text`) -- and any picture, shape or embedded
    object in a run that is drawn on its pages (:func:`object_shown`). A
    part holding only empty paragraphs -- what clearing the header text, or
    Word's Remove Header, leaves -- shows nothing, so the page has no header
    there, and nor does one holding only a drawing nobody sees. ``disputed``
    is :func:`part_shows_text`'s.
    """
    root = doc.xml(path)
    if root is None:
        return False
    if part_shows_text(doc, path, disputed=disputed):
        return True
    objects = part_objects(doc, path)
    if not objects:
        return False
    pages = part_pages(doc, path)
    return any(object_shown(doc, path, element, pages) for element in objects)


def part_shown_content(doc: OpenXmlPackage, path: str) -> tuple[object, ...]:
    """What one header or footer part shows, comparable between two parts.

    That is its visible text outside field results, the instructions of its
    fields that print a result (:func:`field_prints_text`; an index entry
    or a bookmark set prints nothing), and each picture, shape or embedded
    object it draws on its pages (:func:`object_shown`): the images by their
    bytes and a text watermark by its string. A field's cached result is
    left out because each copy of a part caches its own (one copy's PAGE
    says 1, another's 2) while the pages print the same field. A part that
    shows nothing (:func:`part_shows_content`), or no part at all, is ``()``.
    """
    root = doc.xml(path) if path and doc.has(path) else None
    if root is None or not part_shows_content(doc, path):
        return ()
    text = norm_key(text_outside_field_results(root, doc))
    codes = tuple(norm_key(code) for code in word_part_field_code_list(doc, path) if field_prints_text(code))
    rels = doc.rels(path)
    pages = part_pages(doc, path)
    objects = []
    for element in part_objects(doc, path):
        if not object_shown(doc, path, element, pages):
            continue
        images = []
        for picture in word_effective_elements(element, {"blip", "imagedata"}):
            for name in ("embed", "link", "id"):
                rel = rels.get(ns_attr(picture, REL_NS, name, ""))
                if rel is not None:
                    target = rel.get("path", "")
                    images.append(
                        hashlib.sha256(doc.read_bytes(target)).hexdigest()
                        if target and doc.has(target)
                        else target
                    )
        strings = tuple(unqualified_attr(textpath, "string", "") for textpath in descendants(element, "textpath"))
        objects.append((local_name(element.tag), tuple(images), strings))
    return (text, codes, tuple(objects))


PartReading = Callable[[OpenXmlPackage, str], object]
"""How a rule reads one header or footer part of a package: its verdict on that part alone."""


def distinct_shown_parts(doc: OpenXmlPackage, paths: Sequence[str], reading: PartReading) -> list[str]:
    """The parts among ``paths`` that show something, one for each content they show and each way the rule reads it.

    Word files a header once and lets every section that does not state its
    own show it, while LibreOffice saves a copy for every section and page
    type showing it. Copies showing the same content (:func:`part_shown_content`)
    that the rule reads alike (``reading``) are one part, so counting what
    the selected parts hold over them counts the same before and after such
    a save. A copy the rule reads otherwise -- the footer again on the even
    pages, centred in 1 pt white type, while the odd pages keep it as it
    was -- heads other pages than the original does, and is a part of its own.
    """
    seen: set[tuple[object, ...]] = set()
    distinct: list[str] = []
    for path in paths:
        content = part_shown_content(doc, path)
        if not content:
            continue
        key = (content, reading(doc, path))
        if key not in seen:
            seen.add(key)
            distinct.append(path)
    return distinct


def part_paragraphs(doc: OpenXmlPackage, path: str) -> list[ET.Element]:
    """Every paragraph of one part, a text box's included, read once from the markup Word shows."""
    paragraph_tag = f"{{{WORDPROCESSINGML_NS}}}p"
    return [paragraph for paragraph in word_effective_elements(doc.xml(path), {"p"}) if paragraph.tag == paragraph_tag]


def selected_parts_phrase_outgrows_seed(
    doc: OpenXmlPackage,
    selection: Callable[[OpenXmlPackage], Sequence[str]],
    reading: PartReading,
    phrase: object,
) -> bool:
    """Whether the header or footer parts a rule selects show ``phrase`` in more places than the seed's did.

    A copy of the phrase the submission adds -- in white 1 pt type beside
    the visible line, or in a part of its own heading the even pages,
    formatted as the task asks -- would answer in place of the visible
    line; and the original made to stop saying it while looking the same, a
    letter swapped for a look-alike or a 1 pt or white letter slipped into
    it, would leave the copy the only one. So the paragraphs of the parts
    ``selection`` gives a package, each content counted once as the rule
    reads it (:func:`distinct_shown_parts`), are compared with the seed's by
    :func:`~..rules_common.phrase_places_outgrow_seed`, each read as its
    pieces with whether they are drawn (:func:`part_run_drawn_test`).
    """

    def texts(package: OpenXmlPackage) -> list[TextSegments]:
        places = []
        shared = word_run_drawn_test(package)
        for path in distinct_shown_parts(package, selection(package), reading):
            drawn = part_run_drawn_test(package, package.xml(path), shared)
            places.extend(
                word_unlisted_text_places(paragraph, set(), package, drawn, whole=True)[0]
                for paragraph in part_paragraphs(package, path)
            )
        return places

    return phrase_places_outgrow_seed(doc, phrase, texts)


def selected_parts_objects_outgrow_seed(
    doc: OpenXmlPackage,
    selection: Callable[[OpenXmlPackage], Sequence[str]],
    reading: PartReading,
    objects: Callable[[OpenXmlPackage, str], Iterable[SeenObject]],
) -> bool:
    """Whether the header or footer parts a rule selects hold more of the objects it reads than the seed's did.

    ``objects`` gives what one part holds that the rule could read -- each
    with level 1 when the rule reads it, 0 when it does not (hidden,
    painting nothing, no longer of the kind) -- over the parts ``selection``
    gives, each content counted once as the rule reads it
    (:func:`distinct_shown_parts`). An object the submission adds beside one
    the seed had -- a second watermark carrying the asked text, a drawing of
    the asked size -- would answer for the unchanged original, so where the
    parts hold more than the seed's did, the original disabled but kept
    counted (:func:`~..rules_common.objects_outgrow_seed`), the rule answers
    neither way.
    """
    return objects_outgrow_seed(
        doc,
        lambda package: [
            seen
            for path in distinct_shown_parts(package, selection(package), reading)
            for seen in objects(package, path)
        ],
        closest=False,
    )


def frame_identity(doc: OpenXmlPackage, path: str, frame: ET.Element) -> tuple[str, str | None]:
    """What one frame (:func:`object_frames`), or one object of its group (:func:`frame_leaves`),
    says and draws, for telling it is a seed object kept.

    The text is a VML text path's string and a text box's text; the media
    the digests of what the images it refers to draw (:func:`~.ooxml.image_digest`,
    so an image saved again with other bytes is the same), None when it
    draws none.
    """
    strings = [unqualified_attr(text_path, "string", "") for text_path in descendants(frame, "textpath")]
    boxes = [word_element_display_text(content, doc) for content in word_effective_elements(frame, {"txbxContent"})]
    text = " ".join(strings + boxes)
    rels = doc.rels(path)
    digests = []
    for image in word_effective_elements(frame, {"blip", "imagedata"}):
        for name in ("embed", "link", "id"):
            rel = rels.get(ns_attr(image, REL_NS, name, ""))
            if rel is not None:
                target = rel.get("path", "")
                digests.append(image_digest(doc.read_bytes(target)) if target and doc.has(target) else target)
    return text, " ".join(sorted(digests)) or None


def word_header_footer_part_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check effective-part presence, emptiness, and picture content.

    A part is present when it shows something (:func:`part_shows_content`);
    one stored with nothing to show is no header or footer at all. A part is
    empty when it shows no text (:func:`part_shows_text`), so a footer
    holding only a PAGE field is not empty, its result stored or not; a
    field Word and LibreOffice do not both print shows nothing to
    ``expected_present`` or ``expected_empty`` false, and something to their
    negations, so it fails both. It
    contains a picture when it shows one on its pages
    (:func:`part_shows_picture`): a hidden or wholly transparent picture is
    none, so it answers ``contains_picture`` true for nothing. A positive
    expectation (``expected_empty`` false, ``contains_picture`` true) holds
    when some selected part meets it, but a must-not one (``expected_empty``
    true, ``contains_picture`` false) has to hold for every selected part, so
    one empty or picture-free part cannot pass it while another part still
    carries text or a picture. Sections showing no such part at all satisfy
    a must-not expectation, since their pages show no text or picture there;
    a selector that resolves to no section satisfies nothing.
    """
    params = rule.params
    if not part_selector_is_valid(doc, params):
        return False
    paths = selected_part_paths(doc, params)

    if "expected_present" in params:
        # A field only one application prints shows nothing to a "present"
        # and something to an "absent", so it fails both.
        paths = [path for path in paths if part_shows_content(doc, path, disputed=not params["expected_present"])]
        present = bool(paths)
        if present != params["expected_present"]:
            return False
        if not present:
            return True

    if not paths:
        # The selected sections show no such part, so their pages carry no
        # text or picture there: a must-not expectation holds, a positive
        # one cannot. A document with no section selects nothing at all.
        if not word_select_section_indexes(doc, params):
            return False
        stated = [name for name in ("expected_empty", "contains_picture") if name in params]
        return bool(stated) and params.get("expected_empty", True) is True and params.get(
            "contains_picture", False
        ) is False

    def part_ok(path: str) -> bool:
        if "expected_empty" in params and (
            not part_shows_text(doc, path, disputed=params["expected_empty"] is True)
        ) != params["expected_empty"]:
            return False
        if "contains_picture" in params and (
            part_shows_picture(doc, path) != params["contains_picture"]
        ):
            return False
        return True

    must_not = params.get("expected_empty") is True or params.get("contains_picture") is False
    quantifier = all if must_not else any
    return quantifier(part_ok(path) for path in paths)


def typography_folded(text: str) -> str:
    """Text with its typography folded as :func:`~.ooxml.normalize_text` folds it, whitespace kept.

    Characters that draw nothing -- format characters and the other
    default-ignorable marks (:data:`~.ooxml.DEFAULT_IGNORABLE_MARKS`), such as
    the emoji presentation selector an emoji panel types after a symbol --
    are dropped, typographic quotes, dashes, ellipses and fractions read as
    the characters typed for them (:data:`~.ooxml.TYPOGRAPHIC_FORMS`), and
    the text is composed (NFC). The whitespace stays, because whether it
    counts is the rule's own option.
    """
    visible = DEFAULT_IGNORABLE_MARKS.sub("", "".join(char for char in text if unicodedata.category(char) != "Cf"))
    return unicodedata.normalize("NFC", visible.translate(TYPOGRAPHIC_FORMS))


def visible_text_matches(
    actual: str,
    expected: object,
    comparison: str,
    case_sensitive: bool,
    ignore_whitespace: bool,
) -> bool:
    """Compare visible text using only explicit, orthogonal options.

    Both sides are read with typography folded (:func:`typography_folded`),
    so a curly apostrophe or an en dash AutoCorrect typed is the character
    the task states.
    """
    wanted = typography_folded(str(expected or ""))
    candidate = typography_folded(actual)
    if ignore_whitespace:
        wanted = re.sub(r"\s+", "", wanted)
        candidate = re.sub(r"\s+", "", candidate)
    if not case_sensitive:
        wanted = wanted.casefold()
        candidate = candidate.casefold()
    if not wanted:
        return False
    if comparison == "equals":
        return candidate == wanted
    return wanted in candidate


def string_list(value: object) -> list[str]:
    """Return non-empty string values from an array parameter."""
    if not isinstance(value, Sequence) or isinstance(value, str):
        return []
    return [str(item) for item in value if str(item)]


def part_text_lines(doc: OpenXmlPackage, path: str) -> str:
    """The visible text of one part, a line per paragraph showing text.

    Each paragraph's text (:func:`word_paragraph_text`), a text box's
    included, is read once from the markup Word shows and stripped of the
    spaces and tabs around it, which only position it on the line; the
    lines are joined with a newline, so the words of two paragraphs are
    not read as one, and empty paragraphs add none.
    """
    lines = (word_paragraph_text(paragraph, doc).strip() for paragraph in part_paragraphs(doc, path))
    return "\n".join(line for line in lines if line)


def word_header_footer_text_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check visible text requirements in one selected part.

    The part's text is read a line per paragraph (:func:`part_text_lines`),
    so ``equals`` asks for the whole text the part shows, without the tab
    or spaces that place it, and a value does not match across two
    paragraphs unless whitespace is ignored.
    """
    params = rule.params
    comparison = params.get("comparison", "contains")
    case_sensitive = params.get("case_sensitive", True)
    ignore_whitespace = params.get("ignore_whitespace", False)
    all_texts = string_list(params.get("all_texts", []))
    any_texts = string_list(params.get("any_texts", []))
    if not all_texts and not any_texts:
        return False

    for path in selected_part_paths(doc, params):
        text = part_text_lines(doc, path)
        if all_texts and not all(
            visible_text_matches(
                text,
                value,
                comparison,
                case_sensitive,
                ignore_whitespace,
            )
            for value in all_texts
        ):
            continue
        if any_texts:
            if not any(
                visible_text_matches(
                    text,
                    value,
                    comparison,
                    case_sensitive,
                    ignore_whitespace,
                )
                for value in any_texts
            ):
                continue
        return True
    return False


# ---------------------------------------------------------------------------
# Fields, fonts, and paragraph properties
# ---------------------------------------------------------------------------


def field_switches_match(instruction: str, expected: str) -> bool:
    """Whether an instruction carries every switch ``expected`` states.

    Both are parsed into switches (:func:`word_field_switches`), so ``\\p``
    is the switch, not the letters inside another argument; a switch stated
    more than once (``\\* ROMAN \\* MERGEFORMAT``) matches each occurrence
    separately. ``expected`` stating no switch is one switch argument written
    alone (``MERGEFORMAT``), carried when some switch of the instruction is
    given it.
    """
    carried = word_field_switches(instruction)
    tokens = word_field_tokens(expected)
    if tokens and not any(token.startswith("\\") for token in tokens):
        bare = tokens[0] if len(tokens) == 1 else expected.strip()
        return any(
            argument and field_switch_argument_matches(found, argument, bare)
            for found, argument in carried
        )
    return all(
        any(
            found == switch and field_switch_argument_matches(switch, argument, wanted)
            for found, argument in carried
        )
        for switch, wanted in word_field_switches(expected)
    )


PROPERTY_FIELDS = {
    "TITLE": "Title",
    "SUBJECT": "Subject",
    "KEYWORDS": "Keywords",
    "COMMENTS": "Comments",
    "LASTSAVEDBY": "LastSavedBy",
}
"""The fields that print one built-in document property, with the name
DOCPROPERTY gives that property. Each prints what DOCPROPERTY of the name
prints, and LibreOffice saves a DOCPROPERTY of one of these names as the
field, so the two spellings are one field."""


def field_name_and_property(instruction: object) -> tuple[str, str]:
    """The field an instruction invokes and its first argument, a property field read as DOCPROPERTY.

    A :data:`PROPERTY_FIELDS` field is ``DOCPROPERTY`` with the property it
    prints, so ``TITLE`` reads as ``DOCPROPERTY Title``.
    """
    name = word_field_name(instruction)
    if name in PROPERTY_FIELDS:
        return "DOCPROPERTY", PROPERTY_FIELDS[name]
    arguments = word_field_arguments(instruction)
    return name, arguments[0] if arguments else ""


def field_named(instruction: str, field_name: object) -> bool:
    """Whether an instruction invokes the named field, the whole word.

    A field printing a built-in property and DOCPROPERTY of that property
    are one field (:func:`field_name_and_property`): ``TITLE`` is a
    DOCPROPERTY, and ``DOCPROPERTY Title`` a TITLE field.
    """
    wanted = str(field_name or "").strip().upper()
    name, argument = field_name_and_property(instruction)
    if wanted in PROPERTY_FIELDS:
        return name == "DOCPROPERTY" and norm_key(argument) == norm_key(PROPERTY_FIELDS[wanted])
    return bool(wanted) and name == wanted


def field_property_matches(instruction: str, property_name: str) -> bool:
    """Whether a field's first argument is the named document property, whole.

    ``DOCPROPERTY "Prepared for"`` names the property ``Prepared for``, and
    ``TITLE`` the property ``Title`` (:func:`field_name_and_property`); the
    name is compared with case and whitespace ignored, but a name that only
    contains it, or sits in a later argument, is another property.
    """
    _name, argument = field_name_and_property(instruction)
    return bool(argument) and norm_key(argument) == norm_key(property_name)


def word_header_footer_field_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one named field and optional instruction/text requirements.

    A part holds the field when one of its fields has ``field_name``
    (:func:`field_named`) and every stated ``field_switch`` (read as
    switches, :func:`field_switches_match`) and ``property_name`` (the
    field's first argument, :func:`field_property_matches`), and the part shows
    ``required_text`` when it is stated. ``expected_present`` false asks
    that none of the selected parts holds such a field: removing it from
    one header leaves it on the pages the others head, while a field of the
    same name with other switches or another property is not the one
    forbidden. A field Word and LibreOffice do not both print
    (:func:`~.word_dom.word_field_shown`) is no field to the assertion and
    one to the negation, so it fails both.
    """
    params = rule.params
    expected_present = params.get("expected_present", True)
    if not str(params.get("field_name") or "") or not isinstance(expected_present, bool):
        return False
    switch = str(params.get("field_switch") or "").strip()
    property_name = str(params.get("property_name") or "")
    required_text = params.get("required_text", "")

    def holds_field(path: str) -> bool:
        if not any(
            field_named(code, params["field_name"])
            and (not switch or field_switches_match(code, switch))
            and (not property_name or field_property_matches(code, property_name))
            for code in word_element_field_code_list(doc.xml(path), doc, disputed=not expected_present)
        ):
            return False
        return not required_text or norm_key(required_text) in norm_key(
            word_part_display_text(doc, path)
        )

    paths = selected_part_paths(doc, params)
    if not expected_present:
        return part_selector_is_valid(doc, params) and not any(holds_field(path) for path in paths)
    return any(holds_field(path) for path in paths)


def part_field_format_groups(doc: OpenXmlPackage, path: str) -> list[list[tuple[ET.Element, ET.Element | None]]]:
    """Each field of one part that prints a result it does not store, as a group of the run that result is drawn in.

    The run is the one holding the field's instruction
    (:func:`~.word_dom.word_field_format_runs`), with its paragraph; a field
    that prints nothing of its own (:func:`field_prints_text`) is left out.
    """
    root = doc.xml(path)
    if root is None:
        return []
    parents = {child: parent for parent in root.iter() for child in parent}
    groups: list[list[tuple[ET.Element, ET.Element | None]]] = []
    for instruction, run in word_field_format_runs(root, doc):
        if not field_prints_text(instruction):
            continue
        paragraph = parents.get(run)
        while paragraph is not None and paragraph.tag != f"{{{WORDPROCESSINGML_NS}}}p":
            paragraph = parents.get(paragraph)
        groups.append([(run, paragraph)])
    return groups


def word_header_footer_font_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check effective font properties on the runs carrying selected text.

    ``font`` is asked in ``font_slot``, else the slot :func:`word_font_rule_slot`
    picks for the text -- the characters of ``required_text``, or the whole
    text of a part without it -- of the runs drawing from it, and a selection
    with no such run does not match it.

    With ``required_text`` the stated properties hold when some occurrence
    meets them all. Without it they describe the header or footer itself,
    so every visible run of every selected part must meet them: a header
    whose first character alone is 黑体 is not a 黑体 header, nor a footer
    whose page number alone is bold a bold footer. A field printing a
    result it stores none of, the PAGE field python-docx writes, is drawn
    in the run holding its instruction (:func:`part_field_format_groups`),
    which counts among them for size, weight, slant and colour; its font is
    not read, since the characters it prints are not known here. ``bold``
    or ``italic`` false is also a must-not: no run of any occurrence in any
    selected part may show it, so a plain first-page header does not pass
    while every other page still shows the text bold.

    Where the selected parts show ``required_text`` in more places than the
    seed's did (:func:`selected_parts_phrase_outgrows_seed`, each part
    content counted once as this rule reads it), which one the task means
    is unsettled -- a white 1 pt copy formatted as asked, beside the visible
    line or in a footer of its own for the even pages, would answer for it
    -- and the rule holds in neither direction.

    ``color`` is the colour a run shows in Word and in LibreOffice alike
    (:func:`~.word_dom.word_run_shown_color`): Word paints a ``w:themeColor``
    and LibreOffice the ``w:val`` beside it, so a run whose two disagree
    shows no one colour and matches none.
    """
    params = rule.params
    required_text = params.get("required_text", "")
    if required_text and selected_parts_phrase_outgrows_seed(
        doc,
        lambda package: selected_part_paths(package, params),
        lambda package, path: parts_font_holds(package, params, [path]),
        required_text,
    ):
        return False
    return parts_font_holds(doc, params, selected_part_paths(doc, params))


def parts_font_holds(doc: OpenXmlPackage, params: Mapping[str, object], paths: Sequence[str]) -> bool:
    """Whether the runs of ``paths`` carry the stated font properties, as
    :func:`word_header_footer_font_holds` asks them."""
    slot = params.get("font_slot")
    required_text = params.get("required_text", "")
    part_groups = [
        word_element_text_run_groups(doc.xml(path), required_text, doc)
        + ([] if required_text else part_field_format_groups(doc, path))
        for path in paths
    ]
    for toggle, name in (("b", "bold"), ("i", "italic")):
        if params.get(name) is False and any(
            word_run_toggle(doc, run, toggle, paragraph)
            for groups in part_groups
            for group in groups
            for run, paragraph in group
        ):
            return False

    def run_matches(run: ET.Element, paragraph: ET.Element, kind: object) -> bool:
        return (
            ("font" not in params or all(
                compare_font(word_run_font(doc, run, asked, paragraph), params["font"])
                for asked in word_run_asked_font_slots(doc, run, kind, paragraph, required_text)
            ))
            and (
                "size" not in params
                or (
                    (actual_size := word_run_size(doc, run, paragraph)) >= 0
                    and numbers_close(actual_size, params["size"], POINT_TOLERANCE)
                )
            )
            and ("color" not in params or (
                (shown := word_run_shown_color(doc, run, paragraph)) is not None
                and compare_color(
                    shown,
                    word_expected_color(doc, params["color"]),
                    channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
                )
            ))
            and ("bold" not in params or word_run_toggle(doc, run, "b", paragraph) == params["bold"])
            and ("italic" not in params or word_run_toggle(doc, run, "i", paragraph) == params["italic"])
        )

    def asked_somewhere(runs: list[tuple[ET.Element, ET.Element]], kind: object) -> bool:
        return "font" not in params or any(
            word_run_asked_font_slots(doc, run, kind, paragraph, required_text) for run, paragraph in runs
        )

    if not required_text:
        parts = [[pair for group in groups for pair in group] for groups in part_groups]
        kinds = [word_font_rule_slot(doc, runs, slot) for runs in parts]
        return (
            any(runs for runs in parts)
            and any(asked_somewhere(runs, kind) for runs, kind in zip(parts, kinds))
            and all(
                run_matches(run, paragraph, kind)
                for runs, kind in zip(parts, kinds)
                for run, paragraph in runs
            )
        )
    for groups in part_groups:
        for group in groups:
            kind = word_font_rule_slot(doc, group, slot, required_text)
            if asked_somewhere(group, kind) and all(
                run_matches(run, paragraph, kind) for run, paragraph in group
            ):
                return True
    return False


def border_style_comparison_matches(
    border: ET.Element | None,
    expected: object,
    comparison: str,
) -> bool:
    """Compare the line style one paragraph-border side draws.

    ``nil``, ``none`` and an unstated side all draw nothing, so they are one
    value, ``none``.
    """
    actual = (
        word_border_style_key(ns_attr(border, WORDPROCESSINGML_NS, "val", ""))
        if word_border_drawn(border)
        else "none"
    )
    matches = actual == word_border_style_key(expected)
    return not matches if comparison == "not_equals" else matches


def part_own_paragraphs(doc: OpenXmlPackage, path: str) -> list[ET.Element]:
    """The paragraphs of one part's own text, those of a table in it included.

    They are read once from the markup Word shows (:func:`word_effective_elements`),
    so an ``mc:Fallback`` copy is not a second paragraph. A text box anchored
    in the part is a drawing formatted apart from it, so its paragraphs are
    not the part's.
    """
    root = doc.xml(path)
    if root is None:
        return []
    parents = {child: parent for parent in root.iter() for child in parent}
    paragraph_tag = f"{{{WORDPROCESSINGML_NS}}}p"
    own = []
    for paragraph in word_effective_elements(root, {"p"}):
        if paragraph.tag != paragraph_tag:
            continue
        ancestor = parents.get(paragraph)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is None:
            own.append(paragraph)
    return own


def part_selected_paragraphs(
    doc: OpenXmlPackage,
    path: str,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The paragraphs of one part a rule asks about (:func:`part_own_paragraphs`).

    With ``required_text`` they are those holding it. Otherwise an alignment
    is asked of the paragraphs showing text (:func:`paragraph_shows_text`),
    a page number's included, since an empty paragraph's alignment shows
    nothing on the page, while a border is asked of every paragraph: an
    empty one draws its border too.
    """
    paragraphs = part_own_paragraphs(doc, path)
    required_text = params.get("required_text", "")
    if required_text:
        return [
            paragraph
            for paragraph in paragraphs
            if norm_key(required_text) in norm_key(word_paragraph_text(paragraph, doc))
        ]
    if "alignment" in params:
        return [paragraph for paragraph in paragraphs if paragraph_shows_text(doc, paragraph)]
    return paragraphs


BORDER_DETAIL_NAMES = frozenset({"border_size_points", "border_style", "border_color"})
"""The parameters describing the line one paragraph-border side draws."""


def paragraph_layout_matches(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    params: Mapping[str, object],
) -> bool:
    """Whether one paragraph has the stated alignment."""
    return "alignment" not in params or (
        word_alignment_key(word_paragraph_justification(doc, paragraph))
        == word_alignment_key(params["alignment"])
    )


def paragraph_border_details_match(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    params: Mapping[str, object],
) -> bool:
    """Whether one paragraph's ``border_side`` meets every stated border detail.

    Under ``border_comparison`` ``not_equals`` each stated detail has to
    differ. A side that draws nothing has no width or colour, so it meets
    neither a ``border_size_points`` nor a ``border_color`` under either
    comparison; its style is ``none``. The colour is the one Word and
    LibreOffice both draw (:func:`~.word_dom.word_element_shown_color`); a
    ``w:themeColor`` beside a ``w:color`` of another colour draws none, and
    meets ``border_color`` under neither comparison.
    """
    side = params.get("border_side", "bottom")
    comparison = params.get("border_comparison", "equals")
    border = word_paragraph_border(word_paragraph_property_sources(doc, paragraph), side)
    if not word_border_drawn(border) and (
        "border_size_points" in params or "border_color" in params
    ):
        return False
    if "border_size_points" in params:
        raw = ns_attr(border, WORDPROCESSINGML_NS, "sz", "")
        try:
            matches_size = numbers_close(
                float(raw) / 8.0,
                params["border_size_points"],
                POINT_TOLERANCE,
            )
        except (TypeError, ValueError):
            matches_size = False
        if matches_size != (comparison != "not_equals"):
            return False
    if "border_style" in params and not border_style_comparison_matches(
        border,
        params["border_style"],
        comparison,
    ):
        return False
    if "border_color" in params and not compare_color(
        word_element_shown_color(doc, border, "color"),
        word_expected_color(doc, params["border_color"]),
        Compare.NOT_EQUALS if comparison == "not_equals" else Compare.EQUALS,
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
    ):
        return False
    return True


def part_border_negation_holds(
    doc: OpenXmlPackage,
    path: str,
    params: Mapping[str, object],
) -> bool:
    """Whether one part meets a must-not border expectation on every paragraph.

    The paragraphs are those a border is asked of
    (:func:`part_selected_paragraphs` without the alignment narrowing): the
    ``required_text`` ones, else every paragraph, an empty one included,
    since it draws its border too. ``bottom_border`` false asks that none
    of them draws a bottom border. ``border_comparison`` ``not_equals`` asks
    that no paragraph draws the side with the stated details; a paragraph
    not drawing the side shows no width or colour to differ, so it does not
    answer a width or colour and only some other paragraph drawing the side
    can, while its ``none`` style is a style that differs. A
    ``bottom_border`` stated true still asks that some paragraph draws one.
    """
    paragraphs = part_selected_paragraphs(
        doc,
        path,
        {
            name: value
            for name, value in params.items()
            if name != "alignment"
        },
    )
    if not paragraphs:
        return False
    if "bottom_border" in params:
        bordered = [word_paragraph_has_bottom_border(doc, paragraph) for paragraph in paragraphs]
        if params["bottom_border"] is False and any(bordered):
            return False
        if params["bottom_border"] is True and not any(bordered):
            return False
    if not BORDER_DETAIL_NAMES.intersection(params):
        return True
    if params.get("border_comparison") != "not_equals":
        return any(paragraph_border_details_match(doc, paragraph, params) for paragraph in paragraphs)
    side = params.get("border_side", "bottom")
    borders = [
        word_paragraph_border(word_paragraph_property_sources(doc, paragraph), side)
        for paragraph in paragraphs
    ]
    if "border_style" in params and not all(
        border_style_comparison_matches(border, params["border_style"], "not_equals")
        for border in borders
    ):
        return False
    if "border_size_points" not in params and "border_color" not in params:
        return True
    drawn = [
        paragraph
        for paragraph, border in zip(paragraphs, borders)
        if word_border_drawn(border)
    ]
    return bool(drawn) and all(paragraph_border_details_match(doc, paragraph, params) for paragraph in drawn)


def part_paragraph_matches(
    doc: OpenXmlPackage,
    path: str,
    params: Mapping[str, object],
) -> bool:
    """Return whether one part satisfies every stated paragraph property.

    Without ``required_text`` an alignment is the part's: every paragraph
    showing text has to have it, so one centred line does not make a
    header of left-aligned lines centred; a paragraph shown only by a field
    Word and LibreOffice do not both print is on one application's page
    and not the other's, so no alignment holds for the part. The other properties, and an
    alignment asked of the ``required_text`` paragraph, hold when some
    selected paragraph meets all of them. Under a must-not direction --
    ``bottom_border`` false, or ``border_comparison`` ``not_equals`` -- the
    border part is asked of every paragraph instead
    (:func:`part_border_negation_holds`), so one borderless line cannot
    pass it while another line of the part still draws the forbidden
    border; an alignment stated beside it is asked as it is without it.
    """
    paragraphs = part_selected_paragraphs(doc, path, params)
    if not paragraphs:
        return False
    if (
        "alignment" in params
        and not params.get("required_text")
        and not all(paragraph_shows_text(doc, paragraph, disputed=False) for paragraph in paragraphs)
    ):
        # A line shown only by a field one application prints is on one page and not the other.
        return False
    if (
        "alignment" in params
        and not params.get("required_text")
        and not all(
            word_alignment_key(word_paragraph_justification(doc, paragraph))
            == word_alignment_key(params["alignment"])
            for paragraph in paragraphs
        )
    ):
        return False

    if params.get("bottom_border") is False or params.get("border_comparison") == "not_equals":
        return part_border_negation_holds(doc, path, params) and (
            "alignment" not in params
            or any(paragraph_layout_matches(doc, paragraph, params) for paragraph in paragraphs)
        )

    for paragraph in paragraphs:
        if not paragraph_layout_matches(doc, paragraph, params):
            continue
        if "bottom_border" in params and (
            word_paragraph_has_bottom_border(doc, paragraph)
            != params["bottom_border"]
        ):
            continue
        if BORDER_DETAIL_NAMES.intersection(params) and not paragraph_border_details_match(
            doc, paragraph, params
        ):
            continue
        return True
    return False


def word_header_footer_paragraph_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check paragraph alignment or borders.

    A must-not direction -- a ``bottom_border`` asked false, or a
    ``border_comparison`` of ``not_equals`` -- has to hold in every selected
    part, so one borderless or differing part cannot pass it while another
    part still draws the border it forbids; a positive expectation holds when
    some selected part meets it.

    ``required_text`` names the paragraph asked about, so under a must-not
    direction only the parts holding it are read: a first-page header without
    "Company Report" has no such paragraph to keep or lose a border. At least
    one selected part has to hold it, or the rule answers about nothing.
    Where the selected parts show it in more places than the seed's did
    (:func:`selected_parts_phrase_outgrows_seed`, each part content counted
    once as this rule reads it), which one the task means is unsettled, and
    the rule holds in neither direction.
    """
    params = rule.params
    if params.get("required_text") and selected_parts_phrase_outgrows_seed(
        doc,
        lambda package: selected_part_paths(package, params),
        lambda package, path: part_paragraph_matches(package, path, params),
        params["required_text"],
    ):
        return False
    paths = selected_part_paths(doc, params)
    must_not = (
        params.get("bottom_border") is False
        or params.get("border_comparison") == "not_equals"
    )
    if must_not and params.get("required_text"):
        paths = [path for path in paths if part_selected_paragraphs(doc, path, params)]
    quantifier = all if must_not else any
    return bool(paths) and quantifier(
        part_paragraph_matches(doc, path, params)
        for path in paths
    )


# ---------------------------------------------------------------------------
# Header drawings and watermarks
# ---------------------------------------------------------------------------


DML_GROUP_NAMES = frozenset({"wgp", "grpSp"})
"""The DrawingML groups: one a frame or a drawing canvas holds, and one inside a group."""

DML_MEMBER_NAMES = frozenset({"wsp", "sp", "cxnSp", "pic", "graphicFrame", "contentPart"})
"""The DrawingML objects a group or canvas holds that draw by themselves."""

DML_NON_VISUAL_NAMES = frozenset({"nvSpPr", "nvPicPr", "nvGrpSpPr", "nvGraphicFramePr", "nvCxnSpPr", "nvContentPartPr"})
"""The non-visual property blocks a DrawingML object names itself (``cNvPr``) in."""


class PlaneMap(NamedTuple):
    """How a group's child coordinates land on its frame: frame = ``origin`` + child * ``scale``, per axis."""

    origin_x: float
    origin_y: float
    scale_x: float
    scale_y: float


def frame_graphic(frame: ET.Element) -> ET.Element | None:
    """The object a DrawingML frame's ``a:graphicData`` holds -- a picture, a shape, a group, a
    canvas -- in the markup Word shows."""
    data = first_child(first_child(frame, "graphic", ns=DRAWINGML_NS), "graphicData", ns=DRAWINGML_NS)
    return next(iter(word_shown_children(data)), None) if data is not None else None


def dml_container_members(container: ET.Element) -> list[ET.Element]:
    """The objects a group or canvas holds at its top level, groups among them, in the markup Word shows."""
    return [
        child
        for child in word_shown_children(container)
        if local_name(child.tag) in DML_MEMBER_NAMES | DML_GROUP_NAMES
    ]


def dml_object_hidden(element: ET.Element) -> bool:
    """Whether a DrawingML object in a group or canvas is hidden (its ``cNvPr/@hidden``)."""
    for child in element:
        name = local_name(child.tag)
        properties = child if name == "cNvPr" else first_child(child, "cNvPr") if name in DML_NON_VISUAL_NAMES else None
        if properties is not None:
            return unqualified_attr(properties, "hidden", "").strip().lower() in {"1", "true"}
    return False


def xfrm_number(transform: ET.Element | None, child: str, axis: str) -> float | None:
    """One coordinate of an ``a:xfrm`` child (``off``, ``ext``, ``chOff``, ``chExt``), None when unstated."""
    value = word_decimal_number_value(unqualified_attr(first_child(transform, child, ns=DRAWINGML_NS), axis, ""))
    return None if value is None else float(value)


def nested_plane(group: ET.Element, outer: PlaneMap) -> PlaneMap:
    """Where a nested group's child coordinates land on the frame: its ``a:xfrm`` maps its child
    extent (``a:chExt`` from ``a:chOff``) onto its own (``a:ext`` from ``a:off``) in the
    coordinates of the group holding it, which ``outer`` lands. A group stating no mapping keeps
    its children's coordinates."""
    transform = dml_transform(group)
    axes = []
    for axis, extent in (("x", "cx"), ("y", "cy")):
        own, child = xfrm_number(transform, "ext", extent), xfrm_number(transform, "chExt", extent)
        scale = own / child if own and child else 1.0
        offset = (xfrm_number(transform, "off", axis) or 0.0) - (xfrm_number(transform, "chOff", axis) or 0.0) * scale
        axes.append((offset, scale))
    (offset_x, scale_x), (offset_y, scale_y) = axes
    return PlaneMap(
        outer.origin_x + outer.scale_x * offset_x,
        outer.origin_y + outer.scale_y * offset_y,
        outer.scale_x * scale_x,
        outer.scale_y * scale_y,
    )


def top_plane(content: ET.Element, extent: tuple[float, float]) -> PlaneMap:
    """Where the child coordinates of a frame's group or canvas land on the frame (``extent``, in EMUs).

    A group's child extent (``a:chExt`` from ``a:chOff``) spans the frame;
    one stating none spans it with its own extent (``a:ext`` from
    ``a:off``). A canvas places its objects in EMUs from its corner.
    """
    if local_name(content.tag) != "wgp":
        return PlaneMap(0.0, 0.0, 1.0, 1.0)
    transform = dml_transform(content)
    axes = []
    for axis, name, size in (("x", "cx", extent[0]), ("y", "cy", extent[1])):
        child = xfrm_number(transform, "chExt", name)
        start = xfrm_number(transform, "chOff", axis)
        if not child:
            child, start = xfrm_number(transform, "ext", name), xfrm_number(transform, "off", axis)
        scale = size / child if child else 1.0
        axes.append((-(start or 0.0) * scale, scale))
    (origin_x, scale_x), (origin_y, scale_y) = axes
    return PlaneMap(origin_x, origin_y, scale_x, scale_y)


Span = tuple[float, float] | None
"""Where along one axis something is painted -- in EMUs on a frame, or as a share of a box --; None
where that cannot be settled."""

WHOLE_BOX: tuple[Span, Span] = ((0.0, 1.0), (0.0, 1.0))
"""The whole of a box, across and down, as :func:`blip_fill_shares` gives a share of one."""


def blip_fill_shares(fill: ET.Element | None) -> tuple[Span, Span]:
    """Which share of its box, across and down, a picture fill (``pic:blipFill``, ``a:blipFill``) paints its image in.

    ``a:srcRect`` names the part of the image the box shows; a negative
    side reaches past the image into nothing, so the image fills only its
    share of the box and the rest is blank -- Word and LibreOffice draw an
    image outcropped that way smaller than its box. An ``a:fillRect`` inset
    in ``a:stretch`` moves the image within the box in Word, while
    LibreOffice stretches it over the whole box, so an axis it insets is not
    settled (None). A crop cutting the image away wholly paints nothing,
    an empty share.
    """
    source = first_child(fill, "srcRect", ns=DRAWINGML_NS)
    inset = first_child(first_child(fill, "stretch", ns=DRAWINGML_NS), "fillRect", ns=DRAWINGML_NS)
    spans: list[Span] = []
    for near, far in (("l", "r"), ("t", "b")):
        if any((dml_percentage_value(unqualified_attr(inset, side, "0")) or 0) != 0 for side in (near, far)):
            spans.append(None)
            continue
        start = float(dml_percentage_value(unqualified_attr(source, near, "0")) or 0) / DRAWINGML_ALPHA_UNITS
        end = 1 - float(dml_percentage_value(unqualified_attr(source, far, "0")) or 0) / DRAWINGML_ALPHA_UNITS
        shown_start, shown_end = max(0.0, start), min(1.0, end)
        if shown_end <= shown_start:
            spans.append((0.0, 0.0))
            continue
        spans.append(((shown_start - start) / (end - start), (shown_end - start) / (end - start)))
    return spans[0], spans[1]


def object_painted_shares(
    doc: OpenXmlPackage,
    path: str,
    frame: ET.Element,
    element: ET.Element,
) -> tuple[Span, Span] | None:
    """Which share of its box one DrawingML object paints (:data:`WHOLE_BOX` for all of it), None for nothing.

    An outline paints around the whole box (:func:`dml_layer_paints`), as
    does a chart, ink, a solid or gradient fill, or a text box's text. A
    picture's image, or a shape's picture fill, paints the share its crop
    leaves it (:func:`blip_fill_shares`).
    """
    name = local_name(element.tag)
    if name in ("graphicFrame", "contentPart"):
        return WHOLE_BOX
    properties = first_child(element, "spPr")
    shape = WordDrawnShape(element, properties, False) if properties is not None else None
    if shape is not None and dml_layer_paints(doc, frame, shape, "outline"):
        return WHOLE_BOX
    if name == "pic":
        if any(image_element_paints(doc, path, blip) for blip in word_effective_elements(element, {"blip"})):
            return blip_fill_shares(first_child(element, "blipFill"))
        return None
    if shape is not None and dml_layer_paints(doc, frame, shape, "fill"):
        paint, _reference = dml_layer_paint(doc, frame, shape, "fill")
        return blip_fill_shares(paint) if paint is not None and local_name(paint.tag) == "blipFill" else WHOLE_BOX
    return WHOLE_BOX if text_box_paints(doc, element) else None


def member_box(member: ET.Element, plane: PlaneMap) -> tuple[float, float, float, float] | None:
    """The box an object of a group or canvas is drawn in on the frame, as (left, top, width, height)
    in EMUs: its ``a:xfrm`` offset and extent landed by ``plane``. None when unstated."""
    transform = dml_transform(member)
    values = [
        xfrm_number(transform, child, axis)
        for child, axis in (("off", "x"), ("off", "y"), ("ext", "cx"), ("ext", "cy"))
    ]
    if None in values:
        return None
    left, top, width, height = values
    return (
        plane.origin_x + left * plane.scale_x,
        plane.origin_y + top * plane.scale_y,
        abs(width * plane.scale_x),
        abs(height * plane.scale_y),
    )


def turned_spans(
    box: tuple[float, float, float, float],
    shares: tuple[Span, Span],
    degrees: float,
) -> tuple[Span, Span]:
    """The spans across and down that the ``shares`` of ``box`` sweep, turned by ``degrees`` about their middle."""
    left, top, width, height = box
    parts = [
        None if share is None else (start + share[0] * size, start + share[1] * size)
        for share, start, size in zip(shares, (left, top), (width, height))
    ]
    if None in parts or not degrees % 180:
        return parts[0], parts[1]
    (x0, x1), (y0, y1) = parts
    swept = turned_extents(x1 - x0, y1 - y0, degrees)
    middle = ((x0 + x1) / 2, (y0 + y1) / 2)
    return (middle[0] - swept[0] / 2, middle[0] + swept[0] / 2), (middle[1] - swept[1] / 2, middle[1] + swept[1] / 2)


def container_spans(
    doc: OpenXmlPackage,
    path: str,
    frame: ET.Element,
    container: ET.Element,
    plane: PlaneMap,
) -> list[tuple[Span, Span]]:
    """The spans, across and down the frame, of every object painting something in a group or canvas.

    Each object is placed through every group holding it (:func:`nested_plane`)
    and turned by its own rotation, a group's turning all it holds. An
    object paints the share of its box :func:`object_painted_shares` gives;
    one painting nothing -- a spacer with no fill or outline, a hidden
    (:func:`dml_object_hidden`) or wholly transparent one -- or too small to
    see (:func:`too_thin`) adds nothing.
    """
    found: list[tuple[Span, Span]] = []
    for member in dml_container_members(container):
        if dml_object_hidden(member):
            continue
        if local_name(member.tag) in DML_GROUP_NAMES:
            inner = container_spans(doc, path, frame, member, nested_plane(member, plane))
            rotation = dml_object_rotation(member)
            if rotation % 180 and inner and all(None not in spans for spans in inner):
                (x0, x1), (y0, y1) = (
                    (min(spans[axis][0] for spans in inner), max(spans[axis][1] for spans in inner)) for axis in (0, 1)
                )
                found.append(turned_spans((x0, y0, x1 - x0, y1 - y0), WHOLE_BOX, rotation))
            else:
                found.extend(inner)
            continue
        shares = object_painted_shares(doc, path, frame, member)
        if shares is None:
            continue
        box = member_box(member, plane)
        if box is None:
            found.append((None, None))
            continue
        if too_thin(*box[2:], line=shape_is_open_path(WordDrawnShape(member, first_child(member, "spPr"), False))):
            continue
        found.append(turned_spans(box, shares, dml_object_rotation(member)))
    return found


def dml_object_rotation(element: ET.Element) -> float:
    """The angle, in degrees, an object's own ``a:xfrm`` turns it by."""
    rotation = word_decimal_number_value(unqualified_attr(dml_transform(element), "rot", "0"))
    return (rotation or 0) / 60000.0


def dml_painted_extent(doc: OpenXmlPackage, path: str, frame: ET.Element) -> tuple[float | None, float | None]:
    """The width and height, in EMUs, of what a DrawingML frame paints: the size the page shows it at.

    A picture paints its image over the share of its box the crop leaves it
    (:func:`object_painted_shares`): an emblem outcropped into a wider frame
    is as wide as its image is drawn. A group or canvas paints the union of what
    its objects paint (:func:`container_spans`), so a spacer with no fill or
    outline grouped with the emblem adds nothing; a canvas whose background
    or outline paints paints all of it. Anything else paints its
    ``wp:extent``. A size that cannot be settled is None.
    """
    extent_element = first_child(frame, "extent", ns=WORDPROCESSING_DRAWING_NS)
    extent = [word_decimal_number_value(unqualified_attr(extent_element, name, "")) for name in ("cx", "cy")]
    if None in extent or min(extent) < 0:
        return None, None
    width, height = float(extent[0]), float(extent[1])
    content = frame_graphic(frame)
    name = local_name(content.tag) if content is not None else ""
    if name in ("pic", "wsp"):
        shares = object_painted_shares(doc, path, frame, content) or WHOLE_BOX
        return tuple(
            None if share is None else (share[1] - share[0]) * size for share, size in zip(shares, (width, height))
        )
    if name not in ("wgp", "wpc"):
        return width, height
    spans = container_spans(doc, path, frame, content, top_plane(content, (width, height)))
    if name == "wpc" and canvas_paints_itself(doc, content):
        spans.append(((0.0, width), (0.0, height)))
    if not spans:
        return width, height
    return tuple(
        None if any(item[axis] is None for item in spans)
        else max(item[axis][1] for item in spans) - min(item[axis][0] for item in spans)
        for axis in (0, 1)
    )


def canvas_paints_itself(doc: OpenXmlPackage, canvas: ET.Element) -> bool:
    """Whether a drawing canvas paints its whole box: a background fill (``wpc:bg``) or an outline
    (``wpc:whole``) that paints and does not show as white (:func:`dml_paint_white`)."""
    background = first_fill(first_child(canvas, "bg"), WORD_DML_FILLS)
    outline = first_fill(first_child(first_child(canvas, "whole"), "ln", ns=DRAWINGML_NS), WORD_DML_LINE_FILLS)
    return any(
        paint is not None and paint_shown(paint) and not (dml_paint_white(doc, paint, None) and page_is_white(doc))
        for paint in (background, outline)
    )


def frame_leaves(frame: ET.Element) -> list[ET.Element]:
    """The objects one frame draws, each on its own: every object of a DrawingML group or canvas
    and every shape of a VML ``v:group``, through the groups they hold, else the frame itself."""
    if frame.tag in DML_FRAME_TAGS:
        content = frame_graphic(frame)
        if content is None or local_name(content.tag) not in ("wgp", "wpc"):
            return [frame]

        def members(container: ET.Element) -> list[ET.Element]:
            return [
                leaf
                for member in dml_container_members(container)
                for leaf in (members(member) if local_name(member.tag) in DML_GROUP_NAMES else [member])
            ]

        return members(content) or [frame]
    if local_name(frame.tag) == "group":
        return [leaf for member in vml_group_members(frame) for leaf in frame_leaves(member)] or [frame]
    return [frame]


def part_watermark_nodes(doc: OpenXmlPackage, path: str) -> set[int]:
    """The ids of the frames, and of the shapes in them, one header part draws as watermarks
    (:func:`part_watermarks`), whatever their encoding."""
    found: set[int] = set()
    for _kind, frame, shape in part_watermarks(doc, path, part_section_properties(doc, path)):
        found.update((id(frame), id(shape)))
    return found


def header_drawing_frames(doc: OpenXmlPackage, path: str) -> list[ET.Element]:
    """The frames (``wp:inline``, ``wp:anchor``) of the DrawingML drawings a header part holds, watermarks left out.

    A watermark (:func:`part_watermarks`) is laid across the page behind its
    text, not drawn in the header band, in whatever encoding it is written:
    Word's VML picture watermark, which LibreOffice saves as a DrawingML
    picture behind the text, is no header drawing in either form.
    """
    watermarks = part_watermark_nodes(doc, path)
    return [
        frame
        for element in part_objects(doc, path)
        if element.tag == f"{{{WORDPROCESSINGML_NS}}}drawing"
        for frame in object_frames(element)
        if id(frame) not in watermarks
    ]


def leaf_paints(doc: OpenXmlPackage, path: str, frame: ET.Element, leaf: ET.Element) -> bool:
    """Whether one object of a frame (:func:`frame_leaves`) paints something: the frame itself as
    :func:`frame_paints` reads it, an object of a DrawingML group or canvas as
    :func:`object_painted_shares` does, a shape of a VML group as :func:`vml_paints` does."""
    if leaf is frame:
        return frame_paints(doc, path, frame)
    if leaf.tag.startswith(f"{{{VML_NS}}}"):
        return vml_paints(doc, path, leaf)
    return not dml_object_hidden(leaf) and object_painted_shares(doc, path, frame, leaf) is not None


def header_drawing_objects(doc: OpenXmlPackage, path: str) -> list[SeenObject]:
    """The objects of one header part as :func:`selected_parts_objects_outgrow_seed` counts them for the drawing rule.

    Every picture, shape and text box drawn on the page (:func:`frame_shown`)
    counts as one the rule reads, in DrawingML or VML alike: LibreOffice
    saves a VML text box or shape as DrawingML, and a picture turned into VML
    still shows. Each object of a group or canvas counts on its own
    (:func:`frame_leaves`), read when the group is drawn and the object
    paints something (:func:`leaf_paints`), so a copy of the emblem grouped
    with the original is a second drawing. A watermark (:func:`part_watermarks`),
    laid across the page rather than in the header band, is not one, nor is
    an object nobody sees -- but either still counts when it draws the image
    or says the text of a seed drawing.
    """
    pages = part_pages(doc, path)
    watermarks = part_watermark_nodes(doc, path)
    objects = []
    for element in part_objects(doc, path):
        for frame in object_frames(element):
            shown = not any(id(node) in watermarks for node in frame.iter()) and frame_shown(doc, path, frame, pages)
            for leaf in frame_leaves(frame):
                text, media = frame_identity(doc, path, leaf)
                read = shown and (leaf is frame or leaf_paints(doc, path, frame, leaf))
                objects.append(SeenObject(int(read), "drawing", text=text, media=media))
    return objects


def parts_drawing_holds(doc: OpenXmlPackage, params: Mapping[str, object], paths: Sequence[str]) -> bool:
    """Whether the drawings ``paths`` show meet the stated extent, as :func:`word_header_drawing_holds` asks it.

    A drawing's extent is the size of what it paints (:func:`dml_painted_extent`),
    None where that cannot be settled.
    """
    expected = params["expected_cm"]
    comparison = params.get("comparison", "equals")
    axis = 0 if params["dimension"] == "width" else 1
    extents: list[float | None] = []
    for path in paths:
        pages = part_pages(doc, path)
        for frame in header_drawing_frames(doc, path):
            if frame_shown(doc, path, frame, pages):
                size = dml_painted_extent(doc, path, frame)[axis]
                extents.append(None if size is None else size / EMUS_PER_CENTIMETER)

    def matches(actual: float | None) -> bool:
        return actual is not None and compare_number(
            actual,
            expected,
            Compare(comparison),
            CENTIMETER_TOLERANCE,
        )

    if comparison == "not_equals":
        return bool(extents) and all(matches(actual) for actual in extents)
    return any(matches(actual) for actual in extents)


def word_header_drawing_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a drawing extent in a selected header part.

    The extent is the size of what the drawing paints (:func:`dml_painted_extent`),
    not of the frame around it: an emblem grouped with an empty spacer, or
    outcropped into a wider frame, is as wide as the page draws it. A
    watermark is no header drawing (:func:`header_drawing_frames`).

    Only a drawing drawn on the page is read (:func:`frame_shown`): one
    hidden, too small to see (:func:`too_thin`), anchored off the page, or
    painting nothing -- a rectangle with no fill and no outline, a wholly
    transparent picture -- shows no size. ``not_equals`` asks that no
    drawing has the stated size any more, so it has to hold for every drawn
    drawing in the selected parts, each with a readable extent; with none
    there is nothing to answer about, and it fails. Every other comparison
    holds when some drawing meets it.

    Where the selected parts hold more drawings than the seed's did
    (:func:`selected_parts_objects_outgrow_seed`), the original counted when
    it is kept hidden or emptied, which one the task means is unsettled --
    a drawing of the asked size added beside the unchanged original would
    answer for it -- and the rule holds in neither direction.
    """
    params = rule.params
    if not part_selector_is_valid(doc, params):
        return False
    if selected_parts_objects_outgrow_seed(
        doc,
        lambda package: selected_part_paths(package, params),
        lambda package, path: parts_drawing_holds(package, params, [path]),
        header_drawing_objects,
    ):
        return False
    return parts_drawing_holds(doc, params, selected_part_paths(doc, params))


def watermark_shapes(root: ET.Element | None) -> list[ET.Element]:
    """Return VML shapes that carry watermark markers or text paths.

    A text-path shape whose ``type`` names a ``v:shapetype`` of the part
    holding a ``v:textbox`` is left out: Word draws its text, but
    LibreOffice drops the shape, so the two do not show the same page. A
    shape type with no ``v:textpath`` of its own draws in both.
    """
    shape_types = {
        unqualified_attr(shape_type, "id", ""): shape_type
        for shape_type in word_effective_elements(root, {"shapetype"})
    }
    result: list[ET.Element] = []
    for shape in word_effective_elements(root, {"shape"}):
        marker = " ".join(str(value) for value in shape.attrib.values()).casefold()
        text_path = bool(descendants(shape, "textpath"))
        shape_type = shape_types.get(unqualified_attr(shape, "type", "").lstrip("#"))
        if text_path and shape_type is not None and descendants(shape_type, "textbox"):
            continue
        if text_path or "watermark" in marker:
            result.append(shape)
    return result


def watermark_shape_matches(
    shape: ET.Element | None,
    params: Mapping[str, object],
) -> bool:
    """Check all stated watermark properties on one VML shape."""
    textpath = (
        next(iter(descendants(shape, "textpath")), None)
        if shape is not None
        else None
    )
    shape_text = unqualified_attr(textpath, "string", "")
    expected_text = params.get("expected_text", "")
    if expected_text and not visible_text_matches(
        shape_text,
        expected_text,
        params.get("text_comparison", "contains"),
        params.get("case_sensitive", True),
        params.get("ignore_whitespace", False),
    ):
        return False

    style = vml_style_properties(unqualified_attr(textpath, "style", ""))
    if "font" in params and not compare_font(
        vml_font_family(style.get("font-family", "")), str(params["font"])
    ):
        return False
    if "font_size" in params:
        size = vml_length_points(style.get("font-size", ""))
        wanted = POINT_SIZE.fullmatch(str(params["font_size"]))
        if size is None or wanted is None or not numbers_close(
            size, float(wanted.group(1)), POINT_TOLERANCE
        ):
            return False
    fill = first_child(shape, "fill")
    if "fill_color" in params:
        wanted_color = str(params["fill_color"])
        if shape is None or not compare_color(
            vml_fill_rgb(shape, fill), vml_color_rgb(wanted_color) or wanted_color
        ):
            return False
    if "opacity" in params:
        raw_opacity = unqualified_attr(fill, "opacity", None)
        # VML fills are opaque unless they state an opacity.
        opacity = 1.0 if raw_opacity is None else vml_opacity(raw_opacity)
        if opacity is None:
            return False
        if not numbers_close(opacity, params["opacity"], VML_OPACITY_TOLERANCE):
            return False
    if "rotation_present" in params:
        rotated = vml_rotation_degrees(unqualified_attr(shape, "style", "")) % 360 != 0
        if rotated != params["rotation_present"]:
            return False
    if "contains_picture" in params and bool(
        descendants(shape, "imagedata") or descendants(shape, "blip")
    ) != params["contains_picture"]:
        return False
    return True


def vml_style_properties(style: object) -> dict[str, str]:
    """The properties of a VML CSS style attribute, keyed by lower-case name."""
    properties: dict[str, str] = {}
    for declaration in str(style or "").split(";"):
        name, separator, value = declaration.partition(":")
        if separator:
            properties[name.strip().lower()] = value.strip()
    return properties


def vml_font_family(value: str) -> str:
    """The first family a CSS ``font-family`` names, its quotes removed."""
    first = value.split(",", 1)[0].strip()
    return first.strip("'\"").strip()


VML_LENGTH = re.compile(r"([+-]?[0-9]*\.?[0-9]+)\s*(pt|px|in|cm|mm|pc)?", re.IGNORECASE)
"""A CSS length as VML writes one; a bare number is in points, the unit
Word writes a watermark's text size in."""

VML_POINTS_PER_UNIT = {"pt": 1.0, "px": 0.75, "in": 72.0, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12.0}


def vml_length_points(value: str) -> float | None:
    """A CSS length in points, or None when it is not one."""
    match = VML_LENGTH.fullmatch(value.strip())
    if match is None:
        return None
    return float(match.group(1)) * VML_POINTS_PER_UNIT[(match.group(2) or "pt").lower()]


VML_NAMED_COLORS = {
    "black": "000000",
    "silver": "C0C0C0",
    "gray": "808080",
    "white": "FFFFFF",
    "maroon": "800000",
    "red": "FF0000",
    "purple": "800080",
    "fuchsia": "FF00FF",
    "green": "008000",
    "lime": "00FF00",
    "olive": "808000",
    "yellow": "FFFF00",
    "navy": "000080",
    "blue": "0000FF",
    "teal": "008080",
    "aqua": "00FFFF",
}
"""The sixteen colour names VML reads, with the RGB each paints."""

VML_HEX_COLOR = re.compile(r"#?([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})")


def vml_color_rgb(value: object) -> str:
    """A VML colour as six hex digits, or "" when it is not one VML reads.

    A colour is a name from :data:`VML_NAMED_COLORS`, ``#rrggbb`` or
    ``#rgb``; Word follows it with a bracketed palette index
    (``#bfbfbf [2412]``), which does not change the colour.
    """
    text = str(value or "").split("[", 1)[0].strip()
    named = VML_NAMED_COLORS.get(text.lower())
    if named:
        return named
    match = VML_HEX_COLOR.fullmatch(text)
    if match is None:
        return ""
    digits = match.group(1).upper()
    return digits if len(digits) == 6 else "".join(digit * 2 for digit in digits)


VML_FALSE_VALUES = frozenset({"f", "false", "0", "off"})


def vml_fill_rgb(shape: ET.Element, fill: ET.Element | None) -> str:
    """The colour a VML shape fills its text with, or "" when it paints none.

    A ``v:fill`` child's ``color`` states it where given, the shape's
    ``fillcolor`` otherwise, and white -- the VML default -- when neither
    does. ``filled`` or the fill's ``on`` turned off paints nothing.
    """
    if unqualified_attr(shape, "filled", "").strip().lower() in VML_FALSE_VALUES:
        return ""
    if unqualified_attr(fill, "on", "").strip().lower() in VML_FALSE_VALUES:
        return ""
    stated = unqualified_attr(fill, "color", None) or unqualified_attr(shape, "fillcolor", None)
    return VML_NAMED_COLORS["white"] if stated is None else vml_color_rgb(stated)


VML_ROTATION = re.compile(r"(?:^|;)\s*rotation\s*:\s*([+-]?[0-9.]+)\s*(fd)?\s*(?:;|$)", re.IGNORECASE)
"""The ``rotation`` property of a VML shape's CSS style, in degrees or in
the ``fd`` unit of 1/65536 degree."""


def vml_rotation_degrees(style: object) -> float:
    """The angle a VML style turns its shape by; no or an unreadable rotation is 0."""
    match = VML_ROTATION.search(str(style or ""))
    if match is None:
        return 0.0
    try:
        value = float(match.group(1))
    except ValueError:
        return 0.0
    return value / 65536.0 if match.group(2) else value


VML_OPACITY_TOLERANCE = 0.025
"""How far a VML fill opacity may lie from the stated one. LibreOffice writes
most opacities a hundredth lower each time it saves them (0.14 as 0.13, then
0.12; 0.15 as 0.14), whether Word or LibreOffice made the watermark, while a
quarter, a half and three quarters keep. So a correct answer LibreOffice
saved, opened again and saved once more may have lost two hundredths, and
opacities closer than two hundredths and a half are not told apart."""


WORDPROCESSING_SHAPE_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
DRAWINGML_ROTATION_UNITS = 60000 * 360
"""A full turn in the 60000ths of a degree ``a:xfrm/@rot`` is stored in."""
EMUS_PER_TWIP = 635
"""The English Metric Units in one twip."""
DRAWINGML_ALPHA_UNITS = 100000
"""Full transparency in the thousandths of a percent ``w14:alpha`` is stored in."""
POINT_SIZE = re.compile(r"\s*([0-9]+(?:\.[0-9]+)?)\s*(?:pt)?\s*", re.IGNORECASE)
"""A watermark size token: a number of points, optionally suffixed ``pt``."""


def wordart_watermarks(root: ET.Element | None) -> list[tuple[ET.Element, ET.Element]]:
    """DrawingML WordArt shapes laid behind the page text, each with the ``wp:anchor`` placing it.

    This is a text watermark as DrawingML writes it, and the form LibreOffice
    saves a VML text watermark in: a ``wps:wsp`` text box whose body warps
    its text (``a:prstTxWarp``), anchored with ``behindDoc`` so the page's
    text runs over it. A text box in front of the text, or one without the
    text warp, is ordinary header content.
    """
    result: list[tuple[ET.Element, ET.Element]] = []
    for anchor in word_effective_elements(root, {"anchor"}):
        if anchor.tag != f"{{{WORDPROCESSING_DRAWING_NS}}}anchor" or unqualified_attr(
            anchor, "behindDoc", ""
        ).strip() not in {"1", "true"}:
            continue
        for shape in word_effective_elements(anchor, {"wsp"}):
            body = first_child(shape, "bodyPr", ns=WORDPROCESSING_SHAPE_NS)
            if shape.tag == f"{{{WORDPROCESSING_SHAPE_NS}}}wsp" and first_child(
                body, "prstTxWarp", ns=DRAWINGML_NS
            ) is not None:
                result.append((anchor, shape))
    return result


def wordart_text_fill(run: ET.Element) -> ET.Element | None:
    """The solid colour a run's ``w14:textFill`` paints its text with."""
    fill = first_child(
        first_child(first_child(run, "rPr", ns=WORDPROCESSINGML_NS), "textFill", ns=WORD_2010_NS),
        "solidFill",
        ns=WORD_2010_NS,
    )
    return next(
        (child for child in fill if child.tag.startswith(f"{{{WORD_2010_NS}}}")),
        None,
    ) if fill is not None else None


def wordart_run_matches(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
    params: Mapping[str, object],
) -> bool:
    """Check the stated font, size, colour and opacity on one WordArt run.

    The text colour is the run's ``w14:textFill`` where it states a solid
    RGB colour and otherwise its ``w:color`` as Word and LibreOffice both
    paint it (:func:`~.word_dom.word_run_shown_color`); the opacity is what
    the fill's ``w14:alpha`` transparency leaves, fully opaque when it
    states none.
    """
    text = word_element_display_text(run)
    if "font" in params:
        slot = "ascii" if text.isascii() else "east_asia"
        if not compare_font(word_run_font(doc, run, slot, paragraph), str(params["font"])):
            return False
    if "font_size" in params:
        size = POINT_SIZE.fullmatch(str(params["font_size"]))
        if size is None or not numbers_close(
            word_run_size(doc, run, paragraph), float(size.group(1)), POINT_TOLERANCE
        ):
            return False
    fill = wordart_text_fill(run)
    if "fill_color" in params:
        if fill is not None:
            actual = ns_attr(fill, WORD_2010_NS, "val", "") if local_name(fill.tag) == "srgbClr" else ""
        else:
            actual = word_run_shown_color(doc, run, paragraph) or ""
        wanted_color = str(params["fill_color"])
        if not compare_color(actual, vml_color_rgb(wanted_color) or wanted_color):
            return False
    if "opacity" in params:
        alpha = first_child(fill, "alpha", ns=WORD_2010_NS)
        transparency = (
            word_decimal_number_value(ns_attr(alpha, WORD_2010_NS, "val", ""))
            if alpha is not None
            else 0
        )
        if transparency is None or not numbers_close(
            1 - transparency / DRAWINGML_ALPHA_UNITS, params["opacity"], FRACTION_TOLERANCE
        ):
            return False
    return True


def wordart_watermark_matches(
    doc: OpenXmlPackage,
    shape: ET.Element,
    params: Mapping[str, object],
) -> bool:
    """Check all stated watermark properties on one DrawingML WordArt shape.

    The text is what the shape's text box shows, every run of it has to
    carry the stated font, size, colour and opacity, and the rotation is the
    shape's ``a:xfrm/@rot``.
    """
    content = first_child(
        first_child(shape, "txbx", ns=WORDPROCESSING_SHAPE_NS),
        "txbxContent",
        ns=WORDPROCESSINGML_NS,
    )
    runs = [group[0] for group in word_element_text_run_groups(content, "", doc)]
    if not runs:
        return False
    expected_text = params.get("expected_text", "")
    if expected_text and not visible_text_matches(
        "\n".join(word_element_display_text(paragraph, doc) for paragraph in descendants(content, "p")),
        expected_text,
        params.get("text_comparison", "contains"),
        params.get("case_sensitive", True),
        params.get("ignore_whitespace", False),
    ):
        return False
    if not all(wordart_run_matches(doc, run, paragraph, params) for run, paragraph in runs):
        return False
    if "rotation_present" in params:
        transform = first_child(
            first_child(shape, "spPr", ns=WORDPROCESSING_SHAPE_NS), "xfrm", ns=DRAWINGML_NS
        )
        rotation = word_decimal_number_value(unqualified_attr(transform, "rot", "0"))
        rotated = rotation is not None and rotation % DRAWINGML_ROTATION_UNITS != 0
        if rotated != params["rotation_present"]:
            return False
    if "contains_picture" in params and bool(descendants(shape, "blip")) != params["contains_picture"]:
        return False
    return True


def anchor_vertical_middle_emu(anchor: ET.Element, section_properties: ET.Element | None) -> float | None:
    """How far down the page the middle of an anchored drawing sits, in EMUs.

    The position is ``wp:positionV`` -- an alignment or an offset from the
    page, the margin, the top or bottom margin, or the header paragraph it
    is anchored in, whose top is taken at the header distance
    (``w:pgMar/@w:header``) -- or ``wp:simplePos`` when ``simplePos`` is on.
    None when the section geometry or the position cannot be read.
    """
    page_size = first_child(section_properties, "pgSz", ns=WORDPROCESSINGML_NS)
    margins = first_child(section_properties, "pgMar", ns=WORDPROCESSINGML_NS)
    lengths = [
        word_decimal_number_value(ns_attr(element, WORDPROCESSINGML_NS, name, ""))
        for element, name in ((page_size, "h"), (margins, "top"), (margins, "bottom"), (margins, "header"))
    ]
    extent = word_decimal_number_value(
        unqualified_attr(first_child(anchor, "extent", ns=WORDPROCESSING_DRAWING_NS), "cy", "")
    )
    if None in lengths or extent is None:
        return None
    height, top, bottom, header = (abs(value) * EMUS_PER_TWIP for value in lengths)
    if unqualified_attr(anchor, "simplePos", "").strip() in {"1", "true"}:
        offset = word_decimal_number_value(
            unqualified_attr(first_child(anchor, "simplePos", ns=WORDPROCESSING_DRAWING_NS), "y", "")
        )
        return None if offset is None else offset + extent / 2
    position = first_child(anchor, "positionV", ns=WORDPROCESSING_DRAWING_NS)
    frames = {
        "page": (0.0, height),
        "margin": (top, height - top - bottom),
        "topMargin": (0.0, top),
        "bottomMargin": (height - bottom, bottom),
        "paragraph": (header, None),
        "line": (header, None),
    }
    frame = frames.get(unqualified_attr(position, "relativeFrom", ""))
    if frame is None:
        return None
    origin, span = frame
    align = first_child(position, "align", ns=WORDPROCESSING_DRAWING_NS)
    if align is not None:
        share = {"top": 0.0, "center": 0.5, "bottom": 1.0}.get((align.text or "").strip())
        if share is None or span is None:
            return None
        return origin + (span - extent) * share + extent / 2
    offset_element = first_child(position, "posOffset", ns=WORDPROCESSING_DRAWING_NS)
    offset = word_decimal_number_value(offset_element.text or "") if offset_element is not None else None
    return None if offset is None else origin + offset + extent / 2


def picture_watermarks(
    doc: OpenXmlPackage,
    path: str,
    sections: Sequence[ET.Element | None],
) -> list[ET.Element]:
    """DrawingML pictures a header lays behind the body text of its pages.

    This is a picture watermark as LibreOffice writes one, authoring it or
    saving Word's VML picture watermark: a ``wp:anchor`` with ``behindDoc``
    holding a picture that draws an image, placed so that its middle falls
    on the body text area of a page showing the header -- between the top
    and bottom margins (:func:`anchor_vertical_middle_emu`). A logo in front
    of the text, inline, or kept within the header band is ordinary header
    content.
    """
    result: list[ET.Element] = []
    for anchor in word_effective_elements(doc.xml(path), {"anchor"}):
        if anchor.tag != f"{{{WORDPROCESSING_DRAWING_NS}}}anchor" or unqualified_attr(
            anchor, "behindDoc", ""
        ).strip() not in {"1", "true"}:
            continue
        if not any(
            word_element_shows_image(doc, path, blip)
            for picture in word_drawing_picture_elements(anchor)
            for blip in word_effective_elements(picture, {"blip"})
        ):
            continue
        for properties in sections:
            middle = anchor_vertical_middle_emu(anchor, properties)
            page_size = first_child(properties, "pgSz", ns=WORDPROCESSINGML_NS)
            margins = first_child(properties, "pgMar", ns=WORDPROCESSINGML_NS)
            height, top, bottom = (
                word_decimal_number_value(ns_attr(element, WORDPROCESSINGML_NS, name, ""))
                for element, name in ((page_size, "h"), (margins, "top"), (margins, "bottom"))
            )
            if middle is None or None in (height, top, bottom):
                continue
            if abs(top) * EMUS_PER_TWIP < middle < (height - abs(bottom)) * EMUS_PER_TWIP:
                result.append(anchor)
                break
    return result


PICTURE_WATERMARK_PARAMS = frozenset(
    {"part_kind", "section_index", "section_indexes", "text", "occurrence", "reference_types", "contains_picture", "rotation_present"}
)
"""The parameters a picture watermark can answer; text, font, fill and
opacity describe a text watermark."""


def picture_watermark_matches(anchor: ET.Element, params: Mapping[str, object]) -> bool:
    """Check the stated picture and rotation expectations on one picture watermark."""
    if not set(params) <= PICTURE_WATERMARK_PARAMS:
        return False
    if "rotation_present" in params:
        rotations = [
            word_decimal_number_value(unqualified_attr(transform, "rot", "0"))
            for transform in descendants(anchor, "xfrm")
        ]
        rotated = any(
            rotation is not None and rotation % DRAWINGML_ROTATION_UNITS != 0 for rotation in rotations
        )
        if rotated != params["rotation_present"]:
            return False
    return True


def part_watermarks(
    doc: OpenXmlPackage,
    path: str,
    sections: Sequence[ET.Element | None],
) -> list[tuple[str, ET.Element, ET.Element]]:
    """The watermarks one header part draws on the pages of ``sections`` (``w:sectPr``), as ``(kind, frame, shape)``.

    A watermark is a VML shape (:func:`watermark_shapes`, kind ``vml``), a
    DrawingML WordArt shape behind the text (:func:`wordart_watermarks`,
    ``wordart``) or a DrawingML picture behind the body text
    (:func:`picture_watermarks`, ``picture``), drawn on the page
    (:func:`frame_shown`): one hidden, too small to see, placed wholly off
    the page, or painting nothing -- its letters or image wholly
    transparent, or white on the white page -- is no watermark anybody
    sees. ``frame`` is what places it: the VML shape itself, carried by the
    ``v:group`` it may sit in, or the ``wp:anchor``.
    """
    root = doc.xml(path)
    visible = part_pages(doc, path)
    parents = {child: parent for parent in root.iter() for child in parent} if root is not None else {}
    found = [
        ("vml", shape, shape) for shape in watermark_shapes(root) if frame_shown(doc, path, shape, visible, parents)
    ]
    found += [
        ("wordart", anchor, shape)
        for anchor, shape in wordart_watermarks(root)
        if frame_shown(doc, path, anchor, visible)
    ]
    found += [
        ("picture", anchor, anchor)
        for anchor in picture_watermarks(doc, path, sections)
        if frame_shown(doc, path, anchor, visible)
    ]
    return found


def part_watermark_holds(
    doc: OpenXmlPackage,
    path: str,
    sections: Sequence[ET.Element | None],
    params: Mapping[str, object],
) -> bool:
    """Whether one watermark a header part draws (:func:`part_watermarks`) has every stated property.

    A DrawingML picture watermark answers only ``contains_picture`` true and
    ``rotation_present`` (:func:`picture_watermark_matches`), each alone or
    together, as Word's VML picture watermark it is saved from does.
    """
    for kind, _frame, shape in part_watermarks(doc, path, sections):
        if kind == "vml" and watermark_shape_matches(shape, params):
            return True
        if kind == "wordart" and wordart_watermark_matches(doc, shape, params):
            return True
        if (
            kind == "picture"
            and params.get("contains_picture", True) is True
            and picture_watermark_matches(shape, params)
        ):
            return True
    return False


def watermark_objects(
    doc: OpenXmlPackage,
    path: str,
    sections: Sequence[ET.Element | None],
) -> list[SeenObject]:
    """Every object of one header part as :func:`selected_parts_objects_outgrow_seed` counts it for a watermark rule.

    Each picture, shape or text box counts, each object of a group on its
    own (:func:`frame_leaves`) -- a copy of the watermark grouped with the
    original is a second watermark -- read (level 1) when it is a watermark
    drawn on the page (:func:`part_watermarks`), so that an original
    watermark hidden, emptied or turned into ordinary header content still
    counts beside a copy when it says or draws what it did.
    """
    entries = part_watermarks(doc, path, sections)
    drawn = {id(node) for _kind, frame, shape in entries for node in (frame, shape)}
    pictures = {id(frame) for kind, frame, _shape in entries if kind == "picture"}
    objects = []
    for element in part_objects(doc, path):
        for frame in object_frames(element):
            for leaf in frame_leaves(frame):
                text, media = frame_identity(doc, path, leaf)
                level = any(id(node) in drawn for node in leaf.iter()) or (
                    id(frame) in pictures and leaf_paints(doc, path, frame, leaf)
                )
                objects.append(SeenObject(int(level), "drawing", text=text, media=media))
    return objects


def word_header_watermark_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check text, style, fill, opacity, rotation, or picture content.

    A watermark is a VML shape, a DrawingML WordArt shape behind the text, or
    a DrawingML picture behind the body text, drawn on the page
    (:func:`part_watermarks`); each shows across the page on every page the
    header heads. A picture watermark answers only ``contains_picture`` and
    ``rotation_present``.

    Where the selected headers hold more watermarks than the seed's did
    (:func:`selected_parts_objects_outgrow_seed`), the original counted when
    it is kept hidden, emptied or made ordinary header content, which one
    the task means is unsettled -- a watermark carrying the asked text added
    beside the unchanged original would answer for it -- and the rule holds
    in neither direction.
    """
    params = rule.params
    shown: dict[int, dict[str, list[ET.Element | None]]] = {}

    def showing(package: OpenXmlPackage) -> dict[str, list[ET.Element | None]]:
        """Each selected header of ``package``, with the ``w:sectPr`` of the selected sections it heads."""
        if id(package) not in shown:
            sections = word_sections(package)
            shown[id(package)] = {
                path: [sections[index - 1]["sectPr"] for index in indexes]
                for path, indexes in selected_part_sections(package, params).items()
            }
        return shown[id(package)]

    if selected_parts_objects_outgrow_seed(
        doc,
        lambda package: list(showing(package)),
        lambda package, path: part_watermark_holds(package, path, showing(package)[path], params),
        lambda package, path: watermark_objects(package, path, showing(package)[path]),
    ):
        return False
    return any(part_watermark_holds(doc, path, sections, params) for path, sections in showing(doc).items())


# ---------------------------------------------------------------------------
# Rule checks: each holds as Word and as LibreOffice show the first pages
# ---------------------------------------------------------------------------


def check_word_header_footer_part(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_footer_part_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_footer_part_holds(doc, rule))


def check_word_header_footer_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_footer_text_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_footer_text_holds(doc, rule))


def check_word_header_footer_field(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_footer_field_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_footer_field_holds(doc, rule))


def check_word_header_footer_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_footer_font_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_footer_font_holds(doc, rule))


def check_word_header_footer_paragraph(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_footer_paragraph_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_footer_paragraph_holds(doc, rule))


def check_word_header_drawing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_drawing_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_drawing_holds(doc, rule))


def check_word_header_watermark(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_header_watermark_holds` as both applications head the first pages (:func:`holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_header_watermark_holds(doc, rule))


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_header_footer_part", check_word_header_footer_part),
    RuleSpec("word_header_footer_text", check_word_header_footer_text),
    RuleSpec("word_header_footer_field", check_word_header_footer_field),
    RuleSpec("word_header_footer_font", check_word_header_footer_font),
    RuleSpec("word_header_footer_paragraph", check_word_header_footer_paragraph),
    RuleSpec("word_header_drawing", check_word_header_drawing),
    RuleSpec("word_header_watermark", check_word_header_watermark),
]


# How a shape paints its fill and outline is read as the Word drawing rules read
# it. Those rules use this module's VML colours (:func:`vml_color_rgb`) when they
# load, so they are imported once everything here is defined.
from .drawing_picture import (  # noqa: E402
    WORD_DML_FILLS,
    WORD_DML_LINE_FILLS,
    WordDrawnShape,
    dml_fill_paint,
    dml_transform,
    drawn_shapes,
    first_fill,
    paint_shown,
    shape_is_open_path,
    shape_layer_shown,
    solid_paint_colors,
    style_reference,
    theme_format_entry,
    vml_coordinate,
    vml_layer_shown,
    vml_opacity,
    vml_shape_type,
    vml_switch_on,
)
