#!/usr/bin/env python3
"""Word page and section rules.

The rules in this module share one section selector and one set of units.
``section_index`` is one-based and accepts negative indexes, while ``text``
and ``occurrence`` select the section containing a paragraph. With no
selector, assertions search every section; rules that describe the final
section declare ``section_index=-1`` explicitly.

Lengths are expressed as centimeters, points, or twips; column widths also
accept characters. Section properties are read directly from ``w:sectPr``;
Word defaults are applied only where the file format defines one, such as
portrait orientation, one column and horizontal text.

A setting counts where Word shows it: the page is laid out from its width and
height, not from the ``w:orient`` label, and the page background is shown
only when the settings part turns on ``w:displayBackgroundShape``.
"""
from __future__ import annotations

import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections.abc import Callable, Mapping, Sequence

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    Compare,
    compare_number,
    first_child,
    first_descendant,
    local_name,
    ns_attr,
    numbers_close,
    OpenXmlPackage,
    TWIPS_PER_CENTIMETER,
    TWIPS_PER_POINT,
    unqualified_attr,
    word_decimal_number_value,
    word_on_off_value,
    word_signed_twips_measure_value,
    word_twips_measure_value,
    WORDPROCESSING_DRAWING_NS,
    WORDPROCESSINGML_NS,
)
from ..rules_common import (
    stated_choice,
    CENTIMETER_TOLERANCE,
    CHARACTER_TOLERANCE,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleAdapter,
    RuleSpec,
    SeenObject,
    compare_color,
    norm_key,
)
from .word_dom import (
    effective_tab_stops,
    word_border_drawn,
    word_effective_elements,
    word_element_shown_color,
    word_expected_color,
    word_field_name,
    word_field_switch_arguments,
    word_field_hidden,
    word_property_on,
    word_run_character_text,
    word_run_hidden_test,
    word_text_direction_key,
    word_shown_text_direction,
    WordSection,
    WORD_AUTOMATIC_COLOR,
    word_alignment_key,
    WORD_DEFAULT_RUN_POINTS,
    word_default_style,
    word_doc_default_run_size,
    word_element_field_code_list,
    word_field_code_present,
    word_paragraph_justification,
    word_paragraph_property_sources,
    word_paragraph_runs,
    word_part_field_code_list,
    word_resolved_attributes,
    word_resolved_element,
    word_run_size,
    word_section_reference_part_path,
    word_select_section_indexes,
    word_select_sections as select_sections,
    word_sections,
    word_shown_children,
    word_style_run_size,
)
from .header_footer import (
    holds_as_both_show_first_pages,
    paragraph_field_codes,
    part_run_drawn_test,
    part_selector_is_valid,
    part_shows_content,
    part_shown_content,
    section_part_path,
    selected_parts_objects_outgrow_seed,
    vml_style_properties,
)


LENGTH_TOLERANCES = {
    "twips": 1.0,
    "points": POINT_TOLERANCE,
    "centimeters": CENTIMETER_TOLERANCE,
    "characters": CHARACTER_TOLERANCE,
}


def section_properties(section: WordSection | None) -> ET.Element | None:
    """Return one selected section's properties."""
    return section["sectPr"] if section is not None else None


def measure_twips(raw: object, unit: str) -> float | None:
    """Convert an OOXML length to the requested unit.

    A ``w:w``, ``w:pgMar`` distance or like length is whole twips or a
    universal measure Word and LibreOffice both read (``29.7cm``, ``72pt``,
    ``1in``), and may be negative for a margin that overlaps the edge
    (:func:`~.ooxml.word_signed_twips_measure_value`). A caller that has
    already resolved a length to a number of twips passes it as one.
    """
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        twips: float | None = float(raw)
    else:
        measure = word_signed_twips_measure_value(raw)
        twips = None if measure is None else float(measure)
    if twips is None:
        return None
    divisors = {
        "twips": 1.0,
        "points": TWIPS_PER_POINT,
        "centimeters": TWIPS_PER_CENTIMETER,
    }
    if unit not in divisors:
        return None
    return twips / divisors[unit]


def measure_matches(
    actual: float | None,
    expected: float,
    unit: str,
    comparison: str = "equals",
) -> bool:
    """Compare one length in an explicit unit."""
    return actual is not None and compare_number(
        actual,
        expected,
        Compare(comparison),
        LENGTH_TOLERANCES[unit],
    )


def page_orientation(section: WordSection) -> str:
    """Return portrait or landscape for one section.

    Word and LibreOffice lay a page out from ``w:w`` and ``w:h``; ``w:orient``
    only labels the page for the printer, so a landscape label on a page
    taller than wide is still a portrait page.
    """
    page_size = first_child(section_properties(section), "pgSz", ns=WORDPROCESSINGML_NS)
    width = word_signed_twips_measure_value(ns_attr(page_size, WORDPROCESSINGML_NS, "w", ""))
    height = word_signed_twips_measure_value(ns_attr(page_size, WORDPROCESSINGML_NS, "h", ""))
    return "landscape" if width is not None and height is not None and width > height else "portrait"


# ---------------------------------------------------------------------------
# Page margins, section starts, orientation, and page relationships
# ---------------------------------------------------------------------------


HEADER_FOOTER_DISTANCES = {"top": "header", "bottom": "footer"}
"""The ``w:pgMar`` distance LibreOffice shows as the top and bottom margin
of a page carrying a header or footer, named as that kind of part is."""


def section_has_part(doc: OpenXmlPackage, section_index: int, part_kind: str) -> bool:
    """Whether the pages of a section carry a header (or footer) part, stated or inherited."""
    return any(
        (path := word_section_reference_part_path(doc, section_index, part_kind, reference_type))
        and doc.has(path)
        for reference_type in ("default", "first", "even")
    )


def check_word_page_margin(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected section has the expected page-margin value.

    Word's top and bottom margins are where the body starts and ends
    (``w:top``, ``w:bottom``). On a page with a header LibreOffice's Top
    margin is instead the header's distance from the edge (``w:header``),
    the body starting below the header: its Top 2.5 cm with a header saves
    ``w:header`` 2.5 cm and ``w:top`` 2.5 cm plus the header's height and
    spacing, and it shows any file's ``w:header`` as its Top margin. Both
    are the margin a user sets and sees, so on a section with a header
    (footer) the top (bottom) margin is either reading.

    ``not_equals`` asks that the margin is no longer the stated one, so it
    has to hold in every selected section and for each reading: one section
    with another margin does not change the pages the others lay out.
    """
    params = rule.params
    side = params["side"]
    unit = params["unit"]
    comparison = params.get("comparison", "equals")
    sections = word_sections(doc)

    def holds(index: int) -> bool:
        margins = first_child(section_properties(sections[index - 1]), "pgMar", ns=WORDPROCESSINGML_NS)
        names = [side]
        distance = HEADER_FOOTER_DISTANCES.get(side)
        if distance and section_has_part(doc, index, distance):
            names.append(distance)
        readings = [
            measure_matches(
                measure_twips(ns_attr(margins, WORDPROCESSINGML_NS, name, None), unit),
                params["expected"],
                unit,
                comparison,
            )
            for name in names
        ]
        return all(readings) if comparison == "not_equals" else any(readings)

    indexes = word_select_section_indexes(doc, params)
    if comparison == "not_equals":
        return bool(indexes) and all(holds(index) for index in indexes)
    return any(holds(index) for index in indexes)


def check_word_mirror_margins(doc: OpenXmlPackage) -> bool:
    """The document enables mirror margins; ``w:val="0"`` turns them off."""
    return word_property_on(first_descendant(doc.xml("word/settings.xml"), "mirrorMargins"))


def check_word_section_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The document has exactly the expected number of sections."""
    return len(word_sections(doc)) == rule.params["expected_count"]


def word_section_title_page_holds(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected section gives its first page its own header and footer.

    This is the "different first page" box, counted where it shows: the
    first page's header or footer has to differ from the one the other pages
    carry (:func:`title_page_changes_first_page`). A box ticked in a section
    whose pages have no header or footer to vary leaves every page as it was,
    so it does not answer a task asking for it; unticking is read from the
    box alone, and has to hold in every selected section.
    """
    expected = rule.params.get("expected_present", True)
    if type(expected) is not bool:
        return False
    sections = word_sections(doc)
    indexes = word_select_section_indexes(doc, rule.params)

    def ticked(index: int) -> bool:
        return word_property_on(
            first_child(section_properties(sections[index - 1]), "titlePg", ns=WORDPROCESSINGML_NS)
        )

    if not expected:
        return bool(indexes) and not any(ticked(index) for index in indexes)
    return any(ticked(index) and title_page_changes_first_page(doc, index) for index in indexes)


def part_has_content(doc: OpenXmlPackage, path: str) -> bool:
    """Whether a header or footer part shows anything on the page.

    That is :func:`part_shows_content`: text, a field -- whose result shows
    even before one is stored, as a PAGE field python-docx code writes still
    prints the page number -- or a picture, shape, text box, watermark or
    embedded object. A header holding only Word's watermark shape still
    marks every page it heads.
    """
    return bool(path) and doc.has(path) and part_shows_content(doc, path)


def title_page_changes_first_page(doc: OpenXmlPackage, section_index: int) -> bool:
    """Whether a section's first page shows another header or footer than its other pages.

    The first page carries the section's first-page part, which a section
    stating none inherits as Word or as LibreOffice shows it
    (:func:`~.header_footer.section_part_path`), and the other pages its
    default part. They differ when they show different content
    (:func:`~.header_footer.part_shown_content`): two parts that show the
    same text, fields and pictures look the same page to page even when they
    are stored apart, which is what ticking "different first page" in Writer
    leaves -- it copies the body header into the first-page part -- and does
    not make a title page. A field's own cached result is left out of the
    comparison, so a copied PAGE field is not a difference. Two empty parts,
    or a first page sharing the default part, also look the same.
    """
    for kind in ("header", "footer"):
        first = section_part_path(doc, section_index, kind, "first")
        default = section_part_path(doc, section_index, kind, "default")
        if part_shown_content(doc, first) != part_shown_content(doc, default):
            return True
    return False


def check_word_section_orientation(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected section has the requested portrait or landscape orientation."""
    expected = norm_key(rule.params["expected_orientation"])
    return any(page_orientation(section) == expected for section in select_sections(doc, rule.params))


SECTION_START_TYPES = {
    "continuous": "continuous",
    "nextpage": "nextPage",
    "oddpage": "oddPage",
    "evenpage": "evenPage",
}


def section_start_key(value: object) -> str:
    """Normalize a Word section-start type."""
    text = str(value or "").strip()
    return SECTION_START_TYPES.get(norm_key(text), SECTION_START_TYPES.get(text, text))


def check_word_section_start(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected section starts with the requested break type.

    The first section has nothing before it to break from, so no start type
    on it changes where anything is laid out, and it never matches.
    """
    expected = section_start_key(rule.params["expected_type"])
    sections = word_sections(doc)
    for index in word_select_section_indexes(doc, rule.params):
        if index == 1:
            continue
        section = sections[index - 1]
        kind = ns_attr(first_child(section_properties(section), "type", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "nextPage")
        if kind == expected:
            return True
    return False


# ---------------------------------------------------------------------------
# Columns, grids, and line numbering
# ---------------------------------------------------------------------------


def section_columns(section: WordSection) -> ET.Element | None:
    """Return the direct column settings of a section."""
    return first_child(section_properties(section), "cols", ns=WORDPROCESSINGML_NS)


COLUMN_SPACING_DEFAULT_TWIPS = 720
"""The gap ``w:cols`` leaves between columns when it states no ``w:space``:
half an inch, the schema default Word and LibreOffice both lay out."""


def columns_equal_width(columns: ET.Element | None) -> bool:
    """Whether a section lays its columns out at one width.

    A stated ``w:equalWidth`` decides. Unstated, the columns are equal unless
    ``w:col`` children give them their own widths: LibreOffice lays such a
    section out from the children, and Word writes ``w:equalWidth="0"``
    beside them, so an unstated switch with children means unequal columns.
    """
    if columns is None:
        return True
    raw = ns_attr(columns, WORDPROCESSINGML_NS, "equalWidth", None)
    if raw is not None:
        return word_on_off_value(raw)
    return not child_elements(columns, "col", ns=WORDPROCESSINGML_NS)


def column_spacing_twips(columns: ET.Element) -> float | None:
    """The gap between a section's equal columns, in twips, or None when unreadable.

    ``w:cols/@w:space`` holds it, :data:`COLUMN_SPACING_DEFAULT_TWIPS` when
    unstated. Unequal columns are spaced by their own ``w:col/@w:space``
    instead (:func:`unequal_column_gaps_twips`).
    """
    raw = ns_attr(columns, WORDPROCESSINGML_NS, "space", None)
    if raw is None:
        return float(COLUMN_SPACING_DEFAULT_TWIPS)
    spacing = word_twips_measure_value(raw)
    return float(spacing) if spacing is not None else None


def unequal_column_gaps_twips(columns: ET.Element) -> list[float | None]:
    """The gaps after each but the last of a section's unequal columns, in twips.

    With ``w:equalWidth`` off each ``w:col`` states the space after it, and
    ``w:cols/@w:space`` is not laid out; a ``w:col`` stating no space leaves
    none. An unreadable value is None.
    """
    gaps: list[float | None] = []
    for column in child_elements(columns, "col", ns=WORDPROCESSINGML_NS)[:-1]:
        raw = ns_attr(column, WORDPROCESSINGML_NS, "space", None)
        spacing = 0 if raw is None else word_twips_measure_value(raw)
        gaps.append(float(spacing) if spacing is not None else None)
    return gaps


def column_count(columns: ET.Element | None) -> int:
    """Return the effective number of columns, defaulting to one."""
    explicit = word_decimal_number_value(ns_attr(columns, WORDPROCESSINGML_NS, "num", ""))
    if explicit is not None:
        return explicit
    children = child_elements(columns, "col", ns=WORDPROCESSINGML_NS)
    return len(children) if children else 1


def word_gutter_at_top(doc: OpenXmlPackage) -> bool:
    """Whether the binding gutter sits at the top of the page.

    ``w:gutterAtTop`` in ``word/settings.xml`` puts the gutter above the text,
    so it narrows the page height rather than the text width; absent, the
    gutter is on the inside edge and comes out of the width.
    """
    return word_property_on(
        first_child(doc.xml("word/settings.xml"), "gutterAtTop", ns=WORDPROCESSINGML_NS)
    )


def section_gutter_twips(doc: OpenXmlPackage, section: WordSection) -> int:
    """The binding gutter that comes out of a section's text width, in twips.

    ``w:pgMar/@w:gutter`` is a binding margin Word adds on the inside edge and
    takes out of the usable text width, unless ``w:gutterAtTop`` moves it to
    the top of the page (:func:`word_gutter_at_top`), when the width is left
    whole and the height is narrowed instead.
    """
    if word_gutter_at_top(doc):
        return 0
    margins = first_child(section_properties(section), "pgMar", ns=WORDPROCESSINGML_NS)
    gutter = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "gutter", ""))
    return gutter if gutter is not None and gutter > 0 else 0


def column_width_twips(doc: OpenXmlPackage, section: WordSection, columns: ET.Element, index: int) -> float | None:
    """Return one column width, using explicit widths or equal-width geometry.

    The equal-width geometry subtracts the binding gutter
    (:func:`section_gutter_twips`) along with the margins, since Word lays the
    columns out across the text width that is left, and the gaps between the
    columns (:func:`column_spacing_twips`); the explicit ``w:col/@w:w``
    widths of unequal columns (:func:`columns_equal_width`) are taken as
    written, and ignored when the section lays its columns out equally.
    """
    children = child_elements(columns, "col", ns=WORDPROCESSINGML_NS)
    if children and not columns_equal_width(columns):
        if index < 1 or index > len(children):
            return None
        raw = word_decimal_number_value(ns_attr(children[index - 1], WORDPROCESSINGML_NS, "w", ""))
        return float(raw) if raw is not None else None
    count = column_count(columns)
    if index < 1 or index > count:
        return None
    page_size = first_child(section_properties(section), "pgSz", ns=WORDPROCESSINGML_NS)
    margins = first_child(section_properties(section), "pgMar", ns=WORDPROCESSINGML_NS)
    width = word_decimal_number_value(ns_attr(page_size, WORDPROCESSINGML_NS, "w", ""))
    left = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "left", ""))
    right = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "right", ""))
    spacing = column_spacing_twips(columns)
    if None in (width, left, right, spacing) or count < 1:
        return None
    gutter = section_gutter_twips(doc, section)
    return (width - left - right - gutter - spacing * (count - 1)) / count


COLUMN_EXPECTATION_KEYS = ("expected_count", "separator", "equal_width", "spacing", "column_width")
"""The per-section column expectations, apart from the cross-section presence."""


def column_expectations_hold(doc: OpenXmlPackage, section: WordSection, params: Mapping[str, object]) -> bool:
    """Check every per-section column expectation stated by one rule.

    ``expected_present`` is not read here: it is a cross-section existence
    check (see :func:`check_word_section_columns`), not a property of one
    section. This returns whether a stated per-section expectation was
    examined and held.
    """
    columns = section_columns(section)
    checked = False
    if "expected_count" in params:
        checked = True
        if column_count(columns) != params["expected_count"]:
            return False
    if "separator" in params:
        checked = True
        actual = columns is not None and word_on_off_value(ns_attr(columns, WORDPROCESSINGML_NS, "sep", "false"))
        if actual != params["separator"]:
            return False
    if "equal_width" in params:
        checked = True
        actual = columns is not None and columns_equal_width(columns)
        if actual != params["equal_width"]:
            return False
    if "spacing" in params:
        # A single column has no gap to space, whatever w:space says; and
        # a length given with no unit cannot be read, so it does not hold.
        checked = True
        unit = params.get("spacing_unit", "")
        if columns is None or column_count(columns) < 2:
            return False
        if columns_equal_width(columns) or not child_elements(columns, "col", ns=WORDPROCESSINGML_NS):
            gaps: list[float | None] = [column_spacing_twips(columns)]
        else:
            gaps = unequal_column_gaps_twips(columns) or [None]
        if not all(measure_matches(measure_twips(gap, unit), params["spacing"], unit) for gap in gaps):
            return False
    if "column_width" in params:
        checked = True
        unit = params.get("column_width_unit", "")
        raw_width = column_width_twips(doc, section, columns, params.get("column_index", 1)) if columns is not None else None
        if unit == "characters" and raw_width is not None:
            matches = any(
                measure_matches(raw_width / factor, params["column_width"], unit)
                for factor in (220.0, 210.0)
            )
        else:
            matches = measure_matches(
                measure_twips(raw_width, unit),
                params["column_width"],
                unit,
            )
        if not matches:
            return False
    return checked


def check_word_section_columns(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every stated column expectation holds across the selected sections.

    ``expected_present`` asks whether any selected section is set in columns,
    that is more than one (Word writes ``w:cols`` in every section, a
    single-column one included, so the element itself says nothing). It is a
    cross-section existence check, so its negation requires that none of the
    selected sections is in columns, not merely that one is not: a missing or
    single-column section cannot make "not in columns" pass while another
    section still has columns. Each other expectation holds when some selected
    section meets it.
    """
    params = rule.params
    sections = list(select_sections(doc, params))
    if not sections:
        return False
    if "expected_present" in params:
        in_columns = any(
            column_count(section_columns(section)) > 1 for section in sections
        )
        if in_columns != params["expected_present"]:
            return False
    if not any(key in params for key in COLUMN_EXPECTATION_KEYS):
        return "expected_present" in params
    return any(
        column_expectations_hold(doc, section, params)
        for section in sections
    )


LINE_GRID_TYPES = ("lines", "linesAndChars", "snapToChars")
"""The ``w:docGrid`` types that lay lines out on ``w:linePitch``; the default
type has no document grid, and the pitch beside it changes nothing."""


def check_word_page_grid_lines(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected section's line grid yields the expected line count."""
    params = rule.params
    for section in select_sections(doc, params):
        properties = section_properties(section)
        page_size = first_child(properties, "pgSz", ns=WORDPROCESSINGML_NS)
        margins = first_child(properties, "pgMar", ns=WORDPROCESSINGML_NS)
        grid = first_child(properties, "docGrid", ns=WORDPROCESSINGML_NS)
        height = word_decimal_number_value(ns_attr(page_size, WORDPROCESSINGML_NS, "h", ""))
        top = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "top", ""))
        bottom = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "bottom", ""))
        pitch = word_decimal_number_value(ns_attr(grid, WORDPROCESSINGML_NS, "linePitch", ""))
        if None in (height, top, bottom, pitch) or pitch <= 0:
            continue
        if ns_attr(grid, WORDPROCESSINGML_NS, "type", "") not in LINE_GRID_TYPES:
            continue
        if "grid_type" in params and ns_attr(grid, WORDPROCESSINGML_NS, "type", "") != params["grid_type"]:
            continue
        raw = (height - top - bottom) / pitch
        rounding = params["rounding"]
        actual = math.floor(raw) if rounding == "floor" else round(raw, 1 if rounding == "one_decimal" else 0)
        if actual == params["expected_lines"]:
            return True
    return False


# ---------------------------------------------------------------------------
# Page numbering and footer presentation
# ---------------------------------------------------------------------------


def section_page_start(section: WordSection) -> tuple[bool, int | None]:
    """Whether a section states the number its first page shows, and that number.

    ``(False, None)`` is a section that continues the numbering of the one
    before it; a stated start that is not a number is ``(True, None)``.
    """
    page_number = first_child(section_properties(section), "pgNumType", ns=WORDPROCESSINGML_NS)
    raw = ns_attr(page_number, WORDPROCESSINGML_NS, "start", None)
    if raw is None:
        return False, None
    return True, word_decimal_number_value(raw)


def section_restarts_numbering(index: int, section: WordSection) -> bool | None:
    """Whether a section's page numbers break from counting on, or None when unreadable.

    A later section restarts when it states a start. The first section has
    no numbering before it to continue, and its first page shows 1 either
    way, so a stated start of 1 there changes no page: it restarts only at
    another number.
    """
    stated, start = section_page_start(section)
    if not stated:
        return False
    if start is None:
        return None
    return index > 1 or start != 1


def section_first_page_number(index: int, section: WordSection) -> int | None:
    """The number a section's first page shows, where the section alone decides it.

    That is its stated start, or 1 for a first section stating none; a later
    section stating none continues from pages this rule does not count.
    """
    stated, start = section_page_start(section)
    if stated:
        return start
    return 1 if index == 1 else None


PAGE_FIELD_NUMBER_FORMATS = {
    "arabic": "decimal",
    "arabicdash": "numberInDash",
    "ordinal": "ordinal",
    "cardtext": "cardinalText",
    "ordtext": "ordinalText",
    "hex": "hex",
    "dollartext": "dollarText",
    "circlenum": "decimalEnclosedCircle",
}
"""The ``\\*`` number-format arguments of a PAGE field Word reads in any case,
keyed case-folded, with the ``w:pgNumType/@w:fmt`` token each prints as."""

PAGE_FIELD_CASED_FORMATS = {
    "roman": "lowerRoman",
    "ROMAN": "upperRoman",
    "alphabetic": "lowerLetter",
    "ALPHABETIC": "upperLetter",
}
"""The ``\\*`` number formats whose spelling is the case of the numbers;
another casing (``Roman``) leaves the case unknown."""

LIBREOFFICE_PAGE_FIELD_FORMATS = {
    "Arabic": "decimal",
    "CircleNum": "decimalEnclosedCircle",
    **PAGE_FIELD_CASED_FORMATS,
}
"""The ``\\*`` number formats LibreOffice prints a PAGE field in, by exact
spelling. Any other argument -- ``ARABIC`` included, which is how LibreOffice
itself saves an Arabic field -- leaves the field in the page style's format."""

PAGE_FIELD_TEXT_FORMATS = frozenset({"mergeformat", "charformat", "upper", "lower", "firstcap", "caps"})
"""The ``\\*`` arguments that format a field's text rather than its number."""


def word_page_field_format(arguments: Sequence[str], section_format: str) -> str | None:
    """The format Word prints a PAGE field in, from its ``\\*`` arguments; None when unknown.

    The first number format among the arguments decides, text formats
    aside; with none the field prints in the section's format.
    """
    for argument in arguments:
        if argument in PAGE_FIELD_CASED_FORMATS:
            return PAGE_FIELD_CASED_FORMATS[argument]
        key = argument.casefold()
        if key in PAGE_FIELD_NUMBER_FORMATS:
            return PAGE_FIELD_NUMBER_FORMATS[key]
        if key not in PAGE_FIELD_TEXT_FORMATS:
            return None
    return section_format


def page_field_number_format(instruction: str, section_format: str) -> str | None:
    """The page-number format one PAGE field prints in, or None when unknown.

    A ``\\*`` number-format switch overrides the section's
    ``w:pgNumType/@w:fmt``, but Word and LibreOffice read the switch
    differently: Word takes the first number format among the switches and
    most names in any case (:func:`word_page_field_format`), LibreOffice
    reads only the first ``\\*`` switch and only the names it knows, spelled
    exactly (:data:`LIBREOFFICE_PAGE_FIELD_FORMATS`), and otherwise prints
    the section's format. The field's format is the one both print; where
    they differ -- ``PAGE \\* ARABIC`` over a roman section, or
    ``\\* MERGEFORMAT \\* roman`` -- it is unknown.
    """
    arguments = word_field_switch_arguments(instruction, "*")
    word_format = word_page_field_format(arguments, section_format)
    libreoffice_format = LIBREOFFICE_PAGE_FIELD_FORMATS.get(arguments[0], section_format) if arguments else section_format
    return word_format if word_format == libreoffice_format else None


def section_printed_page_formats(doc: OpenXmlPackage, index: int, section: WordSection) -> list[str | None]:
    """The formats a section's pages print their numbers in.

    Each PAGE field in a header or footer the section shows
    (:func:`~.header_footer.section_part_path`) prints in its own format
    (:func:`page_field_number_format`). A section whose headers and footers
    hold no PAGE field numbers its pages in its ``w:pgNumType/@w:fmt``,
    decimal when unstated, which is what a PAGE or PAGEREF elsewhere shows.
    """
    page_number = first_child(section_properties(section), "pgNumType", ns=WORDPROCESSINGML_NS)
    section_format = ns_attr(page_number, WORDPROCESSINGML_NS, "fmt", "decimal")
    paths: list[str] = []
    for kind in ("header", "footer"):
        for reference_type in FOOTER_REFERENCE_TYPES:
            path = section_part_path(doc, index, kind, reference_type)
            if path and doc.has(path) and path not in paths:
                paths.append(path)
    formats = [
        page_field_number_format(code, section_format)
        for path in paths
        for code in word_part_field_code_list(doc, path)
        if word_field_name(code) == "PAGE"
    ]
    return formats or [section_format]


def word_section_page_number_holds(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Page-number restart, start value, and format on selected sections.

    A restart is read by its effect (:func:`section_restarts_numbering`).
    ``restart`` true, ``start`` and ``format`` hold together in some selected
    section. ``restart`` false asks that the numbering runs on, so no
    selected section may restart it -- one continuing section does not
    unrestart the others -- and an unreadable start fails it. ``format`` is
    the format every page number the section's headers and footers print is
    shown in (:func:`section_printed_page_formats`).
    """
    params = rule.params
    if "restart" in params and not isinstance(params["restart"], bool):
        return False
    sections = word_sections(doc)
    indexes = word_select_section_indexes(doc, params)
    if not indexes:
        return False
    if params.get("restart") is False:
        if not all(section_restarts_numbering(index, sections[index - 1]) is False for index in indexes):
            return False
        if "start" not in params and "format" not in params:
            return True
    for index in indexes:
        section = sections[index - 1]
        checked = False
        if params.get("restart") is True:
            checked = True
            if section_restarts_numbering(index, section) is not True:
                continue
        if "start" in params:
            checked = True
            if section_first_page_number(index, section) != params["start"]:
                continue
        if "format" in params:
            checked = True
            wanted = str(params["format"]).casefold()
            if not all(
                printed is not None and printed.casefold() == wanted
                for printed in section_printed_page_formats(doc, index, section)
            ):
                continue
        if checked:
            return True
    return False


FOOTER_REFERENCE_TYPES = ("first", "even", "default")
"""The footers a section can show, read when a rule selects none of them."""


def selected_footer_paths(doc: OpenXmlPackage, params: Mapping[str, object]) -> list[str]:
    """Return the effective footer parts the section and reference selectors address.

    ``section_index`` or ``text`` selects sections, every section without
    them. ``footer_reference_types`` names which of their footers are read;
    without it, every footer the sections show is, as
    :func:`~.header_footer.section_part_path` resolves each type: the
    first-page footer only under ``w:titlePg``, the even-page one only
    when the settings turn on ``w:evenAndOddHeaders``, and each inherited
    from an earlier section that states it, the first page of a later
    section as Word or as LibreOffice shows it. A footer part no section
    refers to is never shown, so it is never read.
    """
    reference_types = params.get("footer_reference_types") or FOOTER_REFERENCE_TYPES
    paths: list[str] = []
    for index in word_select_section_indexes(doc, params):
        for reference_type in reference_types:
            path = section_part_path(doc, index, "footer", reference_type)
            if path and doc.has(path) and path not in paths:
                paths.append(path)
    return paths


def footer_selector_is_valid(doc: OpenXmlPackage, params: Mapping[str, object]) -> bool:
    """Whether the stated section and footer-type selectors address something.

    A ``section_index`` or ``text`` that resolves to no section is not a
    section without footers (:func:`part_selector_is_valid`), and
    ``footer_reference_types``, when stated, has to list footer types.
    """
    if not part_selector_is_valid(doc, params):
        return False
    if "footer_reference_types" not in params:
        return True
    reference_types = params["footer_reference_types"]
    return (
        isinstance(reference_types, (list, tuple))
        and bool(reference_types)
        and all(value in FOOTER_REFERENCE_TYPES for value in reference_types)
    )


def footer_has_page_number(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
    *,
    disputed: bool = True,
) -> bool:
    """Whether a footer contains a PAGE field instruction.

    A PAGE field hidden with ``w:vanish`` so that neither Word nor
    LibreOffice prints it prints no number and does not count
    (:func:`~.word_dom.word_field_hidden`, through the styles with ``doc``).
    One only one of them prints (:func:`~.word_dom.word_field_shown`) counts
    unless ``disputed`` is false: a page asked to show a number leaves it
    out, a page asked to show none counts it, so it fails both.
    """
    return any(
        word_field_code_present(code, "PAGE")
        for code in word_element_field_code_list(root, doc, disputed=disputed)
    )


PAGE_NUMBER_ALIGNMENTS = ("left", "center", "right")
"""Where a page number sits across the footer."""

PAGE_NUMBER_DECORATIONS = ("dash", "star")
"""The symbols a page number is flanked with."""

PAGE_NUMBER_DECORATION_SYMBOLS = {
    "dash": ("-", "\u2010", "\u2011", "—", "–", "－"),
    "star": ("★", "☆", "*", "＊"),
}
"""The characters that spell each decoration."""


def paragraph_field_texts(paragraph: ET.Element, doc: OpenXmlPackage | None = None) -> list[tuple[str, str]]:
    """A paragraph's visible text in order, with each outermost field marked.

    Each item is ``("text", value)``, ``("field", instruction)``,
    ``("tab", " ")`` for a tab character or ``("ptab", alignment)`` for a
    positional tab, as :func:`paragraph_field_items` reads them.
    """
    return [(kind, value) for kind, value, _run in paragraph_field_items(paragraph, doc)]


def paragraph_field_items(
    paragraph: ET.Element,
    doc: OpenXmlPackage | None = None,
) -> list[tuple[str, str, ET.Element | None]]:
    """A paragraph's visible text in order, with each outermost field marked, and the run of each item.

    Each item is ``("text", value, run)``, ``("field", instruction, run)``,
    ``("tab", " ", run)`` for a tab character or ``("ptab", alignment,
    run)`` for a positional tab, ``run`` being the ``w:r`` a text or tab
    stands in (None for a field); a field's cached result is
    not listed as text, since it is the field. Simple fields and
    ``w:fldChar`` fields are both read, from the markup Word shows
    (:func:`~.word_dom.word_shown_children`), so a text box offered as an
    ``mc:Choice`` and its ``mc:Fallback`` is not read twice. A text box
    anchored in the paragraph is not read at all: its paragraphs are its own.
    A non-breaking hyphen or a symbol is text, the character it shows
    (:func:`~.word_dom.word_run_character_text`). A run hidden with
    ``w:vanish`` shows nothing (:func:`~.word_dom.word_run_hidden_test`,
    through the styles with ``doc``), so its text is not listed, and nor is
    a field whose runs are hidden so that neither Word nor LibreOffice
    prints it (:func:`~.word_dom.word_field_hidden`).
    """
    items: list[tuple[str, str, ET.Element | None]] = []
    depth = 0
    instruction: list[str] = []
    instruction_hidden: list[bool] = []
    result_hidden: list[bool] = []
    collecting = False
    hidden = word_run_hidden_test(doc)
    run_tag = f"{{{WORDPROCESSINGML_NS}}}r"

    def walk(element: ET.Element, in_hidden_run: bool, run: ET.Element | None) -> None:
        nonlocal depth, collecting
        for child in word_shown_children(element):
            name = local_name(child.tag)
            if name == "fldSimple":
                if depth == 0:
                    items.append(("field", ns_attr(child, WORDPROCESSINGML_NS, "instr", ""), None))
                continue
            if name == "fldChar":
                kind = ns_attr(child, WORDPROCESSINGML_NS, "fldCharType", "")
                if kind == "begin":
                    depth += 1
                    if depth == 1:
                        instruction.clear()
                        instruction_hidden.clear()
                        result_hidden.clear()
                        collecting = True
                elif kind == "separate" and depth == 1:
                    collecting = False
                elif kind == "end" and depth:
                    depth -= 1
                    if depth == 0:
                        if not word_field_hidden(instruction_hidden, result_hidden, "".join(instruction)):
                            items.append(("field", "".join(instruction), None))
                        collecting = False
                continue
            if name == "instrText":
                if depth == 1 and collecting:
                    instruction.append(child.text or "")
                    instruction_hidden.append(in_hidden_run)
                continue
            character = (child.text or "") if name == "t" else word_run_character_text(child)
            if character is not None or name == "ptab":
                if depth and not collecting:
                    result_hidden.append(in_hidden_run)
                elif not depth and not in_hidden_run:
                    if name == "ptab":
                        items.append(("ptab", ns_attr(child, WORDPROCESSINGML_NS, "alignment", ""), run))
                    elif name == "tab":
                        items.append(("tab", " ", run))
                    else:
                        items.append(("text", character, run))
                continue
            if name in ("rPr", "pPr", "txbxContent"):
                continue
            if child.tag == run_tag:
                walk(child, hidden(child, paragraph), child)
            else:
                walk(child, in_hidden_run, run)

    walk(paragraph, False, None)
    return items


def page_number_is_flanked(
    paragraph: ET.Element,
    symbols: tuple[str, ...],
    doc: OpenXmlPackage | None = None,
    drawn: Callable[[ET.Element, ET.Element | None], bool] | None = None,
) -> bool:
    """Whether a PAGE field in a paragraph has a symbol right before and after it.

    Only spaces may come between the symbol and the field, so a dash
    elsewhere on the line, as in "Acme – Q3 Report  Page 3", does not
    decorate the number. The text is what the paragraph shows
    (:func:`paragraph_field_items`, through the styles with ``doc``), and of
    it only the runs ``drawn`` (:func:`~.header_footer.part_run_drawn_test`)
    finds a reader sees: dashes in 1 pt or white type around the number
    decorate nothing.
    """
    items = paragraph_field_items(paragraph, doc)
    shown = [
        (kind, value)
        for kind, value, run in items
        if kind != "text" or run is None or drawn is None or drawn(run, paragraph)
    ]
    for index, (kind, value) in enumerate(shown):
        if kind != "field" or word_field_name(value) != "PAGE":
            continue
        before = "".join(text for kind, text in shown[:index] if kind in ("text", "tab")).rstrip()
        after = "".join(text for kind, text in shown[index + 1 :] if kind in ("text", "tab")).lstrip()
        if any(before.endswith(symbol) for symbol in symbols) and any(
            after.startswith(symbol) for symbol in symbols
        ):
            return True
    return False


TAB_STOP_ALIGNMENTS = {"center": "center", "right": "right", "end": "right"}
"""The tab-stop kinds that align the text after them, and where."""

AMBIGUOUS_TAB_STOP = "ambiguous"
"""What :func:`tab_stop_alignment` returns when the tab stop reached cannot be told."""

CHARACTER_WIDTH_BOUNDS_EM = (
    (frozenset(" "), (0.22, 0.6)),
    (frozenset("ijlIJ|!.,:;'`"), (0.2, 0.6)),
    (frozenset("frt()[]-"), (0.3, 0.6)),
    (frozenset("mwMW@%"), (0.7, 1.0)),
    (frozenset("abcdeghknopqsuvxyz"), (0.38, 0.62)),
    (frozenset("0123456789"), (0.5, 0.64)),
    (frozenset("ABCDEFGHKLNOPQRSTUVXYZ"), (0.4, 0.85)),
)
"""The narrowest and widest a character is drawn, as a fraction of the font
size, across the fonts footers are set in: from the narrow Calibri and Times
New Roman to the wide Verdana and the monospaced Courier and SimSun Latin. A
character in none of these sets is taken between 0.25 and 1.0, and an East
Asian wide character is a full em."""

FIELD_RESULT_WIDTH_BOUNDS_EM = (0.0, 10.0)
"""How wide another field's result before the page number may be, in ems:
it is computed when the page is laid out."""


def text_width_bounds_points(text: str, size: float) -> tuple[float, float]:
    """The narrowest and widest a run of text can be drawn at one font size, in points."""
    low = high = 0.0
    for character in text:
        if unicodedata.east_asian_width(character) in ("W", "F"):
            bounds = (1.0, 1.0)
        else:
            bounds = next(
                (bounds for characters, bounds in CHARACTER_WIDTH_BOUNDS_EM if character in characters),
                (0.25, 1.0),
            )
        low += bounds[0] * size
        high += bounds[1] * size
    return low, high


def paragraph_size_bounds(doc: OpenXmlPackage, paragraph: ET.Element) -> tuple[float, float]:
    """The smallest and largest point size the paragraph's runs are shown in."""
    sizes = [word_run_size(doc, run, paragraph) for run in word_paragraph_runs(paragraph)]
    sizes = [size for size in sizes if size > 0] or [word_run_size(doc, None, paragraph)]
    return min(sizes), max(sizes)


def paragraph_text_start_twips(doc: OpenXmlPackage, paragraph: ET.Element) -> float:
    """Where a paragraph's first line starts, in twips from the left margin.

    Word measures tab stops from the margin, and the first line starts at the
    left indent moved by the first-line or hanging indent.
    """
    indent = word_resolved_attributes(
        word_paragraph_property_sources(doc, paragraph), "ind", ("left", "start", "firstLine", "hanging")
    )
    left = word_signed_twips_measure_value(indent.get("left", indent.get("start", "0"))) or 0
    first_line = word_signed_twips_measure_value(indent.get("firstLine", "0")) or 0
    hanging = word_signed_twips_measure_value(indent.get("hanging", "0")) or 0
    return float(left + first_line - hanging)


def tab_stop_reached(
    stops: Sequence[tuple[float, str]],
    items: Sequence[tuple[str, str]],
    start: float,
    sizes: tuple[float, float],
    bound: int,
) -> str:
    """The kind of the tab stop the last tab of ``items`` reaches, at one width bound.

    ``bound`` 0 draws every character as narrow as it can be and 1 as wide.
    Each tab advances to the first stop beyond where the line has got to;
    the text after a center stop is centred on it and the text after a right
    stop ends there, so only half of it, or none, moves the line on. Past the
    last stop the tab reaches a default stop, which is a left one.
    """
    size = sizes[bound]
    position = start
    share = 1.0
    reached = ""
    for kind, value in items:
        if kind == "text":
            position += text_width_bounds_points(value, size)[bound] * TWIPS_PER_POINT * share
        elif kind == "field":
            position += FIELD_RESULT_WIDTH_BOUNDS_EM[bound] * size * TWIPS_PER_POINT * share
        elif kind == "tab":
            stop = next(((at, val) for at, val in stops if at > position), None)
            if stop is None:
                reached, share = "left", 1.0
                continue
            position, reached = stop
            share = {"center": 0.5, "right": 0.0, "end": 0.0}.get(reached, 1.0)
    return reached


def tab_stop_alignment(doc: OpenXmlPackage, paragraph: ET.Element, items: Sequence[tuple[str, str]]) -> str:
    """Where the tab characters among ``items``, the content before a field, put the field.

    Each tab advances to the next of the paragraph's tab stops
    (:func:`effective_tab_stops`) beyond where the line has got to, so text
    long enough to pass a stop skips it (:func:`tab_stop_reached`). The text
    is not laid out: its width is bounded from its characters and font size
    (:func:`text_width_bounds_points`), and when the narrowest and widest
    reading reach stops of different kinds the alignment is
    :data:`AMBIGUOUS_TAB_STOP`. A center or right stop aligns what follows it
    there; at a left, decimal or bar stop, or a default one past the last,
    the text simply continues, and this returns ``""`` for the caller to
    decide.
    """
    if not any(kind == "tab" for kind, _ in items):
        return ""
    stops = sorted(
        (float(position), ns_attr(tab, WORDPROCESSINGML_NS, "val", "left"))
        for tab in effective_tab_stops(doc, paragraph)
        if (position := word_signed_twips_measure_value(ns_attr(tab, WORDPROCESSINGML_NS, "pos", ""))) is not None
    )
    start = paragraph_text_start_twips(doc, paragraph)
    sizes = paragraph_size_bounds(doc, paragraph)
    narrow, wide = (
        TAB_STOP_ALIGNMENTS.get(tab_stop_reached(stops, items, start, sizes, bound), "") for bound in (0, 1)
    )
    return narrow if narrow == wide else AMBIGUOUS_TAB_STOP


def paragraph_alignment(doc: OpenXmlPackage, paragraph: ET.Element) -> str:
    """Where a paragraph's own text sits across the footer.

    A frame the paragraph is laid out in (``w:framePr``, which Word's Page
    Numbers dialog writes) sits at its ``w:xAlign``; without one the
    paragraph's effective ``w:jc`` decides.
    """
    frame = word_resolved_element(word_paragraph_property_sources(doc, paragraph), "framePr")
    frame_alignment = ns_attr(frame, WORDPROCESSINGML_NS, "xAlign", "")
    if frame_alignment:
        return word_alignment_key(frame_alignment)
    return word_alignment_key(word_paragraph_justification(doc, paragraph))


def positional_tab_alignment(doc: OpenXmlPackage, paragraph: ET.Element, items: Sequence[tuple[str, str]]) -> str:
    """Where the positional tabs among ``items``, the content before a page number, put it; "" where the applications differ.

    Word aligns what follows a ``w:ptab`` at the tab's own alignment.
    LibreOffice lays a positional tab out, and saves it, as a tab character:
    to the paragraph's next tab stop (:func:`tab_stop_alignment`), and past
    the stops in the paragraph's own alignment (:func:`paragraph_alignment`).
    A number the two place apart has no one alignment, so it matches none.
    """
    word_reading = word_alignment_key([value for kind, value in items if kind == "ptab"][-1])
    as_tabs = [("tab", " ") if kind == "ptab" else (kind, value) for kind, value in items]
    libreoffice_reading = tab_stop_alignment(doc, paragraph, as_tabs) or paragraph_alignment(doc, paragraph)
    return word_reading if word_reading == libreoffice_reading else ""


TEXT_BOX_ALIGNMENT_FRAMES = frozenset({"margin", "page", "column", "text"})
"""The frames a floating text box is aligned within that span the footer: the
margins, the page, and the column, which VML calls ``text``. Aligned to a
character, or within one margin, the box sits where its alignment does not
say."""


def text_box_drawing(paragraph: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> ET.Element | None:
    """The drawing that lays out the text box a paragraph belongs to, or None outside a text box.

    That is the ``wp:anchor`` or ``wp:inline`` holding a DrawingML box, or
    the VML shape whose ``v:textbox`` holds the paragraph.
    """
    ancestor = parents.get(paragraph)
    while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
        ancestor = parents.get(ancestor)
    if ancestor is None:
        return None
    holder = parents.get(ancestor)
    if holder is not None and local_name(holder.tag) == "textbox":
        return parents.get(holder)
    drawings = {f"{{{WORDPROCESSING_DRAWING_NS}}}anchor", f"{{{WORDPROCESSING_DRAWING_NS}}}inline"}
    while holder is not None and holder.tag not in drawings:
        holder = parents.get(holder)
    return holder


def text_box_alignment(drawing: ET.Element) -> str | None:
    """Where a floating text box sits across the footer; None for a box in the line of its paragraph.

    A DrawingML box floats in a ``wp:anchor`` and is placed by its
    ``wp:positionH``; a VML shape floats when its style positions it
    absolutely and is placed by ``mso-position-horizontal``, relative to
    ``mso-position-horizontal-relative`` (the column when unstated). This is
    how LibreOffice saves a page number framed with ``w:framePr``. An
    alignment within one of :data:`TEXT_BOX_ALIGNMENT_FRAMES` is where the
    box sits; a box placed at an offset, or inside or outside, which turns
    from side to side with the page, has no alignment that can be told, "".
    """
    if drawing.tag == f"{{{WORDPROCESSING_DRAWING_NS}}}inline":
        return None
    if drawing.tag == f"{{{WORDPROCESSING_DRAWING_NS}}}anchor":
        if unqualified_attr(drawing, "simplePos", "").strip() in {"1", "true"}:
            return ""
        position = first_child(drawing, "positionH", ns=WORDPROCESSING_DRAWING_NS)
        frame = unqualified_attr(position, "relativeFrom", "")
        align = first_child(position, "align", ns=WORDPROCESSING_DRAWING_NS)
        alignment = (align.text or "").strip() if align is not None else ""
    else:
        style = vml_style_properties(unqualified_attr(drawing, "style", ""))
        if style.get("position", "").lower() != "absolute":
            return None
        frame = style.get("mso-position-horizontal-relative", "text")
        alignment = style.get("mso-position-horizontal", "")
    if frame not in TEXT_BOX_ALIGNMENT_FRAMES or alignment not in PAGE_NUMBER_ALIGNMENTS:
        return ""
    return alignment


def page_number_alignment(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
) -> str:
    """Where a paragraph's PAGE field sits across the footer.

    A paragraph in a floating text box sits where the box does
    (:func:`text_box_alignment`), and one in a box in the line of another
    paragraph where that paragraph puts its line. Otherwise a positional
    tab (``w:ptab``) in front of the field places it as both applications
    lay the tab out (:func:`positional_tab_alignment`). Tab characters in
    front of it place it at the tab stop they reach, when that is a center
    or right stop (:func:`tab_stop_alignment`) -- the footer styles Word and
    LibreOffice ship carry both, which is how a number typed after a tab or
    two ends up centred or at the right margin. When the text before the
    tabs may or may not pass a stop, the alignment cannot be told and
    matches nothing. Without either the paragraph's own alignment decides
    (:func:`paragraph_alignment`).
    """
    drawing = text_box_drawing(paragraph, parents)
    if drawing is not None:
        floating = text_box_alignment(drawing)
        if floating is not None:
            return floating
        holder = parents.get(drawing)
        while holder is not None and holder.tag != f"{{{WORDPROCESSINGML_NS}}}p":
            holder = parents.get(holder)
        return page_number_alignment(doc, holder, parents) if holder is not None else ""
    items = paragraph_field_texts(paragraph, doc)
    for index, (kind, value) in enumerate(items):
        if kind != "field" or word_field_name(value) != "PAGE":
            continue
        if any(kind == "ptab" for kind, _ in items[:index]):
            return positional_tab_alignment(doc, paragraph, items[:index])
        stop = tab_stop_alignment(doc, paragraph, items[:index])
        if stop:
            return stop
        break
    return paragraph_alignment(doc, paragraph)


def paragraph_markup_text(paragraph: ET.Element) -> str:
    """What one paragraph's own content spells, shown or hidden: its text and its field instructions.

    A text box anchored in the paragraph holds paragraphs of its own and is
    left out. A page number hidden with ``w:vanish`` spells what it did, so
    the paragraph it stands in reads as the one it was.
    """
    pieces: list[str] = []

    def walk(element: ET.Element) -> None:
        for child in word_shown_children(element):
            name = local_name(child.tag)
            if name == "txbxContent":
                continue
            if name in ("t", "instrText"):
                pieces.append(child.text or "")
            elif name == "fldSimple":
                pieces.append(ns_attr(child, WORDPROCESSINGML_NS, "instr", ""))
            walk(child)

    walk(paragraph)
    return "".join(pieces)


def paragraph_page_field_count(paragraph: ET.Element) -> int:
    """How many PAGE fields one paragraph's own content spells, printed or hidden.

    Each ``w:fldSimple`` and each ``w:fldChar`` field, nested ones included,
    whose instruction names PAGE counts, read from the markup Word shows; a
    text box anchored in the paragraph holds paragraphs of its own and is
    left out.
    """
    count = 0
    instructions: list[list[str]] = []
    collecting: list[bool] = []

    def walk(element: ET.Element) -> None:
        nonlocal count
        for child in word_shown_children(element):
            name = local_name(child.tag)
            if name == "txbxContent":
                continue
            if name == "fldSimple":
                count += word_field_name(ns_attr(child, WORDPROCESSINGML_NS, "instr", "")) == "PAGE"
            elif name == "fldChar":
                kind = ns_attr(child, WORDPROCESSINGML_NS, "fldCharType", "")
                if kind == "begin":
                    instructions.append([])
                    collecting.append(True)
                elif kind == "separate" and collecting:
                    collecting[-1] = False
                elif kind == "end" and instructions:
                    collecting.pop()
                    count += word_field_name("".join(instructions.pop())) == "PAGE"
            elif name == "instrText" and collecting and collecting[-1]:
                instructions[-1].append(child.text or "")
            walk(child)

    walk(paragraph)
    return count


def footer_page_number_objects(doc: OpenXmlPackage, path: str) -> list[SeenObject]:
    """The page numbers of one footer as the page-number guard counts them
    (:func:`~.header_footer.selected_parts_objects_outgrow_seed`).

    Each PAGE field a paragraph spells (:func:`paragraph_page_field_count`)
    counts on its own, read (level 1) when it is among those its paragraph
    prints in both applications (:func:`~.header_footer.paragraph_field_codes`,
    which leaves out a hidden one), so a white 1 pt copy added in the
    number's own paragraph is a second page number. Each is known by what
    its paragraph spells (:func:`paragraph_markup_text`): a number hidden
    and a copy added are two. A paragraph spelling something with no PAGE
    field counts once, unread.
    """
    objects = []
    for paragraph in word_effective_elements(doc.xml(path), {"p"}):
        if paragraph.tag != f"{{{WORDPROCESSINGML_NS}}}p":
            continue
        text = paragraph_markup_text(paragraph)
        if not norm_key(text):
            continue
        printed = sum(
            word_field_code_present(code, "PAGE") for code in paragraph_field_codes(paragraph, doc, disputed=False)
        )
        spelled = max(paragraph_page_field_count(paragraph), printed, 1)
        objects.extend(SeenObject(int(index < printed), "page number", text=text) for index in range(spelled))
    return objects


def footer_number_presented(doc: OpenXmlPackage, path: str, params: Mapping[str, object]) -> bool:
    """Whether one footer prints a page number with the stated alignment and decoration, both on one paragraph.

    The paragraph is one holding a PAGE field in its own content
    (:func:`~.header_footer.paragraph_field_codes`), that of a text box
    when the number is in one, read once from the markup Word shows; its
    alignment is :func:`page_number_alignment`'s and its decoration
    :func:`page_number_is_flanked`'s. A PAGE field Word and LibreOffice do
    not both print is no page number here (:func:`footer_has_page_number`).
    """
    root = doc.xml(path)
    if not footer_has_page_number(root, doc, disputed=False):
        return False
    expected = word_alignment_key(params["alignment"]) if "alignment" in params else None
    symbols = PAGE_NUMBER_DECORATION_SYMBOLS.get(params["decoration"], ()) if "decoration" in params else None
    parents = {child: parent for parent in root.iter() for child in parent}
    drawn = part_run_drawn_test(doc, root) if symbols is not None else None
    for paragraph in word_effective_elements(root, {"p"}):
        if paragraph.tag != f"{{{WORDPROCESSINGML_NS}}}p" or not any(
            word_field_code_present(code, "PAGE") for code in paragraph_field_codes(paragraph, doc, disputed=False)
        ):
            continue
        if expected is not None and page_number_alignment(doc, paragraph, parents) != expected:
            continue
        if symbols is not None and not page_number_is_flanked(paragraph, symbols, doc, drawn):
            continue
        return True
    return False


def word_footer_page_number_holds(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Page-number presence and presentation in selected footer parts.

    The stated alignment and decoration are checked before anything else: a
    document with no footer at all answers "no page number" truthfully, but
    not for an alignment the rule cannot read, so an unreadable one has to
    fail before that shortcut is reached.

    ``expected_present`` false asks that no footer the selectors address
    shows a page number: one footer without it does not unnumber the pages
    the others are printed on. A section selector that addresses no section,
    or footer types the rule cannot read, select nothing to answer about, so
    both directions fail (:func:`footer_selector_is_valid`). A PAGE field
    hidden with ``w:vanish`` prints no number and is none; one only one of
    Word and LibreOffice prints -- its instruction or its result hidden
    under ``\\* MERGEFORMAT``, which Word and LibreOffice read apart -- fails
    both directions (:func:`footer_has_page_number`).

    The alignment and decoration have to hold for the same paragraph
    (:func:`footer_number_presented`): a centred plain number and a left one
    between dashes are not a centred number between dashes. Where the
    selected footers print more page numbers than the seed's did
    (:func:`~.header_footer.selected_parts_objects_outgrow_seed` over
    :func:`footer_page_number_objects`, each footer content counted once as
    this rule reads it), which one the task means is unsettled -- a white
    1 pt copy laid out as asked, in the visible number's paragraph, beside
    it or in a footer of its own for the even pages, would answer for it --
    so an asked alignment or decoration holds for none. A decoration is
    read from the symbols drawn where a reader sees them
    (:func:`page_number_is_flanked`).
    """
    params = rule.params
    if not footer_selector_is_valid(doc, params):
        return False
    if "alignment" in params and not stated_choice(
        params["alignment"], PAGE_NUMBER_ALIGNMENTS
    ):
        return False
    if "decoration" in params and not stated_choice(
        params["decoration"], PAGE_NUMBER_DECORATIONS
    ):
        return False
    expected_present = params.get("expected_present", True)
    if not isinstance(expected_present, bool):
        return False
    paths = selected_footer_paths(doc, params)
    if not expected_present:
        return not any(footer_has_page_number(doc.xml(path), doc) for path in paths)
    if ("alignment" in params or "decoration" in params) and selected_parts_objects_outgrow_seed(
        doc,
        lambda package: selected_footer_paths(package, params),
        lambda package, path: footer_number_presented(package, path, params),
        footer_page_number_objects,
    ):
        return False
    return any(footer_number_presented(doc, path, params) for path in paths)


# ---------------------------------------------------------------------------
# Page dimensions
# ---------------------------------------------------------------------------


def page_dimension(section: WordSection, name: str, unit: str) -> float | None:
    """Read a page width or height in an explicit unit."""
    page_size = first_child(section_properties(section), "pgSz", ns=WORDPROCESSINGML_NS)
    return measure_twips(ns_attr(page_size, WORDPROCESSINGML_NS, name, None), unit)


def page_size_expectations_hold(section: WordSection, params: Mapping[str, object]) -> bool:
    """Check width/height expectations or one of several centimeter pairs.

    Under ``not_equals`` a list of alternatives is a list of sizes the page
    must not have, so the page has to match none of them rather than differ
    from one. A stated ``width`` and ``height`` are likewise one size: the
    page no longer has it when either dimension differs, so a 21 x 25 cm page
    is not A4 although it keeps A4's width.
    """
    comparison = params.get("comparison", "equals")
    negated = comparison == "not_equals"
    unit = params.get("unit", "centimeters")
    checked = False
    scalars = [(params[key], page_dimension(section, name, unit)) for key, name in (("width", "w"), ("height", "h")) if key in params]
    if scalars:
        checked = True
        if any(actual is None for _, actual in scalars):
            return False
        if negated:
            if all(measure_matches(actual, expected, unit) for expected, actual in scalars):
                return False
        elif not all(measure_matches(actual, expected, unit, comparison) for expected, actual in scalars):
            return False
    if "acceptable_sizes_cm" in params:
        checked = True
        width = page_dimension(section, "w", "centimeters")
        height = page_dimension(section, "h", "centimeters")
        if width is None or height is None:
            return False
        alternative = "equals" if negated else comparison
        matched = any(
            measure_matches(width, size["width_cm"], "centimeters", alternative)
            and measure_matches(height, size["height_cm"], "centimeters", alternative)
            for size in params["acceptable_sizes_cm"]
        )
        return matched != negated
    for key, name in (("acceptable_widths", "w"), ("acceptable_heights", "h")):
        if key in params:
            checked = True
            actual = page_dimension(section, name, unit)
            if actual is None:
                return False
            alternative = "equals" if negated else comparison
            matched = any(
                measure_matches(actual, expected, unit, alternative)
                for expected in params[key]
            )
            if matched == negated:
                return False
    return checked


def check_word_page_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Page width and/or height on one selected section.

    ``not_equals`` asks that the page no longer has the stated size, so it
    has to hold in every selected section.
    """
    sections = select_sections(doc, rule.params)
    if rule.params.get("comparison") == "not_equals":
        return bool(sections) and all(
            page_size_expectations_hold(section, rule.params) for section in sections
        )
    return any(page_size_expectations_hold(section, rule.params) for section in sections)


# ---------------------------------------------------------------------------
# Page background and borders
# ---------------------------------------------------------------------------


POINT_WIDTH_LABEL = re.compile(r"([0-9]+(?:\.[0-9]*)?|\.[0-9]+)\s*pt")
"""A width written in points, such as ``2pt``, ``1.0pt`` or ``1 pt``."""


def border_width(value: object, *, art: bool) -> float | None:
    """The ``w:sz`` a stated page-border width asks for, None when unreadable.

    A point label (:data:`POINT_WIDTH_LABEL`) is a line border's width in
    eighths of a point, or an art border's in whole points; a bare number is
    the raw ``w:sz`` itself. Word offers a fixed list of line widths, but
    LibreOffice draws any width and writes it in eighths too (2 pt as 16).
    """
    text = str(value or "").strip().lower()
    if label := POINT_WIDTH_LABEL.fullmatch(text):
        points = float(label.group(1))
        return points if art else points * 8
    try:
        return float(int(text))
    except ValueError:
        return None


BORDER_WIDTH_TOLERANCE = POINT_TOLERANCE * 8
"""How far a line border's ``w:sz`` may sit from the width asked, in eighths
of a point: :data:`POINT_TOLERANCE`, since a width stated in points between
two eighths is drawn at the nearer one."""


WORD_LINE_BORDER_STYLES = frozenset({
    "nil", "none", "single", "thick", "double", "dotted", "dashed", "dotDash", "dotDotDash",
    "triple", "thinThickSmallGap", "thickThinSmallGap", "thinThickThinSmallGap",
    "thinThickMediumGap", "thickThinMediumGap", "thinThickThinMediumGap", "thinThickLargeGap",
    "thickThinLargeGap", "thinThickThinLargeGap", "wave", "doubleWave", "dashSmallGap",
    "dashDotStroked", "threeDEmboss", "threeDEngrave", "outset", "inset",
})
"""The ``ST_Border`` values that draw a line, or nothing; every other value is an art border,
a row of small pictures (``apples``, ``zigZag``)."""


def is_art_border(border: ET.Element) -> bool:
    """Whether a page-border side is an art border (:data:`WORD_LINE_BORDER_STYLES`)."""
    return ns_attr(border, WORDPROCESSINGML_NS, "val", "") not in WORD_LINE_BORDER_STYLES


def border_width_matches(border: ET.Element, expected: object) -> bool:
    """Whether a page-border side is drawn at the stated width (:func:`border_width`).

    The side's own style says how its ``w:sz`` counts: whole points for an art
    border (:func:`is_art_border`), eighths of a point for a line.
    """
    art = is_art_border(border)
    wanted = border_width(expected, art=art)
    actual = word_decimal_number_value(ns_attr(border, WORDPROCESSINGML_NS, "sz", ""))
    return wanted is not None and actual is not None and numbers_close(
        actual, wanted, 0.0 if art else BORDER_WIDTH_TOLERANCE
    )


def page_border_color_matches(doc: OpenXmlPackage, border: ET.Element, expected: object) -> bool:
    """Whether a page-border side is drawn in the stated colour.

    The colour drawn is the one Word and LibreOffice both paint
    (:func:`~.word_dom.word_element_shown_color`): a theme colour resolved
    through the theme, automatic as black. A side the two paint apart has no
    one colour and matches none. The stated colour is read as the other Word
    colour rules read it (:func:`~.word_dom.word_expected_color`): a hex
    value, a colour name, or a theme colour such as ``accent1`` or
    ``Text 1`` resolved through the document's theme; ``auto`` is the black
    an automatic border is drawn in.
    """
    actual = word_element_shown_color(doc, border, "color")
    wanted = WORD_AUTOMATIC_COLOR if norm_key(expected) == "auto" else word_expected_color(doc, expected)
    return actual is not None and compare_color(actual, wanted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)


def border_expectations_hold(
    doc: OpenXmlPackage,
    border: ET.Element,
    params: Mapping[str, object],
) -> bool:
    """Check every requested page-border attribute.

    A side whose ``w:val`` draws nothing has no width, colour or shadow to
    show, so only a style expectation can describe it.
    """
    drawn = word_border_drawn(border)
    if not drawn and any(key in params for key in ("width", "color", "shadow")):
        return False
    if "style" in params and ns_attr(border, WORDPROCESSINGML_NS, "val", "").casefold() != str(params["style"]).casefold():
        return False
    if "width" in params and not border_width_matches(border, params["width"]):
        return False
    if "color" in params and not page_border_color_matches(doc, border, params["color"]):
        return False
    if "shadow" in params and word_on_off_value(ns_attr(border, WORDPROCESSINGML_NS, "shadow", "false")) != params["shadow"]:
        return False
    return any(key in params for key in ("style", "width", "color", "shadow"))


def check_word_page_border(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One requested side of a selected section has the expected page border."""
    params = rule.params
    sides = [params["side"]] if "side" in params else ["top", "left", "bottom", "right"]
    for section in select_sections(doc, params):
        borders = first_child(section_properties(section), "pgBorders", ns=WORDPROCESSINGML_NS)
        for side in sides:
            border = first_child(borders, side, ns=WORDPROCESSINGML_NS)
            if border is not None and border_expectations_hold(doc, border, params):
                return True
    return False


# ---------------------------------------------------------------------------
# Vertical alignment, characters per line, and text direction
# ---------------------------------------------------------------------------


def check_word_page_vertical_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected section has the requested vertical page alignment."""
    expected = norm_key(rule.params["expected_alignment"])
    return any(
        norm_key(
            ns_attr(
                first_child(section_properties(section), "vAlign", ns=WORDPROCESSINGML_NS),
                WORDPROCESSINGML_NS,
                "val",
                "top",
            )
        )
        == expected
        for section in select_sections(doc, rule.params)
    )


def grid_char_space(grid: ET.Element | None) -> int | None:
    """A character grid's ``w:charSpace``, 0 when omitted, None when unreadable.

    The value is a signed 32-bit number. LibreOffice writes a negative one
    as its unsigned 32-bit pattern (4294966680 for -616) and, reloading
    such a file, does not read it back as the negative spacing: it drops the
    character grid and lays the page out as a line grid. A value out of the
    signed range therefore has no layout the two applications agree on.
    """
    value = word_decimal_number_value(ns_attr(grid, WORDPROCESSINGML_NS, "charSpace", "0"))
    if value is None or not -(2**31) <= value < 2**31:
        return None
    return value


CHARACTER_COUNT_ALLOWANCE = 0.05
"""How far short of a whole character a line may fall and still hold it.

Word stores the pitch it derives from a characters-per-line count as a whole
``w:charSpace`` in 1/4096 point, so the width it leaves for exactly N
characters can come out a hair under N pitches."""


def check_word_chars_per_line(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The section character grid and usable width yield the expected count.

    A character grid lays each character at the Normal font size plus
    ``w:charSpace``. A section with no character grid (``lines``, the
    default, or no ``w:docGrid``) lays characters at the Normal font size
    itself, the same line as a character grid with ``w:charSpace`` 0, which
    is also the value an omitted ``w:charSpace`` means. With no size stated by
    the Normal style or the document defaults, the font is the schema default
    :data:`WORD_DEFAULT_RUN_POINTS` Word and LibreOffice show.

    A line holds the whole characters that fit across the usable width, so
    the count is the width over the pitch rounded down, within
    :data:`CHARACTER_COUNT_ALLOWANCE` of the next whole character.
    """
    normal_size = word_style_run_size(doc, word_default_style(doc, "paragraph"))
    if normal_size < 0:
        normal_size = word_doc_default_run_size(doc)
    if normal_size < 0:
        normal_size = WORD_DEFAULT_RUN_POINTS
    if normal_size <= 0:
        return False
    for section in select_sections(doc, rule.params):
        properties = section_properties(section)
        page_size = first_child(properties, "pgSz", ns=WORDPROCESSINGML_NS)
        margins = first_child(properties, "pgMar", ns=WORDPROCESSINGML_NS)
        grid = first_child(properties, "docGrid", ns=WORDPROCESSINGML_NS)
        width = word_decimal_number_value(ns_attr(page_size, WORDPROCESSINGML_NS, "w", ""))
        left = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "left", ""))
        right = word_decimal_number_value(ns_attr(margins, WORDPROCESSINGML_NS, "right", ""))
        grid_type = ns_attr(grid, WORDPROCESSINGML_NS, "type", "default")
        if grid_type in ("linesAndChars", "snapToChars"):
            char_space = grid_char_space(grid)
        elif grid_type in ("default", "lines"):
            char_space = 0
        else:
            char_space = None
        if char_space is None or None in (width, left, right):
            continue
        usable = width - left - right - section_gutter_twips(doc, section)
        if usable <= 0:
            continue
        pitch_points = normal_size + char_space / 4096.0
        usable_width_points = usable / TWIPS_PER_POINT
        if pitch_points <= 0:
            continue
        characters = math.floor(usable_width_points / pitch_points + CHARACTER_COUNT_ALLOWANCE)
        if characters == rule.params["expected_characters"]:
            return True
    return False


def check_word_text_direction(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected section writes its text in the requested direction.

    The direction is the section's own ``w:textDirection``, and a section
    stating none writes across. A rotated table cell or text box turns only
    its own text, so it is not the section's direction.
    """
    expected = word_text_direction_key(rule.params["expected_direction"])
    for section in select_sections(doc, rule.params):
        direction = first_child(section_properties(section), "textDirection", ns=WORDPROCESSINGML_NS)
        actual = (
            "horizontal"
            if direction is None
            else word_shown_text_direction(ns_attr(direction, WORDPROCESSINGML_NS, "val", ""))
        )
        if actual == expected:
            return True
    return False


# ---------------------------------------------------------------------------
# Rule checks reading headers and footers: each holds as Word and as
# LibreOffice show the first pages
# ---------------------------------------------------------------------------


def check_word_section_title_page(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_section_title_page_holds` as both applications head the first pages (:func:`~.header_footer.holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_section_title_page_holds(doc, rule))


def check_word_section_page_number(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_section_page_number_holds` as both applications head the first pages (:func:`~.header_footer.holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_section_page_number_holds(doc, rule))


def check_word_footer_page_number(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """:func:`word_footer_page_number_holds` as both applications head the first pages (:func:`~.header_footer.holds_as_both_show_first_pages`)."""
    return holds_as_both_show_first_pages(doc, lambda: word_footer_page_number_holds(doc, rule))


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_page_margin", check_word_page_margin),
    RuleSpec("word_mirror_margins", check_word_mirror_margins, adapter=RuleAdapter.DOCUMENT),
    RuleSpec("word_section_count", check_word_section_count),
    RuleSpec("word_section_orientation", check_word_section_orientation),
    RuleSpec("word_section_title_page", check_word_section_title_page),
    RuleSpec("word_section_start", check_word_section_start),
    RuleSpec("word_section_columns", check_word_section_columns),
    RuleSpec("word_page_grid_lines", check_word_page_grid_lines),
    RuleSpec("word_section_page_number", check_word_section_page_number),
    RuleSpec("word_footer_page_number", check_word_footer_page_number),
    RuleSpec("word_page_size", check_word_page_size),
    RuleSpec("word_page_border", check_word_page_border),
    RuleSpec("word_page_vertical_alignment", check_word_page_vertical_alignment),
    RuleSpec("word_chars_per_line", check_word_chars_per_line),
    RuleSpec("word_text_direction", check_word_text_direction),
]
