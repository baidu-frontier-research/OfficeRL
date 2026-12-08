#!/usr/bin/env python3
"""Word paragraph rules.

Every rule reads a paragraph the way Word resolves it: a direct paragraph
property wins over the applied style, a style wins over the styles it is
based on, and the document defaults come last. A rule names the unit it
measures in, and the value is converted from what the file stores:

* ``w:before``, ``w:after``, ``w:firstLine``, ``w:left`` ... are twips
  (1/20 point).
* ``w:beforeLines``, ``w:firstLineChars`` ... are hundredths of a line or
  character. Word writes them when the user picked 行 or 字符 as the unit.
* ``w:line`` is a multiple of single spacing (240 = 1.0) under
  ``lineRule="auto"`` and twips under ``exact`` or ``atLeast``.

LibreOffice never writes the hundredths attributes. Its 行 unit is a fixed
12 pt line, while Word's is the line pitch of a section on a line grid, so
spacing in twips is read in lines both ways (:func:`line_heights`). A 字符
indent is stored as twips derived from a font size, so character
conversions try the font sizes the paragraph can inherit.

Paragraph selection is the same for every rule (the selectors and the
property resolution live in :mod:`word_dom`): ``text`` names the
``occurrence``-th paragraph whose text contains it, ``paragraph_index`` names
a paragraph by position among the non-blank ones, and both comparisons ignore
whitespace and letter case.
"""
from __future__ import annotations

import re
import unicodedata
import urllib.parse
import xml.etree.ElementTree as ET
from collections.abc import Iterable, Mapping, Sequence

from ..models import RuleDefinition
from ..ooxml import (
    TYPOGRAPHIC_FORMS,
    child_elements,
    Compare,
    compare_number,
    descendants,
    first_child,
    local_name,
    normalize_text,
    ns_attr,
    numbers_close,
    OFFICE_NS,
    OpenXmlPackage,
    qname,
    REL_NS,
    text_of_xml,
    TWIPS_PER_CENTIMETER,
    TWIPS_PER_LINE,
    TWIPS_PER_POINT,
    unqualified_attr,
    word_decimal_number_value,
    word_on_off_value,
    word_signed_twips_measure_value,
    WORDPROCESSINGML_NS,
)
from ..rules_common import (
    RuleContext,
    stated_choice,
    CENTIMETER_TOLERANCE,
    CHARACTER_TOLERANCE,
    MULTIPLE_TOLERANCE,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleAdapter,
    RuleSpec,
    compare_color,
    SeenObject,
    norm_key,
    objects_outgrow_seed,
)
from .page import LINE_GRID_TYPES, column_spacing_twips, columns_equal_width, unequal_column_gaps_twips
from .word_dom import (
    word_shading_matches,
    word_field_arguments,
    word_field_instruction_matches,
    word_level_number_format,
    word_number_formats_match,
    word_numbering_level_text_matches,
    word_field_name,
    word_alignment_key,
    word_border_drawn,
    word_border_style_key,
    word_body_flow_paragraphs,
    word_body_paragraphs,
    word_doc_default_run_size,
    word_element_shown_color,
    word_expected_color,
    word_element_display_text,
    word_paragraph_by_text,
    word_paragraph_carries_break,
    word_paragraph_field_instructions,
    word_paragraph_border,
    word_paragraph_numbering_level,
    word_paragraph_property_sources,
    word_paragraph_sections,
    word_paragraph_style,
    word_paragraph_style_id,
    word_paragraph_drawn_text,
    word_paragraph_text,
    word_paragraph_text_outgrows_seed,
    word_paragraphs_containing,
    word_resolved_attributes,
    word_resolved_element,
    word_resolved_toggle,
    word_run_drawn_test,
    word_run_size,
    word_run_size_from_rpr,
    WordSection,
    word_section_containing_paragraph,
    word_section_index,
    word_section_starts_new_page,
    word_sections,
    word_select_paragraph,
    word_select_paragraphs,
    word_story_paragraphs,
    word_shown_alignment,
    word_shown_descendants,
    word_style_matching,
    word_style_property_sources,
    word_style_run_size,
    word_style_paragraphs_to_check,
    word_style_paragraphs_present,
    word_list_counts,
    word_list_reference,
    word_paragraph_list_number,
    word_textbox_paragraph_matching,
)


HUNDREDTHS = 100.0
SINGLE_SPACING_TWIPS = 240.0

# ---------------------------------------------------------------------------
# Measurement comparison
# ---------------------------------------------------------------------------


def compare_measures(
    values: Iterable[float],
    expected: float,
    comparison: str,
    tolerance: float,
) -> bool:
    """Compare candidate readings of one measurement against the expected value.

    Several candidates exist only when a 字符 value has to be derived from
    twips, one per font size the paragraph can inherit. ``not_equals`` must
    hold for all of them; any other relation needs one.
    """
    kind = Compare(comparison)
    readings = list(values)
    if not readings:
        return False
    if kind == Compare.NOT_EQUALS:
        return all(compare_number(value, expected, kind, tolerance) for value in readings)
    return any(compare_number(value, expected, kind, tolerance) for value in readings)


def measure_value(value: str | None) -> float | None:
    """A hundredths attribute (``w:beforeLines``, ``w:firstLineChars`` ...) as a number, or ``None`` when absent."""
    if value is None:
        return None
    match = re.fullmatch(r"\s*([-+]?\d+(?:\.\d+)?)\s*", value)
    return float(match.group(1)) if match else None


def twips_value(value: str | None) -> float | None:
    """A twips attribute as a number of twips, or ``None`` when absent or unreadable.

    ISO/IEC 29500 lets every twips measure be written as whole twips or as a
    universal measure (``12pt``, ``1cm``, ``0.5in``), and Word and
    LibreOffice lay both out alike.
    """
    measure = word_signed_twips_measure_value(value)
    return None if measure is None else float(measure)


# ---------------------------------------------------------------------------
# Spacing, line spacing, indentation, alignment, font size
# ---------------------------------------------------------------------------


AUTOMATIC_SPACING_POINTS = 14.0
"""The space an autospaced side (``w:beforeAutospacing``) is given.

It is the HTML paragraph margin, which Word and LibreOffice both apply in
place of the ``w:before`` or ``w:after`` value beside it."""


def section_line_pitch(section: WordSection | None) -> float | None:
    """The ``w:linePitch`` of a section laid out on a line grid, or None.

    Only the grid types of :data:`~.page.LINE_GRID_TYPES` lay lines out on
    the pitch; beside any other the pitch changes nothing.
    """
    grid = first_child(section["sectPr"] if section is not None else None, "docGrid", ns=WORDPROCESSINGML_NS)
    pitch = word_decimal_number_value(ns_attr(grid, WORDPROCESSINGML_NS, "linePitch", ""))
    if ns_attr(grid, WORDPROCESSINGML_NS, "type", "") in LINE_GRID_TYPES and pitch is not None and pitch > 0:
        return float(pitch)
    return None


def line_heights(sections: Iterable[WordSection | None]) -> list[float]:
    """The heights, in twips, a 行 of paragraph spacing can stand for in some sections.

    LibreOffice's 行 is always 12 pt. Word's is 12 pt too, except in a
    section laid out on a line grid, where it is the grid's pitch: Word
    writes "0.5 行" there as ``w:before="156"`` beside ``w:beforeLines="50"``
    in a 312-twip grid, and LibreOffice saves only the twips. Either
    application's 行 is a legitimate reading of spacing asked for in lines.
    """
    pitches = {pitch for section in sections if (pitch := section_line_pitch(section)) is not None}
    return sorted({TWIPS_PER_LINE, *pitches})


def stated_spacing_in_unit(
    sources: Sequence[ET.Element],
    side: str,
    unit: str,
    line_twips: float = TWIPS_PER_LINE,
) -> float:
    """The space before or after a paragraph that its spacing values state.

    The hundredths form (``w:beforeLines``) is authoritative when stated; a
    twips value is otherwise converted at ``line_twips`` per line (see
    :func:`line_heights`). A hundredths value of zero beside a twips one
    states nothing, and the twips value decides, as it does in Word.
    Absent spacing is zero. Autospacing is not considered here (see
    :func:`spacing_readings`).
    """
    values = word_resolved_attributes(sources, "spacing", (f"{side}Lines", side))
    lines = measure_value(values.get(f"{side}Lines"))
    twips = twips_value(values.get(side))
    if lines == 0 and twips is not None:
        lines = None
    if unit == "lines":
        if lines is not None:
            return lines / HUNDREDTHS
        return 0.0 if twips is None else twips / line_twips
    if unit == "points":
        if twips is not None:
            return twips / TWIPS_PER_POINT
        return 0.0 if lines is None else lines / HUNDREDTHS * line_twips / TWIPS_PER_POINT
    raise ValueError(f"unsupported spacing unit: {unit!r}")


def nearest_source_stating(
    sources: Sequence[ET.Element],
    name: str,
    attributes: Sequence[str],
) -> int | None:
    """Position of the most specific source whose ``name`` child states one of ``attributes``."""
    for position, properties in enumerate(sources):
        element = first_child(properties, name, ns=WORDPROCESSINGML_NS)
        if element is not None and any(
            ns_attr(element, WORDPROCESSINGML_NS, attribute) is not None for attribute in attributes
        ):
            return position
    return None


def spacing_readings(
    sources: Sequence[ET.Element],
    side: str,
    unit: str,
    heights: Sequence[float] = (TWIPS_PER_LINE,),
) -> list[list[float]]:
    """Every value the space before or after a paragraph is shown at.

    Under autospacing the side is :data:`AUTOMATIC_SPACING_POINTS`, whatever
    the twips value says. The switch and the value resolve separately, and
    when a nearer source states a value over an autospacing it inherits, the
    applications part ways: Word keeps the autospacing and LibreOffice shows
    the stated value. Both readings are then returned, and a caller asks
    that every one of them holds, since the file shows one spacing in one
    application and another in the other.

    Each reading is a list of candidates, one for each height a 行 can
    stand for (``heights``, from :func:`line_heights`); they differ only
    where a value is converted between twips and lines, and a caller asks
    that one of them holds.
    """
    stated = [stated_spacing_in_unit(sources, side, unit, height) for height in heights]
    if not spacing_is_automatic(sources, side):
        return [stated]
    automatic = [AUTOMATIC_SPACING_POINTS]
    if unit == "lines":
        automatic = [AUTOMATIC_SPACING_POINTS * TWIPS_PER_POINT / height for height in heights]
    switch = nearest_source_stating(sources, "spacing", (f"{side}Autospacing",))
    value = nearest_source_stating(sources, "spacing", (f"{side}Lines", side))
    if value is not None and switch is not None and value < switch:
        return [stated, automatic]
    return [automatic]


def expected_line_rule_value(value: object) -> str:
    """Return the OOXML token for one canonical contract line-rule value."""
    return {
        "auto": "auto",
        "exact": "exact",
        "at_least": "atLeast",
    }.get(str(value), "")


def resolved_line_spacing(
    sources: Sequence[ET.Element],
) -> tuple[str, float | None]:
    """The effective ``w:lineRule`` (``auto`` when unstated) and ``w:line`` value."""
    values = word_resolved_attributes(sources, "spacing", ("line", "lineRule"))
    rule = values.get("lineRule") or "auto"
    return rule, twips_value(values.get("line"))


def line_spacing_in_unit(
    sources: Sequence[ET.Element],
    unit: str,
) -> float | None:
    """Line spacing as a ``multiple`` of single spacing or in ``points``.

    A multiple exists only under ``lineRule="auto"`` (unstated ``w:line`` is
    single spacing); a point value exists only under ``exact`` or ``atLeast``.
    """
    rule, line = resolved_line_spacing(sources)
    if unit == "multiple":
        if rule != "auto":
            return None
        return 1.0 if line is None else line / SINGLE_SPACING_TWIPS
    if unit == "points":
        if rule == "auto" or line is None:
            return None
        return line / TWIPS_PER_POINT
    raise ValueError(f"unsupported line spacing unit: {unit!r}")


INDENT_SIDES = ("first_line", "hanging", "left", "right")


def font_sizes_points(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
    style: ET.Element | None,
) -> list[float]:
    """Font sizes a 字符 indent may have been derived from.

    Word stores the character count itself, but LibreOffice stores twips
    computed from a font size, and which size it used is not recorded. The
    candidates are the paragraph's first run, the paragraph mark, the style
    chain and the document default.
    """
    sizes: list[float] = []
    if paragraph is not None:
        run = next(iter(descendants(paragraph, "r")), None)
        sizes.append(word_run_size(doc, run, paragraph))
        mark = first_child(first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS), "rPr", ns=WORDPROCESSINGML_NS)
        sizes.append(word_run_size_from_rpr(mark))
        style = style if style is not None else word_paragraph_style(doc, paragraph)
    sizes.append(word_style_run_size(doc, style))
    sizes.append(word_doc_default_run_size(doc))
    unique: list[float] = []
    for size in sizes:
        if size > 0 and size not in unique:
            unique.append(size)
    return unique


def nearest_side_indent_chars(sources: Sequence[ET.Element], names: Sequence[str]) -> float | None:
    """The nearest nonzero left or right indent stated in characters.

    ``names`` are the characters attributes of the side (``w:leftChars`` and
    its alias ``w:startChars``). They are read level by level on their own,
    like :func:`nearest_indent_chars`: the nearest level stating one decides,
    and zero there means the twips value does.
    """
    for properties in sources:
        element = first_child(properties, "ind", ns=WORDPROCESSINGML_NS)
        for name in names:
            value = measure_value(ns_attr(element, WORDPROCESSINGML_NS, name))
            if value is not None:
                return value or None
    return None


def nearest_indent_chars(sources: Sequence[ET.Element], side: str) -> float | None:
    """The nearest nonzero first-line (or hanging, as a negative) indent stated in characters.

    ``w:firstLineChars`` and ``w:hangingChars`` are read level by level on their own, since a
    characters value overrides a twips one stated anywhere; the nearest level stating one of
    them decides, and zero there means the twips value does.
    """
    for properties in sources:
        element = first_child(properties, "ind", ns=WORDPROCESSINGML_NS)
        if element is None:
            continue
        first_line = measure_value(ns_attr(element, WORDPROCESSINGML_NS, "firstLineChars"))
        hanging = measure_value(ns_attr(element, WORDPROCESSINGML_NS, "hangingChars"))
        if first_line is None and hanging is None:
            continue
        if side == "hanging":
            return hanging or None
        if first_line:
            return first_line
        return -hanging if hanging else None
    return None


def indent_in_unit(
    sources: Sequence[ET.Element],
    side: str,
    unit: str,
    font_sizes: Sequence[float],
) -> list[float]:
    """Indentation on one side in ``chars``, ``points`` or ``centimeters``.

    Returns every plausible reading: exactly one when the stated and asked
    units coincide, one per font size when 字符 and a length unit (points or
    centimeters) must be converted through a font size either way.
    An unstated indent is zero.

    An indent stated in characters wins over one in twips at whatever level
    each is stated, in every unit this returns: a style's
    ``firstLineChars="200"`` still indents two characters under a paragraph's
    own ``firstLine="0"``, which is what python-docx writes for
    ``first_line_indent = 0``, and leaves no hanging indent under a
    paragraph's own ``hanging="420"``, which is what python-docx writes for
    a negative ``first_line_indent``; the same holds for ``w:leftChars`` and
    ``w:rightChars``. A characters value of zero states nothing, and the
    twips value of the nearest source stating one decides, even a style's
    below a paragraph's own ``firstLineChars="0"``.

    A ``w:ind`` stating both a first-line and a hanging indent in twips is
    read apart by the two applications: Word ignores the first-line value,
    as ECMA-376 says, and LibreOffice the hanging one. Where such an element
    decides and no characters value does, the indent has no reading, and
    both a first-line and a hanging rule fail.
    """
    if side not in INDENT_SIDES:
        raise ValueError(f"unsupported indent side: {side!r}")
    if side in ("first_line", "hanging"):
        deciding = next(
            (
                element
                for properties in sources
                if (element := first_child(properties, "ind", ns=WORDPROCESSINGML_NS)) is not None
                and any(ns_attr(element, WORDPROCESSINGML_NS, name) is not None for name in ("firstLine", "hanging"))
            ),
            None,
        )
        disputed = deciding is not None and all(
            twips_value(ns_attr(deciding, WORDPROCESSINGML_NS, name)) for name in ("firstLine", "hanging")
        )
        values = word_resolved_attributes(
            sources, "ind", ("firstLineChars", "firstLine", "hangingChars", "hanging")
        )
        chars = measure_value(values.get("firstLineChars" if side == "first_line" else "hangingChars"))
        twips = twips_value(values.get("firstLine" if side == "first_line" else "hanging"))
        if side == "first_line" and chars is None and twips is None:
            hanging_chars = measure_value(values.get("hangingChars"))
            hanging = twips_value(values.get("hanging"))
            if hanging_chars is not None:
                chars = -hanging_chars
            elif hanging is not None:
                twips = -hanging
        stated_chars = nearest_indent_chars(sources, side)
        if stated_chars:
            chars = stated_chars
        elif side == "hanging" and nearest_indent_chars(sources, "first_line"):
            # The level deciding in characters indents the first line, so
            # a hanging indent stated in twips anywhere is not shown.
            chars = 0.0
        elif chars == 0:
            stated = word_resolved_attributes(sources, "ind", ("firstLine", "hanging"))
            twips = twips_value(stated.get("firstLine" if side == "first_line" else "hanging"))
            if side == "first_line" and twips is None and (hanging := twips_value(stated.get("hanging"))) is not None:
                twips = -hanging
            chars = None
        if chars is None and disputed:
            return []
    else:
        chars_names, twips_name, alt_twips_name = {
            "left": (("leftChars", "startChars"), "left", "start"),
            "right": (("rightChars", "endChars"), "right", "end"),
        }[side]
        values = word_resolved_attributes(sources, "ind", (*chars_names, twips_name, alt_twips_name))
        chars = next(
            (value for name in chars_names if (value := measure_value(values.get(name))) is not None),
            None,
        )
        twips = twips_value(values.get(twips_name))
        if twips is None:
            twips = twips_value(values.get(alt_twips_name))
        stated_chars = nearest_side_indent_chars(sources, chars_names)
        if stated_chars:
            chars = stated_chars
        elif chars == 0:
            stated = word_resolved_attributes(sources, "ind", (twips_name, alt_twips_name))
            twips = twips_value(stated.get(twips_name))
            if twips is None:
                twips = twips_value(stated.get(alt_twips_name))
            chars = None
    if unit == "chars":
        if chars is not None:
            return [chars / HUNDREDTHS]
        if twips is None:
            return [0.0]
        return [twips / (size * TWIPS_PER_POINT) for size in font_sizes] or [0.0]
    if unit == "points":
        if chars is not None:
            return [chars / HUNDREDTHS * size for size in font_sizes] or [0.0]
        if twips is None:
            return [0.0]
        return [twips / TWIPS_PER_POINT]
    if unit == "centimeters":
        if chars is not None:
            return [
                chars / HUNDREDTHS * size * TWIPS_PER_POINT / TWIPS_PER_CENTIMETER
                for size in font_sizes
            ] or [0.0]
        if twips is None:
            return [0.0]
        return [twips / TWIPS_PER_CENTIMETER]
    raise ValueError(f"unsupported indent unit: {unit!r}")


def paragraph_alignment(sources: Sequence[ET.Element]) -> str:
    """The alignment a paragraph shows (:func:`word_shown_alignment`); unstated alignment is the leading edge."""
    return word_shown_alignment(sources)


# ---------------------------------------------------------------------------
# Rules: text and document structure
# ---------------------------------------------------------------------------


def check_word_paragraph_contains_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph contains ``expected_text``; with no selector, some paragraph does.

    Comparison ignores whitespace and letter case. ``expected_present`` false
    asserts the opposite: the selected paragraph must exist and not contain
    the text, or no paragraph at all may contain it.
    """
    params = rule.params
    wanted = norm_key(params["expected_text"])
    if not wanted:
        return False
    expected_present = params.get("expected_present", True)
    if "paragraph_index" in params or "text" in params:
        paragraph = word_select_paragraph(doc, params)
        if paragraph is None:
            return False
        return (wanted in norm_key(word_paragraph_text(paragraph, doc))) == expected_present
    found = any(
        wanted in norm_key(word_paragraph_text(paragraph, doc))
        for paragraph in word_body_paragraphs(doc)
    )
    return found == expected_present


TYPOGRAPHIC_PATTERN_FORMS = {char: re.escape(plain) for char, plain in TYPOGRAPHIC_FORMS.items()}
""":data:`TYPOGRAPHIC_FORMS` for a regular expression: each plain form matched literally."""


def check_word_paragraph_matches_pattern(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph's visible text matches regular expressions.

    Whitespace is removed from the paragraph text before matching, and
    matching ignores case. Typographic quotes, dashes, ellipses and fractions
    (:data:`TYPOGRAPHIC_FORMS`, which LibreOffice's AutoCorrect types for the
    plain characters) read as the plain characters in both the text and the
    patterns, and both are compared in Unicode's composed form (NFC). The
    text is read as :func:`~..ooxml.normalize_text` reads it, so a character
    that draws nothing where it stands -- a zero-width space, the emoji
    variation selector a picker types after ✔ -- does not split a word the
    pattern spells. ``require_all`` demands every pattern in
    ``patterns``; otherwise one match suffices. Field instructions are not
    read: the reader never sees them, so a pattern carried only by one (a
    hyperlink target, a bookmark name) is not in the paragraph;
    ``word_field_code`` asks about fields.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    patterns = [
        unicodedata.normalize("NFC", str(pattern)).translate(TYPOGRAPHIC_PATTERN_FORMS)
        for pattern in rule.params["patterns"]
        if str(pattern)
    ]
    if not patterns:
        return False
    subject = normalize_text(word_paragraph_text(paragraph, doc))
    verdicts = [bool(re.search(pattern, subject, re.IGNORECASE)) for pattern in patterns]
    return all(verdicts) if rule.params.get("require_all", False) else any(verdicts)


BLANK_PARAGRAPH_STRUCTURE = frozenset(
    {
        "drawing",
        "pict",
        "object",
        "sectPr",
        "sym",
        "footnoteReference",
        "endnoteReference",
        "fldSimple",
        "fldChar",
        "tbl",
        "oMath",
        "oMathPara",
    }
)
"""What an empty-looking paragraph can legitimately carry besides text."""

BLANK_PARAGRAPH_BREAKS = frozenset({"page", "column"})
"""The ``w:br`` types that make a paragraph structure: a page or column
break. A text-wrapping break (Shift+Enter, the default type) only adds
another empty line."""


def paragraph_is_blank(paragraph: ET.Element, doc: OpenXmlPackage | None = None) -> bool:
    """Whether a paragraph is the empty line a user deletes.

    It has no visible text (runs hidden through their styles skipped when
    ``doc`` is given) and none of the structure an empty-looking paragraph
    can legitimately carry (:data:`BLANK_PARAGRAPH_STRUCTURE`): a drawing,
    a page or column break, a field, a note reference or section
    properties. A paragraph holding only line breaks is blank.
    """
    if norm_key(word_paragraph_text(paragraph, doc)):
        return False
    return not any(
        local_name(element.tag) in BLANK_PARAGRAPH_STRUCTURE
        or (
            local_name(element.tag) == "br"
            and ns_attr(element, WORDPROCESSINGML_NS, "type", "textWrapping") in BLANK_PARAGRAPH_BREAKS
        )
        for element in word_shown_descendants(paragraph)
    )


BLOCK_ELEMENTS = frozenset({"p", "tbl", "sdt", "customXml"})
"""The block-level children of a body, cell, content control or text box."""


def structural_paragraphs(doc: OpenXmlPackage) -> set[int]:
    """Identities of the empty paragraphs the file format requires.

    A table cell, the body and a text box must end with a paragraph, so the
    one closing a container right after a table, or standing alone in it,
    cannot be deleted; nor can the one between two tables, whose removal
    merges them into one. Word writes such a paragraph under every table it
    ends a document or cell with and in every empty cell.
    """
    found: set[int] = set()
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if body is None:
        return found
    containers = [body, *(element for element in body.iter() if local_name(element.tag) in {"tc", "sdtContent", "txbxContent"})]
    for container in containers:
        blocks = [child for child in container if local_name(child.tag) in BLOCK_ELEMENTS]
        for position, block in enumerate(blocks):
            if local_name(block.tag) != "p":
                continue
            before = local_name(blocks[position - 1].tag) if position > 0 else ""
            after = local_name(blocks[position + 1].tag) if position + 1 < len(blocks) else ""
            if (before == "tbl" and after in ("tbl", "")) or (not before and not after):
                found.add(id(block))
    return found


def check_word_blank_paragraph_limit(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """At most ``max_blank_paragraphs`` blank paragraphs from ``start_section`` onward.

    ``start_section`` is one-based and defaults to 1, the whole document.
    The empty paragraphs the format requires around tables and in empty
    cells (:func:`structural_paragraphs`) are not counted, since no edit can
    remove them.
    """
    sections = word_paragraph_sections(doc)
    start = rule.params.get("start_section", 1)
    if start < 1 or start > len(sections):
        return False
    required = structural_paragraphs(doc)
    count = sum(
        paragraph_is_blank(paragraph, doc) and id(paragraph) not in required
        for section in sections[start - 1 :]
        for paragraph in section
    )
    return count <= rule.params["max_blank_paragraphs"]


def check_word_section_contains_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A paragraph of the ``section_index``-th section contains ``expected_text``.

    ``section_index`` 0 (the default) means any section. ``expected_present``
    false asserts that no paragraph of the selected sections contains it.
    """
    sections = word_paragraph_sections(doc)
    index = rule.params.get("section_index", 0)
    if index < 0 or index > len(sections):
        return False
    selected = sections if index == 0 else [sections[index - 1]]
    wanted = norm_key(rule.params["expected_text"])
    if not wanted:
        return False
    found = any(
        wanted in norm_key(word_paragraph_text(paragraph, doc))
        for section in selected
        for paragraph in section
    )
    return found == rule.params.get("expected_present", True)


def check_word_paragraph_in_section(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph lies in section ``section``.

    ``section_comparison`` ``equals`` requires exactly that section;
    ``at_or_after`` accepts that section or a later one, for tasks that
    insert a section break before the paragraph.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    actual = word_section_index(doc, paragraph)
    expected = rule.params["section"]
    if actual is None or expected < 1:
        return False
    comparison = rule.params.get("section_comparison", "equals")
    if comparison == "equals":
        return actual == expected
    if comparison == "at_or_after":
        return actual >= expected
    raise ValueError(f"unsupported section comparison: {comparison!r}")


def check_word_paragraphs_section_relation(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Two selected paragraphs lie in the ``same`` section or in ``different`` ones."""
    params = rule.params
    first = word_paragraph_by_text(doc, params["first_text"], params.get("first_occurrence", 1))
    second = word_paragraph_by_text(doc, params["second_text"], params.get("second_occurrence", 1))
    if first is None or second is None:
        return False
    same = word_section_index(doc, first) == word_section_index(doc, second)
    relation = params["expected_relation"]
    if relation == "same":
        return same
    if relation == "different":
        return not same
    raise ValueError(f"unsupported section relation: {relation!r}")


BOUNDARY_BREAK_KINDS = frozenset({"page", "column"})
"""The ``w:br`` types that move the following content to a new page or column."""

SHOWN_CONTENT_ELEMENTS = frozenset(
    {"drawing", "pict", "object", "sym", "footnoteReference", "endnoteReference"}
)
"""Run content that shows on the page besides text."""


def paragraph_content_sequence(paragraph: ET.Element, kind: str) -> list[str]:
    """A paragraph's own content in order: ``break`` for a ``kind`` break, ``content`` for what shows.

    Whitespace-only text shows nothing, and a nested paragraph (a text
    box), field instructions and deleted text are not the paragraph's
    content.
    """
    sequence: list[str] = []
    skipped = {"p", "instrText", "delText", "del"}

    def visit(node: ET.Element) -> None:
        for child in node:
            local = local_name(child.tag)
            if local in skipped:
                continue
            if local == "br":
                if ns_attr(child, WORDPROCESSINGML_NS, "type", "textWrapping") == kind:
                    sequence.append("break")
            elif local == "t":
                if (child.text or "").strip():
                    sequence.append("content")
            elif local in SHOWN_CONTENT_ELEMENTS:
                sequence.append("content")
            else:
                visit(child)

    visit(paragraph)
    return sequence


def sibling_blocks(doc: OpenXmlPackage, paragraph: ET.Element) -> tuple[list[ET.Element], list[ET.Element]]:
    """The blocks before (nearest first) and after a paragraph in its body, cell or text box.

    Blocks are paragraphs, tables and content controls; bookmarks and other
    markup between them are skipped.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    for parent in body.iter() if body is not None else ():
        children = list(parent)
        position = next((index for index, child in enumerate(children) if child is paragraph), None)
        if position is None:
            continue
        blocks = [local_name(child.tag) in BLOCK_ELEMENTS for child in children]
        before = [child for child, block in zip(children[:position], blocks) if block]
        after = [child for child, block in zip(children[position + 1 :], blocks[position + 1 :]) if block]
        return before[::-1], after
    return [], []


def previous_sibling_paragraph(doc: OpenXmlPackage, paragraph: ET.Element) -> ET.Element | None:
    """The paragraph directly before this one in the same body, cell or text box.

    None when a table or content control stands between them or the
    paragraph opens its container.
    """
    before, _after = sibling_blocks(doc, paragraph)
    if before and before[0].tag == qname(WORDPROCESSINGML_NS, "p"):
        return before[0]
    return None


def break_before_paragraph(doc: OpenXmlPackage, paragraph: ET.Element, kind: str) -> bool:
    """Whether a ``kind`` break sits at the boundary in front of the paragraph.

    That is a break opening the paragraph with nothing shown before it, or
    one closing the previous paragraph with nothing shown after it: both put
    the paragraph at the top of the next page or column. LibreOffice writes
    the first as the second.
    """
    own = paragraph_content_sequence(paragraph, kind)
    if own and own[0] == "break":
        return True
    previous = previous_sibling_paragraph(doc, paragraph)
    if previous is None:
        return False
    before = paragraph_content_sequence(previous, kind)
    return bool(before) and before[-1] == "break"


def next_sibling_paragraph(doc: OpenXmlPackage, paragraph: ET.Element) -> ET.Element | None:
    """The paragraph directly after this one in the same body, cell or text box.

    None when a table or content control stands between them or the
    paragraph closes its container.
    """
    _before, after = sibling_blocks(doc, paragraph)
    if after and after[0].tag == qname(WORDPROCESSINGML_NS, "p"):
        return after[0]
    return None


def break_after_paragraph(doc: OpenXmlPackage, paragraph: ET.Element, kind: str) -> bool:
    """Whether a ``kind`` break sits at the boundary after the paragraph in the next one.

    That is a break opening the next paragraph with nothing shown before it
    or, for a page break, the next paragraph's effective ``w:pageBreakBefore``
    (direct or through its style): LibreOffice saves either as a break
    closing this paragraph.
    """
    following = next_sibling_paragraph(doc, paragraph)
    if following is None:
        return False
    if kind == "page" and word_resolved_toggle(
        word_paragraph_property_sources(doc, following), "pageBreakBefore"
    ):
        return True
    own = paragraph_content_sequence(following, kind)
    return bool(own) and own[0] == "break"


def paragraph_break_total(doc: OpenXmlPackage, paragraph: ET.Element, kind: str) -> int:
    """How many ``kind`` breaks fall in a paragraph and the gaps on either side of it.

    A gap runs from the last content shown before the paragraph to its own
    first content, and from its own last content to the first content shown
    after it. Every break in the paragraph or in a gap counts wherever it is
    stored -- at the end of the paragraph before, in empty paragraphs
    between, at the start of the paragraph after -- and, for a page break,
    so does a paragraph in a gap set to break before itself
    (:func:`word_resolved_toggle`): LibreOffice rewrites one form as another
    on saving, so only the total says whether a break was added. A table or
    content control closes a gap. A section break is the paragraph's
    ``w:sectPr``, one at most.

    Two breaks at the same boundary start one page, not two, and LibreOffice
    merges them on save: a "page break before" at the top of a page a break
    just before it already started, or a break opening the next paragraph
    next to one closing this one, adds no page. Such a coincident pair counts
    once, so adding a break beside one already there is not a break added.
    """
    if kind not in BOUNDARY_BREAK_KINDS:
        return int(word_paragraph_carries_break(paragraph, kind))
    before, after = sibling_blocks(doc, paragraph)
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")

    def breaks_before_itself(block: ET.Element) -> int:
        return int(
            kind == "page"
            and word_resolved_toggle(word_paragraph_property_sources(doc, block), "pageBreakBefore")
        )

    def leading(sequence: list[str]) -> int:
        return (sequence + ["content"]).index("content")

    own_sequence = paragraph_content_sequence(paragraph, kind)
    pbb = breaks_before_itself(paragraph)
    count = len(own_sequence) + pbb

    gap_before_break = False
    for block in before:
        if block.tag != paragraph_tag:
            break
        sequence = paragraph_content_sequence(block, kind)
        if "content" in sequence:
            trailing = leading(sequence[::-1])
            count += trailing
            gap_before_break = gap_before_break or bool(trailing)
            break
        count += len(sequence) + breaks_before_itself(block)
        gap_before_break = gap_before_break or bool(sequence) or bool(breaks_before_itself(block))
    if pbb and gap_before_break:
        count -= 1

    paragraph_trailing_break = bool(own_sequence) and own_sequence[-1] == "break"
    for position, block in enumerate(after):
        if block.tag != paragraph_tag:
            break
        sequence = paragraph_content_sequence(block, kind)
        block_pbb = breaks_before_itself(block)
        count += block_pbb
        if (
            position == 0
            and paragraph_trailing_break
            and (block_pbb or (sequence and sequence[0] == "break"))
        ):
            count -= 1
        if "content" in sequence:
            count += leading(sequence)
            break
        count += len(sequence)
    return count


def flow_paragraphs_containing(doc: OpenXmlPackage, text: object) -> list[ET.Element]:
    """The paragraphs of the body's flow (:func:`~.word_dom.word_body_flow_paragraphs`) that contain ``text``
    (:func:`~.word_dom.word_paragraphs_containing`); a text box's are left out."""
    flow = set(word_body_flow_paragraphs(doc))
    return [paragraph for paragraph in word_paragraphs_containing(doc, text) if paragraph in flow]


def check_word_paragraph_break_count(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """How many paragraphs containing ``text`` carry a ``break_kind`` break.

    ``break_kind`` is ``page`` (an explicit page break), ``column`` or
    ``section``. A page or column break at the boundary in front of a
    paragraph (:func:`break_before_paragraph`) or after it
    (:func:`break_after_paragraph`, which includes the next paragraph's
    "page break before") is carried by that paragraph as well as by the one
    it is stored in, since the break falls in the same place either way.
    The count is compared with ``expected_count`` through
    ``count_comparison``.

    A paragraph may have carried its break before it was edited. Given the
    seed, the paragraphs containing ``text`` are paired with the seed's in
    order, and a carried break is new only where the paragraph and its gaps
    hold more breaks than the seed paragraph's did
    (:func:`paragraph_break_total`). The count of new breaks and the count
    of all carried ones must both meet the comparison, so an untouched or
    merely resaved seed answers neither "add a break" nor "remove the
    break". Without the seed a pre-existing break cannot be told from a new
    one, and both counts are the same.

    The count is of paragraphs that are there: when no paragraph contains
    ``text``, or fewer do than in the seed, the paragraphs asked about were
    deleted rather than given or rid of a break, and the rule fails.

    Only the body's flow breaks pages (:func:`flow_paragraphs_containing`):
    a break in a text box moves nothing. And a paragraph past the seed's
    count has no original to pair with, so a copy of the text the submission
    adds -- 1 pt white, after a break of its own -- would count as a new
    break; where the body shows ``text`` in more places than the seed did
    (:func:`~.word_dom.word_paragraph_text_outgrows_seed`) the rule answers
    neither way.
    """
    kind = rule.params["break_kind"]
    text = rule.params["text"]
    seed = context.seed_document() if context is not None else None
    if word_paragraph_text_outgrows_seed(doc, text):
        return False
    originals = flow_paragraphs_containing(seed, text) if seed is not None else []
    paragraphs = flow_paragraphs_containing(doc, text)
    if not paragraphs or len(paragraphs) < len(originals):
        return False
    carried = new = 0
    for index, paragraph in enumerate(paragraphs):
        if not (
            word_paragraph_carries_break(paragraph, kind)
            or (
                kind in BOUNDARY_BREAK_KINDS
                and (
                    break_before_paragraph(doc, paragraph, kind)
                    or break_after_paragraph(doc, paragraph, kind)
                )
            )
        ):
            continue
        carried += 1
        original = originals[index] if index < len(originals) else None
        new += (
            seed is None
            or original is None
            or paragraph_break_total(doc, paragraph, kind) > paragraph_break_total(seed, original, kind)
        )
    comparison = Compare(rule.params.get("count_comparison", "equals"))
    return all(
        compare_number(count, rule.params["expected_count"], comparison, 0.0) for count in (new, carried)
    )


# ---------------------------------------------------------------------------
# Rules: alignment, indentation and spacing
# ---------------------------------------------------------------------------


def check_word_paragraph_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph's effective alignment equals ``expected_alignment``.

    Alignment resolves through direct formatting, the style chain and the
    document defaults; unstated alignment is left.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    actual = paragraph_alignment(word_paragraph_property_sources(doc, paragraph))
    return actual == word_alignment_key(rule.params["expected_alignment"])


def check_word_textbox_paragraph_alignment(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """A paragraph inside a text box has the expected effective alignment.

    ``textbox_filter`` narrows which text boxes are searched; ``text`` and
    ``occurrence`` select the paragraph among them. Given the seed, a text box
    the filter names there is found again in the submission even after
    LibreOffice renamed it on save (:func:`~.word_dom.word_textbox_paragraph_matching`).
    """
    paragraph = word_textbox_paragraph_matching(
        doc,
        rule.params.get("textbox_filter", ""),
        rule.params["text"],
        rule.params.get("occurrence", 1),
        context.seed_document() if context is not None else None,
    )
    if paragraph is None:
        return False
    actual = paragraph_alignment(word_paragraph_property_sources(doc, paragraph))
    return actual == word_alignment_key(rule.params["expected_alignment"])


INDENT_TOLERANCES = {
    "chars": CHARACTER_TOLERANCE,
    "points": POINT_TOLERANCE,
    "centimeters": CENTIMETER_TOLERANCE,
}


def check_word_paragraph_indent(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Indentation on one ``side`` of the selected paragraph or of a named style.

    ``side`` is ``first_line``, ``hanging``, ``left`` or ``right``; ``unit``
    is ``chars``, ``points`` or ``centimeters``; ``comparison`` defaults to
    equals. With ``style_name`` the style's own indentation is read instead
    of a paragraph's. ``expected`` 0 asserts that there is no indentation.
    """
    params = rule.params
    if "style_name" in params:
        style = word_style_matching(
            doc,
            "paragraph",
            params["style_name"],
            context.seed_document() if context is not None else None,
        )
        if style is None:
            return False
        sources = word_style_property_sources(doc, style)
        sizes = font_sizes_points(doc, None, style)
    else:
        paragraph = word_select_paragraph(doc, params)
        if paragraph is None:
            return False
        sources = word_paragraph_property_sources(doc, paragraph)
        sizes = font_sizes_points(doc, paragraph, None)
    unit = params["unit"]
    values = indent_in_unit(sources, params["side"], unit, sizes)
    return compare_measures(
        values,
        params["expected"],
        params.get("comparison", "equals"),
        INDENT_TOLERANCES[unit],
    )


def textbox_paragraph_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a text box holds the paragraph a text-box paragraph rule formats."""
    return word_textbox_paragraph_matching(
        doc,
        rule.params.get("textbox_filter", ""),
        rule.params.get("text", ""),
        rule.params.get("occurrence", 1),
    ) is not None


def check_word_textbox_paragraph_first_line_indent_chars(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """First-line indentation, in characters, of a paragraph inside a text box.

    Given the seed, a text box the filter names there is found again even after
    LibreOffice renamed it on save (:func:`~.word_dom.word_textbox_paragraph_matching`).
    """
    paragraph = word_textbox_paragraph_matching(
        doc,
        rule.params.get("textbox_filter", ""),
        rule.params["text"],
        rule.params.get("occurrence", 1),
        context.seed_document() if context is not None else None,
    )
    if paragraph is None:
        return False
    values = indent_in_unit(
        word_paragraph_property_sources(doc, paragraph),
        "first_line",
        "chars",
        font_sizes_points(doc, paragraph, None),
    )
    return compare_measures(
        values,
        rule.params["expected_indent_chars"],
        "equals",
        CHARACTER_TOLERANCE,
    )


SPACING_TOLERANCES = {
    "lines": MULTIPLE_TOLERANCE,
    "points": POINT_TOLERANCE,
}


def paragraph_spacing_matches(doc: OpenXmlPackage, rule: RuleDefinition, side: str) -> bool:
    """Compare the selected paragraph's effective before/after spacing with the rule."""
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    unit = rule.params["unit"]
    readings = spacing_readings(
        word_paragraph_property_sources(doc, paragraph),
        side,
        unit,
        line_heights([word_section_containing_paragraph(doc, paragraph)]),
    )
    return all(
        compare_measures(
            candidates,
            rule.params["expected"],
            rule.params.get("comparison", "equals"),
            SPACING_TOLERANCES[unit],
        )
        for candidates in readings
    )


def check_word_paragraph_before_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Effective space before the selected paragraph, in ``lines`` or ``points``."""
    return paragraph_spacing_matches(doc, rule, "before")


def check_word_paragraph_after_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Effective space after the selected paragraph, in ``lines`` or ``points``."""
    return paragraph_spacing_matches(doc, rule, "after")


def check_word_paragraph_line_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Effective line spacing of the selected paragraph.

    ``unit`` ``multiple`` reads proportional spacing (1.0 is single, 1.5 is
    one-and-a-half) and only exists under ``lineRule="auto"``; ``points``
    reads fixed or minimum spacing and only exists under ``exact`` or
    ``atLeast``. ``line_rule`` additionally pins the rule to ``auto``,
    ``exact`` or ``at_least``.
    """
    params = rule.params
    paragraph = word_select_paragraph(doc, params)
    if paragraph is None:
        return False
    sources = word_paragraph_property_sources(doc, paragraph)
    unit = params["unit"]
    actual = line_spacing_in_unit(sources, unit)
    if actual is None:
        return False
    if "line_rule" in params and resolved_line_spacing(sources)[0] != expected_line_rule_value(params["line_rule"]):
        return False
    tolerance = MULTIPLE_TOLERANCE if unit == "multiple" else POINT_TOLERANCE
    return compare_measures([actual], params["expected"], params.get("comparison", "equals"), tolerance)


def check_word_paragraph_line_rule(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph's effective ``w:lineRule`` is ``expected_line_rule`` (auto, exact or at_least)."""
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    actual, _ = resolved_line_spacing(word_paragraph_property_sources(doc, paragraph))
    return actual == expected_line_rule_value(rule.params["expected_line_rule"])


def spacing_is_automatic(sources: Sequence[ET.Element], side: str) -> bool:
    """Whether ``w:beforeAutospacing`` / ``w:afterAutospacing`` is in effect."""
    value = word_resolved_attributes(sources, "spacing", (f"{side}Autospacing",)).get(f"{side}Autospacing")
    return value is not None and word_on_off_value(value)


def spacing_expectations_hold(
    sources: Sequence[ET.Element],
    params: Mapping[str, object],
    heights: Sequence[float],
) -> bool:
    """Every spacing expectation stated in ``params`` holds for the given sources.

    The expectations are ``before_lines``, ``before_points``, ``after_lines``,
    ``after_points``, ``line_multiple``, ``line_points`` and ``line_rule``;
    at least one must be stated. A 行 is any of ``heights``
    (:func:`line_heights`, :func:`spacing_readings`).
    """
    checked = False
    for key, side, unit, tolerance in (
        ("before_lines", "before", "lines", MULTIPLE_TOLERANCE),
        ("before_points", "before", "points", POINT_TOLERANCE),
        ("after_lines", "after", "lines", MULTIPLE_TOLERANCE),
        ("after_points", "after", "points", POINT_TOLERANCE),
    ):
        if key in params:
            checked = True
            if not all(
                any(numbers_close(actual, params[key], tolerance) for actual in candidates)
                for candidates in spacing_readings(sources, side, unit, heights)
            ):
                return False
    for key, unit, tolerance in (
        ("line_multiple", "multiple", MULTIPLE_TOLERANCE),
        ("line_points", "points", POINT_TOLERANCE),
    ):
        if key in params:
            checked = True
            actual = line_spacing_in_unit(sources, unit)
            if actual is None or not numbers_close(actual, params[key], tolerance):
                return False
    if "line_rule" in params:
        checked = True
        if resolved_line_spacing(sources)[0] != expected_line_rule_value(params["line_rule"]):
            return False
    return checked


def check_word_style_paragraph_spacing(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Spacing of the paragraph style ``style_name``.

    Any of ``before_lines``, ``before_points``, ``after_lines``,
    ``after_points``, ``line_multiple``, ``line_points`` and ``line_rule``
    may be stated; every stated one must hold. Values the style inherits
    from the styles it is based on count.
    """
    style = word_style_matching(
        doc,
        "paragraph",
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    return spacing_expectations_hold(
        word_style_property_sources(doc, style), rule.params, line_heights(word_sections(doc))
    )


def check_word_paragraph_style_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Spacing the paragraph selected by ``text`` is shown with.

    ``text`` and ``occurrence`` select the paragraph, and the expectations
    are the same as for :func:`check_word_style_paragraph_spacing`. The
    spacing is the paragraph's effective one: whether it comes from the
    paragraph's style or from spacing set on the paragraph itself, the page
    shows the same thing.
    """
    paragraph = word_paragraph_by_text(doc, rule.params["text"], rule.params.get("occurrence", 1))
    if paragraph is None:
        return False
    return spacing_expectations_hold(
        word_paragraph_property_sources(doc, paragraph),
        rule.params,
        line_heights([word_section_containing_paragraph(doc, paragraph)]),
    )


WORD_STYLE_PARAGRAPH_LAYOUT_KEYS = ("line_spacing_multiple", "first_line_indent_chars", "alignment")
"""The paragraph settings :func:`check_word_style_paragraphs_layout` can be asked for."""


def check_word_style_paragraphs_layout(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Every body paragraph of one style is laid out as stated (批量设置段落格式).

    The paragraphs are the ones :func:`word_style_paragraphs_to_check` finds:
    those of the body's own flow that have text and are shown in the style
    ``style_name`` (the default paragraph style when it is omitted) in the
    seed, found again by their text, and any the submission gives the style.
    Each is read through its own property sources, so the task is met
    whether the setting was made on the style, which every such paragraph
    inherits, or on each paragraph directly; one paragraph left out fails
    it. ``line_spacing_multiple`` is proportional spacing (1.5 is
    one-and-a-half lines) and exists only under ``lineRule="auto"``;
    ``first_line_indent_chars`` is the first-line indent in characters, read
    from ``w:firstLineChars`` or derived from twips as
    :func:`indent_in_unit` derives it, a hanging indent being a negative
    one; ``alignment`` is the effective ``w:jc``. At least one of the three
    has to be stated.
    """
    params = rule.params
    if not any(key in params for key in WORD_STYLE_PARAGRAPH_LAYOUT_KEYS):
        return False
    alignment = word_alignment_key(params["alignment"]) if "alignment" in params else ""
    seed = context.seed_document() if context is not None else None
    paragraphs = word_style_paragraphs_to_check(doc, params.get("style_name"), seed)
    if not paragraphs:
        return False
    for paragraph in paragraphs:
        sources = word_paragraph_property_sources(doc, paragraph)
        if "line_spacing_multiple" in params:
            actual = line_spacing_in_unit(sources, "multiple")
            if actual is None or not numbers_close(actual, params["line_spacing_multiple"], MULTIPLE_TOLERANCE):
                return False
        if "first_line_indent_chars" in params and not compare_measures(
            indent_in_unit(sources, "first_line", "chars", font_sizes_points(doc, paragraph, None)),
            params["first_line_indent_chars"],
            "equals",
            CHARACTER_TOLERANCE,
        ):
            return False
        if alignment and paragraph_alignment(sources) != alignment:
            return False
    return True


def column_gaps_twips(section_properties: ET.Element | None) -> list[float | None]:
    """The gaps, in twips, between the text columns of one section; None for an unreadable one.

    Equal columns share ``w:cols/@w:space``, the schema's half inch when it
    is unstated (:func:`column_spacing_twips`). Unequal columns
    (:func:`columns_equal_width`: ``w:equalWidth`` off, or unstated beside
    ``w:col`` children) each state the gap after them and the shared value
    is not used (:func:`unequal_column_gaps_twips`), which is how Word and
    LibreOffice lay such columns out. A section with fewer than two columns
    has no gap.
    """
    columns = first_child(section_properties, "cols", ns=WORDPROCESSINGML_NS)
    if columns is None:
        return []
    if not columns_equal_width(columns):
        return unequal_column_gaps_twips(columns)
    count = word_decimal_number_value(ns_attr(columns, WORDPROCESSINGML_NS, "num")) or 1
    space = column_spacing_twips(columns)
    if count < 2 or space is None:
        return []
    return [space] * (count - 1)


def check_word_section_columns_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Spacing between the columns of a section (see :func:`column_gaps_twips`).

    ``unit`` is ``points`` or ``centimeters``; ``section_index`` 0 or absent
    accepts any section. Every gap of the section has to be the expected
    one, and a single-column section has none to match.
    """
    params = rule.params
    unit = params["unit"]
    divisor = {"points": TWIPS_PER_POINT, "centimeters": TWIPS_PER_CENTIMETER}[unit]
    tolerance = {"points": POINT_TOLERANCE, "centimeters": CENTIMETER_TOLERANCE}[unit]
    sections = word_sections(doc)
    index = params.get("section_index", 0)
    if index < 0 or index > len(sections):
        return False
    selected = sections if index == 0 else [sections[index - 1]]
    for section in selected:
        gaps = column_gaps_twips(section["sectPr"])
        if gaps and all(
            gap is not None and numbers_close(gap / divisor, params["expected"], tolerance) for gap in gaps
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Rules: outline level, pagination, numbering, drop cap, drawings
# ---------------------------------------------------------------------------


def check_word_paragraph_outline_level(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph's effective outline level is ``expected_outline_level`` (one-based).

    Heading styles supply the level; body text has none and never matches.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    level = word_resolved_element(word_paragraph_property_sources(doc, paragraph), "outlineLvl")
    value = word_decimal_number_value(ns_attr(level, WORDPROCESSINGML_NS, "val"))
    return value is not None and value + 1 == rule.params["expected_outline_level"]


def paragraph_toggle_matches(doc: OpenXmlPackage, rule: RuleDefinition, name: str) -> bool:
    """Compare an effective on/off paragraph property with ``expected_present``."""
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    actual = word_resolved_toggle(word_paragraph_property_sources(doc, paragraph), name)
    return actual == rule.params.get("expected_present", True)


def check_word_paragraph_keep_next(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph keeps with the next one (``w:keepNext``), directly or through its style."""
    return paragraph_toggle_matches(doc, rule, "keepNext")


def check_word_paragraph_keep_lines(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph keeps its lines on one page (``w:keepLines``), directly or through its style."""
    return paragraph_toggle_matches(doc, rule, "keepLines")


def check_word_paragraph_widow_control(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph keeps its first and last line with the rest (``w:widowControl``)."""
    return paragraph_toggle_matches(doc, rule, "widowControl")


def check_word_paragraph_contextual_spacing(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected paragraph adds no space against a neighbour in the same style (``w:contextualSpacing``)."""
    return paragraph_toggle_matches(doc, rule, "contextualSpacing")


def check_word_paragraph_snap_to_grid(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected paragraph snaps its lines to the document grid (``w:snapToGrid``)."""
    return paragraph_toggle_matches(doc, rule, "snapToGrid")


def check_word_paragraph_shading(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The shading fill and/or pattern the selected paragraph shows.

    The shading is the paragraph's effective ``w:shd``: its own, else the
    one its style chain (or a table style, or the document defaults) gives
    it (:func:`word_paragraph_property_sources`), since a paragraph in a
    shaded style is drawn shaded however the shading got there. The same
    element on a run, a cell or a table is a different target. A fill colour
    is the shading's only where Word and LibreOffice paint it alike
    (:func:`word_shading_matches`).
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    shading = word_resolved_element(word_paragraph_property_sources(doc, paragraph), "shd")
    return word_shading_matches(doc, shading, rule.params)


def check_word_paragraph_page_break_before(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph starts a new page, compared with ``expected_present``.

    It does when its effective ``w:pageBreakBefore`` is on, directly or
    through its style, when a page break sits at the boundary in front of
    it (:func:`break_before_paragraph`), which is how LibreOffice saves the
    setting, and when the previous paragraph ends a section whose break
    starts a new page (:func:`section_page_break_before_paragraph`).
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    starts_page = (
        word_resolved_toggle(word_paragraph_property_sources(doc, paragraph), "pageBreakBefore")
        or break_before_paragraph(doc, paragraph, "page")
        or section_page_break_before_paragraph(doc, paragraph)
    )
    return starts_page == rule.params.get("expected_present", True)


def section_page_break_before_paragraph(doc: OpenXmlPackage, paragraph: ET.Element) -> bool:
    """Whether the paragraph opens a section that starts on a new page.

    That is the first block of any section but the first, when that
    section's own break type starts a page (:func:`word_section_starts_new_page`).
    """
    sections = word_sections(doc)
    return any(
        section["blocks"] and section["blocks"][0] is paragraph and word_section_starts_new_page(section)
        for section in sections[1:]
    )


def check_word_paragraph_numbering(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph is numbered or bulleted.

    ``number_format`` must name the level's format (:func:`word_level_number_format`)
    ignoring case, so the OOXML token (``chineseCountingThousand``) and the
    .NET-style name (``ChineseCountingThousand``) both match, or a format
    showing the same labels (:func:`word_number_formats_match`), so
    ``chineseCounting`` is LibreOffice's ``taiwaneseCountingThousand``;
    bullets are ``bullet``. ``level_text`` lists accepted values of the
    level's text, one of which it must match as
    :func:`word_numbering_level_text_matches` reads it: a value with ``%1``
    is the ``w:lvlText`` compared whole, so ``%1.`` is the first level's
    ``1.`` and ``%1.%2.`` the second level's ``1.1.``, a different number,
    and a bullet is the character the level draws, so ``•`` is Word's and
    LibreOffice's Symbol ``U+F0B7``.
    """
    params = rule.params
    paragraph = word_select_paragraph(doc, params)
    level = word_paragraph_numbering_level(doc, paragraph)
    if level is None:
        return False
    if "number_format" in params:
        if not word_number_formats_match(word_level_number_format(level), params["number_format"]):
            return False
    if "level_text" in params:
        if first_child(level, "lvlText", ns=WORDPROCESSINGML_NS) is None:
            return False
        if not any(word_numbering_level_text_matches(level, item) for item in params["level_text"]):
            return False
    return True


def check_word_paragraph_list_number(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph's list label shows ``expected_number`` for its own level.

    This is the number the reader sees, counted as Word counts it
    (:func:`word_list_numbers`): a list continues through every instance of
    its definition, a ``w:startOverride`` restarts it where that instance
    first numbers the level, and a deeper level starts again after a
    shallower one. So "restart at 1", "continue the previous list" and "set
    the value to 5" are all judged by the number that results, however the
    file states it. It is the count, not its spelling: a level written in
    Chinese numerals or letters showing 三 or C shows 3. A bulleted
    paragraph, or one not numbered at all, shows no number.
    """
    expected = rule.integer("expected_number", minimum=0)
    if expected is None:
        return False
    paragraph = word_paragraph_by_text(doc, rule.params["text"], rule.params.get("occurrence", 1))
    return word_paragraph_list_number(doc, paragraph) == expected


NUMBERING_SUFFIXES = {"tab": "tab", "space": "space", "nothing": "nothing", "none": "nothing"}


def check_word_paragraph_numbering_suffix(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """What follows the selected paragraph's number: ``tab`` (the default), ``space`` or ``nothing``."""
    paragraph = word_select_paragraph(doc, rule.params)
    level = word_paragraph_numbering_level(doc, paragraph)
    if level is None:
        return False
    actual = ns_attr(first_child(level, "suff", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "tab")
    expected = str(rule.params["expected_suffix"]).strip().lower()
    return actual == NUMBERING_SUFFIXES.get(expected, expected)


def check_word_paragraph_numbering_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Font size, in points, of the selected paragraph's number or bullet.

    The numbering level's run properties win; otherwise the paragraph mark,
    the style chain and finally the document default supply the size.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    level = word_paragraph_numbering_level(doc, paragraph)
    if level is None:
        return False
    size = word_run_size_from_rpr(first_child(level, "rPr", ns=WORDPROCESSINGML_NS))
    if size < 0:
        size = word_run_size_from_rpr(first_child(first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS), "rPr", ns=WORDPROCESSINGML_NS))
    if size < 0:
        size = word_style_run_size(doc, word_paragraph_style(doc, paragraph))
    if size < 0:
        size = word_doc_default_run_size(doc)
    return size > 0 and numbers_close(
        size,
        rule.params["expected_size"],
        POINT_TOLERANCE,
    )


DRAWING_ELEMENTS = frozenset({"drawing", "pict", "object"})


def paragraph_has_drawing(paragraph: ET.Element) -> bool:
    """Whether a paragraph shows a picture, shape or embedded object it anchors.

    The markup Word shows is read (:func:`word_shown_descendants`), so a
    drawing whose deletion is tracked is not there.
    """
    return any(local_name(element.tag) in DRAWING_ELEMENTS for element in word_shown_descendants(paragraph))


def check_word_paragraph_contains_drawing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph anchors a picture, shape or embedded object.

    A negative ``paragraph_index`` counts from the end, so -1 is the last
    non-blank paragraph. ``expected_present`` false asserts there is none.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    return paragraph_has_drawing(paragraph) == rule.params.get("expected_present", True)


HORIZONTAL_RULE_MAX_HEIGHT_EMU = 91440
"""A drawn shape at most 0.1 inch tall and ten times wider counts as a rule."""


def paragraph_is_horizontal_rule(doc: OpenXmlPackage, paragraph: ET.Element) -> bool:
    """Whether a paragraph draws a horizontal rule.

    Word's 横线 button inserts a ``v:rect`` flagged ``o:hr``; a drawn line is
    a ``prstGeom`` of type ``line``, a VML ``v:line`` or a shape far wider
    than it is tall; LibreOffice's Insert ▸ Horizontal Line is an empty
    paragraph with a top or bottom border, using a style named Horizontal
    Line. Only the markup Word shows is read (:func:`word_shown_descendants`),
    so a rule whose deletion is tracked is not drawn.
    """
    for element in word_shown_descendants(paragraph):
        local = local_name(element.tag)
        if element.attrib.get(qname(OFFICE_NS, "hr")) is not None:
            return True
        if local == "line":
            return True
        if local == "prstGeom" and unqualified_attr(element, "prst", "") in ("line", "straightConnector1"):
            return True
        if local == "extent":
            width = measure_value(unqualified_attr(element, "cx"))
            height = measure_value(unqualified_attr(element, "cy"))
            if width and height and 0 < height <= HORIZONTAL_RULE_MAX_HEIGHT_EMU and width >= 10 * height:
                return True
    if norm_key(word_paragraph_text(paragraph, doc)):
        return False
    sources = word_paragraph_property_sources(doc, paragraph)
    if any(word_border_drawn(word_paragraph_border(sources, side)) for side in ("top", "bottom")):
        return True
    return "horizontalline" in word_paragraph_style_id(paragraph).lower()


def check_word_horizontal_line_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """How many paragraphs draw a horizontal rule, compared with ``expected_count`` through ``count_comparison``."""
    count = sum(paragraph_is_horizontal_rule(doc, paragraph) for paragraph in word_body_paragraphs(doc))
    return compare_number(
        count,
        rule.params["expected_count"],
        Compare(rule.params.get("count_comparison", "equals")),
        0.0,
    )


# ---------------------------------------------------------------------------
# Fields, links, captions, bibliography
# ---------------------------------------------------------------------------


def field_instructions(doc: OpenXmlPackage, paragraph: ET.Element) -> list[str]:
    """Instruction text of every field beginning in a paragraph, whitespace collapsed.

    Simple fields (``w:fldSimple``) and complex fields (``w:fldChar`` begin,
    ``w:instrText``, separate, end) are both read, nested fields included,
    as every Word rule reads fields
    (:func:`~.word_dom.word_paragraph_field_instructions`): a field that
    never ends, or whose field characters stand directly in the paragraph
    rather than in a run, is no field, since LibreOffice draws none, and a
    field hidden with ``w:vanish`` prints nothing. Every rule reading these
    asks that a field be there, so a field only one of Word and LibreOffice
    prints, its runs hidden so, is left out
    (:func:`~.word_dom.word_paragraph_field_instructions`): it fails the
    assertion as the page each application prints differs.
    """
    return [
        " ".join(instruction.split())
        for instruction in word_paragraph_field_instructions(doc, paragraph, disputed=False)
        if instruction.strip()
    ]


BLOCK_FIELDS = frozenset({"TOC", "INDEX", "BIBLIOGRAPHY"})
"""Fields whose result is a block of paragraphs of its own: a table of
contents, an index, a bibliography."""


def block_field_instructions(doc: OpenXmlPackage, paragraph: ET.Element) -> list[str]:
    """Instructions of the fields beginning in the block right after a paragraph.

    For a content control that is its first paragraph, where Word and
    LibreOffice begin a table of contents they wrap in one.
    """
    _before, after = sibling_blocks(doc, paragraph)
    if not after:
        return []
    block = after[0]
    if block.tag != qname(WORDPROCESSINGML_NS, "p"):
        block = next(iter(descendants(block, "p")), None)
    return field_instructions(doc, block) if block is not None else []


def check_word_field_code(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A field in the selected paragraph is the field ``expected_field_code`` spells.

    With no selector every paragraph is searched. The comparison is the one
    :func:`word_field_instruction_matches` makes, so ``PAGEREF`` matches
    ``PAGEREF _Toc1 \\h`` and ``PAGE`` does not match ``NUMPAGES``. A
    table of contents, index or bibliography (:data:`BLOCK_FIELDS`) may also
    begin in the block right after the selected paragraph: its entries are
    paragraphs of their own, so a field inserted at the end of a heading
    shows directly below it, and LibreOffice saves it there.
    """
    expected = rule.params["expected_field_code"]
    name = word_field_name(expected)
    if not name:
        return False
    selected = "paragraph_index" in rule.params or "text" in rule.params
    for paragraph in word_select_paragraphs(doc, rule.params):
        instructions = field_instructions(doc, paragraph)
        if selected and name in BLOCK_FIELDS:
            instructions = instructions + block_field_instructions(doc, paragraph)
        if any(word_field_instruction_matches(instruction, expected) for instruction in instructions):
            return True
    return False


def check_word_merge_field(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A MERGEFIELD in the selected paragraph merges the field named ``field_name``.

    The name is the field's first argument, a quoted one taken whole, so
    ``MERGEFIELD "Analyst Name"`` merges Analyst Name while an unquoted
    ``MERGEFIELD Analyst Name`` merges Analyst. Names are compared ignoring
    case but not the spaces inside them (:func:`merge_field_key`). With no
    selector every paragraph is searched.
    """
    wanted = merge_field_key(rule.params["field_name"])
    if not wanted:
        return False
    for paragraph in word_select_paragraphs(doc, rule.params):
        for instruction in field_instructions(doc, paragraph):
            if word_field_name(instruction) != "MERGEFIELD":
                continue
            arguments = word_field_arguments(instruction)
            if arguments and merge_field_key(arguments[0]) == wanted:
                return True
    return False


def merge_field_key(value: object) -> str:
    """A merge field name casefolded with its whitespace collapsed.

    The name picks a column of the data source, where ``Analyst Name`` and
    ``AnalystName`` are two columns, so inner spaces are kept.
    """
    return " ".join(str(value or "").split()).casefold()


DATE_TIME_FIELD = re.compile(r"^\s*(?:DATE|TIME|CREATEDATE|SAVEDATE|PRINTDATE)\b", re.IGNORECASE)
FORMAT_SWITCH = re.compile(r'\\@\s*(?:"([^"]*)"|(\S+))')


WORD_DATE_PICTURE_LETTERS = frozenset("MdDyYhHmsS")
"""Letters a date-time picture reads as a code; a run of one letter is one code (``MMMM``)."""

WORD_DATE_PICTURE_AM_PM = ("am/pm", "a/p")

WORD_DATE_PICTURE_FOLDED = {"Y": "y", "D": "d"}
"""Code letters Word reads in either case: year and day. Month and minute
(M, m) and the 12- and 24-hour clock (h, H) differ by case."""


def date_time_format_key(value: object) -> tuple[tuple[str, str], ...]:
    """A date-time picture as the sequence of codes and literal text it shows.

    Text in single quotes and a character after a backslash are literal, so
    ``'d'`` is the letter d, not the day. A run of one code letter is one
    code and an AM/PM marker is one code; every other character is literal.
    Adjacent literals merge, whitespace is dropped from them and double
    quotes are ignored. Word shows ``dddd, MMMM`` and LibreOffice's
    ``dddd', 'MMMM`` the same way, and both give the same key. Letter case
    of codes is significant where Word reads it -- M is month, m is minute,
    and h and H are the two clocks -- while y and d are read in either case
    (:data:`WORD_DATE_PICTURE_FOLDED`).
    """
    text = str(value or "")
    tokens: list[tuple[str, str]] = []

    def literal(piece: str) -> None:
        if tokens and tokens[-1][0] == "literal":
            tokens[-1] = ("literal", tokens[-1][1] + piece)
        else:
            tokens.append(("literal", piece))

    index = 0
    while index < len(text):
        character = text[index]
        if character == "'":
            end = text.find("'", index + 1)
            end = len(text) if end < 0 else end
            literal(text[index + 1 : end])
            index = end + 1
        elif character == "\\" and index + 1 < len(text):
            literal(text[index + 1])
            index += 2
        elif (marker := next((code for code in WORD_DATE_PICTURE_AM_PM if text[index : index + len(code)].lower() == code), None)):
            tokens.append(("code", text[index : index + len(marker)]))
            index += len(marker)
        elif character in WORD_DATE_PICTURE_LETTERS:
            code = WORD_DATE_PICTURE_FOLDED.get(character, character)
            end = index
            while end < len(text) and WORD_DATE_PICTURE_FOLDED.get(text[end], text[end]) == code:
                end += 1
            tokens.append(("code", code * (end - index)))
            index = end
        else:
            literal(character)
            index += 1
    key: list[tuple[str, str]] = []
    for kind, piece in tokens:
        if kind == "literal":
            piece = re.sub(r"[\s\"]", "", piece)
            if not piece:
                continue
            if key and key[-1][0] == "literal":
                key[-1] = ("literal", key[-1][1] + piece)
                continue
        key.append((kind, piece))
    return tuple(key)


def check_word_date_time_field_format(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A DATE or TIME field in the selected paragraph uses the picture ``expected_format``.

    The picture is the field's ``\\@`` switch, for example ``yyyy年M月d日``,
    compared as the codes and literal text it shows
    (:func:`date_time_format_key`). With no selector every paragraph is
    searched.
    """
    wanted = date_time_format_key(rule.params["expected_format"])
    if not wanted:
        return False
    for paragraph in word_select_paragraphs(doc, rule.params):
        for instruction in field_instructions(doc, paragraph):
            if not DATE_TIME_FIELD.match(instruction):
                continue
            match = FORMAT_SWITCH.search(instruction)
            if match and date_time_format_key(match.group(1) or match.group(2)) == wanted:
                return True
    return False


REFERENCE_FIELD = re.compile(r"^\s*(?:PAGEREF|NOTEREF|REF)\s+(\S+)", re.IGNORECASE)


def paragraph_reference_targets(doc: OpenXmlPackage, paragraph: ET.Element) -> list[str]:
    """Bookmark names a paragraph refers to through REF-like fields or internal hyperlinks."""
    targets = [
        match.group(1)
        for instruction in field_instructions(doc, paragraph)
        if (match := REFERENCE_FIELD.match(instruction))
    ]
    targets.extend(
        anchor
        for hyperlink in descendants(paragraph, "hyperlink")
        if (anchor := ns_attr(hyperlink, WORDPROCESSINGML_NS, "anchor"))
    )
    return targets


def bookmark_paragraphs(doc: OpenXmlPackage) -> dict[str, ET.Element]:
    """The paragraph each bookmark starts in, by bookmark name."""
    found: dict[str, ET.Element] = {}
    for paragraph in word_body_paragraphs(doc):
        for bookmark in descendants(paragraph, "bookmarkStart"):
            name = ns_attr(bookmark, WORDPROCESSINGML_NS, "name", "")
            if name and name not in found:
                found[name] = paragraph
    return found


FIELD_RESULT = None
"""Marks where a field's result stands in :func:`paragraph_text_pieces`."""


def paragraph_text_pieces(paragraph: ET.Element) -> list[str | None]:
    """A paragraph's visible text with each field result replaced by :data:`FIELD_RESULT`.

    The result of a simple field is its content; that of a complex field is
    what stands between its ``separate`` and ``end`` characters. Nested
    paragraphs (text boxes), instructions and deleted text are left out, as
    :func:`word_paragraph_text` leaves them.
    """
    pieces: list[str | None] = []
    fields: list[bool] = []

    def emit(piece: str | None) -> None:
        if piece is FIELD_RESULT:
            if not pieces or pieces[-1] is not FIELD_RESULT:
                pieces.append(FIELD_RESULT)
        elif any(fields):
            emit(FIELD_RESULT)
        else:
            pieces.append(piece)

    def visit(node: ET.Element) -> None:
        for child in node:
            local = local_name(child.tag)
            if local in {"p", "instrText", "delText", "del"}:
                continue
            if local == "fldSimple":
                emit(FIELD_RESULT)
            elif local == "fldChar":
                kind = ns_attr(child, WORDPROCESSINGML_NS, "fldCharType", "")
                if kind == "begin":
                    fields.append(False)
                elif kind == "separate" and fields:
                    fields[-1] = True
                elif kind == "end" and fields:
                    fields.pop()
            elif local == "t":
                emit(child.text or "")
            elif local == "tab":
                emit("\t")
            else:
                visit(child)

    visit(paragraph)
    return pieces


def contains_with_field_results_open(paragraph: ET.Element, wanted: str) -> bool:
    """Whether ``wanted`` (a :func:`norm_key`) occurs in the paragraph with any text standing for each field result.

    A field's cached result is whatever the file last computed, and Word or
    LibreOffice replace it when they update the field, so a selector quoting
    an old result still names the paragraph. The paragraph is matched as a
    pattern in which each result is a wildcard; the match has to begin and
    end on the paragraph's own text, so a wildcard at either edge cannot
    swallow the rest of the selector.
    """
    tokens: list[str | None] = []
    for piece in paragraph_text_pieces(paragraph):
        tokens.extend([FIELD_RESULT] if piece is FIELD_RESULT else list(norm_key(piece)))

    def closure(states: set[int]) -> set[int]:
        pending = list(states)
        while pending:
            state = pending.pop()
            if state < len(tokens) and tokens[state] is FIELD_RESULT and state + 1 not in states:
                states.add(state + 1)
                pending.append(state + 1)
        return states

    states = {index for index, token in enumerate(tokens) if token is not FIELD_RESULT}
    ended_on_text = False
    for character in wanted:
        on_text = {
            state + 1
            for state in states
            if state < len(tokens) and tokens[state] is not FIELD_RESULT and tokens[state] == character
        }
        in_result = {state for state in states if state < len(tokens) and tokens[state] is FIELD_RESULT}
        ended_on_text = bool(on_text)
        states = closure(on_text | in_result)
        if not states:
            return False
    return ended_on_text


def select_paragraph_past_field_results(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> ET.Element | None:
    """The paragraph a rule names, reading the text of field results as open.

    The plain selection is tried first; when too few paragraphs contain
    ``text`` for it, the ``occurrence``-th one containing it with each field
    result read as any text (:func:`contains_with_field_results_open`) is
    taken. A plain selection that found enough paragraphs but more than the
    seed had (:func:`~.word_dom.word_paragraph_by_text`) selects none, and
    so does the open reading when more paragraphs stand for the ones it
    finds than did in the seed: each paragraph it finds, and each that is a
    seed paragraph it found kept, edited so that it no longer answers --
    told by what it draws (:func:`~.word_dom.word_paragraph_drawn_text`),
    so 1 pt white text added to it does not make it another
    (:func:`~..rules_common.objects_outgrow_seed`) -- so a copy added beside
    an original disabled with a look-alike letter is two.
    """
    paragraph = word_select_paragraph(doc, params)
    if paragraph is not None or "paragraph_index" in params:
        return paragraph
    wanted = norm_key(params.get("text"))
    occurrence = params.get("occurrence", 1)
    if not wanted or not isinstance(occurrence, int) or occurrence < 1:
        return None
    if len(word_paragraphs_containing(doc, wanted)) >= occurrence:
        return None

    def seen(package: OpenXmlPackage) -> list[SeenObject]:
        drawn = word_run_drawn_test(package)
        return [
            SeenObject(
                int(contains_with_field_results_open(item, wanted)),
                "paragraph",
                text=word_paragraph_drawn_text(item, package, drawn),
            )
            for item in word_body_paragraphs(package)
        ]

    if objects_outgrow_seed(doc, seen, closest=False):
        return None
    matches = [item for item in word_body_paragraphs(doc) if contains_with_field_results_open(item, wanted)]
    return matches[occurrence - 1] if len(matches) >= occurrence else None


def check_word_cross_reference(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph holds a cross-reference.

    A cross-reference is a REF, PAGEREF or NOTEREF field or a hyperlink to a
    bookmark. With ``expected_target_text`` the bookmark it points to must
    start in a paragraph containing that text, other than the referencing
    paragraph itself: a reference to its own paragraph points nowhere else.
    The selector may quote the reference's old result, which updating the
    field replaces with the bookmarked text
    (:func:`select_paragraph_past_field_results`).
    """
    paragraph = select_paragraph_past_field_results(doc, rule.params)
    if paragraph is None:
        return False
    targets = paragraph_reference_targets(doc, paragraph)
    if not targets:
        return False
    if "expected_target_text" not in rule.params:
        return True
    wanted = norm_key(rule.params["expected_target_text"])
    bookmarks = bookmark_paragraphs(doc)
    return any(
        name in bookmarks
        and bookmarks[name] is not paragraph
        and wanted in norm_key(word_paragraph_text(bookmarks[name], doc))
        for name in targets
    )


LEADING_HYPERLINK_FIELD = re.compile(r'^\s*HYPERLINK\s+"?([^"\s]+)', re.IGNORECASE)


def paragraph_hyperlink_targets(doc: OpenXmlPackage, paragraph: ET.Element) -> list[str]:
    """External targets of the hyperlinks in a paragraph, as relationships or HYPERLINK fields."""
    relationships = doc.rels("word/document.xml")
    targets: list[str] = []
    for hyperlink in descendants(paragraph, "hyperlink"):
        relationship = relationships.get(ns_attr(hyperlink, REL_NS, "id", ""))
        if relationship is not None:
            targets.append(relationship["target"])
    targets.extend(
        match.group(1)
        for instruction in field_instructions(doc, paragraph)
        if (match := LEADING_HYPERLINK_FIELD.match(instruction))
    )
    return targets


MAILTO_SCHEME = "mailto:"


def email_address_key(value: object) -> str:
    """An e-mail address lower-cased and trimmed, with percent-escapes decoded."""
    return urllib.parse.unquote(str(value or "")).strip().lower()


def mailto_address(target: object) -> str:
    """The address a ``mailto:`` link opens a message to, or "" for any other link.

    Only a ``mailto:`` target opens a mail client; a bare address is read as
    a relative file path. Header fields after ``?`` (``?subject=...``) are
    not part of the address.
    """
    text = str(target or "").strip()
    if not text.lower().startswith(MAILTO_SCHEME):
        return ""
    return email_address_key(text[len(MAILTO_SCHEME) :].split("?", 1)[0])


def check_word_email_link(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A hyperlink in the selected paragraph opens a message to ``expected_uri``.

    The target has to be a ``mailto:`` link whose address equals the
    expected one ignoring case; the expected value may carry the scheme or
    not. With no selector every paragraph is searched.
    """
    expected = str(rule.params["expected_uri"] or "").strip()
    if expected.lower().startswith(MAILTO_SCHEME):
        expected = expected[len(MAILTO_SCHEME) :]
    wanted = email_address_key(expected.split("?", 1)[0])
    if not wanted:
        return False
    return any(
        mailto_address(target) == wanted
        for paragraph in word_select_paragraphs(doc, rule.params)
        for target in paragraph_hyperlink_targets(doc, paragraph)
    )


SEQ_FIELD = re.compile(r"^\s*SEQ\s+(\S+)", re.IGNORECASE)


def check_word_caption(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph is a caption: it numbers itself with a SEQ field.

    With ``label`` and ``number`` the caption text must read label followed
    by number, such as 图 1, and not by a longer number (图 10 is not 图 1);
    with only ``label`` the text or the SEQ identifier must carry the label;
    with only ``number`` the text must contain that number whole.
    """
    params = rule.params
    paragraph = word_select_paragraph(doc, params)
    if paragraph is None:
        return False
    identifiers = [
        match.group(1)
        for instruction in field_instructions(doc, paragraph)
        if (match := SEQ_FIELD.match(instruction))
    ]
    if not identifiers:
        return False
    label = params.get("label")
    number = params.get("number")
    key = norm_key(word_paragraph_text(paragraph, doc))
    if label is not None and number is not None:
        wanted = re.escape(norm_key(f"{label}{number}"))
        return re.search(rf"{wanted}(?!\d)", key) is not None
    if label is not None:
        wanted = norm_key(label)
        return wanted in key or any(norm_key(identifier) == wanted for identifier in identifiers)
    if number is not None:
        return re.search(rf"(?<!\d){re.escape(str(number))}(?!\d)", key) is not None
    return True


def bibliography_control_paragraphs(doc: OpenXmlPackage) -> set[int]:
    """Identities of paragraphs inside a bibliography content control."""
    found: set[int] = set()
    for control in descendants(doc.word_document(), "sdt"):
        properties = first_child(control, "sdtPr", ns=WORDPROCESSINGML_NS)
        gallery = ns_attr(
            first_child(first_child(properties, "docPartObj", ns=WORDPROCESSINGML_NS), "docPartGallery", ns=WORDPROCESSINGML_NS),
            WORDPROCESSINGML_NS,
            "val",
            "",
        )
        if first_child(properties, "bibliography", ns=WORDPROCESSINGML_NS) is None and "bibliograph" not in gallery.lower():
            continue
        found.update(id(paragraph) for paragraph in descendants(control, "p"))
    return found


def paragraph_is_bibliography(doc: OpenXmlPackage, paragraph: ET.Element, controlled: set[int]) -> bool:
    """Whether a paragraph belongs to a generated bibliography.

    That is a BIBLIOGRAPHY field, a bibliography content control, or a
    paragraph style named Bibliography (书目).
    """
    if id(paragraph) in controlled:
        return True
    if any(re.match(r"\s*BIBLIOGRAPHY\b", instruction, re.IGNORECASE) for instruction in field_instructions(doc, paragraph)):
        return True
    style = word_paragraph_style(doc, paragraph)
    name = ns_attr(first_child(style, "name", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "") if style is not None else ""
    return (
        "bibliograph" in name.lower()
        or "书目" in name
        or "bibliograph" in word_paragraph_style_id(paragraph).lower()
    )


def check_word_bibliography(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A generated bibliography exists.

    With ``text`` naming a heading, the first non-blank paragraph after that
    heading in its story (:func:`~.word_dom.word_story_paragraphs`) must be
    part of the bibliography: a text box anchored in the heading holds a
    story of its own and does not follow it.
    """
    paragraphs = word_body_paragraphs(doc)
    controlled = bibliography_control_paragraphs(doc)
    if "text" not in rule.params:
        return any(paragraph_is_bibliography(doc, paragraph, controlled) for paragraph in paragraphs)
    anchor = word_select_paragraph(doc, rule.params)
    if anchor is None:
        return False
    paragraphs = word_story_paragraphs(doc, anchor)
    position = next(index for index, item in enumerate(paragraphs) if item is anchor)
    following = next(
        (item for item in paragraphs[position + 1 :] if norm_key(word_paragraph_text(item, doc))),
        None,
    )
    return following is not None and paragraph_is_bibliography(doc, following, controlled)


def check_word_following_paragraph_prefix(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The first nonblank paragraph after the selected one starts with a prefix.

    The paragraphs that follow are those of the selected one's story
    (:func:`~.word_dom.word_story_paragraphs`): a text box anchored in it
    holds a story of its own, so its text is not the next paragraph.
    """
    anchor = word_select_paragraph(doc, rule.params)
    wanted = norm_key(rule.params["expected_prefix"])
    if anchor is None or not wanted:
        return False
    paragraphs = word_story_paragraphs(doc, anchor)
    position = next(index for index, item in enumerate(paragraphs) if item is anchor)
    following = next(
        (
            item
            for item in paragraphs[position + 1 :]
            if norm_key(word_paragraph_text(item, doc))
        ),
        None,
    )
    return following is not None and norm_key(word_paragraph_text(following, doc)).startswith(
        wanted
    )


# ---------------------------------------------------------------------------
# Footnotes and endnotes
# ---------------------------------------------------------------------------


def note_items(doc: OpenXmlPackage, kind: str) -> list[ET.Element]:
    """The footnotes or endnotes the document shows; separator notes are left out.

    A note is drawn where the main document carries its reference mark
    (``w:footnoteReference``, ``w:endnoteReference``), so a note in the notes
    part that no mark points at is shown nowhere, and LibreOffice drops it on
    save. The notes part is the one the document relates
    (:data:`~..ooxml.RELATED_PARTS`).
    """
    document = doc.word_document()
    referenced = {
        ns_attr(reference, WORDPROCESSINGML_NS, "id")
        for reference in (document.iter(qname(WORDPROCESSINGML_NS, f"{kind}Reference")) if document is not None else ())
    }
    root = doc.xml(f"word/{kind}s.xml")
    return [
        note
        for note in child_elements(root, kind, ns=WORDPROCESSINGML_NS)
        if ns_attr(note, WORDPROCESSINGML_NS, "type") in (None, "normal")
        and ns_attr(note, WORDPROCESSINGML_NS, "id") in referenced
    ]


def note_text(doc: OpenXmlPackage, kind: str, note_id: str | None) -> str | None:
    """The text of the footnote or endnote with the given id."""
    if note_id is None:
        return None
    for note in child_elements(doc.xml(f"word/{kind}s.xml"), kind, ns=WORDPROCESSINGML_NS):
        if ns_attr(note, WORDPROCESSINGML_NS, "id") == note_id:
            return word_element_display_text(note, doc)
    return None


def note_reference_ordinals(doc: OpenXmlPackage, kind: str) -> dict[int, int]:
    """The one-based position of each footnote or endnote reference in the body, by element identity.

    References count in document order, a custom mark
    (``w:customMarkFollows``) included, so the position says which note the
    reader meets first, second and so on. The ``w:id`` does not: it is an
    internal identifier that writers renumber (LibreOffice gives the
    separator notes 0 and 1, so the first note becomes 2).
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    tag = qname(WORDPROCESSINGML_NS, f"{kind}Reference")
    references = body.iter(tag) if body is not None else ()
    return {id(reference): position for position, reference in enumerate(references, start=1)}


def note_reference_matches(doc: OpenXmlPackage, rule: RuleDefinition, kind: str) -> bool:
    """A footnote or endnote reference in the selected paragraphs meets the rule.

    ``{kind}_id`` names the note by its position (:func:`note_reference_ordinals`).
    """
    params = rule.params
    expected_position = params.get(f"{kind}_id")
    wanted = norm_key(params.get("expected_content", ""))
    ordinals = note_reference_ordinals(doc, kind)
    for paragraph in word_select_paragraphs(doc, params):
        for reference in descendants(paragraph, f"{kind}Reference"):
            reference_id = ns_attr(reference, WORDPROCESSINGML_NS, "id")
            if expected_position is not None and ordinals.get(id(reference)) != expected_position:
                continue
            if wanted:
                text = note_text(doc, kind, reference_id)
                if text is None or wanted not in norm_key(text):
                    continue
            return True
    return False


def check_word_paragraph_endnote_reference(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph references an endnote.

    ``endnote_id`` pins which endnote by its one-based position among the
    document's endnote references, and ``expected_content`` names text the
    note must contain. With no selector every paragraph is searched.
    """
    return note_reference_matches(doc, rule, "endnote")


def check_word_paragraph_footnote_reference(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected paragraph references a footnote.

    ``footnote_id`` pins which footnote by its one-based position among the
    document's footnote references, and ``expected_content`` names text the
    note must contain. With no selector every paragraph is searched.
    """
    return note_reference_matches(doc, rule, "footnote")


def check_word_numbering_start_override(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """A list restarts one of its levels at a stated number, where the seed did not.

    What a reader sees is a list item showing that number at the start of
    its level. Word stores "restart at" as a ``w:startOverride`` on the list
    instance, and a list built on a definition of its own states the number
    as its level's ``w:start``; both show the same, so the rule reads the
    numbers the body shows (:func:`word_list_counts`). A level shows the
    number where it begins counting, and that paragraph -- found in the seed
    by its text -- must have been an item of a list at that level there,
    showing another number: a list that already started there does not
    count, and neither does a paragraph that only now becomes a list item,
    which starts a new list rather than restarting one. ``text`` names the
    item that restarts, by text it contains. ``level`` is one-based.
    Without a seed, an override on a list instance some paragraph uses at
    that level is read, as before, or with ``text`` the item holding it
    has to begin counting at the number.
    """
    expected = rule.integer("expected_start", minimum=0)
    level = rule.params.get("level", 1)
    if expected is None or not isinstance(level, int) or isinstance(level, bool):
        return False
    wanted = norm_key(rule.params.get("text", ""))
    seed = context.seed_document() if context is not None else None
    if seed is None and not wanted:
        return stated_start_override(doc, level - 1, expected)
    numbers, starts = word_list_counts(doc)
    seed_shown: dict[str, list[int]] = {}
    if seed is not None:
        seed_numbers, _ = word_list_counts(seed)
        for paragraph in word_body_paragraphs(seed):
            reference = word_list_reference(seed, paragraph)
            shown = seed_numbers.get(paragraph) if reference is not None and reference[1] == level - 1 else None
            if shown is not None:
                seed_shown.setdefault(norm_key(word_paragraph_text(paragraph, seed)), []).append(shown)
    for paragraph in starts:
        reference = word_list_reference(doc, paragraph)
        if reference is None or reference[1] != level - 1 or numbers.get(paragraph) != expected:
            continue
        key = norm_key(word_paragraph_text(paragraph, doc))
        if wanted and wanted not in key:
            continue
        if seed is None:
            return True
        before = seed_shown.get(key)
        if before and all(number != expected for number in before):
            return True
    return False


def stated_start_override(doc: OpenXmlPackage, ilvl: int, expected: int) -> bool:
    """Whether a list instance some body paragraph uses at ``ilvl`` overrides that level's start
    to ``expected``: the stored form of Word's "restart at", read when there is no seed."""
    used = {
        (num_id, ns_attr(numbered, WORDPROCESSINGML_NS, "ilvl", ""))
        for paragraph in word_body_paragraphs(doc)
        if (num_id := paragraph_num_id(doc, paragraph))
        and (numbered := word_paragraph_numbering_level(doc, paragraph)) is not None
    }
    numbering = doc.xml("word/numbering.xml")
    for instance in child_elements(numbering, "num", ns=WORDPROCESSINGML_NS):
        if (ns_attr(instance, WORDPROCESSINGML_NS, "numId", ""), str(ilvl)) not in used:
            continue
        for override in child_elements(instance, "lvlOverride", ns=WORDPROCESSINGML_NS):
            if ns_attr(override, WORDPROCESSINGML_NS, "ilvl", "") != str(ilvl):
                continue
            start = first_child(override, "startOverride", ns=WORDPROCESSINGML_NS)
            if start is None:
                start = first_child(first_child(override, "lvl", ns=WORDPROCESSINGML_NS), "start", ns=WORDPROCESSINGML_NS)
            if word_decimal_number_value(ns_attr(start, WORDPROCESSINGML_NS, "val")) == expected:
                return True
    return False


def paragraph_num_id(doc: OpenXmlPackage, paragraph: ET.Element) -> str:
    """The ``w:numId`` a paragraph is numbered with, or "" when it is not numbered.

    It is read from the paragraph's own ``w:numPr`` or, failing that, from
    its style chain, the way :func:`word_paragraph_numbering_level` resolves
    it; ``0`` removes the numbering.
    """
    direct = first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS)
    sources = ([direct] if direct is not None else []) + word_style_property_sources(
        doc, word_paragraph_style(doc, paragraph)
    )
    for properties in sources:
        number = first_child(first_child(properties, "numPr", ns=WORDPROCESSINGML_NS), "numId", ns=WORDPROCESSINGML_NS)
        if number is not None:
            value = ns_attr(number, WORDPROCESSINGML_NS, "val", "")
            return "" if value == "0" else value
    return ""


NOTE_KINDS = {"footnote": ("footnote",), "endnote": ("endnote",), "any": ("footnote", "endnote")}


def check_word_note_text_contains(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Some footnote or endnote contains ``expected_text``.

    ``note_kind`` is ``footnote``, ``endnote`` or ``any`` (the default), for
    tasks that accept either kind of note. Comparison ignores whitespace and
    case.
    """
    wanted = norm_key(rule.params["expected_text"])
    if not wanted:
        return False
    return any(
        wanted in norm_key(word_element_display_text(note, doc))
        for kind in NOTE_KINDS[rule.params.get("note_kind", "any")]
        for note in note_items(doc, kind)
    )


def check_word_no_footnotes(doc: OpenXmlPackage) -> bool:
    """No footnote the document shows has visible text.

    A footnote is shown where the body carries its reference mark
    (``w:footnoteReference``), so a note left in the footnotes part with no
    reference to it is not read. A shown note passes once its text is
    emptied; its reference mark and number do not count as text. A reference
    to a note the footnotes part does not hold is a broken document and
    fails.
    """
    notes = {
        ns_attr(note, WORDPROCESSINGML_NS, "id", ""): note
        for note in note_items(doc, "footnote")
    }
    for reference in descendants(doc.word_document(), "footnoteReference"):
        note = notes.get(ns_attr(reference, WORDPROCESSINGML_NS, "id", ""))
        if note is None or norm_key(word_element_display_text(note, doc)):
            return False
    return True


def selected_paragraph_border(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> ET.Element | None:
    """Return one effective border side on the selected paragraph.

    Each side resolves on its own (:func:`word_paragraph_border`); the
    result may be a side stated ``none`` or ``nil``, which draws nothing.
    """
    paragraph = word_select_paragraph(doc, rule.params)
    if paragraph is None:
        return None
    return word_paragraph_border(
        word_paragraph_property_sources(doc, paragraph),
        rule.params["side"],
    )


LIBREOFFICE_BORDER_WIDTHS = {
    "thick": (2.0, 0.0),
    "double": (3.0, 0.0),
    "triple": (3.0, 0.0),
    "doubleWave": (3.0, 0.0),
    "dashDotStroked": (3.0, 0.0),
    "thinThickSmallGap": (1.0, 1.5),
    "thickThinSmallGap": (1.0, 1.5),
    "thinThickThinSmallGap": (1.0, 1.5),
    "thinThickMediumGap": (2.0, 0.0),
    "thickThinMediumGap": (2.0, 0.0),
    "thinThickThinMediumGap": (2.0, 0.0),
    "thinThickLargeGap": (1.0, 2.25),
    "thickThinLargeGap": (1.0, 2.25),
    "thinThickThinLargeGap": (1.0, 2.25),
    "threeDEmboss": (2.0, 0.0),
    "threeDEngrave": (2.0, 0.0),
    "outset": (2.0, 0.75),
    "inset": (2.0, 0.75),
}
"""The width LibreOffice shows for a border style, as a factor of ``w:sz`` and points added.

``w:sz`` is the width of one line of the border, which is what Word's
Width field shows. LibreOffice's Width field shows the whole border --
every line and the gaps between them -- and converts on open and save:
a double border of ``w:sz`` 4 (half a point) is LibreOffice's 1.5-point
Double, and a thin-thick border adds fixed lines and gaps to it. A style
not listed draws one line, and both applications show ``w:sz``.
"""


def border_widths_points(border: ET.Element | None) -> tuple[float, ...]:
    """The widths, in points, a border's ``w:sz`` shows: Word's, then LibreOffice's when it differs.

    Either is the border's width as one of the applications shows it, so
    a task stating a width in either application's terms is met by both
    (:data:`LIBREOFFICE_BORDER_WIDTHS`); an unreadable size has none.
    """
    size = word_decimal_number_value(ns_attr(border, WORDPROCESSINGML_NS, "sz", ""))
    if size is None:
        return ()
    word = size / 8.0
    factor, added = LIBREOFFICE_BORDER_WIDTHS.get(ns_attr(border, WORDPROCESSINGML_NS, "val", ""), (1.0, 0.0))
    libreoffice = word * factor + added
    return (word,) if libreoffice == word else (word, libreoffice)


def border_width_matches(border: ET.Element | None, expected: object) -> bool:
    """Whether a drawn border shows the expected width in Word or LibreOffice (:func:`border_widths_points`)."""
    return word_border_drawn(border) and any(
        numbers_close(width, expected, POINT_TOLERANCE) for width in border_widths_points(border)
    )


PARAGRAPH_BORDER_SIDES = ("top", "bottom", "left", "right", "between", "bar")
"""The borders a paragraph can be asked about.

``between`` is the line Word draws between consecutive paragraphs that share
the border, and ``bar`` the one down the side of the block; neither is one
of the four edges, but both live in the same ``w:pBdr``.
"""


def check_word_paragraph_border_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected paragraph has one effective border style."""
    if not stated_choice(rule.params.get("side"), PARAGRAPH_BORDER_SIDES):
        return False
    if word_select_paragraph(doc, rule.params) is None:
        return False
    border = selected_paragraph_border(doc, rule)
    expected = word_border_style_key(rule.params["expected_style"])
    if expected == "none":
        return not word_border_drawn(border)
    return word_border_drawn(border) and word_border_style_key(
        ns_attr(border, WORDPROCESSINGML_NS, "val", "")
    ) == expected


def check_word_paragraph_border_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected paragraph has one effective border width (:func:`border_width_matches`);
    a side that draws nothing has none."""
    return border_width_matches(selected_paragraph_border(doc, rule), rule.params["expected_points"])


def check_word_paragraph_border_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected paragraph has one effective border color, theme colours resolved.

    An omitted or ``auto`` colour is the automatic border colour, black; a
    side that draws nothing has no colour, and neither has one whose
    ``w:color`` is not the cache of the theme colour beside it, which Word
    and LibreOffice paint differently (:func:`word_element_shown_color`).
    """
    border = selected_paragraph_border(doc, rule)
    shown = word_element_shown_color(doc, border, "color")
    return word_border_drawn(border) and shown is not None and compare_color(
        shown,
        word_expected_color(doc, rule.params["expected_color"]),
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
    )


RULE_SPECS: list[RuleSpec] = [
    # text and structure
    RuleSpec("word_paragraph_contains_text", check_word_paragraph_contains_text),
    RuleSpec("word_paragraph_matches_pattern", check_word_paragraph_matches_pattern),
    RuleSpec("word_blank_paragraph_limit", check_word_blank_paragraph_limit),
    RuleSpec("word_section_contains_text", check_word_section_contains_text),
    RuleSpec("word_paragraph_in_section", check_word_paragraph_in_section),
    RuleSpec("word_paragraphs_section_relation", check_word_paragraphs_section_relation),
    RuleSpec("word_paragraph_break_count", check_word_paragraph_break_count, adapter=RuleAdapter.RULE_CONTEXT),
    # alignment, indentation, spacing
    RuleSpec("word_paragraph_alignment", check_word_paragraph_alignment),
    RuleSpec(
        "word_textbox_paragraph_alignment",
        check_word_textbox_paragraph_alignment,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=textbox_paragraph_present,
    ),
    RuleSpec("word_paragraph_indent", check_word_paragraph_indent, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "word_textbox_paragraph_first_line_indent_chars",
        check_word_textbox_paragraph_first_line_indent_chars,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=textbox_paragraph_present,
    ),
    RuleSpec("word_paragraph_before_spacing", check_word_paragraph_before_spacing),
    RuleSpec("word_paragraph_after_spacing", check_word_paragraph_after_spacing),
    RuleSpec("word_paragraph_line_spacing", check_word_paragraph_line_spacing),
    RuleSpec("word_paragraph_line_rule", check_word_paragraph_line_rule),
    RuleSpec("word_style_paragraph_spacing", check_word_style_paragraph_spacing, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_paragraph_style_spacing", check_word_paragraph_style_spacing),
    RuleSpec("word_section_columns_spacing", check_word_section_columns_spacing),
    RuleSpec(
        "word_style_paragraphs_layout",
        check_word_style_paragraphs_layout,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=word_style_paragraphs_present,
    ),
    # outline level, pagination, numbering, drop cap, drawings
    RuleSpec("word_paragraph_outline_level", check_word_paragraph_outline_level),
    RuleSpec("word_paragraph_keep_next", check_word_paragraph_keep_next),
    RuleSpec("word_paragraph_keep_lines", check_word_paragraph_keep_lines),
    RuleSpec("word_paragraph_widow_control", check_word_paragraph_widow_control),
    RuleSpec(
        "word_paragraph_contextual_spacing",
        check_word_paragraph_contextual_spacing,
    ),
    RuleSpec("word_paragraph_snap_to_grid", check_word_paragraph_snap_to_grid),
    RuleSpec("word_paragraph_shading", check_word_paragraph_shading),
    RuleSpec("word_paragraph_page_break_before", check_word_paragraph_page_break_before),
    RuleSpec("word_paragraph_numbering", check_word_paragraph_numbering),
    RuleSpec("word_paragraph_numbering_suffix", check_word_paragraph_numbering_suffix),
    RuleSpec("word_paragraph_numbering_size", check_word_paragraph_numbering_size),
    RuleSpec("word_paragraph_list_number", check_word_paragraph_list_number),
    RuleSpec("word_paragraph_contains_drawing", check_word_paragraph_contains_drawing),
    RuleSpec("word_horizontal_line_count", check_word_horizontal_line_count),
    RuleSpec("word_paragraph_border_style", check_word_paragraph_border_style),
    RuleSpec("word_paragraph_border_width", check_word_paragraph_border_width),
    RuleSpec("word_paragraph_border_color", check_word_paragraph_border_color),
    # fields, links, captions, bibliography
    RuleSpec("word_field_code", check_word_field_code),
    RuleSpec("word_merge_field", check_word_merge_field),
    RuleSpec("word_date_time_field_format", check_word_date_time_field_format),
    RuleSpec("word_cross_reference", check_word_cross_reference),
    RuleSpec("word_email_link", check_word_email_link),
    RuleSpec("word_caption", check_word_caption),
    RuleSpec("word_bibliography", check_word_bibliography),
    RuleSpec("word_following_paragraph_prefix", check_word_following_paragraph_prefix),
    # footnotes and endnotes
    RuleSpec("word_paragraph_endnote_reference", check_word_paragraph_endnote_reference),
    RuleSpec("word_paragraph_footnote_reference", check_word_paragraph_footnote_reference),
    RuleSpec(
        "word_numbering_start_override",
        check_word_numbering_start_override,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("word_note_text_contains", check_word_note_text_contains),
    RuleSpec("word_no_footnotes", check_word_no_footnotes, adapter=RuleAdapter.DOCUMENT),
]
