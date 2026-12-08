#!/usr/bin/env python3
"""Workbook helpers shared by the SpreadsheetML rule modules.

The rule modules are split by subject, but the helpers that read a rule's
parameters and the helpers that walk the document are shared across those
subjects. Keeping them here lets each rule module depend on one layer
instead of on its siblings, which is what previously forced the package
into an import cycle, and keeps one parameter from meaning two things in
two modules.
"""
from __future__ import annotations

import datetime as dt
import math
import re
import sys
import unicodedata
import weakref
import xml.etree.ElementTree as ET
from contextvars import ContextVar
from ..ooxml import (
    DRAWINGML_CHART_NS,
    EXCEL_MAX_COLUMN,
    EXCEL_MAX_ROW,
    REL_NS,
    Compare,
    OpenXmlPackage,
    child_elements,
    descendants,
    excel_shift_formula_references,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    mce_shown_iter,
    normalize_text,
    ns_attr,
    qname,
    split_values,
    text_of_xml,
    unqualified_attr,
    xsd_unsigned_int_value,
)
from ..models import RuleDefinition
from ..rules_common import (
    CURRENCY_SYMBOL,
    DRAWING_SCHEME_COLOR_SLOTS,
    SPREADSHEET_THEME_COLOR_SLOTS,
    canonical_ooxml_color,
    excel_number_format_sections,
    excel_number_format_skeleton,
    norm_key,
    number_format_span,
    section_shows_digits,
    seed_in_scope,
    theme_scheme_rgb,
)
from collections.abc import Callable, Iterable, Sequence


# ---------------------------------------------------------------------------
# Rule parameters and comparison
#
# Every rule reads its parameters through these, so a parameter means the same
# thing in every module: a missing or ill-typed value reads as unstated rather
# than as a value the rule then has to guess at.
# ---------------------------------------------------------------------------

def text_value(rule: RuleDefinition, name: str) -> str:
    """The text one parameter states."""
    return str(rule.params.get(name) or "")


def texts(rule: RuleDefinition, name: str) -> list[str]:
    """The text values one parameter states, separated by ``|``."""
    return excel_alternatives(rule.params.get(name))


def choice(rule: RuleDefinition, name: str, allowed: Sequence[str]) -> str:
    """An enumerated parameter, or "" when the rule states nothing it allows.

    The value is returned as ``allowed`` spells it, and it may be stated in
    any casing: ``Center`` names ``center``. A casing that fits more than one
    allowed value names none of them.
    """
    value = str(rule.params.get(name) or "").strip()
    if value in allowed:
        return value
    folded = [item for item in allowed if item.casefold() == value.casefold()]
    return folded[0] if len(folded) == 1 else ""


def relation(rule: RuleDefinition, name: str, allowed: Sequence[str], default: str) -> str:
    """A relation parameter, falling back to the relation a rule assumes."""
    value = str(rule.params.get(name) or default)
    return value if value in allowed else ""


NUMERIC_COMPARISONS = (
    Compare.EQUALS,
    Compare.NOT_EQUALS,
    Compare.GREATER_THAN,
    Compare.GREATER_OR_EQUAL,
    Compare.LESS_THAN,
    Compare.LESS_OR_EQUAL,
)
"""The relations a number can stand in; containment is a relation of texts."""


def comparison(rule: RuleDefinition, name: str) -> Compare | None:
    """A numeric comparison parameter, equality by default, or None when it names no comparison.

    A comparison the rule spells as none of :data:`NUMERIC_COMPARISONS` --
    a text relation such as ``contains`` among them -- says nothing a number
    can be held to, so the rule answers neither it nor its negation, rather
    than failing as a fault of the scorer.
    """
    return comparison_if_allowed(rule, name, NUMERIC_COMPARISONS)


def comparison_if_allowed(
    rule: RuleDefinition,
    name: str,
    allowed: Sequence[Compare],
) -> Compare | None:
    """Return a comparison only when the rule's explicit value is supported."""
    try:
        value = Compare(str(rule.params.get(name) or Compare.EQUALS))
    except ValueError:
        return None
    return value if value in allowed else None


_WORD_CHARACTER = re.compile(r"[A-Za-z0-9_]")
"""A character that continues the word, number or cell address it touches."""


def _folded_with_gaps(value: object) -> tuple[str, frozenset[int]]:
    """A value as :func:`norm_key` folds it, and where its whitespace stood.

    A gap is recorded at the index of the first character after a run of
    whitespace, so a match can still end or begin where the reader saw a
    word break after the whitespace itself has been dropped.
    """
    out: list[str] = []
    gaps: set[int] = set()
    length = 0
    after_space = False
    for char in "" if value is None else str(value):
        if char.isspace():
            after_space = True
            continue
        folded = norm_key(char)
        if not folded:
            continue
        if after_space:
            gaps.add(length)
            after_space = False
        out.append(folded)
        length += len(folded)
    return "".join(out), frozenset(gaps)


def _continues(text: str, before: int, after: int) -> bool:
    """Whether ``text[before]`` and ``text[after]`` belong to one token.

    Two word characters do, and so do the digits on either side of a decimal
    point, which is what keeps ``3`` from being found in ``3.5``.
    """
    if not (0 <= before < after < len(text)):
        return False
    if after - before == 1:
        return bool(
            _WORD_CHARACTER.match(text[before]) and _WORD_CHARACTER.match(text[after])
        )
    return text[before].isdigit() and text[after].isdigit() and text[before + 1:after] == "."


def _bounded_occurrence(haystack: str, gaps: frozenset[int], needle: str) -> bool:
    """Whether ``needle`` occurs in ``haystack`` without cutting a token.

    An occurrence counts only when neither of its ends falls inside a longer
    word, number or address: ``A1`` is not in ``A10``, ``80`` is not in
    ``800`` and ``SafetyTrendPivot`` is not in ``SafetyTrendPivot2``. An end
    standing at a gap the whitespace left, or on a character that is not a
    word character (a CJK character, a comma, a bracket), is a boundary.
    """
    start = haystack.find(needle)
    while start >= 0:
        end = start + len(needle)
        left_cut = start not in gaps and (
            _continues(haystack, start - 1, start) or _continues(haystack, start - 2, start)
        )
        right_cut = end not in gaps and (
            _continues(haystack, end - 1, end) or _continues(haystack, end - 1, end + 1)
        )
        if not left_cut and not right_cut:
            return True
        start = haystack.find(needle, start + 1)
    return False


def text_matches(actual: object, expected: str, exactly: bool = False) -> bool:
    """Whether one text value equals or contains one expectation.

    Both sides are compared with whitespace removed and case folded. Without
    ``exactly`` the expectation may be a fragment of the value, but only a
    whole-token fragment: a longer reference, number or name that merely
    starts or ends with the expected text is a different value, not one that
    contains it. A rule whose parameter names a whole value -- a reference, a
    threshold, a formula argument, an object's name -- asks ``exactly``.
    """
    needle = norm_key(expected)
    if not needle:
        return False
    if exactly:
        return norm_key(actual) == needle
    haystack, gaps = _folded_with_gaps(actual)
    return _bounded_occurrence(haystack, gaps, needle)


def texts_match(actual: object, expected: Sequence[str], wanted: str) -> bool:
    """Whether one text value satisfies a relation against its expectations."""
    if not expected or not wanted:
        return False
    if wanted == "contains_all":
        return all(text_matches(actual, value) for value in expected)
    if wanted == "absent":
        return not any(text_matches(actual, value) for value in expected)
    return any(text_matches(actual, value, wanted == "equals") for value in expected)


def theme_color_slot(expected: str) -> str:
    """The ``a:clrScheme`` slot a theme colour a task names paints with, or "" for any other colour.

    The name is read with the usual colour aliases (``Accent 1``, ``Text 1``),
    and the text and background names paint with the slots
    :data:`~..rules_common.DRAWING_SCHEME_COLOR_SLOTS` maps them to, so
    ``tx1`` and ``dk1`` are one colour, as are ``bg1`` and ``lt1``.
    """
    name = canonical_ooxml_color(expected).lower()
    name = DRAWING_SCHEME_COLOR_SLOTS.get(name, name)
    return next((slot for slot in SPREADSHEET_THEME_COLOR_SLOTS if slot.lower() == name), "")


def theme_color_rgb(expected: str, theme: ET.Element | None) -> str:
    """The hex the workbook's ``theme`` gives a theme colour a task names (:func:`theme_color_slot`), or "".

    "" also when the theme does not define the slot, or the workbook has no
    theme part.
    """
    slot = theme_color_slot(expected)
    return theme_scheme_rgb(theme, slot) if slot else ""


BORDER_SIDES = ("left", "right", "top", "bottom", "all")
"""The sides a conditional format's border is asked about, with ``all``
naming every one of the four, as Excel's All Borders draws them
(:func:`excel_border_named_sides`)."""

BORDER_EDGE_SIDES = ("left", "right", "top", "bottom")
"""The four edges, in the order a border element stores them."""

BORDER_STYLED_SIDES = ("left", "right", "top", "bottom", "diagonal", "all")
"""The sides a line style or colour is asked about.

``all`` names every edge, as Excel's All Borders draws them: one side out of
four carrying the style the task named does not answer a task asking what
the cell's border looks like.
"""


def addresses(rule: RuleDefinition) -> list[str]:
    """The cells one rule visits, given as A1 addresses or ranges.

    A part naming no cell, or more of them than a rule visits
    (:data:`ADDRESS_CELL_LIMIT`), leaves the whole parameter naming none, so
    a rule is never judged on the cells of its other parts alone.
    """
    expanded = [excel_expand_refs(part) for part in texts(rule, "addresses")]
    if not all(expanded):
        return []
    return [address for cells in expanded for address in cells]


def sheets(doc: OpenXmlPackage, rule: RuleDefinition) -> list[str]:
    """The worksheets one rule reads.

    A ``sheet`` naming no worksheet of this workbook selects none, so the rule
    is never satisfied by a worksheet that is not there.
    """
    return excel_selected_sheet_names(doc, text_value(rule, "sheet"))


def on_selected_sheets(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[str], bool | None],
    negated: bool = False,
    kept: Callable[[OpenXmlPackage, str], Iterable[str]] | None = None,
) -> bool:
    """Whether the worksheets a rule's ``sheet`` selects (:func:`sheets`) satisfy it.

    ``holds`` answers the rule on one worksheet, or None when that worksheet
    has nothing the rule asks about. A rule asking for something to be made
    is satisfied by one selected worksheet, which with ``sheet`` omitted is
    whichever one the task changed. A negation -- something asked to be
    gone, turned off, or put back to what a worksheet nobody touched already
    shows -- is judged on every selected worksheet that has what it asks
    about, and there has to be one: otherwise a second worksheet left alone
    would answer it for the one the task changed, and a worksheet with
    nothing there would answer it by lacking it. A chartsheet holds no
    cells, rows or columns, so a negation passes it over.

    A format can also be taken off by taking away what it formats: a cell
    cleared of its text has no italic left, and a row deleted takes its
    hidden flag with it while the row below moves up unhidden. So, given
    ``kept`` and the seed, the file the submission started from
    (:func:`~..rules_common.seed_in_scope`), each judged worksheet also has
    to keep the content the negation is about (:func:`seed_cells_kept`).
    """
    selected = sheets(doc, rule)
    if not negated:
        return any(holds(sheet) for sheet in selected)
    answers = [
        (sheet, holds(sheet))
        for sheet in selected
        if local_name(getattr(doc.excel_sheet_root(sheet), "tag", "")) == "worksheet"
    ]
    judged = [(sheet, answer) for sheet, answer in answers if answer is not None]
    return bool(judged) and all(
        answer and (kept is None or seed_cells_kept(doc, rule, sheet, kept))
        for sheet, answer in judged
    )


def seed_cells_kept(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    sheet: str,
    cells: Callable[[OpenXmlPackage, str], Iterable[str]],
) -> bool:
    """Whether the cells a negation is about still hold what they held in the seed.

    ``cells(seed, seed_sheet)`` names them, read on the seed's own worksheet
    for ``sheet`` (:func:`seed_sheet_name`), and each has to hold its seed
    value on ``sheet`` (:func:`excel_cell_kept`). Without the seed, or for a
    worksheet the seed does not have, nothing is asked.
    """
    seed = seed_in_scope(doc)
    if seed is None:
        return True
    seed_sheet = seed_sheet_name(seed, rule, sheet)
    if seed.excel_sheet_path(seed_sheet) is None:
        return True
    return all(
        excel_cell_kept(seed, doc, sheet, address, seed_sheet)
        for address in cells(seed, seed_sheet)
    )


_SHEET_FORMATS: weakref.WeakKeyDictionary[
    OpenXmlPackage, dict[str, tuple[dict[int, int], list[tuple[int, int, int]]]]
] = weakref.WeakKeyDictionary()
"""Each open workbook's row and column formats, by worksheet path, read once."""


def _sheet_formats(
    doc: OpenXmlPackage,
    path: str,
) -> tuple[dict[int, int], list[tuple[int, int, int]]]:
    """The formats one worksheet gives whole rows and whole columns.

    The rows are the ones stating ``customFormat``, by number; a row without
    it states no format, whatever ``s`` it carries. The columns are every
    ``col`` span, as (first, last, style) in the order the worksheet writes
    them, a span stating no ``style`` giving its columns the first format,
    and one whose ``max`` falls before its ``min`` covering no column.
    """
    cached = _SHEET_FORMATS.setdefault(doc, {})
    if path not in cached:
        root = doc.xml(path)
        rows = {
            number: xsd_unsigned_int_value(unqualified_attr(element, "s", "")) or 0
            for element in descendants(root, "row")
            if unqualified_attr(element, "customFormat", "").strip().lower() in ("1", "true")
            and (number := xsd_unsigned_int_value(unqualified_attr(element, "r", ""))) is not None
        }
        columns = [
            (first, last, style)
            for element in descendants(root, "col")
            if (first := xsd_unsigned_int_value(unqualified_attr(element, "min", ""))) is not None
            and (last := xsd_unsigned_int_value(unqualified_attr(element, "max", ""))) is not None
            and first <= last
            for style in [xsd_unsigned_int_value(unqualified_attr(element, "style", "")) or 0]
        ]
        cached[path] = (rows, columns)
    return cached[path]


_STYLE_TABLES: weakref.WeakKeyDictionary[OpenXmlPackage, dict[str, list[ET.Element]]] = (
    weakref.WeakKeyDictionary()
)
"""Each open workbook's stylesheet tables, by table name, read once."""


def _style_table(doc: OpenXmlPackage, table: str, entry: str) -> list[ET.Element]:
    """The entries of one stylesheet table, such as the ``xf`` of ``cellXfs``.

    A rule reads the format of every cell it names, so the table is found in
    the stylesheet once per workbook rather than once per cell.
    """
    cached = _STYLE_TABLES.setdefault(doc, {})
    if table not in cached:
        cached[table] = child_elements(first_descendant(doc.xml("xl/styles.xml"), table), entry)
    return cached[table]


_UNSTYLED_CELL_READER: ContextVar[str] = ContextVar("excel_unstyled_cell_reader", default="excel")
"""Whose reading :func:`excel_cell_style_index` gives a written cell stating no
format: ``excel`` draws it with the first format, ``libreoffice`` with its
row's or column's (:func:`excel_holds_as_shown`)."""


def excel_cell_style_index(doc: OpenXmlPackage, sheet: str, address: str) -> int | None:
    """The ``cellXfs`` index one cell is drawn with, or None when there is no such cell.

    A cell the worksheet writes names its format with ``s``. A cell it does
    not write -- an empty cell nobody formatted on its own -- is still
    drawn, with the format of its row when the row states ``customFormat``,
    else of its column, else the first format, which is how Excel and
    LibreOffice show a whole row or column formatted at once. Of overlapping
    column spans the first in document order that covers the column governs
    it, as LibreOffice shows it and as :func:`~.cell.column_element` reads
    the column's width and visibility.

    A written cell stating no ``s`` is drawn by Excel with the first format
    and by LibreOffice as a cell it does not write, with its row's or its
    column's; which of the two is read is set by
    :func:`excel_holds_as_shown`, and Excel's is read outside it.
    """
    path = doc.excel_sheet_path(sheet)
    column, row = excel_cell_coordinates(address)
    if path is None or column <= 0 or row <= 0:
        return None
    cell = doc.excel_cell(sheet, address)
    stated = unqualified_attr(cell, "s")
    if cell is not None and (stated is not None or _UNSTYLED_CELL_READER.get() == "excel"):
        return xsd_unsigned_int_value(stated or "") or 0
    return _line_format(doc, path, column, row)


def _line_format(doc: OpenXmlPackage, path: str, column: int, row: int) -> int:
    """The format a cell takes from its row, else its column, else the first (:func:`excel_cell_style_index`)."""
    rows, columns = _sheet_formats(doc, path)
    if row in rows:
        return rows[row]
    return next((style for first, last, style in columns if first <= column <= last), 0)


def excel_holds_as_shown(doc: OpenXmlPackage, check: Callable[[], bool]) -> bool:
    """Whether a check holds both as Excel and as LibreOffice show a workbook's cell formats.

    A cell the worksheet writes without naming a format is drawn by Excel
    with the first format, and by LibreOffice with the format of its row or
    its column, which LibreOffice then writes onto the cell when it saves.
    ``openpyxl`` leaves cells so when a whole row or column is formatted
    after they were filled. The check is run under each reading
    (:func:`excel_cell_style_index`) and passes only when both pass: a
    format the two show differently then fails the assertion and its
    negation alike. A workbook with no such cell in a row or column given a
    format other than the first reads the same either way and is checked
    once.
    """
    if not check():
        return False
    if not _excel_has_unstyled_cells_in_formatted_lines(doc):
        return True
    token = _UNSTYLED_CELL_READER.set("libreoffice")
    try:
        return check()
    finally:
        _UNSTYLED_CELL_READER.reset(token)


_UNSTYLED_CELLS: weakref.WeakKeyDictionary[OpenXmlPackage, bool] = weakref.WeakKeyDictionary()
"""Whether each open workbook has a cell Excel and LibreOffice format differently, read once."""


def _excel_has_unstyled_cells_in_formatted_lines(doc: OpenXmlPackage) -> bool:
    """Whether any worksheet of a workbook has a cell Excel and LibreOffice format differently."""
    if doc not in _UNSTYLED_CELLS:
        _UNSTYLED_CELLS[doc] = any(
            _unstyled_cells_in_formatted_lines(doc, path)
            for path in doc.excel_sheet_paths().values()
        )
    return _UNSTYLED_CELLS[doc]


def _unstyled_cells_in_formatted_lines(doc: OpenXmlPackage, path: str) -> bool:
    """Whether one worksheet writes a cell stating no format in a row or column that has one.

    Only a row or column format other than the first counts, since the
    first is what Excel draws the cell with.
    """
    rows, columns = _sheet_formats(doc, path)
    if not any(rows.values()) and not any(style for _, _, style in columns):
        return False
    for cell in descendants(doc.xml(path), "c"):
        column, row = excel_cell_coordinates(unqualified_attr(cell, "r", ""))
        if unqualified_attr(cell, "s") is None and column > 0 and row > 0 and _line_format(doc, path, column, row):
            return True
    return False


def excel_cell_xf(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> ET.Element | None:
    """The cell-format xf one cell is drawn with (:func:`excel_cell_style_index`).

    None means the worksheet or the address is not there, or the index names
    no format.
    """
    style_index = excel_cell_style_index(doc, sheet, address)
    if style_index is None:
        return None
    xfs = _style_table(doc, "cellXfs", "xf")
    return xfs[style_index] if 0 <= style_index < len(xfs) else None


def excel_cell_number_format(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """The number-format code one cell is drawn with, or "" when it has none.

    The format is read off :func:`excel_cell_xf`, so an empty cell takes its
    row's or its column's format like every other property.
    """
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return ""
    format_id = xsd_unsigned_int_value(unqualified_attr(xf, "numFmtId", "0"))
    return "" if format_id is None else doc.excel_number_format_codes().get(format_id, "")


def excel_cell_font(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> ET.Element | None:
    """Return the font element referenced by a cell's style."""
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    font_id = xsd_unsigned_int_value(unqualified_attr(xf, "fontId", "")) or 0
    font_list = _style_table(doc, "fonts", "font")
    return font_list[font_id] if 0 <= font_id < len(font_list) else None


def excel_default_font(doc: OpenXmlPackage) -> ET.Element | None:
    """The workbook's default font: the one the Normal cell style uses."""
    normal = next(iter(_style_table(doc, "cellStyleXfs", "xf")), None)
    font_id = xsd_unsigned_int_value(unqualified_attr(normal, "fontId", "")) or 0
    fonts = _style_table(doc, "fonts", "font")
    return fonts[font_id] if 0 <= font_id < len(fonts) else None


def excel_cell_runs(doc: OpenXmlPackage, sheet: str, address: str) -> list[ET.Element]:
    """The rich-text runs one cell's text is written in, or [] for plain text.

    The runs sit in the cell's inline string or in the shared string it
    points at. A run with no text shows nothing, so it is left out.
    """
    cell = doc.excel_cell(sheet, address)
    kind = unqualified_attr(cell, "t", "")
    if kind == "inlineStr":
        holder = first_child(cell, "is")
    elif kind == "s":
        index = xsd_unsigned_int_value(text_of_xml(first_child(cell, "v")).strip())
        items = child_elements(doc.xml("xl/sharedStrings.xml"), "si")
        holder = items[index] if index is not None and index < len(items) else None
    else:
        return []
    return [run for run in child_elements(holder, "r") if text_of_xml(first_child(run, "t"))]


def excel_run_font(run: ET.Element, cell_font: ET.Element, default_font: ET.Element | None) -> ET.Element:
    """The font one rich-text run is drawn in, spelled as a cell ``font``.

    A run without ``rPr`` takes the cell's own font. A run with ``rPr``
    replaces it: what the run states wins and what it leaves out is the
    workbook default rather than the cell's font, which is how LibreOffice
    draws a partial ``rPr``. The run names its typeface ``rFont`` where a
    font says ``name``, so it is renamed for callers reading a font.
    """
    properties = first_child(run, "rPr")
    if properties is None:
        return cell_font
    stated: dict[str, ET.Element] = {}
    for child in properties:
        local = local_name(child.tag)
        if local == "rFont":
            child = ET.Element(child.tag[: -len(local)] + "name", child.attrib)
            local = "name"
        stated.setdefault(local, child)
    merged = ET.Element(cell_font.tag, cell_font.attrib)
    for child in child_elements(default_font):
        merged.append(stated.pop(local_name(child.tag), child))
    merged.extend(stated.values())
    return merged


def excel_cell_fonts(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> list[ET.Element]:
    """The font each visible piece of one cell's text is drawn in.

    A cell of plain text is drawn in its style's font alone. A rich-text cell
    is drawn run by run, and a run stating its own properties overrides the
    style's font for its text, so a rule about how the cell's text looks
    holds only when it holds for every font listed here. An empty list means
    the cell or its font could not be read.
    """
    font = excel_cell_font(doc, sheet, address)
    if font is None:
        return []
    runs = excel_cell_runs(doc, sheet, address)
    if not runs:
        return [font]
    default_font = excel_default_font(doc)
    return [excel_run_font(run, font, default_font) for run in runs]


def excel_cell_border_element(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> ET.Element | None:
    """Return the border element referenced by a cell's style."""
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    border_id = xsd_unsigned_int_value(unqualified_attr(xf, "borderId", "")) or 0
    borders = _style_table(doc, "borders", "border")
    return borders[border_id] if 0 <= border_id < len(borders) else None


def excel_column_index(col_letters: object) -> int:
    """Convert Excel column letters to a one-based column index."""
    total = 0
    for char in str(col_letters or "").upper():
        if "A" <= char <= "Z":
            total = total * 26 + (ord(char) - ord("A") + 1)
    return total


def excel_cell_coordinates(address: object) -> tuple[int, int]:
    """Parse an A1-style address into one-based column and row numbers."""
    match = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", str(address or "").strip())
    if not match:
        return 0, 0
    return excel_column_index(match.group(1)), int(match.group(2))


def excel_cell_locked(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Return whether a cell's protection style is locked."""
    xf = excel_cell_xf(doc, sheet, address)
    protection = first_child(xf, "protection") if xf is not None else None
    return unqualified_attr(protection, "locked", "1").lower() not in (
        "0",
        "false",
    )


def excel_border_side_name(value: str) -> str:
    """Normalize a border-side label to an OOXML border child name."""
    key = norm_key(value)
    return {
        "top": "top",
        "bottom": "bottom",
        "left": "left",
        "right": "right",
    }.get(key, key)


def excel_border_line_drawn(side: ET.Element | None) -> bool:
    """Whether one border side draws a line: it states a style other than ``none``.

    A side stating ``style="none"`` is written out but draws nothing, which
    is also what a side omitting ``style`` means, since ``none`` is the
    schema default; neither counts as a line.
    """
    return unqualified_attr(side, "style", "none") not in ("", "none")


def excel_border_named_sides(side_name: str) -> tuple[str, ...]:
    """The border children one side name covers, expanding ``all`` to the edges."""
    return BORDER_EDGE_SIDES if side_name == "all" else (side_name,)


def excel_address_from_coordinates(col: int, row: int) -> str:
    """Convert one-based column and row numbers to an A1-style address."""
    letters = ""
    while col > 0:
        col, remainder = divmod(col - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return f"{letters}{row}" if letters and row > 0 else ""


ADDRESS_CELL_LIMIT = 20000
"""The most cells a reference may name for a rule to visit them one by one.

A rule about the cells of a range reads every one of them, so a whole data
table -- some hundreds of records across a few dozen columns -- has to fit;
a reference reaching far past any table, such as a column written out to the
last row of the sheet, would have the rule walk a million cells, and is read
as naming none."""


A1_CELL_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})")
"""One A1 cell address: one to three column letters, then the row number."""


def excel_cell_position(address: object) -> tuple[int, int] | None:
    """The one-based column and row of one A1 cell address on the grid, or None.

    The column runs from A to XFD and the row from 1 to 1048576. Anything
    else -- a sheet prefix, two cells written with a space or a comma, a
    whole column -- is not one cell.
    """
    match = A1_CELL_RE.fullmatch(str(address or "").strip())
    if match is None:
        return None
    column, row = excel_column_index(match.group(1)), int(match.group(2))
    if not (1 <= column <= EXCEL_MAX_COLUMN and 1 <= row <= EXCEL_MAX_ROW):
        return None
    return column, row


def excel_expand_refs(value: object, max_cells: int = ADDRESS_CELL_LIMIT) -> list[str]:
    """The cells A1 references name, in order, or [] when they name more than ``max_cells``.

    Each ``|``-separated item is one cell or a ``first:last`` range of them
    (:func:`excel_cell_position`). An item that is neither -- ``Data!A2``,
    ``A2 A3``, ``A2,A3`` -- names no cell, and the whole reference then names
    none, so a rule is never judged on a cell that is not on the sheet, whose
    text would read as empty, nor on the other items alone.
    """
    addresses: list[str] = []
    for item in split_values(value):
        item = str(item or "").replace("$", "").strip()
        if not item:
            continue
        start, colon, end = item.partition(":")
        first = excel_cell_position(start)
        last = excel_cell_position(end) if colon else first
        if first is None or last is None:
            return []
        (start_col, start_row), (end_col, end_row) = first, last
        size = (abs(end_row - start_row) + 1) * (abs(end_col - start_col) + 1)
        if len(addresses) + size > max_cells:
            return []
        for row in range(min(start_row, end_row), max(start_row, end_row) + 1):
            for col in range(min(start_col, end_col), max(start_col, end_col) + 1):
                addresses.append(excel_address_from_coordinates(col, row))
    return addresses


def excel_ref_key(value: object) -> str:
    """Normalize an Excel reference for case-insensitive range comparison.

    A task states a reference the way the formula bar shows it, with a leading
    ``=`` and quotes around the sheet name, while the file stores it without
    the ``=`` and quotes the sheet only when its name needs it; both spellings
    reduce to the same key.
    """
    text = str(value or "").strip().lstrip("=")
    return normalize_text(text.replace("$", "").replace("'", "")).upper()


def excel_references_match(actual: object, expected: object) -> bool:
    """Whether a stored reference names exactly the range a task stated.

    The comparison is on :func:`excel_ref_key`, so anchoring, sheet quoting
    and a leading ``=`` do not matter, but the range has to be the same one: a
    longer range, a different cell or an extra area is a different reference.
    An expectation naming no sheet is compared with the stored reference's
    body alone, because the task then leaves the sheet to the rule's own
    selector.
    """
    wanted = excel_ref_key(expected)
    stated = excel_ref_key(actual)
    if not wanted or not stated:
        return False
    if "!" not in wanted and "!" in stated:
        stated = ",".join(excel_reference_body(part) for part in stated.split(","))
    return stated == wanted


def excel_cell_text(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """The text one cell's stored value reads as, "" for an empty cell.

    This is the stored text (:meth:`~..ooxml.OpenXmlPackage.excel_cell_raw_text`)
    except for a logical value, which is stored as ``1`` or ``0`` and shown
    as ``TRUE`` or ``FALSE``: a comparison ``=A1=0`` displays ``TRUE``, and
    a cell holding the number 1 does not.
    """
    text = doc.excel_cell_raw_text(sheet, address)
    if unqualified_attr(doc.excel_cell(sheet, address), "t", "") != "b":
        return text
    return {"1": "TRUE", "0": "FALSE"}.get(text.strip(), text)


def excel_values_match(actual: object, expected: object) -> bool:
    """Whether a stored value is the value a task stated.

    Two numbers match when they are equal as numbers, so ``80`` and ``80.0``
    are one value and ``800`` is not it; anything else is compared as whole
    text, whitespace and case aside.
    """
    actual_number = finite_float_text(str(actual or "").strip())
    expected_number = finite_float_text(str(expected or "").strip())
    if actual_number is not None and expected_number is not None:
        return actual_number == expected_number
    return text_matches(actual, str(expected or ""), exactly=True)


STORED_NUMBER_RELATIVE_TOLERANCE = 1e-9
"""How far apart two stored numbers may be and still be the one value a cell shows.

A writer reprints a double in its own shortest form -- openpyxl gives a date-time
serial seventeen digits, LibreOffice fifteen -- and a recalculated product lands
on the neighbouring double; both differ in the last few digits only."""


def excel_stored_values_equal(actual: str, expected: str) -> bool:
    """Whether two cells' stored texts are one value.

    Numbers are equal within :data:`STORED_NUMBER_RELATIVE_TOLERANCE` of each
    other, so a number reprinted or recomputed by another writer is the same
    number; any other text has to be the same text.
    """
    actual_number = finite_float_text(actual)
    expected_number = finite_float_text(expected)
    if actual_number is not None and expected_number is not None:
        return math.isclose(
            actual_number,
            expected_number,
            rel_tol=STORED_NUMBER_RELATIVE_TOLERANCE,
            abs_tol=1e-12,
        )
    return actual == expected


def excel_cell_kept(
    seed: OpenXmlPackage,
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    seed_sheet: str = "",
) -> bool:
    """Whether a cell of ``sheet`` still holds the value it held on the seed's ``seed_sheet``.

    ``seed_sheet`` defaults to ``sheet``. The value is the stored one, compared
    with :func:`excel_stored_values_equal`; a cell the seed computed with a
    formula also keeps its value by keeping that formula, since the cached
    result need not have been written. The formula is compared as
    :func:`excel_formula_spelling_key` reads it, so the spelling another
    writer reprints it in is the same formula.
    """
    seed_sheet = seed_sheet or sheet
    if excel_stored_values_equal(
        doc.excel_cell_raw_text(sheet, address),
        seed.excel_cell_raw_text(seed_sheet, address),
    ):
        return True
    formula = excel_formula_spelling_key(seed.excel_formula_text(seed_sheet, address))
    return bool(formula) and excel_formula_spelling_key(doc.excel_formula_text(sheet, address)) == formula


EXCEL_EPOCH = dt.date(1899, 12, 30)
"""Day zero of Excel's 1900 date system for the days from 1900-03-01 on.

Excel counts 1900 as a leap year, as Lotus 1-2-3 did: serial 60 is a
29 February 1900 the calendar does not have, and the days before it count
from 1899-12-31, so 1900-01-01 is serial 1 and 1900-02-28 serial 59.
LibreOffice keeps those serials when it reads and writes a workbook."""

EXCEL_LEAP_DAY_SERIAL = 60
"""The serial of the fictitious 1900-02-29 in Excel's 1900 date system."""


def excel_serial_moment(serial: float, date1904: bool = False) -> dt.datetime | None:
    """The date and time an Excel serial number shows as, or None when it shows none.

    A workbook counts days from :data:`EXCEL_EPOCH`, below the fictitious
    leap day from a day later, or from 1904-01-01 when it uses the 1904
    date system (``workbookPr@date1904``), which Excel and LibreOffice both
    honour. A negative serial is no date: Excel fills the cell with ``#``;
    nor is the leap day, which no calendar date matches. The serial is
    taken to the nearest second, which is the finest field a format
    renders, so a time stored as a binary fraction of a day reads as the
    second it was typed at.
    """
    if serial < 0:
        return None
    try:
        seconds = round(serial * 86400)
    except OverflowError:
        return None
    if date1904:
        start = dt.datetime(1904, 1, 1)
    elif seconds < EXCEL_LEAP_DAY_SERIAL * 86400:
        start = dt.datetime(1899, 12, 31)
    elif seconds < (EXCEL_LEAP_DAY_SERIAL + 1) * 86400:
        return None
    else:
        start = dt.datetime.combine(EXCEL_EPOCH, dt.time())
    try:
        return start + dt.timedelta(seconds=seconds)
    except OverflowError:
        return None


def excel_serial_of_date(date: dt.date, date1904: bool = False) -> int:
    """The serial number a workbook stores for one day, counted as :func:`excel_serial_moment` counts it.

    Only January and February 1900 count from a day later. A day before 1900
    has no serial in Excel; LibreOffice stores it as a negative serial counted
    from :data:`EXCEL_EPOCH`, with no leap day between.
    """
    if date1904:
        return (date - dt.date(1904, 1, 1)).days
    if dt.date(1900, 1, 1) <= date < dt.date(1900, 3, 1):
        return (date - dt.date(1899, 12, 31)).days
    return (date - EXCEL_EPOCH).days


def excel_date_serial_matches(
    actual: str,
    expected: object,
    date_format: str,
    date1904: bool = False,
) -> bool:
    """Match a stored serial against a date after rendering it with the date format.

    The serial is read as :func:`excel_serial_moment` reads it, from the
    start of the workbook's date system.
    """
    actual_num = finite_float_text(actual)
    if actual_num is None or not date_format:
        return False
    expected_text = str(expected or "").strip()
    moment = excel_serial_moment(actual_num, date1904)
    if moment is None:
        return False
    try:
        rendered = _format_date_pattern(moment, date_format)
    except (OverflowError, ValueError):
        return False
    return bool(rendered) and rendered == expected_text


def excel_serial_date_text(serial: float, date_format: str, date1904: bool = False) -> str:
    """The text a serial shows under a date or time format, "" when it shows none.

    The serial is read as :func:`excel_serial_moment` reads it and rendered
    as :func:`_format_date_pattern` renders a pattern.
    """
    moment = excel_serial_moment(serial, date1904)
    if moment is None or not date_format:
        return ""
    try:
        return _format_date_pattern(moment, date_format)
    except (OverflowError, ValueError):
        return ""


DATE_PATTERN_PART = re.compile(
    r'"[^"]*"|\'[^\']*\'|\\.|\[[^\]]*\]|AM/PM|A/P|上午/下午|([yY]+|[mM]+|[dD]+|[hH]+|[sS]+)|.',
    re.IGNORECASE | re.DOTALL,
)
"""One part of a date pattern: a quoted literal, an escaped character, a
bracketed part, a half-day marker, a run of one date or time letter, or any
other character."""

DATE_PATTERN_LOCALE = re.compile(r"\$([^-]*)(?:-(.*))?", re.DOTALL)
"""The inside of a locale block: ``$``, the symbol it prints if any, and the
locale after a hyphen, as in ``$-804``, ``$¥-804`` and ``$-zh-CN``."""

DBNUM1_DIGITS = "〇一二三四五六七八九"
"""The digits ``[DBNum1]`` writes in place of 0 to 9."""


def _date_pattern_bracket(text: str) -> list[tuple[str, str]] | None:
    """The parts one bracketed part of a date pattern adds, or None when it cannot be read.

    A colour adds nothing to the text, and nor does a locale keeping Arabic
    numerals and the Gregorian calendar (``[$-804]``, ``[$-409]``,
    ``[$-zh-CN]``), since the numeric fields read the same in every
    language; a currency symbol written in the block prints as itself.
    ``[DBNum1]``, and the locale LibreOffice writes for it on saving, its
    number-system byte 1E (``[$-1E000804]``), add ``("numerals", "1")``: the
    fields are written in Chinese numerals. Any other block is not read: a
    condition, an elapsed count, another number system (``[DBNum2]``'s
    financial numerals spell a count more than one way, 拾伍 or 壹拾伍),
    another calendar, and the computer's own long date and time
    (``[$-F800]``, ``[$-F400]``, ``[$-x-sysdate]``), which follow its
    settings rather than the pattern.
    """
    inner = text[1:-1].strip()
    folded = inner.casefold()
    if folded in FORMAT_COLORS or re.fullmatch(r"color\s*\d+", folded):
        return []
    if folded == "dbnum1":
        return [("numerals", "1")]
    locale = DATE_PATTERN_LOCALE.fullmatch(inner)
    if locale is None:
        return None
    symbol, tag = locale.group(1), (locale.group(2) or "").strip()
    parts = [("", symbol)] if symbol else []
    if re.fullmatch(r"[0-9A-Fa-f]{1,8}", tag):
        value = int(tag, 16)
        system, calendar, language = value >> 24, (value >> 16) & 0xFF, value & 0xFFFF
        if calendar or language in (0xF800, 0xF400) or system not in (0, 0x1E):
            return None
        return parts + ([("numerals", "1")] if system == 0x1E else [])
    if tag.casefold().startswith("x-sys"):
        return None
    return parts if re.fullmatch(r"(?:[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8})*)?", tag) else None


def _date_pattern_parts(pattern: str) -> list[tuple[str, str]]:
    """A date pattern as (kind, text) parts, kind being the field letter or ``""``.

    Only the first section is read: it is the one formatting a positive
    number, which every date is, the others formatting negatives, zero and
    text, so ``yyyy/m/d;@`` reads as ``yyyy/m/d``. A half-day marker is kind
    ``ampm``; a literal, quoted or escaped, is given unquoted with kind
    ``""``; a bracketed part is read by :func:`_date_pattern_bracket`. An
    unterminated quote or bracket, or a bracketed part that cannot be read,
    leaves the pattern unreadable, which is returned as no parts at all.
    """
    parts: list[tuple[str, str]] = []
    for match in DATE_PATTERN_PART.finditer(excel_number_format_sections(pattern)[0]):
        text = match.group(0)
        if match.group(1):
            parts.append((text[0].casefold(), text))
        elif DAY_HALVES.fullmatch(text):
            parts.append(("ampm", text))
        elif text[0] in "\"'" and len(text) >= 2 and text[-1] == text[0]:
            parts.append(("", text[1:-1]))
        elif text[0] == "\\" and len(text) == 2:
            parts.append(("", text[1]))
        elif text[0] == "[" and len(text) >= 2 and text[-1] == "]":
            bracket = _date_pattern_bracket(text)
            if bracket is None:
                return []
            parts.extend(bracket)
        elif text[0] in "\"'[":
            return []
        else:
            parts.append(("", text))
    return parts


def _chinese_count(number: int) -> str:
    """A number below a hundred as ``[DBNum1]`` counts it: 五, 十五, 二十, 三十一."""
    tens, ones = divmod(number, 10)
    if not tens:
        return DBNUM1_DIGITS[ones]
    return (DBNUM1_DIGITS[tens] if tens > 1 else "") + "十" + (DBNUM1_DIGITS[ones] if ones else "")


def _format_date_pattern(value: dt.datetime, pattern: str) -> str:
    """Render a date with a pattern read the way Excel reads a date format.

    The letters are read without regard to case, as Excel and LibreOffice
    read them: ``yyyy-MM-dd``, ``yyyy-mm-dd`` and ``YYYY-MM-DD`` are one
    format. ``m`` is the month, except where it follows an hour or precedes
    a second, where it is the minute, so ``HH:mm`` and ``h:MM`` both show
    minutes. ``y`` and ``yy`` show two year digits and three or more show
    four. Hours are counted to 24 unless the pattern prints the half of the
    day (``AM/PM``, ``A/P`` or ``上午/下午``), which counts them to 12 and
    prints the half in the marker's own case. A field doubled pads to two
    digits. Quoted and escaped text prints as itself, and so does any
    character that is not a field. Month and weekday names are not
    rendered: a pattern asking for ``mmm`` or ``ddd`` renders nothing, so it
    compares nothing. In Chinese numerals (``[DBNum1]``) the year is written
    digit by digit and every other field counted and unpadded, as Excel and
    LibreOffice show ``二〇二四年一月十五日``.
    """
    parts = _date_pattern_parts(pattern)
    chinese = ("numerals", "1") in parts
    parts = [part for part in parts if part[0] != "numerals"]
    twelve_hour = any(kind == "ampm" for kind, _ in parts)
    fields = [index for index, (kind, _) in enumerate(parts) if kind and kind in "ymdhs"]
    hour = (value.hour % 12 or 12) if twelve_hour else value.hour
    result: list[str] = []
    for index, (kind, text) in enumerate(parts):
        width = len(text)
        if kind == "ampm":
            if text == "上午/下午":
                result.append("上午" if value.hour < 12 else "下午")
            else:
                am, pm = text.split("/")
                result.append(am if value.hour < 12 else pm)
            continue
        if not kind:
            result.append(text)
            continue
        position = fields.index(index)
        before = parts[fields[position - 1]][0] if position > 0 else ""
        after = parts[fields[position + 1]][0] if position + 1 < len(fields) else ""
        if kind == "m" and width <= 2 and (before == "h" or after == "s"):
            number = value.minute
        elif kind in "md" and width > 2:
            return ""
        else:
            number = {
                "y": value.year if width > 2 else value.year % 100,
                "m": value.month,
                "d": value.day,
                "h": hour,
                "s": value.second,
            }[kind]
        if kind == "y":
            digits = f"{number:04d}" if width > 2 else f"{number:02d}"
            result.append("".join(DBNUM1_DIGITS[int(digit)] for digit in digits) if chinese else digits)
        elif chinese:
            result.append(_chinese_count(number))
        else:
            result.append(f"{number:02d}" if width >= 2 else str(number))
    return "".join(result)


def excel_alternatives(value: object) -> list[str]:
    """The values a parameter offers, separated by ``|``.

    A task names the sheet it means the way its author saw the workbook, and
    the same exam is published with that sheet renamed, so one parameter often
    offers several spellings of the same sheet. A number offers itself, zero
    included.
    """
    if isinstance(value, (list, tuple)):
        return [str(part).strip() for part in value if str(part).strip()]
    number = isinstance(value, (int, float)) and not isinstance(value, bool)
    text = str(value) if number else str(value or "")
    return [part.strip() for part in text.split("|") if part.strip()]


def excel_format_code_alternatives(value: object) -> list[str]:
    """The number-format codes a parameter offers, each kept as written.

    A space in a format code prints, so it is part of the code: ``#,##0.00_ ``
    reserves the width of a space after the number, and ``0.00 `` prints
    one. Unlike :func:`excel_alternatives`, the codes are not stripped; a
    code that is nothing but whitespace offers nothing.
    """
    if isinstance(value, (list, tuple)):
        parts = [str(part) for part in value if part is not None]
    else:
        parts = str(value or "").split("|")
    return [part for part in parts if part.strip()]


def excel_sheet_names_from_param(value: str) -> list[str]:
    """The sheet names a sheet parameter offers."""
    return excel_alternatives(value)


def excel_selected_sheet_names(doc: OpenXmlPackage, sheet_value: str) -> list[str]:
    """Return the worksheets a sheet parameter selects; empty selects all."""
    names = excel_sheet_names_from_param(sheet_value)
    if not names:
        return doc.excel_sheet_names()
    return [name for name in names if doc.excel_sheet_path(name)]


def excel_selected_sheet_name(doc: OpenXmlPackage, sheet_value: str) -> str:
    """The workbook's own name for the first worksheet a sheet parameter offers, "" for none.

    A rule reading one worksheet reads the first of the ``|`` alternatives
    the workbook has (:func:`excel_alternatives`), under the name the
    workbook gives it, so lookups by exact name that follow find it.
    """
    by_key = {name.casefold(): name for name in reversed(doc.excel_sheet_names())}
    return next(
        (by_key[name.casefold()] for name in excel_sheet_names_from_param(sheet_value) if name.casefold() in by_key),
        "",
    )


def selected_sheet(doc: OpenXmlPackage, rule: RuleDefinition) -> str:
    """The one worksheet a rule's ``sheet`` names (:func:`excel_selected_sheet_name`)."""
    return excel_selected_sheet_name(doc, text_value(rule, "sheet"))


def seed_sheet_name(seed: OpenXmlPackage, rule: RuleDefinition, sheet: str) -> str:
    """The seed's own name for the worksheet a rule reads as ``sheet`` on the submission.

    A task may have its worksheet renamed, so ``sheet`` offers the seed's name
    and the new one as alternatives: the submission answers to the new name,
    the seed only to the old. The seed's worksheet is the first alternative
    the seed has (:func:`excel_selected_sheet_name`); with ``sheet`` omitted,
    or naming none of the seed's worksheets, it is the one of the same name.
    """
    return excel_selected_sheet_name(seed, text_value(rule, "sheet")) or sheet


def excel_selected_sheet_path(
    doc: OpenXmlPackage,
    sheet_value: str,
) -> str | None:
    """Return the first worksheet named by a rule's sheet selector."""
    return next(
        (
            path
            for name in excel_sheet_names_from_param(sheet_value)
            if (path := doc.excel_sheet_path(name)) is not None
        ),
        None,
    )


def excel_sqref_contains(sqref: str, address: str) -> bool:
    """Return whether an sqref list contains a target cell address."""
    target_col, target_row = excel_cell_coordinates(address)
    if target_col <= 0 or target_row <= 0:
        return False
    for item in str(sqref or "").split():
        if ":" in item:
            start, end = item.split(":", 1)
            start_col, start_row = excel_cell_coordinates(start)
            end_col, end_row = excel_cell_coordinates(end)
            if start_col <= target_col <= end_col and start_row <= target_row <= end_row:
                return True
        elif excel_cell_coordinates(item) == (target_col, target_row):
            return True
    return False


_REF_END = re.compile(r"\$?([A-Za-z]{1,3})?\$?(\d+)?")


def excel_ref_rectangles(value: object) -> list[tuple[int, int, int, int]] | None:
    """The areas a reference list names, as ``(first column, first row, last column, last row)``.

    Areas are separated by spaces, as in ``sqref``, or commas, as a task may
    write them; a sheet prefix is dropped. A whole column (``A:A``) or row
    (``3:3``) runs to the edge of the sheet. None when any area is not a
    reference.
    """
    areas: list[tuple[int, int, int, int]] = []
    for item in re.split(r"[\s,]+", str(value or "").strip()):
        if not item:
            continue
        ends = item.rpartition("!")[2].split(":")
        if len(ends) > 2:
            return None
        parsed = [_REF_END.fullmatch(end) for end in ends]
        if any(match is None or not (match.group(1) or match.group(2)) for match in parsed):
            return None
        first, last = parsed[0], parsed[-1]
        if len(ends) == 1 and not (first.group(1) and first.group(2)):
            return None
        columns = [excel_column_index(match.group(1)) if match.group(1) else None for match in (first, last)]
        rows = [int(match.group(2)) if match.group(2) else None for match in (first, last)]
        if (columns[0] is None) != (columns[1] is None) or (rows[0] is None) != (rows[1] is None):
            return None
        left, right = sorted(columns) if columns[0] is not None else (1, EXCEL_MAX_COLUMN)
        top, bottom = sorted(rows) if rows[0] is not None else (1, EXCEL_MAX_ROW)
        if left <= 0 or top <= 0:
            return None
        areas.append((left, top, right, bottom))
    return areas or None


def _area_minus(
    area: tuple[int, int, int, int],
    cut: tuple[int, int, int, int],
) -> list[tuple[int, int, int, int]]:
    """What is left of one area once another is taken out of it, as at most four areas."""
    left, top, right, bottom = area
    cut_left, cut_top, cut_right, cut_bottom = cut
    if cut_left > right or cut_right < left or cut_top > bottom or cut_bottom < top:
        return [area]
    rest = []
    if top < cut_top:
        rest.append((left, top, right, cut_top - 1))
    if cut_bottom < bottom:
        rest.append((left, cut_bottom + 1, right, bottom))
    middle_top, middle_bottom = max(top, cut_top), min(bottom, cut_bottom)
    if left < cut_left:
        rest.append((left, middle_top, cut_left - 1, middle_bottom))
    if cut_right < right:
        rest.append((cut_right + 1, middle_top, right, middle_bottom))
    return rest


def _areas_left(
    areas: list[tuple[int, int, int, int]],
    cuts: list[tuple[int, int, int, int]],
) -> list[tuple[int, int, int, int]]:
    """What is left of some areas once others are taken out of them."""
    for cut in cuts:
        areas = [piece for area in areas for piece in _area_minus(area, cut)]
        if not areas:
            break
    return areas


def excel_sqref_covers(sqref: object, address: object, *, exactly: bool = False) -> bool:
    """Whether the areas of an ``sqref`` list cover every cell an address names.

    The areas may come in any order and split the address between them.
    With ``exactly`` the areas that reach the address also have to stay
    inside it, so a range reaching past it is another range; areas elsewhere
    on the sheet are not about the address and are left out.
    """
    wanted = excel_ref_rectangles(address)
    covering = excel_ref_rectangles(sqref) or []
    if wanted is None:
        return False
    if exactly:
        covering = [area for area in covering if _areas_left([area], wanted) != [area]]
        if any(_areas_left([area], wanted) for area in covering):
            return False
    return not _areas_left(wanted, covering)


def excel_related_xml_paths(
    doc: OpenXmlPackage,
    start_path: str,
    rel_type_part: str = "",
) -> list[str]:
    """Follow OOXML relationships from a part and return related XML paths."""
    if not start_path:
        return []
    result: list[str] = []
    stack: list[str] = [start_path]
    seen: set[str] = set()
    while stack and len(seen) < 80:
        path = stack.pop()
        if path in seen:
            continue
        seen.add(path)
        for rel in doc.rels(path).values():
            rel_path = rel.get("path", "")
            rel_type = rel.get("type", "")
            if rel_type_part and rel_type_part.lower() not in rel_type.lower():
                continue
            if rel_path.endswith(".xml") and doc.has(rel_path):
                result.append(rel_path)
                stack.append(rel_path)
    return result


def excel_direct_relationship_paths(
    doc: OpenXmlPackage,
    source_path: str,
    relationship_kind: str,
) -> list[str]:
    """Return existing XML targets of one direct relationship kind."""
    suffix = f"/{relationship_kind}".lower()
    return sorted(
        {
            path
            for relationship in doc.rels(source_path).values()
            if relationship.get("type", "").lower().rstrip("/").endswith(suffix)
            and (path := relationship.get("path", ""))
            and doc.has(path)
        }
    )


def excel_sheet_drawing_paths(
    doc: OpenXmlPackage,
    sheet_path: str,
    element: str = "drawing",
) -> list[str]:
    """The drawing part one sheet shows, as a list of it or of nothing.

    A worksheet or chart sheet shows the drawing its ``drawing`` element
    names by relationship id. A drawing relationship no element names is
    shown by neither Excel nor LibreOffice, which drops it on save, so it is
    not followed. ``legacyDrawing`` names, the same way, the VML part that
    draws the sheet's comment boxes and form controls.
    """
    holder = first_child(doc.xml(sheet_path), element)
    relationship = doc.rels(sheet_path).get(ns_attr(holder, REL_NS, "id", ""))
    if relationship is None or relationship.get("mode", "").lower() == "external":
        return []
    path = relationship.get("path", "")
    return [path] if path and doc.has(path) else []


def excel_dxf(doc: OpenXmlPackage, dxf_id: object) -> ET.Element | None:
    """Return a differential formatting element by dxf index."""
    styles = doc.xml("xl/styles.xml")
    dxfs = child_elements(first_descendant(styles, "dxfs"), "dxf")
    index = xsd_unsigned_int_value(dxf_id)
    return dxfs[index] if index is not None and index < len(dxfs) else None


def excel_sheet_path_or_none(doc: OpenXmlPackage, sheet: str) -> str | None:
    """Resolve the first worksheet named by a nonempty sheet selector."""
    return excel_selected_sheet_path(doc, sheet) if sheet else None


def excel_table_paths(doc: OpenXmlPackage, sheet: str = "") -> list[str]:
    """Return table-definition part paths for a sheet or the workbook.

    A table exists only as a worksheet relates to it, so the unscoped reading
    gathers each worksheet's tables rather than listing ``xl/tables/``, where
    a table part nothing relates to still sits after its sheet dropped it.
    """
    sheet_path = excel_sheet_path_or_none(doc, sheet)
    if sheet:
        if sheet_path is None:
            return []
        return excel_direct_relationship_paths(doc, sheet_path, "table")
    return sorted(
        {
            path
            for owner in doc.excel_sheet_paths().values()
            for path in excel_direct_relationship_paths(doc, owner, "table")
        }
    )


CHARTEX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"

CHART_REFERENCE_TAGS = (qname(DRAWINGML_CHART_NS, "chart"), qname(CHARTEX_NS, "chart"))
"""The graphic-frame children that place a chart: a classic chart and the
chartEx kinds (waterfall, treemap and the like) Excel 2016 added."""


def excel_drawing_chart_paths(doc: OpenXmlPackage, drawing_path: str) -> list[str]:
    """The chart parts one drawing shows, in the order its frames place them.

    A chart is on a sheet because a graphic frame of the sheet's drawing
    points at it. The chart part's own relationships lead to its style and
    colour parts and to the shapes drawn over it, none of which is another
    chart, so they are never followed. A frame the drawing hides shows
    nothing and is skipped, and so does one in an ``mc:AlternateContent``
    branch Excel passes over (:func:`~.ooxml.mce_shown_iter`).
    """
    root = doc.xml(drawing_path)
    relationships = doc.rels(drawing_path)
    found: list[str] = []
    for frame in mce_shown_iter(root, "excel"):
        if local_name(frame.tag) != "graphicFrame":
            continue
        properties = first_descendant(frame, "cNvPr")
        if unqualified_attr(properties, "hidden", "").lower() in ("1", "true"):
            continue
        for element in mce_shown_iter(frame, "excel"):
            if element.tag not in CHART_REFERENCE_TAGS:
                continue
            relationship = relationships.get(ns_attr(element, REL_NS, "id", ""))
            if relationship is None or relationship.get("mode", "").lower() == "external":
                continue
            path = relationship.get("path", "")
            if path and doc.has(path) and path not in found:
                found.append(path)
    return found


def excel_sheet_chart_paths(doc: OpenXmlPackage, sheet_path: str) -> list[str]:
    """The chart parts one worksheet or chart sheet shows through its drawing."""
    return [
        path
        for drawing_path in excel_sheet_drawing_paths(doc, sheet_path)
        for path in excel_drawing_chart_paths(doc, drawing_path)
    ]


def excel_chart_paths(doc: OpenXmlPackage, sheet: str = "") -> list[str]:
    """Return one sheet's chart parts, or every sheet's when unscoped.

    ``sheet`` may offer several spellings; the charts are read from the first
    one that names a sheet in this workbook. A chart is counted once for the
    frame that shows it, so a chart part no sheet shows is not a chart of the
    workbook, and the style, colour and shape parts a chart carries are not
    charts of their own.
    """
    names = excel_alternatives(sheet)
    if not names:
        return sorted(
            {
                path
                for sheet_path in doc.excel_sheet_paths().values()
                for path in excel_sheet_chart_paths(doc, sheet_path)
            }
        )
    sheet_path = next((path for name in names if (path := doc.excel_sheet_path(name))), None)
    if not sheet_path:
        return []
    return sorted(set(excel_sheet_chart_paths(doc, sheet_path)))


# ---------------------------------------------------------------------------
# Formula text
#
# A formula is stored as the text the student typed, so every question about
# what a formula is made of is a question about parsing that text. These
# helpers do the parsing once: blanking the string literals first, so that a
# comma, a parenthesis or something that looks like a reference inside
# ``"A1, B2"`` is never mistaken for part of the formula's structure.
# ---------------------------------------------------------------------------

def excel_formula_code(text: object) -> str:
    """One formula with its string literals blanked out, offsets preserved.

    Excel writes a quotation mark inside a literal as two of them, which ends
    and immediately reopens the literal, so the doubling needs no special
    case here. Single-quoted sheet and table names are left intact, since a
    caller matches references in this text and reads the quoted name there;
    :func:`excel_formula_calls` blanks them itself where a comma inside one
    would otherwise look like an argument separator.
    """
    source = str(text or "")
    out: list[str] = []
    in_string = False
    for char in source:
        if char == '"':
            in_string = not in_string
            out.append(" ")
        else:
            out.append(" " if in_string else char)
    return "".join(out)


FUNCTION_PREFIXES = ("_xlfn.", "_xlws.", "_xll.")
"""Prefixes Excel puts on a function name the file format predates.

``IFS`` is stored as ``_xlfn.IFS``; the name a task states is the one the
formula bar shows, so the prefix is stripped before comparing.
"""


def excel_function_name_key(value: object) -> str:
    """One function name as it is compared: prefixes dropped, upper-cased.

    A function can carry more than one prefix -- Excel stores ``FILTER`` as
    ``_xlfn._xlws.FILTER`` -- so they are dropped until none is left.
    """
    name = str(value or "").strip().upper()
    stripped = True
    while stripped:
        stripped = False
        for prefix in FUNCTION_PREFIXES:
            if name.startswith(prefix.upper()):
                name = name[len(prefix):]
                stripped = True
    return name


FORMULA_STRING_LITERAL = re.compile(r'("(?:[^"]|"")*"?)')
"""A string literal of a formula, quotation marks included (an unclosed one runs to the end)."""

FORMULA_NUMBER_LITERAL = re.compile(
    r"(?<![A-Za-z0-9_.$:])(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?(?![A-Za-z0-9_.(:!\[])"
)
"""A number written into an upper-cased formula. The guards keep the row of
a reference (``A1``, ``$B$3``), a row range (``2:5``) and the digits of a
name (``Sheet1!``, ``LOG10(``) from reading as one."""

FORMULA_LOGICAL_CALL = re.compile(r"(?<![A-Z0-9_.$])(TRUE|FALSE)\(\)")
FORMULA_FUNCTION_PREFIX = re.compile(r"(?<![A-Z0-9_.$])(?:_XLFN\.|_XLWS\.|_XLL\.)+")
FORMULA_SPACE_BESIDE_SYMBOL = re.compile(r" (?=[^\w$.'])|(?<=[^\w$.']) ")


def excel_formula_spelling_key(text: object) -> str:
    """One formula as two writers' spellings of it compare: "" for no formula.

    A writer saving a workbook reprints every formula in its own spelling.
    LibreOffice writes a ``FALSE`` argument as the call ``FALSE()``, a number
    as its shortest form (``1.30`` as ``1.3``, ``1E-6`` as ``0.000001``) and a
    function Excel added later with its ``_xlfn.`` prefix, and upper-cases
    names; spaces between the parts of a formula mean nothing. Outside its
    string literals, which are kept as written, a formula is therefore read
    upper-cased, with spaces dropped beside operators and parentheses (a
    space between two references is Excel's intersection, and is kept),
    ``TRUE()`` and ``FALSE()`` read as the constants they return, prefixes
    dropped, and each number written to fifteen significant digits, the
    precision a cell keeps.
    """
    source = str(text or "").strip().removeprefix("=")
    parts = FORMULA_STRING_LITERAL.split(source)
    for index in range(0, len(parts), 2):
        code = re.sub(r"\s+", " ", parts[index].upper()).strip()
        code = FORMULA_SPACE_BESIDE_SYMBOL.sub("", code)
        code = FORMULA_LOGICAL_CALL.sub(r"\1", code)
        code = FORMULA_FUNCTION_PREFIX.sub("", code)
        parts[index] = FORMULA_NUMBER_LITERAL.sub(lambda match: f"{float(match.group(0)):.15g}", code)
    return "".join(parts)


FUTURE_FUNCTIONS = frozenset(
    {
        # Excel 2010 to 2021
        "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "BAHTTEXT", "BASE", "BETA.DIST", "BETA.INV",
        "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT",
        "BITXOR", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV",
        "CHISQ.INV.RT", "CHISQ.TEST", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT",
        "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "ENCODEURL", "ERF.PRECISE",
        "ERFC.PRECISE", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST",
        "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT",
        "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA",
        "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "HYPGEOM.DIST", "IFNA", "IFS",
        "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA",
        "ISOWEEKNUM", "LOGNORM.DIST", "LOGNORM.INV", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL",
        "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
        "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC",
        "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC",
        "QUERYSTRING", "RANK.AVG", "RANK.EQ", "RRI", "SEC", "SECH", "SHEET", "SHEETS", "SKEW.P",
        "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T",
        "T.TEST", "TEXTJOIN", "UNICHAR", "UNICODE", "VAR.P", "VAR.S", "WEBSERVICE", "WEIBULL.DIST",
        "XOR", "Z.TEST",
        # Dynamic arrays and later
        "ANCHORARRAY", "ARRAYTOTEXT", "BYCOL", "BYROW", "CHOOSECOLS", "CHOOSEROWS", "DROP", "EXPAND",
        "FILTER", "GROUPBY", "HSTACK", "IMAGE", "ISOMITTED", "LAMBDA", "LET", "MAKEARRAY", "MAP",
        "PERCENTOF", "PIVOTBY", "RANDARRAY", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST",
        "SCAN", "SEQUENCE", "SINGLE", "SORT", "SORTBY", "STOCKHISTORY", "TAKE", "TEXTAFTER",
        "TEXTBEFORE", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNIQUE", "VALUETOTEXT", "VSTACK",
        "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH",
    }
)
"""The functions Excel added after the file format's first edition, which a
workbook stores with the ``_xlfn.`` prefix (``_xlfn._xlws.`` for
:data:`WORKSHEET_PREFIXED_FUNCTIONS`): Excel writes ``IFS`` as ``_xlfn.IFS``.
Written without it, as openpyxl stores ``=XLOOKUP(...)`` typed into a cell,
the name is one Excel does not know, and the cell shows ``#NAME?`` until it is
typed in again; LibreOffice shows ``#NAME?`` too and keeps the name as an
unknown, lower-cased one. ``NETWORKDAYS.INTL``, ``WORKDAY.INTL`` and
``ISO.CEILING`` are in the first edition and are read without a prefix, so
written with one they are unknown names as well."""

WORKSHEET_PREFIXED_FUNCTIONS = frozenset({"FILTER", "SORT"})
"""The future functions Excel stores under two prefixes, ``_xlfn._xlws.``."""

LIBREOFFICE_UNREAD_FUNCTIONS = frozenset(
    {
        # Read by LibreOffice only without the _xlfn. prefix Excel stores them with
        "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN",
        # Not implemented by LibreOffice under any spelling
        "ANCHORARRAY", "ARRAYTOTEXT", "BINOM.DIST.RANGE", "BYCOL", "BYROW", "CALL", "COPILOT",
        "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET",
        "CUBESETCOUNT", "CUBEVALUE", "DBCS", "DETECTLANGUAGE", "ECMA.CEILING", "FIELDVALUE",
        "GROUPBY", "IMAGE", "ISOMITTED", "ISTHAIDIGIT", "LAMBDA", "MAKEARRAY", "MAP", "PERCENTOF",
        "PHONETIC", "PIVOTBY", "QUERYSTRING", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST",
        "REGISTER.ID", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "RTD", "SCAN", "SINGLE", "SQL.REQUEST",
        "STOCKHISTORY", "THAIDIGIT", "THAIYEAR", "TRANSLATE", "TRIMRANGE", "USDOLLAR", "VALUETOTEXT",
    }
)
"""The functions LibreOffice computes ``#NAME?`` for when they are spelled the
way Excel stores them. The scorer recalculates in LibreOffice and a task is
proved there, so a call no spelling of which both applications compute is
not a call of the function, whichever way it is written."""


def excel_function_spelling_known(written: str) -> bool:
    """Whether a function name, spelled as a formula writes it, is one Excel and LibreOffice both compute.

    The prefixes have to be exactly the ones Excel stores the function with:
    ``_xlfn._xlws.`` for :data:`WORKSHEET_PREFIXED_FUNCTIONS`, ``_xlfn.`` for
    the other :data:`FUTURE_FUNCTIONS`, none for a function of the first
    edition. Any other chain -- a future function bare, ``_xlfn.FILTER``,
    ``_xlws.SORT``, ``_xlfn.VLOOKUP``, ``_xlfn.NETWORKDAYS.INTL`` -- is a name
    both applications show as ``#NAME?``. A function of
    :data:`LIBREOFFICE_UNREAD_FUNCTIONS` is known under no spelling.
    """
    name = excel_function_name_key(written)
    prefixes = written.strip()[: len(written.strip()) - len(name)].upper()
    if name in WORKSHEET_PREFIXED_FUNCTIONS:
        stored = "_XLFN._XLWS."
    elif name in FUTURE_FUNCTIONS:
        stored = "_XLFN."
    else:
        stored = ""
    return prefixes == stored and name not in LIBREOFFICE_UNREAD_FUNCTIONS


FORMULA_CALL_RE = re.compile(r"(?<![A-Za-z0-9_.$])((?:_xl\w+\.)*[A-Za-z][A-Za-z0-9_.]*)\s*\(")
"""An identifier in call position, after any number of ``_xl`` prefixes. The
lookbehind keeps ``A1.B`` and the tail of a sheet-qualified name from being
read as a function of their own."""


class FormulaCall:
    """One function call inside a formula, and the arguments it was given.

    ``start`` and ``end`` bound the call in the formula text, counted from
    after any leading ``=``, so one call is known to sit inside another by
    comparing spans rather than by re-parsing its argument text.
    """

    __slots__ = ("name", "depth", "arguments", "start", "end", "known")

    def __init__(self, name: str, depth: int, start: int, known: bool = True) -> None:
        self.name = name
        self.depth = depth
        self.start = start
        self.end = start
        self.arguments: tuple[str, ...] = ()
        self.known = known

    def __repr__(self) -> str:  # pragma: no cover - debugging aid
        return f"FormulaCall({self.name!r}, depth={self.depth}, args={self.arguments!r})"


def excel_formula_calls(text: object, *, unknown: bool = False) -> list[FormulaCall]:
    """Every function call in a formula, outermost first within each branch.

    ``depth`` counts the calls a call sits inside, so the function producing
    the formula's result is the depth-0 call and ``IF`` inside
    ``IFERROR(IF(...))`` is at depth 1. Arguments are returned as the source
    text between the call's own commas, trimmed; a literal comma cannot reach
    them because the literals are blanked first.

    A function written without the prefixes Excel stores it with, or with
    others, is not a call of that function but of a name the applications do
    not know, which computes ``#NAME?`` (:func:`excel_function_spelling_known`),
    so it is left out; the calls inside its arguments are kept, at the depth
    they sit. With ``unknown`` every call is returned, such a one marked
    ``known`` false, for a negation that has to read the name the formula
    writes.
    """
    source = str(text or "").lstrip("=")
    code = excel_formula_code(source)
    calls: list[FormulaCall] = []
    open_calls: list[tuple[int, int, list[int]]] = []  # name index, body start, comma positions
    depth = 0
    braces = 0  # inside an array constant {...}, whose commas and parentheses are data
    in_name = False  # inside a 'quoted sheet or table name', whose comma is part of the name
    index = 0
    while index < len(code):
        char = code[index]
        if in_name:
            if char == "'":
                in_name = False
            index += 1
            continue
        if char == "'":
            in_name = True
            index += 1
            continue
        if braces == 0:
            match = FORMULA_CALL_RE.match(code, index)
            if match is not None:
                open_calls.append((len(calls), match.end(), []))
                written = match.group(1)
                name = excel_function_name_key(written)
                calls.append(FormulaCall(name, depth, match.start(), excel_function_spelling_known(written)))
                depth += 1
                index = match.end()
                continue
        if char == "{":
            braces += 1
        elif char == "}":
            braces = max(0, braces - 1)
        elif braces:
            pass
        elif char == "(":
            depth += 1
            open_calls.append((-1, index + 1, []))
        elif char == ")" and open_calls:
            slot, start, commas = open_calls.pop()
            depth -= 1
            if slot >= 0:
                calls[slot].end = index + 1
                cuts = [start, *commas, index]
                calls[slot].arguments = tuple(
                    source[cuts[i] + (i > 0) : cuts[i + 1]].strip()
                    for i in range(len(cuts) - 1)
                )
        elif char == "," and open_calls:
            open_calls[-1][2].append(index)
        index += 1
    return calls if unknown else [call for call in calls if call.known]


FORMULA_REFERENCE_RE = re.compile(
    r"(?<![A-Za-z0-9_.$])"
    r"(?:(?:'(?:[^']|'')+'|[\w一-鿿]+)!)?"
    r"(?:"
    r"\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r"|\$?\d{1,7}:\$?\d{1,7}"
    r")"
    r"(?![A-Za-z0-9_.(!\[])"
)
"""A cell, range, whole-column (``B:B``) or whole-row (``2:2``) reference,
with its optional sheet prefix. A quoted sheet name writes an apostrophe of
its own as two, as in ``'Critic''s Board'!B2``.

The trailing guard rejects ``LOG10(``, which otherwise reads as the cell
``LOG10``, and the leading one rejects the ``A1`` inside a name like
``Tax_A1``.
"""


def excel_formula_references(text: object) -> list[str]:
    """Every cell or range reference a formula names, in source order."""
    return FORMULA_REFERENCE_RE.findall(excel_formula_code(str(text or "").lstrip("=")))


def excel_is_reference(text: object) -> bool:
    """Whether a piece of formula text, a leading ``=`` aside, is one reference."""
    return FORMULA_REFERENCE_RE.fullmatch(str(text or "").strip().lstrip("=").strip()) is not None


def excel_reference_sheet(reference: object) -> str:
    """The worksheet a reference names, or "" when it names none.

    A quoted name is read without its quotes and with each doubled
    apostrophe inside it read as one, as Excel writes them.
    """
    text = str(reference or "")
    if "!" not in text:
        return ""
    prefix = text.rsplit("!", 1)[0].strip()
    if len(prefix) > 1 and prefix[0] == prefix[-1] == "'":
        return prefix[1:-1].replace("''", "'")
    return prefix


def excel_reference_body(reference: object) -> str:
    """One reference without its sheet prefix."""
    return str(reference or "").rsplit("!", 1)[-1]


REFERENCE_ANCHORINGS = ("absolute", "relative", "mixed_column", "mixed_row")
"""How a reference is anchored: what the F4 key cycles through.

``mixed_column`` is ``$A1``, the column held and the row free -- the form a
lookup table needs when a formula is filled sideways. ``mixed_row`` is ``A$1``.
"""


def excel_reference_anchoring(reference: object) -> str:
    """How one reference is anchored, or "" when it is not one reference.

    A range is anchored only when both of its ends are anchored the same way,
    because ``$A$1:B2`` is not what any of the four names describes. Each end
    of a whole-column or whole-row reference states one part, so ``$F:$G`` and
    ``$2:$2`` are absolute and ``F:G`` and ``2:2`` relative.
    """
    parts = excel_reference_body(reference).split(":")
    found = set()
    for part in parts:
        match = re.fullmatch(r"(\$?)[A-Za-z]{1,3}(\$?)\d{1,7}", part)
        if match is not None:
            column, row = bool(match.group(1)), bool(match.group(2))
            found.add(
                "absolute" if column and row
                else "relative" if not column and not row
                else "mixed_column" if column
                else "mixed_row"
            )
        elif len(parts) == 2 and re.fullmatch(r"\$?(?:[A-Za-z]{1,3}|\d{1,7})", part):
            found.add("absolute" if part.startswith("$") else "relative")
        else:
            return ""
    return found.pop() if len(found) == 1 else ""


def excel_shift_reference(reference: str, columns: int, rows: int) -> str:
    """One reference as it reads after being filled ``columns`` right and
    ``rows`` down: the parts without a ``$`` move, the anchored parts hold.

    The sheet prefix is kept as written, quotes included, because a sheet
    name with a space in it is not a reference without them.
    """
    text = str(reference or "")
    prefix, bang, body = text.rpartition("!")
    return f"{prefix}{bang}{excel_shift_formula(body, columns, rows)}"


def excel_shift_formula(text: object, columns: int, rows: int) -> str:
    """One formula as filling it would rewrite it.

    Only the references move, and only where they are not anchored; the rest
    of the text, string literals and quoted sheet names included, is left
    exactly as it is. This is the shift a shared formula's cells read with
    (:func:`~..ooxml.excel_shift_formula_references`), so a filled formula and
    a shared one read the same in every cell.
    """
    return excel_shift_formula_references(str(text or "").lstrip("="), columns, rows)


# ---------------------------------------------------------------------------
# Filtering, outlining and subtotals
#
# The Data tab writes to three places at once: the filter to the worksheet's
# autoFilter, the outline to the rows' own attributes, and the advanced
# filter's ranges to built-in workbook names. These helpers resolve each of
# them, so the rules that ask about one feature do not each re-derive where
# it is stored.
# ---------------------------------------------------------------------------

def excel_auto_filter(doc: OpenXmlPackage, sheet: str) -> ET.Element | None:
    """The auto-filter covering a worksheet, or None when it has none."""
    return first_child(doc.excel_sheet_root(sheet), "autoFilter")


def excel_auto_filters(doc: OpenXmlPackage, sheet: str) -> list[ET.Element]:
    """Every auto-filter on a worksheet: the sheet's own, then each of its tables'.

    A filter on an Excel table is kept in the table's part, not on the
    worksheet, so a column filtered inside a table is found only there.
    """
    found = [auto_filter] if (auto_filter := excel_auto_filter(doc, sheet)) is not None else []
    for path in excel_table_paths(doc, sheet):
        table_filter = first_child(doc.xml(path), "autoFilter")
        if table_filter is not None:
            found.append(table_filter)
    return found


def excel_column_auto_filter(
    doc: OpenXmlPackage,
    sheet: str,
    column: str,
) -> tuple[ET.Element, int] | None:
    """The auto-filter covering one worksheet column and the column's ``colId`` in it, or None."""
    for auto_filter in excel_auto_filters(doc, sheet):
        relative = excel_filter_column(auto_filter, column)
        if relative is not None:
            return auto_filter, relative
    return None


def excel_filter_column(auto_filter: ET.Element | None, column: str) -> int | None:
    """The ``colId`` one column letter has inside a filter, or None.

    ``colId`` counts from the filter range's own first column rather than
    from column A, so a task naming a worksheet column has to be resolved
    against the range before the two can be compared. A column outside the
    range resolves to None, which is what keeps a rule from answering about
    a column the filter does not cover.
    """
    if auto_filter is None:
        return None
    target = excel_column_index(column)
    first, _, last = unqualified_attr(auto_filter, "ref", "").partition(":")
    start, _row = excel_cell_coordinates(first)
    end = excel_cell_coordinates(last)[0] if last else start
    if target < 1 or start < 1 or not start <= target <= max(start, end):
        return None
    return target - start


def excel_defined_name_text(doc: OpenXmlPackage, sheet: str, name: str) -> str:
    """What one defined name resolves to, preferring the worksheet's own.

    A built-in name is defined once per worksheet, distinguished by
    ``localSheetId``, which indexes the workbook's sheet order. Sheet names
    are matched ignoring case, as Excel does.
    """
    order = [
        unqualified_attr(item, "name", "").casefold()
        for item in descendants(doc.xml("xl/workbook.xml"), "sheet")
    ]
    wanted = order.index(sheet.casefold()) if sheet.casefold() in order else None
    fallback = ""
    for item in descendants(doc.xml("xl/workbook.xml"), "definedName"):
        if unqualified_attr(item, "name", "").casefold() != name.casefold():
            continue
        scope = xsd_unsigned_int_value(unqualified_attr(item, "localSheetId", ""))
        if wanted is not None and scope == wanted:
            return text_of_xml(item)
        if scope is None:
            fallback = text_of_xml(item)
    return fallback


DEFINED_NAME_RE = re.compile(r"[^\W\d][\w.]*|\\[\w.\\]*")
"""The spelling of a defined name: a letter, underscore or backslash first,
then letters, digits, underscores, periods and backslashes."""

CELL_NAME_RE = re.compile(r"[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*")
"""A spelling a defined name may not take, because it is a cell's address."""


def excel_defined_name_target(doc: OpenXmlPackage, reference: object) -> str:
    """What a reference to a defined name stands for, or "" when it names none.

    A workbook-level name is written bare or, as Excel and LibreOffice store
    it in a chart formula, as ``[0]!Name``; a worksheet-level one follows the
    sheet it belongs to, as ``Sheet1!Name`` or ``'My Sheet'!Name``, and a
    sheet that defines no such name falls back to the workbook's, as Excel
    resolves it. A reference into another workbook names nothing here.
    """
    text = str(reference or "").strip().lstrip("=").strip()
    prefix, _, name = text.rpartition("!")
    if not DEFINED_NAME_RE.fullmatch(name) or CELL_NAME_RE.fullmatch(name):
        return ""
    sheet = "" if prefix == "[0]" else prefix
    if len(sheet) > 1 and sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    elif "'" in sheet or "[" in sheet:
        return ""
    return excel_defined_name_text(doc, sheet, name).strip().lstrip("=").strip()


SUBTOTAL_FUNCTIONS = {
    "average": 1, "count": 2, "count_all": 3, "max": 4, "min": 5,
    "product": 6, "stdev": 7, "stdevp": 8, "sum": 9, "var": 10, "varp": 11,
}
"""The aggregate the Subtotal dialog's drop-down writes as SUBTOTAL's first
argument. Adding 100 to any of them makes it skip rows hidden by hand, which
the dialog never does but a student typing the formula may; both forms mean
the same aggregate and are accepted together."""


def excel_subtotal_aggregate(formula: object) -> str:
    """Which aggregate one SUBTOTAL formula computes, or "" when it is not one.

    A formula wrapping SUBTOTAL in arithmetic still answers, because the
    aggregate is a property of the call and not of the whole cell.
    """
    for call in excel_formula_calls(formula):
        if call.name != "SUBTOTAL" or not call.arguments:
            continue
        number = xsd_unsigned_int_value(call.arguments[0].strip())
        if number is None:
            continue
        base = number - 100 if number > 100 else number
        for name, value in SUBTOTAL_FUNCTIONS.items():
            if value == base:
                return name
    return ""


def excel_row_elements(doc: OpenXmlPackage, sheet: str) -> dict[int, ET.Element]:
    """The rows one worksheet stores, by their one-based number.

    A row nothing was written to has no element at all, which is why callers
    read a missing row as empty and not outlined, and as hidden only when
    :func:`excel_unlisted_rows_hidden` says the sheet hides such rows.
    """
    rows: dict[int, ET.Element] = {}
    for element in descendants(doc.excel_sheet_root(sheet), "row"):
        number = xsd_unsigned_int_value(unqualified_attr(element, "r", ""))
        if number is not None:
            rows[number] = element
    return rows


def excel_unlisted_rows_hidden(doc: OpenXmlPackage, sheet: str) -> bool:
    """Whether one worksheet hides the rows it has no element for.

    ``sheetFormatPr/@zeroHeight`` defaults every row to no height, which is
    how a sheet hides everything below its data without listing each row;
    it says nothing about the rows the sheet does list.
    """
    properties = first_descendant(doc.excel_sheet_root(sheet), "sheetFormatPr")
    return unqualified_attr(properties, "zeroHeight", "").strip().lower() in ("1", "true")


def excel_row_hidden(row: ET.Element | None, unlisted_hidden: bool = False) -> bool:
    """Whether one row is hidden, by a filter or by hand.

    A row the worksheet has no element for, passed as None, is hidden as
    ``unlisted_hidden`` says, which :func:`excel_unlisted_rows_hidden`
    answers for a sheet; a listed row is hidden only when it says so.
    """
    if row is None:
        return unlisted_hidden
    return unqualified_attr(row, "hidden", "").strip().lower() in ("1", "true")


DEFAULT_ROW_HEIGHT_POINTS = 15.0
"""The height Excel draws rows at on a worksheet stating no default, the one
Calibri 11 gives."""


def excel_default_row_height(root: ET.Element | None) -> float:
    """The height in points one worksheet draws a row it gives no height of its own.

    That is ``sheetFormatPr@defaultRowHeight``, or :data:`DEFAULT_ROW_HEIGHT_POINTS`
    on a worksheet stating none.
    """
    stated = finite_float_text(
        unqualified_attr(first_descendant(root, "sheetFormatPr"), "defaultRowHeight", "")
    )
    return DEFAULT_ROW_HEIGHT_POINTS if stated is None else stated


def excel_row_numbers(value: object) -> list[int]:
    """The row numbers one parameter states, as numbers or ``3:8`` spans.

    Read through :func:`excel_alternatives` rather than ``split_values``,
    which takes a string and raises on the ``None`` a dropped parameter
    leaves behind -- a scorer fault rather than a rejected value.
    """
    numbers: list[int] = []
    for item in excel_alternatives(value):
        text = str(item or "").replace("$", "").strip()
        if not text:
            continue
        first, _, last = text.partition(":")
        start = xsd_unsigned_int_value(first)
        end = xsd_unsigned_int_value(last) if last else start
        if start is None or end is None or start < 1 or end < start:
            return []
        if end - start > 4096:
            return []
        numbers.extend(range(start, end + 1))
    return numbers


# ---------------------------------------------------------------------------
# Number-format codes
#
# A format code is up to four sections separated by ";" -- positive, negative,
# zero, text -- and each section mixes things that decide how a value is shown
# with things that are printed literally. Asking about one property of a
# format means separating those first, so the rules below work on a
# "skeleton": the section with its literals, colours and conditions removed.
# ---------------------------------------------------------------------------

NUMBER_FORMAT_SECTIONS = ("positive", "negative", "zero", "text")
"""What the four sections of a format code apply to, in the order they are
written. A code stating fewer sections leaves the later ones unstated: one
section formats everything, and two make the second one cover negatives."""


BARE_LITERALS = frozenset(" $-+/():!^&'~{}<>=")
"""The ASCII characters a format code prints as they stand, unquoted.

Every other ASCII character is, or may be read as, part of the code, and
has to be quoted or escaped to print: LibreOffice reads ``#,##0 kg`` as no
format it knows at all. Any character beyond ASCII prints as it stands."""


def excel_number_format_literals(section: object) -> str:
    """The text one section prints as it stands, with the quoting removed.

    Excel writes a literal either quoted or escaped one character at a time,
    and writes the same suffix both ways depending on what typed it, so the
    two forms are joined here into the string a reader sees. A character
    that prints as it stands is literal text unquoted too: one beyond
    ASCII, such as the ``元`` of ``0.00元``, or one of :data:`BARE_LITERALS`.
    So is a comma, or a full stop not opening fractions of a second, in a
    section showing no digits (:func:`~..rules_common.section_shows_digits`),
    where it groups nothing: the stops of ``dd.mm.yyyy``. A currency part
    prints the symbol it names, so ``[$USD] #,##0.00`` shows ``USD 1,234.50``;
    the locale it names after a hyphen, as a number (``[$-804]``) or as a
    language tag (``[$-zh-CN]``, :data:`LOCALE_TAG_SUFFIX`), prints nothing.
    The half-day marker and an exponent's sign are codes, not text.
    """
    text = str(section or "")
    digits = section_shows_digits(text)
    out: list[str] = []
    index = 0
    while index < len(text):
        char = text[index]
        if char == "\\" and index + 1 < len(text):
            out.append(text[index + 1])
            index += 2
            continue
        if char == '"':
            end = text.find('"', index + 1)
            out.append(text[index + 1 : len(text) if end < 0 else end])
            index = len(text) if end < 0 else end + 1
            continue
        if char == "[" and (currency := CURRENCY_SYMBOL.match(text, index)):
            symbol = currency.group("symbol")
            tagged = LOCALE_TAG_SUFFIX.fullmatch(symbol)
            out.append(tagged.group("symbol") if tagged else symbol)
            index = currency.end()
            continue
        if marker := DAY_HALVES.match(text, index) or EXPONENT.match(text, index):
            index = marker.end()
            continue
        span = number_format_span(text, index)
        if span >= 0:
            index = span
            continue
        if (
            not char.isascii()
            or char in BARE_LITERALS
            or not digits and (char == "," or char == "." and text[index + 1 : index + 2] != "0")
        ):
            out.append(char)
        index += 1
    return "".join(out)


LOCALE_TAG_SUFFIX = re.compile(
    r"(?P<symbol>.*?)-(?:[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8})*|x-[A-Za-z0-9-]+)", re.DOTALL
)
"""A currency part's symbol followed by a language tag rather than a
hexadecimal locale number, as in ``[$-zh-CN]`` and ``[$¥-zh-CN]``: the tag
names the locale and prints nothing."""

EXPONENT = re.compile(r"[Ee][+-]")
"""The exponent of a scientific format, whose sign is a code rather than text."""


PLACEHOLDERS = "0#?"
"""The three digit placeholders: a forced digit, an optional one, and one
padded to a space."""


def excel_number_format_decimals(skeleton: str) -> int:
    """How many decimal places one skeleton shows.

    A scientific format's exponent is its own run of placeholders after the
    decimal point -- ``0.00E+00`` shows two decimals, not four -- so the
    count stops where the exponent begins.
    """
    head, separator, tail = skeleton.partition(".")
    if not separator:
        return 0
    mantissa = re.split(r"[Ee][+-]", tail, maxsplit=1)[0]
    return len([char for char in mantissa if char in PLACEHOLDERS])


def excel_number_format_integer_digits(skeleton: str) -> int:
    """How many integer digits one skeleton forces, padding with zeros.

    This is what an id column asks for: ``0000`` shows 7 as 0007, while
    ``####`` shows it as 7.
    """
    head = skeleton.partition(".")[0]
    return head.count("0")


def excel_number_format_groups_thousands(skeleton: str) -> bool:
    """Whether one skeleton separates thousands.

    The same comma scales by a thousand when it trails the digits, so only a
    comma standing between two placeholders is a separator.
    """
    return re.search(rf"[{PLACEHOLDERS}],[{PLACEHOLDERS}]", skeleton) is not None


NUMBER_FORMAT_KINDS = (
    "general", "number", "percent", "currency", "date", "time",
    "fraction", "scientific", "text",
)
"""The families the Format Cells dialog lists down its left-hand side.

``currency`` covers the accounting format as well: the two differ only by
the padding that lines the symbols up, which is not reliable enough to tell
them apart. A literal suffix does not change the family -- ``0.00"万元"`` is
a number format that prints a suffix.
"""

CURRENCY_SYMBOLS = "".join(
    char for char in map(chr, range(sys.maxunicode + 1)) if unicodedata.category(char) == "Sc"
)
"""The symbols a currency format may carry outside a ``[$…]`` block: every
character Unicode classes as a currency symbol (``Sc``), so ``₺``, ``₹`` and
``₫`` are read as the currencies they are, as ``¥`` and ``$`` are."""

CURRENCY_SYMBOL_FOLDS = {"￥": "¥", "＄": "$", "﹩": "$", "￡": "£", "￠": "¢", "￦": "₩"}
"""Symbols that are one currency sign drawn in another width.

A Chinese input method types the full-width ``￥`` where the Format Cells
dialog writes the half-width ``¥``; both show the yuan sign, so they are
compared as one, and so are the other full-width and small signs."""


def excel_currency_symbol_key(symbol: object) -> str:
    """One currency symbol as it is compared, full-width forms folded."""
    text = str(symbol or "").strip()
    return "".join(CURRENCY_SYMBOL_FOLDS.get(char, char) for char in text)


def excel_number_format_currency(section: str, skeleton: str) -> str:
    """The currency symbol one section shows, or "" when it shows none.

    Excel writes the symbol inside a ``[$symbol-locale]`` block, which is how
    it records the locale the symbol came from, and its Currency and
    Accounting formats write it as a quoted literal, ``"$"#,##0.00``; a hand
    typed code may escape it, ``\\$``, or leave it bare. All four show the
    same symbol, so the literal text is searched as well as the skeleton.
    The symbol is returned as :func:`excel_currency_symbol_key` folds it.
    """
    block = re.search(r"\[\$([^\]-]*)-?[^\]]*\]", str(section or ""))
    if block is not None and block.group(1):
        return excel_currency_symbol_key(block.group(1))
    for text in (skeleton, excel_number_format_literals(section)):
        found = [char for char in text if char in CURRENCY_SYMBOLS]
        if found:
            return excel_currency_symbol_key(found[0])
    return ""


DAY_HALVES = re.compile(r"AM/PM|A/P|上午/下午", re.IGNORECASE)
"""The markers a format prints for the half of the day, which make its hours
twelve-hour ones; their letters are not date tokens."""

ELAPSED_TIME = re.compile(r"\[(?:h+|m+|s+)\]", re.IGNORECASE)
"""A bracketed hour, minute or second count, which runs past a day's end."""


def excel_number_format_kind(section: object) -> str:
    """Which family one section belongs to, or "" when it names none.

    The order the tests run in is the order the families exclude each other:
    a percent is tested before a plain number because it is one too, and a
    date before both because its tokens are letters rather than
    placeholders. A time is a section showing hours, minutes or seconds and
    no calendar field: the half-day marker (:data:`DAY_HALVES`) prints
    beside a time without making it a date, and an elapsed-time block such
    as ``[h]`` is a time however many days it counts.
    """
    text = str(section or "")
    skeleton = excel_number_format_skeleton(text)
    stripped = skeleton.strip()
    if not stripped:
        return ""
    if stripped.casefold() == "general":
        return "general"
    if "@" in skeleton:
        return "text"
    if re.search(r"[Ee][+-]", skeleton):
        return "scientific"
    if re.search(rf"[{PLACEHOLDERS}] ?/ ?[{PLACEHOLDERS}0-9]", skeleton):
        return "fraction"
    if ELAPSED_TIME.search(text):
        return "time"
    letters = {char.casefold() for char in DAY_HALVES.sub("", skeleton) if char.isalpha()}
    if letters & set("yda"):
        return "date"
    if letters & set("hs"):
        return "time"
    if "m" in letters:
        return "date"
    if "%" in skeleton:
        return "percent"
    if excel_number_format_currency(text, skeleton):
        return "currency"
    if any(char in PLACEHOLDERS for char in skeleton):
        return "number"
    return ""


FORMAT_COLORS = {
    "black": "black", "blue": "blue", "cyan": "cyan", "green": "green",
    "magenta": "magenta", "red": "red", "white": "white", "yellow": "yellow",
    "黑色": "black", "蓝色": "blue", "青色": "cyan", "绿色": "green",
    "洋红色": "magenta", "红色": "red", "白色": "white", "黄色": "yellow",
}
"""The eight colours a format code may name, in both spellings Excel writes.

A Chinese build writes ``[红色]`` where an English one writes ``[Red]``, and
the same workbook opened in the other build keeps whichever was stored, so
both are read to the same answer.
"""


def excel_number_format_color(section: object) -> str:
    """The colour one section paints its value in, or "" when it names none.

    ``[Color 3]`` picks out of the palette by index rather than by name and
    is left unanswered, because the index means a different colour in a
    different workbook.
    """
    for block in re.findall(r"\[([^\]]*)\]", str(section or "")):
        found = FORMAT_COLORS.get(block.strip().casefold())
        if found:
            return found
    return ""
