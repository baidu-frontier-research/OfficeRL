#!/usr/bin/env python3
"""What a worksheet cell holds, and how its row and column are laid out.

Every rule here is scoped by ``sheet``, which offers alternative spellings of
one worksheet separated by ``|``, selects every worksheet when it is omitted,
and is satisfied when one selected worksheet satisfies it -- except a
negation, something asked to be gone, off, or back at what an untouched cell
shows, which every selected worksheet has to satisfy
(:func:`~.excel_dom.on_selected_sheets`). A format is not taken off by taking
away what it formats, so given the seed, the file the submission started
from, a negation about how cells, rows or columns are drawn also needs the
cells it names, or the cells the seed holds values in along the rows or
columns it names, to keep their seed values
(:func:`~.excel_dom.seed_cells_kept`). The cell rules add
``addresses``, naming cells as A1 addresses or ranges separated by ``|``, and
every named cell has to satisfy the rule; the row and column rules name
``rows`` or ``columns`` instead, as numbers, column letters, or ``first:last``
ranges, and again every one of them has to satisfy the rule.

A value rule reads the value the cell stores rather than the one its number
format displays, so a task about how a number is shown states
``excel_cell_number_format`` for the format and a value rule for the value.
Text is compared with whitespace removed and case ignored, a number after
rounding both sides to a stated number of decimal places, and a date by
rendering the stored serial with a stated format. The ``excel_answer_*``
rules state the answer a computation over the workbook gives, one rule per
kind of computation, and compare text exactly and numbers within a stated
number of decimal places.

The stored value of a formula is its cached result, which only an application
writes, so every value rule is registered ``recalculated`` and judged on a copy
LibreOffice has recalculated.
"""
from __future__ import annotations

import dataclasses
import datetime
import os
import posixpath
import re
import weakref
import xml.etree.ElementTree as ET
from urllib.parse import unquote, urlsplit
from ..models import RuleDefinition
from ..ooxml import (
    EXCEL_MAX_COLUMN,
    REL_NS,
    Compare,
    OpenXmlPackage,
    child_elements,
    compare_number,
    descendants,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    normalize_text,
    ns_attr,
    quantize_decimal,
    text_of_xml,
    unqualified_attr,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    compare_font,
    excel_number_format_sections,
    number_format_key,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
)
from .excel_dom import (
    ADDRESS_CELL_LIMIT,
    BORDER_EDGE_SIDES,
    BORDER_STYLED_SIDES,
    addresses,
    choice,
    comparison_if_allowed,
    excel_alternatives,
    excel_address_from_coordinates,
    excel_cell_kept,
    excel_border_line_drawn,
    excel_border_named_sides,
    excel_border_side_name,
    excel_cell_border_element,
    excel_cell_fonts,
    excel_cell_number_format,
    excel_cell_style_index,
    excel_cell_text,
    excel_cell_xf,
    excel_cell_coordinates,
    excel_column_index,
    excel_date_serial_matches,
    excel_default_font,
    excel_default_row_height,
    excel_serial_of_date,
    excel_formula_calls,
    excel_number_format_kind,
    excel_ref_key,
    excel_reference_sheet,
    excel_references_match,
    excel_sqref_contains,
    on_selected_sheets,
    relation,
    seed_sheet_name,
    sheets,
    text_value,
    texts,
    texts_match,
)
from collections.abc import Callable, Iterable, Sequence
from decimal import (
    Decimal,
    InvalidOperation,
)

LAST_ROW = 1048576
LAST_COLUMN = 16384
"""How far a worksheet reaches, so a rule cannot name a row or a column
that is not in one."""

NUMBER_COMPARISONS = (
    Compare.EQUALS,
    Compare.NOT_EQUALS,
    Compare.GREATER_THAN,
    Compare.GREATER_OR_EQUAL,
    Compare.LESS_THAN,
    Compare.LESS_OR_EQUAL,
)
"""The relations a size, a width or a height can be asked to stand in; any
other a rule states is one it cannot read, and it fails both ways."""

MATCH_RELATIONS = ("equals", "contains", "not_equals", "not_contains")
"""How a cell's text can be asked to stand to the values a task states."""
HORIZONTAL_ALIGNMENTS = (
    "general",
    "left",
    "center",
    "right",
    "fill",
    "justify",
    "distributed",
)
VERTICAL_ALIGNMENTS = ("top", "center", "bottom", "justify", "distributed")
"""The alignments SpreadsheetML records, spelled the way it spells them.

``centerContinuous``, Excel's centring across a selection, is not among them:
LibreOffice has no such alignment and saves it as ``center``, so it is never
read off a file LibreOffice saved.
"""

STACKED_ROTATION = 255
"""The rotation Excel writes for text stacked one character above the next."""


# ---------------------------------------------------------------------------
# Reading the selectors and the values a cell holds
# ---------------------------------------------------------------------------

def expectations(
    rule: RuleDefinition,
    name: str,
    count: int,
) -> list[list[str]]:
    """The values one parameter states, one group of alternatives per address.

    A parameter states either one expectation, which every address has to
    meet, or one for each address in the order the addresses are named. Any
    other number of expectations states nothing, so a rule whose two lists
    have drifted apart fails instead of being judged on the shorter one.
    """
    stated = rule.params.get(name)
    listed = stated if isinstance(stated, (list, tuple)) else [stated]
    groups = [group for group in (excel_alternatives(item) for item in listed) if group]
    if len(groups) == 1:
        return groups * count
    return groups if len(groups) == count else []


def text_holds(actual: object, expected: Sequence[str], wanted: str) -> bool:
    """Whether one cell's text stands in the stated relation to its values.

    A negative relation has to hold against every stated value, so a cell
    asked to hold none of several values is judged on all of them.
    """
    matched = texts_match(
        actual,
        expected,
        "equals" if wanted in ("equals", "not_equals") else "contains",
    )
    return not matched if wanted.startswith("not_") else matched


def decimal_at(value: object, precision: int) -> Decimal | None:
    """One number rounded to a number of decimal places, or None for no number.

    The digits a value is written with are what gets rounded, so a midpoint a
    task states as ``0.145`` rounds up on those digits rather than down on the
    slightly smaller float that would store it. Thousands separators are
    dropped, and anything else that is not a finite decimal states no number.
    """
    try:
        number = Decimal(str(value or "").strip().replace(",", ""))
        return quantize_decimal(number, precision) if number.is_finite() else None
    except (ArithmeticError, ValueError, InvalidOperation):
        return None


def row_numbers(rule: RuleDefinition, name: str) -> list[int]:
    """The rows one parameter states, as numbers or ``first:last`` ranges.

    A part naming no row of a worksheet leaves the whole parameter stating
    nothing, so a rule never asks about the rows it could still read.
    """
    numbers: list[int] = []
    for part in texts(rule, name):
        first, _, last = str(part).partition(":")
        start = whole_number(first)
        end = whole_number(last) if last else start
        if start is None or end is None or end < start or end > LAST_ROW:
            return []
        numbers.extend(range(start, end + 1))
    return numbers


def column_numbers(rule: RuleDefinition, name: str) -> list[int]:
    """The columns one parameter states, as letters, numbers or ranges.

    As with :func:`row_numbers`, a part naming no column (:func:`column_number`)
    leaves the whole parameter stating nothing.
    """
    numbers: list[int] = []
    for part in texts(rule, name):
        first, _, last = str(part).partition(":")
        start = column_number(first)
        end = column_number(last) if last else start
        if start is None or end is None or end < start or end > LAST_COLUMN:
            return []
        numbers.extend(range(start, end + 1))
    return numbers


def whole_number(value: object) -> int | None:
    """One positive whole number a parameter states, or None for none."""
    text = str(value or "").strip()
    return int(text) if re.fullmatch(r"[1-9][0-9]*", text) else None


def column_number(value: object) -> int | None:
    """One column a parameter states, as letters or as a one-based number, or None for none.

    The letters may be anchored with ``$``. Anything else names no column:
    ``B,D`` or ``B、D`` is two columns run together, not the column ``BD``
    their letters would spell, and a rule that cannot tell which columns it
    is about satisfies neither itself nor its negation.
    """
    text = str(value or "").strip().replace("$", "")
    if re.fullmatch(r"[0-9]+", text):
        return whole_number(text)
    return excel_column_index(text) if re.fullmatch(r"[A-Za-z]{1,3}", text) else None


def is_set(value: object) -> bool:
    """Whether one boolean attribute is set, in either spelling the format uses."""
    return str(value or "").strip().lower() in ("1", "true")


def worksheet_row(root: ET.Element | None, row_index: int) -> ET.Element | None:
    """The row element a worksheet records for one row number."""
    sheet_data = first_child(root, "sheetData")
    for row in child_elements(sheet_data, "row"):
        if xsd_unsigned_int_value(unqualified_attr(row, "r", "")) == row_index:
            return row
    return None


def column_element(root: ET.Element | None, column: int) -> ET.Element | None:
    """The column element that governs one column number, as LibreOffice reads it.

    A worksheet is supposed to state each column once, but the libraries an
    editor drives do not all rewrite the existing spans when one column of a
    span changes. ``openpyxl`` in particular leaves the wide span in place and
    appends a one-column override after it, so a workbook whose ``C:D`` span
    said 24 and whose ``D`` was then widened to 36 states both. LibreOffice --
    the application the submission is rendered and judged in -- keeps the
    *first* ``<col>`` in document order that covers a column and ignores every
    later one that overlaps it, so that appended override is dropped and the
    column keeps the span's value. (Excel honours the last overlapping span
    instead; reading the width the way the eval environment shows it means
    following LibreOffice.) The first covering span therefore governs.
    """
    for element in descendants(root, "col"):
        minimum = xsd_unsigned_int_value(unqualified_attr(element, "min", ""))
        maximum = xsd_unsigned_int_value(unqualified_attr(element, "max", ""))
        if minimum is None or maximum is None or not minimum <= column <= maximum:
            continue
        return element
    return None


def governing_column_elements(root: ET.Element | None) -> list[ET.Element]:
    """The column elements that govern at least one column (:func:`column_element`), in document order.

    A ``<col>`` every column of whose span an earlier one already covers --
    the one-column override ``openpyxl`` appends inside a wider span -- is
    not read for any column, so it shows no width, outline or visibility of
    its own; one covering a column no earlier span covers governs that column.
    """
    covered: list[tuple[int, int]] = []
    governing: list[ET.Element] = []
    for element in descendants(root, "col"):
        minimum = xsd_unsigned_int_value(unqualified_attr(element, "min", ""))
        maximum = xsd_unsigned_int_value(unqualified_attr(element, "max", ""))
        if minimum is None or maximum is None:
            continue
        minimum, maximum = max(minimum, 1), min(maximum, EXCEL_MAX_COLUMN)
        if minimum > maximum:
            continue
        reached = minimum
        for start, end in sorted(covered):
            if start > reached:
                break
            reached = max(reached, end + 1)
        if reached <= maximum:
            governing.append(element)
        covered.append((minimum, maximum))
    return governing


def cell_alignment(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    axis: str,
    default: str,
) -> str:
    """One cell's alignment along one axis, as the format records it.

    A cell whose format states no alignment is laid out the way the format
    defaults to, so that default is what gets compared. A cell the worksheet
    does not write is read with the format it is drawn with
    (:func:`~.excel_dom.excel_cell_style_index`); a cell of a worksheet that is
    not there has no alignment at all and matches nothing.
    """
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return ""
    return unqualified_attr(first_child(xf, "alignment"), axis, "") or default


def cell_border_side(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    side: str,
    wanted: bool,
) -> bool:
    """Whether the edges a side names are drawn on a cell, or with ``wanted`` false, undrawn.

    ``all`` names the four edges, as Excel's All Borders draws them, so
    every one of them has to be drawn, or, negated, none of them. Each edge
    is read as :func:`edge_drawn` reads it, so the edge of a merged cell is
    the merge's, and one Excel and LibreOffice draw differently satisfies
    neither. A cell of a worksheet that is not there has no format, which is
    a reading the rule cannot complete rather than a side that is not drawn,
    so it satisfies neither the rule nor its negation.
    """
    if excel_cell_xf(doc, sheet, address) is None:
        return False
    return all(
        edge_drawn(doc, sheet, address, edge) is wanted
        for edge in excel_border_named_sides(side)
    )


EDGE_NEIGHBOURS = {
    "left": ("right", -1, 0),
    "right": ("left", 1, 0),
    "top": ("bottom", 0, -1),
    "bottom": ("top", 0, 1),
}
"""For each edge of a cell, the side of the neighbouring cell that is the same
line, and which way that neighbour lies (columns, rows)."""


def merge_over(
    merges: Sequence[tuple[int, int, int, int]],
    column: int,
    row: int,
) -> tuple[int, int, int, int]:
    """The area of the merge covering one cell, or the cell alone when no merge does."""
    if not merges:
        return column, row, column, row
    for area in merges:
        if area[0] <= column <= area[2] and area[1] <= row <= area[3]:
            return area
    return column, row, column, row


def edge_pieces(
    merges: Sequence[tuple[int, int, int, int]],
    address: str,
    edge: str,
) -> list[tuple[tuple[int, int], tuple[int, int] | None]]:
    """The one-cell lengths one edge of a cell runs along, as (inside, outside) cell coordinates.

    A cell a merge covers shows the merged cell, so its edge is the merge's:
    the right edge runs down the merge's last column, the bottom edge along
    its last row, the left and top edges down its first column and along its
    first row, and the cell across each piece is the one outside the merge.
    The lines between the cells a merge covers are drawn by neither
    application, so no piece runs between two of them. The outside cell is
    None along the worksheet's own edge.
    """
    column, row = excel_cell_coordinates(address)
    first_column, first_row, last_column, last_row = merge_over(merges, column, row)
    _, columns, rows = EDGE_NEIGHBOURS[edge]
    if columns:
        at = last_column if columns > 0 else first_column
        inside = [(at, line) for line in range(first_row, last_row + 1)]
    else:
        at = last_row if rows > 0 else first_row
        inside = [(line, at) for line in range(first_column, last_column + 1)]
    return [
        (
            (across, down),
            (across + columns, down + rows)
            if 1 <= across + columns <= LAST_COLUMN and 1 <= down + rows <= LAST_ROW
            else None,
        )
        for across, down in inside
    ]


def own_side(
    doc: OpenXmlPackage,
    sheet: str,
    cell: tuple[int, int] | None,
    edge: str,
) -> ET.Element | None:
    """One side of the border a cell's own format states, or None."""
    if cell is None:
        return None
    return first_child(
        excel_cell_border_element(doc, sheet, excel_address_from_coordinates(*cell)), edge
    )


def merged_side(
    doc: OpenXmlPackage,
    sheet: str,
    area: tuple[int, int, int, int] | None,
    edge: str,
) -> ET.Element | None:
    """The side LibreOffice draws one edge of a merged cell with, given the merge's area; None for no area.

    LibreOffice draws a merged cell with the border of its top-left cell,
    and on reading a workbook it gives that border the right side of the
    merge's top-right cell and the bottom side of its bottom-left cell, each
    drawn the merge's whole length; the sides of every other cell the merge
    covers are not drawn. A cell no merge covers, an area of one cell, is
    drawn with its own.
    """
    if area is None:
        return None
    first_column, first_row, last_column, last_row = area
    corner = {
        "right": (last_column, first_row),
        "bottom": (first_column, last_row),
    }.get(edge, (first_column, first_row))
    return own_side(doc, sheet, corner, edge)


def wider_line(first: ET.Element | None, second: ET.Element | None) -> ET.Element | None:
    """Of two sides on one edge, the one whose line is drawn, or None when neither draws one.

    The wider line is drawn, and of two of one width ``first``.
    """
    drawn = [side for side in (first, second) if excel_border_line_drawn(side)]
    return max(
        drawn,
        key=lambda side: EDGE_LINE_WEIGHTS.get(unqualified_attr(side, "style", ""), 1),
        default=None,
    )


def edge_lines(doc: OpenXmlPackage, sheet: str, address: str, edge: str) -> list[ET.Element | None]:
    """The line drawn along each piece of one edge of a cell, as Excel and as LibreOffice draw it.

    Two neighbouring cells share the edge between them, and both
    applications draw the line either cell's format gives its side of that
    edge: a bottom border on B3 and a top border on B4 are the same line on
    screen. Where both state one, the wider (:data:`EDGE_LINE_WEIGHTS`) is
    drawn, and of two lines of one width the line of the cell to the right or
    below, in its style and its colour, as LibreOffice draws it: a thin grey
    right border of B2 meeting a thin blue left border of C2 is blue, and a
    dashed one meeting a thin left border of C2 thin. Excel's own choice
    between two lines of one width is not one this reads.

    The edge of a merged cell is the merge's, one piece per cell along it
    (:func:`edge_pieces`), and there the two applications part: Excel draws
    each piece with the side of the cell the merge covers there, while
    LibreOffice draws the whole edge with the side of one corner cell
    (:func:`merged_side`). So a border given to the merged cell's top-left
    cell alone -- what openpyxl's ``ws["B9"].border`` writes over an
    existing merge -- draws that cell's stretch of the top and left edges in
    Excel and the whole top and left edges in LibreOffice, and the right and
    bottom edges in neither. Each piece is read both ways, None standing for
    a reading that draws no line there.
    """
    merges = merged_areas(doc, sheet)
    opposite, columns, rows = EDGE_NEIGHBOURS[edge]
    lines: list[ET.Element | None] = []
    for inside, outside in edge_pieces(merges, address, edge):
        readings = [(own_side(doc, sheet, inside, edge), own_side(doc, sheet, outside, opposite))]
        areas = [merge_over(merges, *cell) if cell is not None else None for cell in (inside, outside)]
        if any(area is not None and area[:2] != area[2:] for area in areas):
            readings.append((merged_side(doc, sheet, areas[0], edge), merged_side(doc, sheet, areas[1], opposite)))
        for near, far in readings:
            # The cell to the right or below comes first, so it is the one kept on a tie.
            lines.append(wider_line(far, near) if columns + rows > 0 else wider_line(near, far))
    return lines


def edge_drawn(doc: OpenXmlPackage, sheet: str, address: str, edge: str) -> bool | None:
    """Whether a line is drawn along one edge of a cell, or None when that is not settled.

    The edge is drawn when every reading of every piece of it draws a line
    (:func:`edge_lines`), and undrawn when none does. An edge drawn along
    part of its length, or by one application and not the other, is neither:
    it satisfies neither a rule asking for the border nor its negation.
    """
    merges = merged_areas(doc, sheet)
    pieces = edge_pieces(merges, address, edge)
    inside, outside = pieces[0]
    if len(pieces) == 1 and all(
        merge_over(merges, *cell) == (*cell, *cell) for cell in (inside, outside) if cell is not None
    ):
        # An edge no merge reaches is one piece both applications draw alike: either side's line draws it.
        return excel_border_line_drawn(own_side(doc, sheet, inside, edge)) or excel_border_line_drawn(
            own_side(doc, sheet, outside, EDGE_NEIGHBOURS[edge][0])
        )
    lines = edge_lines(doc, sheet, address, edge)
    if all(line is not None for line in lines):
        return True
    if all(line is None for line in lines):
        return False
    return None


def outline_edges(reference: str) -> list[tuple[str, str]]:
    """The edges around the outside of one range, as (cell, edge) pairs, or [] for no range.

    The outside is the range's rim: the top edge of each cell along its
    first row, the bottom edge along its last, and the left and right edges
    down its first and last columns, so a single cell has all four. Only the
    rim is walked, so a range far larger than the cells a rule visits one by
    one can still be asked to be boxed in; a rim of more than that many
    cells (:data:`~.excel_dom.ADDRESS_CELL_LIMIT`) reads as no range.
    """
    area = merge_area(reference.strip())
    if area is None:
        return []
    first_column, first_row, last_column, last_row = area
    if 2 * (last_column - first_column + last_row - first_row + 2) > ADDRESS_CELL_LIMIT:
        return []
    across = range(first_column, last_column + 1)
    down = range(first_row, last_row + 1)
    return [
        *((excel_address_from_coordinates(column, first_row), "top") for column in across),
        *((excel_address_from_coordinates(column, last_row), "bottom") for column in across),
        *((excel_address_from_coordinates(first_column, row), "left") for row in down),
        *((excel_address_from_coordinates(last_column, row), "right") for row in down),
    ]


def cell_word_wrap(doc: OpenXmlPackage, sheet: str, address: str) -> bool | None:
    """Whether one cell wraps its text, or None when it has no format."""
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    return is_set(unqualified_attr(first_child(xf, "alignment"), "wrapText", ""))


def cell_hyperlinks(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> list[ET.Element]:
    """The hyperlinks a worksheet records over one cell.

    A hyperlink can cover a range rather than a single cell, so the cell is
    looked for inside each hyperlink's reference.
    """
    return [
        link
        for link in descendants(doc.excel_sheet_root(sheet), "hyperlink")
        if excel_sqref_contains(unqualified_attr(link, "ref", ""), address)
    ]


# ---------------------------------------------------------------------------
# What a cell holds
# ---------------------------------------------------------------------------

def check_excel_cell_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the text the listed cells hold.

    ``match`` says how the text is compared: whether the cell holds one of the
    stated values, whether one of them occurs somewhere in it, or, negated,
    that none of them does. A logical value reads as the ``TRUE`` or
    ``FALSE`` the cell shows (:func:`~.excel_dom.excel_cell_text`). A cell
    that is not in the worksheet holds no text, which is why a task asking
    for a cell to be cleared states the negated relation rather than an
    empty value.
    """
    cells = addresses(rule)
    expected = expectations(rule, "expected_texts", len(cells))
    wanted = relation(rule, "match", MATCH_RELATIONS, "equals")
    if not cells or not expected or not wanted:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            text_holds(excel_cell_text(doc, sheet, address), values, wanted)
            for address, values in zip(cells, expected)
        ),
        negated=wanted.startswith("not_"),
    )


def check_excel_cell_text_exact(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the text the listed cells hold, character for character.

    ``excel_cell_text`` removes whitespace and folds case before comparing,
    which is right for a value but hides exactly what TRIM, UPPER, LOWER,
    PROPER and Alt+Enter change. Here case, leading, trailing and repeated
    spaces and line breaks all count (see :func:`exact_cell_text` for what a
    cell's text is). ``expected_texts`` states one text for every address, in
    order, or one text every address has to hold; the texts are taken as
    written, so no alternative spellings are offered. ``sheet`` has to name
    the worksheet: every worksheet would let a new one holding the texts
    answer for the one the task edits.
    """
    cells = addresses(rule)
    expected = exact_expectations(rule.params.get("expected_texts"), len(cells))
    if not cells or not expected or not text_value(rule, "sheet").strip():
        return False
    return any(
        all(
            exact_cell_text(doc, sheet, address) == text
            for address, text in zip(cells, expected)
        )
        for sheet in sheets(doc, rule)
    )


def exact_expectations(stated: object, count: int) -> list[str]:
    """The exact texts a parameter states, one per cell, or [] when it states none usable.

    A single text, or a list of one, is what every cell has to hold. An empty
    text asks for no text, which is a cleared cell and not this rule's
    question, so it states nothing.
    """
    listed = [stated] if isinstance(stated, str) else stated
    if not isinstance(listed, list) or not listed:
        return []
    if not all(isinstance(text, str) and text for text in listed):
        return []
    if len(listed) == 1:
        return listed * count
    return list(listed) if len(listed) == count else []


SPREADSHEET_ESCAPED_CHARACTER = re.compile(r"_x([0-9A-Fa-f]{4})_")
"""A character SpreadsheetML writes as its code point (``ST_Xstring``).

Excel stores a carriage return typed into a cell as ``_x000D_`` and a literal
``_x`` sequence behind ``_x005F_``, which escapes the underscore; decoding
left to right gives both back."""


def exact_cell_text(doc: OpenXmlPackage, sheet: str, address: str) -> str | None:
    """The text one cell shows, exactly, or None when it holds no text.

    A shared or inline string is the text of its runs one after another -- a
    rich-text cell draws each run's ``t`` -- or of its one ``t``; the
    phonetic guide (``rPh``) above East Asian text is not part of it. A
    formula's text result is stored in ``v``. Escaped characters are
    decoded, and a carriage return before a line feed, which draws no second
    break, is dropped. A number, a logical value or an error is not text.
    """
    cell = doc.excel_cell(sheet, address)
    kind = unqualified_attr(cell, "t", "")
    if kind == "str":
        text = text_of_xml(first_child(cell, "v"))
    elif kind in ("s", "inlineStr"):
        if kind == "inlineStr":
            holder = first_child(cell, "is")
        else:
            index = xsd_unsigned_int_value(text_of_xml(first_child(cell, "v")).strip())
            items = child_elements(doc.xml("xl/sharedStrings.xml"), "si")
            holder = items[index] if index is not None and index < len(items) else None
        if holder is None:
            return None
        runs = child_elements(holder, "r")
        pieces = [first_child(run, "t") for run in runs] if runs else [first_child(holder, "t")]
        text = "".join(text_of_xml(piece) for piece in pieces)
    else:
        return None
    decoded = SPREADSHEET_ESCAPED_CHARACTER.sub(lambda match: chr(int(match.group(1), 16)), text)
    return decoded.replace("\r\n", "\n")


def check_excel_cell_number(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the numbers the listed cells hold.

    Both the stored value and the stated one are rounded to ``precision``
    decimal places and then have to agree exactly, so a task asking for a
    figure to two decimals accepts the value a formula computed and the value
    a person typed alike. A cell holding text rather than a number holds no
    number and satisfies nothing, even when the text reads as one: ``"0.82"``
    typed as text is left-aligned, flagged, and skipped by ``SUM``.
    """
    cells = addresses(rule)
    expected = expectations(rule, "expected_numbers", len(cells))
    precision = rule.integer("precision", minimum=0)
    if not cells or not expected or precision is None or precision > 15:
        return False
    return any(
        all(
            cell_type(doc, sheet, address) == "n"
            and any(
                (actual := decimal_at(doc.excel_cell_raw_text(sheet, address), precision))
                is not None
                and actual == decimal_at(value, precision)
                for value in values
            )
            for address, values in zip(cells, expected)
        )
        for sheet in sheets(doc, rule)
    )


def cell_type(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """The kind of value one cell stores, as ``c@t`` spells it, or "" when absent.

    ``n``, a number, is the attribute's default, so a cell stating no type
    holds a number; the others are text (``s``, ``str``, ``inlineStr``), a
    logical value (``b``), an error (``e``) and an ISO date (``d``).
    """
    cell = doc.excel_cell(sheet, address)
    return "" if cell is None else unqualified_attr(cell, "t", "") or "n"


def check_excel_cell_date(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the dates the listed cells hold.

    A date is stored as the number of days since the start of the
    workbook's date system, 1900 or, when ``workbookPr@date1904`` says so,
    1904, so the stored number is rendered with ``date_format`` and the
    result compared with the date the task states. The format is what
    decides which parts of the date are compared, which is why a rule
    without one states nothing. Only a number is a date (:func:`cell_type`):
    the text ``"45306"`` is shown as those digits, left-aligned, and a
    logical ``TRUE`` stored as 1 is shown as ``TRUE``, so neither holds the
    date the serial would be.
    """
    cells = addresses(rule)
    expected = expectations(rule, "expected_dates", len(cells))
    pattern = text_value(rule, "date_format")
    if not cells or not expected or not pattern:
        return False
    date1904 = doc._excel_date1904()
    return any(
        all(
            cell_type(doc, sheet, address) == "n"
            and any(
                excel_date_serial_matches(
                    doc.excel_cell_raw_text(sheet, address),
                    value,
                    pattern,
                    date1904,
                )
                for value in values
            )
            for address, values in zip(cells, expected)
        )
        for sheet in sheets(doc, rule)
    )


def check_excel_cell_not_empty(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed cells hold a value at all.

    This is the rule for a task that asks for cells to be filled in or
    cleared without saying what they should hold.
    """
    cells = addresses(rule)
    wanted = rule.boolean("expected_not_empty", default=True)
    if not cells or wanted is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            bool(normalize_text(doc.excel_cell_raw_text(sheet, address))) == wanted
            for address in cells
        ),
        negated=not wanted,
    )


# ---------------------------------------------------------------------------
# The answer a computation over the workbook's data gives
# ---------------------------------------------------------------------------

ANSWER_DEFAULT_PRECISION = 2
"""Decimal places a numeric answer is judged to when the task states none."""

ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}")


def iso_date_serial(text: str, date1904: bool = False) -> int | None:
    """The serial a workbook stores for a ``YYYY-MM-DD`` date, or None for any other text."""
    text = text.strip()
    if not ISO_DATE.fullmatch(text):
        return None
    try:
        return excel_serial_of_date(datetime.date.fromisoformat(text), date1904)
    except ValueError:
        return None


GROUPED_NUMBER = re.compile(r"[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]*)?")
"""A number written with commas grouping its thousands, ``1,234,567.5``."""


def stored_decimal(text: str) -> Decimal | None:
    """The number one stored value reads as, digit for digit, or None when it reads as none.

    A number cell stores plain decimal digits. A text cell reads as a number
    when its text is one, plain or with commas grouping its thousands the way
    a cell displays it: ``1,234`` is what ``TEXT(A1,"#,##0")`` gives, and
    what ``VALUE`` reads back as 1234. The digits are read as written, so
    the number is not moved onto the nearest binary fraction.
    """
    stripped = text.strip(" \t\r\n")
    if finite_float_text(stripped) is None:
        if GROUPED_NUMBER.fullmatch(stripped) is None:
            return None
        stripped = stripped.replace(",", "")
    try:
        return Decimal(stripped)
    except InvalidOperation:
        return None


def stated_decimal(value: int | float) -> Decimal:
    """One stated number as the decimal digits it was written with.

    A float's shortest repr is the text the task stated it as, so ``0.125``
    is exactly 0.125 rather than the binary fraction storing it.
    """
    return Decimal(repr(value)) if isinstance(value, float) else Decimal(value)


def answer_matches(
    stored: str,
    expected: object,
    precision: int,
    kind: str = "n",
    date1904: bool = False,
    dates: bool = True,
    shown_as_date: bool = True,
) -> bool:
    """Whether a cell's stored value is one stated answer.

    ``kind`` is the cell's ``c@t``. ``None`` or ``""`` asks for an empty cell,
    and ``true``/``false`` for a logical value, which only a logical cell holds:
    a cell storing the number 1 shows ``1``, not ``TRUE``, so it answers neither
    a logical nor, the other way round, is a logical cell a number. A number
    matches a stored number -- or text reading as one (:func:`stored_decimal`)
    -- within half a unit of the last stated decimal place, a value exactly
    half a unit away included; both are compared as the decimal digits they
    are written with (:func:`stated_decimal`), so whether a value on the
    midpoint passes does not hang on how a binary float rounds it. With
    ``dates``, a ``YYYY-MM-DD`` string asks for a date, which only a date
    cell holds (:func:`stored_day`): text spelling the day is not one, since
    it does not sort, add or format as a date, and nor is a day's serial the
    cell's format shows as a number (``shown_as_date`` false,
    :func:`cell_shows_date`), since what it shows is 45367 rather than the
    day. A rule taking no dates reads
    such a string as the text it is. Any other text must match exactly: the
    stored text is what the cell shows, so a value keeping stray spaces at
    either end, an untrimmed name or a piece split off with its separator's
    space, is not the answer. The stated text answers as written or
    trimmed, since a task may state it padded or state an answer whose
    spaces belong to it.
    """
    if expected is None or expected == "":
        return stored == ""
    if isinstance(expected, bool):
        return kind == "b" and stored.strip().upper() in (("1", "TRUE") if expected else ("0", "FALSE"))
    if kind == "b":
        return False
    if isinstance(expected, (int, float)):
        number, wanted = stored_decimal(stored), stated_decimal(expected)
        return (
            number is not None
            and wanted.is_finite()
            and abs(number - wanted) <= Decimal(5).scaleb(-precision - 1)
        )
    if not isinstance(expected, str):
        return False
    day = iso_date_serial(expected, date1904) if dates else None
    if day is not None:
        return shown_as_date and stored_day(stored, kind, date1904) == day
    return stored in (expected, expected.strip())


def stored_day(stored: str, kind: str, date1904: bool = False) -> int | None:
    """The serial of the day a date cell holds, or None for a cell holding no date.

    A date cell stores a number, the day's serial counted in the workbook's
    date system (``date1904``) with any time of day as its fraction, or,
    typed ``d``, the ISO 8601 text of the day, which Excel and LibreOffice
    both read as that date. Text, even text spelling a date, holds none.
    """
    if kind == "d":
        return iso_date_serial(stored.strip()[:10], date1904)
    serial = finite_float_text(stored)
    return int(serial) if kind == "n" and serial is not None else None


@dataclasses.dataclass(frozen=True)
class AnswerKind:
    """What one answer rule takes: the kinds of value its answers may be, and the least shape.

    The answer rules share one comparison and differ in what they ask for, so each is bound to
    one of these. A task whose answers break it states nothing its rule is about, and fails.
    """

    values: frozenset[str]
    min_cells: int = 1
    min_rows: int = 1
    min_columns: int = 1
    #: Whether the block's last row has to be stated empty, and some other cell not: a block rows
    #: were taken out of in place ends in the rows the removal vacated, and only an empty row
    #: there tells the rows gone from rows left standing below the ones kept.
    ends_empty: bool = False


_ANY_VALUE = frozenset({"number", "text", "date", "logical", "empty"})

_LOOKED_UP = frozenset({"number", "text", "date", "empty"})
_TEXT = frozenset({"text", "empty"})
_DATE = frozenset({"date"})
_COUNT = frozenset({"number", "empty"})

ANSWER_KINDS: dict[str, AnswerKind] = {
    "aggregate": AnswerKind(frozenset({"number"}), min_cells=2),
    "lookup": AnswerKind(_LOOKED_UP, min_cells=5),
    "lookup_pick": AnswerKind(_LOOKED_UP, min_cells=5),
    "lookup_band": AnswerKind(_LOOKED_UP, min_cells=5),
    "text_split": AnswerKind(_TEXT, min_cells=5),
    "text_pattern": AnswerKind(_TEXT, min_cells=5),
    "text_join": AnswerKind(_TEXT, min_cells=5),
    "text_clean": AnswerKind(_TEXT, min_cells=5),
    "date_add": AnswerKind(_DATE, min_cells=3),
    "date_add_workdays": AnswerKind(_DATE, min_cells=3),
    "date_boundary": AnswerKind(_DATE, min_cells=3),
    "date_days_between": AnswerKind(_COUNT, min_cells=3),
    "date_workdays_between": AnswerKind(_COUNT, min_cells=3),
    "date_tenure": AnswerKind(_COUNT, min_cells=3),
    "row_calc": AnswerKind(_COUNT, min_cells=5),
    "relative": AnswerKind(_COUNT, min_cells=5),
    "row_rule": AnswerKind(_ANY_VALUE, min_cells=5),
    "reconcile_status": AnswerKind(frozenset({"text", "logical", "empty"}), min_cells=5),
    "reconcile_count": AnswerKind(frozenset({"number"}), min_cells=5),
    "reconcile_diff": AnswerKind(_ANY_VALUE, min_cells=5),
    "ranking": AnswerKind(frozenset({"number", "text"}), min_cells=3),
    "summary_table": AnswerKind(_ANY_VALUE, min_rows=3, min_columns=2),
    "row_extract": AnswerKind(_ANY_VALUE, min_rows=3),
    "distinct_values": AnswerKind(frozenset({"number", "text", "date"}), min_cells=3),
    "reshape": AnswerKind(_ANY_VALUE, min_rows=5, min_columns=2),
    "rows_removed": AnswerKind(_ANY_VALUE, min_rows=5, ends_empty=True),
    "rows_inserted": AnswerKind(_ANY_VALUE, min_rows=5),
    "fill_down": AnswerKind(frozenset({"number", "text", "date"}), min_cells=5),
}
"""The answer rules, by the kind each is bound to. See the ``excel_answer_*`` contracts."""


def answer_value_kind(value: object, dates: bool = True) -> str | None:
    """The kind of one stated answer, or None for a value no answer rule takes.

    A ``YYYY-MM-DD`` string is a date for a rule that takes dates
    (``dates``); for one that does not, it is the text it is, such as a date
    a text clean-up rewrites into one layout.
    """
    if value is None or value == "":
        return "empty"
    if isinstance(value, bool):
        return "logical"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, str):
        return "date" if dates and iso_date_serial(value) is not None else "text"
    return None


def answer_shape_holds(kind: AnswerKind, cells: Sequence[str], expected: Sequence[object]) -> bool:
    """Whether a task's answer cells and stated answers are what the rule asks for."""
    coordinates = [excel_cell_coordinates(address) for address in cells]
    dates = "date" in kind.values
    last_row = max((row for _, row in coordinates), default=0)
    return (
        len(cells) >= kind.min_cells
        and len({row for _, row in coordinates}) >= kind.min_rows
        and len({column for column, _ in coordinates}) >= kind.min_columns
        and all(answer_value_kind(value, dates) in kind.values for value in expected)
        and (
            not kind.ends_empty
            or all(
                answer_value_kind(value, dates) == "empty"
                for (_, row), value in zip(coordinates, expected)
                if row == last_row
            )
            and any(answer_value_kind(value, dates) != "empty" for value in expected)
        )
    )


def cell_shows_date(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Whether one cell's number format draws the number it holds as a date.

    A day is stored as its serial, and only the format makes it a date on
    screen: in General, or any other kind of format, the cell shows 45367.
    That holds for a cell typed ``d`` too, which both applications read as
    the serial and draw with the cell's format. The format drawing a
    positive number, the first section, is the one read.
    """
    sections = excel_number_format_sections(excel_cell_number_format(doc, sheet, address))
    return bool(sections) and excel_number_format_kind(sections[0]) == "date"


def check_excel_answer(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
    kind_name: str,
) -> bool:
    """Check that the answer cells hold the values a computation over the workbook gives.

    One stated answer per cell, in the order the cells are named, rows before
    columns within a range; any other count, or answers the bound kind does not
    take, states nothing. The stored value is what is read, so a formula and a
    typed value giving the same answer both satisfy it -- which is why the
    values are read off the copy LibreOffice recalculated, the submission
    standing in for it when there is none.

    A date answer also has to be shown as a date (:func:`cell_shows_date`), as
    Excel draws the submission and as LibreOffice draws its copy. LibreOffice
    gives a General cell whose formula adds days to a date a date format of
    its own, which it saves into the copy, but Excel draws such a cell as the
    file formats it, so the submission's own format has to show a date too;
    the results of ``EDATE``, ``WORKDAY`` and the like neither application
    formats as dates by itself.
    """
    kind = ANSWER_KINDS[kind_name]
    cells = addresses(rule)
    expected = rule.params.get("expected_values")
    precision = (
        rule.integer("precision", minimum=0)
        if "precision" in rule.params
        else ANSWER_DEFAULT_PRECISION
    )
    if not cells or not isinstance(expected, list) or len(expected) != len(cells) or precision is None:
        return False
    if not answer_shape_holds(kind, cells, expected):
        return False
    computed = doc if recalculated_doc is None else recalculated_doc
    date1904 = computed._excel_date1904()
    dates = "date" in kind.values
    return any(
        all(
            answer_matches(
                computed.excel_cell_raw_text(sheet, address),
                wanted,
                precision,
                cell_type(computed, sheet, address),
                date1904,
                dates,
                cell_shows_date(doc, sheet, address) and cell_shows_date(computed, sheet, address),
            )
            for address, wanted in zip(cells, expected)
        )
        for sheet in sheets(computed, rule)
    )


# ---------------------------------------------------------------------------
# How a cell is laid out
# ---------------------------------------------------------------------------

def check_excel_cell_horizontal_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how the listed cells' contents sit across the cell.

    A cell a merge covers shows the merged cell, so it is read as the
    merge's top-left cell (:func:`drawn_cells`), as in every rule here about
    how a cell's contents are drawn.
    """
    cells = addresses(rule)
    expected = choice(rule, "expected_alignment", HORIZONTAL_ALIGNMENTS)
    if not cells or not expected:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_alignment(doc, sheet, address, "horizontal", "general") == expected
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=expected == "general",
        kept=named(cells),
    )


def check_excel_cell_vertical_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how the listed cells' contents sit down the cell."""
    cells = addresses(rule)
    expected = choice(rule, "expected_alignment", VERTICAL_ALIGNMENTS)
    if not cells or not expected:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_alignment(doc, sheet, address, "vertical", "bottom") == expected
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=expected == "bottom",
        kept=named(cells),
    )


ALIGNMENT_DEFAULTS = {
    "horizontal": "general",
    "vertical": "bottom",
    "textRotation": "0",
    "wrapText": "0",
    "indent": "0",
    "relativeIndent": "0",
    "justifyLastLine": "0",
    "shrinkToFit": "0",
    "readingOrder": "0",
}
PROTECTION_DEFAULTS = {"locked": "1", "hidden": "0"}
"""What an ``alignment`` or ``protection`` attribute means when it is left out."""


def canonical_markup(element: ET.Element | None) -> tuple[object, ...]:
    """One element as a value two equal spellings of it share.

    Namespaces are dropped and attributes sorted, and a boolean is read the
    same whether it is written ``1`` or ``true``, so two style entries that
    draw alike compare equal even when they sit at different indices.
    """
    if element is None:
        return ()
    return (
        local_name(element.tag),
        tuple(sorted(
            (local_name(name), {"true": "1", "false": "0"}.get(value.strip().lower(), value.strip()))
            for name, value in element.attrib.items()
        )),
        tuple(canonical_markup(child) for child in element),
    )


def stated_settings(element: ET.Element | None, defaults: dict[str, str]) -> tuple[tuple[str, str], ...]:
    """The attributes one element states that differ from their defaults."""
    settings = dict(canonical_markup(element)[1]) if element is not None else {}
    return tuple(sorted(
        (name, value) for name, value in settings.items() if defaults.get(name) != value
    ))


def format_appearance(doc: OpenXmlPackage, xf: ET.Element | None) -> tuple[object, ...]:
    """What one cell format draws: its number format, font, fill, border,
    alignment and protection, each as its content rather than its index.

    Alignment and protection settings written at their default are left out,
    because LibreOffice writes every one of them on every format.
    """
    styles = doc.xml("xl/styles.xml")

    def entry(table: str, item: str, attribute: str) -> tuple[object, ...]:
        index = xsd_unsigned_int_value(unqualified_attr(xf, attribute, "")) or 0
        entries = child_elements(first_descendant(styles, table), item)
        return canonical_markup(entries[index]) if 0 <= index < len(entries) else ()

    format_id = xsd_unsigned_int_value(unqualified_attr(xf, "numFmtId", "")) or 0
    code = doc.excel_number_format_codes().get(format_id, "")
    return (
        "general" if code.strip().casefold() == "general" else number_format_key(code),
        entry("fonts", "font", "fontId"),
        entry("fills", "fill", "fillId"),
        entry("borders", "border", "borderId"),
        stated_settings(first_child(xf, "alignment"), ALIGNMENT_DEFAULTS),
        stated_settings(first_child(xf, "protection"), PROTECTION_DEFAULTS),
    )


def styled_cells(doc: OpenXmlPackage, sheet: str) -> list[str]:
    """The cells one worksheet writes whose format draws them differently from
    the workbook's default format, the first ``cellXfs`` entry.

    A cell counts by what its format draws, not by stating ``s``: LibreOffice
    writes ``s`` on every cell it saves, so every cell would count, and two
    formats at different indices that draw alike are the same format. A cell
    a merge covers is not drawn -- the merged cell over it is, in the format
    of its top-left cell -- so it does not count, though LibreOffice writes
    the pieces of the merged cell's border into it.
    """
    xfs = child_elements(first_descendant(doc.xml("xl/styles.xml"), "cellXfs"), "xf")
    if not xfs:
        return []
    default = format_appearance(doc, xfs[0])
    merges = merged_areas(doc, sheet)
    styled: dict[int, bool] = {}
    found: list[str] = []
    for element in descendants(doc.excel_sheet_root(sheet), "c"):
        address = unqualified_attr(element, "r", "")
        if merge_corner(merges, address) != address.upper():
            continue
        index = excel_cell_style_index(doc, sheet, address)
        if index is None or not 0 <= index < len(xfs):
            continue
        if index not in styled:
            styled[index] = format_appearance(doc, xfs[index]) != default
        if styled[index]:
            found.append(address)
    return found


def check_excel_sheet_styled_cells_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check horizontal alignment on every formatted cell of a worksheet.

    A formatted cell is one :func:`styled_cells` finds: its format draws it
    differently from the default format in some way, whatever that is. At
    least one has to be there, and every one has to be aligned as stated.
    """
    expected = choice(rule, "expected_alignment", HORIZONTAL_ALIGNMENTS)
    if not expected:
        return False

    def holds(sheet: str) -> bool | None:
        styled = styled_cells(doc, sheet)
        if not styled:
            return None
        return all(
            cell_alignment(doc, sheet, address, "horizontal", "general") == expected
            for address in styled
        )

    return on_selected_sheets(doc, rule, holds, negated=expected == "general")


def check_excel_cell_text_rotation(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how far the listed cells' text is turned.

    The rotation is the number of degrees anticlockwise the format records,
    except for 255, which is the setting Excel writes for text stacked one
    character above the next rather than turned.
    """
    cells = addresses(rule)
    expected = rule.integer("expected_rotation", minimum=0)
    if not cells or expected is None or expected > STACKED_ROTATION:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            xsd_unsigned_int_value(
                cell_alignment(doc, sheet, address, "textRotation", "0")
            ) == expected
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=expected == 0,
        kept=named(cells),
    )


def check_excel_cell_word_wrap(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether the listed cells wrap their text onto further lines."""
    cells = addresses(rule)
    wanted = rule.boolean("expected_wrap", default=True)
    if not cells or wanted is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_word_wrap(doc, sheet, address) == wanted
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=not wanted,
        kept=named(cells),
    )


def check_excel_cell_indent(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far the listed cells' contents are indented from their edge.

    The indent is counted in characters, the unit the alignment dialog uses,
    and it is the indent the cell is drawn with (:func:`cell_drawn_indent`):
    a level stated under an alignment that does not indent moves nothing, so
    it is no indent, and one the two applications draw differently answers
    neither the rule nor its negation.
    """
    cells = addresses(rule)
    expected = rule.integer("expected_indent", minimum=0)
    if not cells or expected is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_drawn_indent(doc, sheet, address) == expected
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=expected == 0,
        kept=named(cells),
    )


INDENTING_ALIGNMENTS = ("left",)
DISPUTED_INDENT_ALIGNMENTS = ("right", "distributed")
"""The horizontal alignments an indent level moves the contents under.

Both applications indent left-aligned contents. Excel also indents right-
aligned contents from the right edge and distributed contents from both,
but LibreOffice draws those where it draws them unindented, so a level
under them is read neither way. Every other alignment -- general, which is
what ``openpyxl``'s ``Alignment(indent=2)`` leaves, centring, filling,
justifying -- indents in neither, and a level stated under it is no indent.
"""


def cell_drawn_indent(doc: OpenXmlPackage, sheet: str, address: str) -> int | None:
    """How many characters one cell's contents are drawn indented.

    None when the cell has no format, or when its level sits under an
    alignment Excel indents and LibreOffice does not
    (:data:`DISPUTED_INDENT_ALIGNMENTS`).
    """
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    alignment = first_child(xf, "alignment")
    level = xsd_unsigned_int_value(unqualified_attr(alignment, "indent", "")) or 0
    horizontal = unqualified_attr(alignment, "horizontal", "") or "general"
    if horizontal in INDENTING_ALIGNMENTS:
        return level
    if horizontal in DISPUTED_INDENT_ALIGNMENTS and level:
        return None
    return 0


def check_excel_cell_shrink_to_fit(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether the listed cells shrink their text to fit the column.

    What is read is whether the cell is drawn shrunk (:func:`cell_shrinks`),
    so a shrink flag another setting overrides is no shrinking, and one the
    applications may draw differently answers neither way.
    """
    cells = addresses(rule)
    wanted = rule.boolean("expected_shrink", default=True)
    if not cells or wanted is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_shrinks(doc, sheet, address) == wanted
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=not wanted,
        kept=named(cells),
    )


SHRINK_OVERRIDING_HORIZONTALS = ("fill", "justify", "distributed")
SHRINK_DISPUTED_VERTICALS = ("justify", "distributed")
"""The alignments under which a shrink-to-fit flag shrinks nothing.

Shrinking fits one line into the column. Wrapping, and the horizontal
alignments that lay text out themselves -- filling the cell with repeats of
it, justifying or distributing it over wrapped lines -- leave no single line
to fit: Excel's dialog does not offer shrinking beside wrapping, xlsxwriter
drops the flag beside wrapping and beside each of these alignments, and
LibreOffice draws such a cell at full size. A
vertically justified or distributed cell, and stacked text, LibreOffice
also draws at full size, wrapping the one and stacking the other, but Excel
is not known to, so a flag beside them is read neither way.
"""


def cell_shrinks(doc: OpenXmlPackage, sheet: str, address: str) -> bool | None:
    """Whether one cell's text is drawn shrunk to fit its column.

    None when the cell has no format, or when it states the flag beside a
    setting the applications are not known to agree on
    (:data:`SHRINK_DISPUTED_VERTICALS`, stacked text).
    """
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    alignment = first_child(xf, "alignment")
    if not is_set(unqualified_attr(alignment, "shrinkToFit", "")):
        return False
    if (
        is_set(unqualified_attr(alignment, "wrapText", ""))
        or unqualified_attr(alignment, "horizontal", "") in SHRINK_OVERRIDING_HORIZONTALS
    ):
        return False
    if (
        unqualified_attr(alignment, "vertical", "") in SHRINK_DISPUTED_VERTICALS
        or xsd_unsigned_int_value(unqualified_attr(alignment, "textRotation", "")) == STACKED_ROTATION
    ):
        return None
    return True


def check_excel_merged_range(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether the worksheet merges each listed range into one cell.

    The ranges are compared as references, so the sheet's own spelling of a
    range and the task's spelling of it count as the same range.

    ``expected_merged`` false asks for the ranges to be unmerged, and a range
    is unmerged only when no merged area of the worksheet overlaps it: one
    still sitting inside a larger merge, or cut across by one, shows merged
    cells where the task asked for none. The negation is judged on every
    selected worksheet, of which there has to be one. Unmerging keeps what
    the merged cell showed in its top-left cell, so given the seed, the file
    the submission started from, that cell of every merge the seed had over
    the ranges -- or of each range, where the seed merged none of it -- has
    to hold what it held there (:func:`unmerged_text_kept`), on the seed's
    own worksheet, which a task renaming it names by its old name
    (:func:`~.excel_dom.seed_sheet_name`); clearing the sheet does not pass.
    """
    expected = [excel_ref_key(part) for part in texts(rule, "expected_ranges")]
    wanted = rule.boolean("expected_merged", default=True)
    if not expected or wanted is None:
        return False
    if not wanted:
        areas = [merge_area(part) for part in expected]
        selected = sheets(doc, rule)
        return (
            bool(selected)
            and None not in areas
            and all(
                not any(
                    areas_overlap(area, merged)
                    for merged in merged_areas(doc, sheet)
                    for area in areas
                )
                and unmerged_text_kept(doc, context, rule, sheet, [area for area in areas if area is not None])
                for sheet in selected
            )
        )
    for sheet in sheets(doc, rule):
        merged = {
            excel_ref_key(unqualified_attr(merge, "ref", ""))
            for merge in descendants(doc.excel_sheet_root(sheet), "mergeCell")
        }
        if all(ref in merged for ref in expected):
            return True
    return False


def unmerged_text_kept(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    rule: RuleDefinition,
    sheet: str,
    areas: list[tuple[int, int, int, int]],
) -> bool:
    """Whether the top-left cell of each merge the seed had over ``areas`` still holds its seed value.

    Where the seed merged none of an area, its own top-left cell is held.
    The seed is read on its own worksheet for ``sheet``
    (:func:`~.excel_dom.seed_sheet_name`). Without the seed nothing is
    asked of the cells.
    """
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return True
    seed_sheet = seed_sheet_name(seed, rule, sheet)
    seed_merges = merged_areas(seed, seed_sheet)
    corners = {
        (merged[0], merged[1])
        for area in areas
        for merged in [item for item in seed_merges if areas_overlap(area, item)] or [area]
    }
    return all(
        excel_cell_kept(seed, doc, sheet, excel_address_from_coordinates(column, row), seed_sheet)
        for column, row in corners
    )


def merge_area(reference: str) -> tuple[int, int, int, int] | None:
    """The first column, first row, last column and last row of one merge reference."""
    first, _, last = reference.replace("$", "").partition(":")
    start = excel_cell_coordinates(first)
    end = excel_cell_coordinates(last or first)
    if min(*start, *end) <= 0:
        return None
    return (
        min(start[0], end[0]), min(start[1], end[1]),
        max(start[0], end[0]), max(start[1], end[1]),
    )


_MERGED_AREAS: weakref.WeakKeyDictionary[
    OpenXmlPackage, dict[str, list[tuple[int, int, int, int]]]
] = weakref.WeakKeyDictionary()
"""Each open workbook's merged areas, by worksheet, read once."""


def merged_areas(doc: OpenXmlPackage, sheet: str) -> list[tuple[int, int, int, int]]:
    """The areas one worksheet merges, leaving out a reference that reads as no range.

    A border rule reads the merges for every edge it visits, so they are
    found in the worksheet once per workbook.
    """
    cached = _MERGED_AREAS.setdefault(doc, {})
    if sheet not in cached:
        cached[sheet] = [
            area
            for merge in descendants(doc.excel_sheet_root(sheet), "mergeCell")
            if (area := merge_area(unqualified_attr(merge, "ref", ""))) is not None
        ]
    return cached[sheet]


def merge_corner(merges: Sequence[tuple[int, int, int, int]], address: str) -> str:
    """The cell that draws what one cell shows: the top-left cell of the merge covering it, else itself.

    The address comes back in capitals, as the worksheet writes it.
    """
    column, row = excel_cell_coordinates(address)
    for first_column, first_row, last_column, last_row in merges:
        if first_column <= column <= last_column and first_row <= row <= last_row:
            return excel_address_from_coordinates(first_column, first_row)
    return address.upper()


def drawn_cells(doc: OpenXmlPackage, sheet: str, cells: Sequence[str]) -> list[str]:
    """The cells that draw the contents of the listed ones, each once.

    A merge shows one cell over its whole area, drawn with the contents and
    the format of its top-left cell; the cells it covers are kept but never
    drawn, and whatever format they carry -- LibreOffice writes the pieces of
    the merged cell's border into them -- shows nothing of how the contents
    look. So a covered cell is read as the merge's top-left cell
    (:func:`merge_corner`).
    """
    merges = merged_areas(doc, sheet)
    return list(dict.fromkeys(merge_corner(merges, address) for address in cells))


def areas_overlap(one: tuple[int, int, int, int], other: tuple[int, int, int, int]) -> bool:
    """Whether two rectangles of cells share at least one cell."""
    return (
        one[0] <= other[2] and other[0] <= one[2]
        and one[1] <= other[3] and other[1] <= one[3]
    )


# ---------------------------------------------------------------------------
# How a cell is painted
# ---------------------------------------------------------------------------

def check_excel_cell_font_name(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which typeface the listed cells' text is set in.

    ``match`` negated is how a task asking for a cell to be taken off the
    workbook's default typeface is stated. A typeface is recognised by its
    English and Chinese names alike, so naming either one of them is enough.
    A font naming no typeface is drawn in the one each application supplies
    (:func:`drawn_font_values`), and has to satisfy the rule in both.
    """
    cells = addresses(rule)
    expected = texts(rule, "expected_fonts")
    wanted = relation(rule, "match", ("equals", "not_equals"), "equals")
    if not cells or not expected or not wanted:
        return False
    def holds(font: ET.Element) -> bool:
        if wanted == "equals":
            return all(
                any(compare_font(actual, value, Compare.EQUALS) for value in expected)
                for actual in drawn_font_values(doc, font, "name")
            )
        return all(
            compare_font(actual, value, Compare.NOT_EQUALS)
            for actual in drawn_font_values(doc, font, "name")
            for value in expected
        )

    return every_font_holds(doc, rule, cells, holds, negated=wanted == "not_equals")


def check_excel_cell_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how large the listed cells' text is set, in points.

    A font stating no size is drawn at the one each application supplies
    (:func:`drawn_font_values`), and has to satisfy the rule at both.
    """
    cells = addresses(rule)
    expected = rule.number("expected_size")
    compare_kind = comparison_if_allowed(rule, "size_comparison", NUMBER_COMPARISONS)
    if not cells or expected is None or expected <= 0 or compare_kind is None:
        return False
    return every_font_holds(
        doc,
        rule,
        cells,
        lambda font: all(
            (actual := finite_float_text(size)) is not None
            and compare_number(actual, expected, compare_kind, POINT_TOLERANCE)
            for size in drawn_font_values(doc, font, "sz")
        ),
        negated=compare_kind == Compare.NOT_EQUALS,
    )


UNSTATED_FONT_VALUES = {"name": "Cambria", "sz": "11"}
"""The typeface and size LibreOffice draws a cell font in where the font
states none.

LibreOffice builds every font of a workbook it opens on one fixed model, an
11-point Cambria, and lets the font's own children override it, so a font
missing ``name`` or ``sz`` keeps the model's, whatever the workbook's
default font is; it writes them out when it saves the workbook."""


def drawn_font_values(doc: OpenXmlPackage, font: ET.Element, name: str) -> list[str]:
    """The values one font's ``name`` or ``sz`` is drawn with, in Excel and in LibreOffice.

    A font stating the property is drawn with it in both. One leaving it
    out -- openpyxl writes ``Font(bold=True)`` as a font holding nothing but
    ``<b/>`` -- takes it from the workbook's default font in Excel
    (:func:`~.excel_dom.excel_default_font`) and from its fixed model in
    LibreOffice (:data:`UNSTATED_FONT_VALUES`). Where the two differ the
    cell looks different in each, so a rule has to hold for both values.
    """
    stated = font_property(font, name)
    if stated:
        return [stated]
    default = excel_default_font(doc)
    inherited = font_property(default, name) if default is not None else ""
    return list(dict.fromkeys(value for value in (inherited, UNSTATED_FONT_VALUES[name]) if value))


def check_excel_cell_font_bold(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed cells' text is set in bold."""
    cells = addresses(rule)
    wanted = rule.boolean("expected_bold", default=True)
    if not cells or wanted is None:
        return False
    return every_font_holds(
        doc, rule, cells, lambda font: font_flag(font, "b") == wanted, negated=not wanted
    )


FONT_STYLE_ELEMENTS = {
    "italic": "i",
    "underline": "u",
    "strikethrough": "strike",
}
"""The font child each toggle a task names is stored as."""

UNDERLINE_KINDS = ("single", "double", "singleAccounting", "doubleAccounting")
"""The lines an underline can be drawn with, as ``u@val`` spells them."""

FONT_VERTICAL_ALIGNMENTS = ("superscript", "subscript", "baseline")
"""Where a run sits against the baseline, as ``vertAlign@val`` spells it.

Named apart from :data:`VERTICAL_ALIGNMENTS`, which is where a cell's contents
sit inside the cell: the two are different properties in different parts.
"""


def check_excel_cell_font_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed cells turn one font toggle on.

    Italic, underline and strikethrough are stored the same way bold is, as a
    child element whose presence turns the property on, so one rule decides
    all three rather than three rules differing only in an element name.
    """
    cells = addresses(rule)
    element_name = FONT_STYLE_ELEMENTS.get(text_value(rule, "style"))
    wanted = rule.boolean("expected_present", default=True)
    if not cells or element_name is None or wanted is None:
        return False
    return every_font_holds(
        doc,
        rule,
        cells,
        lambda font: font_flag(font, element_name) == wanted,
        negated=not wanted,
    )


def check_excel_cell_font_underline_kind(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which line the listed cells are underlined with.

    An underline element that states no ``val`` is a single line, which is how
    the format spells the underline a task asks for without qualifying it.
    """
    cells = addresses(rule)
    expected = text_value(rule, "expected_kind")
    if not cells or expected not in UNDERLINE_KINDS:
        return False
    return every_font_holds(
        doc,
        rule,
        cells,
        lambda font: (element := first_child(font, "u")) is not None
        and (unqualified_attr(element, "val", "") or "single") == expected,
    )


def check_excel_cell_font_vertical_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether the listed cells are set as superscript or subscript.

    A cell that states no vertical alignment sits on the baseline, so asking
    for ``baseline`` is answered by the element being absent as much as by it
    being there and saying so. Reading the cell has to succeed either way
    (:func:`drawn_font_vertical_alignment`), which is why a cell with no font
    at all -- one of a worksheet that is not there -- fails rather than
    counting as baseline, and so does a raised or lowered cell that is not
    typed text, which LibreOffice draws on the baseline. Asking for
    ``baseline`` is a negation, judged as :func:`every_font_holds` judges one.
    """
    cells = addresses(rule)
    expected = text_value(rule, "expected_alignment")
    if not cells or expected not in FONT_VERTICAL_ALIGNMENTS:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            drawn_font_vertical_alignment(doc, sheet, address) == expected
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=expected == "baseline",
        kept=named(cells),
    )


def drawn_font_vertical_alignment(doc: OpenXmlPackage, sheet: str, address: str) -> str | None:
    """Where one cell's text sits against the baseline, or None when that cannot be read.

    A cell drawn in no font cannot be read. Every font a cell is drawn in
    (:func:`~.excel_dom.excel_cell_fonts`) has to sit alike, or the cell
    has no one alignment. A raised or lowered font is drawn so by Excel
    whatever the cell holds, but by LibreOffice only on text typed into the
    cell: a number, a date, a logical value or anything a formula computes
    it draws on the baseline at full size, and it saves the cell without
    the setting, so on such a cell the setting is read neither way.
    """
    fonts = excel_cell_fonts(doc, sheet, address)
    stated = {unqualified_attr(first_child(font, "vertAlign"), "val", "baseline") for font in fonts}
    if len(stated) != 1:
        return None
    (alignment,) = stated
    typed_text = cell_type(doc, sheet, address) in ("s", "inlineStr", "str") and not doc.excel_formula_text(
        sheet, address
    )
    return alignment if alignment == "baseline" or typed_text else None


def check_excel_cell_border_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which line the listed cells are bordered with.

    ``all`` asks about every edge, as in ``excel_cell_border``: one double
    edge out of four does not answer a task asking for the cell to be boxed
    in double lines. An edge is read the way :func:`edge_lines` reads
    it, as the line either cell sharing it draws there, the wider of two,
    and of two of one width the line of the cell to the right or below, as
    LibreOffice draws it; the edge of a merged cell is the merge's, and
    every piece of it has to be drawn in the style, as Excel and as
    LibreOffice draw it. The diagonal is the cell's
    own, and is drawn only in the directions its ``diagonalUp`` and
    ``diagonalDown`` flags turn on, so a diagonal line with neither flag is
    not there to have a style (as :func:`check_excel_cell_diagonal_border`
    reads it).
    """
    cells = addresses(rule)
    side = excel_border_side_name(text_value(rule, "border_side"))
    expected = text_value(rule, "expected_style")
    if not cells or side not in BORDER_STYLED_SIDES or not expected:
        return False
    return any(
        all(
            (border := excel_cell_border_element(doc, sheet, address)) is not None
            and all(
                all(
                    unqualified_attr(line, "style", "") == expected
                    for line in edge_lines(doc, sheet, address, name)
                )
                if name in EDGE_NEIGHBOURS
                else unqualified_attr(first_child(border, name), "style", "") == expected
                and any(
                    is_set(unqualified_attr(border, flag, ""))
                    for flag in ("diagonalUp", "diagonalDown")
                )
                for name in excel_border_named_sides(side)
            )
            for address in cells
        )
        for sheet in sheets(doc, rule)
    )


EDGE_LINE_WEIGHTS = {
    "hair": 0,
    "thin": 1, "dotted": 1, "dashed": 1, "dashDot": 1, "dashDotDot": 1,
    "medium": 2, "mediumDashed": 2, "mediumDashDot": 2, "mediumDashDotDot": 2, "slantDashDot": 2,
    "double": 3,
    "thick": 4,
}
"""How wide each border style is drawn, in the order LibreOffice ranks the
widths it gives them on import. Where two cells state different lines on the
edge they share, the wider one is drawn."""


def edge_line(doc: OpenXmlPackage, sheet: str, address: str, edge: str) -> ET.Element | None:
    """The border side drawing the line along one edge of a cell, its own or its neighbour's; None when none is settled.

    Every reading of every piece of the edge (:func:`edge_lines`) has to
    draw a line, and the same one, in one style and one colour; an edge
    drawn along part of its length, or drawn differently by Excel and
    LibreOffice, has no one line to read.
    """
    lines = edge_lines(doc, sheet, address, edge)
    first = lines[0] if lines else None
    if first is None or any(line is None or line_key(line) != line_key(first) for line in lines):
        return None
    return first


def line_key(side: ET.Element) -> tuple[object, ...]:
    """What one drawn border side looks like: its style and its colour as written."""
    return unqualified_attr(side, "style", ""), canonical_markup(first_child(side, "color"))


def check_excel_cell_diagonal_border(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that the listed cells are split by a diagonal line.

    A diagonal is stored as one child holding the line and two flags saying
    which corners it runs between, so a cell can carry the flag without the
    line ever being drawn. Both are required: the flag, and a line whose
    style is not ``none`` (:func:`~.excel_dom.excel_border_line_drawn`).
    """
    cells = addresses(rule)
    direction = text_value(rule, "direction")
    flags = {
        "up": ("diagonalUp",),
        "down": ("diagonalDown",),
        "both": ("diagonalUp", "diagonalDown"),
    }.get(direction)
    if not cells or flags is None:
        return False
    return any(
        all(
            (border := excel_cell_border_element(doc, sheet, address)) is not None
            and excel_border_line_drawn(first_child(border, "diagonal"))
            and all(is_set(unqualified_attr(border, flag, "")) for flag in flags)
            for address in cells
        )
        for sheet in sheets(doc, rule)
    )


def every_font_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    cells: Sequence[str],
    holds: Callable[[ET.Element], bool],
    negated: bool = False,
) -> bool:
    """Whether every font each listed cell is drawn in holds, on the selected worksheets.

    A rich-text cell is drawn run by run, and a run stating its own
    properties overrides the cell's style for its text, so a cell's text is
    bold only when every run of it is drawn bold
    (:func:`~.excel_dom.excel_cell_fonts`). A cell a merge covers shows the
    merged cell's text, drawn in its top-left cell's fonts
    (:func:`drawn_cells`). A cell with no font at all, one of a worksheet
    that is not there or whose format names none, is a reading the rule
    cannot complete rather than a value it can compare, so it satisfies
    neither a rule nor its negation. A ``negated`` rule is judged on
    every selected worksheet (:func:`~.excel_dom.on_selected_sheets`), and
    given the seed every listed cell has to keep the value it held there: a
    font taken off text that is gone has not been taken off it.
    """
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            bool(fonts := excel_cell_fonts(doc, sheet, address)) and all(map(holds, fonts))
            for address in drawn_cells(doc, sheet, cells)
        ),
        negated=negated,
        kept=named(cells),
    )


def font_property(font: ET.Element, name: str) -> str:
    """One value a font states, or "" when it states none."""
    return unqualified_attr(first_child(font, name), "val", "")


def font_flag(font: ET.Element, name: str) -> bool:
    """Whether a font turns one property on.

    The element being there turns the property on, and its ``val`` is only
    needed to turn it back off again, which is how the format states a
    property a cell style would otherwise have inherited. An underline turned
    off says so with ``val="none"``, which draws no line.
    """
    element = first_child(font, name)
    value = unqualified_attr(element, "val", "1")
    return element is not None and not is_off(value) and not (name == "u" and value == "none")


def is_off(value: object) -> bool:
    """Whether one boolean attribute is cleared."""
    return str(value or "").strip().lower() in ("0", "false")


EXCEL_CELL_BORDER_SIDES = (*BORDER_EDGE_SIDES, "all", "outline")
"""The sides ``excel_cell_border`` asks about: one edge, ``all`` for every
edge of every cell, and ``outline`` for a line around the outside of each
named range."""


def check_excel_cell_border(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed cells are drawn with a border.

    A side is bordered when a line is drawn along it, from the cell's own
    format or from the neighbour sharing that edge, and the side of a merged
    cell is the merge's (:func:`edge_drawn`). ``all`` is Excel's All
    Borders: every one of the four edges of every cell drawn, or, negated,
    none of them (:func:`cell_border_side`). ``outline`` asks for a box:
    every edge around the outside of each named range drawn, or, negated,
    none of them. Taking a border off keeps what it bordered, so given the
    seed the negation also needs every named cell -- for ``outline``, every
    cell along each range's rim -- to hold its seed value
    (:func:`~.excel_dom.seed_cells_kept`).
    """
    side = excel_border_side_name(text_value(rule, "border_side"))
    wanted = rule.boolean("expected_present", default=True)
    if side == "outline":
        return wanted is not None and range_outlined(doc, rule, wanted)
    cells = addresses(rule)
    if not cells or side not in EXCEL_CELL_BORDER_SIDES or wanted is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: all(
            cell_border_side(doc, sheet, address, side, wanted)
            for address in cells
        ),
        negated=not wanted,
        kept=named(cells),
    )


def range_outlined(doc: OpenXmlPackage, rule: RuleDefinition, wanted: bool) -> bool:
    """Whether each named range is boxed in, or with ``wanted`` false, not at all.

    Each range is outlined on its own, so ``B2:C3|E2`` asks for two boxes
    rather than one around both (:func:`outline_edges`).
    """
    blocks = [outline_edges(part) for part in texts(rule, "addresses")]
    if not blocks or not all(blocks):
        return False

    def holds(sheet: str) -> bool:
        return all(
            edge_drawn(doc, sheet, address, edge) is wanted
            for block in blocks
            for address, edge in block
        )

    rims = list(dict.fromkeys(address for block in blocks for address, _ in block))
    return on_selected_sheets(doc, rule, holds, negated=not wanted, kept=named(rims))


def named(cells: Sequence[str]) -> Callable[[OpenXmlPackage, str], Sequence[str]]:
    """The cells a negation names, the same cells on the seed's worksheet (:func:`~.excel_dom.seed_cells_kept`)."""
    return lambda seed, seed_sheet: cells


# ---------------------------------------------------------------------------
# Where a cell links to
# ---------------------------------------------------------------------------


def check_excel_cell_hyperlink_location(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check where the hyperlink on each listed cell goes inside the workbook.

    The link is a worksheet hyperlink over the cell or a ``HYPERLINK``
    formula in it (:func:`formula_hyperlink_location`), the two a cell's
    link is made with, as ``excel_cell_hyperlink_display`` reads them. The
    place is compared as a reference, so its anchoring, sheet quoting and a
    leading ``=`` do not matter but the cell does: a link to ``A10`` does not
    go to ``A1``. A stated place naming only a worksheet asks for the link to
    go somewhere on that sheet. A place naming no sheet is on the link's own
    (:func:`place_on_sheet`).
    """
    expected = texts(rule, "expected_locations")
    return bool(expected) and every_linked_cell_holds(
        doc,
        rule,
        lambda sheet, address: any(
            location_matches(place_on_sheet(location, sheet), value, doc.excel_sheet_names())
            for location in (
                *(
                    hyperlink_location(doc, sheet, link)
                    for link in cell_hyperlinks(doc, sheet, address)
                ),
                formula_hyperlink_location(doc, sheet, address),
            )
            for value in expected
        ),
    )


def place_on_sheet(location: str, sheet: str) -> str:
    """A link's place with the worksheet it is on spelled out.

    A cell or a range written without a sheet -- ``location="B30"``, or the
    ``#B30`` a relationship or a ``HYPERLINK`` formula carries -- is on the
    worksheet holding the link, which is where Excel and LibreOffice jump.
    A defined name is not on any one sheet and is left as it is.
    """
    if "!" in location or not CELL_OR_RANGE.fullmatch(excel_ref_key(location)):
        return location
    return "'" + sheet.replace("'", "''") + "'!" + location


def check_excel_cell_hyperlink_display(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check what the hyperlink on each listed cell shows in place of its target.

    What a linked cell shows is its own value: Excel and LibreOffice draw the
    cell's text, and a hyperlink's ``display`` attribute is a copy Excel keeps
    of it that neither application draws. So the cell has to carry a link --
    a worksheet hyperlink over it or a ``HYPERLINK`` formula in it -- and hold
    one of the stated texts. The value a formula shows is its cached result,
    which is why the rule is judged on a recalculated copy.
    """
    expected = texts(rule, "expected_texts")
    return bool(expected) and every_linked_cell_holds(
        doc,
        rule,
        lambda sheet, address: (
            bool(cell_hyperlinks(doc, sheet, address))
            or any(
                call.name == "HYPERLINK" and call.depth == 0
                for call in excel_formula_calls(doc.excel_formula_text(sheet, address))
            )
        )
        and texts_match(excel_cell_text(doc, sheet, address), expected, "contains"),
    )


def every_linked_cell_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[str, str], bool],
) -> bool:
    """Whether, on one selected worksheet, every listed cell's link holds."""
    cells = addresses(rule)
    return bool(cells) and any(
        all(holds(sheet, address) for address in cells) for sheet in sheets(doc, rule)
    )


def hyperlink_location(doc: OpenXmlPackage, sheet: str, link: ET.Element) -> str:
    """The place inside the workbook one hyperlink goes to, or "" for none.

    Excel states the place as ``location``. ``openpyxl`` given ``"#Sheet!A1"``
    writes it instead as the link's relationship target with the ``#`` in
    front, which is the same jump; the ``#`` marks it as a place in this file.
    A link whose relationship opens a file goes inside this workbook only
    when that file is this workbook (:func:`link_opens_this_workbook`), as
    LibreOffice saves every in-workbook link it did not read as a bare
    ``location``; the ``location`` beside such a target is percent-encoded.
    """
    location = unqualified_attr(link, "location", "")
    path = doc.excel_sheet_path(sheet)
    relationship = doc.rels(path).get(ns_attr(link, REL_NS, "id", ""), {}) if path else {}
    target = relationship.get("target", "")
    if not relationship:
        return location
    if target.startswith("#"):
        return target[1:]
    return unquote(location) if location and link_opens_this_workbook(doc, target) else ""


def link_opens_this_workbook(doc: OpenXmlPackage, target: str) -> bool:
    """Whether a hyperlink's relationship target is the file of the workbook holding it.

    LibreOffice saves a link to a place in its own workbook as a link to the
    workbook's file, its name relative to the folder the file is saved in,
    with the place as the link's ``location``; clicking it jumps inside the
    open workbook. The file is told by its name, percent-encoding undone,
    since the folder the submission is scored in is not the one it was saved
    in. A package read from bytes has no file name and opens no such link.
    """
    own = os.path.basename(doc.filename)
    if not own or not target:
        return False
    parts = urlsplit(target)
    if len(parts.scheme) > 1 and parts.scheme.lower() != "file":
        return False
    return posixpath.basename(unquote(parts.path).replace("\\", "/")) == own


FORMULA_TEXT_LITERAL = re.compile(r'"((?:[^"]|"")*)"')
"""One text literal of a formula, a quotation mark inside it written twice."""

DOTTED_PLACE = re.compile(
    r"\$?('(?:[^']|'')+'|[^'.!]+)\.(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)"
)
"""A place in LibreOffice's own spelling, ``Sheet2.A1``, the sheet and the cell
parted by a dot."""


def formula_hyperlink_location(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """The place inside the workbook a cell's ``HYPERLINK`` formula goes to, or "" for none.

    The formula producing the cell's value has to be the call, and its first
    argument is the link: a text starting with ``#`` is a place in this
    workbook, the rest of it read as a hyperlink's ``location`` is. Only a
    text written into the formula is read; a link computed from other cells
    is not one the rule can read. LibreOffice follows a place in its own
    spelling as well, ``#Sheet2.A1``, which is read as ``Sheet2!A1``.
    """
    for call in excel_formula_calls(doc.excel_formula_text(sheet, address)):
        if call.name != "HYPERLINK" or call.depth != 0 or not call.arguments:
            continue
        literal = FORMULA_TEXT_LITERAL.fullmatch(call.arguments[0])
        target = literal.group(1).replace('""', '"') if literal else ""
        if not target.startswith("#"):
            return ""
        place = target[1:].strip()
        dotted = DOTTED_PLACE.fullmatch(place) if "!" not in place else None
        return f"{dotted.group(1)}!{dotted.group(2)}" if dotted else place
    return ""


CELL_OR_RANGE = re.compile(r"[A-Z]{1,3}[0-9]+(?::[A-Z]{1,3}[0-9]+)?")
"""A cell or a range in a reference key, with no sheet in front of it."""


def location_matches(location: str, expected: str, sheet_names: Iterable[str] = ()) -> bool:
    """Whether a hyperlink's place is the one a task stated.

    A stated reference has to be the same cell or range
    (:func:`~.excel_dom.excel_references_match`). A stated name that is not a
    cell or a range is either a defined name the link names directly or a
    worksheet the link goes somewhere on. A sheet followed by a bare ``!``
    names that worksheet alone, whatever its name looks like, and so does the
    name of one of ``sheet_names`` spelled like a cell (``Q1``, ``FY24``),
    which is read as the sheet before it is read as a cell.
    """
    if not location:
        return False
    wanted = excel_ref_key(expected)
    sheet_only = wanted.endswith("!") or wanted in {excel_ref_key(name) for name in sheet_names}
    if not sheet_only and excel_references_match(location, expected):
        return True
    if wanted.endswith("!"):
        wanted = wanted[:-1]
    return (
        bool(wanted)
        and "!" not in wanted
        and (sheet_only or not CELL_OR_RANGE.fullmatch(wanted))
        and excel_ref_key(excel_reference_sheet(location)) == wanted
    )


# ---------------------------------------------------------------------------
# How the rows and columns around a cell are laid out
# ---------------------------------------------------------------------------

COLUMN_WIDTH_TOLERANCE = 0.1
"""How far apart, in characters, two column widths may be and still be the
width a task asked for.

LibreOffice sets a width in centimetres or inches, to two decimals, and the
character width it then stores moves in steps of a twentieth of a character
for a hundredth of a centimetre and nearly a seventh for a hundredth of an
inch, so a whole number of characters is generally between two widths it can
store. A tenth of a character covers half of the coarser step, and is still
under the pixel a narrower or wider column is drawn by.
"""


def column_widths_agree(actual: float, expected: float, compare_kind: Compare) -> bool:
    """Compare a stored column width with a stated one to within
    :data:`COLUMN_WIDTH_TOLERANCE`.

    Equality and inequality allow the tolerance either way, and an inclusive
    bound lets a width fall short of it by the tolerance, since a width that
    meets the bound may be stored as the nearest width LibreOffice can set; a
    strict bound has to be passed by more than the tolerance, since a width
    within it of the bound is the bound's width (:func:`compare_number`).
    """
    if compare_kind == Compare.GREATER_OR_EQUAL:
        return actual >= expected - COLUMN_WIDTH_TOLERANCE
    if compare_kind == Compare.LESS_OR_EQUAL:
        return actual <= expected + COLUMN_WIDTH_TOLERANCE
    return compare_number(actual, expected, compare_kind, COLUMN_WIDTH_TOLERANCE)


def check_excel_column_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how wide the listed columns are stored as.

    A width is the number of characters of the workbook's standard font that
    fit in the column, counting the padding either side, which is about 0.625
    more than the number Excel's own column-width box shows. A column the
    worksheet says nothing about is left at the sheet default and has no width
    of its own to compare. Widths are compared as :func:`column_widths_agree`
    says.
    """
    wanted = column_numbers(rule, "columns")
    expected = rule.number("expected_width")
    compare_kind = comparison_if_allowed(rule, "width_comparison", NUMBER_COMPARISONS)
    if not wanted or expected is None or expected < 0 or compare_kind is None:
        return False

    negated = compare_kind == Compare.NOT_EQUALS

    def holds(sheet: str) -> bool | None:
        root = doc.excel_sheet_root(sheet)
        widths = [column_width(root, column) for column in wanted]
        if negated and all(width is None for width in widths):
            return None
        return all(
            width is not None
            and column_widths_agree(width, expected, compare_kind)
            for width in widths
        )

    return on_selected_sheets(doc, rule, holds, negated=negated)


def check_excel_any_column_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether some column of the worksheet is stored at a width.

    This is the rule for a task that asks for a column to be widened without
    saying which one, so one column meeting the comparison satisfies it. Only
    a column element that governs some column (:func:`governing_column_elements`)
    gives a column its width.
    """
    expected = rule.number("expected_width")
    compare_kind = comparison_if_allowed(rule, "width_comparison", NUMBER_COMPARISONS)
    if expected is None or expected < 0 or compare_kind is None:
        return False
    return any(
        (width := finite_float_text(unqualified_attr(element, "width", ""))) is not None
        and column_widths_agree(width, expected, compare_kind)
        for sheet in sheets(doc, rule)
        for element in governing_column_elements(doc.excel_sheet_root(sheet))
    )


def column_width(root: ET.Element | None, column: int) -> float | None:
    """The width one column is stored at, or None when it has none of its own."""
    element = column_element(root, column)
    return finite_float_text(unqualified_attr(element, "width", ""))


def check_excel_columns_hidden(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed columns are hidden.

    Unhiding a column keeps what it holds: a column deleted is not hidden
    any more, and the one after it moves into its place shown. So given the
    seed, unhiding also needs every cell the seed holds a value in down
    those columns to hold it still (:func:`cells_along`).
    """
    wanted = column_numbers(rule, "columns")
    expected = rule.boolean("expected_hidden", default=True)
    if not wanted or expected is None:
        return False

    def holds(sheet: str) -> bool | None:
        root = doc.excel_sheet_root(sheet)
        if root is None:
            return None
        return all(
            is_set(unqualified_attr(column_element(root, column), "hidden", "")) == expected
            for column in wanted
        )

    return on_selected_sheets(doc, rule, holds, negated=not expected, kept=cells_along(columns=wanted))


def cells_along(
    rows: Sequence[int] = (),
    columns: Sequence[int] = (),
) -> Callable[[OpenXmlPackage, str], list[str]]:
    """The cells holding a value, or a formula, that a worksheet writes in the named rows or columns.

    These are the content a negation about how rows or columns are drawn
    is about, named on the seed's worksheet (:func:`~.excel_dom.seed_cells_kept`).
    """
    row_set, column_set = set(rows), set(columns)

    def found(package: OpenXmlPackage, sheet: str) -> list[str]:
        return [
            address
            for address in package.excel_cell_index(sheet)
            for column, row in [excel_cell_coordinates(address)]
            if (row in row_set or column in column_set)
            and (package.excel_cell_raw_text(sheet, address) or package.excel_formula_text(sheet, address))
        ]

    return found


ROW_PIXEL_POINTS = 0.75
"""The height of one screen pixel at 96 dpi, in points.

A row is drawn a whole number of pixels tall, so two heights less than a
pixel apart draw the same row, and an application may store a height it was
given as the whole-pixel height it draws: LibreOffice writes 28 points back
as 27.75. Heights are therefore compared to within a pixel.
"""


def row_heights_agree(actual: float, expected: float, compare_kind: Compare) -> bool:
    """Compare a stored row height with a stated one to within one pixel.

    Equality and inequality allow anything under a pixel either way. An
    inclusive bound lets a height fall short of it by under a pixel, since a
    height meeting the bound may be stored as the pixel height it draws; a
    strict bound is left strict, because a height one pixel off the stated
    one draws the row the bound excludes.
    """
    if compare_kind in (Compare.EQUALS, Compare.NOT_EQUALS):
        close = abs(actual - expected) < ROW_PIXEL_POINTS
        return close if compare_kind == Compare.EQUALS else not close
    if compare_kind == Compare.GREATER_OR_EQUAL:
        return actual > expected - ROW_PIXEL_POINTS
    if compare_kind == Compare.LESS_OR_EQUAL:
        return actual < expected + ROW_PIXEL_POINTS
    return compare_number(actual, expected, compare_kind, 0.0)


def check_excel_row_height(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how tall the listed rows are stored as, in points.

    A row the worksheet gives no height of its own is left at the sheet
    default and has no height to compare. Heights are compared to within a
    pixel, as :func:`row_heights_agree` says.
    """
    wanted = row_numbers(rule, "rows")
    expected = rule.number("expected_height")
    compare_kind = comparison_if_allowed(rule, "height_comparison", NUMBER_COMPARISONS)
    if not wanted or expected is None or expected < 0 or compare_kind is None:
        return False
    negated = compare_kind == Compare.NOT_EQUALS

    def holds(sheet: str) -> bool | None:
        root = doc.excel_sheet_root(sheet)
        heights = [row_height(root, row) for row in wanted]
        if negated and all(height is None for height in heights):
            return None
        return all(
            height is not None
            and row_heights_agree(height, expected, compare_kind)
            for height in heights
        )

    return on_selected_sheets(doc, rule, holds, negated=negated)


def check_excel_row_height_ratio(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one row's height as a multiple of another row's height.

    This is the rule for a task that asks for a title row to be made half
    again as tall as the rows beneath it without naming a height.

    Each row is read at the height it is drawn at (:func:`drawn_row_height`),
    so rows left at the sheet default are as tall as that default. Each row
    may be stored at the whole-pixel height it draws, up to a pixel off the
    height meant, and the source row's pixel is multiplied by the factor, so
    the product is allowed a pixel times the larger of the factor and one.
    """
    source = rule.integer("source_row", minimum=1)
    target = rule.integer("target_row", minimum=1)
    factor = rule.number("factor")
    if source is None or target is None or factor is None or factor <= 0:
        return False
    for sheet in sheets(doc, rule):
        root = doc.excel_sheet_root(sheet)
        source_height = drawn_row_height(root, source)
        target_height = drawn_row_height(root, target)
        if abs(source_height * factor - target_height) < ROW_PIXEL_POINTS * max(factor, 1.0):
            return True
    return False


def check_excel_rows_hidden(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the listed rows are hidden.

    A worksheet can hide every row at once by defaulting them to no height,
    which reaches only the rows it has no element for: a row it lists is
    shown unless that row says it is hidden. As with columns
    (:func:`check_excel_columns_hidden`), unhiding rows given the seed also
    needs every cell the seed holds a value in along them to hold it still.
    """
    wanted = row_numbers(rule, "rows")
    expected = rule.boolean("expected_hidden", default=True)
    if not wanted or expected is None:
        return False

    def holds(sheet: str) -> bool | None:
        root = doc.excel_sheet_root(sheet)
        if root is None:
            return None
        default = is_set(
            unqualified_attr(first_descendant(root, "sheetFormatPr"), "zeroHeight", "")
        )
        return all(row_is_hidden(root, row, default) == expected for row in wanted)

    return on_selected_sheets(doc, rule, holds, negated=not expected, kept=cells_along(rows=wanted))


def check_excel_rows_custom_height(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether the listed rows were given a height of their own.

    This is the rule for a task that asks for a row height to be set without
    saying what it should be, such as one asking for rows to be made tall
    enough for wrapped text. A row has a height of its own as
    :func:`row_has_own_height` says, read beside the seed, the file the
    submission started from, on its own worksheet
    (:func:`~.excel_dom.seed_sheet_name`) when there is one. Putting rows
    back at the default height keeps what they hold, so given the seed the
    negation also needs every cell the seed holds a value in along them to
    hold it still, as unhiding them does (:func:`check_excel_rows_hidden`).
    """
    wanted = row_numbers(rule, "rows")
    expected = rule.boolean("expected_custom", default=True)
    if not wanted or expected is None:
        return False
    seed = context.seed_document() if context is not None else None

    def holds(sheet: str) -> bool | None:
        root = doc.excel_sheet_root(sheet)
        if root is None:
            return None
        seed_root = seed.excel_sheet_root(seed_sheet_name(seed, rule, sheet)) if seed is not None else None
        return all(row_has_own_height(root, row, seed_root) == expected for row in wanted)

    return on_selected_sheets(doc, rule, holds, negated=not expected, kept=cells_along(rows=wanted))


def row_has_own_height(root: ET.Element | None, row: int, seed_root: ET.Element | None = None) -> bool:
    """Whether one row is marked as holding a height of its own, other than the sheet default.

    ``customHeight`` marks a height set by hand rather than fitted to the
    row's text, but LibreOffice also writes it, at the default height, on a
    row it leaves alone, such as one whose only text is a wrapped merged
    cell. A marked row stored within a pixel of the worksheet's default row
    height, or stating no height and so drawn at it, is therefore still at
    the sheet default. That holds only while the default is the one the
    font gives: a default the worksheet marks as set by hand, as "Standard
    Height" or ``set_default_row`` sets it, is itself a height given to the
    rows. A worksheet stating no default leaves the mark to decide.

    The mark is also written where nobody set a height: LibreOffice stores
    the height it fitted a row to with ``customHeight="false"``, and
    openpyxl, loading and saving such a file, marks every row stating a
    height as custom. So, given the seed's worksheet (``seed_root``), a row
    the seed stored within a pixel of the same height without the mark
    keeps the fitted height it had, and was given none of its own.
    """
    if not is_set(unqualified_attr(worksheet_row(root, row), "customHeight", "")):
        return False
    height = row_height(root, row)
    if height is None:
        return False
    seed_height = row_height(seed_root, row)
    if (
        seed_height is not None
        and not is_set(unqualified_attr(worksheet_row(seed_root, row), "customHeight", ""))
        and row_heights_agree(height, seed_height, Compare.EQUALS)
    ):
        return False
    sheet_format = first_descendant(root, "sheetFormatPr")
    default = finite_float_text(unqualified_attr(sheet_format, "defaultRowHeight", ""))
    return (
        default is None
        or is_set(unqualified_attr(sheet_format, "customHeight", ""))
        or not row_heights_agree(height, default, Compare.EQUALS)
    )


def row_height(root: ET.Element | None, row: int) -> float | None:
    """The height one row is stored at, or None when it has none of its own."""
    return finite_float_text(unqualified_attr(worksheet_row(root, row), "ht", ""))


def drawn_row_height(root: ET.Element | None, row: int) -> float:
    """The height one row is drawn at: its own, or the worksheet's default row height."""
    height = row_height(root, row)
    return excel_default_row_height(root) if height is None else height


def row_is_hidden(root: ET.Element | None, row: int, default: bool) -> bool:
    """Whether one row is hidden, given how the worksheet defaults the rows it does not list."""
    element = worksheet_row(root, row)
    if element is None:
        return default
    return is_set(unqualified_attr(element, "hidden", ""))


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_cell_text", check_excel_cell_text, recalculated=True),
    RuleSpec("excel_cell_text_exact", check_excel_cell_text_exact, recalculated=True),
    RuleSpec("excel_cell_number", check_excel_cell_number, recalculated=True),
    RuleSpec("excel_cell_date", check_excel_cell_date, recalculated=True),
    RuleSpec("excel_cell_not_empty", check_excel_cell_not_empty, recalculated=True),
    *(
        RuleSpec(
            f"excel_answer_{kind}",
            check_excel_answer,
            adapter=RuleAdapter.RULE_RECALCULATED,
            bound_arguments=(kind,),
            recalculated=True,
        )
        for kind in ANSWER_KINDS
    ),
    RuleSpec("excel_cell_horizontal_alignment", check_excel_cell_horizontal_alignment),
    RuleSpec("excel_cell_vertical_alignment", check_excel_cell_vertical_alignment),
    RuleSpec(
        "excel_sheet_styled_cells_alignment",
        check_excel_sheet_styled_cells_alignment,
    ),
    RuleSpec("excel_cell_text_rotation", check_excel_cell_text_rotation),
    RuleSpec("excel_cell_word_wrap", check_excel_cell_word_wrap),
    RuleSpec("excel_cell_indent", check_excel_cell_indent),
    RuleSpec("excel_cell_shrink_to_fit", check_excel_cell_shrink_to_fit),
    RuleSpec("excel_merged_range", check_excel_merged_range, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("excel_cell_font_name", check_excel_cell_font_name),
    RuleSpec("excel_cell_font_size", check_excel_cell_font_size),
    RuleSpec("excel_cell_font_bold", check_excel_cell_font_bold),
    RuleSpec("excel_cell_font_style", check_excel_cell_font_style),
    RuleSpec("excel_cell_font_underline_kind", check_excel_cell_font_underline_kind),
    RuleSpec(
        "excel_cell_font_vertical_alignment",
        check_excel_cell_font_vertical_alignment,
    ),
    RuleSpec("excel_cell_border", check_excel_cell_border),
    RuleSpec("excel_cell_border_style", check_excel_cell_border_style),
    RuleSpec("excel_cell_diagonal_border", check_excel_cell_diagonal_border),
    RuleSpec("excel_cell_hyperlink_location", check_excel_cell_hyperlink_location),
    RuleSpec(
        "excel_cell_hyperlink_display",
        check_excel_cell_hyperlink_display,
        recalculated=True,
    ),
    RuleSpec("excel_column_width", check_excel_column_width),
    RuleSpec("excel_any_column_width", check_excel_any_column_width),
    RuleSpec("excel_columns_hidden", check_excel_columns_hidden),
    RuleSpec("excel_row_height", check_excel_row_height),
    RuleSpec("excel_row_height_ratio", check_excel_row_height_ratio),
    RuleSpec("excel_rows_hidden", check_excel_rows_hidden),
    RuleSpec("excel_rows_custom_height", check_excel_rows_custom_height, adapter=RuleAdapter.RULE_CONTEXT),
]
