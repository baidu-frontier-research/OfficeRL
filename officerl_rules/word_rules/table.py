#!/usr/bin/env python3
"""Word table rules.

Tables and cells are selected by one-based physical indexes. A rule checks
one structural or formatting property; instructions that describe several
properties use several rules. This keeps the generator-facing contracts
small and prevents unrelated OOXML details from being bundled together.

Cell text formatting is resolved through direct formatting, styles, and
document defaults. Rules without a text selector require every visible run
or nonblank paragraph in the cell to match. Rules with a text selector require
every visible occurrence in the cell, text split across adjacent runs being
one, and every run contributing to it to match.

Borders, fills, widths and merges are read as Word lays the table out, not
as one element spells them: a cell side comes from the nearest of the cell,
the table and the table style that states it, a fill from the ``w:shd``
pattern that paints it, a column width from the cells' ``w:tcW`` and the
table grid, and a merge marker counts only together with the cell it
merges with. Where Word and LibreOffice draw a cell differently -- a
corner two conditional formats of a table style claim, shading stated only
for the table, a cell width its grid contradicts -- the property cannot be
told and every question about it fails.
"""
from __future__ import annotations

import datetime
import math
import re
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import Callable, Iterable, Sequence
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    Compare,
    compare_number,
    descendants,
    finite_float_text,
    first_child,
    local_name,
    ns_attr,
    numbers_close,
    OpenXmlPackage,
    qname,
    TWIPS_PER_CENTIMETER,
    word_decimal_number_value,
    word_signed_twips_measure_value,
    WORDPROCESSINGML_NS,
)
from ..rules_common import (
    TEXT_COLLATIONS,
    stated_choice,
    CENTIMETER_TOLERANCE,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    compare_color,
    compare_font,
    compare_text,
    SeenObject,
    norm_key,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
)
from .word_dom import (
    word_shown_text_pieces,
    word_field_arguments,
    word_field_instruction_matches,
    word_field_name,
    word_shading_colors,
    word_property_on,
    word_text_direction_key,
    word_shown_text_direction,
    compare_word_justification,
    RunPredicate,
    WordCellPosition,
    word_body_block_items,
    word_alignment_key,
    word_border_style_key,
    word_element_display_text,
    word_element_field_code_list,
    word_element_text_run_groups,
    word_guarded_places,
    word_paragraph_drawn_text,
    word_paragraph_justification,
    word_paragraph_cell_position,
    word_effective_elements,
    word_paragraph_numbering_level,
    word_paragraph_numbering_matches,
    word_paragraph_property_sources,
    word_run_font,
    word_run_size,
    word_run_size_from_rpr,
    word_run_toggle,
    word_border_drawn,
    word_element_color,
    word_expected_color,
    word_font_rule_slot,
    word_run_asked_font_slots,
    word_run_drawn_test,
    word_run_uses_font_slot,
    word_sections,
    word_style_chain,
    word_table_conditional_types,
    WORD_TABLE_STYLE_READERS,
    word_table_header_row_count,
    word_table_look,
    word_table_rows,
    word_row_cells,
    word_table_style,
)
from .paragraph import border_width_matches, indent_in_unit


TABLE_BORDER_SIDES = {
    "top": ("top",),
    "bottom": ("bottom",),
    "left": ("left",),
    "right": ("right",),
    "inside_horizontal": ("insideH",),
    "inside_vertical": ("insideV",),
    "outside": ("top", "bottom", "left", "right"),
    "inside": ("insideH", "insideV"),
    "all": ("top", "bottom", "left", "right", "insideH", "insideV"),
}

TABLE_LOOK_OPTIONS = {
    "first_row": ("firstRow", False),
    "last_row": ("lastRow", False),
    "first_column": ("firstColumn", False),
    "last_column": ("lastColumn", False),
    "horizontal_banding": ("noHBand", True),
    "vertical_banding": ("noVBand", True),
}

EQUAL_COLUMN_WIDTH_TOLERANCE_TWIPS = 5.0
"""Word can distribute an indivisible table width across nominally equal
columns, leaving a rounding remainder of a few twips."""
TABLE_COLUMN_WIDTH_TOLERANCE_TWIPS = 2.0
"""The narrow round-trip allowance for a width stored in whole twips."""
EXPECTED_COLUMN_WIDTH_TOLERANCE_TWIPS = 3.0
"""How far a column's width may be from the width a task asks for.

LibreOffice converts some widths through its own units and back, losing a
twip on a save and another on the next one, so a column set to the asked
width drifts by up to two twips over two saves, and one more is the
rounding of the asked centimetres to whole twips."""
TABLE_WIDTH_PERCENT_TOLERANCE = 0.01
"""Half of the 0.02 percentage-point unit stored in w:tblW for pct widths."""

# ---------------------------------------------------------------------------
# Selection and property helpers
# ---------------------------------------------------------------------------


def table_at(doc: OpenXmlPackage, table_index: int) -> ET.Element | None:
    """Return one top-level body table by its one-based physical index.

    The index names the table the seed has there. A table the submission
    puts in front of it -- a copy in 1 pt white type with rows a point high
    and no borders -- would take its index, and formatting the copy would
    answer for the table the task is about while that table is unchanged;
    so where the index no longer settles which table is meant
    (:func:`table_index_outgrows_seed`) none is selected, and every question
    about the table, a negation included, fails.
    """
    tables = doc.word_tables()
    if table_index < 1 or table_index > len(tables):
        return None
    if table_index_outgrows_seed(doc, table_index):
        return None
    return tables[table_index - 1]


def table_index_outgrows_seed(doc: OpenXmlPackage, table_index: int) -> bool:
    """Whether more tables stand for the seed's table at one index than that table alone.

    The table at the index counts, and so does every table that can be the
    seed's table there kept, drawing what it drew (:func:`table_shown_cells`
    with only the runs a reader sees, so 1 pt white filler added to it does
    not make it another; :func:`~..rules_common.objects_outgrow_seed`). The seed's table is
    therefore read where it still holds its index, edited or not; while a
    table the submission put before it, or a second table resembling it --
    a copy, before it or after it -- leaves two standing for it, and which
    one the task means is not settled. So does another of the seed's tables
    moved into the index by a table added in front of it while the seed's
    table is still there. An index past the seed's last table names a table
    the task adds, and is read as it stands, as is any index without a seed.
    """

    def seen(package: OpenXmlPackage) -> list[SeenObject]:
        drawn = word_run_drawn_test(package)
        return [
            SeenObject(int(index == table_index), "table", text=table_shown_cells(package, table, drawn))
            for index, table in enumerate(package.word_tables(), start=1)
        ]

    return objects_outgrow_seed(doc, seen, closest=False)


def table_shown_cells(
    doc: OpenXmlPackage,
    table: ET.Element,
    drawn: Callable[[ET.Element, ET.Element | None], bool] | None = None,
) -> str:
    """What a table shows, cell by cell and row by row, to tell whether it is a table of the seed kept.

    Each cell is its shown text (:func:`shown_table_text`), the cells of a
    row separated by ``|`` and the rows by ``/``, so a table of empty cells
    still has the shape it is recognised by. With ``drawn``
    (:func:`~.word_dom.word_run_drawn_test`) only the runs a reader sees are
    read: 1 pt white text added to a cell changes nothing the table draws.
    """
    return "/".join("|".join(shown_table_text(doc, item.cell, drawn) for item in row) for row in table_grid(table))


def tables_selected(
    doc: OpenXmlPackage,
    params: dict[str, object],
) -> list[ET.Element]:
    """Return one indexed table, or every table when no index is supplied."""
    if "table_index" not in params:
        return doc.word_tables()
    table = table_at(doc, params["table_index"])
    return [] if table is None else [table]


def table_rows(table: ET.Element | None) -> list[ET.Element]:
    """The physical rows of one table as Word shows them (:func:`word_table_rows`).

    Rows wrapped in a content control or custom XML count, and a row whose
    deletion is tracked does not.
    """
    return word_table_rows(table)


def row_cells(row: ET.Element | None) -> list[ET.Element]:
    """The physical cells of one row, those wrapped in a content control included (:func:`word_row_cells`)."""
    return word_row_cells(row)


def length_twips(value: str | None) -> float | None:
    """A ``w:w``, ``w:val`` or ``w:gridCol`` length in twips, or ``None`` when unreadable.

    ISO/IEC 29500 lets a table width, indent, margin, grid column or row
    height be written as whole twips or as a universal measure (``3cm``,
    ``12pt``); Word and LibreOffice read both.
    """
    measure = word_signed_twips_measure_value(value)
    return None if measure is None else float(measure)


def cell_at(
    doc: OpenXmlPackage,
    table_index: int,
    row_index: int,
    column_index: int,
) -> ET.Element | None:
    """Return one physical table cell by one-based indexes."""
    table = table_at(doc, table_index)
    rows = table_rows(table)
    if row_index < 1 or row_index > len(rows):
        return None
    cells = row_cells(rows[row_index - 1])
    if column_index < 1 or column_index > len(cells):
        return None
    return cells[column_index - 1]


def selected_cell(doc: OpenXmlPackage, rule: RuleDefinition) -> ET.Element | None:
    """Return the cell selected by the standard table-cell parameters."""
    return cell_at(
        doc,
        rule.params["table_index"],
        rule.params["row_index"],
        rule.params["column_index"],
    )


def cell_paragraphs(cell: ET.Element | None) -> list[ET.Element]:
    """The paragraphs a cell's own formatting reaches.

    Those are the cell's paragraphs, a nested table's included, read once
    from the markup Word shows (:func:`word_effective_elements`). A text box
    anchored in the cell is a drawing of its own, formatted apart from the
    cell, so its paragraphs are not the cell's.
    """
    if cell is None:
        return []
    parents = {child: parent for parent in cell.iter() for child in parent}
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    own = []
    for paragraph in word_effective_elements(cell, {"p"}):
        if paragraph.tag != paragraph_tag:
            continue
        ancestor = parents.get(paragraph)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is None:
            own.append(paragraph)
    return own


def cell_text_run_groups(
    cell: ET.Element | None,
    text: object = "",
    doc: OpenXmlPackage | None = None,
) -> list[list[tuple[ET.Element, ET.Element]]]:
    """Return visible run groups in a cell's own paragraphs, optionally selected by text.

    With ``doc`` a run hidden with ``w:vanish``, directly or through its
    styles, shows nothing and is left out of its group, and a group of
    hidden runs only is no visible text at all. A text box's runs are left
    out, as :func:`cell_paragraphs` leaves out its paragraphs.
    """
    own = {id(paragraph) for paragraph in cell_paragraphs(cell)}
    groups: list[list[tuple[ET.Element, ET.Element]]] = []
    for group in word_element_text_run_groups(cell, text, doc):
        if not all(id(paragraph) in own for _run, paragraph in group):
            continue
        shown = [
            (run, paragraph)
            for run, paragraph in group
            if doc is None or not word_run_toggle(doc, run, "vanish", paragraph)
        ]
        if shown:
            groups.append(shown)
    return groups


def all_cell_runs_match(
    cell: ET.Element | None,
    predicate: RunPredicate,
    doc: OpenXmlPackage | None = None,
) -> bool:
    """Require every visible run in a cell to satisfy a predicate."""
    groups = cell_text_run_groups(cell, "", doc)
    return bool(groups) and all(predicate(*group[0]) for group in groups)


def table_properties(table: ET.Element | None) -> ET.Element | None:
    """Return direct table properties."""
    return first_child(table, "tblPr", ns=WORDPROCESSINGML_NS)


def cell_properties(cell: ET.Element | None) -> ET.Element | None:
    """Return direct table-cell properties."""
    return first_child(cell, "tcPr", ns=WORDPROCESSINGML_NS)


def border_is_enabled(border: ET.Element | None) -> bool:
    """Return whether a border element describes a visible border (:func:`word_border_drawn`)."""
    return word_border_drawn(border)


def border_style_matches(border: ET.Element | None, expected: object) -> bool:
    """Compare a border style, treating missing as no border."""
    wanted = word_border_style_key(expected)
    if wanted == "none":
        return not border_is_enabled(border)
    return border_is_enabled(border) and word_border_style_key(
        ns_attr(border, WORDPROCESSINGML_NS, "val", "")
    ) == wanted


def border_color_matches(
    doc: OpenXmlPackage,
    border: ET.Element | None,
    expected: object,
) -> bool:
    """Whether a drawn border paints the expected colour in Word and in LibreOffice.

    The theme colour stated beside ``w:color`` is what Word paints, and the
    plain ``w:color`` what LibreOffice paints (:func:`border_colors`), so a
    border whose plain colour is not its theme colour's cache shows no one
    colour and matches none. An omitted or ``auto`` colour is the automatic
    border colour, which is black. A theme colour name asked for is read as
    the hex the document's theme gives it (:func:`word_expected_color`).
    """
    if not border_is_enabled(border):
        return False
    wanted = word_expected_color(doc, expected)
    return all(
        compare_color(color, wanted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
        for color in border_colors(doc, border)
    )


class GridCell(NamedTuple):
    """One physical cell and the grid columns it covers, all zero-based."""

    cell: ET.Element
    row: int
    index: int
    column: int
    span: int


TableGrid = list[list[GridCell]]


def table_grid(table: ET.Element | None) -> TableGrid:
    """Every row's cells with the grid columns each one covers.

    A row's ``w:gridBefore`` shifts its first cell right and a cell's
    ``w:gridSpan`` widens it, so a physical cell index and a grid column
    agree only in a table without either.
    """
    grid: TableGrid = []
    for row_index, row in enumerate(table_rows(table)):
        before = word_decimal_number_value(
            ns_attr(
                first_child(
                    first_child(row, "trPr", ns=WORDPROCESSINGML_NS),
                    "gridBefore",
                    ns=WORDPROCESSINGML_NS,
                ),
                WORDPROCESSINGML_NS,
                "val",
                "",
            )
        )
        column = before if before is not None and before > 0 else 0
        cells: list[GridCell] = []
        for index, cell in enumerate(row_cells(row)):
            span = word_decimal_number_value(
                ns_attr(
                    first_child(cell_properties(cell), "gridSpan", ns=WORDPROCESSINGML_NS),
                    WORDPROCESSINGML_NS,
                    "val",
                    "",
                )
            )
            span = span if span is not None and span > 0 else 1
            cells.append(GridCell(cell, row_index, index, column, span))
            column += span
        grid.append(cells)
    return grid


def grid_cell_covering(grid: TableGrid, row: int, column: int) -> GridCell | None:
    """The cell of one row that covers one grid column."""
    if row < 0 or row >= len(grid):
        return None
    return next(
        (item for item in grid[row] if item.column <= column < item.column + item.span),
        None,
    )


def grid_width(grid: TableGrid) -> int:
    """The number of grid columns the table's rows reach."""
    return max((item.column + item.span for row in grid for item in row), default=0)


SLIVER_GRID_COLUMN_TWIPS = 20
"""The width under which a ``w:gridCol`` is no column a user can see.

When the rows' cell widths differ by a twip or two, LibreOffice saves a grid
column that wide between them and widens the cells beside it with
``w:gridSpan``. Twenty twips (one point) is ten times such a sliver and far
below any column that holds text, whose default cell margins alone take
216 twips."""


def visible_grid_boundaries(table: ET.Element | None) -> list[int]:
    """For each ``w:tblGrid`` column boundary, the visible column boundary it is.

    A grid column narrower than :data:`SLIVER_GRID_COLUMN_TWIPS` adds no
    column: the boundaries on its two sides draw as one. A column whose
    width is not stated counts as a column.
    """
    boundaries = [0]
    for column in child_elements(
        first_child(table, "tblGrid", ns=WORDPROCESSINGML_NS),
        "gridCol",
        ns=WORDPROCESSINGML_NS,
    ):
        width = length_twips(ns_attr(column, WORDPROCESSINGML_NS, "w", ""))
        sliver = width is not None and 0 <= width < SLIVER_GRID_COLUMN_TWIPS
        boundaries.append(boundaries[-1] + (0 if sliver else 1))
    if boundaries[-1] == 0:
        # A grid of no real width records no layout; read its columns as they are.
        return list(range(len(boundaries)))
    return boundaries


def visible_boundary(boundaries: list[int], column: int) -> int:
    """The visible boundary one grid column boundary is; past the grid each counts."""
    if column < len(boundaries):
        return boundaries[column]
    return boundaries[-1] + column - (len(boundaries) - 1)


def visible_span(boundaries: list[int], item: GridCell) -> int:
    """The number of visible columns one cell covers."""
    return visible_boundary(boundaries, item.column + item.span) - visible_boundary(boundaries, item.column)


def visible_grid_width(table: ET.Element | None, grid: TableGrid) -> int:
    """The number of visible columns the table's rows reach (:func:`visible_grid_boundaries`)."""
    boundaries = visible_grid_boundaries(table)
    return max(
        (visible_boundary(boundaries, item.column + item.span) for row in grid for item in row),
        default=0,
    )


def selected_grid_cell(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> tuple[ET.Element, TableGrid, GridCell] | None:
    """The table, its grid and the cell the standard cell parameters select."""
    table = table_at(doc, rule.params["table_index"])
    grid = table_grid(table)
    row_index = rule.params["row_index"]
    column_index = rule.params["column_index"]
    if table is None or row_index < 1 or row_index > len(grid):
        return None
    cells = grid[row_index - 1]
    if column_index < 1 or column_index > len(cells):
        return None
    return table, grid, cells[column_index - 1]


BORDER_NAME_ALIASES = {"left": ("left", "start"), "right": ("right", "end")}
"""Transitional ``w:left``/``w:right`` and the ``w:start``/``w:end`` Word 2010
writes for the same sides."""


def border_child(container: ET.Element | None, name: str) -> ET.Element | None:
    """One side of a border container under either of its spellings."""
    for alias in BORDER_NAME_ALIASES.get(name, (name,)):
        border = first_child(container, alias, ns=WORDPROCESSINGML_NS)
        if border is not None:
            return border
    return None


def owned_cell_borders(owner: ET.Element | None) -> ET.Element | None:
    """The ``w:tcPr/w:tcBorders`` of a table style or one of its conditional formats."""
    return first_child(
        first_child(owner, "tcPr", ns=WORDPROCESSINGML_NS),
        "tcBorders",
        ns=WORDPROCESSINGML_NS,
    )


ROW_REGION_TYPES = frozenset({"firstRow", "lastRow", "band1Horz", "band2Horz"})
COLUMN_REGION_TYPES = frozenset({"firstCol", "lastCol", "band1Vert", "band2Vert"})
CORNER_REGION_TYPES = frozenset({"neCell", "nwCell", "seCell", "swCell"})
EDGE_ROW_REGION_TYPES = frozenset({"firstRow", "lastRow"})
"""The header and total rows' formats, one row tall, which draw no inner horizontal line."""
EDGE_COLUMN_REGION_TYPES = frozenset({"firstCol", "lastCol"})
"""The first and last columns' formats, one column wide, which draw no inner vertical line."""


def region_border_name(kind: str, side: str, on_edge: dict[str, bool]) -> str:
    """Which border of one conditional region Word draws on one side of a cell in it.

    A region's own outline is its ``top``/``bottom``/``left``/``right``;
    where the cell side lies inside the region it is ``insideH`` or
    ``insideV`` (ECMA-376 §17.7.6). A header row is its own region top to
    bottom and runs the table's width, so its left and right are the table's
    edges; a column region is the converse, and a corner cell is a region of
    one cell.
    """
    inside = "insideH" if side in ("top", "bottom") else "insideV"
    if side not in on_edge or kind in CORNER_REGION_TYPES:
        return side
    if kind in ROW_REGION_TYPES:
        return side if side in ("top", "bottom") or on_edge[side] else inside
    if kind in COLUMN_REGION_TYPES:
        return side if side in ("left", "right") or on_edge[side] else inside
    return side if on_edge[side] else inside


def conditional_border_order(
    kinds: Sequence[str],
    side: str,
    on_edge: dict[str, bool],
    reader: str,
) -> list[tuple[str, str]]:
    """The conditional formats' borders that may draw one side of a cell, in the order tried.

    ``kinds`` are the formats that apply to the cell, most specific first,
    as ``reader`` applies them, and each pair is a format and the name of
    the border of it that is read. Word reads each format's border for where
    the side lies in its region (:func:`region_border_name`); the
    ``wholeTable`` format comes after the table's own borders and is left
    out here.

    LibreOffice does not lay regions out. It reads the side's own name from
    every format first, and only where none states it and the side is inside
    the table the formats' ``insideH`` or ``insideV``: a band row stating
    only ``insideH`` draws that above and below each of its cells, where
    Word draws the table's line, and a first column's ``insideH`` gives way
    to a band's ``top`` where the two cross.
    """
    if reader != "libreoffice":
        return [(kind, region_border_name(kind, side, on_edge)) for kind in kinds if kind != "wholeTable"]
    names = [side]
    if not on_edge.get(side, True):
        names.append("insideH" if side in ("top", "bottom") else "insideV")
    return [(kind, name) for name in names for kind in kinds]


def cell_conditional_rankings(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
) -> tuple[list[ET.Element], list[tuple[str, list[str]]]]:
    """A table's style chain and the conditional formats that apply to one of its cells.

    The formats are listed most specific first, once as Word applies them
    and once as LibreOffice does (:func:`~.word_dom.word_table_conditional_types`),
    each with its reader: the two rank them differently, LibreOffice ignores
    band sizes and the ``wholeTable`` format, so a property is drawn
    differently by the two applications at a cell such as the corner of a
    header row and a first column.
    """
    chain = word_style_chain(doc, word_table_style(doc, table))
    if not chain:
        return chain, [(reader, []) for reader in WORD_TABLE_STYLE_READERS]
    position = WordCellPosition(table, item.row, item.index, len(grid), len(grid[item.row]))
    return chain, [
        (reader, word_table_conditional_types(position, chain, reader))
        for reader in WORD_TABLE_STYLE_READERS
    ]


UNTOLD_BORDER = ET.Element("untold-border")
"""The line of a segment one of Word and LibreOffice draws and the other does not.

Whether the segment shows a line depends on the application, so every
question about it -- its style, ``none`` included, its width and its
colour -- fails (:func:`all_border_segments_match`)."""


class EveryLineShown(tuple):
    """The lines Word and LibreOffice each may draw on one segment, where they do not look the same.

    Each draws a line there, but not one of the same style, width and colour
    (:func:`shown_segment_borders`); a question about the segment holds only
    where it holds for every one of them (:func:`all_border_segments_match`),
    so the colour of two lines differing only in width is told, and their
    width fails both ways.
    """


CellEdge = tuple[ET.Element | None, ...]
"""The border element that decides one side of one cell as each application
reads it, in the order of :data:`~.word_dom.WORD_TABLE_STYLE_READERS`."""


def border_colors(doc: OpenXmlPackage, border: ET.Element | None) -> tuple[str, ...]:
    """The colour a border paints in Word and in LibreOffice, automatic as black.

    Word paints a theme colour stated beside ``w:color`` and LibreOffice the
    plain ``w:color`` (:func:`word_color_attribute_rgb`); where the plain
    value is not the theme colour's cache the two differ.
    """
    return tuple(word_element_color(doc, border, "color", reader) for reader in WORD_TABLE_STYLE_READERS)


def border_look(doc: OpenXmlPackage, border: ET.Element | None) -> tuple[str, str, tuple[str, ...]] | None:
    """What a border element draws -- style, width and colours -- or None when it draws nothing."""
    if not border_is_enabled(border):
        return None
    return (
        word_border_style_key(ns_attr(border, WORDPROCESSINGML_NS, "val", "")),
        ns_attr(border, WORDPROCESSINGML_NS, "sz", ""),
        border_colors(doc, border),
    )


def cell_edge_border(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
    side: str,
) -> CellEdge:
    """The border element that decides one side of one cell, as Word and as LibreOffice read it.

    Sources are read nearest first and the first that states the side
    decides it, a ``nil`` or ``none`` included, since that is how direct
    formatting removes a border a style draws: the cell's ``w:tcBorders``,
    the row's ``w:tblPrEx`` borders, the table style's conditional formats
    that apply to the cell, most specific first, the table's
    ``w:tblBorders``, then the rest of the table style -- its whole-table
    format, its own cell borders and its table borders. Each style source is
    looked up across the style's ``w:basedOn`` chain. A header row's or
    banded row's own lines thus show over the table's inner lines, as Word
    and LibreOffice draw them, while the table's borders still override what
    the style gives every cell. A table-level border is named by where the
    side lies: an outer edge takes the table's side, an inner one
    ``insideH`` or ``insideV``. A row's first and last cells are on the
    table's left and right edges even where ``w:gridBefore`` or
    ``w:gridAfter`` leaves grid columns beside them empty.

    The conditional formats are read as Word and as LibreOffice apply them
    (:func:`cell_conditional_rankings`), each format read for the border
    that application draws on the side (:func:`conditional_border_order`),
    and LibreOffice leaves ``wholeTable`` out. The two readings are kept
    apart, since the side is one edge of a segment each application draws
    from its own reading of both edges (:func:`shown_segment_borders`): a
    side one of them leaves undrawn still gives way, there, to the
    neighbouring cell's line.

    A cell's own ``nil`` or ``none`` does not clear, in LibreOffice, a side
    the conditional formats that apply to the cell state under the side's
    own name, a line or a ``nil`` alike: LibreOffice drops both. A side
    inside the table then shows the formats' inner line across it -- the
    first ``insideH`` they state on a top or bottom, ``insideV`` on a left
    or right, a ``nil`` drawing nothing -- unless the format whose border
    it dropped, the first stating the side, is a header or total row's
    (:data:`EDGE_ROW_REGION_TYPES`) on a top or bottom, or a first or last
    column's (:data:`EDGE_COLUMN_REGION_TYPES`) on a left or right; a side
    on the table's edge, or one left without that line, shows the table's
    borders. Word shows the cell's own ``nil``, no line.
    """
    on_edge = {
        "top": item.row == 0,
        "bottom": item.row == len(grid) - 1,
        "left": item.index == 0,
        "right": item.index == len(grid[item.row]) - 1,
    }
    table_name = region_border_name("wholeTable", side, on_edge)
    row = table_rows(table)[item.row]
    exceptions = first_child(first_child(row, "tblPrEx", ns=WORDPROCESSINGML_NS), "tblBorders", ns=WORDPROCESSINGML_NS)
    own = border_child(first_child(cell_properties(item.cell), "tcBorders", ns=WORDPROCESSINGML_NS), side)
    direct = own if own is not None else border_child(exceptions, table_name)
    if direct is not None and (own is None or border_is_enabled(own)):
        return tuple(direct for _reader in WORD_TABLE_STYLE_READERS)
    chain, rankings = cell_conditional_rankings(doc, table, grid, item)

    def conditional_border(kind: str, name: str) -> ET.Element | None:
        for style in chain:
            for conditional in child_elements(style, "tblStylePr", ns=WORDPROCESSINGML_NS):
                if ns_attr(conditional, WORDPROCESSINGML_NS, "type", "") != kind:
                    continue
                border = border_child(owned_cell_borders(conditional), name)
                if border is not None:
                    return border
        return None

    def table_border(kinds: list[str]) -> ET.Element | None:
        border = border_child(first_child(table_properties(table), "tblBorders", ns=WORDPROCESSINGML_NS), table_name)
        if border is not None:
            return border
        if "wholeTable" in kinds and (border := conditional_border("wholeTable", table_name)) is not None:
            return border
        for style in chain:
            border = border_child(owned_cell_borders(style), side)
            if border is None:
                border = border_child(
                    first_child(first_child(style, "tblPr", ns=WORDPROCESSINGML_NS), "tblBorders", ns=WORDPROCESSINGML_NS),
                    table_name,
                )
            if border is not None:
                return border
        return None

    def styled_border(reader: str, kinds: list[str]) -> ET.Element | None:
        for kind, name in conditional_border_order(kinds, side, on_edge, reader):
            if (border := conditional_border(kind, name)) is not None:
                return border
        return table_border(kinds)

    def cleared_border(kinds: list[str]) -> ET.Element | None:
        inside = "insideH" if side in ("top", "bottom") else "insideV"
        edge_regions = EDGE_ROW_REGION_TYPES if inside == "insideH" else EDGE_COLUMN_REGION_TYPES
        stating = next((kind for kind in kinds if conditional_border(kind, side) is not None), None)
        if not on_edge[side] and stating not in edge_regions:
            for kind in kinds:
                if (border := conditional_border(kind, inside)) is not None:
                    return border
        return table_border(kinds)

    def shown_border(reader: str, kinds: list[str]) -> ET.Element | None:
        if direct is None:
            return styled_border(reader, kinds)
        if reader == "libreoffice" and any(conditional_border(kind, side) is not None for kind in kinds):
            return cleared_border(kinds)
        return direct

    return tuple(shown_border(reader, kinds) for reader, kinds in rankings)


BorderSegment = tuple[CellEdge, ...]
"""The cell edges that meet along one stretch of a line, the upper or left cell's first."""


def vertical_merge_value(cell: ET.Element | None) -> str:
    """A cell's ``w:vMerge`` marker: restart, continue, or "" when it has none."""
    merge = first_child(cell_properties(cell), "vMerge", ns=WORDPROCESSINGML_NS)
    if merge is None:
        return ""
    return "restart" if ns_attr(merge, WORDPROCESSINGML_NS, "val", "") == "restart" else "continue"


def vertical_merge_state(grid: TableGrid, item: GridCell) -> str:
    """Whether Word merges a cell with the one below or above it.

    A ``restart`` merges only when the cell starting at the same grid column
    in the next row continues it, and a ``continue`` only when the cells
    above it lead back to a restart; a marker with no partner merges
    nothing, so the cell reads "none".
    """
    value = vertical_merge_value(item.cell)
    if value == "restart":
        below = grid_cell_covering(grid, item.row + 1, item.column)
        continued = (
            below is not None
            and below.column == item.column
            and vertical_merge_value(below.cell) == "continue"
        )
        return "restart" if continued else "none"
    if value == "continue":
        for row in range(item.row - 1, -1, -1):
            above = grid_cell_covering(grid, row, item.column)
            state = vertical_merge_value(above.cell) if above is not None and above.column == item.column else ""
            if state == "restart":
                return "continue"
            if state != "continue":
                return "none"
    return "none"


def horizontal_merge_state(table: ET.Element, grid: TableGrid, item: GridCell) -> bool:
    """Whether a cell spans grid columns or joins a legacy ``w:hMerge`` run.

    A grid span counts as a merge only where it widens the cell over the
    columns the rest of the table has (:func:`span_covers_table_columns`),
    the same test :func:`check_word_table_cell_grid_span` uses: a span added
    beside cells that were never removed pushes the row past ``w:tblGrid`` and
    leaves the cell one column wide, which Word shows as no merge at all.
    """
    if item.span > 1:
        return span_covers_table_columns(table, grid, item)
    cells = grid[item.row]

    def marker(index: int) -> str:
        merge = first_child(cell_properties(cells[index].cell), "hMerge", ns=WORDPROCESSINGML_NS)
        if merge is None:
            return ""
        return "restart" if ns_attr(merge, WORDPROCESSINGML_NS, "val", "") == "restart" else "continue"

    value = marker(item.index)
    if value == "restart":
        return item.index + 1 < len(cells) and marker(item.index + 1) == "continue"
    if value == "continue":
        for index in range(item.index - 1, -1, -1):
            if marker(index) == "restart":
                return True
            if marker(index) != "continue":
                return False
    return False


def vertical_merge_ends(grid: TableGrid, item: GridCell) -> tuple[GridCell, GridCell]:
    """The first and last physical cells of the merged cell one cell belongs to.

    Cells Word merges vertically (:func:`vertical_merge_state`) show as one
    cell from the restart down to its last continuation; a cell in no merge
    is both ends itself.
    """
    first = last = item
    state = vertical_merge_state(grid, item)
    if state == "continue":
        while vertical_merge_value(first.cell) != "restart":
            first = grid_cell_covering(grid, first.row - 1, item.column)
    if state != "none":
        while (
            (below := grid_cell_covering(grid, last.row + 1, item.column)) is not None
            and below.column == item.column
            and vertical_merge_value(below.cell) == "continue"
        ):
            last = below
    return first, last


def cell_side_segments(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
    side: str,
) -> list[BorderSegment]:
    """The segments of the line drawn on one side of a cell, each the cell edges that meet there.

    Word draws one line where two cells meet, from whichever edge states a
    visible border, so an inner side pairs the cell's own edge with its
    neighbour's facing one; an outer side has only the cell's. A cell
    merged with the cells below it shows as one cell, so its top is the
    first merged cell's top edge and its bottom the last one's bottom edge,
    which is also the row that says whether the bottom lies on the table's
    edge; the edges between the merged cells lie inside it and are not
    drawn. The top or bottom of a cell spanning several grid columns meets
    every cell above or below those columns, one segment each, as an
    inside horizontal line does (:func:`cell_border_segments`). A segment
    lists the upper or left cell's edge first, as
    :func:`cell_border_segments` does.
    """
    if side in ("top", "bottom"):
        first, last = vertical_merge_ends(grid, item)
        edge, row, facing = (first, first.row - 1, "bottom") if side == "top" else (last, last.row + 1, "top")
        neighbours: list[GridCell] = []
        for column in range(edge.column, edge.column + edge.span):
            neighbour = grid_cell_covering(grid, row, column)
            if neighbour is not None and neighbour not in neighbours:
                neighbours.append(neighbour)
    elif side in ("left", "right"):
        edge = item
        index = item.index - 1 if side == "left" else item.index + 1
        neighbours = [grid[item.row][index]] if 0 <= index < len(grid[item.row]) else []
        facing = "right" if side == "left" else "left"
    else:
        return [(cell_edge_border(doc, table, grid, item, side),)]
    own = cell_edge_border(doc, table, grid, edge, side)
    if not neighbours:
        return [(own,)]
    pairs = [(own, cell_edge_border(doc, table, grid, neighbour, facing)) for neighbour in neighbours]
    return [(facing_edge, own_edge) for own_edge, facing_edge in pairs] if side in ("top", "left") else pairs


def cell_border_segments(
    doc: OpenXmlPackage,
    table: ET.Element,
    side: str,
) -> list[BorderSegment]:
    """Return the physical cell-edge segments that form one table side.

    An inner horizontal line is one segment per pair of vertically adjacent
    cells, paired by grid column; the line inside a vertically merged cell
    is not drawn and is left out.
    """
    grid = table_grid(table)
    if not any(grid):
        return []
    rows = [cells for cells in grid if cells]
    if side == "top":
        return [(cell_edge_border(doc, table, grid, item, "top"),) for item in grid[0]]
    if side == "bottom":
        return [(cell_edge_border(doc, table, grid, item, "bottom"),) for item in grid[-1]]
    if side == "left":
        return [(cell_edge_border(doc, table, grid, cells[0], "left"),) for cells in rows]
    if side == "right":
        return [(cell_edge_border(doc, table, grid, cells[-1], "right"),) for cells in rows]
    if side == "insideH":
        segments: list[BorderSegment] = []
        for row in range(len(grid) - 1):
            pairs: list[tuple[GridCell | None, GridCell | None]] = []
            for column in range(grid_width(grid)):
                pair = (
                    grid_cell_covering(grid, row, column),
                    grid_cell_covering(grid, row + 1, column),
                )
                if pair != (None, None) and pair not in pairs:
                    pairs.append(pair)
            for upper, lower in pairs:
                if lower is not None and vertical_merge_state(grid, lower) == "continue":
                    continue
                segments.append(
                    tuple(
                        cell_edge_border(doc, table, grid, item, name)
                        for item, name in ((upper, "bottom"), (lower, "top"))
                        if item is not None
                    )
                )
        return segments
    if side == "insideV":
        return [
            (
                cell_edge_border(doc, table, grid, left, "right"),
                cell_edge_border(doc, table, grid, right, "left"),
            )
            for cells in rows
            for left, right in zip(cells, cells[1:])
        ]
    return []


def table_border_segments(
    doc: OpenXmlPackage,
    table: ET.Element | None,
    side: str,
) -> list[BorderSegment]:
    """Return the segments of one requested table side, borders resolved per cell."""
    if table is None:
        return []
    segments: list[BorderSegment] = []
    for name in TABLE_BORDER_SIDES.get(side, ()):
        segments.extend(cell_border_segments(doc, table, name))
    return segments


def all_border_segments_match(
    doc: OpenXmlPackage,
    segments: Iterable[BorderSegment],
    predicate: Callable[[ET.Element | None], bool],
    *,
    match_all_candidates: bool = False,
) -> bool:
    """Require each visual segment to have a matching border representation.

    Where two cells meet and both edges are drawn, one line shows
    (:func:`shown_segment_borders`); where no edge is drawn, any edge of a
    segment may match, or with ``match_all_candidates`` every one has to. A
    segment only one of Word and LibreOffice draws a line on shows
    :data:`UNTOLD_BORDER` and matches nothing; one they draw different
    lines on (:class:`EveryLineShown`) matches where every line does.
    """
    segments = list(segments)
    if not segments:
        return False
    quantifier = all if match_all_candidates else any
    for segment in segments:
        shown = shown_segment_borders(doc, segment)
        if any(border is UNTOLD_BORDER for border in shown):
            return False
        if not (all if isinstance(shown, EveryLineShown) else quantifier)(predicate(border) for border in shown):
            return False
    return True


BORDER_CONFLICT_NUMBERS = {
    style: number
    for number, style in enumerate(
        (
            "single", "thick", "double", "dotted", "dashed", "dotDash", "dotDotDash", "triple",
            "thinThickSmallGap", "thickThinSmallGap", "thinThickThinSmallGap",
            "thinThickMediumGap", "thickThinMediumGap", "thinThickThinMediumGap",
            "thinThickLargeGap", "thickThinLargeGap", "thinThickThinLargeGap",
            "wave", "doubleWave", "dashSmallGap", "dashDotStroked",
            "threeDEmboss", "threeDEngrave", "outset", "inset",
        ),
        start=1,
    )
}
"""The number each line style weighs in when two cell borders meet (ECMA-376
§17.4.66): a border's weight is its width in eighths of a point times this, so
a double line of 1 pt outweighs a single line of 1.125 pt."""


def shown_segment_borders(doc: OpenXmlPackage, segment: BorderSegment) -> tuple[ET.Element | None, ...]:
    """The line one segment shows, as a one-edge tuple; its undrawn edges where it shows none.

    Each application draws the segment from its own reading of the edges
    (:func:`cell_edge_border`). An undrawn edge gives way to a drawn one,
    and two cells meeting with both edges drawn show one line, which each
    application picks its own way: Word the heaviest edge
    (:func:`word_conflict_winners`), LibreOffice by a ranking of its own in
    which a solid line wins over a wider dashed one
    (:func:`libreoffice_conflict_winner`). Where the two draw edges that
    look the same -- style, width and colour (:func:`border_look`) -- that
    edge is the line, and where neither draws one the segment shows none and
    its edges are returned as Word reads them. Where both draw a line but
    not one that looks the same, or Word's pick is not known, every line
    either may draw is returned (:class:`EveryLineShown`), so a property
    they agree on is still told; where only one draws a line, the segment is
    :data:`UNTOLD_BORDER`.
    """
    lines: list[list[ET.Element]] = []
    for index, reader in enumerate(WORD_TABLE_STYLE_READERS):
        drawn = [border for edge in segment if border_is_enabled(border := edge[index])]
        if len(drawn) < 2:
            lines.append(drawn)
        elif reader == "libreoffice":
            winner = libreoffice_conflict_winner(drawn)
            lines.append(drawn if winner is None else [winner])
        else:
            lines.append(word_conflict_winners(doc, drawn))
    if not any(lines):
        return tuple(edge[0] for edge in segment)
    if not all(lines):
        return (UNTOLD_BORDER,)
    if len({border_look(doc, border) for line in lines for border in line}) > 1:
        return EveryLineShown(border for line in lines for border in line)
    return (lines[0][0],)


def word_conflict_winners(doc: OpenXmlPackage, drawn: Sequence[ET.Element]) -> list[ET.Element]:
    """The drawn edges of one segment Word may draw: one, unless Word's pick is not known.

    Word draws the heaviest, weighing each edge by its ``w:sz`` times its
    style's number (:data:`BORDER_CONFLICT_NUMBERS`, ECMA-376 §17.4.66). Of
    edges of one weight and one style it draws the darkest colour, by the
    brightness R + B + 2G of the colour Word paints. Where the weights
    cannot be read (an art border), edges of one weight differ in style, or
    the darkest colour is not one edge's, every edge still in the running
    is returned.
    """
    weights = []
    for border in drawn:
        width = word_decimal_number_value(ns_attr(border, WORDPROCESSINGML_NS, "sz", ""))
        number = BORDER_CONFLICT_NUMBERS.get(ns_attr(border, WORDPROCESSINGML_NS, "val", ""))
        weights.append(None if width is None or number is None else width * number)
    if any(weight is None for weight in weights):
        return list(drawn)
    heaviest = [border for border, weight in zip(drawn, weights) if weight == max(weights)]
    styles = {word_border_style_key(ns_attr(border, WORDPROCESSINGML_NS, "val", "")) for border in heaviest}
    if len(heaviest) == 1 or len(styles) > 1:
        return heaviest
    brightness = [color_brightness(border_colors(doc, border)[0]) for border in heaviest]
    if any(value is None for value in brightness):
        return heaviest
    return [border for border, value in zip(heaviest, brightness) if value == min(brightness)]


LIBREOFFICE_CONFLICT_RANKS: dict[str, int | None] = {
    "dashed": 0,
    "dotted": 0,
    "single": 1,
    "wave": 1,
    "thick": 2,
    "dotDash": 3,
    "dotDotDash": 4,
    "double": 5,
    "triple": 5,
    "doubleWave": 5,
    "dashDotStroked": 5,
    "dashSmallGap": 6,
    "thinThickSmallGap": None,
    "thickThinSmallGap": None,
    "thinThickThinSmallGap": None,
    "thinThickMediumGap": None,
    "thickThinMediumGap": None,
    "thinThickThinMediumGap": None,
    "thinThickLargeGap": None,
    "thickThinLargeGap": None,
    "thinThickThinLargeGap": None,
}
"""How LibreOffice ranks the line styles of two cell edges that meet.

Of two edges of one ``w:sz`` LibreOffice draws the one whose style ranks
higher, and that edge wins over a narrower one too. A wider edge of a
lower rank wins or loses by how much wider it is, in a measure of
LibreOffice's own, so that pick is known only within the margins
:data:`LIBREOFFICE_CONFLICT_MARGINS` gives. A dashed or dotted edge (rank 0)
gives way to an edge of any other style however much wider it is. The
compound styles of a thick and a thin line (None) keep gaps that do not
grow with the width, so they rank only above a dashed or dotted edge and
against their own style. A style not listed -- a 3-D or inset line, an
art border -- is not ranked at all.
"""
LIBREOFFICE_CONFLICT_MARGINS: dict[tuple[str, str], float] = {
    ("dotDash", "single"): 4.5,
    ("dotDotDash", "single"): 4.5,
    ("double", "single"): 4.5,
    ("triple", "single"): 4.5,
    ("dashSmallGap", "single"): 9.0,
    ("dashSmallGap", "thick"): 6.0,
    ("dashSmallGap", "double"): 2.25,
    ("dashSmallGap", "dotDash"): 2.0,
    ("dashSmallGap", "triple"): 2.0,
}
"""How many times wider than an edge of the first style one of the second may be and still give way to it.

A half-point double, dash-dot or triple line is drawn over a single line
of 2.25 points, so LibreOffice weighs these styles well above a single
line: within this margin the higher-ranking edge
(:data:`LIBREOFFICE_CONFLICT_RANKS`) is drawn although it is the narrower.
A dash-and-small-gap edge, at the width LibreOffice draws it
(:data:`LIBREOFFICE_NARROWEST_CONFLICT_SIZES`), is drawn over a single
line nine times as wide and a thick one six times as wide, but only over
a double line about twice as wide.
"""
LIBREOFFICE_NARROWEST_CONFLICT_SIZES: dict[str, int] = {"dashSmallGap": 8}
"""The ``w:sz`` up to which LibreOffice draws every edge of a style at one width.

A dash-and-small-gap edge of one point or less is drawn as one of one
point, so of two such edges meeting neither is the wider and LibreOffice
draws the later one, whatever their ``w:sz`` say.
"""


def libreoffice_conflict_winner(drawn: Sequence[ET.Element]) -> ET.Element | None:
    """The drawn edge of one segment LibreOffice draws, or None when that cannot be told.

    Edges are compared by style (:data:`LIBREOFFICE_CONFLICT_RANKS`), and
    edges of one style, or of styles ranking alike, by the width LibreOffice
    draws them at (:data:`LIBREOFFICE_NARROWEST_CONFLICT_SIZES`): the wider
    is drawn, and of two of one width the later one, the lower or right-hand
    cell's, so a segment lists its upper or left cell's edge first. An edge
    ranking higher wins over one at most as wide, or as much wider as
    :data:`LIBREOFFICE_CONFLICT_MARGINS` allows, widths again as drawn.
    Where the rank and the width point to different edges beyond that, or a
    style is not ranked, LibreOffice's pick is not known.
    """
    shown = drawn[0]
    for edge in drawn[1:]:
        styles = [ns_attr(border, WORDPROCESSINGML_NS, "val", "") for border in (shown, edge)]
        sizes = [word_decimal_number_value(ns_attr(border, WORDPROCESSINGML_NS, "sz", "")) for border in (shown, edge)]
        if any(style not in LIBREOFFICE_CONFLICT_RANKS for style in styles) or None in sizes:
            return None
        ranks = [LIBREOFFICE_CONFLICT_RANKS[style] for style in styles]
        drawn_sizes = [max(size, LIBREOFFICE_NARROWEST_CONFLICT_SIZES.get(style, 0)) for style, size in zip(styles, sizes)]
        if styles[0] == styles[1] or (ranks[0] is not None and ranks[0] == ranks[1]):
            shown = shown if drawn_sizes[0] > drawn_sizes[1] else edge
        elif 0 in ranks:
            shown = shown if ranks[1] == 0 else edge
        elif None in ranks:
            return None
        else:
            high, low = (0, 1) if ranks[0] > ranks[1] else (1, 0)
            margin = LIBREOFFICE_CONFLICT_MARGINS.get((styles[high], styles[low]), 1.0)
            if drawn_sizes[high] * margin < drawn_sizes[low]:
                return None
            shown = (shown, edge)[high]
    return shown


def color_brightness(color: str) -> int | None:
    """The brightness R + B + 2G of one RRGGBB colour, or None when it is not one."""
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", color or ""):
        return None
    red, green, blue = (int(color[index : index + 2], 16) for index in (0, 2, 4))
    return red + blue + 2 * green


def table_style_value(table: ET.Element | None) -> str:
    """Return a table's direct style id."""
    style = first_child(table_properties(table), "tblStyle", ns=WORDPROCESSINGML_NS)
    return ns_attr(style, WORDPROCESSINGML_NS, "val", "")


def table_style_element(doc: OpenXmlPackage, table: ET.Element | None) -> ET.Element | None:
    """The table style a table's ``w:tblStyle`` names, when styles.xml defines it.

    Word looks a style up by its id and ignores an id no table style has,
    laying the table out with the default table style instead, so an
    undefined id is not a style the table uses.
    """
    style_id = table_style_value(table)
    if not style_id:
        return None
    return next(
        (
            style
            for style in descendants(doc.xml("word/styles.xml"), "style")
            if ns_attr(style, WORDPROCESSINGML_NS, "styleId", "") == style_id
            and ns_attr(style, WORDPROCESSINGML_NS, "type", "") == "table"
        ),
        None,
    )


def cell_property_sources(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
) -> list[tuple[str, list[ET.Element | None]]]:
    """The ``w:tcPr`` elements that format one cell, nearest first, as each application reads them.

    They are the cell's own ``w:tcPr``, those of the table style's
    conditional formats that apply to the cell, most specific first, then
    the style's own; each style source is looked up across the style's
    ``w:basedOn`` chain, nearest first. The conditional formats come as Word
    and as LibreOffice apply them (:func:`cell_conditional_rankings`), one
    list of sources for each, paired with its reader.
    """
    chain, rankings = cell_conditional_rankings(doc, table, grid, item)
    own = first_child_of_each(chain, "tcPr")
    return [
        (
            reader,
            [
                cell_properties(item.cell),
                *(
                    first_child(conditional, "tcPr", ns=WORDPROCESSINGML_NS)
                    for kind in kinds
                    for style in chain
                    for conditional in child_elements(style, "tblStylePr", ns=WORDPROCESSINGML_NS)
                    if ns_attr(conditional, WORDPROCESSINGML_NS, "type", "") == kind
                ),
                *own,
            ],
        )
        for reader, kinds in rankings
    ]


def first_child_of_each(elements: Iterable[ET.Element | None], name: str) -> list[ET.Element | None]:
    """Each element's first ``w:`` child called ``name``, None where it has none."""
    return [first_child(element, name, ns=WORDPROCESSINGML_NS) for element in elements]


def nearest_property(sources: Iterable[ET.Element | None], name: str) -> ET.Element | None:
    """The ``w:`` child called ``name`` of the nearest source that has one."""
    return next((found for found in first_child_of_each(sources, name) if found is not None), None)


def cell_shadings(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
) -> list[tuple[str, ET.Element | None]] | None:
    """The ``w:shd`` that paints a cell's background as each application reads it, paired with its reader.

    A cell's own shading comes from the nearest source stating ``w:shd``
    (:func:`cell_property_sources`): its ``w:tcPr``, the table style's
    conditional formats that apply to it, then the style's own cell
    properties.

    None means the background cannot be told: the cell's own shading paints
    nothing (:func:`word_shading_colors`) and shading stated for the table
    -- the row's ``w:tblPrEx``, the table's ``w:tblPr`` or the table
    style's -- would show through, which Word paints behind the cells while
    LibreOffice draws no fill from it and drops it when it saves.
    """
    shadings = [
        (reader, nearest_property(sources, "shd"))
        for reader, sources in cell_property_sources(doc, table, grid, item)
    ]
    if any(word_shading_colors(doc, shading, reader) for reader, shading in shadings):
        return shadings
    chain = word_style_chain(doc, word_table_style(doc, table))
    table_shading = nearest_property(
        (
            first_child(table_rows(table)[item.row], "tblPrEx", ns=WORDPROCESSINGML_NS),
            table_properties(table),
            *first_child_of_each(chain, "tblPr"),
        ),
        "shd",
    )
    return None if word_shading_colors(doc, table_shading) else shadings


def cell_fill_colors(
    doc: OpenXmlPackage,
    table: ET.Element,
    grid: TableGrid,
    item: GridCell,
) -> list[str] | None:
    """The colours a cell's background shows (:func:`word_shading_colors`), [] when nothing paints it.

    The shading is the one :func:`cell_shadings` finds. None means the
    background cannot be told, because Word and LibreOffice paint it
    differently: where the two apply the style's conditional formats
    differently and so paint different colours, where the shading's plain
    colour is not the cache of the theme colour stated beside it (Word
    paints the theme colour, LibreOffice the plain one), and where shading
    stated for the table would show through.
    """
    shadings = cell_shadings(doc, table, grid, item)
    if shadings is None:
        return None
    painted = [word_shading_colors(doc, shading, reader) for reader, shading in shadings]
    if any(colors != painted[0] for colors in painted[1:]):
        return None
    return painted[0]


def fill_color_matches(actual: Sequence[str] | None, expected: object) -> bool:
    """Whether one of the colours a fill shows is a task colour, allowing for tint rounding.

    A fill that cannot be told (None from :func:`cell_fill_colors`) shows none.
    """
    return any(
        compare_color(
            color,
            str(expected or ""),
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )
        for color in actual or ()
    )


WORD_DEFAULT_FONT_POINTS = 10.0
"""The run size Word uses when no style or default states one."""


def paragraph_character_points(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
) -> list[float]:
    """Font sizes one character of indent may be measured in.

    A 字符 indent is a count of characters, and a character is as wide as
    the paragraph's font is tall. Which size Word and LibreOffice take is
    not recorded, so the candidates are the size the paragraph's styles
    give and its first run's size.
    """
    run = next(iter(descendants(paragraph, "r")), None)
    sizes = [
        word_run_size(doc, None, paragraph),
        word_run_size(doc, run, paragraph),
        word_run_size_from_rpr(
            first_child(first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS), "rPr", ns=WORDPROCESSINGML_NS)
        ),
    ]
    unique = [size for index, size in enumerate(sizes) if size > 0 and size not in sizes[:index]]
    return unique or [WORD_DEFAULT_FONT_POINTS]


def paragraph_indent_centimeters(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    side: str,
) -> list[float]:
    """Every plausible reading of one effective paragraph indent, in centimeters.

    A cell paragraph's indent is read exactly as a body paragraph's is
    (:func:`indent_in_unit`), so the two are judged alike. A nonzero
    character-unit value (``w:leftChars`` and its siblings, in hundredths of a
    character) is what Word and LibreOffice lay out, at whatever level it is
    stated: the nearest source stating one decides, and a twips value, even a
    nearer one, is ignored. A zero one leaves the twips value in force. The
    first-line slot is one slot, read from the nearest ``w:ind`` stating any of
    ``w:firstLine``/``w:hanging`` or their ``Chars`` forms, so a cell
    paragraph's own hanging indent suppresses the style's inherited first-line
    indent instead of both being read at once. A character indent has one
    reading per candidate font size.
    """
    return indent_in_unit(
        word_paragraph_property_sources(doc, paragraph),
        side,
        "centimeters",
        paragraph_character_points(doc, paragraph),
    )


# ---------------------------------------------------------------------------
# Table structure and layout
# ---------------------------------------------------------------------------


WORD_TABLE_EXISTS_SELECTORS = ("table_index", "expected_rows", "expected_columns")
"""The parameters that pick out one table, which the negation of word_table_exists cannot take."""


def check_word_table_exists(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected table exists and optionally has the requested dimensions.

    ``expected_present`` false asks the opposite: that the body has no table
    at all, which is what deleting the table leaves. It takes no selector or
    dimension: which table sits at an index changes as tables are deleted,
    so "no table at index N" is met by deleting any table before it, and
    "no table of this size" is met by adding a row to the table instead of
    deleting it; either stated fails the negation.
    Tables in block content controls count as body tables either way, and a
    table nested in a cell never does. Columns are the visible grid columns
    (:func:`visible_grid_width`), so a merged cell spanning two counts as
    two and a sliver column a twip wide counts as none.
    """
    expected_present = rule.params.get("expected_present", True)
    if type(expected_present) is not bool:
        return False
    if not expected_present and any(key in rule.params for key in WORD_TABLE_EXISTS_SELECTORS):
        return False
    comparison = Compare(rule.params.get("count_comparison", Compare.EQUALS))

    def matches(table: ET.Element) -> bool:
        if "expected_rows" in rule.params and not compare_number(
            len(table_rows(table)),
            rule.params["expected_rows"],
            comparison,
            0,
        ):
            return False
        if "expected_columns" in rule.params and not compare_number(
            visible_grid_width(table, table_grid(table)),
            rule.params["expected_columns"],
            comparison,
            0,
        ):
            return False
        return True

    return any(matches(table) for table in tables_selected(doc, rule.params)) == expected_present


def check_word_section_contains_table(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected top-level table belongs to one document section."""
    table = table_at(doc, rule.params["table_index"])
    sections = word_sections(doc)
    section_index = rule.params["section_index"]
    return (
        table is not None
        and 1 <= section_index <= len(sections)
        and any(item is table for item in sections[section_index - 1]["tables"])
    )


def check_word_table_row_cell_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected physical row contains the requested number of cells."""
    rows = table_rows(table_at(doc, rule.params["table_index"]))
    row_index = rule.params["row_index"]
    return 1 <= row_index <= len(rows) and len(row_cells(rows[row_index - 1])) == rule.params["expected_count"]


WORD_ROW_HEIGHT_RULES = {"exact": "exact", "at_least": "atLeast"}
"""The two row-height rules that state a height, as a task names them and as
``w:trHeight@w:hRule`` spells them."""


def check_word_table_row_height(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected row's direct height matches a centimeter value.

    Under ``w:hRule="auto"`` Word sizes the row to its content and ignores
    ``w:val``, so such a row has no stated height; an omitted rule is the
    "at least" height Word writes without naming it. ``height_rule`` also
    asks which of the two the height is: ``exact`` (固定值), which clips
    taller content, or ``at_least`` (最小值), which grows with it.
    """
    wanted_rule = ""
    if "height_rule" in rule.params:
        wanted_rule = WORD_ROW_HEIGHT_RULES.get(
            stated_choice(rule.params.get("height_rule"), tuple(WORD_ROW_HEIGHT_RULES)), ""
        )
        if not wanted_rule:
            return False
    rows = table_rows(table_at(doc, rule.params["table_index"]))
    row_index = rule.params["row_index"]
    if row_index < 1 or row_index > len(rows):
        return False
    height = first_child(
        first_child(rows[row_index - 1], "trPr", ns=WORDPROCESSINGML_NS),
        "trHeight",
        ns=WORDPROCESSINGML_NS,
    )
    stated_rule = ns_attr(height, WORDPROCESSINGML_NS, "hRule", "atLeast")
    if stated_rule == "auto":
        return False
    if wanted_rule and stated_rule != wanted_rule:
        return False
    raw = length_twips(ns_attr(height, WORDPROCESSINGML_NS, "val", ""))
    actual = None if raw is None else raw / TWIPS_PER_CENTIMETER
    return actual is not None and compare_number(
        actual,
        rule.params["expected_height_cm"],
        Compare(rule.params.get("height_comparison", Compare.EQUALS)),
        CENTIMETER_TOLERANCE,
    )


def check_word_table_row_cant_split(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected row is kept off a page break (``w:cantSplit``).

    The flag forbids the split, so a row that carries it is one Word may not
    break across two pages, which is the checkbox cleared in the row's
    properties rather than ticked.
    """
    rows = table_rows(table_at(doc, rule.params["table_index"]))
    row_index = rule.params["row_index"]
    expected = rule.params.get("expected_present", True)
    if row_index < 1 or row_index > len(rows) or type(expected) is not bool:
        return False
    properties = first_child(rows[row_index - 1], "trPr", ns=WORDPROCESSINGML_NS)
    return (
        word_property_on(first_child(properties, "cantSplit", ns=WORDPROCESSINGML_NS))
        == expected
    )


TABLE_JUSTIFICATIONS_WITHOUT_INDENT = frozenset({"center", "right", "end"})
"""``ST_JcTable`` values that place a left-to-right table away from the
leading margin, where Word ignores ``w:tblInd``."""


def table_justification(doc: OpenXmlPackage, table: ET.Element) -> str | None:
    """The ``w:jc`` a left-to-right table is laid out with, "" when none applies.

    It is read as :func:`table_stated_justification` reads it, None where
    Word and LibreOffice place the table differently. A right-to-left table
    (``w:bidiVisual``) reads "": its leading margin is the right one, so the
    values above do not mark it as placed away from that margin.
    """
    if word_property_on(first_child(table_properties(table), "bidiVisual", ns=WORDPROCESSINGML_NS)):
        return ""
    return table_stated_justification(doc, table)


TABLE_JUSTIFICATIONS_AT_THE_MARGIN = frozenset({"left", "start"})
"""``ST_JcTable`` values that place a table at the leading margin, where a
table stating no ``w:jc`` sits too."""


def table_stated_justification(doc: OpenXmlPackage, table: ET.Element | None) -> str | None:
    """The ``w:jc`` a table is laid out with in Word and LibreOffice, "" when none is stated.

    The table's own ``w:tblPr`` decides, then its table style and the
    styles that style is based on. Word honours a ``w:jc`` only the style
    chain states; LibreOffice ignores it, lays the table out at the leading
    margin and saves ``w:jc`` left, so such a value that does not place the
    table at the margin (:data:`TABLE_JUSTIFICATIONS_AT_THE_MARGIN`) cannot
    be told, and reads None.
    """
    justification = first_child(table_properties(table), "jc", ns=WORDPROCESSINGML_NS)
    if justification is not None:
        return ns_attr(justification, WORDPROCESSINGML_NS, "val", "")
    for style in word_style_chain(doc, word_table_style(doc, table)):
        justification = first_child(first_child(style, "tblPr", ns=WORDPROCESSINGML_NS), "jc", ns=WORDPROCESSINGML_NS)
        if justification is not None:
            value = ns_attr(justification, WORDPROCESSINGML_NS, "val", "")
            return value if not value or value in TABLE_JUSTIFICATIONS_AT_THE_MARGIN else None
    return ""


WORD_2013_COMPATIBILITY_MODE = 15
"""The ``compatibilityMode`` from which Word lays a table out as Word 2013 does."""


def word_compatibility_mode(doc: OpenXmlPackage) -> int:
    """The Word version a document is laid out as, from ``w:compat/w:compatSetting``.

    A document stating no ``compatibilityMode`` is an older one, which Word
    and LibreOffice lay out in the Word 2007 mode, 12.
    """
    compat = first_child(doc.xml("word/settings.xml"), "compat", ns=WORDPROCESSINGML_NS)
    for setting in child_elements(compat, "compatSetting", ns=WORDPROCESSINGML_NS):
        if ns_attr(setting, WORDPROCESSINGML_NS, "name", "") == "compatibilityMode":
            value = word_decimal_number_value(ns_attr(setting, WORDPROCESSINGML_NS, "val", ""))
            if value is not None:
                return value
    return 12


def check_word_table_indent(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected table's indent from the left margin, in centimetres.

    The indent is where the table's left edge is drawn. A table with no
    ``w:tblInd`` sits at the margin, so a task asking for no indent is
    answered by the element being absent as much as by it saying zero.

    Before Word 2013 (a ``compatibilityMode`` below 15, or none) ``w:tblInd``
    places the text of the first cell, and Word and LibreOffice draw the
    table's edge that cell's left margin further out (:func:`cell_margin_twips`).
    The two applications then name different things the indent: Word's Table
    Properties shows ``w:tblInd`` itself, while LibreOffice shows the edge and
    saves it, in that mode, with the margin added. Either reading answers.

    Word applies the indent only to a table aligned to the leading margin:
    a centred or right-aligned table is placed by its alignment, so its
    ``w:tblInd`` moves nothing and the table reads as not indented. Where
    the alignment cannot be told (:func:`table_stated_justification`), so
    cannot the indent, and the rule fails.
    """
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    indent = first_child(table_properties(table), "tblInd", ns=WORDPROCESSINGML_NS)
    width_type = ns_attr(indent, WORDPROCESSINGML_NS, "type", "dxa")
    raw = (
        0.0
        if indent is None
        else length_twips(ns_attr(indent, WORDPROCESSINGML_NS, "w", ""))
    )
    if raw is None or width_type not in {"dxa", ""}:
        return False
    readings = [raw]
    if indent is not None and word_compatibility_mode(doc) < WORD_2013_COMPATIBILITY_MODE:
        first_row = next((cells for cells in table_grid(table) if cells), [])
        margin = cell_margin_twips(doc, table, first_row[0].cell, "left") if first_row else 0.0
        if margin is None:
            return False
        readings.append(raw - margin)
    justification = table_justification(doc, table)
    if justification is None:
        return False
    if justification in TABLE_JUSTIFICATIONS_WITHOUT_INDENT:
        readings = [0.0]
    return any(
        compare_number(
            reading / TWIPS_PER_CENTIMETER,
            rule.params["expected_indent_cm"],
            Compare(rule.params.get("indent_comparison", Compare.EQUALS)),
            CENTIMETER_TOLERANCE,
        )
        for reading in readings
    )


UNTOLD_CELL_TEXT_DIRECTIONS = frozenset({"tbLrV", "lrV"})
"""The ``w:textDirection`` values Word writes down a table cell and LibreOffice across it."""


def check_word_table_cell_text_direction(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell writes its text across or down the cell.

    A cell that states no direction writes across, which is what a table
    inserted from the ribbon does. A direction Word and LibreOffice lay out
    differently (:data:`UNTOLD_CELL_TEXT_DIRECTIONS`) answers neither way.
    """
    expected = word_text_direction_key(rule.params["expected_direction"])
    cell = selected_cell(doc, rule)
    if cell is None or not expected:
        return False
    direction = first_child(
        cell_properties(cell),
        "textDirection",
        ns=WORDPROCESSINGML_NS,
    )
    if ns_attr(direction, WORDPROCESSINGML_NS, "val", "") in UNTOLD_CELL_TEXT_DIRECTIONS:
        return False
    actual = (
        "horizontal"
        if direction is None
        else word_shown_text_direction(
            ns_attr(direction, WORDPROCESSINGML_NS, "val", "")
        )
    )
    return actual == expected


UNTOLD_WIDTH = math.nan
"""The width of a cell Word and LibreOffice lay out at different widths.

It is no number, so it matches no width and makes no column equal to
another (:func:`cell_width_twips`)."""


def grid_column_widths(table: ET.Element | None) -> list[float | None]:
    """The table's ``w:gridCol`` widths in twips, None for one that states none."""
    return [
        length_twips(ns_attr(column, WORDPROCESSINGML_NS, "w", ""))
        for column in child_elements(
            first_child(table, "tblGrid", ns=WORDPROCESSINGML_NS),
            "gridCol",
            ns=WORDPROCESSINGML_NS,
        )
    ]


def cell_width_twips(
    grid_widths: list[float | None],
    item: GridCell,
) -> float | None:
    """The width one cell is laid out at, in twips, or None when nothing states one.

    Word sizes a column from the ``w:tcW`` of its cells, a width in twips
    (``w:type`` ``dxa``, its default); the ``w:gridCol`` widths are its
    record of the last layout and stand in only for a cell that states no
    such width. LibreOffice lays the table out from the grid whatever the
    layout type, and saves the grid's width as the cell's. Where the two
    disagree the applications show different widths, and the cell's width
    is :data:`UNTOLD_WIDTH`.
    """
    covered = grid_widths[item.column : item.column + item.span]
    grid = None if len(covered) != item.span or any(value is None for value in covered) else float(sum(covered))
    width = first_child(cell_properties(item.cell), "tcW", ns=WORDPROCESSINGML_NS)
    raw = length_twips(ns_attr(width, WORDPROCESSINGML_NS, "w", ""))
    if raw is None or ns_attr(width, WORDPROCESSINGML_NS, "type", "dxa") != "dxa":
        return grid
    if grid is not None and not numbers_close(raw, grid, TABLE_COLUMN_WIDTH_TOLERANCE_TWIPS):
        return UNTOLD_WIDTH
    return float(raw)


def table_column_widths(table: ET.Element | None) -> list[list[float]]:
    """For each visible column, the widths of the cells that fill exactly it.

    Columns are counted as :func:`visible_grid_boundaries` draws them, so a
    sliver grid column is no column of its own and a cell spanning it and
    one real column fills that column. Cells spanning several visible
    columns say nothing about one column and are left out; a column no cell
    fills alone has an empty list.
    """
    grid_widths = grid_column_widths(table)
    grid = table_grid(table)
    boundaries = visible_grid_boundaries(table)
    count = max(visible_grid_width(table, grid), visible_boundary(boundaries, len(grid_widths)))
    columns: list[list[float]] = [[] for _ in range(count)]
    for cells in grid:
        for item in cells:
            if visible_span(boundaries, item) != 1:
                continue
            width = cell_width_twips(grid_widths, item)
            if width is not None:
                columns[visible_boundary(boundaries, item.column)].append(width)
    if not grid:
        columns = [[value] for value in grid_widths if value is not None]
    return columns


def check_word_table_equal_columns(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every cell of a selected table is laid out at one width.

    A cell whose width cannot be told (:data:`UNTOLD_WIDTH`) is equal to none.
    """
    columns = [widths for widths in table_column_widths(table_at(doc, rule.params["table_index"])) if widths]
    widths = [width for column in columns for width in column]
    return (
        len(columns) >= 2
        and not any(math.isnan(width) for width in widths)
        and max(widths) - min(widths) <= EQUAL_COLUMN_WIDTH_TOLERANCE_TWIPS
    )


def check_word_table_column_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every cell of a selected visible column is laid out at the requested width (:func:`table_column_widths`).

    The width is the asked one within :data:`EXPECTED_COLUMN_WIDTH_TOLERANCE_TWIPS`,
    so a column LibreOffice has saved twice still has it.
    """
    columns = table_column_widths(table_at(doc, rule.params["table_index"]))
    column_index = rule.params["column_index"]
    if column_index < 1 or column_index > len(columns):
        return False
    expected = rule.params["expected_width_cm"] * TWIPS_PER_CENTIMETER
    widths = columns[column_index - 1]
    return bool(widths) and all(
        numbers_close(width, expected, EXPECTED_COLUMN_WIDTH_TOLERANCE_TWIPS)
        for width in widths
    )


def check_word_table_header_row(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected physical row repeats as a table header.

    Word and LibreOffice repeat only the unbroken run of ``w:tblHeader``
    rows that starts at the first row (:func:`word_table_header_row_count`);
    a row marked below an unmarked one stays where it is.
    """
    table = table_at(doc, rule.params["table_index"])
    rows = table_rows(table)
    row_index = rule.params.get("row_index", 1)
    if row_index < 1 or row_index > len(rows):
        return False
    actual = row_index <= word_table_header_row_count(table)
    return actual == rule.params.get("expected_repeat", True)


SORTABLE_NUMBER = re.compile(
    r"(?P<sign>[+-]?)[$€£¥￥]?(?P<digits>\d{1,3}(?:,\d{3})+|\d+)(?P<fraction>\.\d+)?(?P<percent>%?)"
)
"""A cell value Word's numeric sort reads as a number: an optional sign and
currency symbol, digits with or without thousands separators, a fraction and
a percent sign."""


def sortable_number(text: str) -> float | None:
    """The number one normalized cell text shows, or None when it is not one."""
    plain = finite_float_text(text)
    if plain is not None:
        return float(plain)
    match = SORTABLE_NUMBER.fullmatch(text)
    if match is None:
        return None
    value = float(match["digits"].replace(",", "") + (match["fraction"] or ""))
    if match["sign"] == "-":
        value = -value
    return value / 100.0 if match["percent"] else value


def table_data_rows(table: ET.Element, header_rows: int) -> list[tuple[str, ...]]:
    """The sort text (:func:`cell_sort_text`) of every cell of each row below the header rows."""
    return [tuple(cell_sort_text(cell) for cell in row_cells(row)) for row in table_rows(table)[header_rows:]]


def cell_sort_text(cell: ET.Element) -> str:
    """A cell's visible text as a sort reads it.

    Each word is normalized as :func:`norm_key` normalizes text, and the
    words stay apart by one space: the applications' collations sort a
    space before any letter or digit, so ``Li Na`` comes before ``Lim Ah``
    and ``New York`` before ``Newark``, which text with its spaces dropped
    would put the other way round.
    """
    words = (norm_key(word) for word in word_element_display_text(cell).split())
    return " ".join(word for word in words if word)


UNIT_NUMBER = re.compile(
    r"(?P<prefix>\D*?)(?P<digits>\d{1,3}(?:,\d{3})+|\d+)(?P<fraction>\.\d+)?(?P<unit>\D*)"
)
"""A cell value holding one number with words around it: ``9 kg``,
``No. 12``, ``第3名``."""

UNIT_NUMBER_SIGNS = {"-": -1.0, "−": -1.0, "+": 1.0}
"""A sign standing alone before a number, which belongs to the number rather
than to its unit."""


def unit_number(text: str) -> tuple[str, float] | None:
    """The unit and the number of a value written as one number with a unit, or None.

    The unit is the text around the number with its spaces dropped, the part
    before and the part after kept apart, so ``9 kg`` and ``10kg`` share one.
    """
    match = UNIT_NUMBER.fullmatch(text)
    if match is None:
        return None
    prefix = re.sub(r"\s+", "", match["prefix"])
    sign = UNIT_NUMBER_SIGNS.get(prefix)
    value = float(match["digits"].replace(",", "") + (match["fraction"] or ""))
    if sign is not None:
        prefix, value = "", sign * value
    return prefix + "|" + re.sub(r"\s+", "", match["unit"]), value


def unit_numbers(values: list[str]) -> list[float] | None:
    """A column's numbers when every value is a number with the same unit, else None.

    Word's numeric sort orders ``9 kg``, ``10 kg`` and ``100 kg`` by the
    number, as anyone reading the column does; the unit has to be one for
    the whole column, since ``500 g`` and ``1 kg`` are not ordered by their
    numbers.
    """
    readings = [unit_number(value) for value in values]
    if any(reading is None for reading in readings):
        return None
    units = {reading[0] for reading in readings if reading is not None}
    return [reading[1] for reading in readings if reading is not None] if len(units) == 1 else None


SORTABLE_TIME = re.compile(
    r"(?P<hour>\d{1,2}):(?P<minute>\d{2})(?::(?P<second>\d{2}))?\s*(?:(?P<half>[ap])\.?\s*m\.?)?"
)
"""A time of day: ``9:00``, ``14:30:15``, ``2:30 pm``."""


def sortable_time(value: str) -> int | None:
    """The seconds since midnight one cell value shows as a time of day, or None."""
    match = SORTABLE_TIME.fullmatch(value)
    if match is None:
        return None
    hour, minute, second = int(match["hour"]), int(match["minute"]), int(match["second"] or 0)
    if match["half"]:
        if not 1 <= hour <= 12:
            return None
        hour = hour % 12 + (12 if match["half"] == "p" else 0)
    if hour > 23 or minute > 59 or second > 59:
        return None
    return (hour * 60 + minute) * 60 + second


WORD_SORT_DATE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?")
"""A date written year first: 2024-03-05, 2024/3/5, 2024.3.5, 2024年3月5日."""

NUMERIC_DATE = re.compile(r"(\d{1,2})\s*([-/.])\s*(\d{1,2})\s*\2\s*(\d{4}|\d{2})")
"""A date written year last: 12/01/2022, 1.12.2022, 12-1-22. Which of the
first two numbers is the month depends on the locale (:data:`DATE_READINGS`)."""

MONTH_NAMES = {
    name: number
    for number, month in enumerate(
        ("january", "february", "march", "april", "may", "june", "july",
         "august", "september", "october", "november", "december"),
        start=1,
    )
    for name in (month, month[:3])
} | {"sept": 9}
"""English month names and their abbreviations, as a date spells them."""

NAMED_MONTH_DATES = (
    re.compile(r"(?P<month>[a-z]+)\.?\s*(?P<day>\d{1,2})(?:st|nd|rd|th)?\s*,?\s*(?P<year>\d{4})"),
    re.compile(r"(?P<day>\d{1,2})(?:st|nd|rd|th)?\s*(?P<month>[a-z]+)\.?\s*,?\s*(?P<year>\d{4})"),
)
"""A date with its month named: March 5, 2024; Mar. 5 2024; 5 March 2024."""

DATE_READINGS = ("month_first", "day_first")
"""The two orders a year-last date can put its month and day in: the US
12/01/2022 is the first of December, the European 12.01.2022 the twelfth of
January."""


def sortable_date(value: str, reading: str) -> tuple[int, int, int] | None:
    """A cell's value as (year, month, day) when it reads as a date, else None.

    ``reading`` (one of :data:`DATE_READINGS`) says which of the first two
    numbers of a year-last date is the month; a two-digit year is read as
    Windows reads it, 00-29 in this century and 30-99 in the last.
    """
    if match := WORD_SORT_DATE.fullmatch(value):
        year, month, day = int(match[1]), int(match[2]), int(match[3])
    elif match := NUMERIC_DATE.fullmatch(value):
        first, second, year = int(match[1]), int(match[3]), int(match[4])
        if len(match[4]) == 2:
            year += 2000 if year < 30 else 1900
        month, day = (first, second) if reading == "month_first" else (second, first)
    else:
        named = next((found for pattern in NAMED_MONTH_DATES if (found := pattern.fullmatch(value))), None)
        if named is None or named["month"] not in MONTH_NAMES:
            return None
        year, month, day = int(named["year"]), MONTH_NAMES[named["month"]], int(named["day"])
    try:
        datetime.date(year, month, day)
    except ValueError:
        return None
    return year, month, day


def column_sort_orders(rows: list[tuple[str, ...]], column_index: int) -> list[list]:
    """One column's values under each order Word's Sort dialog can put them in.

    A column whose every value reads as a number sorts numerically -- also
    when each carries the same unit, as ``9 kg`` does -- one whose every
    value reads as a time of day sorts by time, and one whose every value
    reads as a date sorts by date. A year-last date column is read with its
    month first and with its day first, and is sorted under each reading
    that reads every value: where both do, the column does not say which
    the author meant, and either order is a sort by date. Text sorts in
    each of the collations the applications use
    (:data:`~..rules_common.TEXT_COLLATIONS`): case, width and accents are
    folded, so an accented name sorts among its plain letters, a space
    before any letter, and Chinese characters sort by pinyin -- before or
    after Latin letters -- or by radical and stroke, as LibreOffice does
    outside a Chinese locale. A row too short for the column yields no
    values at all.
    """
    if column_index < 1 or any(column_index > len(row) for row in rows):
        return []
    values = [row[column_index - 1] for row in rows]
    numbers = [sortable_number(value) for value in values]
    if all(number is not None for number in numbers):
        return [[float(number) for number in numbers if number is not None]]
    measures = unit_numbers(values)
    if measures is not None:
        return [measures]
    times = [sortable_time(value) for value in values]
    if all(time is not None for time in times):
        return [times]
    readings = ([sortable_date(value, reading) for value in values] for reading in DATE_READINGS)
    date_orders = [dates for dates in readings if all(date is not None for date in dates)]
    if date_orders:
        return date_orders
    return [[collation(value) for value in values] for collation in TEXT_COLLATIONS]


def check_word_table_sort(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """A selected table's rows are the seed's rows, sorted by one column.

    Sorting moves whole rows, so the rows below the header have to be the
    seed table's rows, each cell still beside the cells it started with, and
    no row dropped or added; only then is the column's order the result of
    a sort. Without the seed the rows cannot be told apart from a column
    rewritten on its own, and the rule fails.
    """
    table = table_at(doc, rule.params["table_index"])
    seed = context.seed_document() if context is not None else None
    seed_table = table_at(seed, rule.params["table_index"]) if seed is not None else None
    if table is None or seed_table is None:
        return False
    header_rows = rule.params.get("header_rows", 1)
    rows = table_data_rows(table, header_rows)
    if Counter(rows) != Counter(table_data_rows(seed_table, header_rows)):
        return False
    descending = rule.params["direction"] == "descending"
    return any(
        len(values) >= 2 and values == sorted(values, reverse=descending)
        for values in column_sort_orders(rows, rule.params["column_index"])
    )


# ---------------------------------------------------------------------------
# Table formatting
# ---------------------------------------------------------------------------


FLOATING_TABLE_ALIGNMENTS = frozenset({"left", "center", "right"})
"""The ``ST_XAlign`` values that align a floating table as ``w:jc`` aligns an inline one."""


def floating_table_alignment(position: ET.Element) -> str | None:
    """The justification a floating table's ``w:tblpPr`` places it at, or None when it is not aligned.

    A ``w:tblpXSpec`` of left, center or right relative to the margin or the
    column (``w:horzAnchor`` margin, or text, which an omitted anchor
    means) aligns the table so. Without one, ``w:tblpX`` is an offset from
    that anchor, and an offset of 0, which an omitted one is, sets the table
    at the left margin where a left-aligned table sits. A table placed
    relative to the page, at any other offset, or ``inside`` or ``outside``
    is positioned, not aligned.
    """
    if ns_attr(position, WORDPROCESSINGML_NS, "horzAnchor", "text") not in {"margin", "text"}:
        return None
    spec = ns_attr(position, WORDPROCESSINGML_NS, "tblpXSpec")
    if spec is not None:
        return spec if spec in FLOATING_TABLE_ALIGNMENTS else None
    return "left" if length_twips(ns_attr(position, WORDPROCESSINGML_NS, "tblpX", "0")) == 0 else None


def check_word_table_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected table has the requested horizontal justification.

    An inline table's own ``w:jc`` decides, then its table style chain
    (:func:`table_stated_justification`); a table neither states is left
    aligned, and one whose alignment cannot be told -- the style alone
    centring it, which LibreOffice ignores -- fails every value. A floating
    table (``w:tblpPr``) is placed by its position, which Word and
    LibreOffice lay it out by whatever its ``w:jc`` says
    (:func:`floating_table_alignment`).
    """
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    position = first_child(table_properties(table), "tblpPr", ns=WORDPROCESSINGML_NS)
    actual = table_stated_justification(doc, table) if position is None else floating_table_alignment(position)
    return actual is not None and compare_word_justification(actual, rule.params["expected_alignment"])


FLOATING_TABLE_POSITION = {
    "horizontal_alignment": ("tblpXSpec", None, {"left": "left", "center": "center", "right": "right"}),
    "horizontal_anchor": ("horzAnchor", "text", {"page": "page", "margin": "margin", "column": "text"}),
    "vertical_alignment": ("tblpYSpec", None, {"top": "top", "center": "center", "bottom": "bottom"}),
    "vertical_anchor": ("vertAnchor", "margin", {"page": "page", "margin": "margin", "paragraph": "text"}),
}
"""Each floating-position parameter: the ``w:tblpPr`` attribute that stores
it, the value an omitted attribute means (None where omitting it states no
alignment, only a numeric offset), and the schema value each choice is
written as. The anchors are named as Word's Table Positioning dialog names
them; the file writes Word's "Column" and "Paragraph" as ``text``, the only
spelling ``ST_HAnchor``/``ST_VAnchor`` allow."""


def check_word_table_floating_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A floating table has the requested alignments and anchors.

    Values are compared as the schema spells them, case included, so a value
    outside ``ST_XAlign``/``ST_YAlign``/``ST_HAnchor``/``ST_VAnchor``, which
    Word and LibreOffice do not apply, never matches.
    """
    table = table_at(doc, rule.params["table_index"])
    position = first_child(table_properties(table), "tblpPr", ns=WORDPROCESSINGML_NS)
    if position is None:
        return False
    for name, (attribute, default, values) in FLOATING_TABLE_POSITION.items():
        wanted = values.get(norm_key(rule.params.get(name)))
        actual = ns_attr(position, WORDPROCESSINGML_NS, attribute, default)
        if wanted is None or actual != wanted:
            return False
    return True


def check_word_table_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected table width matches an explicitly named unit.

    A ``pct`` width is stored either in fiftieths of a percent or, as
    ISO/IEC 29500 also allows, as a percentage written with its sign.
    """
    table = table_at(doc, rule.params["table_index"])
    width = first_child(table_properties(table), "tblW", ns=WORDPROCESSINGML_NS)
    stored = ns_attr(width, WORDPROCESSINGML_NS, "w", "").strip()
    width_type = ns_attr(width, WORDPROCESSINGML_NS, "type", "")
    unit = rule.params["unit"]
    if unit == "percent" and width_type == "pct" and stored.endswith("%"):
        percent = finite_float_text(stored[:-1])
        raw = None if percent is None else float(percent) * 50.0
    else:
        raw = length_twips(stored) if width_type != "pct" else word_decimal_number_value(stored)
    if raw is None or (unit == "percent" and width_type != "pct"):
        return False
    if unit == "centimeters" and width_type not in {"dxa", ""}:
        return False
    actual = raw / (50.0 if unit == "percent" else TWIPS_PER_CENTIMETER)
    tolerance = (
        TABLE_WIDTH_PERCENT_TOLERANCE
        if unit == "percent"
        else CENTIMETER_TOLERANCE
    )
    return compare_number(
        actual,
        rule.params["expected_width"],
        Compare(rule.params.get("width_comparison", Compare.EQUALS)),
        tolerance,
    )


def check_word_table_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One selected table's style, by id or name, matches.

    Only a style styles.xml defines counts (see :func:`table_style_element`),
    so a table naming an undefined id has no style to match or to differ.
    ``not_equals`` is a negation and covers every selected table: with no
    ``table_index`` each table must have a style that is neither the id nor
    the name asked for.
    """
    comparison = Compare(rule.params.get("style_comparison", Compare.EQUALS))
    expected = rule.params["expected_style"]

    def style_values(table: ET.Element) -> list[str]:
        style = table_style_element(doc, table)
        return [
            value
            for value in (
                ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""),
                ns_attr(first_child(style, "name", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", ""),
            )
            if value
        ]

    tables = tables_selected(doc, rule.params)
    if comparison == Compare.NOT_EQUALS:
        return bool(tables) and all(
            values and all(not compare_text(value, expected, Compare.EQUALS) for value in values)
            for values in map(style_values, tables)
        )
    return any(
        compare_text(value, expected, comparison)
        for table in tables
        for value in style_values(table)
    )


def check_word_table_style_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected table does or does not use a table style styles.xml defines."""
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    actual = table_style_element(doc, table) is not None
    return actual == rule.params.get("expected_present", True)


def check_word_table_look(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One table-look option is enabled or disabled as requested.

    The switches are read through :func:`word_table_look`, so the legacy
    hex ``w:val`` bitmask counts where no named attribute states a switch,
    and a table stating neither, or with no ``w:tblLook`` at all, has the
    switches a new table gets. A named attribute spelled so that Word and
    LibreOffice read it differently cannot be read
    (:func:`~..ooxml.word_on_off_value`) and fails both ways.
    """
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    attribute, inverted = TABLE_LOOK_OPTIONS[rule.params["option"]]
    stored = word_table_look(table)[attribute]
    actual = not stored if inverted else stored
    return actual == rule.params.get("expected_enabled", True)


def check_word_table_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every cell of a selected table shows the requested fill.

    The table's own shading and each cell's shading are read together as
    :func:`cell_fill_colors` does, so a table shaded cell by cell counts, and
    a table-level fill that a cell covers with its own does not.
    """
    table = table_at(doc, rule.params["table_index"])
    grid = table_grid(table)
    cells = [item for row in grid for item in row]
    return table is not None and bool(cells) and all(
        fill_color_matches(cell_fill_colors(doc, table, grid, item), rule.params["expected_color"])
        for item in cells
    )


def table_neighbour_blocks(
    doc: OpenXmlPackage,
    table: ET.Element,
) -> tuple[ET.Element | None, ET.Element | None]:
    """The body blocks directly above and below a top-level table.

    Blocks are read as :func:`word_body_block_items` lists them: a block
    content control is looked through, as :meth:`OpenXmlPackage.word_tables`
    does, and markup between blocks that draws nothing -- bookmark,
    permission, proofing and range markers -- is passed over, so a caption
    Word bookmarks for a cross-reference still sits against its table.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    blocks = [
        block
        for child in child_elements(body, ns=WORDPROCESSINGML_NS)
        for block in word_body_block_items(child)
    ]
    try:
        index = next(i for i, block in enumerate(blocks) if block is table)
    except StopIteration:
        return None, None
    above = blocks[index - 1] if index else None
    below = blocks[index + 1] if index + 1 < len(blocks) else None
    return above, below


def block_shows_caption(doc: OpenXmlPackage, block: ET.Element | None, wanted: str) -> bool:
    """Whether a neighbouring block is a paragraph showing the caption text."""
    return (
        block is not None
        and local_name(block.tag) == "p"
        and wanted in norm_key(word_element_display_text(block, doc))
    )


def check_word_table_caption_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Whether a table's caption paragraph sits above or below it.

    A caption stored as table metadata has no position at all -- it is not
    a paragraph -- so this reads the visible paragraph beside the table
    (:func:`table_neighbour_blocks`), which is the one a task about
    placement means.
    """
    table = table_at(doc, rule.params["table_index"])
    expected = stated_choice(rule.params.get("expected_position"), ("above", "below"))
    wanted = norm_key(rule.params.get("expected_caption"))
    if table is None or not expected or not wanted:
        return False
    above, below = table_neighbour_blocks(doc, table)
    return block_shows_caption(doc, above if expected == "above" else below, wanted)


def check_word_table_caption(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A paragraph directly above or below a table shows the caption text.

    ``w:tblCaption`` is the table's alt-text title, which is never drawn on
    the page, so it is not a caption; neither is hidden text. The
    neighbours are :func:`table_neighbour_blocks`'s.
    """
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    expected = norm_key(rule.params["expected_caption"])
    if not expected:
        return False
    return any(block_shows_caption(doc, block, expected) for block in table_neighbour_blocks(doc, table))


def check_word_table_border_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """All requested visual table-border segments have one style."""
    table = table_at(doc, rule.params["table_index"])
    if table is None:
        return False
    expected = rule.params["expected_style"]
    return all_border_segments_match(
        doc,
        table_border_segments(doc, table, rule.params["side"]),
        lambda border: border_style_matches(border, expected),
        match_all_candidates=word_border_style_key(expected) == "none",
    )


def check_word_table_border_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """All requested visual table-border segments have one point width."""
    segments = table_border_segments(
        doc,
        table_at(doc, rule.params["table_index"]),
        rule.params["side"],
    )
    return all_border_segments_match(
        doc,
        segments,
        lambda border: border_width_matches(border, rule.params["expected_points"]),
    )


def check_word_table_border_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """All requested visual table-border segments have one color."""
    segments = table_border_segments(
        doc,
        table_at(doc, rule.params["table_index"]),
        rule.params["side"],
    )
    return all_border_segments_match(
        doc,
        segments,
        lambda border: border_color_matches(doc, border, rule.params["expected_color"]),
    )


# ---------------------------------------------------------------------------
# Cell structure and content
# ---------------------------------------------------------------------------


def check_word_table_cell_exists(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected physical cell exists or is absent as requested.

    A cell is made absent by merging it away or by removing its row, which
    both leave the table standing; deleting the whole table is not that. So
    ``expected_exists`` false holds only when the table the cell is indexed
    in is still there -- a missing table is a missing table, not a cell that
    was merged out of it -- and never when the table itself is gone.
    """
    expected = rule.params.get("expected_exists", True)
    if not expected and table_at(doc, rule.params["table_index"]) is None:
        return False
    return (selected_cell(doc, rule) is not None) == expected


def check_word_table_cell_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Visible text in one cell matches one expected value.

    A cell the table, row or column index does not name fails every
    comparison, ``not_contains`` included: a deleted cell holds no text,
    but that is not the text being removed from it. A cell that is there
    but shows no text is read as empty: it does not contain or equal the
    text, so the negations pass and the positive comparisons fail.
    """
    cell = selected_cell(doc, rule)
    comparison = Compare(rule.params.get("text_comparison", Compare.CONTAINS))
    if cell is None or not norm_key(rule.params["expected_text"]):
        return False
    shown = shown_table_text(doc, cell)
    if not norm_key(shown):
        return comparison in (Compare.NOT_CONTAINS, Compare.NOT_EQUALS)
    return compare_text(shown, rule.params["expected_text"], comparison)


def check_word_table_contains_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Visible text in one selected table contains the requested text."""
    table = table_at(doc, rule.params["table_index"])
    expected = norm_key(rule.params["expected_text"])
    return (
        table is not None
        and bool(expected)
        and expected in norm_key(shown_table_text(doc, table))
    )


def shown_table_text(
    doc: OpenXmlPackage,
    element: ET.Element | None,
    drawn: Callable[[ET.Element, ET.Element | None], bool] | None = None,
) -> str:
    """The text a table, or one of its cells, shows (:func:`word_shown_text_pieces`).

    Field instructions, tracked deletions and moved-away text, and runs
    hidden with ``w:vanish`` show nothing. A table nested in a cell shows
    its text in that cell; a text box anchored there floats over the page
    with text of its own, which is not the cell's. With ``drawn``
    (:func:`~.word_dom.word_run_drawn_test`) a run it finds no reader sees
    -- 1 pt, or white on white -- shows nothing either.
    """
    if element is None:
        return ""
    parents = {child: parent for parent in element.iter() for child in parent}
    run_tag = qname(WORDPROCESSINGML_NS, "r")
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")

    def in_text_box(node: ET.Element) -> bool:
        ancestor = parents.get(node)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        return ancestor is not None

    def seen(node: ET.Element) -> bool:
        if drawn is None:
            return True
        run = parents.get(node)
        while run is not None and run.tag != run_tag:
            run = parents.get(run)
        paragraph = parents.get(run) if run is not None else None
        while paragraph is not None and paragraph.tag != paragraph_tag:
            paragraph = parents.get(paragraph)
        return run is None or drawn(run, paragraph)

    return "".join(
        text for node, text in word_shown_text_pieces(element, doc) if not in_text_box(node) and seen(node)
    )


def cell_merge_directions(table: ET.Element, grid: TableGrid, item: GridCell) -> set[str]:
    """Return the directions in which Word merges one cell with others.

    A merge marker alone merges nothing: vertically it takes a restart and
    the continuation below it (:func:`vertical_merge_state`), horizontally a
    grid span that covers table columns or a legacy ``w:hMerge`` pair
    (:func:`horizontal_merge_state`).
    """
    directions = {"horizontal"} if horizontal_merge_state(table, grid, item) else set()
    if vertical_merge_state(grid, item) != "none":
        directions.add("vertical")
    return directions


def check_word_table_merged_cell_exists(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected table contains a horizontal or vertical merged cell."""
    tables = tables_selected(doc, rule.params)
    direction = stated_choice(
        rule.params.get("merge_direction"),
        ("any", "horizontal", "vertical"),
        "any",
    )
    if not tables or not direction:
        return False

    def matches(table: ET.Element, grid: TableGrid, item: GridCell) -> bool:
        directions = cell_merge_directions(table, grid, item)
        return bool(directions) and (
            direction == "any" or direction in directions
        )

    actual = any(
        matches(table, grid, item)
        for table in tables
        for grid in (table_grid(table),)
        for row in grid
        for item in row
    )
    return actual == rule.params.get("expected_present", True)


FIELD_SWITCH = re.compile(r"\\[#@*!]")
"""Where a formula field's expression ends: at its first format switch."""


WORD_FIELD_NAMES = frozenset(
    """
    ADDRESSBLOCK ADVANCE ASK AUTHOR AUTONUM AUTONUMLGL AUTONUMOUT AUTOTEXT AUTOTEXTLIST
    BARCODE BIBLIOGRAPHY BIDIOUTLINE CITATION COMMENTS COMPARE CREATEDATE DATABASE DATE
    DISPLAYBARCODE DOCPROPERTY DOCVARIABLE EDITTIME EQ FILENAME FILESIZE FILLIN
    FORMCHECKBOX FORMDROPDOWN FORMTEXT GOTOBUTTON GREETINGLINE HYPERLINK IF
    INCLUDEPICTURE INCLUDETEXT INDEX INFO KEYWORDS LASTSAVEDBY LINK LISTNUM MACROBUTTON
    MERGEBARCODE MERGEFIELD MERGEREC MERGESEQ NEXT NEXTIF NOTEREF NUMCHARS NUMPAGES
    NUMWORDS PAGE PAGEREF PRINT PRINTDATE PRIVATE QUOTE RD REF REVNUM SAVEDATE SECTION
    SECTIONPAGES SEQ SET SKIPIF STYLEREF SUBJECT SYMBOL TA TC TEMPLATE TIME TITLE TOA TOC
    USERADDRESS USERINITIALS USERNAME XE
    """.split()
)
"""The field names Word defines, which a task's field code opens with."""


def cell_field_matches(instruction: str, expected: str) -> bool:
    """Whether a cell's field instruction is the field a task spells.

    A named field is compared as :func:`word_field_instruction_matches`
    compares it, so ``PAGE`` is not ``NUMPAGES`` or ``PAGEREF``. An
    ``expected`` that does not open with a Word field name is a label the
    instruction carries instead, such as the sequence name ``Record`` in
    ``SEQ Record \\* ARABIC``: it has to be one of the field's arguments
    whole, so a bookmark or sequence named ``PAGE`` never stands for the
    PAGE field. A formula field (``=SUM(ABOVE)``) is an expression rather
    than a name followed by arguments, so its expression up to the first
    switch is compared whole, with the leading ``=`` a task may leave out,
    spacing and case ignored: ``= SUM(ABOVE)`` is the same formula and
    ``=SUM(ABOVE)*2`` is another.
    """
    if not norm_key(expected):
        return False
    if not instruction.strip().startswith("="):
        if word_field_instruction_matches(instruction, expected):
            return True
        return word_field_name(expected) not in WORD_FIELD_NAMES and norm_key(expected) in {
            norm_key(argument) for argument in word_field_arguments(instruction)
        }

    def expression(text: str) -> str:
        return norm_key(FIELD_SWITCH.split(text)[0]).lstrip("=")

    return expression(instruction) == expression(expected)


def check_word_table_cell_field_code(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell contains one requested field (see :func:`cell_field_matches`)."""
    wanted = str(rule.params["expected_code"] or "")
    return any(
        cell_field_matches(instruction, wanted)
        for instruction in word_element_field_code_list(selected_cell(doc, rule))
    )


def check_word_table_cell_merge_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected physical cell is merged with another in either direction."""
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    table, grid, item = selected
    return bool(cell_merge_directions(table, grid, item)) == rule.params.get(
        "expected_present",
        True,
    )


def check_word_table_cell_grid_span(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell spans the requested number of grid columns.

    The span counts visible columns, so a ``w:gridSpan`` that only takes in
    a sliver column (:data:`SLIVER_GRID_COLUMN_TWIPS`) is a span of one. A
    span over several columns is read only where it widens the cell over the
    columns the rest of the table has (:func:`span_covers_table_columns`);
    otherwise the cell is as wide as the one below it and Word shows no merge.
    """
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    table, grid, item = selected
    span = visible_span(visible_grid_boundaries(table), item)
    if span > 1 and not span_covers_table_columns(table, grid, item):
        return False
    return span == rule.params["expected_span"]


def row_grid_after(row: ET.Element) -> int:
    """The grid columns a row leaves empty after its last cell (``w:gridAfter``)."""
    after = word_decimal_number_value(
        ns_attr(
            first_child(
                first_child(row, "trPr", ns=WORDPROCESSINGML_NS),
                "gridAfter",
                ns=WORDPROCESSINGML_NS,
            ),
            WORDPROCESSINGML_NS,
            "val",
            "",
        )
    )
    return after if after is not None and after > 0 else 0


def span_covers_table_columns(table: ET.Element, grid: TableGrid, item: GridCell) -> bool:
    """Whether a spanning cell covers as many columns as its span says.

    The row may not reach past the columns ``w:tblGrid`` defines (the widest
    other row where the table has no grid): a span added beside cells that
    were never removed pushes the row past the grid, and the merged cell
    then stands over a single column. Columns are the visible ones
    (:func:`visible_grid_boundaries`): the span has to cover at least two,
    and every boundary inside it must also be one another row's cells start
    at, since a boundary no row uses is not a column a user can see.
    """
    rows = table_rows(table)
    others = [cells for index, cells in enumerate(grid) if index != item.row]
    columns = len(
        child_elements(
            first_child(table, "tblGrid", ns=WORDPROCESSINGML_NS),
            "gridCol",
            ns=WORDPROCESSINGML_NS,
        )
    )
    if not columns:
        columns = max(
            (
                cells[-1].column + cells[-1].span + row_grid_after(rows[cells[-1].row])
                for cells in others
                if cells
            ),
            default=0,
        )
    cells = grid[item.row]
    reach = cells[-1].column + cells[-1].span + row_grid_after(rows[item.row])
    if reach > columns:
        return False
    boundaries = visible_grid_boundaries(table)
    first = visible_boundary(boundaries, item.column)
    last = visible_boundary(boundaries, item.column + item.span)
    if last - first < 2:
        return False
    starts = {visible_boundary(boundaries, other.column) for cells in others for other in cells}
    return all(boundary in starts for boundary in range(first + 1, last))


def check_word_table_cell_vertical_merge(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell starts, continues, or is outside a vertical merge.

    The state is the merge Word makes (:func:`vertical_merge_state`), so a
    restart with nothing continuing it, or a continuation with no restart
    above, reads "none".
    """
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    _, grid, item = selected
    return vertical_merge_state(grid, item) == rule.params["expected_state"]


def cell_text_paragraphs(doc: OpenXmlPackage, cell: ET.Element | None) -> list[ET.Element]:
    """The cell's own paragraphs (:func:`cell_paragraphs`) that show text a reader sees.

    A paragraph is an item of what the cell says only when it draws some of
    its text (:func:`~.word_dom.word_paragraph_drawn_text`): an empty
    paragraph, or one holding only 1 pt or white type, numbered or not, is
    no item a reader sees numbered.
    """
    drawn = word_run_drawn_test(doc)
    return [
        paragraph
        for paragraph in cell_paragraphs(cell)
        if norm_key(word_paragraph_drawn_text(paragraph, doc, drawn))
    ]


def check_word_table_cell_numbering_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell does or does not contain effective numbering.

    Numbering is present when a paragraph showing text is numbered
    (:func:`cell_text_paragraphs`): an empty numbered paragraph with its
    mark in 1 pt white type numbers nothing a reader sees. Its absence asks
    that no paragraph of the cell be numbered, so a numbered empty line
    there, whose number may well show, is numbering.
    """
    cell = selected_cell(doc, rule)
    if cell is None:
        return False
    expected = rule.params.get("expected_present", True)
    actual = any(
        word_paragraph_numbering_level(doc, paragraph) is not None
        for paragraph in (cell_text_paragraphs(doc, cell) if expected else cell_paragraphs(cell))
    )
    return actual == expected


def check_word_table_cell_numbering_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell contains the requested effective numbering format on a paragraph showing text
    (:func:`cell_text_paragraphs`)."""
    return any(
        word_paragraph_numbering_matches(
            doc,
            paragraph,
            rule.params["expected_format"],
            rule.params.get("expected_level_text", ""),
        )
        for paragraph in cell_text_paragraphs(doc, selected_cell(doc, rule))
    )


# ---------------------------------------------------------------------------
# Cell formatting
# ---------------------------------------------------------------------------


def check_word_table_cell_horizontal_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every nonblank paragraph in one cell has the requested alignment."""
    paragraphs = [
        paragraph
        for paragraph in cell_paragraphs(selected_cell(doc, rule))
        if norm_key(word_element_display_text(paragraph, doc))
    ]
    expected = word_alignment_key(rule.params["expected_alignment"])
    return bool(paragraphs) and all(
        word_paragraph_justification(doc, paragraph) == expected
        for paragraph in paragraphs
    )


def check_word_table_cell_vertical_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell has the requested vertical alignment.

    The nearest of the cell's ``w:tcPr`` and the table style's cell
    properties that states ``w:vAlign`` decides (:func:`cell_property_sources`),
    so a table style that centres its cells, or its header row's, counts; a
    cell nothing aligns sits at the top. Where Word and LibreOffice rank the
    style's conditional formats differently and so align the cell
    differently, the alignment cannot be told and no value matches.
    """
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    aligned = {
        norm_key(ns_attr(nearest_property(sources, "vAlign"), WORDPROCESSINGML_NS, "val", "")) or "top"
        for _reader, sources in cell_property_sources(doc, *selected)
    }
    return len(aligned) == 1 and aligned == {norm_key(rule.params["expected_alignment"])}


def check_word_table_cell_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected cell is laid out at a centimeter width (:func:`cell_width_twips`).

    Only a width stated in twips (``w:type`` ``dxa``, its default) is a
    length; a percentage or an automatic width is not one, and the grid's
    width stands in for it. A cell whose ``w:tcW`` and grid columns
    disagree is shown at different widths by Word and LibreOffice and
    matches none.
    """
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    table, _grid, item = selected
    raw = cell_width_twips(grid_column_widths(table), item)
    return raw is not None and numbers_close(
        raw / TWIPS_PER_CENTIMETER,
        rule.params["expected_width_cm"],
        CENTIMETER_TOLERANCE,
    )


CELL_MARGIN_SIDE_NAMES = {
    "top": ("top",),
    "bottom": ("bottom",),
    "left": ("left", "start"),
    "right": ("right", "end"),
}
"""The ``w:tcMar``/``w:tblCellMar`` children that state each side; ``w:start``
and ``w:end`` are the Word 2010 names of the left and right ones."""

DEFAULT_CELL_MARGIN_TWIPS = {"top": 0, "bottom": 0, "left": 108, "right": 108}
"""The margins of a cell nothing states one for: Word's Normal Table style
(``TableNormal``) and LibreOffice's import both leave 0.19 cm on the left
and right and none above or below."""


def cell_margin_twips(doc: OpenXmlPackage, table: ET.Element, cell: ET.Element, side: str) -> float | None:
    """The margin one side of a cell is laid out with, in twips.

    The cell's own ``w:tcMar`` decides, then the table's ``w:tblCellMar``,
    then that of its table style and the styles that one is based on, then
    :data:`DEFAULT_CELL_MARGIN_TWIPS`. A margin of type ``nil`` is zero; one
    of another type than ``dxa`` is not a length and reads as None.
    """
    containers = [
        first_child(cell_properties(cell), "tcMar", ns=WORDPROCESSINGML_NS),
        first_child(table_properties(table), "tblCellMar", ns=WORDPROCESSINGML_NS),
    ] + [
        first_child(first_child(style, "tblPr", ns=WORDPROCESSINGML_NS), "tblCellMar", ns=WORDPROCESSINGML_NS)
        for style in word_style_chain(doc, word_table_style(doc, table))
    ]
    for container in containers:
        for name in CELL_MARGIN_SIDE_NAMES[side]:
            margin = first_child(container, name, ns=WORDPROCESSINGML_NS)
            if margin is None:
                continue
            kind = ns_attr(margin, WORDPROCESSINGML_NS, "type", "dxa")
            if kind == "nil":
                return 0.0
            if kind != "dxa":
                return None
            return length_twips(ns_attr(margin, WORDPROCESSINGML_NS, "w", ""))
    return float(DEFAULT_CELL_MARGIN_TWIPS[side])


def check_word_table_cell_margin(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected cell's effective margin matches a centimeter value (see :func:`cell_margin_twips`)."""
    cell = selected_cell(doc, rule)
    table = table_at(doc, rule.params["table_index"])
    side = rule.params["side"]
    if cell is None or table is None or side not in CELL_MARGIN_SIDE_NAMES:
        return False
    raw = cell_margin_twips(doc, table, cell, side)
    return raw is not None and numbers_close(
        raw / TWIPS_PER_CENTIMETER,
        rule.params["expected_cm"],
        CENTIMETER_TOLERANCE,
    )


def check_word_table_cell_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected cell's background shows the requested colour (see :func:`cell_fill_colors`)."""
    selected = selected_grid_cell(doc, rule)
    return selected is not None and fill_color_matches(
        cell_fill_colors(doc, *selected),
        rule.params["expected_color"],
    )


def check_word_table_cell_fill_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A selected cell's background is or is not painted with a colour.

    A background the applications paint differently (:func:`cell_fill_colors`)
    is neither.
    """
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return False
    colors = cell_fill_colors(doc, *selected)
    return colors is not None and bool(colors) == rule.params.get("expected_present", True)


CELL_BORDER_STYLE_SIDES = ("top", "bottom", "left", "right")
"""The four sides a cell border style is asked about."""


def selected_cell_side_segments(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[BorderSegment] | None:
    """The segments of the line on the side of the selected cell a rule names (:func:`cell_side_segments`)."""
    selected = selected_grid_cell(doc, rule)
    if selected is None:
        return None
    return cell_side_segments(doc, *selected, rule.params["side"])


def check_word_table_cell_border_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The line drawn on one side of a selected cell has the requested style.

    The cell's side is resolved like a table's (:func:`cell_edge_border`)
    and paired with each neighbouring cell's facing edge
    (:func:`cell_side_segments`), since Word draws one line there from
    whichever states a border; "none" requires every edge to draw nothing.
    """
    if not stated_choice(rule.params.get("side"), CELL_BORDER_STYLE_SIDES):
        return False
    segments = selected_cell_side_segments(doc, rule)
    if segments is None:
        return False
    expected = rule.params["expected_style"]
    return all_border_segments_match(
        doc,
        segments,
        lambda border: border_style_matches(border, expected),
        match_all_candidates=word_border_style_key(expected) == "none",
    )


def check_word_table_cell_border_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The line drawn on one side of a selected cell has the requested point width."""
    segments = selected_cell_side_segments(doc, rule)
    return segments is not None and all_border_segments_match(
        doc,
        segments,
        lambda border: border_width_matches(border, rule.params["expected_points"]),
    )


def check_word_table_cell_border_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The line drawn on one side of a selected cell has the requested colour."""
    segments = selected_cell_side_segments(doc, rule)
    return segments is not None and all_border_segments_match(
        doc,
        segments,
        lambda border: border_color_matches(doc, border, rule.params["expected_color"]),
    )


def check_word_table_cell_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every visible run in one cell has the requested effective font.

    The slot is ``font_slot``, else the one :func:`word_font_rule_slot` picks
    for the cell's text; a cell with no run asked fails.
    """
    shown = [group[0] for group in cell_text_run_groups(selected_cell(doc, rule), "", doc)]
    kind = word_font_rule_slot(doc, shown, rule.params.get("font_slot"))
    runs = [
        (run, paragraph, slots)
        for run, paragraph in shown
        if (slots := word_run_asked_font_slots(doc, run, kind, paragraph))
    ]
    return bool(runs) and all(
        compare_font(word_run_font(doc, run, slot, paragraph), rule.params["expected_font"])
        for run, paragraph, slots in runs
        for slot in slots
    )


def selected_cell_text_occurrences(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[list[tuple[ET.Element, ET.Element]]]:
    """Every shown occurrence of the rule's text in its selected cell (:func:`cell_text_run_groups`).

    Every occurrence in the cell is asked, so a copy of the text added
    beside it would be asked too; but the original can be made to stop
    saying the text while looking the same -- a letter swapped for a
    look-alike, a 1 pt white letter slipped inside it -- leaving the copy
    the only occurrence. Where the body's table cells show the text in more
    places than the seed's did, the original's lost place counted
    (:func:`~..rules_common.phrase_places_outgrow_seed`, over the cells' own
    paragraphs as :func:`~.word_dom.word_guarded_places` reads them, a 1 pt
    or white letter seen through), which occurrence the task means is not
    settled, and nothing is selected.
    """
    text = rule.params["text"]

    def paragraphs(package: OpenXmlPackage) -> list[ET.Element]:
        return [
            paragraph
            for table in package.word_tables()
            for row in table_grid(table)
            for item in row
            for paragraph in cell_paragraphs(item.cell)
        ]

    if phrase_places_outgrow_seed(doc, text, lambda package: word_guarded_places(package, paragraphs)):
        return []
    return cell_text_run_groups(selected_cell(doc, rule), text, doc)


def check_word_table_cell_text_font(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every shown occurrence of the text in the selected cell has the requested effective font.

    The slot is the one :func:`word_font_rule_slot` picks for the
    occurrence's text, and a run sharing other characters is asked only for
    the slots of the selected text's own characters; an occurrence with no
    run asked does not match. Every occurrence is asked, so a copy of the
    text added to the cell in the asked font does not answer for the one
    the cell showed (:func:`selected_cell_text_occurrences`).
    """
    text = rule.params["text"]
    groups = selected_cell_text_occurrences(doc, rule)
    return bool(groups) and all(
        bool(asked := [
            (run, paragraph, slots)
            for run, paragraph in group
            if (
                slots := word_run_asked_font_slots(
                    doc, run, word_font_rule_slot(doc, group, None, text), paragraph, text
                )
            )
        ])
        and all(
            compare_font(word_run_font(doc, run, slot, paragraph), rule.params["expected_font"])
            for run, paragraph, slots in asked
            for slot in slots
        )
        for group in groups
    )


def check_word_table_cell_font_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every visible run in one cell has the requested effective point size."""
    return all_cell_runs_match(
        selected_cell(doc, rule),
        lambda run, paragraph: numbers_close(
            word_run_size(doc, run, paragraph),
            rule.params["expected_points"],
            POINT_TOLERANCE,
        ),
        doc,
    )


def check_word_table_cell_text_font_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every shown occurrence of the text in the selected cell has the requested effective point size.

    Every occurrence is asked, as :func:`check_word_table_cell_text_font`
    asks them.
    """
    groups = selected_cell_text_occurrences(doc, rule)
    return bool(groups) and all(
        numbers_close(word_run_size(doc, run, paragraph), rule.params["expected_points"], POINT_TOLERANCE)
        for group in groups
        for run, paragraph in group
    )


WORD_TABLE_TEXT_FORMAT_KEYS = ("font_size", "alignment", "east_asia_font")
"""The text settings :func:`check_word_table_text_format` can be asked for."""


def table_text_paragraphs(doc: OpenXmlPackage, table: ET.Element | None) -> list[ET.Element]:
    """The paragraphs with visible text in the cells of one table.

    A paragraph of a table nested in a cell belongs to that nested table,
    and one in a text box anchored in a cell to the text box, so neither is
    the table's. Markup-compatibility choices are read once.
    """
    if table is None:
        return []
    parents = {child: parent for parent in table.iter() for child in parent}
    paragraphs: list[ET.Element] = []
    for paragraph in word_effective_elements(table, {"p"}):
        if paragraph.tag != qname(WORDPROCESSINGML_NS, "p"):
            continue
        position = word_paragraph_cell_position(doc, paragraph)
        if position is None or position.table is not table:
            continue
        ancestor = parents.get(paragraph)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is None and norm_key(word_element_display_text(paragraph)):
            paragraphs.append(paragraph)
    return paragraphs


def table_has_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The body has the table the rule's table_index names, with text in its cells."""
    return bool(table_text_paragraphs(doc, table_at(doc, rule.params.get("table_index", 0))))


def check_word_table_text_format(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """All the text of one table has the stated size, alignment and/or font (整表设置).

    Every paragraph with text in the table's cells (:func:`table_text_paragraphs`)
    is read, each through its own property sources and those the table
    style gives its cell, so formatting the table style, selecting the whole
    table, or formatting cell by cell all count, and a cell left out fails.
    ``font_size`` is in points and ``east_asia_font`` the East Asian font
    slot, both asked of every visible run -- a run hidden with ``w:vanish``,
    directly or through its styles, is not shown and not asked, and
    ``east_asia_font`` is asked only of runs showing East Asian characters,
    of which there must be one; ``alignment`` is each paragraph's effective
    ``w:jc``. At least one of the three has to be stated.
    """
    params = rule.params
    if not any(key in params for key in WORD_TABLE_TEXT_FORMAT_KEYS):
        return False
    alignment = word_alignment_key(params["alignment"]) if "alignment" in params else ""
    paragraphs = table_text_paragraphs(doc, table_at(doc, params["table_index"]))
    if not paragraphs:
        return False
    shown_runs = east_asian_runs = 0
    for paragraph in paragraphs:
        if alignment and word_paragraph_justification(doc, paragraph) != alignment:
            return False
        groups = word_element_text_run_groups(paragraph, "", doc)
        if not groups:
            return False
        for run, owner in (group[0] for group in groups):
            if owner is not paragraph or word_run_toggle(doc, run, "vanish", paragraph):
                continue
            shown_runs += 1
            if "font_size" in params and not numbers_close(
                word_run_size(doc, run, paragraph), params["font_size"], POINT_TOLERANCE
            ):
                return False
            if "east_asia_font" in params and word_run_uses_font_slot(doc, run, "east_asia", paragraph):
                east_asian_runs += 1
                if not compare_font(word_run_font(doc, run, "east_asia", paragraph), params["east_asia_font"]):
                    return False
    return shown_runs > 0 and ("east_asia_font" not in params or east_asian_runs > 0)


def check_word_table_cell_bold(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every visible run in one cell has the requested effective bold state."""
    return all_cell_runs_match(
        selected_cell(doc, rule),
        lambda run, paragraph: word_run_toggle(doc, run, "b", paragraph)
        == rule.params.get("expected_set", True),
        doc,
    )


def check_word_table_cell_indent(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every nonblank paragraph in one cell has one effective indent."""
    paragraphs = [
        paragraph
        for paragraph in cell_paragraphs(selected_cell(doc, rule))
        if norm_key(word_element_display_text(paragraph, doc))
    ]
    return bool(paragraphs) and all(
        any(
            numbers_close(actual, rule.params["expected_cm"], CENTIMETER_TOLERANCE)
            for actual in paragraph_indent_centimeters(doc, paragraph, rule.params["side"])
        )
        for paragraph in paragraphs
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_table_exists", check_word_table_exists),
    RuleSpec("word_section_contains_table", check_word_section_contains_table),
    RuleSpec("word_table_row_cell_count", check_word_table_row_cell_count),
    RuleSpec("word_table_row_height", check_word_table_row_height),
    RuleSpec("word_table_row_cant_split", check_word_table_row_cant_split),
    RuleSpec("word_table_indent", check_word_table_indent),
    RuleSpec(
        "word_table_cell_text_direction",
        check_word_table_cell_text_direction,
    ),
    RuleSpec("word_table_equal_columns", check_word_table_equal_columns),
    RuleSpec("word_table_column_width", check_word_table_column_width),
    RuleSpec("word_table_header_row", check_word_table_header_row),
    RuleSpec(
        "word_table_sort",
        check_word_table_sort,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("word_table_alignment", check_word_table_alignment),
    RuleSpec("word_table_floating_position", check_word_table_floating_position),
    RuleSpec("word_table_width", check_word_table_width),
    RuleSpec("word_table_style", check_word_table_style),
    RuleSpec("word_table_style_presence", check_word_table_style_presence),
    RuleSpec("word_table_look", check_word_table_look),
    RuleSpec("word_table_fill", check_word_table_fill),
    RuleSpec("word_table_caption", check_word_table_caption),
    RuleSpec(
        "word_table_caption_position",
        check_word_table_caption_position,
    ),
    RuleSpec("word_table_border_style", check_word_table_border_style),
    RuleSpec("word_table_border_width", check_word_table_border_width),
    RuleSpec("word_table_border_color", check_word_table_border_color),
    RuleSpec("word_table_merged_cell_exists", check_word_table_merged_cell_exists),
    RuleSpec("word_table_cell_exists", check_word_table_cell_exists),
    RuleSpec("word_table_cell_text", check_word_table_cell_text),
    RuleSpec("word_table_contains_text", check_word_table_contains_text),
    RuleSpec("word_table_cell_field_code", check_word_table_cell_field_code),
    RuleSpec(
        "word_table_cell_merge_presence",
        check_word_table_cell_merge_presence,
    ),
    RuleSpec("word_table_cell_grid_span", check_word_table_cell_grid_span),
    RuleSpec("word_table_cell_vertical_merge", check_word_table_cell_vertical_merge),
    RuleSpec(
        "word_table_cell_numbering_present",
        check_word_table_cell_numbering_present,
    ),
    RuleSpec(
        "word_table_cell_numbering_format",
        check_word_table_cell_numbering_format,
    ),
    RuleSpec(
        "word_table_cell_horizontal_alignment",
        check_word_table_cell_horizontal_alignment,
    ),
    RuleSpec(
        "word_table_cell_vertical_alignment",
        check_word_table_cell_vertical_alignment,
    ),
    RuleSpec("word_table_cell_width", check_word_table_cell_width),
    RuleSpec("word_table_cell_margin", check_word_table_cell_margin),
    RuleSpec("word_table_cell_fill", check_word_table_cell_fill),
    RuleSpec("word_table_cell_fill_presence", check_word_table_cell_fill_presence),
    RuleSpec("word_table_cell_border_style", check_word_table_cell_border_style),
    RuleSpec("word_table_cell_border_width", check_word_table_cell_border_width),
    RuleSpec("word_table_cell_border_color", check_word_table_cell_border_color),
    RuleSpec("word_table_cell_font", check_word_table_cell_font),
    RuleSpec("word_table_cell_text_font", check_word_table_cell_text_font),
    RuleSpec("word_table_cell_font_size", check_word_table_cell_font_size),
    RuleSpec(
        "word_table_cell_text_font_size",
        check_word_table_cell_text_font_size,
    ),
    RuleSpec("word_table_cell_bold", check_word_table_cell_bold),
    RuleSpec("word_table_text_format", check_word_table_text_format, target=table_has_text),
    RuleSpec("word_table_cell_indent", check_word_table_cell_indent),
]
