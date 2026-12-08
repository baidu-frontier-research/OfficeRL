#!/usr/bin/env python3
"""PresentationML table and chart rules.

A table or a chart is addressed by ``slide``, its one-based position in
presentation order. A rule that names no slide addresses every slide, so it
asks whether the deck holds such a table or chart anywhere.

A slide may hold several tables, and a rule reads each of them. A chart is
named by ``chart``, a text the chart shows - its title, an axis title, or one
of the labels it caches - because that is how a task points at one of two
charts on a slide.

Within a table, ``row`` and ``column`` are one-based physical positions and
either may be omitted to address every one of them: a rule stating both
speaks about a single cell, a rule stating only ``row`` about that whole row,
and a rule stating neither about every cell in the table. A row or column
stated as no one-based position, ``0`` among them, addresses no cell at all
(:func:`addressed_index`).

Two kinds of assertion live here, and they read the cells or charts they
address differently:

* A rule that asserts *what* a table or a chart says is satisfied by the one
  cell or chart that says it.
* A rule that asserts *how* something looks, or that something is hidden,
  speaks about every cell or chart it addresses, because a formatting task is
  not met by one cell out of six and a hidden element is not hidden while one
  chart still shows it.

Text is compared with whitespace removed and letter case folded: a phrase the
author typed once is stored as however many runs PowerPoint chose to split it
into, and the spacing that reintroduces is not something a task means to
assert.

Every measurement states its unit and converts from what the file stores:

* ``a:off``/``a:ext``, ``a:gridCol@w`` and ``a:tr@h`` are EMUs, 360000 to the
  centimetre.
* ``a:ln@w`` is EMUs too, 12700 to the point.
* ``a:rPr@sz`` is hundredths of a point.
* An axis bound, its major unit, and a cached chart value are stated in the
  chart's own units, exactly as the author typed them.

A table cell fills no placeholder, so there is no layout or master
placeholder behind it. A run in a cell renders what it states itself; what it
leaves unstated comes from its paragraph's ``a:pPr/a:defRPr``, the cell's own
list style, then the master's ``p:otherStyle`` and the presentation's
``p:defaultTextStyle``, and a theme
font reference (``+mn-lt``) names the master theme's face. The table style
sits between the cell and the master's text styles: its text colour, its
fills and its lines are the style part the presentation defines, or, for a
built-in style the file names only by its identifier, the one the scorer
knows (:func:`built_in_table_style`).

A table is drawn from its grid: ``a:gridCol@w`` decides its width and its
column count, whatever the frame around it states, and ``a:tr@h`` the least
height of each row; text too tall for a row grows it, and only the frame's
``a:ext`` a layout wrote records how far (:func:`table_height_cm`). A chart is drawn
from its series: how a scatter series is joined and marked, and where an axis
runs, are what the series and the crossing settings say, not the summary
attributes (``c:scatterStyle``, ``c:axPos``) a raw edit can change alone.
"""
from __future__ import annotations

import copy
import datetime as dt
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import Callable, Iterable, Iterator, Mapping
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    compare_number,
    descendants,
    dml_line_width_value,
    dml_positive_coordinate_value,
    dml_text_font_size_value,
    DRAWINGML_CHART_NS,
    DRAWINGML_NS,
    EMU_PER_CENTIMETER,
    EMU_PER_POINT,
    finite_float_text,
    first_child,
    first_descendant,
    HUNDREDTHS_PER_POINT,
    local_name,
    MARKUP_COMPATIBILITY_NS,
    ns_attr,
    numbers_close,
    OpenXmlPackage,
    ppt_table_drawn_cells,
    PRESENTATIONML_NS,
    REL_NS,
    relationship_uri,
    text_of_xml,
    unqualified_attr,
    xsd_int_value,
)
from ..rules_common import (
    stated_choice,
    CENTIMETER_TOLERANCE,
    CHART_VALUE_TOLERANCE,
    compare_font,
    drawn_key,
    excel_number_format_sections,
    norm_key,
    number_format_key,
    objects_outgrow_seed,
    office_2007_document,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    seed_in_scope,
    SeenObject,
    TEXT_COLLATIONS,
)
from .ppt_dom import (
    PPT_LINE_DASHES,
    ppt_colors_answer,
    ppt_fill_colors,
    ppt_master_theme_root,
    ppt_paint_color_values,
    ppt_related_part_path,
    ppt_rendered_rgb,
    PPT_TEXT_ANCHORS,
    ppt_alignment_value,
    ppt_color_values,
    ppt_level_properties,
    ppt_paragraph_level,
    ppt_resolved_attr,
    ppt_rule_count_matches,
    ppt_seed_guarded_slides,
    ppt_slide_indices,
    ppt_slide_color_map,
    ppt_slide_master_path,
    ppt_shown_objects,
    ppt_drawn_rectangle,
    ppt_object_transform,
    ppt_slide_size,
    COLOR_ELEMENTS,
    ppt_text_keys,
    SCRIPT_TAGS,
)
from .media_animation import rule_at_slide
from .text_slide import DEFAULT_TEXT_SIZE, guarded_slide_indices, script_typeface, text_scripts

CELL_TEXT_RELATIONS = ("contains", "equals")
CELL_BORDER_SIDES = {
    "left": "lnL",
    "right": "lnR",
    "top": "lnT",
    "bottom": "lnB",
    "diagonal_down": "lnTlToBr",
    "diagonal_up": "lnBlToTr",
}
TABLE_BORDER_AXES = {
    "horizontal": ("lnB", "lnT"),
    "vertical": ("lnR", "lnL"),
}
"""The two cell borders that draw one line between neighbouring cells: the
upper cell's bottom and the lower cell's top between two rows, the left
cell's right and the right cell's left between two columns."""
TABLE_OPTIONS = {
    "header_row": "firstRow",
    "total_row": "lastRow",
    "first_column": "firstCol",
    "last_column": "lastCol",
    "banded_rows": "bandRow",
    "banded_columns": "bandCol",
}
"""The ``a:tblPr`` toggle each table style option stands for. A toggle the
table does not state is off, which is what PowerPoint shows."""

CHART_AXES = {"category": ("catAx", "dateAx"), "value": ("valAx",)}
"""The axis elements each kind of axis is written as. A category axis becomes
a ``c:dateAx`` once its labels are dates, and a scatter chart has no category
axis at all: both of its axes hold values."""
GRIDLINES = {"major": "majorGridlines", "minor": "minorGridlines"}
LEGEND_POSITION_LABELS = {
    "bottom": "b", "b": "b", "下方": "b", "下": "b", "底部": "b",
    "top": "t", "t": "t", "上方": "t", "上": "t", "顶部": "t",
    "right": "r", "r": "r", "右侧": "r", "右": "r", "右方": "r",
    "left": "l", "l": "l", "左侧": "l", "左": "l", "左方": "l",
}
"""The ``c:legendPos@val`` each spelling of a legend position stands for. A
task written in Chinese names the side the PowerPoint ribbon shows. The
top-right corner (``tr``) is not among them: LibreOffice does not keep it
when it saves."""
AXIS_POSITIONS = {
    "bottom": "b", "b": "b", "下方": "b", "底部": "b",
    "top": "t", "t": "t", "上方": "t", "顶部": "t",
    "left": "l", "l": "l", "左侧": "l",
    "right": "r", "r": "r", "右侧": "r",
}
DATA_LABEL_CONTENTS = {
    "value": "showVal",
    "category_name": "showCatName",
    "series_name": "showSerName",
    "percentage": "showPercent",
    "bubble_size": "showBubbleSize",
}
CHART_PLOTS = (
    "areaChart",
    "area3DChart",
    "barChart",
    "bar3DChart",
    "bubbleChart",
    "doughnutChart",
    "lineChart",
    "line3DChart",
    "ofPieChart",
    "pieChart",
    "pie3DChart",
    "radarChart",
    "scatterChart",
    "stockChart",
    "surfaceChart",
    "surface3DChart",
)
"""Every element a chart part plots its data with. A chart that plots more
than one of them - a column chart with a line overlaid - states each."""
CHART_TYPES = {
    "line": ("lineChart", "line3DChart"),
    "bar": ("barChart", "bar3DChart"),
    "column": ("barChart", "bar3DChart"),
    "pie": ("pieChart", "pie3DChart", "ofPieChart"),
    "doughnut": ("doughnutChart",),
    "scatter": ("scatterChart",),
    "area": ("areaChart", "area3DChart"),
    "radar": ("radarChart",),
    "bubble": ("bubbleChart",),
}
"""The plot elements each chart-type label selects."""
PPT_BAR_DIRECTIONS = {"bar": "bar", "column": "col"}
"""The ``c:barDir@val`` a bar or a column label needs. Both are one plot
element, and the direction is what tells the horizontal bars of a bar chart
from the upright ones of a column chart. The schema default is ``col``."""
CHART_GROUPINGS = ("clustered", "stacked", "percentStacked", "standard")
SCATTER_STYLES = (
    "none",
    "line",
    "lineMarker",
    "marker",
    "smooth",
    "smoothMarker",
)
CATEGORY_CACHES = ("cat", "xVal")
VALUE_CACHES = ("val", "yVal")
LINE_PLOTS = ("lineChart", "scatterChart", "stockChart")
"""The plots whose series are drawn as a line through their points, so the
colour a series is drawn in is its line's. Every other plot - bars, areas,
slices, bubbles, ribbons - paints the series with its fill; a radar paints
it with its line unless its style fills it."""
CHART_AXIS_ELEMENTS = ("catAx", "dateAx", "serAx", "valAx")
AXIS_SIDES = {
    (True, "min"): "b",
    (True, "max"): "t",
    (False, "min"): "l",
    (False, "max"): "r",
}
"""The side an axis runs along, by whether it runs horizontally and which end
of the axis it crosses it sits at: a horizontal axis crossing the bottom of an
upright one runs along the bottom."""


# ---------------------------------------------------------------------------
# Parameters
# ---------------------------------------------------------------------------


def stated_flag(
    element: ET.Element | None,
    name: str,
    default: bool = False,
) -> bool:
    """Whether an OOXML flag is on, for a flag the file need not state.

    A flag no element states falls back to the default the schema gives it,
    and one spelled in a way no schema allows is read as that default too
    rather than stopping the whole group from being scored.
    """
    value = norm_key(unqualified_attr(element, name, ""))
    if value in ("1", "true", "on"):
        return True
    if value in ("0", "false", "off"):
        return False
    return default


UNADDRESSABLE = 0
"""The position a stated row or column that is no one-based integer stands
for: no cell sits there, so a rule naming ``row`` 0 addresses no cell."""


def addressed_index(rule: RuleDefinition, name: str) -> int | None:
    """The one-based row or column a rule addresses, or None when it names none.

    Leaving ``row`` or ``column`` out addresses every one of them, but one
    stated as something no position is -- ``0`` from a zero-based count, a
    text -- is :data:`UNADDRESSABLE`, so the rule addresses no cell and
    fails, its negations included, instead of widening to the whole table.
    """
    if rule.params.get(name) is None:
        return None
    return rule.integer(name, minimum=1) or UNADDRESSABLE


def index_matches(actual: int, expected: int | None) -> bool:
    """Whether a one-based position is the one a rule addresses.

    A rule that states no row or no column addresses every one of them.
    """
    return expected is None or actual == expected


def colors_match(
    element: ET.Element | None,
    expected: str,
    doc: OpenXmlPackage,
    master_path: str,
    color_map: ET.Element | None = None,
) -> bool:
    """Whether a colour under an element renders as the colour a rule names.

    A theme colour is resolved through the colour map of the slide that
    draws it (``color_map``, see :func:`ppt_slide_color_map`) and the theme of
    the master behind it, with its lightening and darkening applied, so a
    swatch picked from the theme answers to the hex value it shows, and a
    theme slot a rule names (``bg1``) to the colour that slot renders as
    (:func:`ppt_colors_answer`).
    """
    return ppt_colors_answer(
        ppt_color_values(element, doc=doc, master_path=master_path, color_map=color_map),
        expected,
        doc,
        master_path,
        color_map=color_map,
    )


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


def slide_frames(
    doc: OpenXmlPackage,
    slide: int,
) -> tuple[list[ET.Element], dict[ET.Element, ET.Element]]:
    """The graphic frames one slide draws, with the parent index of its shape tree.

    These are the frames among :func:`ppt_shown_objects`: a frame hidden in
    the Selection Pane, or inside a hidden group, is not drawn, and neither is
    one in an ``mc:AlternateContent`` branch PowerPoint passes over or one
    lying wholly beyond the slide's edges.
    """
    path = doc.ppt_slide_path(slide)
    objects, parents = ppt_shown_objects(doc, path) if path else ([], {})
    return [element for element in objects if local_name(element.tag) == "graphicFrame"], parents


def table_grid_beyond_slide(
    doc: OpenXmlPackage,
    slide: int,
    frame: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> bool:
    """Whether the tables of a graphic frame are drawn wholly beyond an edge of the slide.

    A table is drawn from its grid (:func:`table_width_cm`), not from the
    frame's ``a:ext``: a frame stating a width its columns do not fill
    reaches past the table it holds, so a frame lying off the slide while
    its ``a:ext`` reaches onto it draws nothing there. The table is as wide
    as its columns and at least as tall as the frame and its rows, scaled
    as the frame is by the groups around it (:func:`ppt_drawn_rectangle`).
    One whose grid or rectangle cannot be told is on the slide.
    """
    rectangle = ppt_drawn_rectangle(doc, slide, frame, parents)
    own = ppt_object_transform(frame)
    size = ppt_slide_size(doc)
    if rectangle is None or own is None or size is None or not own[2] or not own[3]:
        return False
    x, y, width, height = rectangle
    for table in descendants(frame, "tbl"):
        columns = table_grid_widths(table)
        rows = [dml_positive_coordinate_value(unqualified_attr(row, "h", "")) or 0 for row in table_rows(table)]
        if not columns or None in columns:
            return False
        drawn_width = sum(column or 0 for column in columns) * width / own[2]
        drawn_height = max(height, sum(rows) * height / own[3])
        if not (x + drawn_width < 0 or y + drawn_height < 0 or x > size[0] or y > size[1]):
            return False
    return True


def slide_table_frames(
    doc: OpenXmlPackage,
    slide: int,
) -> tuple[list[ET.Element], dict[ET.Element, ET.Element]]:
    """The graphic frames one slide draws a table in (:func:`slide_frames`), with the parent index
    of its shape tree; a frame whose table lies wholly beyond the slide draws none
    (:func:`table_grid_beyond_slide`)."""
    frames, parents = slide_frames(doc, slide)
    return [
        frame
        for frame in frames
        if first_descendant(frame, "tbl") is not None and not table_grid_beyond_slide(doc, slide, frame, parents)
    ], parents


def tables_outgrow_seed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the slides a rule addresses draw more tables than the seed's slides now there did.

    A rule reads every table on the addressed slides, and a rule asking what
    a table says, or how it is laid out, is met by one table that does: a
    copy of the table the submission adds -- sorted, retyped or resized,
    shrunk behind an opaque panel or parked off the slide -- would earn the
    reward while the table the task means is left as it was. So where the
    seed's slides held a table, one more table there leaves which table the
    task means unsettled, and the rule answers neither way
    (:func:`~..rules_common.objects_outgrow_seed`, every table answering).
    A table of the seed edited, moved or restyled is still one of them, and
    a table the task adds to a slide whose seed held none is read as it is.
    The seed's slides are those now at the addressed positions
    (:func:`~.text_slide.guarded_slide_indices`).
    """
    slide = rule.params.get("slide")

    def tables(package: OpenXmlPackage) -> list[SeenObject]:
        found: list[SeenObject] = []
        for index in guarded_slide_indices(package, doc, slide):
            frames, parents = slide_table_frames(package, index)
            found.extend(
                SeenObject(
                    1,
                    "table",
                    ppt_drawn_rectangle(package, index, frame, parents),
                    "\n".join(cell_text(cell) for cell in ppt_table_drawn_cells(frame)),
                )
                for frame in frames
            )
        return found

    return objects_outgrow_seed(doc, tables, closest=False)


def slide_tables(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[tuple[int, ET.Element]]:
    """Yield the slide and each table drawn on the slides a rule addresses; none where the
    tables there outgrow the seed's (:func:`tables_outgrow_seed`)."""
    for index, frame, _parents in table_frames(doc, rule):
        for table in descendants(frame, "tbl"):
            yield index, table


def table_frames(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[tuple[int, ET.Element, dict[ET.Element, ET.Element]]]:
    """Yield the graphic frames holding a table on the slides; none where the tables
    there outgrow the seed's (:func:`tables_outgrow_seed`).

    A table is drawn inside a ``p:graphicFrame``, and the frame is what
    carries the position the audience sees. Each comes with its slide and
    the parent index of the slide's shape tree, for
    :func:`frame_rectangle_cm`.
    """
    if tables_outgrow_seed(doc, rule):
        return
    for index in ppt_slide_indices(doc, rule.params.get("slide")):
        frames, parents = slide_table_frames(doc, index)
        for frame in frames:
            yield index, frame, parents


def table_rows(table: ET.Element) -> list[ET.Element]:
    """A table's rows, in the order it draws them."""
    return child_elements(table, "tr", ns=DRAWINGML_NS)


def table_cells(table: ET.Element) -> Iterator[tuple[int, int, ET.Element]]:
    """Yield every cell of a table with its one-based row and column."""
    for row_number, row in enumerate(table_rows(table), start=1):
        cells = child_elements(row, "tc", ns=DRAWINGML_NS)
        for column_number, cell in enumerate(cells, start=1):
            yield row_number, column_number, cell


def table_cell(table: ET.Element, row: int, column: int) -> ET.Element | None:
    """One cell of a table, by its one-based row and column."""
    rows = table_rows(table)
    if row < 1 or column < 1 or row > len(rows):
        return None
    cells = child_elements(rows[row - 1], "tc", ns=DRAWINGML_NS)
    return cells[column - 1] if column <= len(cells) else None


def table_grid_widths(table: ET.Element) -> list[int | None]:
    """The width of each column a table's grid lays out, in EMUs."""
    return [
        dml_positive_coordinate_value(unqualified_attr(column, "w", ""))
        for grid in child_elements(table, "tblGrid", ns=DRAWINGML_NS)
        for column in child_elements(grid, "gridCol", ns=DRAWINGML_NS)
    ]


def merge_flag(cell: ET.Element | None, name: str) -> bool:
    """Whether a cell is swallowed by a merged cell to its left or above it."""
    return cell is not None and stated_flag(cell, name)


def covering_cell(table: ET.Element, row: int, column: int) -> ET.Element | None:
    """The cell drawn at one grid position: its own, or the merged cell over it.

    A cell a merge swallowed stays in the file marked ``hMerge`` (continued
    from the left) or ``vMerge`` (continued from above), and what is drawn
    there is the anchor cell the marks lead back to.
    """
    cell = table_cell(table, row, column)
    while cell is not None:
        if merge_flag(cell, "hMerge") and column > 1:
            column -= 1
        elif merge_flag(cell, "vMerge") and row > 1:
            row -= 1
        else:
            return cell
        cell = table_cell(table, row, column)
    return None


def drawn_cells(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[tuple[int, ET.Element]]:
    """Yield the cells drawn at the positions a rule addresses, with their slide.

    A position a merge swallowed shows the merged cell over it
    (:func:`covering_cell`), and the swallowed cell written there draws
    nothing: how its text is anchored, aligned or set is not something
    anyone sees. Each drawn cell is yielded once, however many addressed
    positions it covers.
    """
    row = addressed_index(rule, "row")
    column = addressed_index(rule, "column")
    for index, table in slide_tables(doc, rule):
        seen: list[ET.Element] = []
        for row_number, column_number, _cell in table_cells(table):
            if not (index_matches(row_number, row) and index_matches(column_number, column)):
                continue
            drawn = covering_cell(table, row_number, column_number)
            if drawn is not None and not any(drawn is other for other in seen):
                seen.append(drawn)
                yield index, drawn


def cell_text(cell: ET.Element) -> str:
    """The text a cell shows, with its runs joined as the audience reads them."""
    return text_of_xml(first_child(cell, "txBody", ns=DRAWINGML_NS))


class CellRun(NamedTuple):
    """One run of text in a table cell, with what decides how it renders."""

    slide: int
    cell: ET.Element
    paragraph: ET.Element
    run: ET.Element


def addressed_runs(doc: OpenXmlPackage, rule: RuleDefinition) -> list[CellRun]:
    """Every run that shows text in the cells a rule addresses.

    A formatting task speaks about all of the text it addresses, so every run
    is returned, including one that states nothing of its own; a run holding
    no text draws nothing and is left out, and so does a run in a cell a
    merge swallowed (:func:`drawn_cells`).
    """
    return [
        CellRun(slide, cell, paragraph, run)
        for slide, cell in drawn_cells(doc, rule)
        for paragraph in descendants(cell, "p")
        for run in child_elements(paragraph, "r", ns=DRAWINGML_NS)
        if text_of_xml(run)
    ]


def paragraph_run_defaults(entry: CellRun) -> ET.Element | None:
    """The run defaults the run's own paragraph states, ``a:pPr/a:defRPr``.

    They are what python-pptx's ``Paragraph.font`` writes, and they set every
    run of the paragraph that leaves a property unstated, as for the text of
    any other shape (:func:`~.ppt_dom.ppt_run_properties`).
    """
    return first_child(first_child(entry.paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS)


def cell_list_defaults(entry: CellRun) -> ET.Element | None:
    """The run defaults the cell's own list style states for the run's level."""
    list_style = first_child(
        first_child(entry.cell, "txBody", ns=DRAWINGML_NS),
        "lstStyle",
        ns=DRAWINGML_NS,
    )
    return first_child(
        ppt_level_properties(list_style, ppt_paragraph_level(entry.paragraph)),
        "defRPr",
        ns=DRAWINGML_NS,
    )


def cell_text_styles(doc: OpenXmlPackage, slide: int) -> tuple[ET.Element | None, ...]:
    """The text styles a table cell's text inherits from, nearest first.

    The master's ``p:otherStyle`` - the text style LibreOffice gives table
    text - and then the presentation's ``p:defaultTextStyle``.
    """
    master_path = ppt_slide_master_path(doc, slide)
    text_styles = first_child(
        doc.xml(master_path) if master_path else None,
        "txStyles",
        ns=PRESENTATIONML_NS,
    )
    return (
        first_child(text_styles, "otherStyle", ns=PRESENTATIONML_NS),
        first_child(
            doc.xml("ppt/presentation.xml"),
            "defaultTextStyle",
            ns=PRESENTATIONML_NS,
        ),
    )


def cell_run_holders(doc: OpenXmlPackage, entry: CellRun) -> list[ET.Element]:
    """The run properties that decide a cell run's size and typeface, nearest first.

    The run's own ``a:rPr``, then its paragraph's run defaults
    (:func:`paragraph_run_defaults`), then its cell's list style, then the
    text styles :func:`cell_text_styles` names.
    """
    level = ppt_paragraph_level(entry.paragraph)
    holders = [
        *own_run_holders(entry),
        *(
            first_child(ppt_level_properties(style, level), "defRPr", ns=DRAWINGML_NS)
            for style in cell_text_styles(doc, entry.slide)
        ),
    ]
    return [holder for holder in holders if holder is not None]


def own_run_holders(entry: CellRun) -> list[ET.Element]:
    """The run properties a cell run states within its cell, nearest first: its own
    ``a:rPr``, its paragraph's run defaults and its cell's list style.

    What they state outranks the table style, which in turn outranks the
    deck's text styles."""
    holders = [
        first_child(entry.run, "rPr", ns=DRAWINGML_NS),
        paragraph_run_defaults(entry),
        cell_list_defaults(entry),
    ]
    return [holder for holder in holders if holder is not None]


def cell_paragraph_holders(
    doc: OpenXmlPackage,
    slide: int,
    cell: ET.Element,
    paragraph: ET.Element,
) -> list[ET.Element]:
    """The paragraph properties that decide how a cell paragraph is laid out, nearest first.

    The paragraph's own ``a:pPr``, then its cell's list style for its level,
    then the text styles :func:`cell_text_styles` names.
    """
    level = ppt_paragraph_level(paragraph)
    list_style = first_child(
        first_child(cell, "txBody", ns=DRAWINGML_NS), "lstStyle", ns=DRAWINGML_NS
    )
    holders = [
        first_child(paragraph, "pPr", ns=DRAWINGML_NS),
        ppt_level_properties(list_style, level),
        *(ppt_level_properties(style, level) for style in cell_text_styles(doc, slide)),
    ]
    return [holder for holder in holders if holder is not None]


def cell_paragraphs(
    rule: RuleDefinition,
    cell: ET.Element,
) -> list[ET.Element]:
    """The paragraphs of a cell holding the text a rule names."""
    wanted = norm_key(rule.params.get("text"))
    return [
        paragraph
        for paragraph in descendants(cell, "p")
        if not wanted or wanted in norm_key(text_of_xml(paragraph))
    ]


class BorderLine(NamedTuple):
    """A line drawn on one edge of a table cell: its width in EMUs, when stated, and its fill.

    ``placeholder`` is what ``phClr`` stands for in the fill, when the line is
    a theme line a table style's ``a:lnRef`` colours in.
    """

    width: int | None
    fill: ET.Element
    placeholder: ET.Element | None


class StatedLine(NamedTuple):
    """The line one cell states on one side, drawn or not (:func:`cell_line`).

    ``width`` is its width in EMUs, None when it cannot be told; ``drawn`` is
    the line it draws, None for one filled with nothing.
    """

    width: int | None
    drawn: BorderLine | None


STYLE_BORDER_EDGES = {"lnTlToBr": "tl2br", "lnBlToTr": "tr2bl"}
"""The ``a:tcBdr`` edge a table style draws each diagonal of a cell with."""

NEIGHBOUR_SIDES = {"lnL": ("lnR", 0, -1), "lnR": ("lnL", 0, 1), "lnT": ("lnB", -1, 0), "lnB": ("lnT", 1, 0)}
"""The side of the neighbouring cell that draws the same edge, and where that cell is."""


def style_part_region(table: ET.Element, part: str, row: int, column: int) -> tuple[int, int, int, int]:
    """The grid positions one table style part formats around a position: first and last row, first and last column.

    A row part (the header and total rows, a row band) spans its row, a
    column part its column, a corner part its one cell, and the whole
    table every position.
    """
    rows, columns = len(table_rows(table)), len(table_grid_widths(table))
    if part in ("firstRow", "lastRow", "band1H", "band2H"):
        return row, row, 1, columns
    if part in ("firstCol", "lastCol", "band1V", "band2V"):
        return 1, rows, column, column
    if part in ("seCell", "swCell", "neCell", "nwCell"):
        return row, row, column, column
    return 1, rows, 1, columns


def style_edge(region: tuple[int, int, int, int], side: str, row: int, column: int) -> str:
    """The ``a:tcBdr`` edge of a style part's region that one side of a position lies on.

    A side on the region's outline is its ``left``, ``right``, ``top`` or
    ``bottom``; one inside it is ``insideV`` or ``insideH``.
    """
    first_row, last_row, first_column, last_column = region
    if side in STYLE_BORDER_EDGES:
        return STYLE_BORDER_EDGES[side]
    if side == "lnL":
        return "left" if column == first_column else "insideV"
    if side == "lnR":
        return "right" if column == last_column else "insideV"
    if side == "lnT":
        return "top" if row == first_row else "insideH"
    return "bottom" if row == last_row else "insideH"


def theme_line(doc: OpenXmlPackage, master_path: str, reference: ET.Element) -> ET.Element | None:
    """The theme line an ``a:lnRef`` selects, counted from one in the theme's ``a:lnStyleLst``."""
    index = xsd_int_value(unqualified_attr(reference, "idx", ""))
    styles = first_descendant(ppt_master_theme_root(doc, master_path), "lnStyleLst")
    lines = child_elements(styles, "ln", ns=DRAWINGML_NS) if styles is not None else []
    return lines[index - 1] if index is not None and 1 <= index <= len(lines) else None


def style_border(
    doc: OpenXmlPackage, slide: int, table: ET.Element, row: int, column: int, side: str
) -> tuple[bool, tuple[ET.Element, ET.Element | None] | None]:
    """Whether the scorer can read a table's style, and the line it draws on one side of a position.

    Each part formatting the position (:func:`table_style_parts`) that states
    the edge the side lies on (:func:`style_edge`) replaces what the parts
    beneath it state, as an ``a:ln`` or an ``a:lnRef`` to a theme line
    coloured by the reference's colour. The line comes back with what
    ``phClr`` stands for in it.

    A table naming no style is drawn differently by the two applications: on
    a side no cell states, PowerPoint draws nothing and LibreOffice a thin
    black line, which its save then writes out as the cells' own. Such a
    side cannot be read. Neither draws an unstated diagonal.
    """
    style, known = table_style_definition(doc, table)
    if not known or (style is None and side not in STYLE_BORDER_EDGES):
        return False, None
    found: tuple[ET.Element, ET.Element | None] | None = None
    for part in table_style_parts(table, row, column):
        borders = first_child(
            first_child(first_child(style, part, ns=DRAWINGML_NS), "tcStyle", ns=DRAWINGML_NS),
            "tcBdr",
            ns=DRAWINGML_NS,
        )
        edge = first_child(
            borders, style_edge(style_part_region(table, part, row, column), side, row, column), ns=DRAWINGML_NS
        )
        line = first_child(edge, "ln", ns=DRAWINGML_NS)
        if line is not None:
            found = line, None
            continue
        reference = first_child(edge, "lnRef", ns=DRAWINGML_NS)
        if reference is not None:
            referenced = theme_line(doc, ppt_slide_master_path(doc, slide), reference)
            found = (
                (referenced, next(iter(child_elements(reference)), None))
                if referenced is not None
                else (ET.Element(f"{{{DRAWINGML_NS}}}ln"), None)
            )
    return True, found


def cell_line(
    doc: OpenXmlPackage, slide: int, table: ET.Element, row: int, column: int, cell: ET.Element, side: str
) -> tuple[bool, StatedLine | None]:
    """Whether the scorer can read it, and the line one cell states on one side of a grid position.

    The cell's own ``a:tcPr`` line decides what it states: its fill, and its
    width. What it leaves unstated -- the fill of a line stating only a
    width, the width of one stating only a fill, or the whole line -- is the
    table style's (:func:`style_border`). A line filled with nothing, or with
    no fill from either, draws nothing, but it is still a line of its width
    where the two cells sharing the edge are weighed (:func:`edge_lines`): an
    ``a:noFill`` side as wide as the line the neighbour states erases it.
    Such a line's width is unknown when it is the table style's and the style
    cannot be read. None is a side neither the cell nor the style states.
    """
    own = first_child(first_child(cell, "tcPr", ns=DRAWINGML_NS), side, ns=DRAWINGML_NS)
    fill, placeholder = own_fill(own), None
    raw = unqualified_attr(own, "w", None)
    styled_line, known = None, True
    if fill is None or raw is None:
        known, styled = style_border(doc, slide, table, row, column, side)
        if fill is None and not known:
            return False, None
        if styled is not None:
            styled_line = styled[0]
            if fill is None:
                fill, placeholder = own_fill(styled_line), styled[1]
    if own is None and styled_line is None:
        return True, None
    if raw is None:
        raw = unqualified_attr(styled_line, "w", None)
    if fill is None or local_name(fill.tag) not in VISIBLE_LINE_FILLS:
        width = dml_line_width_value(raw) if raw is not None else (0 if known else None)
        return True, StatedLine(width, None)
    width = dml_line_width_value(raw or "")
    return True, StatedLine(width or 0, BorderLine(width, fill, placeholder))


LIBREOFFICE_UNSTATED_LINE_WIDTH = 12700
"""The width of the thin black line LibreOffice draws on a side of a table naming no style that
no cell states (1 pt), which an ``a:noFill`` side stating no width takes in its choice between
two cells (:func:`edge_lines`); PowerPoint draws such a side with nothing."""

VISIBLE_LINE_FILLS = ("solidFill", "gradFill", "pattFill")
"""The fills a table line can be drawn with; ``a:noFill`` draws none."""


def edge_lines(
    doc: OpenXmlPackage, slide: int, table: ET.Element, row: int, column: int, side: str
) -> list[BorderLine] | None:
    """The line drawn on one side of a grid position, as a list of at most one, or None
    when the scorer cannot tell.

    Two neighbouring cells share an edge, and each states a line for it: the
    left cell's ``a:lnR`` and the right one's ``a:lnL``, the upper cell's
    ``a:lnB`` and the lower one's ``a:lnT`` (:func:`cell_line`, which falls
    back on the table style). LibreOffice draws one of them: the wider, and of
    two as wide the line of the cell it lays out later, reading the table row
    by row -- the lower or the right one, so a red bottom line stated on one
    cell is drawn over by the 1 pt white top line Medium Style 2 gives the
    cell below. A line filled with nothing takes part as well, as wide as it
    states or as the style's line there, and when it is chosen the edge shows
    no line: an ``a:noFill`` top written on the lower cell alone removes the
    table style's line between the two, and erases a red line no wider stated
    on the upper cell. In a table naming no style an ``a:noFill`` side stating
    no width has none in PowerPoint and, in LibreOffice, the width of the thin
    line it draws on unstated sides (:data:`LIBREOFFICE_UNSTATED_LINE_WIDTH`),
    so the edge is unknown unless the same line is chosen either way. What is
    drawn at a position is the cell drawn there, the merged cell laid out
    where it begins: a cell a merge swallowed is not drawn, and the lines
    written on it draw nothing. An edge inside a merged cell is drawn by
    nothing.
    """
    drawn = covering_cell(table, row, column)
    if drawn is None:
        return []
    positions = [(row, column, side)]
    if side in NEIGHBOUR_SIDES:
        opposite, down, across = NEIGHBOUR_SIDES[side]
        neighbour = covering_cell(table, row + down, column + across)
        if neighbour is drawn:
            return []
        if neighbour is not None:
            positions.append((row + down, column + across, opposite))
    stated: list[tuple[tuple[int, int], StatedLine]] = []
    for at_row, at_column, at_side in positions:
        origin = covering_position(table, at_row, at_column)
        if origin is None:
            continue
        known, line = cell_line(doc, slide, table, at_row, at_column, origin[2], at_side)
        if not known:
            return None
        if line is not None:
            stated.append(((origin[0], origin[1]), line))

    def chosen(unknown_width: int) -> BorderLine | None:
        """The line drawn, a side of unknown width weighed as ``unknown_width``."""
        weighed = [
            ((unknown_width if line.width is None else line.width, *laid_out), line) for laid_out, line in stated
        ]
        return max(weighed, key=lambda entry: entry[0])[1].drawn if weighed else None

    drawn_line = chosen(0)
    if drawn_line is not chosen(LIBREOFFICE_UNSTATED_LINE_WIDTH):
        return None
    return [drawn_line] if drawn_line is not None else []


def covering_position(table: ET.Element, row: int, column: int) -> tuple[int, int, ET.Element] | None:
    """The cell drawn at one grid position and the position it starts at (:func:`covering_cell`)."""
    cell = table_cell(table, row, column)
    while cell is not None:
        if merge_flag(cell, "hMerge") and column > 1:
            column -= 1
        elif merge_flag(cell, "vMerge") and row > 1:
            row -= 1
        else:
            return row, column, cell
        cell = table_cell(table, row, column)
    return None


def color_opacity(color: ET.Element | None, placeholder: ET.Element | None = None) -> float | None:
    """How opaque one fill colour paints, from 0 (not at all) to 1; None when unreadable.

    ``a:alpha`` keeps that much of the colour, the rest letting through what
    lies behind, and no ``a:alpha`` is fully opaque. A ``phClr`` colour
    paints with the colour it stands for, so that colour's own alpha applies
    as well: a Light Style table's band is accent 1 at 20%.
    """
    if color is None:
        return None
    holders = [color]
    if local_name(color.tag) == "schemeClr" and unqualified_attr(color, "val", "") == "phClr":
        holders.append(placeholder)
    opacity = 1.0
    for holder in holders:
        for alpha in child_elements(holder, "alpha", ns=DRAWINGML_NS):
            raw = xsd_int_value(unqualified_attr(alpha, "val", None))
            if raw is None or raw < 0:
                return None
            opacity *= min(raw, 100000) / 100000
    return opacity


def opaque_fill_colors(fill: ET.Element | None, placeholder: ET.Element | None) -> list[ET.Element]:
    """The colours of a fill (:func:`ppt_fill_colors`) that paint fully opaque.

    A colour painted partly see-through shows as a blend with what lies
    behind it, not as itself, so it answers to no colour a rule names.
    """
    return [color for color in ppt_fill_colors(fill) if color_opacity(color, placeholder) == 1.0]


def fill_paints(fill: ET.Element | None, placeholder: ET.Element | None) -> bool:
    """Whether a cell or table fill paints anything: a fill other than none or the
    group's, and not one whose every colour is fully transparent."""
    if fill is None or local_name(fill.tag) in ("noFill", "grpFill"):
        return False
    colors = ppt_fill_colors(fill)
    return not colors or any(color_opacity(color, placeholder) != 0 for color in colors)


def cell_solid_rgb(
    doc: OpenXmlPackage, slide: int, table: ET.Element, row: int, column: int
) -> tuple[int, int, int] | None:
    """The one colour the cell drawn at a grid position shows (:func:`cell_paint`), or None
    when it shows no solid colour or paints it partly see-through."""
    position = covering_position(table, row, column)
    if position is None:
        return None
    entry = DrawnCell(slide, table, *position)
    paint = cell_paint(doc, entry)
    return cell_shown_rgb(doc, entry, paint) if paint is not None else None


def table_background_paint(
    doc: OpenXmlPackage, entry: DrawnCell
) -> tuple[ET.Element | None, ET.Element | None] | None:
    """The fill a table paints beneath its cells -- the one ``a:tblPr`` states,
    else its style's ``a:tblBg`` -- and what ``phClr`` stands for in it; None when
    it paints none or the style cannot be read."""
    background = own_fill(first_child(entry.table, "tblPr", ns=DRAWINGML_NS))
    if background is not None and local_name(background.tag) != "grpFill":
        return (background, None) if fill_paints(background, None) else None
    style, known = table_style_definition(doc, entry.table)
    if not known:
        return None
    stated = style_fill(doc, ppt_slide_master_path(doc, entry.slide), first_child(style, "tblBg", ns=DRAWINGML_NS))
    return stated if stated is not None and fill_paints(*stated) else None


def cell_shown_rgb(
    doc: OpenXmlPackage, entry: DrawnCell, paint: tuple[ET.Element | None, ET.Element | None]
) -> tuple[int, int, int] | None:
    """The one colour a cell painted with a solid fill shows, or None.

    An opaque colour shows as itself. A partly see-through one shows blended
    with the table's background beneath it when that background is one
    opaque colour (:func:`table_background_paint`): Themed Style 2 bands its
    rows in white at 20% over an accent background, which shows as a tint of
    the accent -- the colour LibreOffice writes out for the cell. Over
    anything else the blend cannot be told, and the cell shows no one colour.
    """
    fill, placeholder = paint
    if fill is None or local_name(fill.tag) != "solidFill":
        return None
    colors = ppt_fill_colors(fill)
    opacity = color_opacity(colors[0], placeholder) if colors else None
    if opacity is None:
        return None
    master_path = ppt_slide_master_path(doc, entry.slide)
    color_map = ppt_slide_color_map(doc, entry.slide)
    shown = ppt_rendered_rgb(doc, master_path, colors[0], placeholder, color_map=color_map)
    if shown is None or opacity == 1.0:
        return shown
    background = table_background_paint(doc, entry)
    if background is None or background[0] is None or local_name(background[0].tag) != "solidFill":
        return None
    under = ppt_fill_colors(background[0])
    if not under or color_opacity(under[0], background[1]) != 1.0:
        return None
    beneath = ppt_rendered_rgb(doc, master_path, under[0], background[1], color_map=color_map)
    if beneath is None:
        return None
    red, green, blue = (
        round(opacity * top + (1 - opacity) * bottom) for top, bottom in zip(shown, beneath, strict=True)
    )
    return red, green, blue


def line_shows(
    doc: OpenXmlPackage, slide: int, table: ET.Element, row: int, column: int, side: str, line: BorderLine
) -> bool:
    """Whether a line drawn on one side of a grid position stands out from the cells it lies on.

    A line is drawn across its edge, half over each cell, so a solid line in
    the very colour of either cell, or one too close to it to tell apart
    (:data:`LINE_BLEND_DIFFERENCE`), blends into that one and only seems to
    extend the other: a white inside line of Medium Style 2, PowerPoint's
    default table style, beside a white cell shows no line there, whatever
    colour the cell across it has. A diagonal lies on its own cell alone. An
    outer edge borders whatever lies outside the table, so only its own cell
    is compared.
    """
    if local_name(line.fill.tag) != "solidFill":
        return True
    color = ppt_rendered_rgb(
        doc,
        ppt_slide_master_path(doc, slide),
        next(iter(child_elements(line.fill)), None),
        line.placeholder,
        color_map=ppt_slide_color_map(doc, slide),
    )
    if color is None:
        return True
    positions = [(row, column)]
    if side in NEIGHBOUR_SIDES:
        _opposite, down, across = NEIGHBOUR_SIDES[side]
        positions.append((row + down, column + across))
    return not any(
        (fill := cell_solid_rgb(doc, slide, table, *position)) is not None
        and colour_difference(fill, color) <= LINE_BLEND_DIFFERENCE
        for position in positions
    )


LINE_BLEND_DIFFERENCE = 3.0
"""How far apart a line's colour and a cell's may lie, as the CIE 1976 colour difference
(:func:`colour_difference`), for a thin line on the cell to blend into it: a difference about the
least a viewer notices between two large patches side by side, so a white line beside a cell of
``FFFDF9`` shows nothing, while a ``F2F2F2`` one beside white is still a faint line."""


def colour_difference(one: tuple[int, int, int], other: tuple[int, int, int]) -> float:
    """How far apart two sRGB colours look: the distance between them in CIELAB (CIE 1976 ΔE*ab, D65 white)."""

    def lab(rgb: tuple[int, int, int]) -> tuple[float, float, float]:
        linear = [
            value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4
            for value in (channel / 255 for channel in rgb)
        ]
        x = (0.4124 * linear[0] + 0.3576 * linear[1] + 0.1805 * linear[2]) / 0.95047
        y = 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]
        z = (0.0193 * linear[0] + 0.1192 * linear[1] + 0.9505 * linear[2]) / 1.08883
        fx, fy, fz = (value ** (1 / 3) if value > 216 / 24389 else (24389 / 27 * value + 16) / 116 for value in (x, y, z))
        return 116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz)

    return math.dist(lab(one), lab(other))


def line_matches(
    line: BorderLine,
    expected_width: float | None,
    expected_color: str,
    doc: OpenXmlPackage,
    slide: int,
) -> bool:
    """Whether a border line is drawn the width and colour a rule states.

    A line whose width neither the cell nor its table style states has no
    width to compare.
    """
    if expected_width is not None and (
        line.width is None
        or not numbers_close(line.width / EMU_PER_POINT, expected_width, POINT_TOLERANCE)
    ):
        return False
    if expected_color:
        master_path = ppt_slide_master_path(doc, slide)
        color_map = ppt_slide_color_map(doc, slide)
        return any(
            ppt_colors_answer(
                ppt_paint_color_values(doc, master_path, color, line.placeholder, color_map=color_map),
                expected_color,
                doc,
                master_path,
                color_map=color_map,
            )
            for color in ppt_fill_colors(line.fill)
        )
    return True


def run_typefaces(doc: OpenXmlPackage, entry: CellRun, script: str) -> list[str]:
    """The typefaces a cell run renders in, for the script a rule asks about.

    Without ``script`` the faces of the scripts the run's characters are
    written in answer (:func:`~.text_slide.text_scripts`): Chinese text is
    drawn in the run's East Asian face and digits and Latin letters in its
    Latin face, so a run mixing both shows both. Each script's face is the
    nearest one stated along the run's inheritance chain, a theme reference
    resolved, and else the theme's minor font for that script
    (:func:`~.text_slide.script_typeface`). Neither script borrows the
    other's face: Chinese text whose run names only a Latin face, as
    python-pptx's ``font.name`` writes it, is drawn in the theme's Chinese
    face, and LibreOffice draws it in a CJK face of its own when nothing
    names one. A script whose face nothing names reads as "".
    """
    holders = cell_run_holders(doc, entry)
    languages = (ppt_resolved_attr(holders, "lang"), ppt_resolved_attr(holders, "altLang"))
    wanted = [script] if script in SCRIPT_TAGS else text_scripts(text_of_xml(entry.run))
    faces = [script_typeface(doc, entry.slide, "", holders, name, languages) for name in wanted]
    return ["" if face.startswith("+") else face for face in faces]


def check_ppt_slide_has_table(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a slide draws a table."""
    return any(True for _index, _table in slide_tables(doc, rule))


def check_ppt_table_dimensions(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many rows and columns a table is laid out in.

    The grid states the columns: PowerPoint lays a table out on its
    ``a:gridCol`` entries, and a cell no grid column holds is not drawn as a
    column. A merged cell is still written, so every row states one cell per
    grid column, and a table whose rows disagree with its grid is not one
    PowerPoint opens as laid out.
    """
    expected_rows = rule.integer("expected_row_count", minimum=1)
    expected_columns = rule.integer("expected_column_count", minimum=1)
    if expected_rows is None or expected_columns is None:
        return False
    for _index, table in slide_tables(doc, rule):
        rows = table_rows(table)
        columns = len(table_grid_widths(table))
        if (
            len(rows) == expected_rows
            and columns == expected_columns
            and all(
                len(child_elements(row, "tc", ns=DRAWINGML_NS)) == columns
                for row in rows
            )
        ):
            return True
    return False


def check_ppt_table_cell_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a table cell says.

    A position a merge swallowed says what the merged cell drawn over it
    says, and the text the swallowed cell keeps is not shown (:func:`drawn_cells`).
    """
    expected = norm_key(rule.params.get("expected_text"))
    relation = str(rule.params.get("relation", "contains"))
    if not expected or relation not in CELL_TEXT_RELATIONS:
        return False
    for _slide, cell in drawn_cells(doc, rule):
        actual = norm_key(cell_text(cell))
        if actual == expected or (relation == "contains" and expected in actual):
            return True
    return False


def check_ppt_table_merged_cell(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a table merges a cell across the rows or columns beside it.

    The merged cell keeps the row and column it starts at and states how far
    it reaches; the cells it swallowed stay in the file, marked as continued -
    ``hMerge`` along its first row, ``vMerge`` down its first column, and
    either mark in the rest. A span with no such marks is not drawn as one
    merged cell, so every covered cell has to carry its mark, and the anchor
    must not itself be swallowed by a merge.
    """
    row = rule.integer("row", minimum=1)
    column = rule.integer("column", minimum=1)
    row_span = rule.integer("row_span", minimum=1) or 1
    column_span = rule.integer("column_span", minimum=1) or 1
    if row is None or column is None:
        return False

    def covered(table: ET.Element, down: int, across: int) -> bool:
        cell = table_cell(table, row + down, column + across)
        if down == 0:
            return merge_flag(cell, "hMerge")
        if across == 0:
            return merge_flag(cell, "vMerge")
        return merge_flag(cell, "hMerge") or merge_flag(cell, "vMerge")

    for _index, table in slide_tables(doc, rule):
        cell = table_cell(table, row, column)
        if cell is None or merge_flag(cell, "hMerge") or merge_flag(cell, "vMerge"):
            continue
        rows = xsd_int_value(unqualified_attr(cell, "rowSpan", "")) or 1
        columns = xsd_int_value(unqualified_attr(cell, "gridSpan", "")) or 1
        if (
            rows == row_span
            and columns == column_span
            and all(
                covered(table, down, across)
                for down in range(rows)
                for across in range(columns)
                if down or across
            )
        ):
            return True
    return False


TABLE_LINE_AXES = ("row", "column")
TABLE_LINE_RELATIONS = ("equals", "contains")
SORT_ORDERS = ("ascending", "descending")
SORT_VALUE_TYPES = ("text", "number")


def table_line(
    table: ET.Element, axis: str, index: int, key: Callable[[str], str] = norm_key, start: int = 1
) -> list[str] | None:
    """The folded texts of the cells drawn along one row or one column, in order, or None
    past the table's edge.

    A merged cell is drawn once across the positions it covers, and the cells
    it swallowed draw nothing (:func:`covering_cell`), so the line reads the
    merged cell once and none of the text a swallowed cell keeps. ``key``
    folds each text, :func:`norm_key` by default. A column is read from the
    physical row ``start`` down, so the rows above it are left out however
    many cells merged across them they draw.
    """
    rows = table_rows(table)
    if axis == "row":
        if index > len(rows):
            return None
        width = len(child_elements(rows[index - 1], "tc", ns=DRAWINGML_NS))
        positions = [(index, column) for column in range(1, width + 1)]
    else:
        if all(table_cell(table, row, index) is None for row in range(1, len(rows) + 1)):
            return None
        positions = [(row, index) for row in range(max(start, 1), len(rows) + 1)]
    texts: list[str] = []
    previous: ET.Element | None = None
    for row, column in positions:
        cell = covering_cell(table, row, column)
        if cell is not None and cell is previous:
            continue
        previous = cell
        texts.append(key(cell_text(cell)) if cell is not None else "")
    return texts


def check_ppt_table_contains_texts(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that one table holds every text a task lists, each in some cell.

    The text a cell swallowed by a merge keeps is not drawn (:func:`covering_cell`).
    """
    wanted = ppt_text_keys(rule, "expected_texts")
    if not wanted:
        return False
    for _index, table in slide_tables(doc, rule):
        said = [
            norm_key(cell_text(drawn))
            for row, column, _cell in table_cells(table)
            if (drawn := covering_cell(table, row, column)) is not None
        ]
        if all(any(key in cell for cell in said) for key in wanted):
            return True
    return False


def line_text_keys(value: object) -> list[str]:
    """The folded text each cell along a row or column is asked to say, in order.

    Every entry keeps its place, a blank one included: ``["项目", "", "备注"]``
    asks for an empty second cell, and dropping the blank would ask the
    second cell for ``备注``. A text value lists its entries separated by
    ``|``.
    """
    if isinstance(value, (list, tuple)):
        return [norm_key(part) for part in value]
    return [norm_key(part) for part in str(value).split("|")] if value else []


def check_ppt_table_row_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what one row or one column of a table says, cell by cell.

    A blank entry is a cell position (:func:`line_text_keys`): with
    ``equals`` that cell has to be empty, and with ``contains`` it may say
    anything. Entries that are all blank ask ``contains`` for nothing.
    """
    axis = stated_choice(rule.params.get("axis"), TABLE_LINE_AXES, "row")
    relation = stated_choice(rule.params.get("relation"), TABLE_LINE_RELATIONS, "equals")
    index = rule.integer("index", minimum=1)
    wanted = line_text_keys(rule.params.get("expected_texts"))
    if not axis or not relation or index is None or not wanted:
        return False
    if relation == "contains" and not any(wanted):
        return False
    for _slide, table in slide_tables(doc, rule):
        line = table_line(table, axis, index)
        if line is None:
            continue
        if relation == "equals" and line == wanted:
            return True
        if relation == "contains" and len(line) >= len(wanted) and all(
            key in cell for key, cell in zip(wanted, line)
        ):
            return True
    return False


CELL_NUMBER = re.compile(
    r"(?P<sign>[+-]?)(?P<lead>\D*?)(?P<inner_sign>[+-]?)"
    r"(?P<digits>\d{1,3}(?:,\d{3})+|\d+)(?P<fraction>\.\d+)?(?P<unit>\D*)"
)
"""A number written in a cell: a sign, what stands before the digits, the
digits with or without thousands separators, a fraction, and what follows."""
UNIT_MARKS = frozenset("%‰/")
"""The characters other than letters and symbols a unit after a number is
written with: a percent sign, a per mille sign, the slash of ``元/件``."""


def cell_number(text: str) -> tuple[str, float] | None:
    """The unit and the number one folded cell text states, or None when it states none.

    A number may carry a sign, thousands separators and a fraction, and be
    written with currency symbols before it or after it (any Unicode ``Sc``
    character: ``¥1,200``, ``-$45``, ``1200€``) and a unit after it
    (``1200元``, ``3.5kg``, ``12元/件``, ``45%``). The unit is everything but
    the sign and the digits, so ``¥45`` and ``45元`` are stated in different
    units. Text before the digits that is not a currency symbol, or a unit
    holding a digit or punctuation, is not a number: ``第3名``, ``2024-01``.
    """
    plain = finite_float_text(text)
    if plain is not None:
        return "", float(plain)
    match = CELL_NUMBER.fullmatch(text)
    if match is None or (match["sign"] and match["inner_sign"]):
        return None
    lead, unit = match["lead"], match["unit"]
    if not all(unicodedata.category(char) == "Sc" for char in lead) or not all(
        char.isalpha() or char in UNIT_MARKS or unicodedata.category(char) in ("Sc", "So")
        for char in unit
    ):
        return None
    value = float(match["digits"].replace(",", "") + (match["fraction"] or ""))
    return lead + unit, -value if "-" in (match["sign"], match["inner_sign"]) else value


def sort_key(text: str, value_type: str) -> tuple[str, float] | str | None:
    """What one cell sorts by: its folded text, which is collated before it is compared,
    or the unit and the number it states (:func:`cell_number`)."""
    if value_type == "text":
        return text or None
    return cell_number(text)


def word_key(text: str) -> str:
    """A cell's text as word-by-word alphabetical order reads it: case folded, and its
    words kept apart by one space, which sorts before every letter and digit."""
    return " ".join(text.split()).casefold()


def check_ppt_table_column_sorted(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a table's column is sorted, below its header rows.

    ``header_rows`` counts physical rows: a header cell merged down two rows
    is two header rows, and the column is read from the row below them.

    Text sorts in one of the orders Excel and LibreOffice collate it in, the
    ones a sorted Word table or worksheet range is judged by
    (:data:`~..rules_common.TEXT_COLLATIONS`): case, width and accents do
    not count, and Chinese sorts by pinyin, before or after Latin letters,
    or by radical and stroke. Character-code order is none of them, so a
    Chinese column in that order is not sorted. Both ways of ordering words
    answer: letter by letter, the spaces ignored ("Newark" before "New
    York"), and word by word (:func:`word_key`, "New York" before
    "Newark"), which is how LibreOffice and Excel sort. Numbers sort by
    value, and only within one unit: a column holding ``1kg`` and
    ``500g``, or ``¥45`` and ``45元``, states no one order of numbers and
    fails.

    Sorting a table by a column moves whole rows: a column put in order on
    its own, leaving the rest of each row where it was, or the rows out of
    order deleted, sorts nothing. So where the seed's slides drew a table,
    the sorted table's rows below its headers have to be the rows one of
    them held, each whole, however many times (:func:`body_rows`).
    """
    column = rule.integer("column", minimum=1)
    header_rows = rule.integer("header_rows", minimum=0) if "header_rows" in rule.params else 1
    order = stated_choice(rule.params.get("order"), SORT_ORDERS, "ascending")
    value_type = stated_choice(rule.params.get("value_type"), SORT_VALUE_TYPES, "text")
    if column is None or header_rows is None or not order or not value_type:
        return False

    def in_order(keys: list) -> bool:
        pairs = list(zip(keys, keys[1:]))
        if order == "ascending":
            return all(one <= other for one, other in pairs)
        return all(one >= other for one, other in pairs)

    seed = seed_in_scope(doc)
    seed_rows = (
        [
            body_rows(table, header_rows)
            for index in guarded_slide_indices(seed, doc, rule.params.get("slide"))
            for frame in slide_table_frames(seed, index)[0]
            for table in descendants(frame, "tbl")
        ]
        if seed is not None
        else []
    )
    for _slide, table in slide_tables(doc, rule):
        line = table_line(table, "column", column, start=header_rows + 1)
        if line is None or (seed_rows and body_rows(table, header_rows) not in seed_rows):
            continue
        keys = [sort_key(text, value_type) for text in line]
        if len(keys) < 2 or any(key is None for key in keys):
            continue
        if value_type == "number":
            if len({key[0] for key in keys if isinstance(key, tuple)}) == 1 and in_order(keys):
                return True
            continue
        spellings = (line, table_line(table, "column", column, word_key, start=header_rows + 1) or [])
        if any(
            in_order([collation(text) for text in texts])
            for texts in spellings
            for collation in TEXT_COLLATIONS
        ):
            return True
    return False


def body_rows(table: ET.Element, header_rows: int) -> Counter[tuple[str, ...]]:
    """The rows a table draws below its header rows, each as the folded texts of its cells in order,
    counted (:func:`table_line`)."""
    return Counter(
        tuple(line)
        for index in range(header_rows + 1, len(table_rows(table)) + 1)
        if (line := table_line(table, "row", index)) is not None
    )


DEFAULT_PARAGRAPH_ALIGNMENT = "l"
"""How a paragraph is aligned when nothing along its chain states it: at the left."""


def check_ppt_table_cell_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how the paragraphs of a table cell are aligned.

    A paragraph stating no ``algn`` of its own is aligned as its chain
    states (:func:`cell_paragraph_holders`), and at the left when nothing
    does, so a left alignment written out and one left unstated are the same
    paragraph. The value is read as the schema spells it, so ``dist`` is not
    ``just`` and a value the schema does not define matches nothing. A cell
    a merge swallowed shows the merged cell's paragraphs (:func:`drawn_cells`).
    A paragraph showing no text draws nothing to align -- a blank corner cell
    of a header row -- and is not read, as the font rules leave out a run
    drawing no text.
    """
    expected = ppt_alignment_value(str(rule.params.get("expected_alignment") or ""))
    if not expected:
        return False
    paragraphs = [
        (slide, cell, paragraph)
        for slide, cell in drawn_cells(doc, rule)
        for paragraph in cell_paragraphs(rule, cell)
        if norm_key(text_of_xml(paragraph))
    ]
    return bool(paragraphs) and all(
        paragraph_alignment(doc, slide, cell, paragraph) == expected
        for slide, cell, paragraph in paragraphs
    )


def paragraph_alignment(
    doc: OpenXmlPackage,
    slide: int,
    cell: ET.Element,
    paragraph: ET.Element,
) -> str:
    """How one cell paragraph is aligned, as ``ST_TextAlignType`` spells it."""
    stated = ppt_resolved_attr(cell_paragraph_holders(doc, slide, cell, paragraph), "algn")
    return DEFAULT_PARAGRAPH_ALIGNMENT if stated is None else stated


def check_ppt_table_cell_anchor(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where a table cell holds its text between top and bottom.

    A cell a merge swallowed shows the merged cell over it, so the merged
    cell's anchoring is what that position shows (:func:`drawn_cells`).
    """
    expected = PPT_TEXT_ANCHORS.get(str(rule.params.get("expected_anchor") or ""))
    if expected is None:
        return False
    cells = [cell for _slide, cell in drawn_cells(doc, rule)]
    return bool(cells) and all(
        unqualified_attr(
            first_child(cell, "tcPr", ns=DRAWINGML_NS), "anchor", "t"
        )
        == expected
        for cell in cells
    )


def check_ppt_table_cell_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the typeface every run of text a rule addresses is set in.

    A run for which nothing along its chain names a face fails, so formatting
    one run of a cell, or one cell of a row, does not answer for the rest.
    Without ``script`` every script a run's text is written in has to be set
    in the face (:func:`run_typefaces`): Chinese text whose run names the
    face only for Latin letters, as python-pptx's ``font.name`` writes it,
    is still drawn in the theme's Chinese face.
    """
    expected = str(rule.params.get("expected_font") or "")
    script = str(rule.params.get("script") or "")
    if not expected or (script and script not in SCRIPT_TAGS):
        return False
    runs = addressed_runs(doc, rule)
    return bool(runs) and all(
        bool(faces := run_typefaces(doc, entry, script))
        and all(face and compare_font(face, expected) for face in faces)
        for entry in runs
    )


def check_ppt_table_cell_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the size every run of text a rule addresses is set in, in points.

    A run that states no size takes the nearest one its chain states; a run
    for which nothing states one fails.
    """
    expected = rule.number("expected_size_pt")
    if expected is None:
        return False
    comparison = rule.params.get("size_comparison", "equals")
    runs = addressed_runs(doc, rule)

    def size_matches(entry: CellRun) -> bool:
        raw = dml_text_font_size_value(
            ppt_resolved_attr(cell_run_holders(doc, entry), "sz")
        )
        return raw is not None and compare_number(
            raw / HUNDREDTHS_PER_POINT, expected, comparison, POINT_TOLERANCE
        )

    return bool(runs) and all(size_matches(entry) for entry in runs)


TEXT_FILL_ELEMENTS = (
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
)


def stated_text_fill(holders: list[ET.Element | None]) -> ET.Element | None:
    """The fill the nearest of some run property holders states for the letters."""
    for holder in holders:
        fill = next(
            (
                child
                for child in child_elements(holder)
                if local_name(child.tag) in TEXT_FILL_ELEMENTS
            ),
            None,
        )
        if fill is not None:
            return fill
    return None


def style_text_color(doc: OpenXmlPackage, entry: DrawnCell) -> tuple[bool, ET.Element | None]:
    """Whether the scorer can read it, and the colour a cell's table style sets its text in.

    Each part formatting the cell's position (:func:`table_style_parts`)
    that states a colour in its ``a:tcTxStyle`` -- its own, or else its
    ``a:fontRef``'s -- replaces what the parts beneath it state. None is a
    style that leaves the colour to the text styles.
    """
    style, known = table_style_definition(doc, entry.table)
    if not known or not table_style_text_known(entry.table):
        return False, None
    found = None
    for part in table_style_parts(entry.table, entry.row, entry.column):
        text_style = first_child(first_child(style, part, ns=DRAWINGML_NS), "tcTxStyle", ns=DRAWINGML_NS)
        color = next(
            (child for child in child_elements(text_style) if local_name(child.tag) in COLOR_ELEMENTS),
            None,
        )
        if color is None:
            color = next(
                (
                    child
                    for child in child_elements(first_child(text_style, "fontRef", ns=DRAWINGML_NS))
                    if local_name(child.tag) in COLOR_ELEMENTS
                ),
                None,
            )
        if color is not None:
            found = color
    return True, found


def run_color(doc: OpenXmlPackage, entry: DrawnCell, run: CellRun) -> tuple[bool, ET.Element | None]:
    """Whether the scorer can read it, and what paints a cell run's letters: a solid fill or a colour.

    The run's own properties decide, then its paragraph's run defaults, then
    its cell's list style, then the table style (:func:`style_text_color`),
    then the master's ``p:otherStyle`` and the presentation's defaults. A
    letter fill that is not solid paints no one colour and answers None.
    """
    own = stated_text_fill(own_run_holders(run))
    if own is None:
        known, styled = style_text_color(doc, entry)
        if not known:
            return False, None
        if styled is not None:
            return True, styled
        own = stated_text_fill(cell_run_holders(doc, run))
    return True, own if own is not None and local_name(own.tag) == "solidFill" else None


def check_ppt_table_cell_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour every run of text a rule addresses is set in.

    A run is set in the colour its own properties or its cell's list style
    state, else the one its table style sets for its position -- a header
    row Medium Style 2 sets in white -- else the text styles' (:func:`run_color`).
    A table style the scorer cannot read leaves a run stating no colour
    unknown, and the rule fails.
    """
    expected = str(rule.params.get("expected_color") or "")
    if not expected:
        return False
    runs = addressed_runs(doc, rule)
    pairs = [
        (entry, run)
        for entry in addressed_drawn_cells(doc, rule)
        for run in runs
        if run.cell is entry.cell
    ]

    def set_in(entry: DrawnCell, run: CellRun) -> bool:
        known, color = run_color(doc, entry, run)
        return known and color is not None and colors_match(
            color,
            expected,
            doc,
            ppt_slide_master_path(doc, entry.slide),
            ppt_slide_color_map(doc, entry.slide),
        )

    return bool(pairs) and all(set_in(entry, run) for entry, run in pairs)


def check_ppt_table_cell_border(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a table cell draws a border on one of its sides.

    A side is drawn by the line the cell or its neighbour across that edge
    states, or by the one the table style gives it (:func:`edge_lines`), and
    shows only when the line stands out from the cells it lies on
    (:func:`line_shows`). A table style the scorer cannot read, or a table
    naming no style (:func:`style_border`), leaves an unstated side unknown,
    and the rule fails either way.
    """
    side = CELL_BORDER_SIDES.get(str(rule.params.get("side") or ""))
    expected = rule.boolean("expected_present", default=None)
    if side is None or expected is None:
        return False
    row = addressed_index(rule, "row")
    column = addressed_index(rule, "column")
    states = [
        (
            lines
            if (lines := edge_lines(doc, index, table, row_number, column_number, side)) is None
            else [line for line in lines if line_shows(doc, index, table, row_number, column_number, side, line)]
        )
        for index, table in slide_tables(doc, rule)
        for row_number, column_number, _cell in table_cells(table)
        if index_matches(row_number, row) and index_matches(column_number, column)
    ]
    return bool(states) and all(
        lines is not None and bool(lines) == expected for lines in states
    )


def table_boundaries(
    doc: OpenXmlPackage, slide: int, table: ET.Element, side: str, *, shown_as_stated: bool = False
) -> list[list[BorderLine] | None]:
    """The lines drawn on each boundary between two rows or two columns.

    ``side`` is ``horizontal`` for the boundaries between rows and
    ``vertical`` for those between columns. Each boundary is one grid
    position's edge between the two cells drawn either side of it, and
    :func:`edge_lines` reads what draws it: the borders both cells state on
    that edge, or their table style's. A line that does not stand out from
    the two cells (:func:`line_shows`) draws nothing, unless
    ``shown_as_stated``: a rule naming the line's colour reads it as stated.
    There is no boundary inside a merged cell, and the outer edges of the
    table are not between anything, so neither is returned. A boundary the
    scorer cannot read is None.
    """
    first_side = TABLE_BORDER_AXES[side][0]
    rows = len(table_rows(table))
    columns = len(table_grid_widths(table))
    if side == "horizontal":
        pairs = [
            ((row, column), (row + 1, column))
            for row in range(1, rows)
            for column in range(1, columns + 1)
        ]
    else:
        pairs = [
            ((row, column), (row, column + 1))
            for row in range(1, rows + 1)
            for column in range(1, columns)
        ]
    boundaries = []
    for one, other in pairs:
        one_cell, other_cell = covering_cell(table, *one), covering_cell(table, *other)
        if one_cell is None or other_cell is None or one_cell is other_cell:
            continue
        lines = edge_lines(doc, slide, table, *one, first_side)
        if lines is not None and not shown_as_stated:
            lines = [line for line in lines if line_shows(doc, slide, table, *one, first_side, line)]
        boundaries.append(lines)
    return boundaries


def check_ppt_table_border(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how a table draws the lines between its rows or its columns.

    Every boundary between two rows (or two columns) has to be drawn and drawn
    as stated: a line styled on one cell does not stand for the rest of the
    table, and a boundary no cell and no table style draws a line on shows
    none. Asked only for a width, a boundary also has to be seen: a line in
    the colour of both cells it divides draws nothing (:func:`table_boundaries`).
    """
    side = str(rule.params.get("side") or "")
    expected_width = rule.number("expected_width_pt")
    expected_color = str(rule.params.get("expected_color") or "")
    if side not in TABLE_BORDER_AXES or (expected_width is None and not expected_color):
        return False
    for index, table in slide_tables(doc, rule):
        boundaries = table_boundaries(doc, index, table, side, shown_as_stated=bool(expected_color))
        if boundaries and all(
            lines
            and all(
                line_matches(line, expected_width, expected_color, doc, index)
                for line in lines
            )
            for lines in boundaries
        ):
            return True
    return False


def cell_sides_readable(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the scorer can read every addressed cell side on the addressed slides'
    tables (:func:`edge_lines`): the sides whose border the rule sets.

    A side no cell states in a table naming no style, or a style the scorer
    cannot read, is drawn by one application and not the other, so a task
    about it could be met by a LibreOffice save of the untouched file and is
    no task. A slide with no table yet asks for one to be drawn, but a row or
    column no cell can sit at (:data:`UNADDRESSABLE`) never names one.
    """
    side = CELL_BORDER_SIDES.get(str(rule.params.get("side") or ""))
    row = addressed_index(rule, "row")
    column = addressed_index(rule, "column")
    if side is None or UNADDRESSABLE in (row, column):
        return False
    return all(
        edge_lines(doc, index, table, row_number, column_number, side) is not None
        for index, table in slide_tables(doc, rule)
        for row_number, column_number, _cell in table_cells(table)
        if index_matches(row_number, row) and index_matches(column_number, column)
    )


def table_boundaries_readable(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the scorer can read every boundary on the asked side of every table on the
    addressed slides (:func:`table_boundaries`): the lines the rule sets.

    Any table answering the rule passes it, so one boundary drawn by
    LibreOffice and not by PowerPoint -- a side no cell states in a table
    naming no style -- lets a LibreOffice save of the untouched file pass,
    and is no task. A slide with no table yet asks for one to be drawn.
    """
    side = str(rule.params.get("side") or "")
    if side not in TABLE_BORDER_AXES:
        return False
    return all(
        lines is not None
        for index, table in slide_tables(doc, rule)
        for lines in table_boundaries(doc, index, table, side, shown_as_stated=True)
    )


BUILT_IN_TABLE_STYLE_IDS = {
    "Themed Style 1": (
        "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
        "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}",
        "{284E427A-3D55-4303-BF80-6455036E1DE7}",
        "{69C7853C-536D-4A76-A0AE-DD22124D55A5}",
        "{775DCB02-9BB8-47FD-8907-85C794F793BA}",
        "{35758FB7-9AC5-4552-8A53-C91805E547FA}",
        "{08FB837D-C827-4EFA-A057-4D05807E0F7C}",
    ),
    "Themed Style 2": (
        "{5940675A-B579-460E-94D1-54222C63F5DA}",
        "{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}",
        "{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}",
        "{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}",
        "{E269D01E-BC32-4049-B463-5C60D7B0CCD2}",
        "{327F97BB-C833-4FB7-BDE5-3F7075034690}",
        "{638B1855-1B75-4FBE-930C-398BA8C253C6}",
    ),
    "Light Style 1": (
        "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}",
        "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}",
        "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}",
        "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}",
        "{D27102A9-8310-4765-A935-A1911B00CA55}",
        "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}",
        "{68D230F3-CF80-4859-8CE7-A43EE81993B5}",
    ),
    "Light Style 2": (
        "{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}",
        "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}",
        "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}",
        "{F2DE63D5-997A-4646-A377-4702673A728D}",
        "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}",
        "{5A111915-BE36-4E01-A7E5-04B1672EAD32}",
        "{912C8C85-51F0-491E-9774-3900AFEF0FD7}",
    ),
    "Light Style 3": (
        "{616DA210-FB5B-4158-B5E0-FEB733F419BA}",
        "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}",
        "{5DA37D80-6434-44D0-A028-1B22A696006F}",
        "{8799B23B-EC83-4686-B30A-512413B5E67A}",
        "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}",
        "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}",
        "{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}",
    ),
    "Medium Style 1": (
        "{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}",
        "{B301B821-A1FF-4177-AEE7-76D212191A09}",
        "{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}",
        "{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}",
        "{1E171933-4619-4E11-9A3F-F7608DF75F80}",
        "{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}",
        "{10A1B5D5-9B99-4C35-A422-299274C87663}",
    ),
    "Medium Style 2": (
        "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}",
        "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}",
        "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}",
        "{00A15C55-8517-42AA-B614-E9B94910E393}",
        "{7DF18680-E054-41AD-8BC1-D1AEF772440D}",
        "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}",
    ),
    "Medium Style 3": (
        "{8EC20E35-A176-4012-BC5E-935CFFF8708E}",
        "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}",
        "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}",
        "{EB344D84-9AFB-497E-A393-DC336BA19D2E}",
        "{EB9631B5-78F2-41C9-869B-9F39066F8104}",
        "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}",
        "{2A488322-F2BA-4B5B-9748-0D474271808F}",
    ),
    "Medium Style 4": (
        "{D7AC3CCA-C797-4891-BE02-D94E43425B78}",
        "{69CF1AB2-1976-4502-BF36-3FF5EA218861}",
        "{8A107856-5554-42FB-B03E-39F5DBC370BA}",
        "{0505E3EF-67EA-436B-97B2-0124C06EBD24}",
        "{C4B1156A-380E-4F78-BDF5-A606A8083BF9}",
        "{22838BEF-8BB2-4498-84A7-C5851F593DF1}",
        "{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}",
    ),
    "Dark Style 1": (
        "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}",
        "{125E5076-3810-47DD-B79F-674D7AD40C01}",
        "{37CE84F3-28C3-443E-9E96-99CF82512B78}",
        "{D03447BB-5D67-496B-8E87-E561075AD55C}",
        "{E929F9F4-4A8F-4326-A1B4-22849713DDAB}",
        "{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}",
        "{AF606853-7671-496A-8E4F-DF71F8EC918B}",
    ),
    "Dark Style 2": (
        "{5202B0CA-FC54-4496-8BCA-5EF66A818D29}",
        "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}",
        "{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}",
        "{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}",
    ),
}
"""The identifier of every built-in table style, family by family: the plain
style first, then its accents in order. Dark Style 2 pairs its accents (1/2,
3/4, 5/6). The Themed Style families' plain styles are the two PowerPoint
calls "No Style". These are the identifiers PowerPoint and LibreOffice
render a built-in style from, with no definition of it in the file."""


TABLE_STYLE_PARTS = (
    "tblBg", "wholeTbl", "band1H", "band2H", "band1V", "band2V",
    "lastCol", "firstCol", "lastRow", "seCell", "swCell", "firstRow",
    "neCell", "nwCell",
)
"""The parts of a table a ``a:tblStyle`` can format, in schema order."""


PPT_TABLE_STYLE_FAMILY_PARTS: dict[str, dict[str, str]] = {
    "Themed Style 1": {"tblBg": "ref2 {slot}", "wholeTbl": "none", "band1H": "{slot} alpha 40000", "band1V": "{slot} alpha 40000", "lastCol": "|b", "firstCol": "|b", "lastRow": "none|b", "firstRow": "{slot}|b"},
    "Themed Style 2": {"tblBg": "ref3 {slot}", "wholeTbl": "none", "band1H": "lt1 alpha 20000", "band1V": "lt1 alpha 20000", "lastCol": "|b", "firstCol": "|b", "lastRow": "none|b", "firstRow": "none|b"},
    "Light Style 1": {"wholeTbl": "none", "band1H": "{slot} alpha 20000", "band1V": "{slot} alpha 20000", "lastCol": "|b", "firstCol": "|b", "lastRow": "none|b", "firstRow": "none|b"},
    "Light Style 2": {"wholeTbl": "none", "lastCol": "|b", "firstCol": "|b", "lastRow": "|b", "firstRow": "ref1 {slot}|b"},
    "Light Style 3": {"wholeTbl": "none", "band1H": "{slot} alpha 20000", "band1V": "{slot} alpha 20000", "lastCol": "|b", "firstCol": "|b", "lastRow": "none|b", "firstRow": "none|b"},
    "Medium Style 1": {"wholeTbl": "lt1", "band1H": "{slot} tint 20000", "band1V": "{slot} tint 20000", "lastCol": "|b", "firstCol": "|b", "lastRow": "lt1|b", "firstRow": "{slot}|b"},
    "Medium Style 2": {"wholeTbl": "{slot} tint 20000", "band1H": "{slot} tint 40000", "band1V": "{slot} tint 40000", "lastCol": "{slot}|b", "firstCol": "{slot}|b", "lastRow": "{slot}|b", "firstRow": "{slot}|b"},
    "Medium Style 3": {"wholeTbl": "lt1", "band1H": "dk1 tint 20000", "band1V": "dk1 tint 20000", "lastCol": "{slot}|b", "firstCol": "{slot}|b", "lastRow": "lt1|b", "seCell": "|b", "swCell": "|b", "firstRow": "{slot}|b"},
    "Medium Style 4": {"wholeTbl": "{slot} tint 20000", "band1H": "{slot} tint 40000", "band1V": "{slot} tint 40000", "lastCol": "|b", "firstCol": "|b", "lastRow": "{slot} tint 20000|b", "firstRow": "{slot} tint 20000|b"},
    "Dark Style 1": {"wholeTbl": "{slot}", "band1H": "{slot} shade 60000", "band1V": "{slot} shade 60000", "lastCol": "{slot} shade 60000|b", "firstCol": "{slot} shade 60000|b", "lastRow": "{slot} shade 40000|b", "firstRow": "dk1|b"},
    "Dark Style 2": {"wholeTbl": "{slot} tint 20000", "band1H": "{slot} tint 40000", "band1V": "{slot} tint 40000", "lastCol": "|b", "firstCol": "|b", "lastRow": "dk1 tint 20000|b", "firstRow": "{pair}|b"},
}
"""The fills and the bold text of each built-in table style family's accent
styles, part by part, as ECMA-376's ``presetTableStyles.xml`` defines them
and PowerPoint writes them into ``ppt/tableStyles.xml`` when a deck uses one.
``{slot}`` is the style's accent and ``{pair}`` the second accent of a Dark
Style 2 pair. Each value is the part's fill, then ``|b`` when the part sets
its text bold: "" states no fill, ``none`` is ``a:noFill``, ``refN c`` a
``a:fillRef`` to the theme's Nth fill style in colour ``c``, and ``c [mod
amount]`` a solid fill of scheme colour ``c`` with one colour modifier. The
borders and text colours are in :data:`PPT_TABLE_STYLE_FAMILY_BORDERS` and
:data:`PPT_TABLE_STYLE_FAMILY_TEXT`."""

PPT_TABLE_STYLE_PLAIN_SLOTS = {
    "Light Style 1": "tx1",
    "Light Style 2": "tx1",
    "Light Style 3": "tx1",
    "Medium Style 1": "dk1",
    "Medium Style 2": "dk1",
    "Medium Style 3": "dk1",
    "Medium Style 4": "dk1",
    "Dark Style 2": "dk1",
}
"""The colour a family's plain style draws its accent parts in, for the
families whose plain style is their accent pattern in a text or dark colour."""

PPT_TABLE_STYLE_PLAIN_PARTS: dict[str, dict[str, str]] = {
    "Themed Style 1": {"wholeTbl": "none"},
    "Themed Style 2": {"wholeTbl": "none"},
    "Dark Style 1": {"wholeTbl": "dk1 tint 20000", "band1H": "dk1 tint 40000", "band1V": "dk1 tint 40000", "lastCol": "dk1 tint 60000|b", "firstCol": "dk1 tint 60000|b", "lastRow": "dk1 tint 60000|b", "firstRow": "dk1|b"},
}
"""The plain styles that do not follow their family's accent pattern: the two
"No Style" styles, which fill nothing and set nothing bold, and Dark Style 1,
whose plain style tints black where its accent styles shade the accent."""

PPT_TABLE_STYLE_FAMILY_BORDERS: dict[str, dict[str, dict[str, str]]] = {
    "Themed Style 1": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom", "insideH", "insideV"), "{slot}"),
        "firstRow": {"left": "{slot}", "right": "{slot}", "top": "{slot}", "bottom": "lt1"},
        "lastRow": dict.fromkeys(("left", "right", "top", "bottom"), "{slot}"),
        "firstCol": dict.fromkeys(("left", "right", "top", "bottom", "insideH"), "{slot}"),
        "lastCol": dict.fromkeys(("left", "right", "top", "bottom", "insideH"), "{slot}"),
    },
    "Themed Style 2": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom"), "{slot} tint 50000"),
        "firstRow": {"bottom": "lt1"},
        "lastRow": {"top": "lt1"},
        "firstCol": {"right": "lt1"},
        "lastCol": {"left": "lt1"},
    },
    "Light Style 1": {
        "wholeTbl": {"top": "{slot}", "bottom": "{slot}"},
        "firstRow": {"bottom": "{slot}"},
        "lastRow": {"top": "{slot}"},
    },
    "Light Style 2": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom"), "{slot}"),
        "lastRow": {"top": "{slot}"},
        "band1H": {"top": "{slot}", "bottom": "{slot}"},
        "band1V": {"left": "{slot}", "right": "{slot}"},
        "band2V": {"left": "{slot}", "right": "{slot}"},
    },
    "Light Style 3": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom", "insideH", "insideV"), "{slot}"),
        "firstRow": {"bottom": "{slot}"},
        "lastRow": {"top": "{slot}"},
    },
    "Medium Style 1": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom", "insideH"), "{slot}"),
        "lastRow": {"top": "{slot}"},
    },
    "Medium Style 2": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom", "insideH", "insideV"), "lt1"),
        "firstRow": {"bottom": "lt1"},
        "lastRow": {"top": "lt1"},
    },
    "Medium Style 3": {
        "wholeTbl": {"top": "dk1", "bottom": "dk1"},
        "firstRow": {"bottom": "dk1"},
        "lastRow": {"top": "dk1"},
    },
    "Medium Style 4": {
        "wholeTbl": dict.fromkeys(("left", "right", "top", "bottom", "insideH", "insideV"), "{slot}"),
    },
    "Dark Style 1": {
        "firstRow": {"bottom": "lt1"},
        "firstCol": {"right": "lt1"},
        "lastCol": {"left": "lt1"},
        "lastRow": {"top": "lt1"},
    },
    "Dark Style 2": {"lastRow": {"top": "dk1"}},
}
"""The lines each built-in table style family draws, part by part and edge by
edge (``a:tcBdr``'s ``left`` to ``insideV``), as LibreOffice draws a built-in
style the file names only by its identifier. Each value is a colour, spelled
as in :data:`PPT_TABLE_STYLE_FAMILY_PARTS`; an edge not listed draws no line.
The whole table's lines and the header row's bottom line are 1 pt, and the
rest state no width. A family's plain style draws its accent lines in
:data:`PPT_TABLE_STYLE_PLAIN_SLOTS`' colour, except as
:data:`PPT_TABLE_STYLE_PLAIN_BORDERS` says."""

PPT_TABLE_STYLE_PLAIN_BORDERS: dict[str, dict[str, dict[str, str]]] = {
    "Themed Style 1": {},
    "Themed Style 2": {
        "wholeTbl": {
            **dict.fromkeys(("left", "right", "top", "bottom"), "tx1 tint 50000"),
            "insideH": "tx1",
            "insideV": "tx1",
        },
    },
    "Dark Style 1": PPT_TABLE_STYLE_FAMILY_BORDERS["Dark Style 1"],
}
"""The plain styles whose lines do not follow their family's accent pattern:
"No Style, No Grid" draws none, "No Style, Table Grid" draws every line in
the text colour, and plain Dark Style 1 draws the accent styles' lines."""

PPT_TABLE_STYLE_FAMILY_TEXT: dict[str, dict[str, str]] = {
    "Themed Style 1": {"wholeTbl": "dk1", "firstRow": "lt1"},
    "Themed Style 2": {"wholeTbl": "lt1", "firstRow": "lt1"},
    "Light Style 1": {"wholeTbl": "tx1", "firstRow": "tx1", "lastCol": "tx1"},
    "Light Style 2": {"wholeTbl": "tx1", "firstRow": "bg1"},
    "Light Style 3": {"wholeTbl": "tx1", "firstRow": "{slot}"},
    "Medium Style 1": {"wholeTbl": "dk1", "firstRow": "lt1"},
    "Medium Style 2": {"wholeTbl": "dk1", "firstRow": "lt1", "lastRow": "lt1", "firstCol": "lt1", "lastCol": "lt1"},
    "Medium Style 3": {"wholeTbl": "dk1", "firstRow": "lt1", "firstCol": "lt1", "lastCol": "lt1"},
    "Medium Style 4": {"wholeTbl": "dk1", "firstRow": "{slot}"},
    "Dark Style 2": {"wholeTbl": "dk1", "firstRow": "lt1"},
}
"""The text colour each built-in table style family sets, part by part, as
LibreOffice draws it; a family's plain style sets the same, in
:data:`PPT_TABLE_STYLE_PLAIN_SLOTS`' colour where ``{slot}`` stands.
"No Style" sets its text in ``tx1`` (:data:`PPT_TABLE_STYLE_PLAIN_TEXT`).
Dark Style 1 is left out: LibreOffice sets its text dark on the dark fill
ECMA-376 sets light text on, so what it shows is not settled and the scorer
does not claim to know it."""

PPT_TABLE_STYLE_PLAIN_TEXT: dict[str, dict[str, str]] = {
    "Themed Style 1": {"wholeTbl": "tx1"},
    "Themed Style 2": {"wholeTbl": "tx1"},
}

PPT_TABLE_STYLE_BORDER_EDGES = ("left", "right", "top", "bottom", "insideH", "insideV", "tl2br", "tr2bl")
"""The edges an ``a:tcBdr`` can draw, in schema order."""

PPT_UNREAD_TABLE_STYLE_IDS = frozenset(BUILT_IN_TABLE_STYLE_IDS["Dark Style 2"][2:])
"""Dark Style 2 - Accent 3/Accent 4 and Accent 5/Accent 6. ECMA-376 fills
their whole table with a tint of black where the rest of the family tints the
accent, and LibreOffice tints the accent, so what they show is not settled and
the scorer does not claim to know it."""


def table_style_color_markup(spec: str) -> str:
    """The DrawingML scheme colour one colour spelling (``accent1 tint 20000``) stands for."""
    words = spec.split()
    modifier = f'<a:{words[1]} val="{words[2]}"/>' if len(words) == 3 else ""
    return f'<a:schemeClr val="{words[0]}">{modifier}</a:schemeClr>'


def table_style_fill_markup(spec: str) -> str:
    """The DrawingML fill one entry of :data:`PPT_TABLE_STYLE_FAMILY_PARTS` stands for."""
    words = spec.split()
    if not words:
        return ""
    if words == ["none"]:
        return "<a:fill><a:noFill/></a:fill>"
    if words[0].startswith("ref"):
        return f'<a:fillRef idx="{words[0][3:]}"><a:schemeClr val="{words[1]}"/></a:fillRef>'
    return f"<a:fill><a:solidFill>{table_style_color_markup(spec)}</a:solidFill></a:fill>"


def table_style_markup(
    style_id: str,
    parts: Mapping[str, str],
    borders: Mapping[str, Mapping[str, str]] | None = None,
    text: Mapping[str, str] | None = None,
) -> ET.Element:
    """A ``a:tblStyle`` holding the fills, lines, text colour and bold text of some table style parts."""
    borders, text = borders or {}, text or {}
    body = ""
    for part in ("tblBg", *TABLE_STYLE_PARTS):
        if part not in parts and part not in borders and part not in text:
            continue
        fill, _, flags = parts.get(part, "").partition("|")
        if part == "tblBg":
            body += f"<a:tblBg>{table_style_fill_markup(fill)}</a:tblBg>"
            continue
        bold = ' b="on"' if "b" in flags else ""
        color = table_style_color_markup(text[part]) if part in text else ""
        text_style = f"<a:tcTxStyle{bold}>{color}</a:tcTxStyle>" if bold or color else ""
        lines = "".join(
            f'<a:{edge}><a:ln{width}><a:solidFill>{table_style_color_markup(spec)}</a:solidFill></a:ln></a:{edge}>'
            for edge in PPT_TABLE_STYLE_BORDER_EDGES
            if (spec := borders.get(part, {}).get(edge))
            for width in (
                ' w="12700"' if part == "wholeTbl" or (part, edge) == ("firstRow", "bottom") else "",
            )
        )
        cell_border = f"<a:tcBdr>{lines}</a:tcBdr>" if lines else ""
        body += (
            f"<a:{part}>{text_style}<a:tcStyle>{cell_border}{table_style_fill_markup(fill)}</a:tcStyle></a:{part}>"
        )
    return ET.fromstring(f'<a:tblStyle xmlns:a="{DRAWINGML_NS}" styleId="{style_id}">{body}</a:tblStyle>')


def substituted(
    parts: Mapping[str, object], slot: str, pair: str
) -> dict:
    """A family's parts with ``{slot}`` and ``{pair}`` standing for one style's colours."""
    def fill_in(value: object) -> object:
        if isinstance(value, str):
            return value.replace("{slot}", slot).replace("{pair}", pair)
        return {key: fill_in(entry) for key, entry in value.items()}

    return {part: fill_in(value) for part, value in parts.items()}


def built_in_table_style(style_id: str) -> ET.Element | None:
    """The definition of a built-in table style the scorer can draw without the file's.

    PowerPoint and LibreOffice draw a built-in style from its identifier alone
    (python-pptx writes no definition of the style it gives a new table), so
    the fills, bold text, lines and text colours of every built-in family are
    known here (:data:`PPT_TABLE_STYLE_FAMILY_PARTS`,
    :data:`PPT_TABLE_STYLE_FAMILY_BORDERS`,
    :data:`PPT_TABLE_STYLE_FAMILY_TEXT`): the Themed, Light, Medium and Dark
    styles, plain and with each accent. The two Dark Style 2 pairs in
    :data:`PPT_UNREAD_TABLE_STYLE_IDS` are not, and nor is any identifier
    that is not built in; those have to be defined in the file.
    """
    if style_id in PPT_UNREAD_TABLE_STYLE_IDS:
        return None
    for family, identifiers in BUILT_IN_TABLE_STYLE_IDS.items():
        if style_id not in identifiers:
            continue
        position = identifiers.index(style_id)
        paired = len(identifiers) == 4
        if position == 0:
            slot = pair = PPT_TABLE_STYLE_PLAIN_SLOTS.get(family, "")
        elif paired:
            slot, pair = f"accent{2 * position - 1}", f"accent{2 * position}"
        else:
            slot = pair = f"accent{position}"
        plain = position == 0
        parts = (
            PPT_TABLE_STYLE_PLAIN_PARTS[family]
            if plain and family in PPT_TABLE_STYLE_PLAIN_PARTS
            else PPT_TABLE_STYLE_FAMILY_PARTS[family]
        )
        borders = (
            PPT_TABLE_STYLE_PLAIN_BORDERS[family]
            if plain and family in PPT_TABLE_STYLE_PLAIN_BORDERS
            else PPT_TABLE_STYLE_FAMILY_BORDERS[family]
        )
        text = (
            PPT_TABLE_STYLE_PLAIN_TEXT[family]
            if plain and family in PPT_TABLE_STYLE_PLAIN_TEXT
            else PPT_TABLE_STYLE_FAMILY_TEXT.get(family, {})
        )
        return table_style_markup(
            style_id,
            substituted(parts, slot, pair),
            substituted(borders, slot, pair),
            substituted(text, slot, pair),
        )
    return None


def table_style_id(table: ET.Element) -> str:
    """The identifier of the style a table names, upper-cased, or "" when it names none."""
    return text_of_xml(
        first_child(first_child(table, "tblPr", ns=DRAWINGML_NS), "tableStyleId", ns=DRAWINGML_NS)
    ).strip().upper()


def table_style_text_known(table: ET.Element) -> bool:
    """Whether the scorer knows the text colours a table's built-in style sets.

    Every style defined in the file is read from its definition; of the
    built-in ones, Dark Style 1 is not known (:data:`PPT_TABLE_STYLE_FAMILY_TEXT`).
    """
    return table_style_id(table) not in BUILT_IN_TABLE_STYLE_IDS["Dark Style 1"]


def table_style_definition(
    doc: OpenXmlPackage, table: ET.Element
) -> tuple[ET.Element | None, bool]:
    """The table style a table is drawn with, and whether the scorer could read it.

    A table naming no style is drawn with none. A built-in style the scorer
    knows (:func:`built_in_table_style`) is drawn from its identifier, as
    PowerPoint draws it; any other style is the entry of that identifier in
    the table style part the presentation relates, which is where PowerPoint
    writes every style a deck uses. A style defined nowhere cannot be read,
    and neither can a built-in style whose identifier the part defines as an
    empty entry: LibreOffice draws the entry, so no style at all, where
    PowerPoint draws the style it knows by the identifier.
    """
    style_id = table_style_id(table)
    if not style_id:
        return None, True
    entry = file_table_style(doc, style_id)
    built_in = built_in_table_style(style_id)
    if built_in is not None:
        if entry is not None and not any(local_name(part.tag) in TABLE_STYLE_PARTS for part in entry):
            return None, False
        return built_in, True
    return entry, entry is not None


def file_table_style(doc: OpenXmlPackage, style_id: str) -> ET.Element | None:
    """The definition of a table style the presentation's table style part holds, by identifier."""
    path = ppt_related_part_path(doc, "ppt/presentation.xml", "tableStyles")
    root = doc.xml(path) if path else None
    entries = (
        root
        if root is not None and local_name(root.tag) == "tblStyleLst"
        else first_child(root, "tblStyleLst", ns=DRAWINGML_NS)
    )
    return next(
        (
            entry
            for entry in child_elements(entries, "tblStyle", ns=DRAWINGML_NS)
            if unqualified_attr(entry, "styleId", "").upper() == style_id.upper()
        ),
        None,
    )


def table_style_parts(table: ET.Element, row: int, column: int) -> list[str]:
    """The parts of a table style that format one grid position, weakest first.

    The whole table, then the column bands and the row bands the table turns
    on, then the edge columns, the total and header rows, and last the corner
    cells, each overriding what came before. Bands count the body alone: the
    first row under a header row is the first band, and a header or total
    row, or a first or last column the table turns on, is in no band.
    """
    properties = first_child(table, "tblPr", ns=DRAWINGML_NS)
    rows = len(table_rows(table))
    columns = len(table_grid_widths(table))
    on = {name: stated_flag(properties, attribute) for name, attribute in TABLE_OPTIONS.items()}
    parts = ["wholeTbl"]
    if on["banded_columns"] and not (on["last_column"] and column == columns):
        body = column - 1 - (1 if on["first_column"] else 0)
        if body >= 0:
            parts.append("band1V" if body % 2 == 0 else "band2V")
    if on["banded_rows"] and not (on["total_row"] and row == rows):
        body = row - 1 - (1 if on["header_row"] else 0)
        if body >= 0:
            parts.append("band1H" if body % 2 == 0 else "band2H")
    edges = (
        ("lastCol", on["last_column"] and column == columns),
        ("firstCol", on["first_column"] and column == 1),
        ("lastRow", on["total_row"] and row == rows),
        ("firstRow", on["header_row"] and row == 1),
    )
    parts.extend(name for name, applies in edges if applies)
    top, bottom = row == 1 and on["header_row"], row == rows and on["total_row"]
    left, right = column == 1 and on["first_column"], column == columns and on["last_column"]
    corners = (
        ("seCell", bottom and right),
        ("swCell", bottom and left),
        ("neCell", top and right),
        ("nwCell", top and left),
    )
    parts.extend(name for name, applies in corners if applies)
    return parts


class DrawnCell(NamedTuple):
    """One table cell a rule addresses, where it sits, and the table drawing it."""

    slide: int
    table: ET.Element
    row: int
    column: int
    cell: ET.Element


def addressed_drawn_cells(doc: OpenXmlPackage, rule: RuleDefinition) -> list[DrawnCell]:
    """The cells drawn at the positions a rule addresses, each once, with where each starts.

    A merged cell is drawn from the grid position it starts at, which is also
    the position its table style formats it as.
    """
    row = addressed_index(rule, "row")
    column = addressed_index(rule, "column")
    found: list[DrawnCell] = []
    for index, table in slide_tables(doc, rule):
        seen: list[ET.Element] = []
        for row_number, column_number, cell in table_cells(table):
            if merge_flag(cell, "hMerge") or merge_flag(cell, "vMerge"):
                continue
            rows = xsd_int_value(unqualified_attr(cell, "rowSpan", "")) or 1
            columns = xsd_int_value(unqualified_attr(cell, "gridSpan", "")) or 1
            covers = any(
                index_matches(row_number + down, row) and index_matches(column_number + across, column)
                for down in range(max(rows, 1))
                for across in range(max(columns, 1))
            )
            if covers and not any(cell is other for other in seen):
                seen.append(cell)
                found.append(DrawnCell(index, table, row_number, column_number, cell))
    return found


def table_cells_addressed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slides draw a table with a cell at the row and column a rule
    names, and the scorer can read the fill each of those cells shows: the cells whose
    fill the rule sets.

    A cell whose fill comes from a table style the scorer cannot read
    (:func:`cell_paint` answers None) may already show the fill asked for, and a
    correct edit of it could never be told from none, so it is no task.
    """
    cells = addressed_drawn_cells(doc, rule)
    return bool(cells) and all(cell_paint(doc, entry) is not None for entry in cells)


PPT_TABLE_FILL_KINDS = {
    "solid": "solidFill",
    "gradient": "gradFill",
    "pattern": "pattFill",
    "picture": "blipFill",
    "none": "noFill",
}
"""The fills a table cell can be asked to show, as DrawingML writes each."""

PPT_CELL_FILL_ELEMENTS = frozenset(("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"))


def own_fill(holder: ET.Element | None) -> ET.Element | None:
    """The fill an element states among its own children, if it states one."""
    return next(
        (child for child in child_elements(holder) if local_name(child.tag) in PPT_CELL_FILL_ELEMENTS),
        None,
    )


def style_fill(
    doc: OpenXmlPackage, master_path: str, holder: ET.Element | None
) -> tuple[ET.Element | None, ET.Element | None] | None:
    """The fill one table style part paints, and what ``phClr`` stands for in it.

    A part states its fill as ``a:fill`` or as ``a:fillRef`` into the theme's
    fill styles, coloured by the reference's own colour; None is a part that
    states neither and so leaves the fill to the parts beneath it.
    """
    fill = first_child(holder, "fill", ns=DRAWINGML_NS)
    if fill is not None:
        return own_fill(fill), None
    reference = first_child(holder, "fillRef", ns=DRAWINGML_NS)
    if reference is None:
        return None
    index = xsd_int_value(unqualified_attr(reference, "idx", ""))
    styles = first_descendant(ppt_master_theme_root(doc, master_path), "fillStyleLst")
    entries = child_elements(styles)
    placeholder = next(iter(child_elements(reference)), None)
    if index is None or index < 1 or index > len(entries):
        return ET.Element(f"{{{DRAWINGML_NS}}}noFill"), placeholder
    return entries[index - 1], placeholder


def cell_paint(
    doc: OpenXmlPackage, entry: DrawnCell
) -> tuple[ET.Element | None, ET.Element | None] | None:
    """The fill a table cell shows, and what ``phClr`` stands for in it.

    The cell's own ``a:tcPr`` fill decides; a cell stating none shows the
    fill its table style gives its position (:func:`table_style_parts`).
    Where neither paints, the cell shows the table's background: the fill
    ``a:tblPr`` states, or else the style's ``a:tblBg``. A painted fill that
    is none of those answers ``a:noFill``. A fill whose every colour is fully
    transparent (``a:alpha`` 0) paints nothing either (:func:`fill_paints`).
    None means the style the cell's fill comes from is one the scorer cannot
    read.
    """
    master_path = ppt_slide_master_path(doc, entry.slide)
    fill = own_fill(first_child(entry.cell, "tcPr", ns=DRAWINGML_NS))
    placeholder = None
    style, known = table_style_definition(doc, entry.table)
    if fill is None:
        if not known:
            return None
        for part in table_style_parts(entry.table, entry.row, entry.column):
            stated = style_fill(
                doc, master_path, first_child(first_child(style, part, ns=DRAWINGML_NS), "tcStyle", ns=DRAWINGML_NS)
            )
            if stated is not None:
                fill, placeholder = stated
    if fill_paints(fill, placeholder):
        return fill, placeholder
    background = own_fill(first_child(entry.table, "tblPr", ns=DRAWINGML_NS))
    if background is not None and local_name(background.tag) != "grpFill":
        if fill_paints(background, None):
            return background, None
        return ET.Element(f"{{{DRAWINGML_NS}}}noFill"), None
    if not known:
        return None
    stated = style_fill(doc, master_path, first_child(style, "tblBg", ns=DRAWINGML_NS))
    if stated is not None and fill_paints(*stated):
        return stated
    return ET.Element(f"{{{DRAWINGML_NS}}}noFill"), None


def check_ppt_table_cell_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the fill a table cell shows behind its text.

    What a cell shows is its own fill, or the one its table style gives its
    row and column, or the table's background (:func:`cell_paint`), so a
    header cell a Medium Style 2 table paints accent 1 answers "accent 1"
    whether the colour is written on the cell or left to the style.
    ``expected_color`` is a colour the fill paints with: the one colour of a
    solid fill, a stop of a gradient, either colour of a pattern, painted
    fully opaque. A colour with an ``a:alpha`` below 100% shows blended with
    what lies behind it, so it is not itself: a solid one answers to its
    blend with the table's background when that is one opaque colour
    (:func:`cell_shown_rgb`), and to no colour over anything else -- a Light
    Style band of accent 1 at 20% over the slide is a pale tint the scorer
    cannot name (:func:`opaque_fill_colors`). Every addressed cell has to
    show the fill asked for, and ``none`` asks that nothing is painted there
    at all.
    """
    kind = stated_choice(rule.params.get("fill_kind"), tuple(PPT_TABLE_FILL_KINDS), "solid")
    expected = str(rule.params.get("expected_color") or "")
    if not kind or (expected and kind in ("picture", "none")):
        return False
    cells = addressed_drawn_cells(doc, rule)

    def shows(entry: DrawnCell) -> bool:
        paint = cell_paint(doc, entry)
        if paint is None or paint[0] is None or local_name(paint[0].tag) != PPT_TABLE_FILL_KINDS[kind]:
            return False
        if not expected:
            return True
        fill, placeholder = paint
        master_path = ppt_slide_master_path(doc, entry.slide)
        color_map = ppt_slide_color_map(doc, entry.slide)
        opaque = opaque_fill_colors(fill, placeholder)
        if local_name(fill.tag) == "solidFill" and not opaque:
            blended = cell_shown_rgb(doc, entry, paint)
            return blended is not None and ppt_colors_answer(
                ["{:02X}{:02X}{:02X}".format(*blended)], expected, doc, master_path, color_map=color_map
            )
        return any(
            ppt_colors_answer(
                ppt_paint_color_values(doc, master_path, color, placeholder, color_map=color_map),
                expected,
                doc,
                master_path,
                color_map=color_map,
            )
            for color in opaque
        )

    return bool(cells) and all(shows(entry) for entry in cells)


PPT_TABLE_TEXT_STYLES = {"bold": "b", "italic": "i", "underline": "u"}
"""The run attribute each emphasis a table cell's text can be asked about is written as."""

PPT_TABLE_STYLE_EMPHASIS_PARTS = frozenset(("firstRow", "lastRow", "firstCol", "lastCol"))
"""The table style parts a built-in style sets bold text in; its bands and its
whole table leave the weight alone."""

LIBREOFFICE_BUILT_IN_BOLD_PARTS = {"Light Style 1": frozenset(("firstRow", "firstCol", "lastCol"))}
"""The parts whose text LibreOffice draws bold in a built-in table style the
file names only by its identifier: the header row and the edge columns of
Light Style 1, plain and with each accent, and nothing in any other family.
PowerPoint draws the bold :data:`PPT_TABLE_STYLE_FAMILY_PARTS` sets, every
family's header, total row and edge columns."""


def style_text_switch(
    doc: OpenXmlPackage, entry: DrawnCell, attribute: str
) -> str | None:
    """Whether a cell's table style turns bold or italic ``on`` or ``off`` for its text.

    ``a:tcTxStyle@b`` and ``@i`` say ``on``, ``off`` or ``def``, and the last
    part stating one of the first two wins (:func:`table_style_parts`); ""
    is a style that leaves it to the text styles. A style the scorer cannot
    read still leaves the body of the table alone, so only a cell in one of
    its emphasis parts has no answer, which is None.

    A built-in style the file names only by its identifier, with no
    definition in the table style part -- python-pptx's default Medium Style
    2 among them -- sets its header, total and edge text bold in PowerPoint,
    but LibreOffice draws only what :data:`LIBREOFFICE_BUILT_IN_BOLD_PARTS`
    lists bold and writes ``b="0"`` on the rest when it saves. Where the two
    applications draw the text differently there is no answer either, which
    is None. The same style defined in the file, as PowerPoint writes every
    style a deck uses, is drawn bold by both.
    """
    style, known = table_style_definition(doc, entry.table)
    parts = table_style_parts(entry.table, entry.row, entry.column)
    if not known:
        return "" if PPT_TABLE_STYLE_EMPHASIS_PARTS.isdisjoint(parts) else None
    state = ""
    for part in parts:
        value = unqualified_attr(
            first_child(first_child(style, part, ns=DRAWINGML_NS), "tcTxStyle", ns=DRAWINGML_NS),
            attribute,
            "def",
        )
        if value in ("on", "off"):
            state = value
    style_id = table_style_id(entry.table)
    family = next((name for name, identifiers in BUILT_IN_TABLE_STYLE_IDS.items() if style_id in identifiers), "")
    if attribute == "b" and family and file_table_style(doc, style_id) is None:
        drawn = "" if LIBREOFFICE_BUILT_IN_BOLD_PARTS.get(family, frozenset()).isdisjoint(parts) else "on"
        return state if drawn == state else None
    return state


def cell_text_style_on(
    doc: OpenXmlPackage, entry: DrawnCell, run: CellRun, style: str
) -> bool | None:
    """Whether one run of a cell's text is set bold, italic or underlined, or None when unknown.

    The run's own ``a:rPr``, its paragraph's run defaults and its cell's list
    style decide (:func:`own_run_holders`); what they leave unstated comes
    from the table style (bold and italic only) and then from the master's
    ``p:otherStyle`` and the presentation's defaults (:func:`cell_run_holders`).
    An underline is any line but ``none``.
    """
    attribute = PPT_TABLE_TEXT_STYLES[style]
    stated = ppt_resolved_attr(own_run_holders(run), attribute)
    if stated is None and attribute != "u":
        from_style = style_text_switch(doc, entry, attribute)
        if from_style is None:
            return None
        if from_style:
            return from_style == "on"
    if stated is None:
        stated = ppt_resolved_attr(cell_run_holders(doc, run), attribute)
    if attribute == "u":
        return stated is not None and stated != "none"
    return stated is not None and stated.strip().lower() in ("1", "true", "on")


def check_ppt_table_cell_text_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the text of the addressed table cells is bold, italic or underlined.

    Every run showing text in every addressed cell has to answer: one bold
    cell of a row does not make the row bold, and one run left bold still
    shows. A header row a table style sets bold is bold until its runs state
    otherwise.
    """
    style = stated_choice(rule.params.get("style"), tuple(PPT_TABLE_TEXT_STYLES))
    expected = rule.boolean("expected_on", default=True)
    if not style or expected is None:
        return False
    states = [
        cell_text_style_on(doc, entry, run, style)
        for entry in addressed_drawn_cells(doc, rule)
        for run in addressed_runs(doc, rule)
        if run.cell is entry.cell
    ]
    return bool(states) and all(state is expected for state in states)


def table_text_addressed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed table cells show text, and the scorer can read whether their
    table style sets it bold or italic: the runs whose emphasis the rule sets.

    A header cell whose table style's emphasis has no answer
    (:func:`style_text_switch` answers None) -- a style the scorer cannot
    read, or a built-in one named only by its identifier whose bold
    PowerPoint draws and LibreOffice does not -- may already be bold, so a
    task about it could be met, or refused, by the style alone.
    """
    runs = addressed_runs(doc, rule)
    attribute = PPT_TABLE_TEXT_STYLES.get(str(rule.params.get("style") or ""), "")
    if not runs or attribute not in ("b", "i"):
        return bool(runs)
    return all(
        style_text_switch(doc, entry, attribute) is not None
        for entry in addressed_drawn_cells(doc, rule)
        if any(run.cell is entry.cell for run in runs)
    )


def frame_rectangle_cm(
    doc: OpenXmlPackage,
    slide: int,
    frame: ET.Element,
    parents: dict[ET.Element, ET.Element],
) -> tuple[float | None, float | None, float | None, float | None]:
    """Where a graphic frame is drawn on its slide: left, top, width and height in centimetres.

    A frame inside a group states its rectangle in the group's child
    coordinates, which the group maps onto the slide (:func:`ppt_drawn_rectangle`).
    """
    rectangle = ppt_drawn_rectangle(doc, slide, frame, parents)
    if rectangle is None:
        return None, None, None, None
    left, top, width, height = (value / EMU_PER_CENTIMETER for value in rectangle)
    return left, top, width, height


def extent_matches(actual: float | None, expected: float | None) -> bool:
    """Whether a measurement matches, when the rule states one to match."""
    if expected is None:
        return True
    return actual is not None and numbers_close(
        actual, expected, CENTIMETER_TOLERANCE
    )


def table_width_cm(table: ET.Element) -> float | None:
    """How wide a table's grid is drawn, in centimetres: the sum of its column widths.

    PowerPoint draws a table from its column widths and rewrites the frame's
    ``a:ext`` from them, so resizing only the frame, as setting
    python-pptx's ``graphic_frame.width`` does, leaves the table the width
    it was.
    """
    widths = table_grid_widths(table)
    if not widths or any(width is None for width in widths):
        return None
    return sum(width for width in widths if width is not None) / EMU_PER_CENTIMETER


TABLE_CELL_MARGINS = {"marL": 91440, "marR": 91440, "marT": 45720, "marB": 45720}
"""The space a table cell keeps between its edges and its text, in EMUs, when
its ``a:tcPr`` states none: a tenth of an inch at the sides and half that
above and below."""
LINE_HEIGHT_BOUNDS = (1.0, 1.6)
"""The least and the most a single-spaced line of text is tall, as a multiple
of its font size: a face's ascent and descent add up to about 1.0 for the
tightest Latin faces and to under 1.6 for the CJK faces LibreOffice
substitutes."""
CHARACTER_ADVANCE_BOUNDS = {True: (1.0, 1.0), False: (0.25, 1.0)}
"""The least and the most one character advances the text, as a multiple of
its font size, by whether it is a full-width (East Asian wide) character: a
Chinese character is one em wide, a Latin letter from a narrow ``i`` to a
wide ``W``."""


def cell_text_height_bounds(
    doc: OpenXmlPackage,
    slide: int,
    table: ET.Element,
    column: int,
    cell: ET.Element,
) -> tuple[float, float]:
    """The least and the most height, in EMUs, a cell needs to show its text.

    The text is laid out between the cell's top and bottom margins, one line
    per paragraph and more where it wraps: at least as many lines as its
    characters, at their narrowest, fill the width inside the margins, at
    most as many as at their widest, plus one for the words a wrap carries
    over. Each line is as tall as its font size times
    :data:`LINE_HEIGHT_BOUNDS`, scaled by the paragraph's line spacing, and
    the most counts the spacing before and after each paragraph too. A cell
    set in vertical text lays its lines out across the cell, so it needs
    nothing that can be bounded, and neither does one merged down over
    several rows, whose height they share.
    """
    properties = first_child(cell, "tcPr", ns=DRAWINGML_NS)
    if (
        unqualified_attr(properties, "vert", "horz") != "horz"
        or (xsd_int_value(unqualified_attr(cell, "rowSpan", "")) or 1) > 1
    ):
        return 0.0, math.inf

    def margin(name: str) -> int:
        stated = xsd_int_value(unqualified_attr(properties, name, ""))
        return TABLE_CELL_MARGINS[name] if stated is None or stated < 0 else stated

    span = max(xsd_int_value(unqualified_attr(cell, "gridSpan", "")) or 1, 1)
    widths = table_grid_widths(table)[column - 1 : column - 1 + span]
    inner = sum(width or 0 for width in widths) - margin("marL") - margin("marR")
    least = most = float(margin("marT") + margin("marB"))
    for paragraph in descendants(cell, "p"):
        runs = child_elements(paragraph, "r", ns=DRAWINGML_NS)
        holders = cell_paragraph_holders(doc, slide, cell, paragraph)
        sizes: list[float] = []
        advances = [0.0, 0.0]
        for run in runs or [ET.Element(f"{{{DRAWINGML_NS}}}r")]:
            chain = cell_run_holders(doc, CellRun(slide, cell, paragraph, run))
            if not runs:
                chain = [*child_elements(paragraph, "endParaRPr", ns=DRAWINGML_NS), *chain]
            size = (
                dml_text_font_size_value(ppt_resolved_attr(chain, "sz") or DEFAULT_TEXT_SIZE) or 1800
            ) / HUNDREDTHS_PER_POINT * EMU_PER_POINT
            sizes.append(size)
            for character in text_of_xml(run):
                bounds = CHARACTER_ADVANCE_BOUNDS[unicodedata.east_asian_width(character) in ("W", "F")]
                advances[0] += bounds[0] * size
                advances[1] += bounds[1] * size
        breaks = len(child_elements(paragraph, "br", ns=DRAWINGML_NS))
        fewest = max(breaks + 1, math.ceil(advances[0] / inner) if inner > 0 else 1)
        wrapped = math.ceil(advances[1] / inner) if inner > 0 else math.inf
        most_lines = breaks + max(wrapped, 1) + (1 if wrapped > 1 else 0)
        spacing = next(
            (found for holder in holders if (found := first_child(holder, "lnSpc", ns=DRAWINGML_NS)) is not None),
            None,
        )
        fixed = xsd_int_value(unqualified_attr(first_child(spacing, "spcPts", ns=DRAWINGML_NS), "val", ""))
        scale = xsd_int_value(unqualified_attr(first_child(spacing, "spcPct", ns=DRAWINGML_NS), "val", ""))
        if fixed is not None and fixed >= 0:
            lines = (fixed / HUNDREDTHS_PER_POINT * EMU_PER_POINT,) * 2
            least += fewest * lines[0]
            most += most_lines * lines[1]
        else:
            factor = scale / 100000 if scale is not None and scale > 0 else 1.0
            least += (max(sizes) + (fewest - 1) * min(sizes)) * LINE_HEIGHT_BOUNDS[0] * factor
            most += most_lines * max(sizes) * LINE_HEIGHT_BOUNDS[1] * factor
        for side in ("spcBef", "spcAft"):
            gap = next(
                (found for holder in holders if (found := first_child(holder, side, ns=DRAWINGML_NS)) is not None),
                None,
            )
            points = xsd_int_value(unqualified_attr(first_child(gap, "spcPts", ns=DRAWINGML_NS), "val", ""))
            share = xsd_int_value(unqualified_attr(first_child(gap, "spcPct", ns=DRAWINGML_NS), "val", ""))
            if points is not None and points > 0:
                most += points / HUNDREDTHS_PER_POINT * EMU_PER_POINT
            elif share is not None and share > 0:
                most += share / 100000 * max(sizes) * LINE_HEIGHT_BOUNDS[1]
    return least, most


def table_height_cm(doc: OpenXmlPackage, slide: int, frame: ET.Element, table: ET.Element) -> float | None:
    """How tall a table is drawn, in centimetres, or None when that cannot be told.

    A row's ``a:tr@h`` is the least it is drawn at: text too tall for it
    grows the row when the slide is laid out, and LibreOffice keeps the
    height the author set while it draws, and writes into the frame's
    ``a:ext``, the grown one. So where the text certainly outgrows the rows
    -- the least it needs (:func:`cell_text_height_bounds`) is more than
    their stated heights -- the frame's height is the table's when it is one
    the rows can be laid out at, no more than the most their text needs,
    and otherwise the height is one nothing in the file states. Where the
    text may fit the rows, PowerPoint and LibreOffice draw them at their
    stated heights, and a frame stating more was resized alone, as setting
    python-pptx's ``graphic_frame.height`` does: it is not the table's
    height, even one the text could have grown the rows to.
    """
    rows = table_rows(table)
    heights = [dml_positive_coordinate_value(unqualified_attr(row, "h", "")) for row in rows]
    if not heights or any(height is None for height in heights):
        return None
    least = most = 0.0
    for row, height in zip(rows, heights):
        needs = [
            cell_text_height_bounds(doc, slide, table, column, cell)
            for column, cell in enumerate(child_elements(row, "tc", ns=DRAWINGML_NS), start=1)
            if not (merge_flag(cell, "hMerge") or merge_flag(cell, "vMerge"))
        ]
        least += max([height or 0, *(need[0] for need in needs)])
        most += max([height or 0, *(need[1] for need in needs)])
    stated = sum(height or 0 for height in heights)
    extent = dml_positive_coordinate_value(
        unqualified_attr(
            first_child(first_child(frame, "xfrm", ns=PRESENTATIONML_NS), "ext", ns=DRAWINGML_NS), "cy", ""
        )
    )
    tolerance = CENTIMETER_TOLERANCE * EMU_PER_CENTIMETER
    if least <= stated + tolerance:
        return stated / EMU_PER_CENTIMETER
    if extent is not None and least - tolerance <= extent <= most + tolerance:
        return extent / EMU_PER_CENTIMETER
    return None


def check_ppt_table_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how large a table is drawn, in centimetres.

    Its width is its grid's (:func:`table_width_cm`) and its height the one
    its rows are laid out at (:func:`table_height_cm`).
    """
    width = rule.number("expected_width_cm")
    height = rule.number("expected_height_cm")
    if width is None and height is None:
        return False
    return any(
        extent_matches(table_width_cm(table), width)
        and (height is None or extent_matches(table_height_cm(doc, slide, frame, table), height))
        for slide, frame, _parents in table_frames(doc, rule)
        for table in descendants(frame, "tbl")
    )


def check_ppt_table_row_height(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a table has a row with the requested height in centimetres."""
    expected = rule.number("expected_height_cm")
    if expected is None:
        return False
    return any(
        (height := dml_positive_coordinate_value(unqualified_attr(row, "h", "")))
        is not None
        and numbers_close(
            height / EMU_PER_CENTIMETER,
            expected,
            CENTIMETER_TOLERANCE,
        )
        for _index, table in slide_tables(doc, rule)
        for row in table_rows(table)
    )


def check_ppt_table_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where a table sits on its slide, in centimetres from the corner."""
    left = rule.number("expected_left_cm")
    top = rule.number("expected_top_cm")
    if left is None and top is None:
        return False
    return any(
        extent_matches(actual_left, left) and extent_matches(actual_top, top)
        for slide, frame, parents in table_frames(doc, rule)
        for actual_left, actual_top, _width, _height in (frame_rectangle_cm(doc, slide, frame, parents),)
    )


def check_ppt_table_column_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how wide a table's columns are, in centimetres.

    ``column_index`` (one-based) asks about one column; without it every
    column has to be that wide.
    """
    expected = rule.number("expected_width_cm")
    column = rule.params.get("column_index")
    if expected is None or (column is not None and (type(column) is not int or column < 1)):
        return False
    for _index, table in slide_tables(doc, rule):
        widths = table_grid_widths(table)
        if column is not None:
            widths = widths[column - 1 : column] if column <= len(widths) else []
        if widths and all(
            width is not None
            and numbers_close(
                width / EMU_PER_CENTIMETER, expected, CENTIMETER_TOLERANCE
            )
            for width in widths
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------


def chart_frames(doc: OpenXmlPackage, rule: RuleDefinition) -> list[tuple[int, str]]:
    """The chart part each chart frame on the addressed slides draws, with its slide.

    A chart is on a slide while a ``p:graphicFrame`` there names its part by
    ``c:chart/@r:id``. A relationship no frame names - the one python-pptx
    leaves behind when a chart's frame is removed - draws nothing, so it is
    not a chart on the slide.
    """
    return [
        (index, path)
        for index in ppt_slide_indices(doc, rule.params.get("slide"))
        for frame in slide_frames(doc, index)[0]
        for path in frame_chart_paths(doc, index, frame)
    ]


def frame_chart_paths(doc: OpenXmlPackage, slide: int, frame: ET.Element) -> list[str]:
    """The chart parts one graphic frame of a slide names by ``c:chart/@r:id`` (:func:`chart_frames`)."""
    slide_path = doc.ppt_slide_path(slide)
    if not slide_path:
        return []
    relationships = doc.rels(slide_path)
    paths: list[str] = []
    for reference in frame.iter(f"{{{DRAWINGML_CHART_NS}}}chart"):
        relationship = relationships.get(ns_attr(reference, REL_NS, "id", ""), {})
        path = relationship.get("path", "")
        if (
            relationship.get("type", "") == relationship_uri("chart")
            and relationship.get("mode", "").lower() != "external"
            and path
            and doc.has(path)
        ):
            paths.append(path)
    return paths


def chart_paths(doc: OpenXmlPackage, rule: RuleDefinition) -> list[str]:
    """The chart parts the slides a rule addresses draw."""
    paths: list[str] = []
    for _index, path in chart_frames(doc, rule):
        if path not in paths:
            paths.append(path)
    return paths


def chart_master_path(doc: OpenXmlPackage, rule: RuleDefinition, path: str) -> str:
    """The master behind the slide that draws a chart, whose theme colours it."""
    slide = next((index for index, drawn in chart_frames(doc, rule) if drawn == path), None)
    return ppt_slide_master_path(doc, slide) if slide is not None else ""


def chart_color_map(doc: OpenXmlPackage, rule: RuleDefinition, path: str) -> ET.Element | None:
    """The colour map of the slide that draws a chart, which its scheme colours go through."""
    slide = next((index for index, drawn in chart_frames(doc, rule) if drawn == path), None)
    return ppt_slide_color_map(doc, slide) if slide is not None else None


FILTERED_SERIES = re.compile(r"filtered\w*Series")
"""The ``c15`` elements (``c15:filteredBarSeries`` and its siblings) in which a
plot's ``c:extLst`` keeps a series a chart filter hides: Office and
LibreOffice do not draw it."""


def shown_chart_root(root: ET.Element) -> ET.Element:
    """A copy of a chart part without the series its chart filters hide (:data:`FILTERED_SERIES`).

    Every chart rule reads a chart through this copy, so a hidden series'
    name, values, labels or format answers no rule.
    """
    shown = copy.deepcopy(root)
    for parent in list(shown.iter()):
        for child in list(parent):
            if FILTERED_SERIES.fullmatch(local_name(child.tag)):
                parent.remove(child)
    return shown


def chart_shown_parts(root: ET.Element) -> list[ET.Element]:
    """The elements holding the text a chart shows, in their XML reading order.

    They are the chart's ``c:title``, then, in plot-area order, the series
    each plot draws and each axis, which holds its title and display-units
    label. A series a chart filter hides is kept in its plot's
    ``c:extLst``, not among the plot's own ``c:ser``, and is left out.
    """
    chart = first_child(root, "chart", ns=DRAWINGML_CHART_NS)
    title = first_child(chart, "title", ns=DRAWINGML_CHART_NS)
    parts = [title] if title is not None else []
    for child in child_elements(first_child(chart, "plotArea", ns=DRAWINGML_CHART_NS)):
        if not child.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}"):
            continue
        name = local_name(child.tag)
        if name.endswith("Chart"):
            parts.extend(child_elements(child, "ser", ns=DRAWINGML_CHART_NS))
        elif name in ("catAx", "dateAx", "valAx", "serAx"):
            parts.append(child)
    return parts


def chart_text(root: ET.Element) -> str:
    """Every text a chart shows, joined in the order it states them (:func:`chart_shown_parts`).

    A chart's words are its title, its axis titles, and the series, category,
    and value labels it caches from the sheet behind it, a cached number
    read as the label it shows (:func:`cached_labels`).
    """
    date1904 = chart_date1904(root)
    return "".join(
        label.text for part in chart_shown_parts(root) for label in cached_labels(part, date1904)
    )


NUMBER_CACHES = ("numCache", "numLit")
"""The caches holding numbers, each stating the format code (``c:formatCode``)
its points are shown in."""


class CachedLabel(NamedTuple):
    """What a chart shows for one text or cached point: the text, "" when it
    cannot be told, and the number it shows, when it shows one."""

    text: str
    number: float | None


def chart_date1904(root: ET.Element) -> bool:
    """Whether a chart counts the dates it caches from 1904 (``c:date1904``), as a workbook may."""
    element = first_child(root, "date1904")
    return element is not None and stated_flag(element, "val", default=True)


def cached_labels(element: ET.Element, date1904: bool) -> Iterator[CachedLabel]:
    """The text under a chart element and the labels its caches show, in the order they are stated.

    A number cache's point shows its value in the format code the point or
    its cache states: a date or time format shows the date or time the
    serial stands for (:func:`cached_date_text`), so the ``45292`` python-pptx
    caches for 2024-01-01 under ``yyyy\\-mm\\-dd`` reads as ``2024-01-01``;
    any other format shows the number, which is read as a number and,
    when it is whole, written without a fraction, as ``General`` shows the
    ``2021.0`` python-pptx caches for a year given as a float.
    """
    name = local_name(element.tag)
    if name in NUMBER_CACHES:
        code = text_of_xml(first_child(element, "formatCode")).strip()
        for point in child_elements(element, "pt"):
            raw = text_of_xml(first_child(point, "v")).strip()
            value = finite_float_text(raw)
            point_code = unqualified_attr(point, "formatCode", "") or code
            if value is None:
                yield CachedLabel(raw, None)
            elif date_format_code(point_code):
                yield CachedLabel(cached_date_text(value, point_code, date1904) or "", None)
            else:
                yield CachedLabel(str(int(value)) if value.is_integer() else raw, value)
        return
    if name in ("t", "v"):
        yield CachedLabel(element.text or "", None)
        return
    for child in element:
        yield from cached_labels(child, date1904)


CACHED_DATE_PART = re.compile(
    r'"[^"]*"|\\.|\[[^\]]*\]|[_*].|AM/PM|A/P|y+|m+|d+|h+|s+|.', re.IGNORECASE | re.DOTALL
)
"""One part of a date format: a quoted literal, an escaped character, a
bracketed part, a padding or fill character, a half-day marker, a run of one
date or time letter, or any other character."""

DATE_LOCALE_BLOCK = re.compile(r"\[\$-(?:[0-9A-Fa-f]{1,4}|[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8})*)\]")
"""A bracketed language such as ``[$-804]`` or ``[$-zh-CN]``, which a
Gregorian date in Arabic numerals prints nothing for."""


def date_format_code(code: str) -> bool:
    """Whether a format code shows a number as a date or a time: its first section has a date or time field."""
    return any(
        part[0] in "yYmMdDhHsS" for part in CACHED_DATE_PART.findall(excel_number_format_sections(code)[0])
    )


def cached_date_text(serial: float, code: str, date1904: bool) -> str | None:
    """The text a serial number shows in a date or time format, or None when the scorer cannot tell.

    The serial counts days as a workbook does: from 1899-12-30, or from
    1899-12-31 below the 1900 leap day Excel and LibreOffice keep, which no
    date matches, or from 1904-01-01 in the 1904 date system; it is taken to
    the nearest second. The first section of the code is rendered: quoted
    and escaped text prints as itself and a language block (:data:`DATE_LOCALE_BLOCK`)
    as nothing; ``y`` and ``yy`` print two digits of the year and longer
    runs four; ``m`` and ``d`` print the month and the day, padded when
    doubled, ``h`` and ``s`` the hour and the second, and an ``m`` after an
    hour or before a second the minute; a half-day marker counts the hours
    to twelve. Month and weekday names, any other bracketed part, and
    padding are not rendered.
    """
    if serial < 0 or (not date1904 and 60 <= serial < 61):
        return None
    if date1904:
        start = dt.datetime(1904, 1, 1)
    else:
        start = dt.datetime(1899, 12, 31) if serial < 60 else dt.datetime(1899, 12, 30)
    try:
        moment = start + dt.timedelta(seconds=round(serial * 86400))
    except OverflowError:
        return None
    parts = CACHED_DATE_PART.findall(excel_number_format_sections(code)[0])
    fields = [index for index, part in enumerate(parts) if part[0] in "yYmMdDhHsS"]
    twelve_hour = any(part.upper() in ("AM/PM", "A/P") for part in parts)
    shown = []
    for index, part in enumerate(parts):
        kind = part[0].lower()
        if part.upper() in ("AM/PM", "A/P"):
            shown.append(part.split("/")[0 if moment.hour < 12 else 1])
        elif kind == '"' and len(part) > 1:
            shown.append(part[1:-1])
        elif kind == "\\":
            shown.append(part[1:])
        elif kind in "[_*" or (kind not in "ymdhs" and kind.isascii() and kind.isalpha()):
            # A language block prints nothing; any other bracket, padding, and
            # a letter such as the weekday's ``aaa`` are not rendered.
            if DATE_LOCALE_BLOCK.fullmatch(part) is None:
                return None
        elif kind not in "ymdhs":
            shown.append(part)
        elif kind == "y":
            shown.append(f"{moment.year:04d}" if len(part) > 2 else f"{moment.year % 100:02d}")
        elif len(part) > 2 and kind in "md":
            return None
        else:
            position = fields.index(index)
            before = parts[fields[position - 1]][0].lower() if position else ""
            after = parts[fields[position + 1]][0].lower() if position + 1 < len(fields) else ""
            number = {
                "m": moment.minute if before == "h" or after == "s" else moment.month,
                "d": moment.day,
                "h": (moment.hour % 12 or 12) if twelve_hour else moment.hour,
                "s": moment.second,
            }[kind]
            shown.append(f"{number:02d}" if len(part) >= 2 else str(number))
    return "".join(shown)


def selected_charts(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[tuple[str, ET.Element]]:
    """The chart parts a rule addresses, as their path and their shown root (:func:`shown_chart_root`);
    none where the charts answering it outgrow the seed's (:func:`charts_outgrow_seed`).

    ``chart`` narrows them to the charts showing that text (:func:`chart_answers`).
    """
    if charts_outgrow_seed(doc, rule):
        return []
    charts = []
    for path in chart_paths(doc, rule):
        root = doc.xml(path)
        if root is None:
            continue
        root = shown_chart_root(root)
        if chart_answers(rule, root):
            charts.append((path, root))
    return charts


def chart_answers(rule: RuleDefinition, root: ET.Element) -> bool:
    """Whether a chart's shown root shows the text ``chart`` names, or the rule names none.

    The text is compared as it is drawn (:func:`~..rules_common.drawn_key`):
    a title with a letter swapped for one drawn alike, or written in
    full-width forms, still shows the text, so the chart a task points at
    cannot be taken out of a rule about every chart that way.
    """
    wanted = drawn_key(rule.params.get("chart"))
    return not wanted or wanted in drawn_key(chart_text(root))


def charts_outgrow_seed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether more charts answer a rule on the slides it addresses than did on the seed's slides now there.

    A chart rule reads every chart answering it, and a rule asking what a
    chart says, or that it show something, is met by one chart that does: a
    copy the submission adds -- carrying the asked edit, behind the original
    or beside it -- would earn the reward while the chart the task means is
    left as it was. So where the seed's slides held a chart answering the
    rule (:func:`chart_answers`), one more there leaves which chart the task
    means unsettled, and the rule answers neither way
    (:func:`~..rules_common.objects_outgrow_seed`). A chart of the seed kept
    -- moved, restyled, its title edited so it no longer answers -- is still
    one of them, told by where it is drawn and what it shows; a chart the
    task adds to slides whose seed held none answering is read as it is. The
    seed's slides are those now at the addressed positions
    (:func:`~.text_slide.guarded_slide_indices`).
    """
    slide = rule.params.get("slide")

    def charts(package: OpenXmlPackage) -> list[SeenObject]:
        found: list[SeenObject] = []
        for index in guarded_slide_indices(package, doc, slide):
            frames, parents = slide_frames(package, index)
            for frame in frames:
                for path in frame_chart_paths(package, index, frame):
                    root = package.xml(path)
                    if root is None:
                        continue
                    shown = shown_chart_root(root)
                    found.append(
                        SeenObject(
                            int(chart_answers(rule, shown)),
                            "chart",
                            ppt_drawn_rectangle(package, index, frame, parents),
                            chart_text(shown),
                        )
                    )
        return found

    return objects_outgrow_seed(doc, charts, closest=False)


GROUPED_PLOTS = ("areaChart", "area3DChart", "barChart", "bar3DChart", "lineChart", "line3DChart")
"""The plots that group their series, stacked or side by side (``c:grouping``)."""


def every_chart(
    charts: list[tuple[str, ET.Element]],
    matches: Callable[[str, ET.Element], bool],
) -> bool:
    """Whether a rule addressing at least one chart finds each of them drawn as it asks.

    How a chart looks is asked of every chart the rule addresses, as the
    module states: a second chart drawn the asked way beside the one left
    unchanged does not meet it.
    """
    return bool(charts) and all(matches(path, root) for path, root in charts)


def charts_with_axis(
    charts: list[tuple[str, ET.Element]],
    axis: str,
) -> list[tuple[str, ET.Element]]:
    """The charts that have an axis of one kind: the ones a property of that axis belongs to."""
    return [(path, root) for path, root in charts if chart_axes(root, axis)]


def charts_with_axes(charts: list[tuple[str, ET.Element]]) -> list[tuple[str, ET.Element]]:
    """The charts that have an axis of any kind: the ones gridlines, drawn from an axis, belong to.

    A pie or a doughnut has no axis, so it has no gridlines to show or hide.
    """
    return [(path, root) for path, root in charts if any(chart_axes(root, axis) for axis in CHART_AXES)]


def chart_axes(root: ET.Element, axis: str) -> list[ET.Element]:
    """A chart's axes of one kind, in the order the part states them."""
    return [
        element
        for name in CHART_AXES.get(axis, ())
        for element in descendants(root, name)
    ]


def axis_deleted(axis: ET.Element) -> bool:
    """Whether a chart axis is hidden: by a ``c:delete`` whose ``val`` defaults to true.

    An axis stating no ``c:delete`` is shown, as LibreOffice reads one.
    """
    delete = first_child(axis, "delete")
    return delete is not None and stated_flag(delete, "val", default=True)


def cached_values(root: ET.Element, caches: tuple[str, ...]) -> list[str]:
    """The values a chart caches under one kind of reference, as the file writes them
    (:func:`cached_labels` reads the labels they show)."""
    return [
        text_of_xml(point)
        for cache in caches
        for reference in descendants(root, cache)
        for point in descendants(reference, "v")
    ]


def labels_deleted(labels: ET.Element) -> bool:
    """Whether a ``c:dLbls`` or ``c:dLbl`` deletes its labels: a ``c:delete`` whose ``val`` defaults to true."""
    delete = first_child(labels, "delete")
    return delete is not None and stated_flag(delete, "val", default=True)


def chart_switch(doc: OpenXmlPackage, holder: ET.Element | None, name: str) -> bool | None:
    """Whether a chart switch PowerPoint and LibreOffice read differently is on, or None when that cannot be told.

    These are ``c:smooth`` and the label contents such as ``c:showVal``. A
    switch stating its value is read as stated. One written without a
    ``val`` is on by the schema, as both read it, except in a presentation
    claiming Office 2007 (:func:`~..rules_common.office_2007_document`),
    where LibreOffice reads it off. One the file leaves out is off in a
    presentation claiming Office 2007 and cannot be told in any other -
    python-pptx writes version 14 - where LibreOffice shows it and
    PowerPoint does not.
    """
    switch = first_child(holder, name)
    office_2007 = office_2007_document(doc)
    if switch is None:
        return False if office_2007 else None
    value = norm_key(unqualified_attr(switch, "val", ""))
    if not value:
        return None if office_2007 else True
    return stated_flag(switch, "val")


def any_shown(verdicts: Iterable[bool | None]) -> bool | None:
    """Whether one of several things is shown: yes when one is, no when none can be, else None."""
    found = list(verdicts)
    if True in found:
        return True
    return None if None in found else False


def label_shown(doc: OpenXmlPackage, labels: ET.Element, content: str) -> bool | None:
    """Whether a series' data labels show one of their contents; None when that cannot be told.

    The ``c:dLbls`` flag shows it on every point, and a ``c:dLbl`` of one
    point that is not deleted shows it on that point. Each is read by
    :func:`chart_switch`; a point's label does not take a content it leaves
    out from the series' labels. A point's label stating its own text
    (:func:`custom_label`) shows that text in place of every content,
    whatever its flags say.
    """
    return any_shown(
        [
            False if custom_label(labels) else chart_switch(doc, labels, content),
            *(
                False if custom_label(point) else chart_switch(doc, point, content)
                for point in child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS)
                if not labels_deleted(point)
            ),
        ]
    )


def custom_label(label: ET.Element) -> bool:
    """Whether one point's data label (``c:dLbl``) shows text of its own: a ``c:tx``, which
    PowerPoint and LibreOffice draw in place of the value, category or series name the label's
    flags switch on, as python-pptx's ``point.data_label.text_frame`` writes it."""
    return local_name(label.tag) == "dLbl" and first_child(label, "tx", ns=DRAWINGML_CHART_NS) is not None


LABEL_CONTENT_PLOTS = {
    "showPercent": ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart"),
    "showBubbleSize": ("bubbleChart",),
}
"""The plots that draw a label content only some kinds of chart have.

A percentage is a slice's share of its whole, which only a pie, a doughnut
and a pie of pie have, and a bubble's size exists only on a bubble chart; a
label on any other plot switching either on writes nothing, and PowerPoint
does not offer the option there."""


def series_labels(root: ET.Element) -> list[tuple[str, ET.Element]]:
    """The data labels each series of a chart is drawn with, with the kind of plot it is in.

    A series stating a ``c:dLbls`` of its own is labelled by it alone, and
    otherwise by its plot's: the series' labels replace the plot's whole,
    ``c:delete`` included, so a plot switching values on labels nothing in a
    series whose own labels are off. A series whose labels are deleted, or
    that nothing labels, is left out.
    """
    found: list[tuple[str, ET.Element]] = []
    for name in CHART_PLOTS:
        for plot in descendants(root, name):
            plot_level = first_child(plot, "dLbls", ns=DRAWINGML_CHART_NS)
            for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS):
                labels = first_child(series, "dLbls", ns=DRAWINGML_CHART_NS)
                labels = labels if labels is not None else plot_level
                if labels is None or labels_deleted(labels):
                    continue
                found.append((name, labels))
    return found


def charts_drawing_content(
    charts: list[tuple[str, ET.Element]],
    content: str,
) -> list[tuple[str, ET.Element]]:
    """The charts drawing a plot whose labels can write one content (:data:`LABEL_CONTENT_PLOTS`)."""
    plots = LABEL_CONTENT_PLOTS.get(content, CHART_PLOTS)
    return [(path, root) for path, root in charts if any(descendants(root, name) for name in plots)]


def plot_labels(root: ET.Element, content: str) -> list[ET.Element]:
    """The data labels each series of a chart is drawn with (:func:`series_labels`), for
    the series whose plot draws one content."""
    plots = LABEL_CONTENT_PLOTS.get(content, CHART_PLOTS)
    return [labels for name, labels in series_labels(root) if name in plots]


def labels_shown(doc: OpenXmlPackage, name: str, labels: ET.Element) -> bool | None:
    """Whether a series' data labels show any content its plot draws (:data:`LABEL_CONTENT_PLOTS`),
    or a point's label shows text of its own (:func:`custom_label`); None when that cannot be told."""
    custom = [
        point
        for point in [labels, *child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS)]
        if custom_label(point) and not labels_deleted(point) and norm_key(text_of_xml(first_child(point, "tx")))
    ]
    return any_shown(
        [
            bool(custom),
            *(
                label_shown(doc, labels, content)
                for content in DATA_LABEL_CONTENTS.values()
                if name in LABEL_CONTENT_PLOTS.get(content, CHART_PLOTS)
            ),
        ]
    )


C14_CHART_NS = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"
C14_STYLE_OFFSET = 100
"""``c14:style`` numbers the same built-in chart styles as ``c:style``, plus
100: PowerPoint writes style 10 as ``c14:style`` 110 in ``mc:Choice`` and
``c:style`` 10 in ``mc:Fallback``."""


def chart_space_style_ids(root: ET.Element | None) -> list[str]:
    """The built-in style numbers a chart part's ``c:chartSpace`` states.

    Both spellings are read, directly under the chart space or inside an
    ``mc:AlternateContent`` choice or fallback, with ``c14:style`` brought
    back to the ``c:style`` number it stands for.
    """
    ids: list[str] = []
    for element in child_elements(root):
        if element.tag == f"{{{MARKUP_COMPATIBILITY_NS}}}AlternateContent":
            for branch in element:
                ids.extend(chart_space_style_ids(branch))
            continue
        value = unqualified_attr(element, "val", "")
        if element.tag == f"{{{DRAWINGML_CHART_NS}}}style":
            ids.append(value)
        elif element.tag == f"{{{C14_CHART_NS}}}style":
            number = xsd_int_value(value)
            if number is not None and number > C14_STYLE_OFFSET:
                ids.append(str(number - C14_STYLE_OFFSET))
    return ids


def chart_style_ids(doc: OpenXmlPackage, path: str) -> list[str]:
    """The style identifiers one chart carries, its own and its style part's."""
    ids = chart_space_style_ids(doc.xml(path))
    for relationship in doc.rels(path).values():
        related = relationship.get("path", "")
        if "chartstyle" in relationship.get("type", "").lower() and doc.has(related):
            ids.append(unqualified_attr(doc.xml(related), "id", ""))
    return [value for value in ids if value]


def check_ppt_slide_chart_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how many charts a slide draws: one per frame drawing a chart part.

    A count a slide without charts meets is met by deleting the slide too,
    since the next one moves into its position, or by putting a slide in
    front of it, so it needs the seed (:func:`ppt_seed_guarded_slides`): it
    reads the submission's slide at that position and the seed's slide there
    wherever it now sits, a copy of it included, and has to hold on every
    one. Over the whole deck every slide of the seed has to still be in it,
    unless the slide deleted held no chart. A slide the deck does not have
    holds no chart to count, and fails whatever is asked.
    """
    slide = rule.params.get("slide")
    if slide is not None and not ppt_slide_indices(doc, slide):
        return False
    if not ppt_rule_count_matches(0, rule):
        return ppt_rule_count_matches(len(chart_frames(doc, rule)), rule)
    guarded = ppt_seed_guarded_slides(
        doc,
        context,
        slide,
        lambda package: ppt_slide_indices(package, slide),
        dropped_ok=lambda seed, index: not chart_frames(seed, rule_at_slide(rule, index)),
    )
    if not guarded:
        return False
    if slide is None:
        return ppt_rule_count_matches(len(chart_frames(doc, rule)), rule)
    return all(
        ppt_rule_count_matches(len(chart_frames(doc, rule_at_slide(rule, index))), rule) for index in guarded
    )


def check_ppt_chart_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a chart says: its titles and the labels it caches."""
    wanted = ppt_text_keys(rule, "expected_texts")
    if not wanted:
        return False
    return any(
        all(value in norm_key(chart_text(root)) for value in wanted)
        for _path, root in selected_charts(doc, rule)
    )


def check_ppt_chart_type(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what kind of chart a slide draws.

    A bar chart and a column chart are one plot element, told apart by the
    direction it lays its bars out in, so each label also reads
    ``c:barDir``. A plot holding no ``c:ser`` draws nothing and is not read.

    Every addressed chart has to draw that kind, as for the other properties
    a chart has as a whole: a column chart left beside a new line chart
    showing the same title is still a column chart on the slide. A chart
    plotting two kinds at once answers to both.
    """
    key = norm_key(rule.params.get("expected_type"))
    names = CHART_TYPES.get(key) or tuple(
        name for name in CHART_PLOTS if norm_key(name) == key
    )
    if not names:
        return False
    direction = PPT_BAR_DIRECTIONS.get(key)

    def draws(root: ET.Element) -> bool:
        return any(
            child_elements(plot, "ser")
            and (
                direction is None
                or unqualified_attr(first_child(plot, "barDir"), "val", "col") == direction
            )
            for name in names
            for plot in descendants(root, name)
        )

    charts = selected_charts(doc, rule)
    return bool(charts) and all(draws(root) for _path, root in charts)


def check_ppt_chart_grouping(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how a chart groups the series it plots side by side.

    The charts addressed are those drawing a plot that groups its series
    (:data:`GROUPED_PLOTS`) and plots at least one; a pie beside them has no
    grouping to set, and a plot left with no ``c:ser`` draws nothing. A plot
    stating no ``c:grouping``, or one with no ``val``, is grouped as the
    schema defaults it: a bar plot ``clustered``, a line or area plot
    ``standard``.
    """
    expected = str(rule.params.get("expected_grouping") or "")
    if expected not in CHART_GROUPINGS:
        return False

    def groupings(root: ET.Element) -> list[str]:
        return [
            unqualified_attr(
                first_child(plot, "grouping"),
                "val",
                "clustered" if name in ("barChart", "bar3DChart") else "standard",
            )
            for name in GROUPED_PLOTS
            for plot in descendants(root, name)
            if child_elements(plot, "ser")
        ]

    return every_chart(
        [(path, root) for path, root in selected_charts(doc, rule) if groupings(root)],
        lambda _path, root: expected in groupings(root),
    )


def series_line_drawn(series: ET.Element) -> bool:
    """Whether a chart series joins its points with a line.

    The line is drawn unless the series' own outline is ``a:noFill``, which
    is how python-pptx and PowerPoint write a markers-only scatter.
    """
    line = first_child(first_child(series, "spPr"), "ln", ns=DRAWINGML_NS)
    return first_child(line, "noFill", ns=DRAWINGML_NS) is None


def series_markers_drawn(series: ET.Element) -> bool:
    """Whether a chart series marks its points: unless its marker symbol is ``none``."""
    symbol = first_child(first_child(series, "marker"), "symbol")
    return unqualified_attr(symbol, "val", "") != "none"


def series_smoothed(doc: OpenXmlPackage, series: ET.Element) -> bool | None:
    """Whether a chart series draws its line as a smoothed curve; None when that cannot be told.

    ``c:smooth`` on the series decides (:func:`chart_switch`): a series
    stating none is straight in a presentation claiming Office 2007, and
    elsewhere LibreOffice smooths it where PowerPoint does not.
    """
    return chart_switch(doc, series, "smooth")


def scatter_series_style(doc: OpenXmlPackage, series: ET.Element) -> str:
    """The scatter style one series is drawn in, as ``c:scatterStyle`` spells the styles.

    A line whose smoothing cannot be told (:func:`series_smoothed`) is drawn
    in no style that can be told, ``""``.
    """
    line = series_line_drawn(series)
    markers = series_markers_drawn(series)
    if not line:
        return "marker" if markers else "none"
    smoothed = series_smoothed(doc, series)
    if smoothed is None:
        return ""
    if smoothed:
        return "smoothMarker" if markers else "smooth"
    return "lineMarker" if markers else "line"


def check_ppt_chart_scatter_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how a scatter chart joins and marks its points.

    PowerPoint and LibreOffice draw each series from its own line, marker and
    smoothing, whatever ``c:scatterStyle`` the plot states - python-pptx
    writes ``lineMarker`` or ``smoothMarker`` for every scatter it makes - so
    every series of the chart has to be drawn in the style asked for, in
    every addressed chart that plots scatter series.
    """
    expected = str(rule.params.get("expected_style") or "")
    if expected not in SCATTER_STYLES:
        return False

    def scatter_series(root: ET.Element) -> list[ET.Element]:
        return [
            entry
            for plot in descendants(root, "scatterChart")
            for entry in child_elements(plot, "ser")
        ]

    return every_chart(
        [(path, root) for path, root in selected_charts(doc, rule) if scatter_series(root)],
        lambda _path, root: all(
            scatter_series_style(doc, entry) == expected for entry in scatter_series(root)
        ),
    )


def check_ppt_chart_style_id(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which built-in chart style a chart is formatted with."""
    expected = str(rule.params.get("expected_style_id") or "")
    return bool(expected) and every_chart(
        selected_charts(doc, rule),
        lambda path, _root: expected in chart_style_ids(doc, path),
    )


UNDRAWN_WITHOUT_3D = ("floor", "sideWall", "backWall")
"""The parts of a chart only a 3-D plot draws: a flat chart keeps their
formatting in the file and shows none of it."""


def drawn_chart_formatting(doc: OpenXmlPackage, root: ET.Element) -> ET.Element:
    """A copy of a chart part keeping only the formatting of what the chart draws.

    A chart part keeps the formatting of elements it does not show, and a
    colour stated there is not one anyone sees. Removed are: the line and the
    labels of a deleted axis (its title and gridlines are still drawn), the
    labels of an axis that places none (``c:tickLblPos`` ``none``), data
    labels that are deleted, show nothing (:func:`labels_shown`), or belong
    to a plot whose every series states labels of its own, the text of a
    deleted legend entry, the fill of a marker drawn as no symbol, the floor
    and walls of a flat chart, and pivot formats. A series drawn as a line
    (:func:`plot_draws_lines`) shows its line and its markers, so the body
    fill its ``c:spPr`` or a point's states is removed too: setting a line
    series' fill red leaves the line, and the chart, as it was.
    """
    drawn = copy.deepcopy(root)
    parents = {child: parent for parent in drawn.iter() for child in parent}
    three_d = any("3D" in name and first_descendant(drawn, name) is not None for name in CHART_PLOTS)
    removed: list[ET.Element] = []

    def chart_children(element: ET.Element, *names: str) -> list[ET.Element]:
        return [child for name in names for child in child_elements(element, name, ns=DRAWINGML_CHART_NS)]

    for element in drawn.iter():
        name = local_name(element.tag)
        if not element.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}"):
            continue
        if name in CHART_AXIS_ELEMENTS:
            if axis_deleted(element):
                removed.extend(chart_children(element, "spPr", "txPr"))
            elif unqualified_attr(first_child(element, "tickLblPos", ns=DRAWINGML_CHART_NS), "val", "") == "none":
                removed.extend(chart_children(element, "txPr"))
        elif name == "dLbls":
            holder = parents.get(element)
            plot = parents.get(holder) if holder is not None and local_name(holder.tag) == "ser" else holder
            plot_name = local_name(plot.tag) if plot is not None else ""
            overridden = holder is plot and all(
                first_child(series, "dLbls", ns=DRAWINGML_CHART_NS) is not None
                for series in chart_children(plot, "ser")
            )
            if overridden or labels_deleted(element) or labels_shown(doc, plot_name, element) is not True:
                removed.append(element)
            else:
                removed.extend(
                    point
                    for point in chart_children(element, "dLbl")
                    if labels_deleted(point) or labels_shown(doc, plot_name, point) is not True
                )
        elif name == "legendEntry" and labels_deleted(element):
            removed.extend(chart_children(element, "txPr"))
        elif name == "marker" and unqualified_attr(
            first_child(element, "symbol", ns=DRAWINGML_CHART_NS), "val", ""
        ) == "none":
            removed.extend(chart_children(element, "spPr"))
        elif name == "ser" and plot_draws_lines(parents.get(element)):
            removed.extend(
                fill
                for holder in (element, *chart_children(element, "dPt"))
                for properties in chart_children(holder, "spPr")
                for fill in child_elements(properties)
                if local_name(fill.tag) in STATED_SERIES_FILLS
            )
        elif name == "pivotFmts" or (name in UNDRAWN_WITHOUT_3D and not three_d):
            removed.append(element)
    for element in removed:
        parent = parents.get(element)
        if parent is not None and element in list(parent):
            parent.remove(element)
    return drawn


def check_ppt_chart_uses_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a chart states a colour somewhere in what it draws.

    Only the formatting of what the chart shows is read
    (:func:`drawn_chart_formatting`): a colour left on a deleted axis or on
    data labels that show nothing is not one the chart uses. A series stating
    no fill uses the colour the chart's automatic formatting paints it in,
    when both applications paint it alike (:func:`series_paint`).
    """
    expected = str(rule.params.get("expected_color") or "")

    def uses(path: str, root: ET.Element) -> bool:
        master_path = chart_master_path(doc, rule, path)
        color_map = chart_color_map(doc, rule, path)
        return colors_match(drawn_chart_formatting(doc, root), expected, doc, master_path, color_map) or any(
            colors_match(paint, expected, doc, master_path, color_map)
            for series in descendants(root, "ser")
            for paint in series_paint(doc, path, root, series)
        )

    return bool(expected) and every_chart(selected_charts(doc, rule), uses)


def check_ppt_chart_series_names(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a chart calls the series it plots."""
    wanted = ppt_text_keys(rule, "expected_names")
    if not wanted:
        return False
    for _path, root in selected_charts(doc, rule):
        names = [
            norm_key(text_of_xml(point))
            for series in descendants(root, "ser")
            for point in descendants(first_child(series, "tx"), "v")
        ]
        if all(value in names for value in wanted):
            return True
    return False


def check_ppt_chart_category_names(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a chart calls the categories it plots against.

    A category is called what its label shows (:func:`cached_labels`): a
    date cached as a serial number by the date its format shows, and a
    category cached as any other number by that number, so the ``2021.0``
    python-pptx caches for a year given as a float is the ``2021`` a task
    names, as the value rules compare numbers (:func:`chart_values_match`).
    A plot's axis or slices show the categories its first series caches:
    another series' categories are not drawn, so renaming them shows
    nothing (:func:`shown_category_caches`).
    """
    wanted = ppt_text_keys(rule, "expected_names")
    if not wanted:
        return False
    for _path, root in selected_charts(doc, rule):
        date1904 = chart_date1904(root)
        labels = [
            label
            for reference in shown_category_caches(root)
            for label in cached_labels(reference, date1904)
        ]
        if all(any(label_names(label, key) for label in labels) for key in wanted):
            return True
    return False


def shown_category_caches(root: ET.Element) -> list[ET.Element]:
    """The category references (``c:cat``, ``c:xVal``) whose labels a chart draws: those of the first
    series of each plot, which label its category axis or its slices."""
    found: list[ET.Element] = []
    for name in CHART_PLOTS:
        for plot in descendants(root, name):
            first = next(iter(child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)), None)
            found.extend(
                reference for cache in CATEGORY_CACHES if (reference := first_child(first, cache)) is not None
            )
    return found


def label_names(label: CachedLabel, key: str) -> bool:
    """Whether a label a chart shows is the folded name a task gives: as text, or as the number it shows."""
    number = chart_number(key)
    return (bool(label.text) and norm_key(label.text) == key) or (
        label.number is not None
        and number is not None
        and numbers_close(label.number, number, CHART_VALUE_TOLERANCE)
    )


def chart_number(text: str) -> float | None:
    """The number a cached chart value or a task's value states, if it states one."""
    return finite_float_text(str(text).replace(",", "").strip())


def chart_values_match(actual: str, expected: str) -> bool:
    """Whether a cached value is the value a task names.

    Numbers compare as numbers, so the ``620.0`` python-pptx caches for a
    float is the ``620`` a task states; anything else compares as text.
    """
    actual_number, expected_number = chart_number(actual), chart_number(expected)
    if actual_number is not None and expected_number is not None:
        return numbers_close(actual_number, expected_number, CHART_VALUE_TOLERANCE)
    return norm_key(actual) == norm_key(expected)


def check_ppt_chart_values(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the numbers a chart plots."""
    wanted = ppt_text_keys(rule, "expected_values")
    if not wanted:
        return False
    for _path, root in selected_charts(doc, rule):
        values = cached_values(root, VALUE_CACHES)
        if all(any(chart_values_match(value, key) for value in values) for key in wanted):
            return True
    return False


def check_ppt_chart_title_shown(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart shows a title.

    A chart with no ``c:title`` still shows one - the name of its series -
    when it plots exactly one series and has not said the title it would
    write itself is deleted. A chart plotting several series has no name to
    write, so it shows no title until it is given one.

    Whether that one-series chart has deleted its own title is
    ``c:autoTitleDeleted``. Left out, PowerPoint reads it as not deleted,
    and so does LibreOffice in a presentation claiming Office 2007
    (:func:`~..rules_common.office_2007_document`); in any other
    presentation LibreOffice reads it as deleted, shows no title, and writes
    the deletion out when it saves. There the two applications disagree on
    what the chart shows, so neither answer holds.
    """
    expected = rule.boolean("expected_shown", default=None)
    charts = selected_charts(doc, rule)
    if expected is None or not charts:
        return False
    office_2007 = office_2007_document(doc)
    for _path, root in charts:
        chart = first_child(root, "chart")
        series = [
            entry
            for name in CHART_PLOTS
            for plot in descendants(root, name)
            for entry in child_elements(plot, "ser")
        ]
        if first_child(chart, "title") is not None:
            shown = True
        elif len(series) != 1:
            shown = False
        else:
            deleted_flag = first_child(chart, "autoTitleDeleted")
            if deleted_flag is None and not office_2007:
                return False
            shown = deleted_flag is None or not stated_flag(deleted_flag, "val", default=True)
        if shown != expected:
            return False
    return True


def check_ppt_chart_legend_shown(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart shows a legend.

    A chart shows one exactly when it states a ``c:legend``: the schema gives
    the legend no ``c:delete``, so it is hidden by removing it.
    """
    expected = rule.boolean("expected_shown", default=None)
    charts = selected_charts(doc, rule)
    if expected is None or not charts:
        return False
    for _path, root in charts:
        shown = first_descendant(root, "legend") is not None
        if shown != expected:
            return False
    return True


def legend_placed_by_hand(legend: ET.Element) -> bool:
    """Whether a legend is drawn where a manual layout places it rather than on the side it names.

    Dragging a legend writes ``c:layout/c:manualLayout`` with the spot it was
    dropped at (``c:x``, ``c:y``) and leaves ``c:legendPos`` as it was, and
    both applications draw the legend at that spot.
    """
    layout = first_child(first_child(legend, "layout"), "manualLayout")
    return any(first_child(layout, name) is not None for name in ("x", "y"))


def check_ppt_chart_legend_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check on which side of a chart its legend sits.

    A legend that names no side sits on the right, which is where PowerPoint
    puts the one it adds. A legend placed by hand (:func:`legend_placed_by_hand`)
    sits wherever it was dropped, which no side tells, so it answers to none.
    """
    expected = LEGEND_POSITION_LABELS.get(
        norm_key(rule.params.get("expected_position"))
    )
    if expected is None:
        return False
    for _path, root in selected_charts(doc, rule):
        legend = first_descendant(root, "legend")
        if legend is None or legend_placed_by_hand(legend):
            continue
        position = first_child(legend, "legendPos")
        if unqualified_attr(position, "val", "r") == expected:
            return True
    return False


def check_ppt_chart_axis_shown(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart shows an axis of one kind.

    An axis is hidden by its ``c:delete``, whose ``val`` defaults to true;
    an axis stating none is shown (:func:`axis_deleted`). A chart shows the
    kind while one axis of it is shown: a combo chart plotted against a
    secondary value axis also states a secondary category axis, which
    PowerPoint writes deleted, beside the category axis it draws. Every
    addressed chart has to have an axis of the kind.
    """
    axis = str(rule.params.get("axis") or "")
    expected = rule.boolean("expected_shown", default=None)
    if axis not in CHART_AXES or expected is None:
        return False
    found = False
    for _path, root in selected_charts(doc, rule):
        axes = chart_axes(root, axis)
        if not axes:
            continue
        found = True
        if any(not axis_deleted(element) for element in axes) != expected:
            return False
    return found


def check_ppt_chart_axis_title_shown(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart labels an axis of one kind with a title.

    A chart labels the kind while one axis of it carries a ``c:title``, so
    the untitled secondary axis of a combo chart does not take back the title
    its primary axis shows. A title is drawn even for an axis its
    ``c:delete`` hides, as LibreOffice draws it. Every addressed
    chart has to have an axis of the kind.
    """
    axis = str(rule.params.get("axis") or "")
    expected = rule.boolean("expected_shown", default=None)
    if axis not in CHART_AXES or expected is None:
        return False
    found = False
    for _path, root in selected_charts(doc, rule):
        axes = chart_axes(root, axis)
        if not axes:
            continue
        found = True
        if any(first_child(element, "title") is not None for element in axes) != expected:
            return False
    return found


def check_ppt_chart_axis_title_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what a chart's axis title says.

    The title shows the runs of its rich text, or the text it caches from the
    sheet cell it links to (``c:strRef/c:strCache``); the cell reference in
    ``c:f`` is not shown, so it is not read.
    """
    axis = str(rule.params.get("axis") or "")
    expected = norm_key(rule.params.get("expected_text"))
    if axis not in CHART_AXES or not expected:
        return False

    def shown(title: ET.Element | None) -> str:
        return "".join(
            element.text or ""
            for element in (title.iter() if title is not None else ())
            if local_name(element.tag) in ("t", "v")
        )

    return any(
        norm_key(shown(first_child(element, "title"))) == expected
        for _path, root in selected_charts(doc, rule)
        for element in chart_axes(root, axis)
    )


def axis_id(axis: ET.Element | None) -> str:
    """The identifier an axis element states for itself."""
    return unqualified_attr(first_child(axis, "axId"), "val", "")


def plot_axis_ids(plot: ET.Element | None) -> list[str]:
    """The identifiers of the axes a plot element draws against, in order."""
    return [unqualified_attr(entry, "val", "") for entry in child_elements(plot, "axId")]


def axis_runs_horizontally(root: ET.Element, axis: ET.Element) -> bool:
    """Whether a chart axis runs across the plot rather than up it.

    The plot that uses the axis decides: a scatter or bubble plot lays its
    first axis across, a bar chart (``c:barDir`` ``bar``) lays its categories
    up the side, and every other plot lays its categories across and its
    values up.
    """
    identifier = axis_id(axis)
    plots = [plot for name in CHART_PLOTS for plot in descendants(root, name)]
    plot = next(
        (plot for plot in plots if identifier in plot_axis_ids(plot)),
        plots[0] if plots else None,
    )
    kind = local_name(plot.tag) if plot is not None else ""
    if kind in ("scatterChart", "bubbleChart"):
        identifiers = plot_axis_ids(plot)
        return bool(identifiers) and identifiers[0] == identifier
    categories_across = not (
        kind in ("barChart", "bar3DChart")
        and unqualified_attr(first_child(plot, "barDir"), "val", "col") == "bar"
    )
    is_category = local_name(axis.tag) != "valAx"
    return categories_across == is_category


def axis_crossing_end(root: ET.Element, axis: ET.Element, crossed: ET.Element) -> str | None:
    """Which end of the axis it crosses an axis sits at, as ``min`` or ``max``.

    An axis states where it crosses the other one: ``c:crosses`` ``min`` or
    ``max``, ``autoZero`` (the default) at the other axis's zero, or
    ``c:crossesAt`` a value on it. Zero is the low end of a category axis,
    and of a value axis whose scale does not reach below zero; an axis that
    crosses in the middle of the other runs along no side and answers
    ``None``. A crossed axis scaled ``maxMin`` runs the other way, which
    swaps its ends.
    """
    scaling = first_child(crossed, "scaling")
    low = finite_float_text(unqualified_attr(first_child(scaling, "min"), "val", None))
    high = finite_float_text(unqualified_attr(first_child(scaling, "max"), "val", None))
    crossing_value = finite_float_text(
        unqualified_attr(first_child(axis, "crossesAt"), "val", None)
    )
    crosses = unqualified_attr(first_child(axis, "crosses"), "val", "autoZero")
    category = local_name(crossed.tag) != "valAx"
    if crossing_value is not None:
        if category:
            end = "min" if crossing_value <= 1 else None
        elif low is not None and crossing_value <= low:
            end = "min"
        elif high is not None and crossing_value >= high:
            end = "max"
        else:
            end = None
    elif crosses in ("min", "max"):
        end = crosses
    elif category:
        end = "min"
    elif low is not None and low >= 0:
        end = "min"
    elif high is not None and high <= 0:
        end = "max"
    elif low is None and all(
        (number := chart_number(value)) is None or number >= 0
        for value in cached_values(root, ("val", "yVal", "xVal", "bubbleSize"))
    ):
        end = "min"
    else:
        end = None
    orientation = unqualified_attr(first_child(scaling, "orientation"), "val", "minMax")
    if end is not None and orientation == "maxMin":
        end = "max" if end == "min" else "min"
    return end


def axis_side(root: ET.Element, axis: ET.Element) -> str | None:
    """The side of the plot a chart axis runs along, as ``c:axPos`` spells a side.

    ``c:axPos`` is not read: PowerPoint and LibreOffice place an axis from
    where it crosses the other axis and ignore it. Labels drawn ``high`` or
    ``low`` (``c:tickLblPos``) sit at that end of the crossed axis wherever
    the line crosses, and what a viewer reads as the axis is its labels, so
    they place a labelled axis; ``nextTo`` labels and an unlabelled axis
    follow the line. A deleted axis (:func:`axis_deleted`) runs along no side.
    """
    if axis_deleted(axis):
        return None
    crossed_id = unqualified_attr(first_child(axis, "crossAx"), "val", "")
    crossed = next(
        (
            element
            for name in CHART_AXIS_ELEMENTS
            for element in descendants(root, name)
            if axis_id(element) == crossed_id and element is not axis
        ),
        None,
    )
    if crossed is None:
        return None
    labels = unqualified_attr(first_child(axis, "tickLblPos"), "val", "nextTo")
    if labels in ("high", "low"):
        end = "max" if labels == "high" else "min"
        orientation = unqualified_attr(
            first_child(first_child(crossed, "scaling"), "orientation"), "val", "minMax"
        )
        if orientation == "maxMin":
            end = "min" if end == "max" else "max"
    else:
        end = axis_crossing_end(root, axis, crossed)
    if end is None:
        return None
    return AXIS_SIDES[(axis_runs_horizontally(root, axis), end)]


def check_ppt_chart_axis_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check on which side of a chart one of its axes runs."""
    axis = str(rule.params.get("axis") or "")
    expected = AXIS_POSITIONS.get(norm_key(rule.params.get("expected_position")))
    if axis not in CHART_AXES or expected is None:
        return False
    return every_chart(
        charts_with_axis(selected_charts(doc, rule), axis),
        lambda _path, root: any(axis_side(root, element) == expected for element in chart_axes(root, axis)),
    )


def check_ppt_chart_value_axis_scale(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the range a chart's value axis spans and how it is divided."""
    minimum = rule.number("expected_minimum")
    maximum = rule.number("expected_maximum")
    major_unit = rule.number("expected_major_unit")
    if minimum is None and maximum is None and major_unit is None:
        return False
    for _path, root in selected_charts(doc, rule):
        for element in chart_axes(root, "value"):
            scaling = first_child(element, "scaling")
            stated = {
                "minimum": unqualified_attr(first_child(scaling, "min"), "val", ""),
                "maximum": unqualified_attr(first_child(scaling, "max"), "val", ""),
                "major_unit": unqualified_attr(
                    first_child(element, "majorUnit"), "val", ""
                ),
            }
            wanted = {
                "minimum": minimum,
                "maximum": maximum,
                "major_unit": major_unit,
            }
            if all(
                expected is None
                or (
                    (actual := finite_float_text(stated[name])) is not None
                    and numbers_close(actual, expected, CHART_VALUE_TOLERANCE)
                )
                for name, expected in wanted.items()
            ):
                return True
    return False


def gridlines_drawn(gridlines: ET.Element | None) -> bool:
    """Whether a ``c:majorGridlines`` or ``c:minorGridlines`` draws its lines.

    Gridlines whose own line is ``a:noFill`` -- PowerPoint's "No line",
    python-pptx's ``line.fill.background()`` -- draw nothing, and LibreOffice
    drops them on saving, so they are not shown.
    """
    line = first_child(first_child(gridlines, "spPr"), "ln", ns=DRAWINGML_NS)
    return gridlines is not None and first_child(line, "noFill", ns=DRAWINGML_NS) is None


def check_ppt_chart_gridlines_shown(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart rules its plot area with gridlines (:func:`gridlines_drawn`).

    Only a chart with an axis has gridlines to show or hide
    (:func:`charts_with_axes`): a chart turned into a pie has not hidden its
    gridlines, so it answers neither expectation, and a rule addressing no
    chart with an axis fails both.
    """
    name = GRIDLINES.get(str(rule.params.get("gridlines") or ""))
    expected = rule.boolean("expected_shown", default=None)
    if name is None or expected is None:
        return False
    return every_chart(
        charts_with_axes(selected_charts(doc, rule)),
        lambda _path, root: any(
            gridlines_drawn(first_child(element, name))
            for axis in CHART_AXES
            for element in chart_axes(root, axis)
        )
        is expected,
    )


def series_draws(series: ET.Element) -> bool:
    """Whether a series plots something: a value it caches (``c:val``, ``c:yVal``).

    A series caching no value draws no point, and labels none."""
    return any(descendants(first_child(series, cache), "pt") for cache in VALUE_CACHES)


def plots_drawn_series(root: ET.Element) -> bool:
    """Whether a chart plots a series that draws something (:func:`series_draws`).

    Labels hidden on a chart plotting nothing are hidden on nothing: a chart
    whose series were all deleted, or emptied, neither shows nor hides them.
    """
    return any(series_draws(series) for series in descendants(root, "ser"))


def check_ppt_chart_data_labels_shown(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether a chart writes a label beside the values it plots.

    Each series is read with the labels it is drawn with
    (:func:`series_labels`), and a content counts only on a plot that draws
    it (:func:`labels_shown`). A chart plotting no series that draws
    something answers neither way (:func:`plots_drawn_series`).
    """
    expected = rule.boolean("expected_shown", default=None)
    charts = selected_charts(doc, rule)
    if expected is None or not charts or not all(plots_drawn_series(root) for _path, root in charts):
        return False
    for _path, root in charts:
        shown = any_shown(labels_shown(doc, name, labels) for name, labels in series_labels(root))
        if shown is not expected:
            return False
    return True


def check_ppt_chart_data_label_content(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check what a chart's data labels say beside each value.

    Each series is read with the labels it is drawn with
    (:func:`series_labels`). A percentage is written only on a pie, a
    doughnut or a pie of pie, and a bubble size only on a bubble chart
    (:func:`plot_labels`), so the flag on any other plot writes nothing.
    Only a chart drawing such a plot can show the content or leave it out
    (:func:`charts_drawing_content`): a pie showing percentages turned into
    a column chart has not hidden them, so it answers neither expectation,
    and a rule addressing no chart that can draw the content fails both, as
    does one addressing a chart plotting no series that draws something
    (:func:`plots_drawn_series`).
    """
    content = DATA_LABEL_CONTENTS.get(str(rule.params.get("content") or ""))
    expected = rule.boolean("expected_shown", default=None)
    if content is None or expected is None:
        return False
    charts = charts_drawing_content(selected_charts(doc, rule), content)
    if not all(plots_drawn_series(root) for _path, root in charts):
        return False
    return every_chart(
        charts,
        lambda _path, root: any_shown(
            label_shown(doc, labels, content) for labels in plot_labels(root, content)
        )
        is expected,
    )


CHART_TRENDLINES = ("exp", "linear", "log", "movingAvg", "poly", "power")
"""The curves a series can be fitted with, as ``c:trendlineType@val`` spells them."""

CHART_SURFACES = {
    "chart_area": "chartSpace",
    "plot_area": "plotArea",
    "back_wall": "backWall",
    "side_wall": "sideWall",
    "floor": "floor",
}
"""The surfaces of a chart a fill can be asked about, and the element each is."""


def check_ppt_chart_trendline(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the curve a chart fits through one of its series."""
    expected = str(rule.params.get("expected_type") or "")
    charts = selected_charts(doc, rule)
    if expected not in CHART_TRENDLINES or not charts:
        return False
    return every_chart(
        charts,
        lambda _path, root: any(
            unqualified_attr(first_child(trendline, "trendlineType"), "val", "linear") == expected
            for trendline in descendants(root, "trendline")
        ),
    )


def check_ppt_chart_area_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how one of a chart's surfaces is filled.

    The shape properties of a surface hold the fill, and a surface that
    states none is filled by the chart style in PowerPoint and with nothing
    in LibreOffice, so it matches no requested fill kind. A chart surface's
    shape properties are ``c:spPr``; an ``a:spPr`` placed in the chart part
    is not one the chart reads.
    """
    element_name = CHART_SURFACES.get(str(rule.params.get("area") or ""))
    child_name = CHART_SURFACE_FILLS.get(str(rule.params.get("fill_kind") or ""))
    charts = selected_charts(doc, rule)
    if element_name is None or child_name is None or not charts:
        return False
    return every_chart(
        charts,
        lambda _path, root: any(
            first_child(
                first_child(surface, "spPr", ns=DRAWINGML_CHART_NS),
                child_name,
                ns=DRAWINGML_NS,
            )
            is not None
            for surface in chart_surfaces(root, element_name)
        ),
    )


CHART_SURFACE_FILLS = {
    "solid": "solidFill",
    "gradient": "gradFill",
    "pattern": "pattFill",
    "picture": "blipFill",
    "none": "noFill",
}
"""The fill element each fill kind of a chart surface is written as."""


def chart_surfaces(root: ET.Element, element_name: str) -> list[ET.Element]:
    """The elements of a chart that are one of its surfaces: the chart space itself, or its
    plot area, walls or floor."""
    return [root] if element_name == "chartSpace" else descendants(root, element_name)


def chart_surface_fill_stated(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether every addressed chart states a fill for the surface a rule asking for no
    fill names: the surfaces whose fill that rule sets.

    A surface stating no fill is drawn with its chart style's fill in
    PowerPoint and with none in LibreOffice, whose save writes that out as
    ``a:noFill``, so asking such a surface for no fill would be met by saving
    the untouched file. A rule asking for any other kind can be met only by
    stating it.
    """
    element_name = CHART_SURFACES.get(str(rule.params.get("area") or ""))
    if str(rule.params.get("fill_kind") or "") != "none" or element_name is None:
        return True
    return all(
        any(
            local_name(child.tag) in CHART_SURFACE_FILLS.values()
            for surface in chart_surfaces(root, element_name)
            for child in child_elements(first_child(surface, "spPr", ns=DRAWINGML_CHART_NS))
        )
        for _path, root in selected_charts(doc, rule)
    )


def check_ppt_chart_series_fill_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colour one of a chart's series is drawn in, in every addressed chart.

    ``series_index`` counts the series in the order the chart plots them;
    omitted, any series of the chart carrying the colour answers for it. A
    series answers when every part of it that shows its colour
    (:func:`series_paint`) is drawn in the colour.
    """
    expected = str(rule.params.get("expected_color") or "")
    index = rule.params.get("series_index")
    if not expected:
        return False

    def matches(path: str, root: ET.Element) -> bool:
        master_path = chart_master_path(doc, rule, path)
        color_map = chart_color_map(doc, rule, path)
        series = descendants(root, "ser")
        if index is not None:
            if not isinstance(index, int) or isinstance(index, bool) or not 1 <= index <= len(series):
                return False
            series = [series[index - 1]]
        return any(
            bool(paints := series_paint(doc, path, root, entry))
            and all(colors_match(paint, expected, doc, master_path, color_map) for paint in paints)
            for entry in series
        )

    return every_chart(selected_charts(doc, rule), matches)


SERIES_FILL_ELEMENTS = ("solidFill", "gradFill", "pattFill")

STATED_SERIES_FILLS = (*SERIES_FILL_ELEMENTS, "noFill", "blipFill")
"""The fills a series' or a data point's shape properties can state for its body."""

SLICE_PLOTS = ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
"""The plots that colour each slice by itself unless told otherwise."""

AUTOMATIC_ACCENTS = 6
"""How many series the automatic formatting colours with the theme's accents
one after another; past them it shades and tints the accents, and the two
applications' arithmetic for that is not one the scorer reproduces."""


def series_plot(root: ET.Element, series: ET.Element) -> ET.Element | None:
    """The plot element that draws a series."""
    return next(
        (
            plot
            for name in CHART_PLOTS
            for plot in descendants(root, name)
            if any(entry is series for entry in child_elements(plot, "ser"))
        ),
        None,
    )


def plot_draws_lines(plot: ET.Element | None) -> bool:
    """Whether a plot draws its series as lines through their points: a line,
    scatter or stock plot (:data:`LINE_PLOTS`), or a radar that is not filled."""
    kind = local_name(plot.tag) if plot is not None else ""
    return kind in LINE_PLOTS or (
        kind == "radarChart"
        and unqualified_attr(first_child(plot, "radarStyle"), "val", "standard") != "filled"
    )


def series_paint(doc: OpenXmlPackage, path: str, root: ET.Element, series: ET.Element) -> list[ET.Element]:
    """The fills holding the colour a chart series is drawn in, one for each part that shows it.

    A series drawn as a line - in a line, scatter or stock plot, or a radar
    that is not filled - shows its line's colour, ``c:spPr/a:ln``'s fill,
    and one whose line is ``a:noFill`` shows only its markers, painted by
    ``c:marker/c:spPr``'s fill. Every other series shows its body, painted
    by the fill ``c:spPr`` states directly; its outline is only the edge of
    the bars or slices, so an outline colour is not the colour the series is
    drawn in. When every point of such a series states a fill of its own
    (``c:dPt``), the points are what is drawn, and the fill of each answers
    instead (:func:`point_fills`); otherwise, in a plot colouring each point
    by itself (:func:`plot_varies_colours`), LibreOffice draws every point in
    its automatic colour whatever the series states, so the colour cannot be
    read. A body stating no fill is drawn in the
    colour the chart's automatic formatting gives the series, when both
    applications give it the same one (:func:`automatic_series_fill`).
    An empty list is a series whose colour cannot be read.
    """
    properties = first_child(series, "spPr")
    plot = series_plot(root, series)
    drawn_as_line = plot_draws_lines(plot)
    holder = first_child(properties, "ln", ns=DRAWINGML_NS) if drawn_as_line else properties
    if drawn_as_line and not series_line_drawn(series):
        holder = (
            first_child(first_child(series, "marker"), "spPr")
            if series_markers_drawn(series)
            else None
        )
    if not drawn_as_line:
        points = point_fills(series)
        if points is not None:
            return points
        if plot_varies_colours(plot):
            return []
    stated = [fill for fill in child_elements(holder) if local_name(fill.tag) in SERIES_FILL_ELEMENTS]
    if stated or drawn_as_line or any(local_name(fill.tag) in STATED_SERIES_FILLS for fill in child_elements(holder)):
        return stated
    automatic = automatic_series_fill(doc, path, root, plot, series)
    return [automatic] if automatic is not None else []


def plot_varies_colours(plot: ET.Element | None) -> bool:
    """Whether a plot colours each point by itself: a ``c:varyColors`` whose ``val`` defaults to true,
    python-pptx's setting for every pie and doughnut."""
    vary = first_child(plot, "varyColors") if plot is not None else None
    return vary is not None and stated_flag(vary, "val", default=True)


def point_fills(series: ET.Element) -> list[ET.Element] | None:
    """The fill each point of a series is drawn with, when every point states its own.

    A ``c:dPt`` whose ``c:spPr`` states a fill paints that point in place of
    the series' own fill. The series' points are the values it caches. None
    when some point states no fill of its own, so the series' fill shows.
    """
    values = first_child(series, "val") if first_child(series, "val") is not None else first_child(series, "yVal")
    cache = first_descendant(values, "numCache") if values is not None else None
    if cache is None:
        cache = first_descendant(values, "numLit") if values is not None else None
    count = xsd_int_value(unqualified_attr(first_child(cache, "ptCount"), "val", ""))
    if count is None:
        count = len(child_elements(cache, "pt"))
    fills: dict[int, ET.Element] = {}
    for point in child_elements(series, "dPt"):
        position = xsd_int_value(unqualified_attr(first_child(point, "idx"), "val", ""))
        fill = next(
            (
                child
                for child in child_elements(first_child(point, "spPr"))
                if local_name(child.tag) in STATED_SERIES_FILLS
            ),
            None,
        )
        if position is not None and fill is not None:
            fills[position] = fill
    if not count or any(position not in fills for position in range(count)):
        return None
    return [fills[position] for position in range(count)]


def automatic_series_fill(
    doc: OpenXmlPackage, path: str, root: ET.Element, plot: ET.Element | None, series: ET.Element
) -> ET.Element | None:
    """The fill the chart's automatic formatting paints a series' body with, when both
    applications paint it alike.

    A chart in a colourful built-in style -- the default style 2, or any
    style of that column of the gallery (2, 10, 18, 26, 34, 42) -- paints its
    first six series in the theme's accents 1 to 6, the n-th series in
    accent n, as PowerPoint draws it and as LibreOffice writes the colour out
    when it saves the chart. That holds for a chart plotting no more than six
    series, each numbered (``c:idx``) by its place in the chart, whose plot
    does not colour each point by itself (``c:varyColors``, and a pie or
    doughnut), and that relates no chart colour style of its own. Elsewhere
    the applications colour a series differently and None is returned.
    """
    if plot is None or local_name(plot.tag) in SLICE_PLOTS or plot_varies_colours(plot):
        return None
    styles = [xsd_int_value(value) for value in chart_space_style_ids(root)] or [2]
    if any(style is None or (style - 1) % 8 != 1 for style in styles):
        return None
    if any("chartcolorstyle" in relation.get("type", "").lower() for relation in doc.rels(path).values()):
        return None
    every_series = descendants(root, "ser")
    position = next((number for number, entry in enumerate(every_series) if entry is series), None)
    stated_index = xsd_int_value(unqualified_attr(first_child(series, "idx"), "val", ""))
    if (
        position is None
        or len(every_series) > AUTOMATIC_ACCENTS
        or (stated_index is not None and stated_index != position)
    ):
        return None
    fill = ET.Element(f"{{{DRAWINGML_NS}}}solidFill")
    ET.SubElement(fill, f"{{{DRAWINGML_NS}}}schemeClr", {"val": f"accent{position + 1}"})
    return fill


CHART_TICK_MARKS = ("out", "in", "cross", "none")
"""Where an axis draws its tick marks, as ``c:majorTickMark@val`` spells it."""


def check_ppt_chart_axis_tick_mark(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Where a chart's axis draws its tick marks (see :func:`drawn_tick_position`).

    Drawing them at a position asks it of one axis of the kind in each
    addressed chart; drawing none asks it of every such axis, so a combo
    chart's secondary axis stating none does not answer for the primary
    one still drawing its ticks.
    """
    axis = str(rule.params.get("axis") or "")
    kind = stated_choice(rule.params.get("tick_kind"), ("major", "minor"), "major")
    expected = stated_choice(rule.params.get("expected_position"), CHART_TICK_MARKS)
    charts = selected_charts(doc, rule)
    if axis not in CHART_AXES or not kind or not expected or not charts:
        return False
    name = "majorTickMark" if kind == "major" else "minorTickMark"

    def drawn_as_asked(_path: str, root: ET.Element) -> bool:
        positions = [drawn_tick_position(doc, element, name) for element in chart_axes(root, axis)]
        if expected == "none":
            return all(position == "none" for position in positions)
        return expected in positions

    return every_chart(charts_with_axis(charts, axis), drawn_as_asked)


def drawn_tick_position(doc: OpenXmlPackage, axis: ET.Element, name: str) -> str:
    """Where an axis shows its major or minor tick marks (:func:`tick_position`): ``none`` for an
    axis its ``c:delete`` hides (:func:`axis_deleted`), which draws no ticks whatever it states."""
    return "none" if axis_deleted(axis) else tick_position(doc, axis, name)


POWERPOINT_TICK_DEFAULTS = {"majorTickMark": "out", "minorTickMark": "none"}
"""Where PowerPoint draws the tick marks of an axis that states none (see :func:`tick_position`)."""


def tick_position(doc: OpenXmlPackage, axis: ET.Element, name: str) -> str:
    """Where an axis draws its major or minor tick marks, or "" when that cannot be told.

    An axis stating no ``c:majorTickMark`` or ``c:minorTickMark`` draws its
    major ticks outside and no minor ticks in PowerPoint; LibreOffice reads
    it so only in a presentation claiming Office 2007
    (:func:`~..rules_common.office_2007_document`) and crosses both
    elsewhere. A tick mark stated without a ``val`` crosses by the schema,
    except that LibreOffice reads PowerPoint's default for it in such a
    presentation.
    """
    stated = first_child(axis, name)
    office_2007 = office_2007_document(doc)
    if stated is None:
        return POWERPOINT_TICK_DEFAULTS[name] if office_2007 else ""
    return unqualified_attr(stated, "val", "") or ("" if office_2007 else "cross")


DIGIT_PLACEHOLDERS = frozenset("0#?")
DATE_TIME_CODE_LETTERS = frozenset("yYmMdDhHsSaApP")
"""The letters a format section reads as a date or time code: the year,
month, day, hour, minute and second codes and the ``AM/PM`` and ``A/P``
markers."""
EXPONENT_LETTERS = frozenset("Ee")


def format_key_tokens(key: str) -> list[str]:
    """The tokens of a key :func:`number_format_key` wrote.

    An escaped literal (``\\X``), a ``_`` or ``*`` control with the character
    it takes, and a bracketed part are one token each; every other character
    is its own.
    """
    tokens: list[str] = []
    index = 0
    while index < len(key):
        char = key[index]
        if char in "\\_*" and index + 1 < len(key):
            tokens.append(key[index : index + 2])
            index += 2
        elif char == "[":
            end = key.find("]", index + 1)
            stop = len(key) if end < 0 else end + 1
            tokens.append(key[index:stop])
            index = stop
        else:
            tokens.append(char)
            index += 1
    return tokens


def axis_format_key(code: object) -> str:
    """One axis number-format code keyed so that two codes displaying alike match.

    :func:`number_format_key` makes the escaping uniform.
    Beyond that, a section that lays out digits and holds no date or time
    code reads a letter other than an exponent's ``E`` as a literal whether
    it is escaped or not - LibreOffice writes ``$#,##0.0B`` back as
    ``\\$#,##0.0\\B`` - so such a letter is keyed bare there. Letter case
    is folded, as the axis comparison always has.
    """
    sections: list[list[str]] = [[]]
    for token in format_key_tokens(number_format_key(code)):
        if token == ";":
            sections.append([])
        else:
            sections[-1].append(token)
    keyed: list[str] = []
    for tokens in sections:
        numeric = any(token in DIGIT_PLACEHOLDERS for token in tokens) and not any(
            token in DATE_TIME_CODE_LETTERS
            or token[:2].casefold() in ("[h", "[m", "[s")
            for token in tokens
        )
        keyed.append(
            "".join(
                token[1]
                if numeric
                and len(token) == 2
                and token[0] == "\\"
                and token[1].isascii()
                and token[1].isalpha()
                and token[1] not in EXPONENT_LETTERS
                else token
                for token in tokens
            )
        )
    return ";".join(keyed).casefold()


SCATTER_PLOTS = ("scatterChart", "bubbleChart")
"""The plots that measure both of their axes in values: the first axis by
``c:xVal``, the second by ``c:yVal``."""


def axis_source_formats(root: ET.Element, axis: ET.Element) -> list[str]:
    """The number format of each value one axis measures, as the chart caches them.

    Those are the cached ``c:formatCode`` of the values of every series a plot
    measures against the axis, or of their categories for a category axis
    (the first axis of a scatter or bubble plot measures its ``c:xVal``); a
    cache stating none, or text, shows ``General``.
    """
    identifier = axis_id(axis)
    formats: list[str] = []
    for name in CHART_PLOTS:
        for plot in descendants(root, name):
            ids = plot_axis_ids(plot)
            if identifier not in ids:
                continue
            if name in SCATTER_PLOTS:
                kind = "xVal" if ids.index(identifier) == 0 else "yVal"
            else:
                kind = "cat" if local_name(axis.tag) in CHART_AXES["category"] else "val"
            for series in child_elements(plot, "ser"):
                code = text_of_xml(first_descendant(first_child(series, kind), "formatCode")).strip()
                formats.append(code or "General")
    return formats


def axis_format_codes(root: ET.Element, axis: ET.Element) -> list[str]:
    """The format codes an axis labels its values in, or [] when they cannot be told.

    An axis stating no ``c:numFmt`` shows its source's format (:func:`axis_source_formats`)
    in PowerPoint and LibreOffice alike, and one whose format has ``sourceLinked`` off or
    left out shows its own code. With ``sourceLinked`` on PowerPoint still shows the
    source's format while LibreOffice shows the code, so that can be told only when the
    code is the format of every value.
    """
    number_format = first_child(axis, "numFmt")
    if number_format is None:
        return axis_source_formats(root, axis)
    code = unqualified_attr(number_format, "formatCode", "")
    if not code:
        return []
    linked = unqualified_attr(number_format, "sourceLinked", "").strip().casefold()
    if linked not in ("1", "true"):
        return [code]
    source = axis_source_formats(root, axis)
    return [code] if source and all(axis_format_key(value) == axis_format_key(code) for value in source) else []


def check_ppt_chart_axis_number_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the number format a chart labels one axis's values with.

    The codes an axis shows are :func:`axis_format_codes`', and every one has to
    be the expected one. The codes are compared by :func:`axis_format_key`, so an
    escaped or quoted literal matches the same literal written bare.
    """
    expected = axis_format_key(rule.params.get("expected_format"))
    axis = str(rule.params.get("axis") or "")
    charts = selected_charts(doc, rule)
    if not expected or axis not in CHART_AXES or not charts:
        return False

    def shows(element: ET.Element, root: ET.Element) -> bool:
        codes = axis_format_codes(root, element)
        return bool(codes) and all(axis_format_key(code) == expected for code in codes)

    return every_chart(
        charts_with_axis(charts, axis),
        lambda _path, root: any(shows(element, root) for element in chart_axes(root, axis)),
    )


def check_ppt_chart_line_dash(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the dash a chart draws its series lines with (see :func:`series_line_dash`).

    ``series`` names the series whose line it is, by the name the chart
    caches for it; every addressed chart has to draw that series with the
    dash. Without it the rule speaks about every series the chart draws as
    a line (:func:`plot_draws_lines`), or, in a chart drawing none as a
    line, about every series: a chart of two lines with one of them dashed
    is not a chart drawn dashed, since which of them a task means is not
    known.
    """
    expected = norm_key(rule.params.get("expected_dash"))
    named = norm_key(rule.params.get("series"))
    if expected not in {norm_key(dash) for dash in PPT_LINE_DASHES}:
        return False

    def dashed(series: ET.Element) -> bool:
        return any(
            norm_key(series_line_dash(line)) == expected
            for line in child_elements(first_child(series, "spPr"), "ln", ns=DRAWINGML_NS)
        )

    def drawn_dashed(_path: str, root: ET.Element) -> bool:
        plotted = list(descendants(root, "ser"))
        if named:
            chosen = [series for series in plotted if series_name(series) == named]
        else:
            chosen = [series for series in plotted if plot_draws_lines(series_plot(root, series))] or plotted
        return bool(chosen) and all(dashed(series) for series in chosen)

    return every_chart(selected_charts(doc, rule), drawn_dashed)


def series_name(series: ET.Element) -> str:
    """The folded name a chart caches for one series: the text of its ``c:tx``."""
    return norm_key("".join(text_of_xml(point) for point in descendants(first_child(series, "tx"), "v"))) or norm_key(
        "".join(text_of_xml(text) for text in descendants(first_child(series, "tx"), "t"))
    )


def series_line_dash(line: ET.Element) -> str:
    """The preset dash one series' stated ``a:ln`` draws with, or "" when it draws no preset.

    A drawn line stating no ``a:prstDash``, or one without a ``val``, is
    solid, the schema's default, which is how LibreOffice writes a solid
    line. A ``noFill`` line draws no dash at all, and a custom dash is none
    of the presets.
    """
    if first_child(line, "noFill", ns=DRAWINGML_NS) is not None:
        return ""
    if first_child(line, "custDash", ns=DRAWINGML_NS) is not None:
        return ""
    return unqualified_attr(first_child(line, "prstDash", ns=DRAWINGML_NS), "val", "") or "solid"


PPT_CHART_TEXT_ELEMENTS = ("title", "category_axis", "value_axis", "legend", "data_labels")
"""The pieces of a chart whose text a task can format."""


def text_properties_defaults(holder: ET.Element | None) -> ET.Element | None:
    """The run defaults a ``c:txPr`` states for the text it formats: its first paragraph's."""
    paragraph = first_child(holder, "p", ns=DRAWINGML_NS)
    return first_child(first_child(paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS)


def label_chains(doc: OpenXmlPackage, root: ET.Element) -> list[list[ET.Element | None]]:
    """The text-property chains of the data labels a chart shows, one per labelled series.

    A series stating labels of its own replaces its plot's, and a label is
    shown while it switches on one of the contents its plot draws; labels
    that may or may not be shown (:func:`labels_shown`) are formatted as
    asked too.
    """
    return [
        [text_properties_defaults(first_child(labels, "txPr", ns=DRAWINGML_CHART_NS))]
        for name, labels in series_labels(root)
        if labels_shown(doc, name, labels) is not False
    ]


def chart_text_chains(doc: OpenXmlPackage, root: ET.Element, element: str) -> list[list[ET.Element | None]]:
    """The property holders deciding each piece of text one chart element shows, nearest first.

    A title written as rich text is its runs, each deciding by its own
    ``a:rPr``, then its paragraph's and its text body's defaults; a title the
    chart writes itself, an axis's labels and the legend are formatted by the
    element's ``c:txPr``. Every chain ends in the chart space's ``c:txPr``,
    which formats all of the chart's text. An element the chart does not
    show - a deleted axis, an axis drawing no labels, a chart with no
    ``c:title`` or no ``c:legend`` - shows no text and answers no chain.
    """
    chart = first_child(root, "chart", ns=DRAWINGML_CHART_NS)
    space = text_properties_defaults(first_child(root, "txPr", ns=DRAWINGML_CHART_NS))
    chains: list[list[ET.Element | None]] = []
    if element == "title":
        title = first_child(chart, "title", ns=DRAWINGML_CHART_NS)
        if title is None:
            return []
        own = text_properties_defaults(first_child(title, "txPr", ns=DRAWINGML_CHART_NS))
        rich = first_child(first_child(title, "tx", ns=DRAWINGML_CHART_NS), "rich", ns=DRAWINGML_CHART_NS)
        if rich is None:
            return [[own, space]]
        list_style = first_child(rich, "lstStyle", ns=DRAWINGML_NS)
        for paragraph in child_elements(rich, "p", ns=DRAWINGML_NS):
            level = first_child(
                ppt_level_properties(list_style, ppt_paragraph_level(paragraph)), "defRPr", ns=DRAWINGML_NS
            )
            defaults = first_child(first_child(paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS)
            chains.extend(
                [first_child(run, "rPr", ns=DRAWINGML_NS), defaults, level, own, space]
                for run in child_elements(paragraph)
                if local_name(run.tag) in ("r", "fld") and text_of_xml(run)
            )
        return chains
    if element in ("category_axis", "value_axis"):
        for axis in chart_axes(root, "category" if element == "category_axis" else "value"):
            if axis_deleted(axis):
                continue
            if unqualified_attr(first_child(axis, "tickLblPos"), "val", "nextTo") == "none":
                continue
            chains.append([text_properties_defaults(first_child(axis, "txPr", ns=DRAWINGML_CHART_NS)), space])
        return chains
    if element == "legend":
        legend = first_child(chart, "legend", ns=DRAWINGML_CHART_NS)
        if legend is None:
            return []
        return [[text_properties_defaults(first_child(legend, "txPr", ns=DRAWINGML_CHART_NS)), space]]
    if element == "data_labels":
        return [chain + [space] for chain in label_chains(doc, root)]
    return []


def chart_shows_text_element(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether an addressed chart shows the element whose text the rule formats - its title,
    an axis's labels, its legend, or data labels."""
    element = stated_choice(rule.params.get("element"), PPT_CHART_TEXT_ELEMENTS)
    return bool(element) and any(
        chart_text_chains(doc, root, element) for _path, root in selected_charts(doc, rule)
    )


RULE_SPECS: list[RuleSpec] = [
    # What a table says
    RuleSpec("ppt_slide_has_table", check_ppt_slide_has_table),
    RuleSpec("ppt_table_dimensions", check_ppt_table_dimensions),
    RuleSpec("ppt_table_cell_text", check_ppt_table_cell_text),
    RuleSpec("ppt_table_merged_cell", check_ppt_table_merged_cell),
    RuleSpec("ppt_table_contains_texts", check_ppt_table_contains_texts),
    RuleSpec("ppt_table_row_text", check_ppt_table_row_text),
    RuleSpec("ppt_table_column_sorted", check_ppt_table_column_sorted),
    # How a table is formatted
    RuleSpec("ppt_table_cell_alignment", check_ppt_table_cell_alignment),
    RuleSpec("ppt_table_cell_anchor", check_ppt_table_cell_anchor),
    RuleSpec("ppt_table_cell_font", check_ppt_table_cell_font),
    RuleSpec("ppt_table_cell_font_size", check_ppt_table_cell_font_size),
    RuleSpec("ppt_table_cell_color", check_ppt_table_cell_color),
    RuleSpec("ppt_table_cell_border", check_ppt_table_cell_border, target=cell_sides_readable),
    RuleSpec("ppt_table_border", check_ppt_table_border, target=table_boundaries_readable),
    RuleSpec("ppt_table_cell_fill", check_ppt_table_cell_fill, target=table_cells_addressed),
    RuleSpec("ppt_table_cell_text_style", check_ppt_table_cell_text_style, target=table_text_addressed),
    # How large a table is and where it sits
    RuleSpec("ppt_table_size", check_ppt_table_size),
    RuleSpec("ppt_table_row_height", check_ppt_table_row_height),
    RuleSpec("ppt_table_position", check_ppt_table_position),
    RuleSpec("ppt_table_column_width", check_ppt_table_column_width),
    # What a chart plots
    RuleSpec("ppt_slide_chart_count", check_ppt_slide_chart_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_chart_text", check_ppt_chart_text),
    RuleSpec("ppt_chart_type", check_ppt_chart_type),
    RuleSpec("ppt_chart_grouping", check_ppt_chart_grouping),
    RuleSpec("ppt_chart_scatter_style", check_ppt_chart_scatter_style),
    RuleSpec("ppt_chart_series_names", check_ppt_chart_series_names),
    RuleSpec("ppt_chart_category_names", check_ppt_chart_category_names),
    RuleSpec("ppt_chart_values", check_ppt_chart_values),
    # What a chart shows around its plot
    RuleSpec("ppt_chart_title_shown", check_ppt_chart_title_shown),
    RuleSpec("ppt_chart_legend_shown", check_ppt_chart_legend_shown),
    RuleSpec("ppt_chart_legend_position", check_ppt_chart_legend_position),
    RuleSpec("ppt_chart_axis_shown", check_ppt_chart_axis_shown),
    RuleSpec("ppt_chart_axis_title_shown", check_ppt_chart_axis_title_shown),
    RuleSpec("ppt_chart_axis_title_text", check_ppt_chart_axis_title_text),
    RuleSpec("ppt_chart_axis_position", check_ppt_chart_axis_position),
    RuleSpec("ppt_chart_value_axis_scale", check_ppt_chart_value_axis_scale),
    RuleSpec("ppt_chart_gridlines_shown", check_ppt_chart_gridlines_shown),
    RuleSpec("ppt_chart_data_labels_shown", check_ppt_chart_data_labels_shown),
    RuleSpec("ppt_chart_data_label_content", check_ppt_chart_data_label_content),
    RuleSpec("ppt_chart_trendline", check_ppt_chart_trendline),
    RuleSpec("ppt_chart_axis_tick_mark", check_ppt_chart_axis_tick_mark),
    RuleSpec("ppt_chart_area_fill", check_ppt_chart_area_fill, target=chart_surface_fill_stated),
    RuleSpec("ppt_chart_series_fill_color", check_ppt_chart_series_fill_color),
    RuleSpec("ppt_chart_axis_number_format", check_ppt_chart_axis_number_format),
    # How a chart is drawn
    RuleSpec("ppt_chart_line_dash", check_ppt_chart_line_dash),
    RuleSpec("ppt_chart_style_id", check_ppt_chart_style_id),
    RuleSpec("ppt_chart_uses_color", check_ppt_chart_uses_color),
]
