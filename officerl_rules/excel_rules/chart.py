#!/usr/bin/env python3
"""SpreadsheetML chart rules.

A chart is addressed by ``sheet``, the worksheet or chart sheet that carries
it. That parameter may offer several spellings of one sheet separated by
``|``, because the same exam is published with its sheets renamed; the charts
are read from the first spelling that names a sheet in this workbook. A rule
that names no sheet asks about every chart in the workbook, so it answers
"somewhere in this workbook" rather than "on this sheet". A sheet that carries
no chart answers no rule here, so a missing chart never satisfies a rule that
asks for something to be hidden or removed.

Inside a chart each object is named the way a task names it:

* A series is named by ``series_index``, its one-based position in the order
  the chart plots its series, or by ``series_name``, the title its legend
  entry shows. Naming neither asks about every series.
* An axis is named by ``axis``: ``category`` is the axis the categories run
  along and ``value`` the one the numbers are measured on. The role is read
  from the plot that uses the axis, not from where the axis is drawn: a
  horizontal bar chart puts its category axis on the left, and a scatter
  chart states two value axes, of which the first its plot lists carries the
  X values and answers as the category axis. Naming no axis asks about every
  axis.
* A surface is named by ``area``: the chart area, the plot area, or one of the
  three surfaces a three-dimensional chart draws behind and beneath its plot.

Text is compared with whitespace removed and letter case folded, because a
title the author typed once is stored as however many runs Excel chose to
split it into.

What a chart plots is read from the cells its formulas name, because that is
what Excel and LibreOffice redraw it from when they open the file; the cache
stored beside each formula only records what the last save saw, and a library
that edits the cells leaves it stale. A defined name is read as the range it
stands for. The cache answers only for what no worksheet cell holds: a name
standing for no range, or another workbook. A rule reading a cell -- a series
title, a plotted value, the format of a value a label or an axis shows --
reads the submitted chart and the cells it names from LibreOffice's
recalculated copy (``rule_recalculated``), so a cell a formula fills is read
with the value LibreOffice computed for it, while the chart is read as it was
submitted: a LibreOffice save rewrites the chart, dropping the shapes drawn
over it, the cell its title is read from, the automatic title Excel gives
it and any series it plots from literal data.

Literal data -- a series whose values or categories are a ``c:numLit`` or
``c:strLit`` rather than cells -- is plotted by Excel but not by LibreOffice,
which keeps a chart's data in the workbook's cells: it drops a series of
literal values and gives literal categories those of another series. A chart
holding such a series answers no rule about its series, either way
(:func:`series_told`).

Every measurement states its unit and converts from what the file stores:

* ``c:overlap`` is an integer percentage.
* A label rotation is counted the way the Format Axis panes of Excel and
  LibreOffice count it, in degrees counter-clockwise: 45 rises to the right
  and -45 falls. The file stores it clockwise, in sixty-thousandths of a
  degree written either way around the circle, so 45 degrees reads back as
  -2700000 as readily as 18900000.
* ``a:lumMod`` and ``a:lumOff`` are thousandths of one percent, which is how a
  theme colour records the lighten or darken step a task asks for.
  ``expected_luminance_percent`` states that step as a signed percentage: -25
  for "darker 25%", 60 for "lighter 60%".

A chart type is asked about as the shape the chart plots - a bar, line, pie or
scatter chart - and every variation a task names on top of that shape is a
parameter of its own: whether it is drawn in three dimensions, which way its
bars run, how it combines its series, and whether its points carry markers.
"Three-dimensional clustered column chart" is therefore one chart type and
three parameters, not a fourth chart type. No other rule takes a chart type,
because ``sheet`` already says which chart is being asked about.
"""
from __future__ import annotations

import re
import weakref
import xml.etree.ElementTree as ET
from collections.abc import Callable, Iterator, Sequence

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    child_elements,
    compare_number,
    descendants,
    dml_chart_overlap_value,
    dml_line_width_value,
    dml_percentage_value,
    dml_text_font_size_value,
    DRAWINGML_CHART_NS,
    DRAWINGML_NS,
    EMU_PER_DEGREE,
    EMU_PER_POINT,
    MARKUP_COMPATIBILITY_NS,
    REL_NS,
    finite_float_text,
    first_child,
    local_name,
    mce_shown_iter,
    mce_taken_branch,
    normalize_text,
    ns_attr,
    numbers_close,
    OpenXmlPackage,
    text_of_xml,
    THOUSANDTHS_PER_PERCENT,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    canonical_ooxml_color,
    COUNT_COMPARISONS,
    DRAWING_ANGLE_UNITS_PER_TURN,
    SeenObject,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    drawing_color_rgb,
    compare_color,
    compare_count,
    CHART_VALUE_TOLERANCE,
    DEGREE_TOLERANCE,
    norm_key,
    number_format_key,
    objects_outgrow_seed,
    office_2007_document,
    WHOLE_PERCENT_TOLERANCE,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleSpec,
    excel_number_format_sections,
    scale_luminance,
    TEXT_RELATIONS,
    THOUSANDTH_PERCENT_TOLERANCE,
)
from .excel_dom import (
    CHART_REFERENCE_TAGS,
    choice,
    comparison,
    excel_address_from_coordinates,
    excel_cell_coordinates,
    excel_chart_paths,
    excel_defined_name_target,
    excel_cell_number_format,
    excel_format_code_alternatives,
    excel_number_format_kind,
    excel_references_match,
    excel_related_xml_paths,
    excel_row_elements,
    excel_row_hidden,
    excel_serial_date_text,
    excel_sheet_drawing_paths,
    excel_unlisted_rows_hidden,
    relation,
    text_value,
    texts,
    texts_match,
    theme_color_rgb,
)


SEQUENCE_RELATIONS = ("equals", "starts_with", "contains_all")
STYLE_RELATIONS = ("equals", "contains")

CHART_KINDS = {
    "bar": ("barChart", "bar3DChart"),
    "line": ("lineChart", "line3DChart"),
    "pie": ("pieChart", "pie3DChart"),
    "doughnut": ("doughnutChart",),
    "pie_of_pie": ("ofPieChart",),
    "scatter": ("scatterChart",),
    "bubble": ("bubbleChart",),
    "area": ("areaChart", "area3DChart"),
    "radar": ("radarChart",),
    "stock": ("stockChart",),
    "surface": ("surfaceChart", "surface3DChart"),
}
BAR_DIRECTIONS = {"column": "col", "bar": "bar"}
PLOT_STYLES = {
    "clustered": ("grouping", "clustered"),
    "stacked": ("grouping", "stacked"),
    "percent_stacked": ("grouping", "percentStacked"),
    "standard": ("grouping", "standard"),
    "line": ("scatterStyle", "line"),
    "line_marker": ("scatterStyle", "lineMarker"),
    "marker": ("scatterStyle", "marker"),
    "smooth": ("scatterStyle", "smooth"),
    "smooth_marker": ("scatterStyle", "smoothMarker"),
}
IMPLIED_GROUPINGS = ("clustered", "standard")
"""What a bar or line chart plots when it states no grouping at all."""

AXIS_ELEMENTS = ("catAx", "dateAx", "serAx", "valAx")
AXES = ("category", "value")
HORIZONTAL_POSITIONS = ("b", "t")
AXIS_SCALES = {
    "minimum": "min",
    "maximum": "max",
    "major_unit": "majorUnit",
    "minor_unit": "minorUnit",
}
AXIS_BOUNDS = ("min", "max")
"""The two scale properties a chart states inside ``c:scaling`` rather than
directly on the axis."""
TICK_KINDS = {"major": "majorTickMark", "minor": "minorTickMark"}
TICK_POSITIONS = ("out", "in", "cross", "none")
OFFICE_2007_TICK_POSITIONS = {"majorTickMark": "out", "minorTickMark": "none"}
"""Where Excel draws the tick marks of an axis that states none (see :func:`tick_position`)."""
GRIDLINE_KINDS = {"major": "majorGridlines", "minor": "minorGridlines"}

LEGEND_POSITIONS = {
    "bottom": "b",
    "top": "t",
    "left": "l",
    "right": "r",
    "top_right": "tr",
}
LEGEND_SPOTS = {"r": (1.0, 0.5), "l": (0.0, 0.5), "t": (0.5, 0.0), "b": (0.5, 1.0), "tr": (1.0, 0.0)}
"""Where each docked legend position puts the legend on its chart, as fractions
of the chart's width and height from its top-left corner (see :func:`legend_position`)."""
LEGEND_REGIONS = {(2, 1): "r", (0, 1): "l", (1, 0): "t", (1, 2): "b", (2, 0): "tr"}
"""The ``c:legendPos`` value naming each region of a chart cut into thirds across
and down, by (column, row); a legend drawn in any other region sits at none of them."""
TRENDLINE_TYPES = ("exp", "linear", "log", "movingAvg", "poly", "power")

LABEL_CONTENT = {
    "value": "showVal",
    "category_name": "showCatName",
    "series_name": "showSerName",
    "percent": "showPercent",
    "bubble_size": "showBubbleSize",
    "legend_key": "showLegendKey",
}
PIE_PLOTS = ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
"""The plots that draw each point as a slice of one whole."""
LABEL_FIELD_PLOTS = {"showPercent": PIE_PLOTS, "showBubbleSize": ("bubbleChart",)}
"""The label fields only some plots can show: a point's share of the whole
needs a pie, and a bubble's size a bubble. Elsewhere the field shows nothing,
whatever the label states; LibreOffice writes it back as off."""
C14_NS = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"
C15_NS = "http://schemas.microsoft.com/office/drawing/2012/chart"

AREAS = {
    "chart_area": "chartSpace",
    "plot_area": "plotArea",
    "back_wall": "backWall",
    "side_wall": "sideWall",
    "floor": "floor",
}
FILL_KINDS = {
    "solid": "solidFill",
    "gradient": "gradFill",
    "pattern": "pattFill",
    "texture": "blipFill",
    "none": "noFill",
}
REFERENCE_KINDS = {"categories": "cat", "values": "val", "series_name": "tx"}
DATA_HOLDERS = {"val": ("val", "yVal"), "cat": ("cat", "xVal")}
"""Where a series states each of its data sets. A scatter or bubble series
plots its values as ``c:yVal`` against the X values in ``c:xVal``, which play
the part of its categories."""
XY_PLOTS = ("scatterChart", "bubbleChart")
"""The plots that measure both of their axes in numbers."""
MAX_REFERENCED_CELLS = 32000
"""How many cells one chart formula is expanded to before the scorer gives up
on reading it cell by cell and falls back to the cache."""
SCATTER_SERIES_STYLES = {
    "line": (True, False, False),
    "line_marker": (True, True, False),
    "marker": (False, True, None),
    "smooth": (True, False, True),
    "smooth_marker": (True, True, True),
}
"""Each scatter style as what its series draw: a line, markers, and whether
the line is smoothed (None where there is no line to smooth)."""
FILL_ELEMENTS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


# ---------------------------------------------------------------------------
# Rule parameters and comparison
# ---------------------------------------------------------------------------

def sequence_matches(
    actual: Sequence[str],
    expected: Sequence[str],
    wanted: str,
) -> bool:
    """Whether an ordered list of values satisfies a relation."""
    if not expected or not wanted:
        return False
    keys = [norm_key(value) for value in actual]
    wants = [norm_key(value) for value in expected]
    if wanted == "contains_all":
        return all(want in keys for want in wants)
    if wanted == "starts_with":
        return keys[: len(wants)] == wants
    return keys == wants


def reference_matches(doc: OpenXmlPackage, actual: str, expected: Sequence[str]) -> bool:
    """Whether a chart formula reads one of the ranges a task named.

    The expectation may or may not name the sheet the range is on and may or
    may not anchor its rows and columns, but it has to name the same range: a
    longer range or a cell further down reads other data. A chart writes a
    reference to several areas inside parentheses, which are not part of any
    of them. A defined name reads the range it stands for, so a formula and
    an expectation match when they are spelt alike or when they come to the
    same range once their names are resolved.
    """
    stated = ",".join(formula_areas(actual))
    resolved = ",".join(formula_ranges(doc, actual))
    return any(
        excel_references_match(stated, value)
        or excel_references_match(resolved, ",".join(formula_ranges(doc, value)))
        for value in expected
    )


def count_comparison(rule: RuleDefinition) -> Compare | None:
    """How a counting rule compares what it found with ``expected_count``, or None when unreadable.

    A task asking for a chart asks for one at least, so an unstated
    ``count_comparison`` is ``greater_or_equal``. A count of zero is the
    exception: "at least none" asks nothing, so zero stated alone asks for
    none at all.
    """
    stated = rule.params.get("count_comparison")
    if stated is None or stated == "":
        expected = rule.params.get("expected_count")
        return Compare.EQUALS if expected == 0 and expected is not False else Compare.GREATER_OR_EQUAL
    try:
        relation = Compare(str(stated))
    except ValueError:
        return None
    return relation if relation in COUNT_COMPARISONS else None


def count_matches(rule: RuleDefinition, actual: int) -> bool:
    """Whether a count found satisfies the rule's ``expected_count`` and :func:`count_comparison`."""
    relation = count_comparison(rule)
    return relation is not None and compare_count(actual, rule.params.get("expected_count"), relation)


def verdicts_counted(rule: RuleDefinition, verdicts: Sequence[bool | None]) -> bool:
    """Whether the objects that match satisfy :func:`count_matches`, however the unreadable ones read.

    An object whose verdict cannot be told (None) may or may not match, so
    the count has to satisfy the rule whichever of them match: "none" or
    "fewer than two" is not met by a chart that may be the kind asked about.
    """
    sure = sum(1 for verdict in verdicts if verdict is True)
    unsure = sum(1 for verdict in verdicts if verdict is None)
    return all(count_matches(rule, sure + extra) for extra in range(unsure + 1))


def number_format_code(number_format: ET.Element | None) -> str:
    """The format code one ``c:numFmt`` states."""
    return unqualified_attr(number_format, "formatCode", "")


def format_codes_match(actual: str, expected: Sequence[str], wanted: str) -> bool:
    """Whether a number format code satisfies a relation against its expectations.

    A format code names one way of showing a number, so every relation
    compares whole codes: ``0.0`` is not a fragment of the percentage
    ``0.0%``, it is a different format. Two codes are the same format when
    they show a value alike (:func:`~..rules_common.number_format_key`):
    LibreOffice respells the codes it saves, escaping the hyphens of
    ``yyyy-mm-dd`` as ``yyyy\\-mm\\-dd`` and a quoted unit ``#,##0"元"``
    as ``#,##0\\元``, and the recalculated copy a linked label or axis is
    read from is such a save. ``contains_all`` asks that the code be each of
    the expected codes, and ``absent`` that it be none of them.
    """
    if not expected or not wanted:
        return False
    key = number_format_key(actual)
    matches = [key == number_format_key(value) for value in expected]
    if wanted == "contains_all":
        return all(matches)
    if wanted == "absent":
        return not any(matches)
    return any(matches)


def flag_shown(holder: ET.Element | None, name: str) -> bool:
    """Whether a chart switch is present and turned on.

    This reads the switches every application takes as off when the file
    does not state them, such as a legend's or a data label's ``c:delete``;
    the ones Excel and LibreOffice read differently are read by
    :func:`chart_switch`, and an axis's ``c:delete`` by :func:`axis_drawn`.
    """
    switch = first_child(holder, name, ns=DRAWINGML_CHART_NS)
    if switch is None:
        return False
    return xsd_boolean_value(unqualified_attr(switch, "val", "1"))


def chart_switch(
    doc: OpenXmlPackage,
    holder: ET.Element | None,
    name: str,
    *,
    unstated: bool | None = None,
) -> bool | None:
    """Whether a chart switch Excel and LibreOffice read differently is on, or None when that cannot be told.

    These are ``c:smooth``, the label fields such as ``c:showVal``, a
    trendline's ``c:dispEq`` and ``c:dispRSqr``, and ``c:varyColors``. A
    switch stating its value is read as stated. One written without a
    ``val`` is on by the schema, as both read it, except in a workbook
    claiming Office 2007 (:func:`~..rules_common.office_2007_document`),
    where LibreOffice reads it off. ``unstated`` is what both read a switch
    the file leaves out as, for a switch they agree on (``c:varyColors``
    is off); otherwise an unstated switch is off in a workbook claiming
    Office 2007 and cannot be told in any other, where LibreOffice shows it
    and Excel does not.
    """
    switch = first_child(holder, name, ns=DRAWINGML_CHART_NS)
    office_2007 = office_2007_document(doc)
    if switch is None:
        if unstated is not None:
            return unstated
        return False if office_2007 else None
    stated = unqualified_attr(switch, "val", "")
    if not stated:
        return None if office_2007 else True
    return xsd_boolean_value(stated)


# ---------------------------------------------------------------------------
# Chart, plot, series and axis selectors
# ---------------------------------------------------------------------------

def chart_parts(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> Iterator[tuple[str, ET.Element]]:
    """The chart parts a rule speaks about, as paths and chartSpace roots.

    None where the charts in scope outgrow the seed's (:func:`charts_outgrow_seed`).
    """
    if charts_outgrow_seed(doc, rule):
        return
    for path in excel_chart_paths(doc, rule.params.get("sheet", "")):
        root = doc.xml(path)
        if root is not None and root.tag == f"{{{DRAWINGML_CHART_NS}}}chartSpace":
            yield path, root


def charts_outgrow_seed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the submission holds more charts in the rule's scope than its seed did, where the seed held one.

    Every chart in scope answers a chart rule, and the checks asking that a
    chart show something take any chart that does: a chart the submission
    adds beside the one a task is about -- a copy carrying the asked title,
    legend or type, a pixel wide or far off the sheet -- would earn the
    reward while the chart the task means is unchanged. So where the seed's
    scope held a chart, one more chart there leaves which chart the task
    means unsettled, and the rule answers neither way
    (:func:`~..rules_common.objects_outgrow_seed`, every chart answering,
    over :func:`scope_charts`). A chart of the seed kept -- moved, renamed,
    restyled, hidden -- is still one of them, and a chart the task adds to a
    scope whose seed held none is read as it is.
    """
    return objects_outgrow_seed(doc, lambda package: scope_charts(package, rule), closest=False)


def scope_charts(doc: OpenXmlPackage, rule: RuleDefinition) -> list[SeenObject]:
    """Every chart part a graphic frame places in the rule's scope, hidden frames included, once each.

    The scope is the sheet ``sheet`` names, read from its first spelling that
    names a sheet of the workbook, or every sheet when it names none. A frame
    in an ``mc:AlternateContent`` branch Excel passes over places nothing
    (:func:`~.ooxml.mce_shown_iter`).
    """
    names = texts(rule, "sheet")
    if names:
        named = next((path for name in names if (path := doc.excel_sheet_path(name))), None)
        sheet_paths = [named] if named else []
    else:
        sheet_paths = list(doc.excel_sheet_paths().values())
    found: list[str] = []
    for sheet_path in sheet_paths:
        for drawing_path in excel_sheet_drawing_paths(doc, sheet_path):
            root = doc.xml(drawing_path)
            relationships = doc.rels(drawing_path)
            for element in mce_shown_iter(root, "excel"):
                if element.tag not in CHART_REFERENCE_TAGS:
                    continue
                relationship = relationships.get(ns_attr(element, REL_NS, "id", "")) or {}
                path = relationship.get("path", "") if relationship.get("mode", "").lower() != "external" else ""
                if path and doc.has(path) and path not in found:
                    found.append(path)
    return [SeenObject(1, "chart") for _path in found]


def chart_spaces(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """The chartSpace root of each chart a rule speaks about."""
    for _path, root in chart_parts(doc, rule):
        yield root


def charts(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """The ``c:chart`` element of each chart a rule speaks about."""
    for root in chart_spaces(doc, rule):
        chart = first_child(root, "chart", ns=DRAWINGML_CHART_NS)
        if chart is not None:
            yield chart


def has_chart(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the rule's scope holds a chart at all."""
    return next(charts(doc, rule), None) is not None


def plots(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """Every typed plot element the charts in scope draw."""
    for chart in charts(doc, rule):
        yield from chart_plots(chart)


def chart_plots(chart: ET.Element) -> list[ET.Element]:
    """The typed plot elements of one chart, in the order it draws them."""
    plot_area = first_child(chart, "plotArea", ns=DRAWINGML_CHART_NS)
    return [
        element
        for element in child_elements(plot_area)
        if local_name(element.tag).endswith("Chart")
    ]


def named_sheet_missing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the rule names a sheet by ``sheet`` and no spelling it offers is a sheet of this workbook.

    Such a rule asks about charts that are nowhere to be read, so it answers
    no count, none included: a sheet removed together with its chart has not
    had the chart taken off it.
    """
    names = texts(rule, "sheet")
    return bool(names) and not any(doc.excel_sheet_path(name) for name in names)


def cell_values(doc: OpenXmlPackage, recalculated_doc: OpenXmlPackage | None) -> OpenXmlPackage:
    """The workbook the cells a chart names are read from.

    That is LibreOffice's recalculated copy of the submission when the scorer
    has one, so a cell a formula fills reads as what it computes: a library
    such as openpyxl saves a formula with no result. Without the copy the
    submission's own cells are read.
    """
    return recalculated_doc if recalculated_doc is not None else doc


def chart_series_elements(chart: ET.Element) -> list[tuple[ET.Element, ET.Element]]:
    """Every series of one chart, each with the plot that draws it, in the order they are written."""
    return [
        (plot, series)
        for plot in chart_plots(chart)
        for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)
    ]


LITERAL_DATA = ("numLit", "strLit")
"""The elements a series states literal data in, rather than naming cells."""


def series_literal(series: ET.Element) -> bool:
    """Whether a series states its values or its categories as literal data (see the module docstring)."""
    return any(
        local_name(source.tag) in LITERAL_DATA
        for kind in ("val", "cat")
        if (source := data_source(data_holder(series, kind))) is not None
    )


def chart_literal(chart: ET.Element) -> bool:
    """Whether one of a chart's series states literal data (:func:`series_literal`)."""
    return any(series_literal(series) for _plot, series in chart_series_elements(chart))


def plotting_order_stated_alike(chart: ET.Element) -> bool:
    """Whether a chart writes its series in the order its ``c:order`` numbers them.

    Excel plots, lists in the legend and counts the series of a chart in the
    order ``c:order`` gives them; LibreOffice takes them in the order they are
    written and renumbers them when it saves. A series written after one with
    a greater ``c:order`` is placed differently by the two, so which series is
    the n-th, and the order the legend lists them in, cannot be told. Series
    stating equal orders, or none, are taken in the order they are written.
    """
    stated = [
        number
        for _plot, series in chart_series_elements(chart)
        if (
            number := xsd_unsigned_int_value(
                unqualified_attr(first_child(series, "order", ns=DRAWINGML_CHART_NS), "val", "")
            )
        )
        is not None
    ]
    return all(earlier <= later for earlier, later in zip(stated, stated[1:]))


def series_told(chart: ET.Element, rule: RuleDefinition) -> bool:
    """Whether the series of one chart a rule names can be told at all.

    They cannot on a chart holding literal data (:func:`chart_literal`), and
    a ``series_index`` cannot be told on one whose series are written out of
    their ``c:order`` (:func:`plotting_order_stated_alike`).
    """
    if chart_literal(chart):
        return False
    return rule.integer("series_index", minimum=1) is None or plotting_order_stated_alike(chart)


def series_untold(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a chart in the rule's scope has series that cannot be told (:func:`series_told`).

    A rule asking that its series lack something cannot be satisfied then:
    a series that may be drawn differently does not answer for itself.
    """
    return any(not series_told(chart, rule) for chart in charts(doc, rule))


def plots_no_series(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a chart in the rule's scope plots no series at all.

    A chart whose series were all deleted shows no data labels and no
    trendlines, but not because they were taken off its series: a rule
    asking that its series lack something answers neither way there.
    """
    return any(not chart_series_elements(chart) for chart in charts(doc, rule))


def plotted_series(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    values: OpenXmlPackage | None = None,
) -> Iterator[tuple[ET.Element, ET.Element]]:
    """The series a rule speaks about, each with the plot that draws it.

    ``series_index`` counts across the whole chart, because a combination
    chart draws one list of series even though it splits it over two plots.
    A chart whose series cannot be told (:func:`series_told`) offers none.
    ``values`` is the workbook the series titles are read from
    (:func:`cell_values`), the submission when None.
    """
    for chart in charts(doc, rule):
        if series_told(chart, rule):
            yield from chart_selected_series(doc, rule, chart, values)


def chart_selected_series(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    chart: ET.Element,
    values: OpenXmlPackage | None = None,
) -> Iterator[tuple[ET.Element, ET.Element]]:
    """The series of one chart a rule speaks about, each with the plot that draws it."""
    index = rule.integer("series_index", minimum=1)
    name = rule.params.get("series_name", "")
    listed = chart_series_elements(chart)
    if index is not None:
        listed = listed[index - 1 : index]
    if name:
        named = named_series(doc, [series for _plot, series in listed], name, values)
        listed = [(plot, series) for plot, series in listed if any(series is item for item in named)]
    yield from listed


def chart_series(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    values: OpenXmlPackage | None = None,
) -> Iterator[ET.Element]:
    """The series a rule speaks about, in the order the charts plot them (:func:`plotted_series`)."""
    for _plot, series in plotted_series(doc, rule, values):
        yield series


def series_answers_to(
    doc: OpenXmlPackage,
    series: ET.Element,
    name: str,
    values: OpenXmlPackage | None = None,
) -> bool:
    """Whether a series could be the one a task named by its legend entry.

    A task may name only part of what the legend shows, and the legend may
    show more than the task wrote, so the series answers when its title and
    the named text overlap in either direction.
    """
    title = norm_key(series_title(doc, series, values))
    wanted = norm_key(name)
    return bool(title) and bool(wanted) and (wanted in title or title in wanted)


def named_series(
    doc: OpenXmlPackage,
    listed: Sequence[ET.Element],
    name: str,
    values: OpenXmlPackage | None = None,
) -> list[ET.Element]:
    """The series of a chart a task names by its legend entry.

    A series whose title is exactly the named text is the one meant, so
    when one is, only those answer: naming "Northeast" does not also pick
    the series "East". Otherwise every series overlapping the name answers
    (:func:`series_answers_to`).
    """
    wanted = norm_key(name)
    exact = [series for series in listed if wanted and norm_key(series_title(doc, series, values)) == wanted]
    return exact or [series for series in listed if series_answers_to(doc, series, name, values)]


def series_title(doc: OpenXmlPackage, series: ET.Element, values: OpenXmlPackage | None = None) -> str:
    """The title a chart's legend shows for one series, its cells read from ``values`` (:func:`series_data`).

    A title read from several cells shows their texts one after another.
    """
    return " ".join(series_data(doc, series, "tx", values))


def series_titles(doc: OpenXmlPackage, chart: ET.Element, values: OpenXmlPackage | None = None) -> list[str]:
    """The titles one chart's legend shows, in the order it plots them."""
    return [series_title(doc, series, values) for _plot, series in chart_series_elements(chart)]


# ---------------------------------------------------------------------------
# Plotted data
# ---------------------------------------------------------------------------

REFERENCE_AREA_RE = re.compile(
    r"(?:'((?:[^']|'')+)'|([^'!\[\]()]+))!"
    r"(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)"
)
"""One area of a chart formula: a sheet, quoted when its name needs it, and a
cell or a range on it. A workbook prefix or a defined name does not match."""


def data_holder(series: ET.Element, kind: str) -> ET.Element | None:
    """The element one series states one of its data sets in."""
    for name in DATA_HOLDERS.get(kind, (kind,)):
        holder = first_child(series, name, ns=DRAWINGML_CHART_NS)
        if holder is not None:
            return holder
    return None


REFERENCES = ("numRef", "strRef", "multiLvlStrRef")
"""The elements a data set names its cells in. Categories read from a range
several columns wide (or rows deep) are multi-level, which Excel and
LibreOffice state as a ``c:multiLvlStrRef``."""


def data_source(holder: ET.Element | None) -> ET.Element | None:
    """The reference, literal or value a data set is stated as."""
    return next(
        (
            child
            for child in child_elements(holder)
            if local_name(child.tag) in REFERENCES + ("numLit", "strLit", "v")
        ),
        None,
    )


def formula_areas(formula: str) -> list[str]:
    """The comma-separated areas of one chart formula, outer parentheses dropped."""
    text = formula.strip().lstrip("=").strip()
    if text.startswith("(") and text.endswith(")"):
        text = text[1:-1]
    areas: list[str] = []
    current: list[str] = []
    quoted = False
    for character in text:
        if character == "'":
            quoted = not quoted
        if character == "," and not quoted:
            areas.append("".join(current).strip())
            current = []
            continue
        current.append(character)
    areas.append("".join(current).strip())
    return areas


def formula_ranges(doc: OpenXmlPackage, formula: str) -> list[str]:
    """The areas one chart formula reads, each defined name replaced by its range.

    A name standing for anything but a list of ranges -- a constant, a
    formula such as OFFSET -- is left as it is written.
    """
    areas: list[str] = []
    for area in formula_areas(formula):
        target = formula_areas(excel_defined_name_target(doc, area))
        if all(REFERENCE_AREA_RE.fullmatch(part) for part in target):
            areas.extend(target)
        else:
            areas.append(area)
    return areas


def referenced_cells(
    doc: OpenXmlPackage,
    formula: str,
) -> list[tuple[str, str]] | None:
    """The worksheet cells one chart formula reads, in the order it plots them.

    A defined name reads the cells of the range it stands for. None means
    the formula does not name cells of this workbook one row or one column
    at a time -- a name standing for no range, another workbook, a block of
    several rows and columns, which is read as multi-level categories
    (:func:`referenced_levels`) -- so the caller has only the cache to go on.
    """
    cells: list[tuple[str, str]] = []
    for area in formula_ranges(doc, formula):
        block = area_block(doc, area)
        if block is None:
            return None
        sheet, columns, rows = block
        if len(columns) > 1 and len(rows) > 1:
            return None
        if len(cells) + len(columns) * len(rows) > MAX_REFERENCED_CELLS:
            return None
        cells.extend(
            (sheet, excel_address_from_coordinates(column, row))
            for row in rows
            for column in columns
        )
    return cells or None


def area_block(doc: OpenXmlPackage, area: str) -> tuple[str, range, range] | None:
    """The worksheet, columns and rows one area of a chart formula names, or None when it names no cells of this workbook."""
    match = REFERENCE_AREA_RE.fullmatch(area)
    if match is None:
        return None
    quoted, bare, span = match.groups()
    sheet = quoted.replace("''", "'") if quoted is not None else bare.strip()
    if doc.excel_sheet_path(sheet) is None:
        return None
    start, _, end = span.replace("$", "").partition(":")
    first_col, first_row = excel_cell_coordinates(start)
    last_col, last_row = excel_cell_coordinates(end or start)
    if min(first_col, first_row, last_col, last_row) <= 0:
        return None
    return (
        sheet,
        range(min(first_col, last_col), max(first_col, last_col) + 1),
        range(min(first_row, last_row), max(first_row, last_row) + 1),
    )


def referenced_levels(doc: OpenXmlPackage, formula: str) -> list[list[tuple[str, str]]] | None:
    """The worksheet cells a category formula reads as multi-level categories, point by point.

    A category range several columns wide and at least as many rows deep
    gives a point for each row and a level of labels for each column, the
    leftmost the outermost; one wider than it is deep gives a point for each
    column and a level for each row, the top one outermost. That is how
    Excel and LibreOffice read such a range, whether the file states it as
    a ``c:multiLvlStrRef`` or, as openpyxl writes it, as a ``c:numRef`` or
    ``c:strRef`` over the block. Each point lists its cells outermost first.
    None means the formula is not one such block of this workbook.
    """
    areas = formula_ranges(doc, formula)
    block = area_block(doc, areas[0]) if len(areas) == 1 else None
    if block is None:
        return None
    sheet, columns, rows = block
    if len(columns) < 2 or len(rows) < 2 or len(columns) * len(rows) > MAX_REFERENCED_CELLS:
        return None
    if len(rows) >= len(columns):
        return [[(sheet, excel_address_from_coordinates(column, row)) for column in columns] for row in rows]
    return [[(sheet, excel_address_from_coordinates(column, row)) for row in rows] for column in columns]


def level_labels(points: Sequence[Sequence[str]]) -> list[str]:
    """The label each point of multi-level categories shows, from the texts of its levels, outermost first.

    A point is named by its levels' texts joined by a space, outermost
    first, as a data label showing its category names it ("2023 Q1"). An
    outer level left blank belongs to the group the last text before it at
    that level began, which is how the axis draws the groups, and a new
    group begins every level inside it afresh.
    """
    groups: list[str] = []
    labels: list[str] = []
    for texts in points:
        *outer, inner = texts or [""]
        groups = (groups + [""] * len(outer))[: len(outer)]
        for depth, text in enumerate(outer):
            if text:
                groups[depth:] = [text] + [""] * (len(outer) - depth - 1)
        labels.append(" ".join(part for part in [*groups, inner] if part))
    return labels


def cached_point_texts(reference: ET.Element) -> dict[int, str]:
    """The values the cache beside one reference records, by point index.

    A ``c:multiLvlStrCache`` lists its levels innermost first, each point
    named as :func:`level_labels` names it.
    """
    found: dict[int, str] = {}
    for cache in child_elements(reference):
        name = local_name(cache.tag)
        if name == "multiLvlStrCache":
            levels = [cached_level(level) for level in reversed(child_elements(cache, "lvl", ns=DRAWINGML_CHART_NS))]
            indexes = sorted({index for level in levels for index in level})
            named = level_labels([[level.get(index, "") for level in levels] for index in indexes])
            for index, label in zip(indexes, named):
                found.setdefault(index, label)
        elif name in ("numCache", "strCache"):
            for index, text in cached_level(cache).items():
                found.setdefault(index, text)
    return found


def cached_level(holder: ET.Element) -> dict[int, str]:
    """The points one cache, or one level of a multi-level cache, records, by point index."""
    found: dict[int, str] = {}
    for position, point in enumerate(child_elements(holder, "pt", ns=DRAWINGML_CHART_NS)):
        index = xsd_unsigned_int_value(unqualified_attr(point, "idx", ""))
        found.setdefault(position if index is None else index, point_text(point))
    return found


TEXT_CELL_KINDS = ("s", "str", "inlineStr", "e")
"""The cell kinds a number reference cannot plot: text and errors."""


def reference_points(
    doc: OpenXmlPackage,
    reference: ET.Element,
    visible_only: bool = False,
    labels: bool = False,
) -> list[str]:
    """What one ``c:numRef``, ``c:strRef`` or ``c:multiLvlStrRef`` plots, point by point, gaps left out.

    Each point is the value its cell holds. A text reference shows a number
    the way the cell formats it (:func:`cell_label`). A number reference of values
    plots nothing for a cell holding text, a number typed as text included,
    or an error; ``labels`` (categories, titles) are shown as text whatever
    reference reads them, which is how LibreOffice reads a number reference
    over text cells, and a block of several rows and columns shows them as
    multi-level categories (:func:`referenced_levels`, :func:`level_labels`).
    With ``visible_only`` a cell in a hidden row or column is not plotted
    either (see :func:`plots_visible_only`).
    """
    formula = text_of_xml(first_child(reference, "f", ns=DRAWINGML_CHART_NS))
    levels = referenced_levels(doc, formula) if labels else None
    if levels is not None:
        named = level_labels([[cell_label(doc, sheet, address) for sheet, address in point] for point in levels])
        return [
            label
            for label, point in zip(named, levels)
            if label and not (visible_only and cell_hidden(doc, *point[-1]))
        ]
    cells = referenced_cells(doc, formula)
    if cells is None:
        cached = cached_point_texts(reference)
        return [cached[index] for index in sorted(cached)]
    textual = labels or local_name(reference.tag) != "numRef"
    shown: list[str] = []
    for sheet, address in cells:
        value = doc.excel_cell_raw_text(sheet, address)
        if not value or (visible_only and cell_hidden(doc, sheet, address)):
            continue
        if not textual and unqualified_attr(doc.excel_cell(sheet, address), "t", "n") in TEXT_CELL_KINDS:
            continue
        shown.append(cell_label(doc, sheet, address) if textual else value)
    return shown


def cell_label(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """The text one cell shows as a chart label: a number with a format of its own as :func:`formatted_label` reads it."""
    value = doc.excel_cell_raw_text(sheet, address)
    if value and formatted_number(doc, sheet, address):
        return formatted_label(doc, sheet, address, value)
    return value


def formatted_label(doc: OpenXmlPackage, sheet: str, address: str, stored: str) -> str:
    """The text a number cell with a format of its own shows as a label.

    A date or a time is rendered from the cell's format, as Excel and
    LibreOffice draw it from the cell. Any other format is read as the text
    caches of the charts of ``doc``, the workbook the cell is read from,
    record it (:func:`cached_cell_labels`): that is LibreOffice's
    recalculated copy when the scorer has one, whose caches are what
    LibreOffice drew from those cells when it saved the copy. The cache
    beside the submitted reference is not read for it, since a library that
    reformats the cells leaves that as the last application to save drew
    them. A cell no text cache records shows the number it stores.
    """
    number = finite_float_text(stored)
    section = excel_number_format_sections(excel_cell_number_format(doc, sheet, address))[0]
    if number is not None and excel_number_format_kind(section) in ("date", "time"):
        rendered = excel_serial_date_text(number, section, doc._excel_date1904())
        if rendered:
            return rendered
    return cached_cell_labels(doc).get((sheet.casefold(), address), stored)


_CELL_LABELS: weakref.WeakKeyDictionary[OpenXmlPackage, dict[tuple[str, str], str]] = weakref.WeakKeyDictionary()
"""Each open workbook's chart labels by cell (:func:`cached_cell_labels`), read once."""


def cached_cell_labels(doc: OpenXmlPackage) -> dict[tuple[str, str], str]:
    """The text the charts of a workbook record each cell they label as, by (case-folded sheet, address).

    A ``c:strCache`` records each point of its reference as the application
    that saved the workbook drew it, and each ``c:lvl`` of a
    ``c:multiLvlStrCache`` one level of multi-level categories. A cache with
    a point for every cell its formula reads is matched to those cells one
    for one; LibreOffice leaves out of it the cells its chart does not plot
    because the worksheet hides them (:func:`chart_plots_visible_only`), so
    a cache with as many points as the chart plots cells is matched to
    those. A cache matching neither is not read.
    """
    if doc in _CELL_LABELS:
        return _CELL_LABELS[doc]
    found: dict[tuple[str, str], str] = {}
    for path in excel_chart_paths(doc):
        chart = first_child(doc.xml(path), "chart", ns=DRAWINGML_CHART_NS)
        visible_only = chart_plots_visible_only(chart)
        for reference in descendants(chart, "strRef") + descendants(chart, "multiLvlStrRef"):
            formula = text_of_xml(first_child(reference, "f", ns=DRAWINGML_CHART_NS))
            single = first_child(reference, "strCache", ns=DRAWINGML_CHART_NS)
            multiple = first_child(reference, "multiLvlStrCache", ns=DRAWINGML_CHART_NS)
            if single is not None:
                points = [[cell] for cell in referenced_cells(doc, formula) or []]
                levels = [cached_level(single)]
                cache = single
            elif multiple is not None:
                points = referenced_levels(doc, formula) or []
                levels = [cached_level(level) for level in reversed(child_elements(multiple, "lvl", ns=DRAWINGML_CHART_NS))]
                cache = multiple
            else:
                continue
            count = xsd_unsigned_int_value(
                unqualified_attr(first_child(cache, "ptCount", ns=DRAWINGML_CHART_NS), "val", "")
            )
            shown = [point for point in points if not (visible_only and cell_hidden(doc, *point[-1]))]
            matched = points if count == len(points) else shown if count == len(shown) else []
            for index, point in enumerate(matched):
                for (sheet, address), level in zip(point, levels):
                    if level.get(index):
                        found.setdefault((sheet.casefold(), address), level[index])
    _CELL_LABELS[doc] = found
    return found


def cell_hidden(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Whether a cell sits in a hidden row or a hidden column."""
    column, row = excel_cell_coordinates(address)
    hidden_rows, hidden_columns = sheet_hidden_lines(doc, sheet)
    return hidden_rows(row) or any(first <= column <= last for first, last in hidden_columns)


_HIDDEN_LINES: weakref.WeakKeyDictionary[
    OpenXmlPackage, dict[str, tuple[Callable[[int], bool], tuple[tuple[int, int], ...]]]
] = weakref.WeakKeyDictionary()
"""Each open workbook's hidden rows and hidden column spans, by worksheet, read once."""


def sheet_hidden_lines(
    doc: OpenXmlPackage,
    sheet: str,
) -> tuple[Callable[[int], bool], tuple[tuple[int, int], ...]]:
    """Whether each row of one worksheet is hidden, and the column spans it hides as (first, last).

    A row the worksheet has no element for is hidden as the sheet's
    default says (:func:`~.excel_dom.excel_unlisted_rows_hidden`).
    """
    cached = _HIDDEN_LINES.setdefault(doc, {})
    if sheet not in cached:
        elements = excel_row_elements(doc, sheet)
        hidden = frozenset(number for number, element in elements.items() if excel_row_hidden(element))
        unlisted_hidden = excel_unlisted_rows_hidden(doc, sheet)

        def rows(number: int) -> bool:
            return number in hidden or (unlisted_hidden and number not in elements)

        columns = tuple(
            (first, last)
            for column in descendants(doc.excel_sheet_root(sheet), "col")
            if excel_row_hidden(column)
            and (first := xsd_unsigned_int_value(unqualified_attr(column, "min", ""))) is not None
            and (last := xsd_unsigned_int_value(unqualified_attr(column, "max", ""))) is not None
        )
        cached[sheet] = (rows, columns)
    return cached[sheet]


_SERIES_CHARTS: weakref.WeakKeyDictionary[OpenXmlPackage, dict[int, ET.Element]] = weakref.WeakKeyDictionary()
"""Each open workbook's series, by identity, with the ``c:chart`` plotting each."""


def plots_visible_only(doc: OpenXmlPackage, series: ET.Element) -> bool:
    """Whether the chart plotting a series plots only the cells the worksheet shows (:func:`chart_plots_visible_only`)."""
    found = _SERIES_CHARTS.setdefault(doc, {})
    if id(series) not in found:
        for path in excel_chart_paths(doc):
            chart = first_child(doc.xml(path), "chart", ns=DRAWINGML_CHART_NS)
            for element in descendants(chart, "ser"):
                found.setdefault(id(element), chart)
    return chart_plots_visible_only(found.get(id(series)))


def chart_plots_visible_only(chart: ET.Element | None) -> bool:
    """Whether one ``c:chart`` plots only the cells the worksheet shows.

    That is ``c:plotVisOnly``, "Show data in hidden rows and columns"
    cleared, which is on unless the chart turns it off: Excel, LibreOffice
    and openpyxl all write it on, and the schema's default is on. A row
    hidden by hand, by a filter or by a collapsed outline then drops out of
    the chart.
    """
    switch = first_child(chart, "plotVisOnly", ns=DRAWINGML_CHART_NS)
    return switch is None or xsd_boolean_value(unqualified_attr(switch, "val", "1"))


def formatted_number(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Whether a cell holds a number it shows through a format of its own."""
    cell = doc.excel_cell(sheet, address)
    if cell is None or unqualified_attr(cell, "t", "n") != "n":
        return False
    code = excel_cell_number_format(doc, sheet, address)
    return code.strip().lower() not in ("", "general")


def series_data(
    doc: OpenXmlPackage,
    series: ET.Element,
    kind: str,
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """What one series of ``doc`` plots for one of its data sets, point by point.

    The cells its formulas name are read from ``values`` (:func:`cell_values`),
    the submission when None. Its values and categories leave out the cells
    the chart does not plot because the worksheet hides them
    (:func:`plots_visible_only`); its title is drawn from its cell whether
    that is hidden or not.
    """
    source = data_source(data_holder(series, kind))
    if source is None:
        return []
    name = local_name(source.tag)
    if name in REFERENCES:
        return reference_points(
            values if values is not None else doc,
            source,
            kind != "tx" and plots_visible_only(doc, series),
            labels=kind in ("cat", "tx"),
        )
    if name == "v":
        return [text_of_xml(source)]
    return [point_text(point) for point in child_elements(source, "pt", ns=DRAWINGML_CHART_NS)]


def point_text(point: ET.Element) -> str:
    """The value one cached or literal point holds."""
    return text_of_xml(first_child(point, "v", ns=DRAWINGML_CHART_NS))


def plotted_numbers(
    doc: OpenXmlPackage,
    series: ET.Element,
    kind: str,
    values: OpenXmlPackage | None = None,
) -> list[float]:
    """The numbers one series plots for one of its data sets (:func:`series_data`)."""
    numbers = [finite_float_text(value) for value in series_data(doc, series, kind, values)]
    return [number for number in numbers if number is not None]


def point_count(doc: OpenXmlPackage, series: ET.Element) -> int:
    """How many points one series plots, gaps included."""
    source = data_source(data_holder(series, "val"))
    if source is None:
        return 0
    if local_name(source.tag) in ("numRef", "strRef"):
        cells = referenced_cells(
            doc, text_of_xml(first_child(source, "f", ns=DRAWINGML_CHART_NS))
        )
        if cells is not None:
            return len(cells)
        cached = cached_point_texts(source)
        return min(max(cached) + 1, MAX_REFERENCED_CELLS) if cached else 0
    return len(child_elements(source, "pt", ns=DRAWINGML_CHART_NS))


def data_reference(series: ET.Element, kind: str) -> str:
    """The cell range one series reads one of its data sets from."""
    source = data_source(data_holder(series, kind))
    return text_of_xml(first_child(source, "f", ns=DRAWINGML_CHART_NS))


# ---------------------------------------------------------------------------
# Axes and titles
# ---------------------------------------------------------------------------

def chart_axis_elements(chart: ET.Element) -> list[ET.Element]:
    """The axis elements one chart's plot area states."""
    plot_area = first_child(chart, "plotArea", ns=DRAWINGML_CHART_NS)
    return [axis for axis in child_elements(plot_area) if local_name(axis.tag) in AXIS_ELEMENTS]


def axis_id(element: ET.Element | None) -> str:
    """The ``c:axId`` one axis states, or one plot lists."""
    return unqualified_attr(first_child(element, "axId", ns=DRAWINGML_CHART_NS), "val", "")


def plot_axis_ids(plot: ET.Element) -> list[str]:
    """The axes one plot measures its series against, in the order it lists them."""
    return [
        unqualified_attr(reference, "val", "")
        for reference in child_elements(plot, "axId", ns=DRAWINGML_CHART_NS)
    ]


def axis_roles(chart: ET.Element) -> dict[str, str]:
    """Which role, ``category`` or ``value``, each axis of one chart plays.

    The plot that uses an axis decides: a category or date axis carries the
    categories and a value axis the numbers, wherever the chart draws them. A
    scatter or bubble plot measures both of its axes in numbers and lists the
    one its X values run along first, so that one answers as its category
    axis. Only an axis no plot settles falls back to where it is drawn, the
    horizontal value axis then being taken for the X axis.
    """
    axes = {axis_id(axis): axis for axis in chart_axis_elements(chart)}
    roles: dict[str, str] = {}
    for plot in chart_plots(chart):
        listed = [value for value in plot_axis_ids(plot) if value in axes]
        if local_name(plot.tag) in XY_PLOTS:
            numeric = [value for value in listed if local_name(axes[value].tag) == "valAx"]
            if len(numeric) == 2:
                roles.setdefault(numeric[0], "category")
                roles.setdefault(numeric[1], "value")
            continue
        for value in listed:
            role = element_axis_role(axes[value])
            if role:
                roles.setdefault(value, role)
    for value, axis in axes.items():
        if value in roles:
            continue
        role = element_axis_role(axis)
        if role == "value":
            position = unqualified_attr(
                first_child(axis, "axPos", ns=DRAWINGML_CHART_NS), "val", ""
            )
            role = "category" if position in HORIZONTAL_POSITIONS else "value"
        if role:
            roles[value] = role
    return roles


def axis_drawn(doc: OpenXmlPackage, axis: ET.Element) -> bool | None:
    """Whether an axis is drawn rather than deleted, or None when that cannot be told.

    A ``c:delete`` the axis states is read as :func:`chart_switch` reads a
    switch: one without a ``val`` deletes the axis, except that LibreOffice
    keeps it in a workbook claiming Office 2007. An axis stating no
    ``c:delete`` at all is drawn in a workbook claiming Office 2007
    (:func:`~..rules_common.office_2007_document`), whose default for the
    switch left out is off, as LibreOffice also reads it there: that is how
    xlsxwriter writes every axis it shows. Elsewhere such an axis, which is
    how openpyxl 3.1 writes every axis, is hidden by Excel and drawn by
    LibreOffice, so nothing settles it. Both write the switch out on every
    save.
    """
    if first_child(axis, "delete", ns=DRAWINGML_CHART_NS) is None:
        return True if office_2007_document(doc) else None
    deleted = chart_switch(doc, axis, "delete")
    return None if deleted is None else not deleted


def element_axis_role(axis: ET.Element) -> str:
    """The role an axis element plays in a plot that has one of each."""
    name = local_name(axis.tag)
    if name in ("catAx", "dateAx"):
        return "category"
    return "value" if name == "valAx" else ""


def chart_axes(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """The axes a rule speaks about."""
    for _chart, axis in charted_axes(doc, rule):
        yield axis


def charted_axes(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[tuple[ET.Element, ET.Element]]:
    """The axes a rule speaks about, each with the ``c:chart`` it belongs to."""
    wanted = choice(rule, "axis", AXES)
    if rule.params.get("axis") and not wanted:
        return
    for chart in charts(doc, rule):
        roles = axis_roles(chart)
        for axis in chart_axis_elements(chart):
            if not wanted or roles.get(axis_id(axis)) == wanted:
                yield chart, axis


def chart_title(chart: ET.Element) -> ET.Element | None:
    """The title one chart shows, or None when it shows none.

    ``c:autoTitleDeleted`` records that the title a chart would make up for
    itself was removed; a title the chart states is drawn whatever the flag
    says, so only its absence means there is none.
    """
    return first_child(chart, "title", ns=DRAWINGML_CHART_NS)


def drawn_text(element: ET.Element | None) -> str:
    """The text a DrawingML text body shows, one line per paragraph or line break.

    Joining the runs of two paragraphs straight together would make one word
    of the last word of the first line and the first word of the next, which
    the reader sees on separate lines.
    """
    lines: list[str] = []
    for paragraph in descendants(element, "p"):
        if paragraph.tag != f"{{{DRAWINGML_NS}}}p":
            continue
        lines.append("".join(
            "\n" if node.tag == f"{{{DRAWINGML_NS}}}br" else node.text or ""
            for node in paragraph.iter()
            if node.tag in (f"{{{DRAWINGML_NS}}}t", f"{{{DRAWINGML_NS}}}br")
        ))
    return "\n".join(lines) if lines else text_of_xml(element)


def title_text(doc: OpenXmlPackage, title: ET.Element | None) -> str:
    """The text one chart or axis title shows, whether typed in or read from a cell.

    A title read from a cell shows the cell's text; the formula naming the
    cell is not shown. A title stating no text of its own reads as "" here;
    what the applications draw in it is :func:`title_readings`' and
    :func:`axis_title_readings`' to say.
    """
    holder = first_child(title, "tx", ns=DRAWINGML_CHART_NS)
    rich = first_child(holder, "rich", ns=DRAWINGML_CHART_NS)
    if rich is not None:
        return drawn_text(rich)
    reference = first_child(holder, "strRef", ns=DRAWINGML_CHART_NS)
    return " ".join(reference_points(doc, reference)) if reference is not None else ""


def title_states_text(title: ET.Element) -> bool:
    """Whether a title states text of its own, typed in (``c:rich``) or read from a cell (``c:strRef``)."""
    holder = first_child(title, "tx", ns=DRAWINGML_CHART_NS)
    return any(first_child(holder, name, ns=DRAWINGML_CHART_NS) is not None for name in ("rich", "strRef"))


CHART_TITLE_PLACEHOLDERS = ("Chart Title", "图表标题")
"""The text a chart title stated without any shows when no single named series lends it one.

Excel and LibreOffice both draw the placeholder, Excel in the language of its
user interface, which the file does not record; the title is read once in
English and once in Chinese, so only what holds either way answers."""

AXIS_TITLE_PLACEHOLDERS = ("Axis Title", "坐标轴标题")
"""The text an axis title stated without any shows, read as :data:`CHART_TITLE_PLACEHOLDERS` is."""

TITLE_READERS = tuple(
    (application, language)
    for application in ("excel", "libreoffice")
    for language in range(len(CHART_TITLE_PLACEHOLDERS))
)
"""Each way a chart's titles may be drawn: by Excel or by LibreOffice, with the
placeholders of one interface language. :func:`title_readings` and
:func:`axis_title_readings` give one text per way, in this order, so the
titles of one chart can be read together, as one application draws them."""


def recorded_series_title(series: ET.Element) -> str:
    """The title one series records for itself, which LibreOffice names a chart's automatic title after.

    LibreOffice makes up a chart's automatic title when it opens the file,
    from the text the single series' title records beside its formula
    (``c:strCache``) or states outright (``c:v``), not from the cell: a
    record older than the cell gives the old name, and a reference recording
    nothing, which is how openpyxl writes every series title, gives none.
    """
    source = data_source(first_child(series, "tx", ns=DRAWINGML_CHART_NS))
    if source is None:
        return ""
    if local_name(source.tag) == "v":
        return text_of_xml(source)
    cached = cached_point_texts(source)
    return " ".join(cached[index] for index in sorted(cached))


def title_readings(doc: OpenXmlPackage, chart: ET.Element, values: OpenXmlPackage) -> list[str]:
    """The text one chart's title shows, once for each way it may be drawn (:data:`TITLE_READERS`).

    A title the chart states shows its own text (:func:`title_text`), its
    cells read from ``values``. A title stated with no text -- the
    ``c:title`` Excel writes for the title it makes up -- is drawn with the
    name of the series when the chart plots a single named one, and with
    the placeholder otherwise (:data:`CHART_TITLE_PLACEHOLDERS`): Excel
    takes the name from the series' cell, LibreOffice from what the series
    records (:func:`recorded_series_title`). A chart stating none, whose
    ``c:autoTitleDeleted`` does not hide its automatic title, is given one
    by Excel when it plots a single series with a name -- that name. Excel
    takes the flag left out as false and LibreOffice as true, except in a
    workbook claiming Office 2007 (:func:`~..rules_common.office_2007_document`);
    so LibreOffice makes the title up, from the recorded name and only when
    there is one, where the flag is stated false or the workbook claims
    Office 2007, and draws none otherwise.
    """
    stated = chart_title(chart)
    if stated is not None and title_states_text(stated):
        return [title_text(values, stated)] * len(TITLE_READERS)
    if stated is None and flag_shown(chart, "autoTitleDeleted"):
        return [""] * len(TITLE_READERS)
    listed = chart_series_elements(chart)
    single = listed[0][1] if len(listed) == 1 else None
    names = {
        "excel": series_title(doc, single, values) if single is not None else "",
        "libreoffice": recorded_series_title(single) if single is not None else "",
    }
    if stated is None and not (
        first_child(chart, "autoTitleDeleted", ns=DRAWINGML_CHART_NS) is not None or office_2007_document(doc)
    ):
        names["libreoffice"] = ""
    return [
        names[application]
        if normalize_text(names[application]) or stated is None
        else CHART_TITLE_PLACEHOLDERS[language]
        for application, language in TITLE_READERS
    ]


def axis_title_readings(doc: OpenXmlPackage, axis: ET.Element) -> list[str]:
    """The text one axis's title shows, once for each way it may be drawn (:data:`TITLE_READERS`).

    An axis stating no ``c:title`` shows none. A title stating text shows it
    (:func:`title_text`); one stated without text is drawn with the
    placeholder (:data:`AXIS_TITLE_PLACEHOLDERS`) by Excel and LibreOffice
    alike.
    """
    stated = first_child(axis, "title", ns=DRAWINGML_CHART_NS)
    if stated is None:
        return [""] * len(TITLE_READERS)
    if title_states_text(stated):
        return [title_text(doc, stated)] * len(TITLE_READERS)
    return [AXIS_TITLE_PLACEHOLDERS[language] for _application, language in TITLE_READERS]


def shown_chart_elements(element: ET.Element | None) -> list[ET.Element]:
    """Every element of one chart but those of the series a chart filter hides.

    Excel keeps a series unticked in the chart filter inside a
    ``c15:filtered...Series`` extension, which the chart does not draw.
    """
    if element is None or element.tag.startswith(f"{{{C15_NS}}}filtered"):
        return []
    found = [element]
    for child in element:
        found.extend(shown_chart_elements(child))
    return found


def chart_texts(
    doc: OpenXmlPackage,
    path: str,
    root: ET.Element,
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """Everything one chart renders as text, once for each way it may be drawn.

    That is its titles -- the chart's and each axis's --, the series titles,
    category labels and numbers it plots, the text typed into a point's
    label, a trendline's label or a display unit's label, and the text of
    any shape drawn on top of it, which is where a chart sheet keeps a
    caption the chart itself has no room for. The formulas naming the cells
    it plots are not drawn anywhere on the chart, so they are not its text.
    A point label that may or may not be drawn (:func:`typed_label_texts`)
    gives two readings, one without its text and one with it. The titles are
    read as each application draws them (:func:`title_readings`,
    :func:`axis_title_readings`), a title stated without text showing its
    placeholder, and each way of drawing them gives its own readings.

    Categories and series titles are labels, read as the axis and the
    legend show them whatever reference reads them (:func:`reference_points`):
    a number reference over text cells, which is how openpyxl writes
    categories, shows the text, a date shows as its format draws it, and
    categories read from several columns name each point by its levels
    (:func:`level_labels`).
    The cells the chart names are read from ``values``, the recalculated
    copy of the workbook when there is one, so a title a formula computes
    reads as the text it computes; everything else is read from ``doc``.
    """
    values = values if values is not None else doc
    chart = first_child(root, "chart", ns=DRAWINGML_CHART_NS)
    shown = shown_chart_elements(chart)

    def elements(name: str) -> list[ET.Element]:
        return [element for element in shown if element.tag == f"{{{DRAWINGML_CHART_NS}}}{name}"]

    labelled = {
        id(source)
        for holder in elements("cat") + elements("tx")
        if (source := data_source(holder)) is not None
    }
    parts: list[str] = []
    for reference in elements("strRef") + elements("numRef") + elements("multiLvlStrRef"):
        parts.extend(reference_points(values, reference, labels=id(reference) in labelled))
    for literal in elements("strLit") + elements("numLit"):
        parts.extend(
            point_text(point) for point in child_elements(literal, "pt", ns=DRAWINGML_CHART_NS)
        )
    unsure: list[str] = []
    if chart is not None:
        parts.extend(series_titles(values, chart))
        drawn, unsure = typed_label_texts(doc, chart)
        parts.extend(drawn)
    for label in elements("trendlineLbl") + elements("dispUnitsLbl"):
        holder = first_child(label, "tx", ns=DRAWINGML_CHART_NS)
        rich = first_child(holder, "rich", ns=DRAWINGML_CHART_NS)
        if rich is not None:
            parts.append(drawn_text(rich))
    for shapes_path in excel_related_xml_paths(doc, path, "chartUserShapes"):
        parts.append(drawn_text(doc.xml(shapes_path)))
    titles = (
        zip(title_readings(doc, chart, values), *(axis_title_readings(values, axis) for axis in chart_axis_elements(chart)))
        if chart is not None
        else [()]
    )
    readings = [
        [*drawn_titles, *parts, *extra]
        for drawn_titles in dict.fromkeys(titles)
        for extra in ([[], unsure] if unsure else [[]])
    ]
    return ["\n".join(part for part in reading if part) for reading in readings]


# ---------------------------------------------------------------------------
# Data labels
# ---------------------------------------------------------------------------

def series_labels(plot: ET.Element, series: ET.Element) -> ET.Element | None:
    """The label settings one series shows its points with.

    A series that states its own ``c:dLbls`` shows those; one that states
    none takes the settings its plot states for every series, which is where
    a chart-wide "show data labels" is written.
    """
    own = first_child(series, "dLbls", ns=DRAWINGML_CHART_NS)
    return own if own is not None else first_child(plot, "dLbls", ns=DRAWINGML_CHART_NS)


def label_field_on(doc: OpenXmlPackage, holder: ET.Element | None, name: str) -> bool | None:
    """Whether a label group or one point's label switches one field on, or None when that cannot be told.

    The fields are ``c:showVal``, ``c:showCatName`` and the rest, read by
    :func:`chart_switch`: a field the label does not state is off in a
    workbook claiming Office 2007 and cannot be told elsewhere. A point's
    label does not take an unstated field from its group.
    """
    return chart_switch(doc, holder, name)


def field_applies(plot: ET.Element, name: str) -> bool:
    """Whether a plot can show one label field at all (see :data:`LABEL_FIELD_PLOTS`)."""
    return local_name(plot.tag) in LABEL_FIELD_PLOTS.get(name, (local_name(plot.tag),))


def labels_show(
    doc: OpenXmlPackage,
    labels: ET.Element | None,
    name: str,
    plot: ET.Element,
    series: ET.Element,
) -> bool | None:
    """Whether a series' label group shows one field, which a deleted group never does; None when that cannot be told.

    The group draws only on the points :func:`group_labels_a_point` finds it
    labelling, so one every point overrides shows nothing.
    """
    if (
        labels is None
        or flag_shown(labels, "delete")
        or not field_applies(plot, name)
        or not group_labels_a_point(doc, series, labels)
    ):
        return False
    return label_field_on(doc, labels, name)


def group_labels_a_point(doc: OpenXmlPackage, series: ET.Element, labels: ET.Element) -> bool:
    """Whether a label group labels one of a series' points itself.

    A point with its own ``c:dLbl`` is labelled by that label alone, deleted
    or blank as it may be, so the group answers only for the points without
    one (:func:`group_label_points`). A series whose points cannot be counted
    leaves the group answering.
    """
    count = point_count(doc, series)
    return not count or bool(group_label_points(labels, count))


def group_label_points(labels: ET.Element, count: int) -> set[int]:
    """The zero-based points of ``count`` that a label group labels, those without a ``c:dLbl`` of their own."""
    return set(range(count)) - own_label_points(labels)


def own_label_points(labels: ET.Element | None) -> set[int]:
    """The zero-based points a label group gives a ``c:dLbl`` of their own."""
    indexes = (point_label_index(label) for label in point_labels(labels))
    return {index for index in indexes if index is not None}


def point_label_index(label: ET.Element) -> int | None:
    """The zero-based point one ``c:dLbl`` labels, or None when it names none."""
    return xsd_unsigned_int_value(unqualified_attr(first_child(label, "idx", ns=DRAWINGML_CHART_NS), "val", ""))


def any_shown(verdicts: Sequence[bool | None]) -> bool | None:
    """Whether one of several things is shown: yes when one is, no when none can be, else None."""
    if True in verdicts:
        return True
    return None if None in verdicts else False


def labels_visible(
    doc: OpenXmlPackage,
    labels: ET.Element | None,
    plot: ET.Element,
    series: ET.Element,
) -> bool | None:
    """Whether a series' label group shows its points' labels at all; None when that cannot be told."""
    return any_shown([labels_show(doc, labels, name, plot, series) for name in LABEL_CONTENT.values()])


def point_label_visible(doc: OpenXmlPackage, label: ET.Element, plot: ET.Element) -> bool | None:
    """Whether one point's own ``c:dLbl`` draws a label; None when that cannot be told.

    A point's label stands in for its group's, and its fields are read the
    way a group's are (:func:`label_field_on`).
    """
    if flag_shown(label, "delete"):
        return False
    return any_shown([point_label_shows(doc, label, name, plot) for name in LABEL_CONTENT.values()])


def point_label_shows(doc: OpenXmlPackage, label: ET.Element, name: str, plot: ET.Element) -> bool | None:
    """Whether one point's own ``c:dLbl`` shows one field; None when that cannot be told."""
    if flag_shown(label, "delete") or not field_applies(plot, name):
        return False
    return label_field_on(doc, label, name)


def point_labels(labels: ET.Element | None) -> list[ET.Element]:
    """The ``c:dLbl`` of each point a label group gives a label of its own."""
    return child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS)


def series_labels_visible(
    doc: OpenXmlPackage,
    labels: ET.Element | None,
    plot: ET.Element,
    series: ET.Element,
) -> bool | None:
    """Whether a series draws a label on any of its points; None when that cannot be told.

    Its label group (:func:`labels_visible`) labels every point without a
    label of its own, and a point's own ``c:dLbl`` that draws a label
    (:func:`point_label_visible`) labels that point whatever the group shows:
    "label one point" is stored as a group with every field off and one
    point's label with a field on. LibreOffice draws such a point's label
    even when the group is deleted.
    """
    return any_shown(
        [labels_visible(doc, labels, plot, series)]
        + [point_label_visible(doc, label, plot) for label in point_labels(labels)]
    )


def series_labels_show(
    doc: OpenXmlPackage,
    labels: ET.Element | None,
    name: str,
    plot: ET.Element,
    series: ET.Element,
) -> bool | None:
    """Whether a series shows one label field on any of its points; None when that cannot be told.

    That is its label group's field (:func:`labels_show`) or the field of a
    point's own label (:func:`point_label_shows`), as
    :func:`series_labels_visible` reads them.
    """
    return any_shown(
        [labels_show(doc, labels, name, plot, series)]
        + [point_label_shows(doc, label, name, plot) for label in point_labels(labels)]
    )


def typed_label_texts(doc: OpenXmlPackage, chart: ET.Element) -> tuple[list[str], list[str]]:
    """The text typed into the point labels one chart draws, and into those it may draw.

    A point's ``c:dLbl`` may replace what its label shows with text of its
    own, ``c:tx/c:rich``; a label that is deleted or shows no field is not
    drawn, and neither is its text. The second list holds the text of the
    labels whose fields cannot be told (:func:`point_label_visible`).
    """
    drawn: list[str] = []
    unsure: list[str] = []
    for plot in chart_plots(chart):
        for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS):
            labels = series_labels(plot, series)
            for label in child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS):
                holder = first_child(label, "tx", ns=DRAWINGML_CHART_NS)
                rich = first_child(holder, "rich", ns=DRAWINGML_CHART_NS)
                if rich is None:
                    continue
                visible = point_label_visible(doc, label, plot)
                if visible is not False:
                    (drawn if visible else unsure).append(drawn_text(rich))
    return drawn, unsure


def label_position(plot: ET.Element, labels: ET.Element) -> str:
    """Where a label group puts its labels, or "" when that cannot be told.

    A group stating no ``c:dLblPos`` is drawn at its plot's default place,
    which LibreOffice writes back on save: outside the end of a clustered
    bar, in the centre of a stacked one, right of a line or scatter point,
    and at the best fit for a pie slice.
    """
    stated = unqualified_attr(first_child(labels, "dLblPos", ns=DRAWINGML_CHART_NS), "val", "")
    if stated:
        return stated
    name = local_name(plot.tag)
    if name == "barChart":
        grouping = unqualified_attr(first_child(plot, "grouping", ns=DRAWINGML_CHART_NS), "val", "")
        return "outEnd" if grouping in ("", "clustered") else "ctr"
    if name in ("lineChart", "scatterChart"):
        return "r"
    if name in ("pieChart", "pie3DChart", "ofPieChart"):
        return "bestFit"
    return ""


def names_one_series(rule: RuleDefinition) -> bool:
    """Whether a rule narrows itself to a single series."""
    return bool(rule.params.get("series_name")) or rule.integer(
        "series_index",
        minimum=1,
    ) is not None


def shape_properties(holder: ET.Element | None) -> ET.Element | None:
    """The shape properties of a chart object, which carry its fill and line."""
    return first_child(holder, "spPr", ns=DRAWINGML_CHART_NS)


def line_drawn(holder: ET.Element | None) -> bool:
    """Whether a chart line with these shape properties is drawn.

    A line that states no outline at all is drawn with the one its chart
    style supplies, so only an explicit ``a:noFill`` hides it.
    """
    line = first_child(shape_properties(holder), "ln", ns=DRAWINGML_NS)
    return line is None or first_child(line, "noFill", ns=DRAWINGML_NS) is None


# ---------------------------------------------------------------------------
# Colour and fill
# ---------------------------------------------------------------------------

def colors_of(holder: ET.Element | None) -> list[ET.Element]:
    """The colour elements one fill, line or effect states."""
    return (
        descendants(holder, "srgbClr")
        + descendants(holder, "schemeClr")
        + descendants(holder, "sysClr")
        + descendants(holder, "prstClr")
    )


def color_matches(
    color: ET.Element,
    expected: str,
    luminance: float | None,
    theme: ET.Element | None,
) -> bool:
    """Whether one colour element is the colour a task asked for.

    A task names either an RGB value or a theme colour, and it may ask for
    that colour lightened or darkened by a percentage, which the file records
    as a luminance modulation and offset. Asked without a step, the colour
    is the one the chart paints: a theme colour is resolved through the
    workbook's ``theme`` (:func:`drawing_color_rgb`) with any step applied,
    so a swatch picked from the theme answers to the hex it shows, and a
    theme colour asked for answers to the hex the theme gives it
    (:func:`~.excel_dom.theme_color_rgb`), as a LibreOffice save writes a
    fill back and a script typing the hex writes it. Asked with a step, the
    colour the step starts from is compared and the step is checked on its
    own; a colour painted some other way answers when the hex it paints is
    the asked colour with the step applied (:func:`stepped_color_rgb`), as a
    swatch saved as a plain RGB value is.
    """
    stated = unqualified_attr(color, "val", "")
    named = local_name(color.tag) == "schemeClr" and norm_key(stated) == norm_key(expected)
    if luminance is None:
        rgb, derived = drawing_color_rgb(color, theme)
        tolerance = TINTED_COLOR_CHANNEL_TOLERANCE if derived else 0
        return (
            compare_color(rgb, expected, channel_tolerance=tolerance)
            or compare_color(rgb, theme_color_rgb(expected, theme), channel_tolerance=tolerance)
            or (named and not derived)
        )
    # The step's starting colour, with the transforms left off: a preset
    # colour's name is resolved through the DrawingML preset table, not read
    # as the CSS colour of the same name, so only an RGB value is compared as
    # it is written.
    base, _ = drawing_color_rgb(ET.Element(color.tag, color.attrib), theme)
    written = stated if local_name(color.tag) == "srgbClr" else ""
    matched = named or compare_color(written, expected) or compare_color(base, expected)
    if matched and luminance_matches(color, luminance):
        return True
    painted, _ = drawing_color_rgb(color, theme)
    return compare_color(
        painted,
        stepped_color_rgb(expected, luminance, theme),
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
    )


def stepped_color_rgb(expected: str, luminance: float, theme: ET.Element | None) -> str:
    """The hex a colour a task names paints once lightened or darkened by ``luminance`` percent, or "".

    A theme colour is resolved through the workbook's ``theme``, and the step
    is the one the colour picker writes as ``lumMod``/``lumOff``.
    """
    base = theme_color_rgb(expected, theme) or canonical_ooxml_color(expected)
    return scale_luminance(base, 1.0 - abs(luminance) / 100.0, max(luminance, 0.0) / 100.0)


def luminance_matches(color: ET.Element, luminance: float | None) -> bool:
    """Whether a colour carries the lighten or darken step a task asked for."""
    if luminance is None:
        return True
    modulation = transform_percent(color, "lumMod")
    offset = transform_percent(color, "lumOff") or 0.0
    return (
        modulation is not None
        and numbers_close(
            modulation,
            100.0 - abs(luminance),
            THOUSANDTH_PERCENT_TOLERANCE,
        )
        and numbers_close(
            offset,
            max(luminance, 0.0),
            THOUSANDTH_PERCENT_TOLERANCE,
        )
    )


def transform_percent(color: ET.Element, name: str) -> float | None:
    """One colour transform as a percentage, from the thousandths stored."""
    for transform in descendants(color, name):
        value = dml_percentage_value(unqualified_attr(transform, "val", ""))
        if value is not None:
            return float(value) / THOUSANDTHS_PER_PERCENT
    return None


def fill_carries_color(
    holder: ET.Element | None,
    expected: str,
    luminance: float | None,
    theme: ET.Element | None,
) -> bool:
    """Whether a fill or effect states the colour a rule asked about."""
    if not expected:
        return True
    return any(
        color_matches(color, expected, luminance, theme) for color in colors_of(holder)
    )


# ---------------------------------------------------------------------------
# Chart presence, kind and style
# ---------------------------------------------------------------------------

def check_excel_chart_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many charts a sheet carries (see :func:`count_comparison`).

    A sheet the rule names that is not in the workbook answers no count
    (:func:`named_sheet_missing`).
    """
    if named_sheet_missing(doc, rule):
        return False
    return count_matches(rule, len(excel_chart_paths(doc, rule.params.get("sheet", ""))))


# Pivot charts
#
# A pivot chart is an ordinary chart that additionally records the pivot table
# it draws, as a ``pivotSource`` on the chart space rather than on the chart.
# Every other chart rule reads it as a chart and cannot tell it from one drawn
# over a plain range, which is what these three are for: a sheet may hold both,
# and a task naming the pivot chart means only one of them.


def check_excel_chart_type(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many charts of one kind, shape and grouping a sheet carries (see :func:`count_comparison`).

    A sheet the rule names that is not in the workbook answers no count
    (:func:`named_sheet_missing`).
    """
    kinds = CHART_KINDS.get(choice(rule, "chart_type", tuple(CHART_KINDS)), ())
    if not kinds or named_sheet_missing(doc, rule) or charts_outgrow_seed(doc, rule):
        return False
    return verdicts_counted(rule, [chart_answers_to(doc, chart, kinds, rule) for chart in charts(doc, rule)])


def chart_answers_to(
    doc: OpenXmlPackage,
    chart: ET.Element,
    kinds: Sequence[str],
    rule: RuleDefinition,
) -> bool | None:
    """Whether one chart draws the chart type a rule asked for; None when that cannot be told.

    A chart is counted once however many plots it splits its series over:
    a column chart with one series on a secondary axis is two bar plots but
    one column chart, and a combination chart is a chart of each type one
    of its plots draws (:func:`plot_answers_to`).
    """
    return any_shown([plot_answers_to(doc, plot, kinds, rule) for plot in chart_plots(chart)])


def plot_answers_to(
    doc: OpenXmlPackage,
    plot: ET.Element,
    kinds: Sequence[str],
    rule: RuleDefinition,
) -> bool | None:
    """Whether one plot is the chart type, shape and grouping a rule asked for; None when that cannot be told."""
    name = local_name(plot.tag)
    if name not in kinds:
        return False
    dimensional = rule.params.get("three_dimensional")
    if isinstance(dimensional, bool) and ("3DChart" in name) != dimensional:
        return False
    direction = choice(rule, "bar_direction", tuple(BAR_DIRECTIONS))
    if rule.params.get("bar_direction") and not direction:
        return False
    if direction:
        stated = first_child(plot, "barDir", ns=DRAWINGML_CHART_NS)
        if unqualified_attr(stated, "val", "") != BAR_DIRECTIONS[direction]:
            return False
    grouping = choice(rule, "grouping", tuple(PLOT_STYLES))
    if rule.params.get("grouping") and not grouping:
        return False
    grouped = plot_grouping_matches(doc, plot, grouping) if grouping else True
    if grouped is False:
        return False
    markers = rule.params.get("markers")
    if isinstance(markers, bool) and plot_has_markers(plot) != markers:
        return False
    return grouped


def plot_grouping_matches(doc: OpenXmlPackage, plot: ET.Element, grouping: str) -> bool | None:
    """Whether a plot combines its series the way a task asked; None when that cannot be told.

    A bar, line or area chart records this as ``c:grouping``. A scatter
    chart's style is how it joins its points, and that is drawn from each
    series -- its line, its markers and its smoothing -- while the plot's
    ``c:scatterStyle`` is a label Excel does not draw from, so every series
    has to draw the style asked for; a series whose smoothing cannot be
    told leaves the plot's style untold unless another series rules it out.
    """
    if grouping in SCATTER_SERIES_STYLES:
        listed = child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)
        if local_name(plot.tag) != "scatterChart" or not listed:
            return False
        styles = [scatter_series_style(doc, series, grouping) for series in listed]
        if False in styles:
            return False
        return None if None in styles else True
    name, expected = PLOT_STYLES[grouping]
    stated = first_child(plot, name, ns=DRAWINGML_CHART_NS)
    if stated is None:
        return name == "grouping" and grouping in IMPLIED_GROUPINGS
    return unqualified_attr(stated, "val", "") == expected


def scatter_series_style(doc: OpenXmlPackage, series: ET.Element, style: str) -> bool | None:
    """Whether one scatter series draws the line, markers and smoothing of a style; None when that cannot be told.

    A series that states no marker is drawn with an automatic one, so only
    the symbol ``none`` leaves its points unmarked. Whether its line is
    smoothed is read by :func:`series_smoothed`; a line whose smoothing
    cannot be told cannot be told to be straight or smoothed.
    """
    wants_line, wants_markers, wants_smooth = SCATTER_SERIES_STYLES[style]
    marker = first_child(series, "marker", ns=DRAWINGML_CHART_NS)
    symbol = unqualified_attr(
        first_child(marker, "symbol", ns=DRAWINGML_CHART_NS), "val", "auto"
    )
    has_line = line_drawn(series)
    if has_line != wants_line or (symbol != "none") != wants_markers:
        return False
    if wants_smooth is None:
        return True
    smoothed = series_smoothed(doc, series)
    return None if smoothed is None else smoothed is wants_smooth


def series_smoothed(doc: OpenXmlPackage, series: ET.Element) -> bool | None:
    """Whether a line or scatter series draws a smoothed line, or None when that cannot be told.

    That is ``c:smooth`` (:func:`chart_switch`): a series stating none is
    drawn straight in a workbook claiming Office 2007, and elsewhere
    LibreOffice draws it smoothed where Excel draws it straight.
    """
    return chart_switch(doc, series, "smooth")


def plot_has_markers(plot: ET.Element) -> bool:
    """Whether a plot draws a marker at the points of one of its series (see :func:`series_marker_shown`)."""
    return any(
        series_marker_shown(plot, series)
        for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)
    )


def check_excel_chart_style_id(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the built-in chart style a chart applies.

    ``c:style`` is the built-in style number Excel's own gallery counts from,
    which is what a task means by "chart style 11" and by the colour entries
    of the same gallery. The style part a chart also relates to numbers a
    different, internal set of style packs and is not what a task names.
    """
    expected = texts(rule, "expected_style_ids")
    wanted = relation(rule, "relation", STYLE_RELATIONS, "equals")
    if not wanted:
        return False
    return any(
        texts_match(
            chart_style_number(root),
            expected,
            "equals" if wanted == "equals" else "contains_any",
        )
        for root in chart_spaces(doc, rule)
    )


def chart_style_number(root: ET.Element) -> str:
    """The built-in style number a chart space states, or "" when it states none.

    Excel 2010 and later write it inside ``mc:AlternateContent``: a
    ``c14:style`` of the number plus 100 for applications that read the
    newer schema, and a plain ``c:style`` in the fallback for the rest.
    Either spelling names the same style; the one read is in the branch Excel
    takes (:func:`~.ooxml.mce_taken_branch`).
    """
    stated = unqualified_attr(first_child(root, "style", ns=DRAWINGML_CHART_NS), "val", "")
    if stated:
        return stated
    for alternate in child_elements(root, "AlternateContent", ns=MARKUP_COMPATIBILITY_NS):
        branch = mce_taken_branch(alternate, "excel")
        if branch is not None:
            newer = first_child(branch, "style", ns=C14_NS)
            number = xsd_unsigned_int_value(unqualified_attr(newer, "val", ""))
            if number is not None and number > 100:
                return str(number - 100)
            plain = unqualified_attr(first_child(branch, "style", ns=DRAWINGML_CHART_NS), "val", "")
            if plain:
                return plain
    return ""


# ---------------------------------------------------------------------------
# Title, legend and chart text
# ---------------------------------------------------------------------------

def check_excel_chart_title_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the text a chart title shows.

    The chart is read from the submission and the cells a linked title names
    from ``recalculated_doc`` when the scorer has it (:func:`cell_values`):
    LibreOffice's save replaces a title read from a cell with fixed text --
    the cache beside the formula, or a placeholder when there is none -- so
    its copy of the chart no longer shows what the cell holds. A chart's
    title is read once for each way the applications draw it
    (:func:`title_readings`), and the relation has to hold for every reading.
    """
    wanted = relation(rule, "relation", TEXT_RELATIONS + ("present",), "contains_any")
    values = cell_values(doc, recalculated_doc)
    readings = [title_readings(doc, chart, values) for chart in charts(doc, rule)]
    if not readings or not wanted:
        return False
    if wanted == "present":
        return any(all(normalize_text(value) for value in shown) for shown in readings)
    expected = texts(rule, "expected_texts")
    if wanted == "absent":
        return all(
            not normalize_text(value) or texts_match(value, expected, "absent")
            for shown in readings
            for value in shown
        )
    return any(all(texts_match(value, expected, wanted) for value in shown) for shown in readings)


def check_excel_chart_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check what a chart shows in its title, its labels and its plotted data.

    The charts and the shapes over them are read from the submission, and
    the cells they name from ``recalculated_doc`` when the scorer has it
    (:func:`chart_texts`). ``absent`` asks that no chart in scope show the
    text, so every one of them has to lack it: a second chart that never
    showed it does not answer for one still showing it. The other relations
    ask it of one chart. A chart holding literal data (:func:`chart_literal`)
    shows a series Excel draws and LibreOffice does not, so it answers no
    relation.
    """
    wanted = relation(rule, "relation", TEXT_RELATIONS, "contains_all")
    expected = texts(rule, "expected_texts")
    verdicts = [
        not chart_literal(first_child(root, "chart", ns=DRAWINGML_CHART_NS))
        and all(
            texts_match(text, expected, wanted)
            for text in chart_texts(doc, path, root, recalculated_doc)
        )
        for path, root in chart_parts(doc, rule)
    ]
    if wanted == "absent":
        return bool(verdicts) and all(verdicts)
    return any(verdicts)


def check_excel_chart_legend_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart shows a legend.

    Showing one asks it of one chart in scope; removing it asks it of every
    chart in scope, so a second chart still showing its legend does not
    answer.
    """
    expected = rule.boolean("expected_present", default=True)
    if expected is None:
        return False
    shown = [legend_shown(chart) for chart in charts(doc, rule)]
    if expected:
        return any(shown)
    return bool(shown) and not any(shown)


def legend_shown(chart: ET.Element) -> bool:
    """Whether one chart shows a legend."""
    legend = first_child(chart, "legend", ns=DRAWINGML_CHART_NS)
    return legend is not None and not flag_shown(legend, "delete")


def check_excel_chart_legend_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where a chart puts its legend."""
    wanted = choice(rule, "expected_position", tuple(LEGEND_POSITIONS))
    if not wanted:
        return False
    expected = LEGEND_POSITIONS[wanted]
    return any(
        legend_shown(chart)
        and legend_position(first_child(chart, "legend", ns=DRAWINGML_CHART_NS)) == expected
        for chart in charts(doc, rule)
    )


def legend_position(legend: ET.Element | None) -> str:
    """The ``c:legendPos`` value naming where a legend is drawn, or "" when it is drawn at none.

    A legend is drawn where ``c:legendPos`` docks it, on the right when it
    states none, unless its ``c:layout`` holds a ``c:manualLayout``, which
    places it by hand. An ``edge`` coordinate there is where the legend's
    top or left edge sits, as a fraction of the chart, and the default
    ``factor`` one how far it is moved from its docked spot
    (:data:`LEGEND_SPOTS`); a coordinate left out keeps the docked spot.
    The legend's middle then names its position by the third of the chart
    it falls in (:data:`LEGEND_REGIONS`). LibreOffice saves a top-right
    legend this way, as ``r`` placed by an edge layout at x 1 and y 0, since
    it has no top-right docking of its own.
    """
    stated = unqualified_attr(first_child(legend, "legendPos", ns=DRAWINGML_CHART_NS), "val", "r")
    layout = first_child(
        first_child(legend, "layout", ns=DRAWINGML_CHART_NS), "manualLayout", ns=DRAWINGML_CHART_NS
    )
    if layout is None:
        return stated
    middle = list(LEGEND_SPOTS.get(stated, LEGEND_SPOTS["r"]))
    for axis, (offset, size) in enumerate((("x", "w"), ("y", "h"))):
        value = finite_float_text(unqualified_attr(first_child(layout, offset, ns=DRAWINGML_CHART_NS), "val", ""))
        if value is None:
            continue
        mode = unqualified_attr(first_child(layout, f"{offset}Mode", ns=DRAWINGML_CHART_NS), "val", "factor")
        if mode == "edge":
            extent = finite_float_text(unqualified_attr(first_child(layout, size, ns=DRAWINGML_CHART_NS), "val", ""))
            middle[axis] = value + (extent or 0.0) / 2
        else:
            middle[axis] += value
    column, row = (0 if spot < 1 / 3 else 2 if spot > 2 / 3 else 1 for spot in middle)
    return LEGEND_REGIONS.get((column, row), "")


# ---------------------------------------------------------------------------
# Axes
# ---------------------------------------------------------------------------

def check_excel_chart_axis_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart shows an axis.

    A combo chart carries a hidden secondary axis beside the drawn one, so the
    role is present exactly when one of its axes is actually drawn; a lone
    deleted axis must not satisfy "the axis was deleted". An axis that may
    or may not be drawn (:func:`axis_drawn`) answers neither way unless
    another axis of the role is drawn.
    """
    expected = rule.boolean("expected_present", default=True)
    if expected is None:
        return False
    axes = list(chart_axes(doc, rule))
    if not axes:
        return False
    drawn = any_shown([axis_drawn(doc, axis) for axis in axes])
    return drawn is not None and drawn == expected


def check_excel_chart_axis_scale(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check an axis bound or tick unit, in the units the axis plots."""
    name = AXIS_SCALES.get(choice(rule, "axis_property", tuple(AXIS_SCALES)), "")
    expected = rule.number("expected_value")
    compare_kind = comparison(rule, "number_comparison")
    if not name or expected is None or compare_kind is None:
        return False
    for axis in chart_axes(doc, rule):
        holder = (
            first_child(axis, "scaling", ns=DRAWINGML_CHART_NS)
            if name in AXIS_BOUNDS
            else axis
        )
        stated = first_child(holder, name, ns=DRAWINGML_CHART_NS)
        actual = finite_float_text(unqualified_attr(stated, "val", ""))
        if actual is not None and compare_number(
            actual, expected, compare_kind, CHART_VALUE_TOLERANCE
        ):
            return True
    return False


def check_excel_chart_axis_tick_mark(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where an axis draws its major or minor tick marks.

    A deleted axis (:func:`axis_drawn`) draws none, and one that may or may
    not be drawn draws the ticks it states or none, so only stating none
    tells where its ticks are (:func:`drawn_tick_position`). Drawing them at
    a position asks it of one axis in scope; drawing none asks it of every
    axis in scope, so a combo chart's secondary axis stating none does not
    answer for the primary one still drawing its ticks.
    """
    name = TICK_KINDS.get(choice(rule, "tick_kind", tuple(TICK_KINDS)), "")
    expected = choice(rule, "expected_position", TICK_POSITIONS)
    if not name or not expected:
        return False
    positions = [drawn_tick_position(doc, axis, name) for axis in chart_axes(doc, rule)]
    if expected == "none":
        return bool(positions) and all(position == "none" for position in positions)
    return expected in positions


def drawn_tick_position(doc: OpenXmlPackage, axis: ET.Element, name: str) -> str:
    """Where an axis shows its major or minor tick marks, ``none`` for an axis not drawn, or "" when that cannot be told.

    An axis that may or may not be drawn (:func:`axis_drawn`) shows the
    ticks it states only if it is drawn, so its position is told only when
    it states none.
    """
    drawn = axis_drawn(doc, axis)
    if drawn is False:
        return "none"
    position = tick_position(doc, axis, name)
    return position if drawn or position == "none" else ""


def tick_position(doc: OpenXmlPackage, axis: ET.Element, name: str) -> str:
    """Where an axis draws its major or minor tick marks, or "" when that cannot be told.

    An axis stating no ``c:majorTickMark`` or ``c:minorTickMark`` draws its
    major ticks outside and no minor ticks in Excel; LibreOffice reads it so
    only in a workbook claiming Office 2007
    (:func:`~..rules_common.office_2007_document`) and
    crosses both elsewhere. A tick mark stated without a ``val`` crosses by
    the schema, except that LibreOffice reads Excel's default for it in such
    a workbook.
    """
    stated = first_child(axis, name, ns=DRAWINGML_CHART_NS)
    office_2007 = office_2007_document(doc)
    if stated is None:
        return OFFICE_2007_TICK_POSITIONS[name] if office_2007 else ""
    return unqualified_attr(stated, "val", "") or ("" if office_2007 else "cross")


def check_excel_chart_axis_title(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the title text an axis shows.

    Each axis's title is read once for each way the applications draw it
    (:func:`axis_title_readings`), and the relation has to hold for every
    reading: of one axis, or for ``absent`` of every axis in scope.
    """
    wanted = relation(rule, "relation", TEXT_RELATIONS, "contains_any")
    expected = texts(rule, "expected_texts")
    readings = [axis_title_readings(doc, axis) for axis in chart_axes(doc, rule)]
    if not readings or not wanted:
        return False
    if wanted == "absent":
        return all(texts_match(value, expected, "absent") for shown in readings for value in shown)
    return any(all(texts_match(value, expected, wanted) for value in shown) for shown in readings)


def check_excel_chart_axis_number_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the number format an axis labels its values with.

    Each axis shows the codes :func:`axis_format_codes` reads, and one whose
    codes cannot be told answers no relation, ``absent`` included. An axis
    linked to its source shows the format of the cells it measures, read from
    LibreOffice's recalculated copy when the scorer has one, so a value a
    formula fills counts rather than reading as the empty cell openpyxl leaves.
    """
    wanted = relation(rule, "relation", TEXT_RELATIONS, "contains_any")
    expected = excel_format_code_alternatives(rule.params.get("expected_formats"))
    values = cell_values(doc, recalculated_doc)
    shown = [axis_format_codes(doc, chart, axis, values) for chart, axis in charted_axes(doc, rule)]
    if not shown or not wanted:
        return False

    def answers(codes: list[str]) -> bool:
        return bool(codes) and all(format_codes_match(code, expected, wanted) for code in codes)

    if wanted == "absent":
        return all(answers(codes) for codes in shown)
    return any(answers(codes) for codes in shown)


def axis_format_codes(
    doc: OpenXmlPackage,
    chart: ET.Element,
    axis: ET.Element,
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """The format codes an axis labels its values in, or [] when they cannot be told.

    An axis stating no ``c:numFmt`` shows its source's format, the format of
    each value it measures (:func:`axis_source_formats`), in Excel and
    LibreOffice alike, and one whose format has ``sourceLinked`` off or left
    out shows its own code. With ``sourceLinked`` on Excel still shows the
    source's format while LibreOffice, reading the file, shows the code, so
    that can be told only when the code is the format of every value; it is,
    in a file LibreOffice saved with "Source format" ticked, which writes
    the source's code there.
    """
    number_format = first_child(axis, "numFmt", ns=DRAWINGML_CHART_NS)
    if number_format is None:
        return axis_source_formats(doc, chart, axis, values)
    code = number_format_code(number_format)
    if not code:
        return []
    linked = unqualified_attr(number_format, "sourceLinked", "")
    if not linked or not xsd_boolean_value(linked):
        return [code]
    source = axis_source_formats(doc, chart, axis, values)
    return [code] if source and all(format_codes_match(value, [code], "contains_any") for value in source) else []


def axis_source_formats(
    doc: OpenXmlPackage,
    chart: ET.Element,
    axis: ET.Element,
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """The number format of each value one axis measures (:func:`linked_value_formats`).

    Those are the values of every series a plot measures against the axis,
    or their categories for the category axis.
    """
    kind = "cat" if axis_roles(chart).get(axis_id(axis)) == "category" else "val"
    return [
        code
        for plot in chart_plots(chart)
        if axis_id(axis) in plot_axis_ids(plot)
        for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)
        for code in linked_value_formats(doc, series, None, kind, values)
    ]


AXIS_LABEL_TURNS = ("counterclockwise", "clockwise")
"""Which way a task may say an axis turns its labels: counter-clockwise rises to the right, clockwise falls to it."""


def check_excel_chart_axis_text_rotation(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far an axis turns its labels from horizontal.

    The text body's ``rot`` is a DrawingML angle, clockwise in
    sixty-thousandths of a degree. Excel's Format Axis pane (Text Options,
    Custom angle) shows that angle as it is, so its 45 degrees is
    +2700000, labels falling to the right; LibreOffice's (Label, Rotate
    text) counts the other way, so its 45 degrees is -2700000, labels
    rising. A number of degrees alone thus means opposite turns in the two
    applications, and ``expected_degrees`` is compared by its size,
    whichever way the labels turn, unless ``direction`` says which way.

    LibreOffice draws labels turned more than a quarter turn either way
    unturned, as it does the -60000000 Excel writes on labels it leaves to
    place as they fit, and Excel's pane offers no such angle, so those
    answer nothing; and so do vertical or stacked labels (``vert`` other
    than ``horz``), which Excel draws turned or stacked whatever ``rot``
    says and LibreOffice draws stacked or by ``rot`` alone.
    """
    expected = rule.number("expected_degrees")
    turn = text_value(rule, "direction")
    if expected is None or (turn and turn not in AXIS_LABEL_TURNS):
        return False
    for axis in chart_axes(doc, rule):
        body = first_child(
            first_child(axis, "txPr", ns=DRAWINGML_CHART_NS), "bodyPr", ns=DRAWINGML_NS
        )
        stated = xsd_int_value(unqualified_attr(body, "rot", ""))
        if (
            stated is None
            or abs(stated) > DRAWING_ANGLE_UNITS_PER_TURN // 4
            or unqualified_attr(body, "vert", "horz") != "horz"
        ):
            continue
        counterclockwise = -stated / EMU_PER_DEGREE
        if turn == "counterclockwise":
            turned = counterclockwise
        elif turn == "clockwise":
            turned = -counterclockwise
        else:
            turned = abs(counterclockwise)
        if abs(turned - abs(expected)) <= DEGREE_TOLERANCE:
            return True
    return False


def check_excel_chart_axis_line_visible(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether an axis draws its own line.

    A deleted axis (``c:delete``) draws no line, whatever outline it
    states, and one that may or may not be drawn (:func:`axis_drawn`) may
    or may not draw its line. Showing the line asks it of one axis in
    scope; hiding it asks it of every axis in scope, so a combo chart's
    deleted secondary axis does not answer for the primary one still
    drawing its line.
    """
    expected = rule.boolean("expected_visible", default=True)
    if expected is None:
        return False
    drawn = [
        axis_drawn(doc, axis) if line_drawn(axis) else False
        for axis in chart_axes(doc, rule)
    ]
    return bool(drawn) and any_shown(drawn) is expected


def check_excel_chart_gridlines(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether an axis draws gridlines across the plot.

    Gridlines formatted with no line are stated but not drawn. Deleting an
    axis (``c:delete``) removes its line and its labels but not its
    gridlines, which Excel and LibreOffice go on drawing, so every axis of
    the role decides this, deleted or not: the gridlines are shown when one
    of them draws them and removed only when none does.
    """
    name = GRIDLINE_KINDS.get(choice(rule, "gridline_kind", tuple(GRIDLINE_KINDS)), "")
    if not name:
        return False
    expected = rule.boolean("expected_shown", default=True)
    if expected is None:
        return False
    axes = list(chart_axes(doc, rule))
    if not axes:
        return False
    shown = any(
        (gridlines := first_child(axis, name, ns=DRAWINGML_CHART_NS)) is not None
        and line_drawn(gridlines)
        for axis in axes
    )
    return shown == expected


def check_excel_chart_axis_pair_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many axis pairs a chart plots its series against.

    A chart that plots one of its series against a second pair of axes is
    what a task calls a secondary axis, so the count is what says whether it
    has one.
    """
    if not has_chart(doc, rule):
        return False
    return count_matches(rule, max(len(axis_pairs(chart)) for chart in charts(doc, rule)))


def axis_pairs(chart: ET.Element) -> set[frozenset[str]]:
    """The distinct axis pairs one chart's plots measure their series against."""
    plot_area = first_child(chart, "plotArea", ns=DRAWINGML_CHART_NS)
    known = {
        unqualified_attr(first_child(axis, "axId", ns=DRAWINGML_CHART_NS), "val", "")
        for axis in child_elements(plot_area)
        if local_name(axis.tag) in AXIS_ELEMENTS
    }
    pairs: set[frozenset[str]] = set()
    for plot in chart_plots(chart):
        referenced = frozenset(
            value
            for reference in child_elements(plot, "axId", ns=DRAWINGML_CHART_NS)
            if (value := unqualified_attr(reference, "val", "")) in known
        )
        if len(referenced) >= 2:
            pairs.add(referenced)
    return pairs


# ---------------------------------------------------------------------------
# Series
# ---------------------------------------------------------------------------

def check_excel_chart_series_name(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the title a chart's legend shows for one series.

    The chart is read from the submission and the cells its titles name
    from ``recalculated_doc`` when the scorer has it (:func:`cell_values`):
    LibreOffice's save drops a series holding literal data and renumbers
    ``c:order``, so its copy of the chart no longer shows what the series
    the submission states can be told by (:func:`series_told`). ``absent``
    asks that no series in scope show the text, so every one of them has to
    lack it, and a chart in scope whose series cannot be told
    (:func:`series_untold`) may show it; the other relations ask that one
    series show it.
    """
    wanted = relation(rule, "relation", TEXT_RELATIONS, "contains_any")
    expected = texts(rule, "expected_texts")
    if wanted == "absent" and series_untold(doc, rule):
        return False
    values = cell_values(doc, recalculated_doc)
    matches = [
        texts_match(series_title(doc, series, values), expected, wanted)
        for series in chart_series(doc, rule, values)
    ]
    return bool(matches) and (all(matches) if wanted == "absent" else any(matches))


def check_excel_chart_series_names(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the titles a chart's legend shows, in the order it plots them.

    The chart is read from the submission and the cells its titles name
    from ``recalculated_doc`` when the scorer has it, as
    ``excel_chart_series_name`` reads them. A chart holding literal data
    (:func:`chart_literal`) lists a series Excel draws and LibreOffice does
    not, and one writing its series out of their ``c:order``
    (:func:`plotting_order_stated_alike`) lists them in another order in
    each, so neither answers a relation that reads the order.
    """
    wanted = relation(rule, "relation", SEQUENCE_RELATIONS, "equals")
    expected = texts(rule, "expected_names")
    values = cell_values(doc, recalculated_doc)
    return any(
        sequence_matches(series_titles(doc, chart, values), expected, wanted)
        for chart in charts(doc, rule)
        if not chart_literal(chart) and (wanted == "contains_all" or plotting_order_stated_alike(chart))
    )


def check_excel_chart_series_values(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the numbers one series plots, in order.

    The chart is read from the submission and the cells it plots from
    ``recalculated_doc`` when the scorer has it, as
    ``excel_chart_series_name`` reads them.
    """
    stated = rule.params["expected_values"]
    if not isinstance(stated, list) or not stated:
        return False
    expected = [
        float(value)
        for value in stated
        if isinstance(value, (int, float)) and not isinstance(value, bool)
    ]
    if len(expected) != len(stated):
        return False
    values = cell_values(doc, recalculated_doc)
    for series in chart_series(doc, rule, values):
        actual = plotted_numbers(doc, series, "val", values)
        if len(actual) == len(expected) and all(
            numbers_close(actual[index], value, CHART_VALUE_TOLERANCE)
            for index, value in enumerate(expected)
        ):
            return True
    return False


def check_excel_chart_series_categories(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the category labels one series plots against.

    The chart is read from the submission and the cells it labels from
    ``recalculated_doc`` when the scorer has it, as
    ``excel_chart_series_name`` reads them.
    """
    wanted = relation(rule, "relation", SEQUENCE_RELATIONS, "equals")
    expected = texts(rule, "expected_categories")
    values = cell_values(doc, recalculated_doc)
    return any(
        sequence_matches(series_data(doc, series, "cat", values), expected, wanted)
        for series in chart_series(doc, rule, values)
    )


def check_excel_chart_series_reference(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the cell range one series reads its values or categories from."""
    kind = REFERENCE_KINDS.get(choice(rule, "reference_kind", tuple(REFERENCE_KINDS)), "")
    if not kind:
        return False
    expected = texts(rule, "expected_references")
    return any(
        reference_matches(doc, data_reference(series, kind), expected)
        for series in chart_series(doc, rule)
    )


def check_excel_chart_series_fill_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour one series fills its bars, slices or markers with.

    A line, scatter or radar series fills nothing but its markers
    (:func:`paint_properties`), so its own shape fill draws nothing.
    """
    return any(
        points_paint_color(doc, plot, series, rule, "fill")
        for plot, series in plotted_series(doc, rule)
    )


def check_excel_chart_series_line_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour one series outlines its bars or draws its line in."""
    return any(
        points_paint_color(doc, plot, series, rule, "line")
        for plot, series in plotted_series(doc, rule)
    )


def paint_properties(plot: ET.Element, holder: ET.Element, kind: str) -> ET.Element | None:
    """The element whose fill paints a series, or one of its ``c:dPt``, in one way.

    ``kind`` is ``line``, the outline the shape properties state, or
    ``fill``: the shape properties themselves for a bar, slice or area, and
    for a plot drawing a line through markers (:data:`POINT_MARKER_PLOTS`)
    those of the marker, the only thing such a series fills.
    """
    if kind == "line":
        return first_child(shape_properties(holder), "ln", ns=DRAWINGML_NS)
    if local_name(plot.tag) in POINT_MARKER_PLOTS:
        return shape_properties(first_child(holder, "marker", ns=DRAWINGML_CHART_NS))
    return shape_properties(holder)


def points_paint_color(
    doc: OpenXmlPackage,
    plot: ET.Element,
    series: ET.Element,
    rule: RuleDefinition,
    kind: str,
) -> bool:
    """Whether every point of one series is painted the colour a rule asks for.

    A ``c:dPt`` stating shape properties of its own paints its point with
    those in place of the series', whole: a fill or an outline they leave
    out is drawn in the automatic style, not taken from the series, which is
    how LibreOffice draws it and writes it back. So a series colour the
    points override is not what the chart shows, and a ``c:dPt`` stating no
    shape properties leaves its point painted as the series. A marker is
    filled as the point's own ``c:marker`` states, and as the series'
    marker when that states no fill. ``kind`` says which paint is asked about
    (:func:`paint_properties`). A marker fill paints only a point that draws
    a marker (:func:`point_marker_shown`). A pie that varies its colours by
    point (``c:varyColors``, read by :func:`chart_switch`) paints each slice
    without a fill of its own in a colour of its own, not in the series'
    fill; one that may or may not vary them shows the series' fill on no
    slice it can be sure of.
    """
    markers = kind == "fill" and local_name(plot.tag) in POINT_MARKER_PLOTS
    varied = (
        kind == "fill"
        and local_name(plot.tag) in PIE_PLOTS
        and chart_switch(doc, plot, "varyColors", unstated=False) is not False
    )
    own = None if varied else stated_fill(paint_properties(plot, series, kind))
    if markers and not series_marker_shown(plot, series):
        own = None
    overrides: dict[int, ET.Element | None] = {}
    for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS):
        index = xsd_unsigned_int_value(
            unqualified_attr(first_child(point, "idx", ns=DRAWINGML_CHART_NS), "val", "")
        )
        holder = paint_properties(plot, point, kind)
        if index is None:
            continue
        if markers and not point_marker_shown(plot, series, point):
            overrides[index] = None
        elif markers:
            if any(first_child(holder, name, ns=DRAWINGML_NS) is not None for name in FILL_ELEMENTS):
                overrides[index] = stated_fill(holder)
        elif shape_properties(point) is not None:
            overrides[index] = stated_fill(holder)
    count = point_count(doc, series) or 1
    return all(
        fill_states_color(overrides.get(index, own), rule, doc.excel_theme_root())
        for index in range(count)
    )


def stated_fill(holder: ET.Element | None) -> ET.Element | None:
    """The solid fill an element states, or None when it states another fill or none."""
    return first_child(holder, "solidFill", ns=DRAWINGML_NS)


def fill_states_color(
    fill: ET.Element | None,
    rule: RuleDefinition,
    theme: ET.Element | None,
) -> bool:
    """Whether a fill stated directly on a chart object carries a colour."""
    expected = rule.params["expected_color"]
    return (
        fill is not None
        and bool(expected)
        and fill_carries_color(
            fill, expected, rule.number("expected_luminance_percent"), theme
        )
    )


def check_excel_chart_series_overlap(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how far a bar chart overlaps the bars of its series, in percent."""
    expected = rule.number("expected_percent")
    compare_kind = comparison(rule, "number_comparison")
    if expected is None or compare_kind is None:
        return False
    return any(
        (actual := plot_overlap(plot)) is not None
        and compare_number(actual, expected, compare_kind, WHOLE_PERCENT_TOLERANCE)
        for plot in plots(doc, rule)
    )


def plot_overlap(plot: ET.Element) -> int | None:
    """How far a bar plot overlaps the bars of its series, in percent, or None.

    A ``c:overlap`` stating no value is the schema's 0%. A two-dimensional bar
    plot stating no overlap draws its clustered bars side by side; a stacked
    one is drawn overlapping fully by LibreOffice but with the schema's 0% by
    Excel, so its overlap cannot be told.
    """
    stated = first_child(plot, "overlap", ns=DRAWINGML_CHART_NS)
    if stated is not None:
        return dml_chart_overlap_value(unqualified_attr(stated, "val", "0"))
    if local_name(plot.tag) != "barChart":
        return None
    grouping = first_child(plot, "grouping", ns=DRAWINGML_CHART_NS)
    if unqualified_attr(grouping, "val", "clustered") in ("stacked", "percentStacked"):
        return None
    return 0


# ---------------------------------------------------------------------------
# Trendlines
# ---------------------------------------------------------------------------

def check_excel_chart_trendline(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the kind of trendline a series carries."""
    expected = choice(rule, "expected_type", TRENDLINE_TYPES)
    return bool(expected) and any(
        unqualified_attr(
            first_child(trendline, "trendlineType", ns=DRAWINGML_CHART_NS),
            "val",
            "linear",
        )
        == expected
        for trendline in trendlines(doc, rule)
    )


def trendlines(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """The trendlines carried by the series a rule speaks about."""
    for series in chart_series(doc, rule):
        yield from child_elements(series, "trendline", ns=DRAWINGML_CHART_NS)


# ---------------------------------------------------------------------------
# Data labels
# ---------------------------------------------------------------------------

def check_excel_chart_data_labels(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a chart labels its data points at all.

    Each series is judged by the label settings it shows its points with
    (see :func:`series_labels`), its points' own labels included
    (:func:`series_labels_visible`), and the chart labels its points when
    one series in scope shows a field (:func:`shown_as_expected`). Hiding
    them is not answered while a chart in scope has series that cannot be
    told (:func:`series_untold`) or plots no series (:func:`plots_no_series`),
    and nothing is answered when no series is in scope.
    """
    if not has_chart(doc, rule):
        return False
    expected = rule.boolean("expected_shown", default=True)
    if expected is None or (not expected and (series_untold(doc, rule) or plots_no_series(doc, rule))):
        return False
    settings = [(plot, series, series_labels(plot, series)) for plot, series in plotted_series(doc, rule)]
    if not settings:
        return False
    return shown_as_expected(
        [series_labels_visible(doc, labels, plot, series) for plot, series, labels in settings], expected
    )


def shown_as_expected(shown: Sequence[bool | None], expected: bool) -> bool:
    """Whether the series in scope show something as asked: one of them, or to hide it none of them.

    A series that may or may not show it (None) answers neither way.
    """
    if expected:
        return True in shown
    return all(value is False for value in shown)


def check_excel_chart_data_label_content(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which field a chart's data labels show.

    A field is shown when one series in scope shows it on its label group
    or on a point's own label (:func:`series_labels_show`), and hidden only
    when none does (:func:`shown_as_expected`). A field a label does not state is
    read by :func:`label_field_on`, and the percentage and the bubble size
    show only on the plots that have them (:data:`LABEL_FIELD_PLOTS`).
    Hiding a field is not answered while a chart in scope has series that
    cannot be told (:func:`series_untold`) or plots no series
    (:func:`plots_no_series`), and nothing is answered when no series is in
    scope.
    """
    name = LABEL_CONTENT.get(choice(rule, "content", tuple(LABEL_CONTENT)), "")
    if not name or not has_chart(doc, rule):
        return False
    expected = rule.boolean("expected_shown", default=True)
    if expected is None or (not expected and (series_untold(doc, rule) or plots_no_series(doc, rule))):
        return False
    settings = [(plot, series, series_labels(plot, series)) for plot, series in plotted_series(doc, rule)]
    if not settings:
        return False
    return shown_as_expected(
        [series_labels_show(doc, labels, name, plot, series) for plot, series, labels in settings], expected
    )


def check_excel_chart_data_label_number_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check a series-wide or point-specific data-label number format.

    Only labels that are drawn show a format: the group's on the points
    without a label of their own (:func:`group_label_points`), and each
    point's own label that draws, which shows its group's format when it
    states none. Every point a label is drawn on has to show one of the
    expected codes, read by :func:`label_format_codes`. A label linked to its
    source shows the format of the cells it labels, read from LibreOffice's
    recalculated copy when the scorer has one, so a value a formula fills
    counts rather than reading as the empty cell openpyxl leaves.
    """
    expected = excel_format_code_alternatives(rule.params.get("expected_formats"))
    values = cell_values(doc, recalculated_doc)
    for plot, series in plotted_series(doc, rule):
        labels = series_labels(plot, series)
        if labels is None:
            continue
        group_format = first_child(labels, "numFmt", ns=DRAWINGML_CHART_NS)
        count = point_count(doc, series)
        shown: list[list[str]] = []
        if labels_visible(doc, labels, plot, series) is True:
            points = group_label_points(labels, count) if count else None
            shown.append(label_format_codes(doc, plot, series, labels, group_format, points, values))
        for label in point_labels(labels):
            if point_label_visible(doc, label, plot) is True:
                own = first_child(label, "numFmt", ns=DRAWINGML_CHART_NS)
                index = point_label_index(label)
                shown.append(
                    label_format_codes(
                        doc,
                        plot,
                        series,
                        label,
                        own if own is not None else group_format,
                        None if index is None else {index},
                        values,
                    )
                )
        if any(
            codes and all(format_codes_match(code, expected, "contains_any") for code in codes)
            for codes in shown
        ):
            return True
    return False


LINKED_PERCENT_FORMAT = "0%"
"""The format a pie's labels show each point's share in when linked to its
source: the share is worked out, not read from a cell, and Excel and
LibreOffice both draw it as a whole percentage."""


def label_format_codes(
    doc: OpenXmlPackage,
    plot: ET.Element,
    series: ET.Element,
    label: ET.Element,
    number_format: ET.Element | None,
    points: set[int] | None,
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """The format codes data labels show their numbers in, or [] when they show none or it cannot be told.

    ``label`` is the label group or the point's ``c:dLbl`` whose fields
    are drawn, ``number_format`` the ``c:numFmt`` it shows and ``points``
    the zero-based points it labels, every point when None. The numbers a
    label draws are its value and, on a pie, the point's share; one showing
    only names draws none, and LibreOffice draws no bubble-size field. A
    format with ``sourceLinked`` off shows its own code on every number.
    Linked to its source (``sourceLinked`` on), and with no ``c:numFmt`` at
    all, a value is drawn in its cell's format (:func:`linked_value_formats`)
    and a share in :data:`LINKED_PERCENT_FORMAT`, as Excel and LibreOffice
    both draw them; a bubble's value is its Y value in Excel and its size
    in LibreOffice, so it shows the formats of both. One leaving
    ``sourceLinked`` out is drawn linked by LibreOffice, while Excel reads
    the schema's optional switch as off and draws the code, so it can be
    told only when the code is every linked format.
    """
    value, share = (point_label_shows(doc, label, name, plot) for name in ("showVal", "showPercent"))
    if None in (value, share) or not (value or share):
        return []
    stated = unqualified_attr(number_format, "sourceLinked", "")
    code = number_format_code(number_format)
    if number_format is not None and stated and not xsd_boolean_value(stated):
        return [code] if code else []
    linked = [LINKED_PERCENT_FORMAT] if share else []
    if value:
        linked += linked_value_formats(doc, series, points, values=values)
        if local_name(plot.tag) == "bubbleChart":
            linked += linked_value_formats(doc, series, points, "bubbleSize", values)
    if number_format is None or stated:
        return linked
    return linked if code and all(format_codes_match(each, [code], "contains_any") for each in linked) else []


def linked_value_formats(
    doc: OpenXmlPackage,
    series: ET.Element,
    points: set[int] | None,
    kind: str = "val",
    values: OpenXmlPackage | None = None,
) -> list[str]:
    """The number format each plotted value of a series is drawn in, for the zero-based ``points``, or all when None.

    A value read from cells is drawn in its cell's format, General when the
    cell states none; an empty cell, a text one, or one the chart leaves out
    because the worksheet hides it (:func:`plots_visible_only`) plots no
    value. Values the cells cannot be found for are read from the cache,
    whose ``c:formatCode`` each point may override. ``kind`` names the data
    set read: the values, ``cat`` for the categories, or ``bubbleSize`` for
    a bubble series' sizes.

    ``values`` is the workbook the cells are read from -- LibreOffice's
    recalculated copy of the submission when the scorer has one, so a cell a
    formula fills reads as what it computes rather than as the empty ``<v/>``
    openpyxl leaves (:func:`cell_values`); the submission otherwise. The chart
    markup is always the submission's.
    """
    values = values if values is not None else doc
    source = data_source(data_holder(series, kind))
    stated = local_name(source.tag) if source is not None else ""
    if stated in ("numRef", "strRef"):
        cells = referenced_cells(doc, text_of_xml(first_child(source, "f", ns=DRAWINGML_CHART_NS)))
        if cells is not None:
            visible_only = plots_visible_only(doc, series)
            return [
                excel_cell_number_format(values, sheet, address) or "General"
                for position, (sheet, address) in enumerate(cells)
                if (points is None or position in points)
                and values.excel_cell_raw_text(sheet, address)
                and unqualified_attr(values.excel_cell(sheet, address), "t", "n") not in TEXT_CELL_KINDS
                and not (visible_only and cell_hidden(doc, sheet, address))
            ]
        cache = first_child(source, "numCache", ns=DRAWINGML_CHART_NS)
    else:
        cache = source if stated == "numLit" else None
    general = text_of_xml(first_child(cache, "formatCode", ns=DRAWINGML_CHART_NS)) or "General"
    codes: list[str] = []
    for position, point in enumerate(child_elements(cache, "pt", ns=DRAWINGML_CHART_NS)):
        index = xsd_unsigned_int_value(unqualified_attr(point, "idx", ""))
        if points is None or (position if index is None else index) in points:
            codes.append(unqualified_attr(point, "formatCode", "") or general)
    return codes


def check_excel_chart_point_data_label(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that one point of a series carries a data label of its own."""
    expected = rule.integer("point_index", minimum=1)
    if expected is None:
        return False
    return any(
        expected in labelled_points(doc, labels, plot)
        for plot, series in plotted_series(doc, rule)
        if (labels := series_labels(plot, series)) is not None
    )


def labelled_points(doc: OpenXmlPackage, labels: ET.Element, plot: ET.Element) -> set[int]:
    """The one-based points a label group singles out for a label of its own.

    A point's label counts only when it draws something: LibreOffice writes a
    ``c:dLbl`` with every field off for each point of a chart it saves, and
    such a label shows nothing.
    """
    found: set[int] = set()
    for label in child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS):
        index = point_label_index(label)
        if index is not None and point_label_visible(doc, label, plot) is True:
            found.add(index + 1)
    return found


# ---------------------------------------------------------------------------
# Surfaces, three-dimensional shape and the attached table
# ---------------------------------------------------------------------------

def check_excel_chart_area_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how one of a chart's surfaces is filled."""
    name = FILL_KINDS.get(choice(rule, "fill_kind", tuple(FILL_KINDS)), "")
    if not name:
        return False
    return any(
        surface_fill_matches(properties, name, rule, doc.excel_theme_root())
        for properties in area_properties(doc, rule)
    )


def surface_fill_matches(
    properties: ET.Element,
    fill_name: str,
    rule: RuleDefinition,
    theme: ET.Element | None,
) -> bool:
    """Whether one surface carries the fill a rule asked about.

    A texture fill records the picture it repeats but not the name of the
    texture a task chose it from, so a task naming a texture is answered by
    the surface carrying a picture fill at all.
    """
    fill = first_child(properties, fill_name, ns=DRAWINGML_NS)
    if fill is None:
        return False
    pattern = rule.params.get("expected_pattern", "")
    if pattern and norm_key(unqualified_attr(fill, "prst", "")) != norm_key(pattern):
        return False
    return fill_carries_color(
        fill,
        rule.params.get("expected_color", ""),
        rule.number("expected_luminance_percent"),
        theme,
    )


def area_properties(doc: OpenXmlPackage, rule: RuleDefinition) -> Iterator[ET.Element]:
    """The shape properties of the surface a rule speaks about."""
    name = AREAS.get(choice(rule, "area", tuple(AREAS)), "")
    if not name:
        return
    for root in chart_spaces(doc, rule):
        if name == "chartSpace":
            holders = [root]
        else:
            chart = first_child(root, "chart", ns=DRAWINGML_CHART_NS)
            holders = child_elements(chart, name, ns=DRAWINGML_CHART_NS)
        for holder in holders:
            properties = shape_properties(holder)
            if properties is not None:
                yield properties


# ---------------------------------------------------------------------------
# One point, a series' line, its axis group and its error bars
# ---------------------------------------------------------------------------

POINT_MARKER_PLOTS = ("lineChart", "scatterChart", "radarChart", "stockChart")
"""The plots that draw a series as a line through markers, whose point is
coloured by its marker and the segment leading to it rather than by a fill.
A three-dimensional line plot draws each series as a ribbon without markers,
filled like a bar."""


def chart_has_series(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a chart on the sheet plots the series the rule names: what the point, line,
    axis-group and error-bar rules set a property of."""
    return next(plotted_series(doc, rule), None) is not None


def point_paints(
    plot: ET.Element,
    series: ET.Element,
    point: ET.Element,
    index: int,
) -> list[ET.Element]:
    """The solid fills one ``c:dPt`` paints its point with.

    A bar, slice or area is its fill. A point of a line is its marker and
    the segment drawn to it: its line's fill counts only past the first
    point, to which no segment leads, and its marker's fill only when the
    point draws a marker at all (see :func:`point_marker_shown`).
    """
    own = shape_properties(point)
    holders = [own]
    if local_name(plot.tag) in POINT_MARKER_PLOTS:
        holders = [first_child(own, "ln", ns=DRAWINGML_NS)] if index > 0 else []
        if point_marker_shown(plot, series, point):
            holders.append(shape_properties(first_child(point, "marker", ns=DRAWINGML_CHART_NS)))
    return [fill for holder in holders if (fill := stated_fill(holder)) is not None]


def point_marker_shown(plot: ET.Element, series: ET.Element, point: ET.Element) -> bool:
    """Whether a point of a line draws a marker.

    The point's own ``c:marker/c:symbol`` decides, then what the series
    draws (:func:`series_marker_shown`).
    """
    symbol = first_child(first_child(point, "marker", ns=DRAWINGML_CHART_NS), "symbol", ns=DRAWINGML_CHART_NS)
    if symbol is not None:
        return unqualified_attr(symbol, "val", "") != "none"
    return series_marker_shown(plot, series)


def series_marker_shown(plot: ET.Element, series: ET.Element) -> bool:
    """Whether a series draws a marker at its points.

    Only the plots that draw a line through markers (:data:`POINT_MARKER_PLOTS`)
    draw one. The series' ``c:marker/c:symbol`` decides, a symbol of
    ``none`` drawing no marker, and a series stating none draws the
    automatic marker. A line plot's own ``c:marker`` switch does not hide
    it: LibreOffice draws the automatic markers with the switch off, and a
    line chart without markers is written with the symbol ``none``.
    """
    if local_name(plot.tag) not in POINT_MARKER_PLOTS:
        return False
    symbol = first_child(first_child(series, "marker", ns=DRAWINGML_CHART_NS), "symbol", ns=DRAWINGML_CHART_NS)
    return symbol is None or unqualified_attr(symbol, "val", "") != "none"


def point_value(doc: OpenXmlPackage, series: ET.Element, index: int) -> str | None:
    """The value a series plots at one zero-based point, or None when that cannot be read.

    A reference reads the cell, or, when it names no cells one row or
    column at a time, its cache, in which a point left out is blank. A cell
    computed by a formula answers None, since its value may not be cached.
    """
    source = data_source(data_holder(series, "val"))
    if source is None:
        return None
    name = local_name(source.tag)
    if name in ("numRef", "strRef"):
        cells = referenced_cells(doc, text_of_xml(first_child(source, "f", ns=DRAWINGML_CHART_NS)))
        if cells is None:
            cached = cached_point_texts(source)
            return cached.get(index, "") if cached else None
        if index >= len(cells):
            return None
        sheet, address = cells[index]
        if doc.excel_formula_text(sheet, address):
            return None
        return doc.excel_cell_raw_text(sheet, address)
    if name == "v":
        return text_of_xml(source) if index == 0 else None
    for position, point in enumerate(child_elements(source, "pt", ns=DRAWINGML_CHART_NS)):
        stated = xsd_unsigned_int_value(unqualified_attr(point, "idx", ""))
        if (position if stated is None else stated) == index:
            return point_text(point)
    return ""


def point_in_series(doc: OpenXmlPackage, series: ET.Element, index: int) -> bool:
    """Whether a series plots a point at one zero-based index, when it can tell.

    A point whose value is blank draws nothing, so it is not plotted.
    """
    count = point_count(doc, series)
    if count and index >= count:
        return False
    value = point_value(doc, series, index)
    return value is None or bool(value.strip())


def chart_point_plotted(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a named series of a chart on the sheet plots the named point, whose colour the
    rule sets."""
    index = rule.integer("point_index", minimum=1)
    return index is not None and any(
        point_in_series(doc, series, index - 1) for _plot, series in plotted_series(doc, rule)
    )


def check_excel_chart_point_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour one data point of a series is painted, apart from the rest of it.

    Format Data Point writes a ``c:dPt`` for the point, by its zero-based
    ``c:idx``, whose shape properties override the series' own for that
    point alone (see :func:`point_paints` for which of them paint it). A
    point the series does not plot, past its last point or with a blank
    value, shows nothing, so a ``c:dPt`` there does not answer. The colour
    is compared as the chart paints it, a theme colour resolved through the
    workbook's theme.
    """
    index = rule.integer("point_index", minimum=1)
    expected = text_value(rule, "expected_color")
    if index is None or not expected:
        return False
    theme = doc.excel_theme_root()
    for plot, series in plotted_series(doc, rule):
        if not point_in_series(doc, series, index - 1):
            continue
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS):
            stated = xsd_unsigned_int_value(
                unqualified_attr(first_child(point, "idx", ns=DRAWINGML_CHART_NS), "val", "")
            )
            if stated == index - 1 and any(
                fill_carries_color(fill, expected, None, theme)
                for fill in point_paints(plot, series, point, index - 1)
            ):
                return True
    return False


LINE_DASHES = (
    "solid", "dot", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot",
    "sysDash", "sysDot", "sysDashDot", "sysDashDotDot",
)
"""The preset dash patterns ``a:prstDash`` offers, as the Dash type list shows them."""


LINE_FILLS = ("solidFill", "gradFill", "pattFill")
"""The fills an ``a:ln`` draws its line with."""


def series_outline(plot: ET.Element, series: ET.Element) -> ET.Element | None:
    """The line a series states for itself, or None when it states none or hides it.

    A series stating no ``a:ln`` is drawn with its chart style's line, whose
    width and dash the file does not say. A line or scatter plot draws the
    connecting line of an ``a:ln`` stating no fill in the style's colour, but
    the style of a bar, area or pie plot draws no outline, so there an
    ``a:ln`` giving only a width or a dash draws nothing -- LibreOffice saves
    it back as ``a:noFill`` -- and the line has to state its fill.
    """
    line = first_child(shape_properties(series), "ln", ns=DRAWINGML_NS)
    if line is None or first_child(line, "noFill", ns=DRAWINGML_NS) is not None:
        return None
    if local_name(plot.tag) not in POINT_MARKER_PLOTS and not any(
        first_child(line, fill, ns=DRAWINGML_NS) is not None for fill in LINE_FILLS
    ):
        return None
    return line


def check_excel_chart_series_line_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how wide one series draws its line, in points, and with what dash.

    The line of a line or scatter series is its connecting line; that of a
    bar or area series is its outline, drawn only when its fill is stated
    (see :func:`series_outline`). ``a:ln@w`` is EMUs, 12700 to the point. A stated line with no ``a:prstDash`` is solid, which is the
    dash's default; a custom dash is none of the presets.
    """
    width = rule.number("expected_width_points")
    dash = choice(rule, "expected_dash", LINE_DASHES)
    if (width is None and not dash) or (rule.params.get("expected_dash") and not dash):
        return False
    for plot, series in plotted_series(doc, rule):
        line = series_outline(plot, series)
        if line is None:
            continue
        stated_width = dml_line_width_value(unqualified_attr(line, "w", ""))
        if width is not None and (
            stated_width is None or not numbers_close(stated_width / EMU_PER_POINT, width, POINT_TOLERANCE)
        ):
            continue
        if dash:
            if first_child(line, "custDash", ns=DRAWINGML_NS) is not None:
                continue
            preset = first_child(line, "prstDash", ns=DRAWINGML_NS)
            if unqualified_attr(preset, "val", "solid") != dash:
                continue
        return True
    return False


def chart_has_axis(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a chart on the sheet has an axis of the named role, whose order the rule sets."""
    return next(chart_axes(doc, rule), None) is not None


def check_excel_chart_axis_reversed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether an axis runs backwards: Categories (or Values) in reverse order.

    ``c:scaling/c:orientation`` is ``minMax`` unless it says ``maxMin``,
    which is what the checkbox writes. A chart is judged on the axes of the
    role it draws, every one of which has to run the way the rule says; the
    order is how the plot is laid out, so a chart drawing no axis of the
    role is judged on the hidden ones. A hidden secondary axis a combination
    chart adds therefore does not decide it. Reversing asks one chart to run
    backwards; restoring the order asks it of every chart having such an
    axis, so a second chart added in the normal order does not answer.
    """
    expected = rule.boolean("expected_reversed", default=True)
    if expected is None:
        return False
    wanted = choice(rule, "axis", AXES)
    if rule.params.get("axis") and not wanted:
        return False
    verdicts = []
    for chart in charts(doc, rule):
        roles = axis_roles(chart)
        axes = [axis for axis in chart_axis_elements(chart) if not wanted or roles.get(axis_id(axis)) == wanted]
        drawn = [axis for axis in axes if axis_drawn(doc, axis) is not False]
        if axes:
            verdicts.append(all(axis_reversed(axis) == expected for axis in drawn or axes))
    return any(verdicts) if expected else bool(verdicts) and all(verdicts)


def axis_reversed(axis: ET.Element) -> bool:
    """Whether one axis runs from its maximum to its minimum."""
    orientation = first_child(first_child(axis, "scaling", ns=DRAWINGML_CHART_NS), "orientation", ns=DRAWINGML_CHART_NS)
    return unqualified_attr(orientation, "val", "minMax") == "maxMin"


ERROR_BAR_VALUES = {
    "fixed_value": "fixedVal",
    "percentage": "percentage",
    "standard_deviation": "stdDev",
    "standard_error": "stdErr",
    "custom": "cust",
}
"""The error amounts the Format Error Bars pane offers, as ``c:errValType`` spells them."""

ERROR_BAR_DIRECTIONS = ("both", "plus", "minus")
"""Which way the bars reach from a point, as ``c:errBarType`` spells it."""


ZERO_LENGTH_ERROR_BARS = ("fixedVal", "percentage", "stdDev")
"""The error amounts ``c:val`` scales, which a value of 0 makes no length at all."""


def error_bars_reach(bars: ET.Element) -> bool:
    """Whether one ``c:errBars`` draws anything past the points.

    A fixed value, a percentage or a number of standard deviations of 0
    draws bars of no length, which show nothing once their end caps are off
    (``c:noEndCap``). Custom bars draw only the sides whose ``c:plus`` or
    ``c:minus`` states values, by a reference or a literal, and the sides
    ``c:errBarType`` reaches.
    """
    kind = unqualified_attr(first_child(bars, "errValType", ns=DRAWINGML_CHART_NS), "val", "fixedVal")
    if kind in ZERO_LENGTH_ERROR_BARS:
        amount = finite_float_text(unqualified_attr(first_child(bars, "val", ns=DRAWINGML_CHART_NS), "val", ""))
        return not (amount == 0 and flag_shown(bars, "noEndCap"))
    if kind != "cust":
        return True
    direction = unqualified_attr(first_child(bars, "errBarType", ns=DRAWINGML_CHART_NS), "val", "both")
    sides = {"plus": ("plus",), "minus": ("minus",)}.get(direction, ("plus", "minus"))
    return any(error_values_stated(first_child(bars, side, ns=DRAWINGML_CHART_NS)) for side in sides)


def error_values_stated(holder: ET.Element | None) -> bool:
    """Whether a ``c:plus`` or ``c:minus`` states values: a reference naming cells, or a literal holding points."""
    source = data_source(holder)
    if source is None:
        return False
    if local_name(source.tag) in ("numRef", "strRef"):
        return bool(text_of_xml(first_child(source, "f", ns=DRAWINGML_CHART_NS)).strip())
    if local_name(source.tag) == "v":
        return bool(text_of_xml(source).strip())
    return bool(child_elements(source, "pt", ns=DRAWINGML_CHART_NS))


def check_excel_chart_error_bars(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that one series draws error bars, and of what amount and direction.

    Error bars are the ``c:errBars`` of the series. ``c:errValType`` states
    the amount -- a fixed value, a percentage, standard deviations, the
    standard error or custom values -- and ``c:errBarType`` whether they
    reach both ways (its default), only up or only down. Bars formatted
    with no line, or of no length and without end caps (see
    :func:`error_bars_reach`), are not drawn. A scatter series may draw X
    and Y bars, and either answers.
    """
    kind = ERROR_BAR_VALUES.get(text_value(rule, "expected_type"), "")
    direction = choice(rule, "expected_direction", ERROR_BAR_DIRECTIONS)
    if (rule.params.get("expected_type") and not kind) or (rule.params.get("expected_direction") and not direction):
        return False
    for series in chart_series(doc, rule):
        for bars in child_elements(series, "errBars", ns=DRAWINGML_CHART_NS):
            if not line_drawn(bars) or not error_bars_reach(bars):
                continue
            stated_kind = unqualified_attr(first_child(bars, "errValType", ns=DRAWINGML_CHART_NS), "val", "fixedVal")
            stated_direction = unqualified_attr(
                first_child(bars, "errBarType", ns=DRAWINGML_CHART_NS), "val", "both"
            )
            if (not kind or stated_kind == kind) and (not direction or stated_direction == direction):
                return True
    return False


# ---------------------------------------------------------------------------
# How a chart's text is formatted
# ---------------------------------------------------------------------------

CHART_TEXT_ELEMENTS = ("title", "category_axis", "value_axis", "legend", "data_labels")
"""The chart elements whose text Format > Font formats as one."""


def default_run_properties(holder: ET.Element | None) -> ET.Element | None:
    """The ``a:defRPr`` a text-properties element's first paragraph states for its text."""
    paragraph = first_child(holder, "p", ns=DRAWINGML_NS)
    return first_child(first_child(paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS)


def text_pieces(doc: OpenXmlPackage, space: ET.Element, element: str) -> list[list[ET.Element | None]]:
    """The run properties one element's text is drawn with, one chain per piece of text.

    Each chain lists, most specific first, the properties a piece of text
    takes a setting from: a run of a typed title takes its own ``a:rPr``,
    then its paragraph's ``a:defRPr``; the text of an axis, the legend, the
    data labels or a title read from a cell takes the ``c:txPr`` of its
    element. Every chain ends with the ``c:txPr`` the whole chart states.
    An element the chart does not show has no pieces, and neither does an
    axis drawn without its labels (see :func:`axis_labels_shown`); an axis
    that may or may not be drawn (:func:`axis_drawn`) has its pieces. The data
    labels are each series' label group and each point's own label that is
    drawn (:func:`series_labels_visible`). A label that may or may not be
    drawn has its pieces, so its text has to be formatted as asked too.
    """
    chart = first_child(space, "chart", ns=DRAWINGML_CHART_NS)
    whole = default_run_properties(first_child(space, "txPr", ns=DRAWINGML_CHART_NS))

    def own(holder: ET.Element | None) -> list[ET.Element | None]:
        return [default_run_properties(first_child(holder, "txPr", ns=DRAWINGML_CHART_NS)), whole]

    if chart is None:
        return []
    if element == "title":
        title = chart_title(chart)
        if title is None:
            return []
        rich = first_child(first_child(title, "tx", ns=DRAWINGML_CHART_NS), "rich", ns=DRAWINGML_CHART_NS)
        if rich is None:
            return [own(title)]
        pieces = []
        for paragraph in child_elements(rich, "p", ns=DRAWINGML_NS):
            base = first_child(first_child(paragraph, "pPr", ns=DRAWINGML_NS), "defRPr", ns=DRAWINGML_NS)
            for run in child_elements(paragraph, "r", ns=DRAWINGML_NS):
                if text_of_xml(first_child(run, "t", ns=DRAWINGML_NS)):
                    pieces.append([first_child(run, "rPr", ns=DRAWINGML_NS), base, whole])
        return pieces
    if element in ("category_axis", "value_axis"):
        roles = axis_roles(chart)
        wanted = element.split("_")[0]
        return [
            own(axis)
            for axis in chart_axis_elements(chart)
            if roles.get(axis_id(axis)) == wanted
            and axis_drawn(doc, axis) is not False
            and axis_labels_shown(axis)
        ]
    if element == "legend":
        return [own(first_child(chart, "legend", ns=DRAWINGML_CHART_NS))] if legend_shown(chart) else []
    pieces = []
    for plot in chart_plots(chart):
        for series in child_elements(plot, "ser", ns=DRAWINGML_CHART_NS):
            labels = series_labels(plot, series)
            group = own(labels)
            if labels_visible(doc, labels, plot, series) is not False:
                pieces.append(group)
            # A point's own label takes its text properties first from its
            # own c:txPr, then from its group's.
            pieces.extend(
                [default_run_properties(first_child(label, "txPr", ns=DRAWINGML_CHART_NS)), *group]
                for label in point_labels(labels)
                if point_label_visible(doc, label, plot) is not False
            )
    return pieces


def axis_labels_shown(axis: ET.Element) -> bool:
    """Whether an axis draws its tick labels: ``c:tickLblPos`` of ``none`` draws none."""
    position = first_child(axis, "tickLblPos", ns=DRAWINGML_CHART_NS)
    return unqualified_attr(position, "val", "nextTo") != "none"


def chain_setting(chain: Sequence[ET.Element | None], read: Callable[[ET.Element], object]) -> object:
    """The first setting a chain of run properties states, or None when none states it."""
    for properties in chain:
        if properties is not None and (value := read(properties)) is not None:
            return value
    return None


def stated_fill_of(properties: ET.Element) -> ET.Element | None:
    """The fill one run-properties element states for its text, or None when it states none."""
    return next(
        (child for child in child_elements(properties) if local_name(child.tag) in FILL_ELEMENTS),
        None,
    )


def piece_formatted(
    chain: Sequence[ET.Element | None],
    size: float | None,
    bold: bool | None,
    color: str,
    theme: ET.Element | None,
) -> bool:
    """Whether one piece of chart text is drawn at a size, a weight and a colour.

    ``a:defRPr@sz`` and ``a:rPr@sz`` are hundredths of a point. A setting
    no properties along the chain state is left to the chart's style, which
    the file does not record, so it answers nothing.
    """
    if size is not None:
        stated = chain_setting(chain, lambda item: dml_text_font_size_value(unqualified_attr(item, "sz", None)))
        if not isinstance(stated, int) or not numbers_close(stated / 100, size, POINT_TOLERANCE):
            return False
    if bold is not None:
        stated = chain_setting(chain, lambda item: unqualified_attr(item, "b", None))
        if stated is None or (str(stated).strip().lower() in ("1", "true")) != bold:
            return False
    if color:
        fill = chain_setting(chain, stated_fill_of)
        if not isinstance(fill, ET.Element) or local_name(fill.tag) != "solidFill":
            return False
        if not fill_carries_color(fill, color, None, theme):
            return False
    return True


def chart_shows_text_element(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a chart on the sheet shows the element whose text the rule formats."""
    element = choice(rule, "element", CHART_TEXT_ELEMENTS)
    return bool(element) and any(text_pieces(doc, space, element) for space in chart_spaces(doc, rule))


def check_excel_chart_text_format(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the font size, weight and colour of one chart element's text.

    The element is the chart title, the labels of the category or value
    axis, the legend, or the data labels (see :func:`text_pieces` for where
    each takes its formatting from). Every piece of the element's text on
    one chart has to be drawn the way the rule says, since a title half
    bold is not a bold title. ``expected_bold`` false asks for the bold to
    be taken off, which every chart showing the element has to answer, so a
    second chart added with plain text does not.
    """
    element = choice(rule, "element", CHART_TEXT_ELEMENTS)
    size = rule.number("expected_size_points")
    bold = rule.boolean("expected_bold", default=None)
    color = text_value(rule, "expected_color")
    if not element or (size is None and bold is None and not color):
        return False
    if "expected_bold" in rule.params and bold is None:
        return False
    theme = doc.excel_theme_root()
    verdicts = [
        all(piece_formatted(chain, size, bold, color, theme) for chain in pieces)
        for space in chart_spaces(doc, rule)
        if (pieces := text_pieces(doc, space, element))
    ]
    if bold is False:
        return bool(verdicts) and all(verdicts)
    return any(verdicts)


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_chart_count", check_excel_chart_count),
    RuleSpec("excel_chart_type", check_excel_chart_type),
    RuleSpec("excel_chart_style_id", check_excel_chart_style_id),
    # The submission, with the cells read from the recalculated copy: a
    # LibreOffice save replaces a title read from a cell with fixed text, and
    # drops the shapes drawn over a chart, whose text excel_chart_text reads.
    RuleSpec("excel_chart_title_text", check_excel_chart_title_text, adapter=RuleAdapter.RULE_RECALCULATED),
    RuleSpec("excel_chart_text", check_excel_chart_text, adapter=RuleAdapter.RULE_RECALCULATED),
    RuleSpec("excel_chart_legend_present", check_excel_chart_legend_present),
    RuleSpec("excel_chart_legend_position", check_excel_chart_legend_position),
    RuleSpec("excel_chart_axis_present", check_excel_chart_axis_present),
    RuleSpec("excel_chart_axis_scale", check_excel_chart_axis_scale),
    RuleSpec("excel_chart_axis_tick_mark", check_excel_chart_axis_tick_mark),
    RuleSpec("excel_chart_axis_title", check_excel_chart_axis_title),
    RuleSpec(
        "excel_chart_axis_number_format",
        check_excel_chart_axis_number_format,
        adapter=RuleAdapter.RULE_RECALCULATED,
    ),
    RuleSpec("excel_chart_axis_text_rotation", check_excel_chart_axis_text_rotation),
    RuleSpec("excel_chart_axis_line_visible", check_excel_chart_axis_line_visible),
    RuleSpec("excel_chart_gridlines", check_excel_chart_gridlines),
    RuleSpec("excel_chart_axis_pair_count", check_excel_chart_axis_pair_count),
    RuleSpec("excel_chart_series_name", check_excel_chart_series_name, adapter=RuleAdapter.RULE_RECALCULATED),
    RuleSpec("excel_chart_series_names", check_excel_chart_series_names, adapter=RuleAdapter.RULE_RECALCULATED),
    RuleSpec("excel_chart_series_values", check_excel_chart_series_values, adapter=RuleAdapter.RULE_RECALCULATED),
    RuleSpec(
        "excel_chart_series_categories", check_excel_chart_series_categories, adapter=RuleAdapter.RULE_RECALCULATED
    ),
    RuleSpec("excel_chart_series_reference", check_excel_chart_series_reference),
    RuleSpec("excel_chart_series_fill_color", check_excel_chart_series_fill_color),
    RuleSpec("excel_chart_series_line_color", check_excel_chart_series_line_color),
    RuleSpec("excel_chart_series_overlap", check_excel_chart_series_overlap),
    RuleSpec("excel_chart_trendline", check_excel_chart_trendline),
    RuleSpec("excel_chart_data_labels", check_excel_chart_data_labels),
    RuleSpec("excel_chart_data_label_content", check_excel_chart_data_label_content),
    RuleSpec(
        "excel_chart_data_label_number_format",
        check_excel_chart_data_label_number_format,
        adapter=RuleAdapter.RULE_RECALCULATED,
    ),
    RuleSpec("excel_chart_point_data_label", check_excel_chart_point_data_label),
    RuleSpec("excel_chart_area_fill", check_excel_chart_area_fill),
    RuleSpec("excel_chart_point_color", check_excel_chart_point_color, target=chart_point_plotted),
    RuleSpec("excel_chart_series_line_style", check_excel_chart_series_line_style, target=chart_has_series),
    RuleSpec("excel_chart_axis_reversed", check_excel_chart_axis_reversed, target=chart_has_axis),
    RuleSpec("excel_chart_error_bars", check_excel_chart_error_bars, target=chart_has_series),
    RuleSpec("excel_chart_text_format", check_excel_chart_text_format, target=chart_shows_text_element),
]
