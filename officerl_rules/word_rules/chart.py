#!/usr/bin/env python3
"""Structural rules for charts embedded in a Word document.

Charts are selected through the ``c:chart`` relationships the main document
actually draws: a ``c:chart`` in the graphic of a ``w:drawing`` that sits in a
run. Every rule requires ``chart_index``, the one-based position of exactly
one such drawing in document order.

The rules describe visible chart concepts rather than serialized XML tokens:
the data a chart plots, its type, titles, legend, axes, labels, markers, and
built-in style. Numeric values are compared as numbers, while labels are
compared with whitespace removed and letter case folded because Office may
split them across runs.
"""
from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Iterable

from ..models import RuleDefinition
from ..ooxml import (
    DRAWINGML_CHART_NS,
    DRAWINGML_NS,
    OpenXmlPackage,
    REL_NS,
    WORDPROCESSING_DRAWING_NS,
    WORDPROCESSINGML_NS,
    child_elements,
    descendants,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    ns_attr,
    numbers_close,
    qname,
    relationship_uri,
    text_of_xml,
    unqualified_attr,
    xsd_boolean_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    CHART_VALUE_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    SeenObject,
    compare_color,
    drawing_color_rgb,
    norm_key,
    objects_outgrow_seed,
    office_2007_document,
    seed_in_scope,
    stated_choice,
)
from .drawing_picture import WORD_DML_LINE_FILLS, first_fill, paint_shown
from .word_dom import word_document_theme, word_effective_elements, word_effective_parent


WORD_CHART_TYPES = {
    "line": ("lineChart", "line3DChart"),
    "pie": ("pieChart", "pie3DChart", "ofPieChart"),
    "doughnut": ("doughnutChart",),
    "scatter": ("scatterChart",),
    "area": ("areaChart", "area3DChart"),
    "radar": ("radarChart",),
    "bubble": ("bubbleChart",),
    "stock": ("stockChart",),
    "surface": ("surfaceChart", "surface3DChart"),
}
WORD_CHART_AXES = {
    "category": ("catAx", "dateAx"),
    "value": ("valAx",),
}
"""The axis elements of each semantic kind. A scatter or bubble plot has no
category axis: its X axis is a ``c:valAx`` too, and is read as the category
(horizontal) axis (:func:`chart_axis_kinds`)."""
WORD_CHART_XY_PLOTS = frozenset({"scatterChart", "bubbleChart"})
"""Plots that place their points by two value axes, X and Y."""
WORD_CHART_GRIDLINES = {
    "major": ("majorGridlines",),
    "minor": ("minorGridlines",),
    "all": ("majorGridlines", "minorGridlines"),
}
WORD_CHART_DATA_LABEL_CONTENTS = {
    "value": "showVal",
    "category_name": "showCatName",
    "series_name": "showSerName",
    "percentage": "showPercent",
    "bubble_size": "showBubbleSize",
}
WORD_CHART_LEGEND_POSITIONS = {
    "bottom": "b",
    "left": "l",
    "right": "r",
    "top": "t",
    "top_right": "tr",
}
WORD_CHART_CATEGORY_CACHES = ("cat", "xVal")
WORD_CHART_VALUE_CACHES = ("val", "yVal")
WORDPROCESSING_GROUP_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
CHART_GRAPHIC_HOLDERS = frozenset(
    {
        qname(WORDPROCESSING_DRAWING_NS, "inline"),
        qname(WORDPROCESSING_DRAWING_NS, "anchor"),
        qname(WORDPROCESSING_GROUP_NS, "graphicFrame"),
    }
)
"""The elements whose ``a:graphic`` can carry a chart in a Word drawing: an
inline or floating drawing, or a graphic frame inside a group or canvas."""


# ---------------------------------------------------------------------------
# Finding the chart
# ---------------------------------------------------------------------------


def stated_flag(
    element: ET.Element | None,
    name: str = "val",
    *,
    default: bool = False,
) -> bool:
    """Read a chart ``CT_Boolean`` element.

    ``default`` answers for an absent element. A present element without the
    attribute is on, because the chart schema gives ``CT_Boolean/@val`` the
    default ``true``.
    """
    if element is None:
        return default
    value = unqualified_attr(element, name, "")
    return xsd_boolean_value(value) if value else True


def chart_switch(
    doc: OpenXmlPackage,
    holder: ET.Element | None,
    name: str,
    *,
    unstated: bool | None = None,
) -> bool | None:
    """Whether a chart switch Word and LibreOffice read differently is on, or None when that cannot be told.

    These are the label contents such as ``c:showVal`` and ``c:varyColors``.
    A switch stating its value is read as stated. One written without a
    ``val`` is on by the schema, as both read it, except in a document
    claiming Office 2007 (:func:`~..rules_common.office_2007_document`),
    where LibreOffice reads it off. ``unstated`` is what both read a switch
    the file leaves out as, for a switch they agree on (``c:varyColors`` is
    off); otherwise an unstated switch is off in a document claiming Office
    2007 and cannot be told in any other, where LibreOffice shows it and
    Word does not.
    """
    switch = first_child(holder, name, ns=DRAWINGML_CHART_NS)
    office_2007 = office_2007_document(doc)
    if switch is None:
        if unstated is not None:
            return unstated
        return False if office_2007 else None
    value = unqualified_attr(switch, "val", "")
    if not value:
        return None if office_2007 else True
    return xsd_boolean_value(value)


def any_shown(verdicts: Iterable[bool | None]) -> bool | None:
    """Whether one of several things is shown: yes when one is, no when none can be, else None."""
    found = list(verdicts)
    if True in found:
        return True
    return None if None in found else False


def drawn_chart_holder(chart: ET.Element, parents: dict[ET.Element, ET.Element]) -> ET.Element | None:
    """The element one ``c:chart`` is drawn by, or None when it does not sit where Word draws it.

    The chart has to be the graphic data of an inline or floating drawing,
    or of a graphic frame in a group or canvas -- that drawing or frame
    (:data:`CHART_GRAPHIC_HOLDERS`) is the holder -- and the ``w:drawing``
    that holds it has to be run content. ``w:p`` does not allow a
    ``w:drawing`` as a child, so a drawing outside a run is not shown: Word
    reports the file as damaged and LibreOffice drops the chart.
    """
    graphic_data = word_effective_parent(chart, parents)
    graphic = word_effective_parent(graphic_data, parents)
    holder = word_effective_parent(graphic, parents)
    if (
        graphic_data is None
        or graphic_data.tag != qname(DRAWINGML_NS, "graphicData")
        or graphic is None
        or graphic.tag != qname(DRAWINGML_NS, "graphic")
        or holder is None
        or holder.tag not in CHART_GRAPHIC_HOLDERS
    ):
        return None
    drawing = word_effective_parent(holder, parents)
    if holder.tag == qname(WORDPROCESSING_GROUP_NS, "graphicFrame"):
        while drawing is not None and drawing.tag != qname(WORDPROCESSINGML_NS, "drawing"):
            drawing = parents.get(drawing)
    if drawing is None or drawing.tag != qname(WORDPROCESSINGML_NS, "drawing"):
        return None
    run = word_effective_parent(drawing, parents)
    return holder if run is not None and run.tag == qname(WORDPROCESSINGML_NS, "r") else None


def drawn_charts(doc: OpenXmlPackage) -> list[tuple[str, ET.Element]]:
    """The relationship-bound chart parts the body draws, in drawing order, each with the element drawing it.

    The element is the chart's holder (:func:`drawn_chart_holder`). A part
    drawn twice is taken once, with its first drawing.
    """
    relationships = doc.rels("word/document.xml")
    document = doc.word_document()
    parents = (
        {child: parent for parent in document.iter() for child in parent}
        if document is not None
        else {}
    )
    drawn: list[tuple[str, ET.Element]] = []
    for chart in word_effective_elements(document, {"chart"}):
        holder = drawn_chart_holder(chart, parents) if chart.tag == qname(DRAWINGML_CHART_NS, "chart") else None
        if holder is None:
            continue
        relation = relationships.get(ns_attr(chart, REL_NS, "id", ""))
        if (
            relation is None
            or relation.get("type", "") != relationship_uri("chart")
            or relation.get("mode", "").lower() == "external"
        ):
            continue
        path = relation.get("path", "")
        if path and doc.has(path) and all(path != known for known, _holder in drawn):
            drawn.append((path, holder))
    return drawn


def chart_drawings(doc: OpenXmlPackage) -> list[tuple[str, str]]:
    """The relationship-bound chart parts the body draws (:func:`drawn_charts`), each with its drawing's name.

    The name is the ``wp:docPr`` name of the drawing showing the chart, or
    the ``cNvPr`` name of its frame in a group or canvas; Word and
    LibreOffice keep it when they save, while LibreOffice renumbers the
    chart parts.
    """
    named: list[tuple[str, str]] = []
    for path, holder in drawn_charts(doc):
        properties = first_child(holder, "docPr", ns=WORDPROCESSING_DRAWING_NS)
        if properties is None:
            properties = first_child(holder, "cNvPr", ns=WORDPROCESSING_GROUP_NS)
        named.append((path, unqualified_attr(properties, "name", "")))
    return named


def chart_extent(holder: ET.Element) -> tuple[int, int] | None:
    """The width and height in EMUs a chart is drawn at: its drawing's ``wp:extent``, or its frame's ``a:ext``."""
    extent = first_child(holder, "extent", ns=WORDPROCESSING_DRAWING_NS)
    if extent is None:
        extent = first_child(first_child(holder, "xfrm", ns=WORDPROCESSING_GROUP_NS), "ext", ns=DRAWINGML_NS)
    width = xsd_unsigned_int_value(unqualified_attr(extent, "cx", ""))
    height = xsd_unsigned_int_value(unqualified_attr(extent, "cy", ""))
    return (width, height) if width is not None and height is not None else None


def seen_chart(doc: OpenXmlPackage, path: str, holder: ET.Element, level: int) -> SeenObject:
    """What one drawn chart shows, for telling a seed chart kept (:func:`chart_index_outgrows_seed`).

    It is known by the text it draws (:func:`chart_drawn_pieces`) -- its
    titles, series names, categories and values, which a chart copied to
    stand in for it repeats -- and, showing none, by the size it is drawn
    at, put at the origin.
    """
    root = doc.xml(path)
    text = "\n".join(chart_drawn_pieces(root)) if root is not None else ""
    extent = chart_extent(holder)
    place = (0, 0, *extent) if extent is not None and not norm_key(text) else None
    return SeenObject(level, "chart", place, text)


def chart_index_outgrows_seed(doc: OpenXmlPackage, index: int) -> bool:
    """Whether the charts up to ``chart_index`` stand for more charts than they did in the seed.

    ``chart_index`` counts the charts the body draws, so a chart the
    submission adds before the seed's -- a copy of it drawn 1.5 mm square,
    or hidden behind the text -- becomes the indexed chart, and giving the
    copy the asked type or title earns the reward while the chart the
    document shows is unchanged. The charts up to the index answer, and the
    seed's chart pushed past it still stands for one (:func:`seen_chart`),
    so where the charts answering, or standing for a seed chart that
    answered, outnumber the seed's, which chart the index names is not
    settled (:func:`~..rules_common.objects_outgrow_seed`). An index the
    seed has no chart at names a chart the task adds.
    """
    seed = seed_in_scope(doc)
    if seed is None or index > len(drawn_charts(seed)):
        return False

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        return [
            seen_chart(package, path, holder, int(position < index))
            for position, (path, holder) in enumerate(drawn_charts(package))
        ]

    return objects_outgrow_seed(doc, objects, closest=False)


def word_chart_paths(doc: OpenXmlPackage) -> list[str]:
    """Return relationship-bound body chart parts in drawing order (:func:`chart_drawings`)."""
    return [path for path, _name in chart_drawings(doc)]


def selected_chart(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> tuple[str, ET.Element] | None:
    """Return the one chart part selected by its required drawing index.

    None is selected where the charts up to the index stand for more charts
    than in the seed (:func:`chart_index_outgrows_seed`).
    """
    paths = word_chart_paths(doc)
    index = rule.integer("chart_index", minimum=1)
    if index is None or index > len(paths) or chart_index_outgrows_seed(doc, index):
        return None
    path = paths[index - 1]
    root = doc.xml(path)
    return (path, root) if root is not None else None


def seed_chart_selected(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None) -> bool:
    """Whether ``chart_index`` still selects the chart it selects in the task's seed.

    A negated assertion -- no title, no legend, no gridlines, no markers, a
    label component not shown -- is one another chart may meet too, and
    ``chart_index`` counts charts: deleting an earlier chart moves the next
    one onto the index. So a negation holds only of the seed's chart. It is
    known by its drawing's name (:func:`chart_drawings`): the chart at the
    index has to carry the name the seed's chart there carries. Where the
    seed's name cannot tell its charts apart -- empty, or shared with
    another chart -- no chart of the seed may be missing instead. An index
    beyond the seed's charts names a chart the task adds, which no deletion
    moves there. Without the seed none of this can be told, and the
    negation fails.
    """
    seed = context.seed_document() if context is not None else None
    index = rule.integer("chart_index", minimum=1)
    if seed is None or index is None:
        return False
    before = chart_drawings(seed)
    after = chart_drawings(doc)
    if index > len(before):
        return True
    if index > len(after):
        return False
    names = [norm_key(name) for _path, name in before]
    name = names[index - 1]
    if name and names.count(name) == 1:
        return norm_key(after[index - 1][1]) == name
    return len(after) >= len(before)


# ---------------------------------------------------------------------------
# Reading the chart's parts
# ---------------------------------------------------------------------------


def chart_element(root: ET.Element | None) -> ET.Element | None:
    """Return the direct ``c:chart`` below a chart-space root."""
    if root is None:
        return None
    if root.tag == f"{{{DRAWINGML_CHART_NS}}}chart":
        return root
    return first_child(root, "chart", ns=DRAWINGML_CHART_NS)


def chart_plot_area(root: ET.Element | None) -> ET.Element | None:
    """Return one chart's direct plot area."""
    return first_child(chart_element(root), "plotArea", ns=DRAWINGML_CHART_NS)


def chart_shown_parts(root: ET.Element) -> list[ET.Element]:
    """The elements holding the text a chart shows, in their XML reading order.

    They are the chart's ``c:title``, then, in plot-area order, the series
    each plot draws (:func:`plot_series`) and each axis, which holds its
    title and display-units label. A series a chart filter hides is kept in
    its plot's ``c:extLst`` (``c15:filteredBarSeries`` and its siblings) and
    is left out: Office and LibreOffice do not draw it.
    """
    chart = chart_element(root)
    parts = [title] if (title := first_child(chart, "title", ns=DRAWINGML_CHART_NS)) is not None else []
    for child in child_elements(chart_plot_area(root)):
        if not child.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}"):
            continue
        name = local_name(child.tag)
        if name.endswith("Chart"):
            parts.extend(plot_series(child))
        elif name in ("catAx", "dateAx", "valAx", "serAx"):
            parts.append(child)
    return parts


def chart_text_pieces(root: ET.Element) -> list[str]:
    """The texts a chart's titles and series show or cache, each piece on its own (:func:`chart_shown_parts`).

    A piece is one paragraph of a title's or label's rich text, its runs
    joined, or one cached name or value (``c:v``). The chart shows them
    apart -- a title above the plot, a series name in the legend, each
    category label under its own bar -- so text running from one into the
    next, the title followed by the first series name, is shown nowhere.
    """
    pieces: list[str] = []
    for part in chart_shown_parts(root):
        for element in part.iter():
            if element.tag == qname(DRAWINGML_CHART_NS, "v"):
                pieces.append(element.text or "")
            elif element.tag == qname(DRAWINGML_NS, "p"):
                pieces.append("".join(text.text or "" for text in element.iter(qname(DRAWINGML_NS, "t"))))
    return pieces


def chart_drawn_pieces(root: ET.Element) -> list[str]:
    """The texts of :func:`chart_text_pieces` a chart draws, for knowing the chart by them.

    They are those of its title, of the series it draws (:func:`drawn_series`)
    and of the axes those series are plotted on (:func:`chart_axis_kinds`);
    what an extension list (``c:extLst``) holds, a series drawing nothing
    and an axis bound to none are drawn by nothing.
    """
    drawn = {id(series) for _plot, series in drawn_series(root)}
    used = chart_axis_kinds(root)
    pieces: list[str] = []
    for part in chart_shown_parts(root):
        name = local_name(part.tag)
        if (name == "ser" and id(part) not in drawn) or (name.endswith("Ax") and axis_id(part) not in used):
            continue
        parents = {child: parent for parent in part.iter() for child in parent}
        for element in part.iter():
            if element.tag not in (qname(DRAWINGML_CHART_NS, "v"), qname(DRAWINGML_NS, "p")):
                continue
            ancestor = parents.get(element)
            while ancestor is not None and local_name(ancestor.tag) != "extLst":
                ancestor = parents.get(ancestor)
            if ancestor is not None:
                continue
            if element.tag == qname(DRAWINGML_CHART_NS, "v"):
                pieces.append(element.text or "")
            else:
                pieces.append("".join(text.text or "" for text in element.iter(qname(DRAWINGML_NS, "t"))))
    return pieces


def axis_id(axis: ET.Element | None) -> str:
    """Return the ``c:axId`` one axis, or one plot's axis reference, states."""
    return unqualified_attr(first_child(axis, "axId", ns=DRAWINGML_CHART_NS), "val", "")


def chart_axis_kinds(root: ET.Element) -> dict[str, str]:
    """The semantic kind (a :data:`WORD_CHART_AXES` key) of each axis a drawn plot uses, by axis id.

    An axis belongs to the chart's picture only when a plot that draws a
    series (:func:`drawn_plots`) names it among its ``c:axId`` references; an
    axis no such plot uses holds no data the chart draws, so what it states
    -- a scale, a title, gridlines -- is not read as the chart's. A
    ``c:catAx`` or ``c:dateAx`` is a category axis and a ``c:valAx`` a value
    axis, except the X axis of a scatter or bubble plot: that plot's
    ``c:valAx`` placed at the bottom or top (``c:axPos`` ``b``/``t``), or,
    when that does not single one out, the first axis the plot names.
    """
    area = chart_plot_area(root)
    axes = {
        axis_id(element): element
        for name in ("catAx", "dateAx", "valAx")
        for element in child_elements(area, name, ns=DRAWINGML_CHART_NS)
    }
    kinds: dict[str, str] = {}
    for plot in drawn_plots(root):
        references = [
            value
            for reference in child_elements(plot, "axId", ns=DRAWINGML_CHART_NS)
            if (value := unqualified_attr(reference, "val", "")) in axes
        ]
        x_axis = None
        if local_name(plot.tag) in WORD_CHART_XY_PLOTS and references:
            horizontal = [
                reference
                for reference in references
                if unqualified_attr(first_child(axes[reference], "axPos", ns=DRAWINGML_CHART_NS), "val", "") in ("b", "t")
            ]
            x_axis = horizontal[0] if len(horizontal) == 1 else references[0]
        for reference in references:
            name = local_name(axes[reference].tag)
            kind = "category" if name != "valAx" or reference == x_axis else "value"
            kinds.setdefault(reference, kind)
    return kinds


def chart_axes(root: ET.Element, axis: str) -> list[ET.Element]:
    """Return the axes of one semantic kind that a drawn plot uses (:func:`chart_axis_kinds`), in plot-area order."""
    kinds = chart_axis_kinds(root)
    return [
        element
        for element in child_elements(chart_plot_area(root))
        if local_name(element.tag) in ("catAx", "dateAx", "valAx")
        and element.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}")
        and kinds.get(axis_id(element)) == axis
    ]


def cache_sequences(series: Iterable[ET.Element], containers: Iterable[str]) -> list[list[str]]:
    """Return each data cache of ``series`` below requested category or value containers.

    The series are ones a plot draws (:func:`plot_series`); a series a
    chart filter hides is not. Each cache is read by :func:`cache_points`;
    a multi-level category cache gives one sequence per level, its first
    level holding the labels next to the axis.
    """
    sequences: list[list[str]] = []
    series = list(series)
    for container_name in containers:
        for container in (
            element
            for item in series
            for element in child_elements(item, container_name, ns=DRAWINGML_CHART_NS)
        ):
            for cache_name in ("strCache", "numCache", "strLit", "numLit", "multiLvlStrCache"):
                for cache in descendants(container, cache_name):
                    count = point_count(cache)
                    holders = (
                        child_elements(cache, "lvl", ns=DRAWINGML_CHART_NS)
                        if cache_name == "multiLvlStrCache"
                        else [cache]
                    )
                    for holder in holders:
                        points = cache_points(holder, count)
                        if points:
                            sequences.append(points)
    return sequences


def point_count(cache: ET.Element) -> int | None:
    """The number of points one chart data cache states (``c:ptCount``), None when unstated."""
    return xsd_unsigned_int_value(
        unqualified_attr(first_child(cache, "ptCount", ns=DRAWINGML_CHART_NS), "val", "")
    )


def cache_points(holder: ET.Element, count: int | None) -> list[str]:
    """The values of one data cache (or one level of a multi-level cache), placed by their ``c:pt/@idx``.

    A cache leaves out the point of a blank cell, so the points are placed
    at their indexes among ``count`` (``c:ptCount``) points, a point left
    out reading as ``""``. A point whose index cannot be read, or lies
    beyond ``count``, leaves the cache unreadable (no points).
    """
    placed: dict[int, str] = {}
    for point in child_elements(holder, "pt", ns=DRAWINGML_CHART_NS):
        index = xsd_unsigned_int_value(unqualified_attr(point, "idx", ""))
        if index is None or (count is not None and index >= count) or index in placed:
            return []
        placed[index] = text_of_xml(first_child(point, "v", ns=DRAWINGML_CHART_NS))
    if not placed:
        return []
    length = count if count is not None else max(placed) + 1
    return [placed.get(index, "") for index in range(length)]


def chart_plots(root: ET.Element | None) -> list[ET.Element]:
    """Return the typed plot elements (``c:barChart``, ``c:lineChart``, ...)."""
    return [
        plot
        for plot in child_elements(chart_plot_area(root))
        if plot.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}")
        and local_name(plot.tag).endswith("Chart")
    ]


def plot_series(plot: ET.Element) -> list[ET.Element]:
    """Return the series one plot element draws."""
    return child_elements(plot, "ser", ns=DRAWINGML_CHART_NS)


def chart_series_count(root: ET.Element) -> int:
    """Return how many series the chart holds across all of its plots."""
    return sum(len(plot_series(plot)) for plot in chart_plots(root))


WORD_CHART_AREA_PLOTS = frozenset(
    {
        "barChart",
        "bar3DChart",
        "areaChart",
        "area3DChart",
        "pieChart",
        "pie3DChart",
        "ofPieChart",
        "doughnutChart",
    }
)
"""Plots that draw each value as an area grown from zero -- a bar, a band, a
slice -- so a value of zero draws nothing there."""


def series_values(plot: ET.Element, series: ET.Element) -> list[float]:
    """The values one series draws: the points of its value cache that read as numbers.

    A point left blank draws nothing, and in a plot drawing areas
    (:data:`WORD_CHART_AREA_PLOTS`) neither does a zero, a bar of no
    height or a slice of no angle.
    """
    values = [
        number
        for sequence in cache_sequences([series], WORD_CHART_VALUE_CACHES)
        for point in sequence
        if (number := finite_float_text(point)) is not None
    ]
    if local_name(plot.tag) in WORD_CHART_AREA_PLOTS:
        return [value for value in values if value != 0]
    return values


def stated_paint_shown(properties: ET.Element | None, part: str) -> bool | None:
    """Whether a ``c:spPr`` paints its fill or its line (:func:`paint_shown`); None when it states neither.

    A part left unstated is painted as the chart style paints it.
    """
    paint = stated_paint(properties, part)
    return None if paint is None else paint_shown(paint)


def marker_paints(marker: ET.Element | None, inherited: ET.Element | None = None) -> bool:
    """Whether a marker paints, unless both its fill and its outline are stated to paint nothing.

    A data point's marker takes what it leaves unstated from its series'
    marker (``inherited``); what neither states the chart style paints.
    """
    layers = [first_child(item, "spPr", ns=DRAWINGML_CHART_NS) for item in (marker, inherited)]

    def shown(part: str) -> bool:
        return next(
            (verdict for properties in layers if (verdict := stated_paint_shown(properties, part)) is not None),
            True,
        )

    return shown("fill") or shown("line")


def series_markers_paint(plot: ET.Element, series: ET.Element) -> bool:
    """Whether one series draws a marker that paints (:func:`series_shows_marker`, :func:`marker_paints`)."""
    marker = first_child(series, "marker", ns=DRAWINGML_CHART_NS)
    symbol = marker_symbol(marker)
    shown = symbol != "none" if symbol and symbol != "auto" else automatic_markers_shown(plot)
    if shown and marker_paints(marker):
        return True
    return any(
        marker_symbol(point_marker) not in {"", "none"} and marker_paints(point_marker, marker)
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS)
        for point_marker in child_elements(point, "marker", ns=DRAWINGML_CHART_NS)
    )


def series_paints(plot: ET.Element, series: ET.Element) -> bool:
    """Whether one series paints anything: its line, its markers, or its fill.

    A plot drawing lines (:func:`plot_draws_lines`) paints a series' line
    unless its ``c:spPr`` states one painting nothing, and its markers
    (:func:`series_markers_paint`); a 3-D line is a ribbon, filled too. A
    stock plot also draws its series by their high-low lines and up-down
    bars. Any other plot paints a series' fill unless its ``c:spPr`` states
    one painting nothing, and a line or border only where one is stated.
    A data point stating its own fill or line paints that point.
    """
    name = local_name(plot.tag)
    properties = first_child(series, "spPr", ns=DRAWINGML_CHART_NS)
    points = [
        first_child(point, "spPr", ns=DRAWINGML_CHART_NS)
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS)
    ]
    if plot_draws_lines(plot):
        if stated_paint_shown(properties, "line") is not False or series_markers_paint(plot, series):
            return True
        if name == "stockChart" and any(
            first_child(plot, part, ns=DRAWINGML_CHART_NS) is not None for part in ("hiLowLines", "upDownBars")
        ):
            return True
        if name == "line3DChart" and stated_paint_shown(properties, "fill") is not False:
            return True
        parts = ("line", "fill") if name == "line3DChart" else ("line",)
    elif stated_paint_shown(properties, "fill") is not False or stated_paint_shown(properties, "line"):
        return True
    else:
        parts = ("fill", "line")
    return any(stated_paint_shown(point, part) for point in points for part in parts)


def series_drawn(plot: ET.Element, series: ET.Element) -> bool:
    """Whether one series draws something: a value to draw (:func:`series_values`) painted (:func:`series_paints`).

    A ``c:ser`` with no values, or painted with no fill, no line and no
    marker, draws nothing, so a chart is not of a type, a grouping, a
    data label or an axis scale by one.
    """
    return bool(series_values(plot, series)) and series_paints(plot, series)


def drawn_series(root: ET.Element | None) -> list[tuple[ET.Element, ET.Element]]:
    """Each series the chart draws (:func:`series_drawn`) with the plot drawing it, in plot-area order."""
    return [
        (plot, series)
        for plot in chart_plots(root)
        for series in plot_series(plot)
        if series_drawn(plot, series)
    ]


def drawn_plots(root: ET.Element | None) -> list[ET.Element]:
    """The plots of a chart that draw a series (:func:`drawn_series`), in plot-area order."""
    plots: list[ET.Element] = []
    for plot, _series in drawn_series(root):
        if all(plot is not known for known in plots):
            plots.append(plot)
    return plots


def labels_deleted(labels: ET.Element) -> bool:
    """Return whether one label level switches its labels off."""
    return stated_flag(first_child(labels, "delete", ns=DRAWINGML_CHART_NS))


def resolved_label_child(
    levels: list[ET.Element],
    name: str,
) -> ET.Element | None:
    """Return the nearest label level's statement of one label property.

    ``levels`` runs from the most specific label (a point's ``c:dLbl``)
    outwards through the series' and the plot's ``c:dLbls``. A level that
    deletes its labels ends the search, because nothing beneath it shows.
    """
    for labels in levels:
        if labels_deleted(labels):
            return None
        stated = first_child(labels, name, ns=DRAWINGML_CHART_NS)
        if stated is not None:
            return stated
    return None


def plot_label_chains(root: ET.Element) -> list[tuple[ET.Element, list[ET.Element]]]:
    """Return one label chain per series and per point label, with the plot drawing it.

    A series' chain is its own ``c:dLbls`` followed by its plot's, and a point
    label's chain puts that ``c:dLbl`` in front of its series' chain. Each
    chain describes the labels one set of drawn points carries, so only the
    series the chart draws (:func:`drawn_series`) have one: a series with no
    values has no point to label.
    """
    chains: list[tuple[ET.Element, list[ET.Element]]] = []
    for plot, series in drawn_series(root):
        plot_labels = child_elements(plot, "dLbls", ns=DRAWINGML_CHART_NS)
        series_labels = child_elements(series, "dLbls", ns=DRAWINGML_CHART_NS)
        chain = series_labels[:1] + plot_labels[:1]
        chains.append((plot, chain))
        for labels in series_labels[:1]:
            for point in child_elements(labels, "dLbl", ns=DRAWINGML_CHART_NS):
                chains.append((plot, [point, *chain]))
    return chains


def label_level_chains(root: ET.Element) -> list[list[ET.Element]]:
    """Return the label chains of :func:`plot_label_chains` without their plots."""
    return [chain for _plot, chain in plot_label_chains(root)]


def label_shown(doc: OpenXmlPackage, levels: list[ET.Element], content: str) -> bool | None:
    """Whether one label chain shows one label component; None when that cannot be told.

    The chain's nearest level decides on its own (:func:`chart_switch`): a
    series' ``c:dLbls`` replaces its plot's, and a point's ``c:dLbl`` does
    not take a component it leaves out from its series. A level that is
    deleted, or a point label inside a deleted series' labels, shows
    nothing.
    """
    if not levels or labels_deleted(levels[0]):
        return False
    if local_name(levels[0].tag) == "dLbl" and len(levels) > 1 and labels_deleted(levels[1]):
        return False
    return chart_switch(doc, levels[0], content)


# ---------------------------------------------------------------------------
# What the chart shows
# ---------------------------------------------------------------------------


def check_word_chart_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check text shown or cached by one selected chart.

    Each expected fragment has to be found within one piece of the chart's
    text (:func:`chart_text_pieces`), not across two of them.
    """
    expected = [norm_key(value) for value in rule.params["expected_texts"]]
    selected = selected_chart(doc, rule)
    if selected is None or not expected or any(not value for value in expected):
        return False
    _path, root = selected
    pieces = [norm_key(piece) for piece in chart_text_pieces(root)]
    return all(any(value in piece for piece in pieces) for value in expected)


def plot_family(plot: ET.Element) -> str:
    """Return the semantic chart family one plot element draws."""
    name = local_name(plot.tag)
    if name in {"barChart", "bar3DChart"}:
        direction = unqualified_attr(
            first_child(plot, "barDir", ns=DRAWINGML_CHART_NS),
            "val",
            "col",
        )
        return "bar" if direction == "bar" else "column"
    return next(
        (family for family, names in WORD_CHART_TYPES.items() if name in names),
        "",
    )


def chart_has_type(root: ET.Element, expected: str) -> bool:
    """Return whether every series one chart draws is of the requested family.

    The chart is of a type when what it draws is: each series it draws
    (:func:`drawn_series`) is plotted that way, and it draws one. A plot
    element without a series, or holding only series with no values or
    painted with nothing, draws nothing and does not count, so it neither
    makes the chart a line chart beside the real columns nor keeps it from
    being one. A combo chart -- columns and a line -- is neither a column
    chart nor a line chart.
    """
    drawn = drawn_series(root)
    return bool(drawn) and all(plot_family(plot) == expected for plot, _series in drawn)


def check_word_chart_type(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check what kind of chart the selected drawing plots."""
    expected = str(rule.params["expected_type"])
    selected = selected_chart(doc, rule)
    return (
        selected is not None
        and expected in {*WORD_CHART_TYPES, "bar", "column"}
        and chart_has_type(selected[1], expected)
    )


WORD_CHART_GROUPING_DEFAULTS = {
    "barChart": "clustered",
    "bar3DChart": "clustered",
    "lineChart": "standard",
    "line3DChart": "standard",
    "areaChart": "standard",
    "area3DChart": "standard",
}
"""The plots that group their series, and the grouping each draws when it states none.

A bar plot's ``c:grouping`` is ``CT_BarGrouping``, whose default is
clustered; a line or area plot's is ``CT_Grouping``, whose default is
standard. The default holds both for an omitted element and for one
without ``val``.
"""


def plot_grouping(plot: ET.Element) -> str:
    """How one plot groups its series, or ``""`` for a plot that does not group them."""
    default = WORD_CHART_GROUPING_DEFAULTS.get(local_name(plot.tag), "")
    if not default:
        return ""
    return unqualified_attr(first_child(plot, "grouping", ns=DRAWINGML_CHART_NS), "val", default)


WORD_CHART_BAR_PLOTS = frozenset({"barChart", "bar3DChart"})
"""The plots whose series can be clustered side by side."""


def check_word_chart_grouping(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how the bar, line or area plots of the chart group their series.

    Every plot the chart draws series in (:func:`drawn_series`) that groups
    them has to group them as asked, and one has to; a line or area plot has
    no clustered layout, so ``clustered`` asks it of the bar plots. A plot
    drawing nothing does not count, so an empty stacked plot beside the real
    one neither makes the chart stacked nor keeps it from being so, while a
    stacked plot drawn beside clustered columns leaves the chart showing
    both and is not the chart stacked. Nor does a plot drawing a single
    series: one series is drawn alike clustered, stacked or standard, and
    only ``percentStacked``, stretching each point to the full height, is
    told on it.
    """
    expected = str(rule.params["expected_grouping"])
    selected = selected_chart(doc, rule)
    if selected is None:
        return False
    _path, root = selected
    drawn = [plot for plot, _series in drawn_series(root)]
    grouped = [
        plot
        for plot in drawn_plots(root)
        if plot_grouping(plot)
        and (expected != "clustered" or local_name(plot.tag) in WORD_CHART_BAR_PLOTS)
        and (sum(1 for other in drawn if other is plot) > 1 or "percentStacked" in (expected, plot_grouping(plot)))
    ]
    return bool(grouped) and all(plot_grouping(plot) == expected for plot in grouped)


def check_word_chart_category_names(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the complete ordered categories a plot of the chart labels its axis with.

    A plot's category axis is labelled from the first series the plot
    holds: Word and LibreOffice show that series' category cache, whatever
    the later series' caches hold, and LibreOffice writes the first one's
    back into every series when it saves. So only the first series of each
    plot is read; a later series' cache names nothing shown. A plot drawing
    no series (:func:`drawn_plots`) labels nothing the chart shows.
    """
    expected = [norm_key(value) for value in rule.params["expected_names"]]
    selected = selected_chart(doc, rule)
    if selected is None or not expected:
        return False
    _path, root = selected
    first_series = [plot_series(plot)[0] for plot in drawn_plots(root)]
    return any(
        [norm_key(value) for value in sequence] == expected
        for sequence in cache_sequences(first_series, WORD_CHART_CATEGORY_CACHES)
    )


def numeric_sequence(values: Iterable[str]) -> list[float] | None:
    """Parse a complete chart cache as finite numbers."""
    parsed = [finite_float_text(value) for value in values]
    if any(value is None for value in parsed):
        return None
    return [value for value in parsed if value is not None]


def check_word_chart_values(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one complete ordered value cache of a series the chart draws (:func:`drawn_series`).

    A series painted with no fill, line or marker draws no value, so the
    values it caches are not the chart's.
    """
    expected = [float(value) for value in rule.params["expected_values"]]
    selected = selected_chart(doc, rule)
    if selected is None or not expected:
        return False
    _path, root = selected
    drawn = [series for _plot, series in drawn_series(root)]
    for sequence in cache_sequences(drawn, WORD_CHART_VALUE_CACHES):
        actual = numeric_sequence(sequence)
        if actual is not None and len(actual) == len(expected) and all(
            numbers_close(left, right, CHART_VALUE_TOLERANCE)
            for left, right in zip(actual, expected)
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Title and legend
# ---------------------------------------------------------------------------


def chart_title_shown(doc: OpenXmlPackage, root: ET.Element) -> bool | None:
    """Whether one chart shows a title; None when Word and LibreOffice show it differently.

    A chart stating a ``c:title`` shows it when it has text to show
    (:func:`title_draws_text`). Without one, a chart holding
    exactly one series shows an automatic title (the series' name) unless
    ``c:autoTitleDeleted`` says that title was removed; a chart holding
    any other number of series has no name to show. The switch is read by
    :func:`chart_switch`: left out, it is off in a document claiming
    Office 2007, where both applications draw the automatic title, and
    cannot be told in any other, where Word draws it and LibreOffice reads
    the title as deleted (and writes ``c:autoTitleDeleted`` on when it saves).
    """
    chart = chart_element(root)
    title = first_child(chart, "title", ns=DRAWINGML_CHART_NS)
    if title is not None:
        return title_draws_text(title)
    if chart_series_count(root) != 1:
        return False
    deleted = chart_switch(doc, chart, "autoTitleDeleted")
    return None if deleted is None else not deleted


def chart_title_state_known(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected chart's title is shown or not the same way in Word and LibreOffice: it
    states a c:title, does not draw exactly one series, or states c:autoTitleDeleted with a val."""
    selected = selected_chart(doc, rule)
    return selected is not None and chart_title_shown(doc, selected[1]) is not None


def check_word_chart_title_shown(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check whether the selected chart shows its title (:func:`chart_title_shown`).

    A chart whose title state cannot be told answers neither expectation.
    No title is a negation, asked of the seed's chart only
    (:func:`seed_chart_selected`).
    """
    expected = rule.boolean("expected_shown", default=None)
    selected = selected_chart(doc, rule)
    if expected is None or selected is None or not (expected or seed_chart_selected(doc, rule, context)):
        return False
    shown = chart_title_shown(doc, selected[1])
    return shown is not None and shown == expected


def title_text(title: ET.Element | None) -> str:
    """The text one chart or axis title states, whether typed in or read from a cell.

    A title read from a cell shows the cell's text, which the reference's
    ``c:strCache`` records; the formula naming the cell is not shown.
    """
    holder = first_child(title, "tx", ns=DRAWINGML_CHART_NS)
    rich = first_child(holder, "rich", ns=DRAWINGML_CHART_NS)
    if rich is not None:
        return "".join(text.text or "" for text in rich.iter(qname(DRAWINGML_NS, "t")))
    cache = first_child(first_child(holder, "strRef", ns=DRAWINGML_CHART_NS), "strCache", ns=DRAWINGML_CHART_NS)
    return "".join(text_of_xml(value) for value in descendants(cache, "v"))


def title_draws_text(title: ET.Element) -> bool:
    """Whether a stated ``c:title`` draws text.

    A title stating its text (``c:tx``) shows that, so rich text with no
    character in it, or a cell reference whose cached text is empty, draws
    nothing -- LibreOffice drops such a title when it saves. A title stating
    no text shows the automatic one the application supplies.
    """
    if first_child(title, "tx", ns=DRAWINGML_CHART_NS) is None:
        return True
    return bool(norm_key(title_text(title)))


def chart_title_text(doc: OpenXmlPackage, root: ET.Element) -> str:
    """The text of the title one chart shows, or "" when it shows none or it cannot be told.

    A ``c:title`` stating its text shows that (:func:`title_text`). A title
    stating none, or the automatic title a chart without ``c:title`` shows
    (:func:`chart_title_shown`), is the name of the chart's one series; a
    chart drawing any other number of series has no name to show.
    """
    title = first_child(chart_element(root), "title", ns=DRAWINGML_CHART_NS)
    if first_child(title, "tx", ns=DRAWINGML_CHART_NS) is not None:
        return title_text(title)
    series = [series for plot in chart_plots(root) for series in plot_series(plot)]
    if len(series) != 1 or not chart_title_shown(doc, root):
        return ""
    return series_name(series[0])


WORD_CHART_TITLE_COMPARISONS = ("equals", "contains")
"""How a chart title can be asked to stand to ``expected_text``."""


def check_word_chart_title_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the visible title text of one selected chart (:func:`chart_title_text`).

    ``comparison`` ``equals`` (the default) asks for the whole title, so a
    title that keeps its old wording beside the new one is not the title a
    task sets; ``contains`` asks only for the text within it. Both compare
    with whitespace removed and letter case folded.
    """
    expected = norm_key(rule.params["expected_text"])
    comparison = stated_choice(rule.params.get("comparison"), WORD_CHART_TITLE_COMPARISONS, "equals")
    selected = selected_chart(doc, rule)
    if selected is None or not expected or not comparison:
        return False
    actual = norm_key(chart_title_text(doc, selected[1]))
    return actual == expected if comparison == "equals" else expected in actual


def check_word_chart_legend_shown(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check whether the selected chart shows its legend (:func:`legend_shown`).

    A legend lists the chart's series, so a chart drawing none has no legend
    to show or hide and answers neither way, as does a legend whose entries
    cannot be told. No legend is a negation, asked of the seed's chart only
    (:func:`seed_chart_selected`).
    """
    expected = rule.boolean("expected_shown", default=None)
    selected = selected_chart(doc, rule)
    if expected is None or selected is None or not (expected or seed_chart_selected(doc, rule, context)):
        return False
    _path, root = selected
    if not drawn_series(root):
        return False
    shown = legend_shown(doc, root)
    return shown is not None and shown == expected


WORD_CHART_PIE_PLOTS = frozenset({"pieChart", "pie3DChart", "ofPieChart", "doughnutChart"})
"""The plots whose legend lists their points (the categories), not their series."""


def legend_entry_readings(doc: OpenXmlPackage, root: ET.Element) -> list[list[str]]:
    """The ways the ``c:legendEntry/c:idx`` values of a chart's legend can name what it lists.

    A legend lists each series the chart draws (:func:`drawn_series`),
    named by its ``c:idx``, its ``c:order`` or its place among the chart's
    series -- which one is not settled, and LibreOffice writes them alike.
    A pie or doughnut lists its points instead, the categories, by their
    place; so does a chart drawing one series coloured point by point
    (``c:varyColors``, :func:`chart_switch`), and where that cannot be
    told both readings stand.
    """
    drawn = drawn_series(root)
    every = [series for plot in chart_plots(root) for series in plot_series(plot)]
    points = [[str(index) for index in range(series_point_count(drawn[0][1]))]] if drawn else []
    if drawn and all(local_name(plot.tag) in WORD_CHART_PIE_PLOTS for plot, _series in drawn):
        return points
    readings = [
        [unqualified_attr(first_child(series, name, ns=DRAWINGML_CHART_NS), "val", "") for _plot, series in drawn]
        for name in ("idx", "order")
    ]
    readings.append([str(next(index for index, known in enumerate(every) if known is series)) for _plot, series in drawn])
    if len(drawn) == 1 and chart_switch(doc, drawn[0][0], "varyColors", unstated=False) is not False:
        readings.extend(points)
    return readings


def legend_shown(doc: OpenXmlPackage, root: ET.Element) -> bool | None:
    """Whether a chart shows its legend; None when that cannot be told.

    A chart shows a ``c:legend`` it does not delete, unless its
    ``c:legendEntry`` elements delete every entry it would list: such a
    legend lists nothing and draws nothing. Where the entries deleted cover
    what the legend lists in one reading of their indexes but not in
    another (:func:`legend_entry_readings`), what it shows cannot be told.
    """
    legend = first_child(chart_element(root), "legend", ns=DRAWINGML_CHART_NS)
    if legend is None or stated_flag(first_child(legend, "delete", ns=DRAWINGML_CHART_NS)):
        return False
    deleted = {
        unqualified_attr(first_child(entry, "idx", ns=DRAWINGML_CHART_NS), "val", "")
        for entry in child_elements(legend, "legendEntry", ns=DRAWINGML_CHART_NS)
        if stated_flag(first_child(entry, "delete", ns=DRAWINGML_CHART_NS))
    }
    if not deleted:
        return True
    verdicts = {any(key not in deleted for key in reading) for reading in legend_entry_readings(doc, root)}
    return verdicts.pop() if len(verdicts) == 1 else None


LEGEND_EDGE_TOLERANCE = 0.05
"""How close, as a fraction of the chart, a placed legend has to come to an
edge of the chart to sit on that side."""


def manual_legend_side(legend: ET.Element) -> str | None:
    """Return the side a legend placed by an edge-mode manual layout sits on.

    ``c:x``/``c:y`` in ``edge`` mode place the legend's corner as a fraction
    of the chart, and then decide where it is drawn whatever ``c:legendPos``
    says; LibreOffice writes a top-right legend this way, as ``r`` moved to
    the top. ``None`` means the legend is not placed that way, and ``""``
    that it is placed away from every side.
    """
    layout = first_child(
        first_child(legend, "layout", ns=DRAWINGML_CHART_NS),
        "manualLayout",
        ns=DRAWINGML_CHART_NS,
    )

    def number(name: str) -> float | None:
        return finite_float_text(
            unqualified_attr(first_child(layout, name, ns=DRAWINGML_CHART_NS), "val", "")
        )

    def mode(name: str) -> str:
        return unqualified_attr(first_child(layout, name, ns=DRAWINGML_CHART_NS), "val", "factor")

    x, y, width, height = number("x"), number("y"), number("w"), number("h")
    if layout is None or x is None or y is None or mode("xMode") != "edge" or mode("yMode") != "edge":
        return None
    top = y <= LEGEND_EDGE_TOLERANCE
    bottom = height is not None and y + height >= 1 - LEGEND_EDGE_TOLERANCE
    left = x <= LEGEND_EDGE_TOLERANCE
    right = width is not None and x + width >= 1 - LEGEND_EDGE_TOLERANCE
    if right and top:
        return "tr"
    if left and not right:
        return "l"
    if right:
        return "r"
    if top and not bottom:
        return "t"
    if bottom and not top:
        return "b"
    return ""


def check_word_chart_legend_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which side the selected chart places the legend it shows (:func:`legend_shown`) on.

    A legend placed by an edge-mode manual layout is where that layout puts
    it; any other legend sits where ``c:legendPos`` says, ``r`` by default.
    """
    expected = WORD_CHART_LEGEND_POSITIONS.get(rule.params.get("expected_position"))
    selected = selected_chart(doc, rule)
    if expected is None or selected is None:
        return False
    _path, root = selected
    legend = first_child(chart_element(root), "legend", ns=DRAWINGML_CHART_NS)
    if legend is None or not drawn_series(root) or legend_shown(doc, root) is not True:
        return False
    placed = manual_legend_side(legend)
    if placed is not None:
        return placed == expected
    return unqualified_attr(
        first_child(legend, "legendPos", ns=DRAWINGML_CHART_NS),
        "val",
        "r",
    ) == expected


# ---------------------------------------------------------------------------
# Axes and gridlines
# ---------------------------------------------------------------------------


def check_word_chart_axis_title_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check an axis title, optionally on one side of the plot area."""
    axis = str(rule.params["axis"])
    expected = norm_key(rule.params["expected_text"])
    position = rule.params.get("axis_position")
    selected = selected_chart(doc, rule)
    if selected is None or axis not in WORD_CHART_AXES or not expected:
        return False
    _path, root = selected
    return any(
        (
            position is None
            or unqualified_attr(
                first_child(element, "axPos", ns=DRAWINGML_CHART_NS),
                "val",
                "",
            )
            == position
        )
        and norm_key(title_text(first_child(element, "title", ns=DRAWINGML_CHART_NS)))
        == expected
        for element in chart_axes(root, axis)
    )


SCALING_ORDER = ("logBase", "orientation", "max", "min", "extLst")
"""The children of ``c:scaling`` in the order ``CT_Scaling`` requires."""
LOG_BASE_RANGE = (2.0, 1000.0)
"""The bounds ``ST_LogBase`` gives a logarithmic axis's base."""


def scaling_in_order(scaling: ET.Element | None) -> bool:
    """Return whether ``c:scaling`` states each child at most once, in order.

    ``CT_Scaling`` is a sequence, so a scaling that breaks its order is not
    valid chart markup.
    """
    positions = [
        SCALING_ORDER.index(local_name(child.tag))
        if child.tag.startswith(f"{{{DRAWINGML_CHART_NS}}}")
        and local_name(child.tag) in SCALING_ORDER
        else -1
        for child in child_elements(scaling)
    ]
    return all(position >= 0 for position in positions) and all(
        earlier < later for earlier, later in zip(positions, positions[1:])
    )


def scale_value(axis: ET.Element, name: str) -> float | None:
    """Read one numeric value-axis scale property the schema allows.

    A ``c:scaling`` out of schema order states none of its own children
    (bounds and logarithm base); the major unit is the axis's own
    ``c:majorUnit`` and is read whatever that order. A logarithm base outside
    ``ST_LogBase`` is no base, and a major unit has to be positive. On a
    logarithmic axis -- one whose scaling names a ``c:logBase`` -- the major
    unit multiplies from one gridline to the next, so it has to be greater
    than 1 to step at all.
    """
    scaling = first_child(axis, "scaling", ns=DRAWINGML_CHART_NS)
    log_base_element = first_child(scaling, "logBase", ns=DRAWINGML_CHART_NS)
    if name == "major_unit":
        unit = finite_float_text(
            unqualified_attr(first_child(axis, "majorUnit", ns=DRAWINGML_CHART_NS), "val", "")
        )
        if unit is None or unit <= (1.0 if log_base_element is not None else 0.0):
            return None
        return unit
    if scaling is not None and not scaling_in_order(scaling):
        return None
    log_base = finite_float_text(unqualified_attr(log_base_element, "val", ""))
    if log_base is not None and not LOG_BASE_RANGE[0] <= log_base <= LOG_BASE_RANGE[1]:
        return None
    if name == "log_base":
        return log_base
    element = first_child(
        scaling,
        {"minimum": "min", "maximum": "max"}[name],
        ns=DRAWINGML_CHART_NS,
    )
    return finite_float_text(unqualified_attr(element, "val", ""))


def chart_has_value_axis(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the selected chart has a value axis: what the value-axis scale rule sets."""
    selected = selected_chart(doc, rule)
    return selected is not None and bool(chart_axes(selected[1], "value"))


def check_word_chart_value_axis_scale(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check explicitly stated bounds, logarithm base, and major unit."""
    names = ("minimum", "maximum", "log_base", "major_unit")
    expected = {
        name: rule.number(f"expected_{name}")
        for name in names
        if f"expected_{name}" in rule.params
    }
    if not expected or any(value is None for value in expected.values()):
        return False
    selected = selected_chart(doc, rule)
    if selected is None:
        return False
    _path, root = selected
    return any(
        all(
            (actual := scale_value(axis, name)) is not None
            and numbers_close(actual, value, CHART_VALUE_TOLERANCE)
            for name, value in expected.items()
            if value is not None
        )
        for axis in chart_axes(root, "value")
    )


def gridlines_drawn(gridlines: ET.Element) -> bool:
    """Whether stated gridlines are drawn.

    A line stating no fill is drawn with the one the chart style supplies,
    so only a line fill painting nothing (:func:`paint_shown`) -- ``a:noFill``
    or a wholly transparent colour -- hides them.
    """
    line = first_child(first_child(gridlines, "spPr", ns=DRAWINGML_CHART_NS), "ln", ns=DRAWINGML_NS)
    fill = first_fill(line, WORD_DML_LINE_FILLS)
    return fill is None or paint_shown(fill)


def check_word_chart_gridlines_shown(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check whether the selected chart shows requested axis gridlines.

    Gridlines are shown when an axis of the kind states them and draws them
    (:func:`gridlines_drawn`). ``all`` asks for both major and minor
    gridlines, and its negation for neither, so a chart showing only one
    kind answers neither way. A chart with no axis of the asked kind, such
    as a pie, answers neither way too. No gridlines is a negation, asked of
    the seed's chart only (:func:`seed_chart_selected`).
    """
    axis = str(rule.params.get("axis", ""))
    names = WORD_CHART_GRIDLINES.get(rule.params.get("gridlines"))
    expected = rule.boolean("expected_shown", default=None)
    selected = selected_chart(doc, rule)
    if (
        axis not in WORD_CHART_AXES
        or names is None
        or expected is None
        or selected is None
        or not (expected or seed_chart_selected(doc, rule, context))
    ):
        return False
    _path, root = selected
    axes = chart_axes(root, axis)
    if not axes:
        return False
    present = [
        any(
            (gridlines := first_child(element, name, ns=DRAWINGML_CHART_NS)) is not None
            and gridlines_drawn(gridlines)
            for element in axes
        )
        for name in names
    ]
    if all(present):
        return expected
    if not any(present):
        return not expected
    return False


# ---------------------------------------------------------------------------
# Data labels and markers
# ---------------------------------------------------------------------------


def check_word_chart_data_label_content(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check which value the selected chart writes in its data labels.

    The labels are those of the series the chart draws; a chart drawing no
    series has no labels to show or hide the value, so it answers neither way.
    A component not shown is a negation, asked of the seed's chart only
    (:func:`seed_chart_selected`).
    """
    content = WORD_CHART_DATA_LABEL_CONTENTS.get(rule.params.get("content"))
    expected = rule.boolean("expected_shown", default=None)
    selected = selected_chart(doc, rule)
    if (
        content is None
        or expected is None
        or selected is None
        or not (expected or seed_chart_selected(doc, rule, context))
    ):
        return False
    _path, root = selected
    chains = label_level_chains(root)
    if not chains:
        return False
    shown = any_shown(label_shown(doc, levels, content) for levels in chains)
    return shown is expected


def chart_label_content_known(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the selected chart's labels show the content or not can be told: the labels state
    that content's flag with a val, as LibreOffice writes it, where Word and LibreOffice read it alike.
    A chart drawing no series has no labels."""
    content = WORD_CHART_DATA_LABEL_CONTENTS.get(rule.params.get("content"))
    selected = selected_chart(doc, rule)
    if content is None or selected is None:
        return False
    chains = label_level_chains(selected[1])
    return bool(chains) and any_shown(label_shown(doc, levels, content) for levels in chains) is not None


WORD_CHART_LABEL_PLACES = {
    "clustered_bar": (frozenset({"ctr", "inBase", "inEnd", "outEnd"}), "outEnd"),
    "stacked_bar": (frozenset({"ctr", "inBase", "inEnd"}), "ctr"),
    "pie": (frozenset({"bestFit", "ctr", "inEnd", "outEnd"}), "bestFit"),
    "point": (frozenset({"b", "ctr", "l", "r", "t"}), "r"),
}
"""The label positions each kind of plot allows, and the one it draws labels
at when they state none.

A 2-D bar or column plot draws them outside the end of a clustered bar and
in the centre of a stacked one, which has no outside end; a pie (2-D, 3-D or
of-pie) at the best fit; a line, scatter or bubble plot right of the point.
"""


def plot_label_place_kind(plot: ET.Element) -> str:
    """Which :data:`WORD_CHART_LABEL_PLACES` entry places one plot's labels, "" for none.

    Area, doughnut, radar, stock, surface and 3-D bar, line and area plots
    place no label by ``c:dLblPos``: the schema allows none there, and
    LibreOffice drops one on save.
    """
    name = local_name(plot.tag)
    if name == "barChart":
        return "stacked_bar" if plot_grouping(plot) in ("stacked", "percentStacked") else "clustered_bar"
    if name in ("pieChart", "pie3DChart", "ofPieChart"):
        return "pie"
    if name in ("lineChart", "scatterChart", "bubbleChart"):
        return "point"
    return ""


def label_position(plot: ET.Element, levels: list[ET.Element]) -> str:
    """Where one label chain of a plot draws its labels, or "" when no position names it.

    The nearest level stating ``c:dLblPos`` places them
    (:func:`resolved_label_child`). Labels stating none, or one their plot
    does not allow, are drawn at the plot's default place
    (:data:`WORD_CHART_LABEL_PLACES`), which LibreOffice writes on save --
    except a line, scatter or bubble label stating a place those plots do
    not allow, which LibreOffice moves above its point rather than to the
    default, so where it is drawn cannot be told.
    """
    kind = plot_label_place_kind(plot)
    if not kind:
        return ""
    allowed, default = WORD_CHART_LABEL_PLACES[kind]
    stated = unqualified_attr(resolved_label_child(levels, "dLblPos"), "val", "")
    if stated in allowed:
        return stated
    if stated and kind == "point":
        return ""
    return default


def marker_symbol(marker: ET.Element | None) -> str:
    """Return the symbol one marker declaration states, or ``''``."""
    return unqualified_attr(
        first_child(marker, "symbol", ns=DRAWINGML_CHART_NS),
        "val",
        "",
    )


def automatic_markers_shown(plot: ET.Element) -> bool:
    """Return whether a plot draws a symbol for a series that states none.

    A line plot draws automatic markers unless its ``c:marker`` switch is
    off, a scatter plot when its style is one of the marker styles (the schema
    default is ``marker``), and a radar plot unless it is filled. Other plot
    kinds have no markers.
    """
    name = local_name(plot.tag)
    if name == "lineChart":
        return stated_flag(
            first_child(plot, "marker", ns=DRAWINGML_CHART_NS), default=True
        )
    if name == "scatterChart":
        style = unqualified_attr(
            first_child(plot, "scatterStyle", ns=DRAWINGML_CHART_NS), "val", ""
        )
        return (style or "marker") in {"marker", "lineMarker", "smoothMarker"}
    if name == "radarChart":
        style = unqualified_attr(
            first_child(plot, "radarStyle", ns=DRAWINGML_CHART_NS), "val", ""
        )
        return style != "filled"
    return False


def series_shows_marker(plot: ET.Element, series: ET.Element) -> bool:
    """Return whether one series, or one of its points, draws a marker."""
    symbol = marker_symbol(first_child(series, "marker", ns=DRAWINGML_CHART_NS))
    if symbol and symbol != "auto":
        shown = symbol != "none"
    else:
        shown = automatic_markers_shown(plot)
    return shown or any(
        marker_symbol(marker) not in {"", "none"}
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS)
        for marker in child_elements(point, "marker", ns=DRAWINGML_CHART_NS)
    )


def check_word_chart_marker_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check whether the selected chart contains a visible marker.

    The markers are those of the series the chart draws (:func:`drawn_series`),
    so a chart drawing no series has no markers to show or hide and answers
    neither way. No marker is a negation, asked of the seed's chart only
    (:func:`seed_chart_selected`).
    """
    expected = rule.boolean("expected_present", default=None)
    selected = selected_chart(doc, rule)
    if expected is None or selected is None or not (expected or seed_chart_selected(doc, rule, context)):
        return False
    _path, root = selected
    drawn = drawn_series(root)
    if not drawn:
        return False
    shown = any(series_shows_marker(plot, series) for plot, series in drawn)
    return shown == expected


# ---------------------------------------------------------------------------
# Series
# ---------------------------------------------------------------------------


def series_name(series: ET.Element) -> str:
    """The name a chart series shows in the legend: its ``c:tx`` cache or literal."""
    title = first_child(series, "tx", ns=DRAWINGML_CHART_NS)
    literal = first_child(title, "v", ns=DRAWINGML_CHART_NS)
    if literal is not None:
        return text_of_xml(literal)
    return "".join(text_of_xml(value) for value in descendants(title, "v"))


def named_series(root: ET.Element, name: object) -> list[tuple[ET.Element, ET.Element]]:
    """Each (plot, series) a chart draws (:func:`drawn_series`) whose name is ``name``, compared whole
    ignoring whitespace and case."""
    wanted = norm_key(name)
    return [
        (plot, series)
        for plot, series in drawn_series(root)
        if wanted and norm_key(series_name(series)) == wanted
    ]


def series_point_count(series: ET.Element) -> int:
    """How many data points a series plots, from its value cache."""
    for container in WORD_CHART_VALUE_CACHES:
        cache = first_descendant(first_child(series, container, ns=DRAWINGML_CHART_NS), "numCache")
        if cache is None:
            cache = first_descendant(first_child(series, container, ns=DRAWINGML_CHART_NS), "numLit")
        count = xsd_unsigned_int_value(
            unqualified_attr(first_child(cache, "ptCount", ns=DRAWINGML_CHART_NS), "val", "")
        )
        if cache is not None:
            return count if count is not None else len(child_elements(cache, "pt", ns=DRAWINGML_CHART_NS))
    return 0


WORD_CHART_COLOR_PARTS = ("fill", "line")
"""What of a series or data point is coloured: the area it fills, or its line or border."""

WORD_CHART_FILLS = frozenset({"noFill", "solidFill", "gradFill", "pattFill", "blipFill"})
"""The fill choices chart shape properties can state."""


def stated_paint(properties: ET.Element | None, part: str) -> ET.Element | None:
    """The fill choice one ``c:spPr`` states for its fill or for its line."""
    holder = first_child(properties, "ln", ns=DRAWINGML_NS) if part == "line" else properties
    return next(
        (
            child
            for child in child_elements(holder)
            if child.tag.startswith(f"{{{DRAWINGML_NS}}}") and local_name(child.tag) in WORD_CHART_FILLS
        ),
        None,
    )


def series_paint(
    doc: OpenXmlPackage,
    plot: ET.Element,
    series: ET.Element,
    point_index: int | None,
    part: str,
) -> ET.Element | None:
    """The fill choice a series, or one of its data points, is painted with; None when automatic.

    A point's ``c:dPt`` states its own look; what it leaves unstated it
    takes from the series, unless the plot varies colours by point
    (``c:varyColors``, read by :func:`chart_switch`), in which case each
    point is coloured automatically, as it may be when that cannot be told.
    """
    if point_index is not None:
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS):
            index = xsd_unsigned_int_value(
                unqualified_attr(first_child(point, "idx", ns=DRAWINGML_CHART_NS), "val", "")
            )
            if index == point_index - 1:
                paint = stated_paint(first_child(point, "spPr", ns=DRAWINGML_CHART_NS), part)
                if paint is not None:
                    return paint
        if chart_switch(doc, plot, "varyColors", unstated=False) is not False:
            return None
    return stated_paint(first_child(series, "spPr", ns=DRAWINGML_CHART_NS), part)


def series_marker_paint(
    series: ET.Element,
    point_index: int | None,
) -> ET.Element | None:
    """The solid fill a series' marker, or one data point's marker, states.

    A point's ``c:dPt/c:marker`` states its own marker look; a point stating
    none takes the series' ``c:marker``. This is the colour a scatter or
    line-with-markers series shows when its line is not drawn.
    """
    if point_index is not None:
        for point in child_elements(series, "dPt", ns=DRAWINGML_CHART_NS):
            index = xsd_unsigned_int_value(
                unqualified_attr(first_child(point, "idx", ns=DRAWINGML_CHART_NS), "val", "")
            )
            if index == point_index - 1:
                paint = stated_paint(
                    first_child(first_child(point, "marker", ns=DRAWINGML_CHART_NS), "spPr", ns=DRAWINGML_CHART_NS),
                    "fill",
                )
                if paint is not None:
                    return paint
    return stated_paint(
        first_child(first_child(series, "marker", ns=DRAWINGML_CHART_NS), "spPr", ns=DRAWINGML_CHART_NS),
        "fill",
    )


def series_color_paint(
    doc: OpenXmlPackage,
    plot: ET.Element,
    series: ET.Element,
    point_index: int | None,
    part: str,
) -> ET.Element | None:
    """The fill a series' colour is read from, the marker standing in for a line.

    A line, stock or scatter series shows its colour in its line
    (``part`` ``line``); but a series drawn as markers alone -- its line set
    to ``noFill`` or stating none -- shows it in the marker's fill
    (``c:marker/c:spPr``), which is what a scatter or line-with-markers chart
    paints. A line that states its own solid colour wins over the marker.
    """
    paint = series_paint(doc, plot, series, point_index, part)
    if part == "line" and not (paint is not None and local_name(paint.tag) == "solidFill"):
        marker_paint = series_marker_paint(series, point_index)
        if marker_paint is not None:
            return marker_paint
    return paint


def chart_has_series(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The selected chart has a series named series_name, with the data point point_index when the rule names one."""
    selected = selected_chart(doc, rule)
    if selected is None:
        return False
    point = rule.params.get("point_index")
    return any(
        point is None or (isinstance(point, int) and 1 <= point <= series_point_count(series))
        for _plot, series in named_series(selected[1], rule.params.get("series_name"))
    )


WORD_CHART_LINE_PLOTS = frozenset({"lineChart", "line3DChart", "stockChart", "scatterChart"})
"""Plots whose series are drawn as lines, so a series' colour is its line's."""


def plot_draws_lines(plot: ET.Element) -> bool:
    """Whether a plot draws its series as lines: a line, stock or scatter plot, or a radar plot that is not filled."""
    name = local_name(plot.tag)
    if name == "radarChart":
        style = first_child(plot, "radarStyle", ns=DRAWINGML_CHART_NS)
        return unqualified_attr(style, "val", "standard") != "filled"
    return name in WORD_CHART_LINE_PLOTS


def paint_matches(paint: ET.Element | None, expected: str, theme: ET.Element | None) -> bool:
    """Whether one stated fill choice is a solid colour matching ``expected``."""
    if paint is None or local_name(paint.tag) != "solidFill":
        return False
    color = next(iter(child_elements(paint)), None)
    if color is None:
        return False
    actual, derived = drawing_color_rgb(color, theme)
    return compare_color(
        actual,
        expected,
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE if derived else 0,
    )


def check_word_chart_series_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The colour a chart series, or one of its data points, is painted in.

    ``series_name`` names the series as its legend does; ``point_index``
    (one-based) narrows it to one bar, slice or marker. ``color_part`` is
    ``fill`` (the default: a bar's or slice's area) or ``line`` (a bar's
    border). A series a plot draws as a line (:func:`plot_draws_lines`)
    shows its colour in its line, so there the line is read whatever the
    default, and a ``color_part`` of ``fill`` stated for it never matches;
    when that line is ``noFill`` or absent but the series draws markers, the
    marker fill (``c:marker/c:spPr``) stands in for it, which is the colour a
    scatter or line-with-markers series shows (:func:`series_color_paint`).
    The colour is the solid fill the point or series states
    (:func:`series_paint`), a theme colour resolved through the document's
    theme with its luminance steps. Without ``point_index`` the whole series
    is asked about: every point it plots has to show the colour, so a point
    whose ``c:dPt`` paints it otherwise, or which ``c:varyColors`` colours
    automatically, fails it; a series whose value cache states no point
    count reads its own ``c:spPr``. A colour the chart style picks automatically, a gradient or
    no fill is no colour a task can name, and never matches. The series are
    those the chart draws (:func:`named_series`), and every one the name
    names has to show the colour: a second series under the name, drawn in
    the colour beside or over the first, leaves the legend showing both.
    """
    part = stated_choice(rule.params.get("color_part"), WORD_CHART_COLOR_PARTS, "fill")
    expected = str(rule.params.get("expected_color") or "")
    point = rule.params.get("point_index")
    if not part or not expected or (point is not None and rule.integer("point_index", minimum=1) is None):
        return False
    selected = selected_chart(doc, rule)
    if selected is None:
        return False
    theme = word_document_theme(doc)

    def shows_color(plot: ET.Element, series: ET.Element) -> bool:
        plot_part = part
        if plot_draws_lines(plot):
            if "color_part" in rule.params and part == "fill":
                return False
            plot_part = "line"
        count = series_point_count(series)
        if point is not None:
            if point > count:
                return False
            points: list[int | None] = [point]
        else:
            points = list(range(1, count + 1)) if count else [None]
        return all(
            paint_matches(series_color_paint(doc, plot, series, index, plot_part), expected, theme) for index in points
        )

    named = named_series(selected[1], rule.params.get("series_name"))
    return bool(named) and all(shows_color(plot, series) for plot, series in named)


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_chart_text", check_word_chart_text),
    RuleSpec("word_chart_type", check_word_chart_type),
    RuleSpec("word_chart_grouping", check_word_chart_grouping),
    RuleSpec("word_chart_category_names", check_word_chart_category_names),
    RuleSpec("word_chart_values", check_word_chart_values),
    RuleSpec(
        "word_chart_title_shown",
        check_word_chart_title_shown,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=chart_title_state_known,
    ),
    RuleSpec("word_chart_title_text", check_word_chart_title_text),
    RuleSpec("word_chart_legend_shown", check_word_chart_legend_shown, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_chart_legend_position", check_word_chart_legend_position),
    RuleSpec("word_chart_axis_title_text", check_word_chart_axis_title_text),
    RuleSpec("word_chart_value_axis_scale", check_word_chart_value_axis_scale, target=chart_has_value_axis),
    RuleSpec("word_chart_gridlines_shown", check_word_chart_gridlines_shown, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "word_chart_data_label_content",
        check_word_chart_data_label_content,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=chart_label_content_known,
    ),
    RuleSpec("word_chart_marker_presence", check_word_chart_marker_presence, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_chart_series_color", check_word_chart_series_color, target=chart_has_series),
]
