#!/usr/bin/env python3
"""Excel worksheet, workbook-view, and print-layout rules."""

from __future__ import annotations

import datetime as dt
import itertools
import math
import re
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import Callable
from pathlib import Path

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    compare_number,
    OpenXmlPackage,
    child_elements,
    descendants,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    numbers_close,
    spreadsheet_outline_level_value,
    text_of_xml,
    unqualified_attr,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    TEXT_COLLATIONS,
    excel_number_format_sections,
    excel_number_format_skeleton,
    CENTIMETER_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    WHOLE_PERCENT_TOLERANCE,
    compare_text,
    norm_key,
)
from .cell import column_widths_agree, governing_column_elements, row_heights_agree
from .excel_dom import (
    addresses,
    selected_sheet,
    CURRENCY_SYMBOLS,
    SUBTOTAL_FUNCTIONS,
    comparison_if_allowed,
    excel_address_from_coordinates,
    excel_alternatives,
    excel_auto_filter,
    excel_auto_filters,
    excel_cell_coordinates,
    excel_cell_number_format,
    excel_cell_text,
    excel_column_auto_filter,
    excel_column_index,
    excel_number_format_decimals,
    excel_number_format_kind,
    excel_ref_key,
    excel_row_elements,
    excel_row_hidden,
    excel_unlisted_rows_hidden,
    excel_row_numbers,
    excel_selected_sheet_names,
    excel_selected_sheet_path,
    excel_serial_moment,
    excel_stored_values_equal,
    excel_subtotal_aggregate,
    excel_table_paths,
    excel_values_match,
    on_selected_sheets,
    seed_sheet_name,
    text_matches,
    text_value,
)


PANE_SPLIT_TOLERANCE = 0.01
"""SpreadsheetML stores split positions as decimal pane coordinates."""


HEADER_FOOTER_CODE = re.compile(
    r'&(?:(?P<section>[LCR])|(?P<ampersand>&)|(?P<field>[PNDTZFAG])'
    r'|"[^"]*"?|\d+|K(?:[0-9A-F]{6}|[0-9A-F]{2}[+-]\d{3})|.?)',
    re.IGNORECASE | re.DOTALL,
)
"""One ``&`` code in a header or footer string.

``&L``, ``&C`` and ``&R`` start the left, centre and right sections, ``&&``
prints one ``&``, and ``&P``-style fields print a value such as the page
number. A font (``&"Arial,Bold"``), a size (``&14``), a colour (``&KFF0000``,
``&K04+000``), a style switch (``&B``) and any code the applications do not
know print nothing, and neither does a lone ``&`` at the end.
"""


# ---------------------------------------------------------------------------
# Headers, footers, and sheet identity
# ---------------------------------------------------------------------------


def header_footer_sections(text: str) -> list[str]:
    """The text a header or footer prints in its left, centre and right sections.

    Text before any section code prints in the centre, and a section started
    again carries on where it left off. A field keeps its code (``&P``), since
    the value it prints is only known on the page.
    """
    sections: dict[str, list[str]] = {"L": [], "C": [], "R": []}
    current = sections["C"]
    position = 0
    source = str(text or "")
    for code in HEADER_FOOTER_CODE.finditer(source):
        current.append(source[position:code.start()])
        position = code.end()
        if code["section"]:
            current = sections[code["section"].upper()]
        elif code["ampersand"]:
            current.append("&")
        elif code["field"]:
            current.append("&" + code["field"].upper())
    current.append(source[position:])
    return ["".join(parts) for parts in sections.values()]


def check_excel_header_footer(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check text in the requested worksheet header/footer variants.

    The odd variant is printed on every page unless the worksheet asks for a
    different first page (``differentFirst``) or different even pages
    (``differentOddEven``); only then are the first and even variants printed
    at all, so text stored in them without the switch is never seen.

    The expectation is text as it prints, and it has to print within one
    section (:func:`header_footer_sections`): the left, centre and right
    sections stand apart on the page, so a phrase split across two of them
    is not shown.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    expected = text_value(rule, "expected_text")
    part = text_value(rule, "part")
    if root is None or not expected or part not in ("header", "footer"):
        return False
    parent = first_child(root, "headerFooter")
    title = "Header" if part == "header" else "Footer"
    names = [f"odd{title}"]
    if is_true(unqualified_attr(parent, "differentOddEven", "")):
        names.append(f"even{title}")
    if is_true(unqualified_attr(parent, "differentFirst", "")):
        names.append(f"first{title}")
    return any(
        text_matches(section, expected)
        for name in names
        for section in header_footer_sections(text_of_xml(first_child(parent, name)))
    )


def is_true(value: object) -> bool:
    """Whether one boolean attribute is set, in either spelling the format uses."""
    return str(value or "").strip().lower() in ("1", "true")


def check_excel_sheet_name(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check worksheet names with one explicit text comparison."""
    expected = text_value(rule, "expected_name")
    comparison = comparison_if_allowed(
        rule,
        "name_comparison",
        (
            Compare.EQUALS,
            Compare.NOT_EQUALS,
            Compare.CONTAINS,
            Compare.NOT_CONTAINS,
        ),
    )
    if not expected or comparison is None:
        return False
    matches = [compare_text(name, expected, comparison) for name in doc.excel_sheet_names()]
    return bool(matches) and (
        all(matches)
        if comparison in (Compare.NOT_EQUALS, Compare.NOT_CONTAINS)
        else any(matches)
    )


def sheet_index(doc: OpenXmlPackage, name: str) -> int | None:
    """Return a worksheet's zero-based workbook position."""
    wanted = name.casefold()
    return next(
        (
            index
            for index, actual in enumerate(doc.excel_sheet_names())
            if actual.casefold() == wanted
        ),
        None,
    )


def check_excel_sheet_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a worksheet is first or last in workbook order."""
    names = doc.excel_sheet_names()
    index = sheet_index(doc, selected_sheet(doc, rule))
    expected = text_value(rule, "expected_position")
    if index is None or expected not in ("first", "last"):
        return False
    return index == (0 if expected == "first" else len(names) - 1)


def check_excel_sheet_index(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a worksheet's one-based workbook position."""
    index = sheet_index(doc, selected_sheet(doc, rule))
    expected = rule.params.get("expected_index")
    return (
        index is not None
        and isinstance(expected, int)
        and not isinstance(expected, bool)
        and expected >= 1
        and index + 1 == expected
    )


def check_excel_sheet_relative_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check relative left/right order between two worksheets."""
    first = sheet_index(doc, text_value(rule, "first_sheet"))
    second = sheet_index(doc, text_value(rule, "second_sheet"))
    relation = text_value(rule, "expected_relation")
    if first is None or second is None:
        return False
    if relation == "right":
        return first > second
    if relation == "left":
        return first < second
    return False


def check_excel_sheet_orientation(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a worksheet's exact page orientation.

    ``pageSetup@orientation`` defaults to ``default``, which Excel and
    LibreOffice print portrait, so a worksheet stating no orientation, or no
    page setup at all, prints portrait.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    expected = text_value(rule, "expected_orientation")
    if root is None or expected not in ("landscape", "portrait"):
        return False
    stated = unqualified_attr(first_child(root, "pageSetup"), "orientation", "default")
    return ("portrait" if stated == "default" else stated) == expected


# ---------------------------------------------------------------------------
# Print titles and sheet views
# ---------------------------------------------------------------------------


def check_excel_print_title_rows(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the repeating print-title rows of one worksheet."""
    expected_sheet = selected_sheet(doc, rule)
    expected_rows = excel_ref_key(text_value(rule, "expected_rows")).rsplit(
        "!", 1
    )[-1]
    index = sheet_index(doc, expected_sheet)
    if index is None or re.fullmatch(r"\d+:\d+", expected_rows) is None:
        return False
    for defined_name in descendants(doc.xml("xl/workbook.xml"), "definedName"):
        if unqualified_attr(defined_name, "name", "") != "_xlnm.Print_Titles":
            continue
        local_index = xsd_unsigned_int_value(
            unqualified_attr(defined_name, "localSheetId", "")
        )
        row_ranges = re.findall(
            r"!(\d+:\d+)(?=,|$)",
            excel_ref_key(text_of_xml(defined_name)),
        )
        if local_index == index and expected_rows in row_ranges:
            return True
    return False


SHEET_VIEW_OPTIONS = {
    "row_col_headers": ("showRowColHeaders", True),
    "formulas": ("showFormulas", False),
    "zeros": ("showZeros", True),
    "ruler": ("showRuler", True),
    "outline_symbols": ("showOutlineSymbols", True),
}
"""The view checkboxes a task names, the attribute each is stored as, and
whether it is on when the attribute is absent. Gridlines are asked with
``excel_gridlines``, so they are not repeated here."""

SHEET_VIEW_KINDS = ("normal", "pageBreakPreview", "pageLayout")
"""The three views a worksheet can be saved in, as ``sheetView@view`` spells them."""


def shown_sheet_views(root: ET.Element | None) -> list[ET.Element]:
    """The ``sheetView`` elements a worksheet is shown in when the workbook opens.

    A worksheet keeps one view for each window of the workbook, naming the
    window by its ``workbookViewId``, its place among the workbook's
    ``workbookView`` entries. Excel opens the first window and shows the
    view naming it, while LibreOffice keeps one view per worksheet, reads
    the first one whatever window it names and drops the rest on save. A
    view of any other window is shown by neither, so a setting stored only
    there is not one the worksheet shows. Both views shown are returned,
    once when they are the same element, and a view setting has to hold in
    each: one the two applications show differently answers neither way.
    A worksheet with no view naming the first window is shown in its first
    view, and one with no view at all gives none.
    """
    views = descendants(root, "sheetView")
    if not views:
        return []
    first_window = next(
        (
            view
            for view in views
            if xsd_unsigned_int_value(unqualified_attr(view, "workbookViewId", "")) == 0
        ),
        views[0],
    )
    return [views[0]] if first_window is views[0] else [views[0], first_window]


SHEET_DEFAULT_DIMENSIONS = {
    "row_height": ("defaultRowHeight", 1.0),
    "column_width": ("defaultColWidth", 1.0),
}
"""The two sizes a worksheet gives everything it was not told about: the row
height in points, and the column width in characters."""


def check_excel_sheet_default_dimension(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a worksheet's default row height or standard column width.

    These are the sizes every row and column starts at; the ones a task set
    on particular rows and columns are read by ``excel_row_height`` and
    ``excel_column_width``. A row height is compared to within a pixel, as
    ``excel_row_height`` compares one, because rows are drawn a whole number
    of pixels tall, and a column width to within the tenth of a character
    ``excel_column_width`` allows (:data:`~.cell.COLUMN_WIDTH_TOLERANCE`),
    because LibreOffice, which writes the width it gave every column as the
    default, cannot store most whole numbers of characters.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    stated = SHEET_DEFAULT_DIMENSIONS.get(text_value(rule, "dimension"))
    expected = rule.number("expected_size")
    if root is None or stated is None or expected is None:
        return False
    attribute, scale = stated
    actual = finite_float_text(
        unqualified_attr(first_child(root, "sheetFormatPr"), attribute, "")
    )
    if actual is None:
        return False
    if attribute == "defaultRowHeight":
        return row_heights_agree(actual * scale, expected, Compare.EQUALS)
    return column_widths_agree(actual * scale, expected, Compare.EQUALS)


def check_excel_sheet_view_option(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one worksheet view checkbox that is on unless it is cleared.

    The checkbox is read off the view the worksheet is shown in
    (:func:`shown_sheet_views`).
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    stated = SHEET_VIEW_OPTIONS.get(text_value(rule, "option"))
    expected = rule.params.get("expected_visible")
    views = shown_sheet_views(root)
    if not views or stated is None or type(expected) is not bool:
        return False
    attribute, default = stated
    return all(
        (
            unqualified_attr(view, attribute, "true" if default else "false").lower()
            not in ("0", "false")
        )
        == expected
        for view in views
    )


def check_excel_sheet_tab_selected(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which worksheet is showing when the workbook is opened.

    The sheet a workbook opens on is the one its first workbook view's
    ``activeTab`` indexes, counting every sheet in workbook order, hidden
    ones included, from 0 when the attribute is absent. That is what
    ``openpyxl``'s ``wb.active`` writes and what Excel and LibreOffice open
    on. A worksheet's own ``tabSelected`` only groups tabs into a selection,
    and a sheet marked selected while another is active does not open.
    """
    index = sheet_index(doc, selected_sheet(doc, rule))
    expected = rule.params.get("expected_selected", True)
    if index is None or type(expected) is not bool:
        return False
    view = first_descendant(doc.xml("xl/workbook.xml"), "workbookView")
    active = xsd_unsigned_int_value(unqualified_attr(view, "activeTab", "0") or "0")
    return (active == index) == expected


AUTO_FILTER_SPECIALS = {
    "top10": "top10",
    "dynamic": "dynamicFilter",
    "color": "colorFilter",
    "icon": "iconFilter",
}
"""The filters that are not a list of values, by the word a task names."""


# ---------------------------------------------------------------------------
# Auto filter: special filters
# ---------------------------------------------------------------------------


def check_excel_auto_filter_special(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a filter that keeps rows by rank, date, colour or icon.

    ``excel_auto_filter_column`` reads the values a column filters on;
    these four keep rows by something other than their value, so they are
    stored as their own element rather than as a list. ``column`` names the
    worksheet column by letter and is resolved against the filter range,
    because ``colId`` counts from the range's own first column. The filter
    is the worksheet's or, for a column inside an Excel table, the table's
    (:func:`~.excel_dom.excel_auto_filters`).

    A top or bottom filter and an above- or below-average one are re-run off
    the column's values, and the rows have to be shown and hidden as they
    say (:func:`filter_applied`, :func:`special_filter_keeps`), and the
    criterion has to drop at least one of them: a top 100 over ten rows
    keeps every row and filters nothing. Which rows a date, colour or icon
    filter keeps depends on the day or on the application, so there the
    effect read is that the filter hid something: at least one row under
    its header is hidden. A criterion recorded over rows all still showing
    was never applied.

    ``expected_count`` or ``expected_percent``, and ``expected_top``, state
    the top or bottom filter the task asks for (:func:`stated_rank`). The
    rows are then judged by that, and the recorded criterion has to keep
    the same rows: a top 5 asked for is not met by a top 3, nor by a top 6
    with one row hidden by hand, but a top 50 percent keeping the same five
    of ten rows is the same filter.
    """
    name = AUTO_FILTER_SPECIALS.get(text_value(rule, "filter_kind"))
    wanted = text_value(rule, "column")
    stated = stated_rank(rule)
    if name is None or stated is None or (stated and name != "top10"):
        return False
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        if wanted:
            found = excel_column_auto_filter(doc, sheet, wanted)
            candidates = [found] if found is not None else []
        else:
            candidates = [(auto_filter, None) for auto_filter in excel_auto_filters(doc, sheet)]
        rows = excel_row_elements(doc, sheet)
        for auto_filter, relative in candidates:
            corners = range_corners(unqualified_attr(auto_filter, "ref", ""))
            for entry in child_elements(auto_filter, "filterColumn"):
                column_id = xsd_unsigned_int_value(unqualified_attr(entry, "colId", ""))
                criterion = first_child(entry, name)
                if (
                    criterion is None
                    or column_id is None
                    or corners is None
                    or (relative is not None and column_id != relative)
                ):
                    continue
                column = excel_address_from_coordinates(corners[0] + column_id, 1)[:-1]
                keeps = special_filter_keeps(doc, sheet, auto_filter, column, criterion)
                cells = [f"{column}{row}" for row in filter_data_rows(doc, sheet, auto_filter)]
                if stated and keeps is not None:
                    asked = ET.Element(criterion.tag, {**criterion.attrib, **stated})
                    keeps = same_rows_kept(
                        keeps, special_filter_keeps(doc, sheet, auto_filter, column, asked), cells
                    )
                if keeps is not None:
                    if any(keeps(cell) is False for cell in cells) and filter_applied(
                        doc, sheet, auto_filter, column, keeps
                    ):
                        return True
                elif not stated and any(
                    excel_row_hidden(rows.get(row), excel_unlisted_rows_hidden(doc, sheet))
                    for row in filter_data_rows(doc, sheet, auto_filter)
                ):
                    return True
    return False


def stated_rank(rule: RuleDefinition) -> dict[str, str] | None:
    """The top or bottom filter a rule states, as ``top10`` attributes, or None.

    ``expected_count`` asks for that many items and ``expected_percent``
    for that percentage of them, the two choices the Top 10 dialog offers;
    ``expected_top`` asks for the largest rather than the smallest. Each
    unstated one is left to the recorded criterion, so a rule stating none
    gives no attributes. None is a statement that cannot be read: both a
    count and a percentage, a count that is not a whole number of at least
    one, or a percentage outside 0 to 100.
    """
    stated: dict[str, str] = {}
    if "expected_count" in rule.params and "expected_percent" in rule.params:
        return None
    if "expected_count" in rule.params:
        count = rule.integer("expected_count", minimum=1)
        if count is None:
            return None
        stated.update(val=str(count), percent="0")
    if "expected_percent" in rule.params:
        percent = rule.number("expected_percent")
        if percent is None or not 0 < percent <= 100:
            return None
        stated.update(val=repr(percent), percent="1")
    if "expected_top" in rule.params:
        top = rule.boolean("expected_top", default=None)
        if top is None:
            return None
        stated["top"] = "1" if top else "0"
    return stated


def same_rows_kept(
    recorded: Callable[[str], bool | None],
    asked: Callable[[str], bool | None] | None,
    cells: list[str],
) -> Callable[[str], bool | None] | None:
    """Which cells a criterion asked for keeps, when the recorded one keeps the same; else None.

    A cell either criterion leaves undecided -- a number between the
    cut-offs of rounding a percentage -- is decided by the other, and by
    neither when both leave it.
    """
    if asked is None:
        return None

    def keeps(cell: str) -> bool | None:
        kept = asked(cell)
        return recorded(cell) if kept is None else kept

    if any(None not in (asked(cell), recorded(cell)) and asked(cell) != recorded(cell) for cell in cells):
        return None
    return keeps


def special_filter_keeps(
    doc: OpenXmlPackage,
    sheet: str,
    auto_filter: ET.Element,
    column: str,
    criterion: ET.Element,
) -> Callable[[str], bool | None] | None:
    """Which cells of ``column`` a top or bottom or an average filter keeps, or None.

    None means the criterion cannot be re-run off the stored values. The
    criterion reads the column's numbers: a top or bottom filter keeps the
    ``val`` largest or smallest, ties with the last one kept included, or
    ``val`` percent of them; an average filter keeps the numbers above or
    below their mean. A percentage of the count need not come to a whole
    number of cells, so a number between the cut-offs of rounding it down
    and up is not asked about, nor is one equal to the mean, nor a cell
    holding no number.
    """
    numbers = {
        address: number
        for row in filter_data_rows(doc, sheet, auto_filter)
        for address in [f"{column}{row}"]
        if (number := filter_cell_number(doc, sheet, address)) is not None
    }
    if not numbers:
        return None
    kind = local_name(criterion.tag)
    if kind == "dynamicFilter":
        above = {"aboveAverage": True, "belowAverage": False}.get(
            unqualified_attr(criterion, "type", "")
        )
        if above is None:
            return None
        mean = sum(numbers.values()) / len(numbers)

        def keeps_average(address: str) -> bool | None:
            number = numbers.get(address)
            if number is None or numbers_close(number, mean, 1e-9):
                return None
            return (number > mean) == above

        return keeps_average
    if kind != "top10":
        return None
    count = finite_float_text(unqualified_attr(criterion, "val", ""))
    if count is None:
        return None
    top = unqualified_attr(criterion, "top", "1").strip().lower() not in ("0", "false")
    scores = {address: number if top else -number for address, number in numbers.items()}
    ranked = sorted(scores.values(), reverse=True)
    if is_true(unqualified_attr(criterion, "percent", "")):
        share = len(ranked) * count / 100
        fewest, most = max(1, math.floor(share)), max(1, math.ceil(share))
    else:
        fewest = most = math.floor(count)
    if fewest < 1:
        return None
    sure = ranked[min(fewest, len(ranked)) - 1]
    edge = ranked[min(most, len(ranked)) - 1]

    def keeps_ranked(address: str) -> bool | None:
        score = scores.get(address)
        if score is None or edge <= score < sure:
            return None
        return score >= sure

    return keeps_ranked


def filter_cell_number(doc: OpenXmlPackage, sheet: str, address: str) -> float | None:
    """The number one cell holds for a filter to rank or average, or None."""
    text = doc.excel_cell_raw_text(sheet, address).strip()
    kind = unqualified_attr(doc.excel_cell(sheet, address), "t", "") or "n"
    return finite_float_text(text) if kind == "n" and text else None


# ---------------------------------------------------------------------------
# Views, panes, and printing
# ---------------------------------------------------------------------------


def check_excel_sheet_view_kind(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which of the three views a worksheet was saved in.

    A view stating nothing is the normal one, which is what a workbook that
    was never switched to page-break preview carries. The view is the one
    the worksheet is shown in (:func:`shown_sheet_views`).
    """
    views = shown_sheet_views(doc.excel_sheet_root(selected_sheet(doc, rule)))
    expected = text_value(rule, "expected_view")
    if not views or expected not in SHEET_VIEW_KINDS:
        return False
    return all(
        (unqualified_attr(view, "view", "") or "normal") == expected
        for view in views
    )


def check_excel_sheet_zoom_scale(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the magnification a worksheet view is displayed at, in percent.

    A view stating no scale is shown at 100%, which is what a sheet nobody
    zoomed carries. The view is the one the worksheet is shown in
    (:func:`shown_sheet_views`).
    """
    views = shown_sheet_views(doc.excel_sheet_root(selected_sheet(doc, rule)))
    expected = rule.number("expected_percent")
    if not views or expected is None:
        return False
    comparison = comparison_if_allowed(
        rule,
        "scale_comparison",
        (
            Compare.EQUALS,
            Compare.NOT_EQUALS,
            Compare.GREATER_THAN,
            Compare.GREATER_OR_EQUAL,
            Compare.LESS_THAN,
            Compare.LESS_OR_EQUAL,
        ),
    )
    if comparison is None:
        return False
    return all(
        compare_number(
            float(xsd_unsigned_int_value(unqualified_attr(view, "zoomScale", "")) or 100),
            expected,
            comparison,
            WHOLE_PERCENT_TOLERANCE,
        )
        for view in views
    )


def check_excel_print_area(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the range one worksheet prints.

    The print area is not a worksheet property: Excel records it as a defined
    name scoped to the sheet, which is why it is read out of the workbook
    part rather than off the sheet.
    """
    expected = excel_ref_key(text_value(rule, "expected_range")).rsplit("!", 1)[-1]
    index = sheet_index(doc, selected_sheet(doc, rule))
    if index is None or not expected:
        return False
    return any(
        unqualified_attr(defined_name, "name", "") == "_xlnm.Print_Area"
        and xsd_unsigned_int_value(
            unqualified_attr(defined_name, "localSheetId", "")
        )
        == index
        and expected
        in [
            part.rsplit("!", 1)[-1]
            for part in excel_ref_key(text_of_xml(defined_name)).split(",")
        ]
        for defined_name in descendants(doc.xml("xl/workbook.xml"), "definedName")
    )


def check_excel_print_title_columns(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the repeating print-title columns of one worksheet.

    Rows and columns share one defined name, so the two are told apart by
    their spelling: ``$1:$2`` is a row range and ``$A:$B`` a column range.
    """
    expected = excel_ref_key(text_value(rule, "expected_columns")).rsplit("!", 1)[-1]
    index = sheet_index(doc, selected_sheet(doc, rule))
    if index is None or re.fullmatch(r"[A-Z]+:[A-Z]+", expected) is None:
        return False
    for defined_name in descendants(doc.xml("xl/workbook.xml"), "definedName"):
        if unqualified_attr(defined_name, "name", "") != "_xlnm.Print_Titles":
            continue
        local_index = xsd_unsigned_int_value(
            unqualified_attr(defined_name, "localSheetId", "")
        )
        column_ranges = re.findall(
            r"!([A-Z]+:[A-Z]+)(?=,|$)",
            excel_ref_key(text_of_xml(defined_name)),
        )
        if local_index == index and expected in column_ranges:
            return True
    return False


def check_excel_gridlines(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a worksheet shows its gridlines.

    The setting is read off the view the worksheet is shown in
    (:func:`shown_sheet_views`), and a view not stating it shows them.
    """
    views = shown_sheet_views(doc.excel_sheet_root(selected_sheet(doc, rule)))
    expected = rule.params.get("expected_visible")
    if not views or type(expected) is not bool:
        return False
    return all(
        (
            unqualified_attr(view, "showGridLines", "true").lower()
            not in ("0", "false")
        )
        == expected
        for view in views
    )


def check_excel_defined_name(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one exact workbook defined name and optional formula text.

    The formula is compared whole as a reference key, so a leading ``=``,
    anchoring and sheet quoting do not matter but the range does: a name
    over ``E6:E170`` does not name ``E6:E17``.
    """
    expected_name = text_value(rule, "expected_name")
    expected_formula = text_value(rule, "expected_formula")
    if not expected_name:
        return False
    return any(
        unqualified_attr(item, "name", "").casefold() == expected_name.casefold()
        and (
            not expected_formula
            or excel_ref_key(expected_formula) == excel_ref_key(text_of_xml(item))
        )
        for item in descendants(doc.xml("xl/workbook.xml"), "definedName")
    )


FROZEN_PANE_STATES = ("frozen", "frozenSplit")
"""The pane states that freeze rows and columns rather than splitting the view."""


def check_excel_frozen_pane(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the explicitly requested properties of one worksheet pane.

    A pane stating no ``state`` is split, the attribute's schema default;
    ``frozenSplit``, a split turned into a freeze, freezes as ``frozen``
    does, so both answer a task asking for a frozen pane.

    What a frozen pane freezes is its ``xSplit`` columns and ``ySplit`` rows;
    ``topLeftCell`` is only where the lower-right pane is scrolled to. So a
    task stating the top-left cell of a frozen pane asks for the rows above
    that cell and the columns left of it to be frozen: the splits it implies
    are required, unless the task states them itself, and where the pane is
    scrolled to is not asked. Moving the scroll position without moving the
    freeze does not answer it. A split pane's top-left cell is compared as
    stated.

    The pane is the one of the view the worksheet is shown in
    (:func:`shown_sheet_views`); a pane in the view of a window that does
    not open freezes nothing.
    """
    views = shown_sheet_views(doc.excel_sheet_root(selected_sheet(doc, rule)))
    assertion_names = {
        "expected_state",
        "expected_x_split",
        "expected_y_split",
        "expected_top_left_cell",
    }
    if not views or not assertion_names.intersection(rule.params):
        return False
    return all(pane_matches(first_child(view, "pane"), rule) for view in views)


def pane_matches(pane: ET.Element | None, rule: RuleDefinition) -> bool:
    """Whether one view's pane has every property ``excel_frozen_pane`` states."""
    if pane is None:
        return False
    frozen = (unqualified_attr(pane, "state", "") or "split") in FROZEN_PANE_STATES
    stated_splits = {
        parameter: rule.params[parameter]
        for parameter in ("expected_x_split", "expected_y_split")
        if parameter in rule.params
    }
    if "expected_top_left_cell" in rule.params:
        expected_cell = text_value(rule, "expected_top_left_cell")
        column, row = excel_cell_coordinates(expected_cell)
        if column < 1 or row < 1:
            return False
        if frozen:
            stated_splits.setdefault("expected_x_split", column - 1)
            stated_splits.setdefault("expected_y_split", row - 1)
        elif unqualified_attr(pane, "topLeftCell", "").upper() != expected_cell.upper():
            return False
    if "expected_state" in rule.params:
        expected_state = text_value(rule, "expected_state")
        if expected_state not in ("frozen", "split") or frozen != (expected_state == "frozen"):
            return False
    for parameter, attribute in (
        ("expected_x_split", "xSplit"),
        ("expected_y_split", "ySplit"),
    ):
        if parameter not in stated_splits:
            continue
        expected = stated_splits[parameter]
        actual = finite_float_text(unqualified_attr(pane, attribute, "0") or "0")
        if (
            isinstance(expected, bool)
            or not isinstance(expected, (int, float))
            or actual is None
            or not numbers_close(actual, float(expected), PANE_SPLIT_TOLERANCE)
        ):
            return False
    return True


def check_excel_sheet_state(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a named worksheet is visible or hidden."""
    expected_name = selected_sheet(doc, rule)
    expected_state = text_value(rule, "expected_state")
    for sheet in descendants(doc.xml("xl/workbook.xml"), "sheet"):
        if unqualified_attr(sheet, "name", "").casefold() != expected_name.casefold():
            continue
        actual = unqualified_attr(sheet, "state", "visible") or "visible"
        return actual == expected_state
    return False


def check_excel_print_horizontal_centered(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the worksheet print option for horizontal centering.

    A sheet the workbook does not have is a reading the rule cannot complete,
    not a sheet that happens not to be centred, so it fails either way.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    expected = rule.params.get("expected_centered")
    options = first_child(root, "printOptions")
    return root is not None and type(expected) is bool and (
        unqualified_attr(options, "horizontalCentered", "").lower()
        in ("1", "true")
    ) == expected


PRINT_OPTIONS = {
    "vertical_centered": "verticalCentered",
    "grid_lines": "gridLines",
    "headings": "headings",
}
"""The print-sheet checkboxes a task names, and the attribute each is stored as.

Horizontal centering is stored the same way but is asked for with
``excel_worksheet_print_horizontal_centered``, so it is not repeated here.
"""


def check_excel_print_option(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one worksheet print option that is off unless it is stated."""
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    attribute = PRINT_OPTIONS.get(text_value(rule, "option"))
    expected = rule.params.get("expected_enabled")
    if root is None or attribute is None or type(expected) is not bool:
        return False
    options = first_child(root, "printOptions")
    return (
        unqualified_attr(options, attribute, "").lower() in ("1", "true")
    ) == expected


def check_excel_sheet_paper_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a worksheet's pageSetup paper-size code.

    ``pageSetup@paperSize`` defaults to 1, Letter, which is how Excel and
    LibreOffice read a page setup that leaves it out. A worksheet with no
    page setup at all states no paper and has none to compare.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    expected = rule.params.get("expected_paper_size")
    setup = first_child(root, "pageSetup")
    actual = (
        xsd_unsigned_int_value(unqualified_attr(setup, "paperSize", "1"))
        if setup is not None
        else None
    )
    return (
        isinstance(expected, int)
        and not isinstance(expected, bool)
        and actual == expected
    )


PAGE_BREAK_AXES = {"row": "rowBreaks", "column": "colBreaks"}
"""The two lists a worksheet records its manual page breaks in."""


def check_excel_page_break(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A worksheet starts a new printed page at one row or column.

    ``brk@id`` is zero-based and the break falls before it, so a new page
    starting at row 18 is recorded as ``id="17"`` -- the last row of the page
    before, counted from one -- which is what Excel, LibreOffice and
    ``openpyxl`` write for a break inserted above row 18. Excel also writes
    the automatic breaks it computed, which carry ``man="0"``; only the ones
    the author inserted are read.
    """
    root = doc.excel_sheet_root(selected_sheet(doc, rule))
    container = PAGE_BREAK_AXES.get(text_value(rule, "axis"))
    position = rule.integer("expected_position", minimum=1)
    expected = rule.params.get("expected_present", True)
    if root is None or container is None or type(expected) is not bool:
        return False
    if position is None:
        return False
    found = any(
        xsd_unsigned_int_value(unqualified_attr(entry, "id", "")) == position - 1
        and is_true(unqualified_attr(entry, "man", ""))
        for entry in descendants(first_child(root, container), "brk")
    )
    return found == expected


# ---------------------------------------------------------------------------
# What a sort or a filter leaves on screen
# ---------------------------------------------------------------------------
#
# Sorting and filtering are commands: they reorder rows and hide rows, and
# record what they did as a sortState or a filterColumn. The record is not
# re-applied when the file is opened -- openpyxl writes it without touching a
# row, and Excel and LibreOffice show the rows as they are stored -- so the
# rules below read the rows as well as the record.


def range_corners(reference: object) -> tuple[int, int, int, int] | None:
    """The first column, first row, last column and last row of one A1 range."""
    body = excel_ref_key(reference).rsplit("!", 1)[-1]
    first, _, last = body.partition(":")
    start = excel_cell_coordinates(first)
    end = excel_cell_coordinates(last) if last else start
    if min(*start, *end) < 1:
        return None
    return (
        min(start[0], end[0]),
        min(start[1], end[1]),
        max(start[0], end[0]),
        max(start[1], end[1]),
    )


SORT_KIND_RANKS = {"n": 0, "d": 0, "s": 1, "str": 1, "inlineStr": 1, "b": 2, "e": 3}
"""Where each kind of value sorts, ascending: numbers, text, logical values,
errors. Blank cells go last whichever way the sort runs."""


class UnreadableValue(Exception):
    """A cell whose value only an application could supply: a formula saved without its result."""


def formula_without_result(cell: ET.Element | None) -> bool:
    """Whether a cell holds a formula saved without its result, as a Python library writes one.

    openpyxl writes such a cell with an empty ``v``. Only a text result can
    be empty, and a cell holding one is typed ``str``, so an empty ``v`` of
    any other type holds no result either.
    """
    if cell is None or first_child(cell, "f") is None:
        return False
    value = first_child(cell, "v")
    return value is None or (
        not text_of_xml(value).strip() and unqualified_attr(cell, "t", "") != "str"
    )


def sort_value(doc: OpenXmlPackage, sheet: str, address: str) -> tuple[int, object] | None:
    """How one cell's value sorts, as its kind's rank and the value, or None when blank.

    Text sorts without regard to case, as the Sort dialog does by default.
    """
    cell = doc.excel_cell(sheet, address)
    text = doc.excel_cell_raw_text(sheet, address).strip()
    if formula_without_result(cell):
        raise UnreadableValue(address)
    if not text:
        return None
    kind = unqualified_attr(cell, "t", "") or "n"
    rank = SORT_KIND_RANKS.get(kind, 1)
    number = finite_float_text(text) if rank == 0 else None
    if rank == 0 and number is None:
        rank = 1
    return (rank, number if number is not None else text.casefold())


def collated(
    values: list[tuple[int, object] | None],
    collation: Callable[[str], object],
) -> list[tuple[int, object] | None]:
    """A run of sort values with their text put in one of :data:`TEXT_COLLATIONS`."""
    return [
        value if value is None or not isinstance(value[1], str) else (value[0], collation(value[1]))
        for value in values
    ]


def in_sort_order(values: list[tuple[int, object] | None], descending: bool) -> bool:
    """Whether a run of sort values is in order, with any blanks after the rest."""
    present = [value for value in values if value is not None]
    if values[: len(present)] != present:
        return False
    return all(
        (earlier >= later) if descending else (earlier <= later)
        for earlier, later in zip(present, present[1:])
    )


def keys_in_order(keys: list[list[tuple[int, object] | None]], descending: list[bool]) -> bool:
    """Whether rows are in the order a multi-level sort by ``keys`` puts them in.

    ``keys`` holds each key's values down the rows, first key first. The
    first key orders every row, and each later one orders the rows the
    earlier ones leave tied.
    """
    count = len(keys[0]) if keys else 0
    for index, values in enumerate(keys):
        tied_start = 0
        for position in range(1, count + 1):
            if position < count and all(
                keys[earlier][position] == keys[earlier][tied_start] for earlier in range(index)
            ):
                continue
            if not in_sort_order(values[tied_start:position], descending[index]):
                return False
            tied_start = position
    return True


def sorted_in_some_collation(
    keys: list[list[tuple[int, object] | None]],
    descending: list[bool],
) -> bool:
    """Whether :func:`keys_in_order` holds with text in one of :data:`TEXT_COLLATIONS`."""
    return any(
        keys_in_order([collated(values, collation) for values in keys], descending)
        for collation in TEXT_COLLATIONS
    )


def column_sort_values(
    doc: OpenXmlPackage,
    sheet: str,
    column: int,
    rows: range,
) -> list[tuple[int, object] | None]:
    """One column's sort values down a run of rows; raises :class:`UnreadableValue`."""
    return [sort_value(doc, sheet, excel_address_from_coordinates(column, row)) for row in rows]


def sort_applied(doc: OpenXmlPackage, sheet: str, state: ET.Element) -> bool:
    """Whether the rows a sort state covers are in the order its conditions state.

    The rows are the ones the first condition's range spans, which leaves
    out a header row a state's own range may include. A condition sorting by
    colour or icon, or by a custom list, cannot be read off the values and
    leaves the sort unconfirmed, as does a key cell holding a formula saved
    without its result.
    """
    conditions = child_elements(state, "sortCondition")
    corners = [range_corners(unqualified_attr(item, "ref", "")) for item in conditions]
    if not conditions or None in corners or any(
        (unqualified_attr(item, "sortBy", "") or "value") != "value"
        or unqualified_attr(item, "customList", "")
        for item in conditions
    ):
        return False
    by_columns = is_true(unqualified_attr(state, "columnSort", ""))
    first_column, first_row, last_column, last_row = corners[0]
    lines = range(first_column, last_column + 1) if by_columns else range(first_row, last_row + 1)
    try:
        keys = [
            [
                sort_value(
                    doc,
                    sheet,
                    excel_address_from_coordinates(line, corner[1])
                    if by_columns
                    else excel_address_from_coordinates(corner[0], line),
                )
                for line in lines
            ]
            for corner in corners
        ]
    except UnreadableValue:
        return False
    return sorted_in_some_collation(
        keys,
        [is_true(unqualified_attr(item, "descending", "")) for item in conditions],
    )


def filter_data_rows(doc: OpenXmlPackage, sheet: str, auto_filter: ET.Element) -> list[int]:
    """The rows under a filter's header row that hold a value inside its range.

    A row with nothing in it shows nothing whether it is hidden or not, so
    it is not asked about.
    """
    corners = range_corners(unqualified_attr(auto_filter, "ref", ""))
    if corners is None:
        return []
    first_column, header_row, last_column, last_row = corners
    return sorted(
        {
            row
            for address in doc.excel_cell_index(sheet)
            for column, row in (excel_cell_coordinates(address),)
            if header_row < row <= last_row
            and first_column <= column <= last_column
            and doc.excel_cell_raw_text(sheet, address).strip()
        }
    )


def filter_applied(
    doc: OpenXmlPackage,
    sheet: str,
    auto_filter: ET.Element,
    column: str,
    keeps: Callable[[str], bool | None],
) -> bool:
    """Whether the filter's rows are shown and hidden as one column's criterion says.

    ``keeps`` says of one cell of ``column`` whether its row passes, or
    None for a row that may show or be hidden. A row that fails has to be
    hidden. A row that passes has to be showing when this is the filter's
    only filtered column; with others, another column may hide it, so it is
    not asked about. A column entry stating no criterion, which LibreOffice
    writes for a column whose button it hides, filters nothing and is not
    another. A filter over no data shows nothing either way and does not
    count.
    """
    rows = filter_data_rows(doc, sheet, auto_filter)
    if not rows:
        return False
    alone = len([entry for entry in child_elements(auto_filter, "filterColumn") if len(entry)]) == 1
    elements = excel_row_elements(doc, sheet)
    unlisted_hidden = excel_unlisted_rows_hidden(doc, sheet)
    for row in rows:
        hidden = excel_row_hidden(elements.get(row), unlisted_hidden)
        passes = keeps(f"{column.upper()}{row}")
        if passes is None:
            continue
        if (not passes and not hidden) or (passes and hidden and alone):
            return False
    return True


def wildcard_pattern(value: str) -> re.Pattern[str]:
    """A criterion's text as the filter matches it: ``*`` any run, ``?`` one character, ``~`` escaping."""
    parts: list[str] = []
    escaped = False
    for char in value:
        if escaped:
            parts.append(re.escape(char))
            escaped = False
        elif char == "~":
            escaped = True
        elif char == "*":
            parts.append(".*")
        elif char == "?":
            parts.append(".")
        else:
            parts.append(re.escape(char))
    return re.compile("".join(parts), re.IGNORECASE | re.DOTALL)


def custom_criterion_holds(doc: OpenXmlPackage, sheet: str, address: str, criterion: ET.Element) -> bool:
    """Whether one cell passes one Custom AutoFilter criterion.

    A number is compared with a number as a number; otherwise the text is
    compared, without regard to case, and an equality reads ``*`` and ``?``
    as wildcards, which is how "begins with" and "contains" are stored. A
    blank cell passes only an equality with nothing and an inequality.
    """
    operator = unqualified_attr(criterion, "operator", "") or "equal"
    wanted = unqualified_attr(criterion, "val", "")
    text = excel_cell_text(doc, sheet, address).strip()
    kind = unqualified_attr(doc.excel_cell(sheet, address), "t", "") or "n"
    number = finite_float_text(text) if kind == "n" and text else None
    wanted_number = finite_float_text(wanted.strip())
    if operator in ("equal", "notEqual"):
        if number is not None and wanted_number is not None:
            same = number == wanted_number
        else:
            same = wildcard_pattern(wanted).fullmatch(text) is not None
        return same == (operator == "equal")
    if number is not None and wanted_number is not None:
        actual, limit = number, wanted_number
    elif number is None and wanted_number is None and text:
        actual, limit = text.casefold(), wanted.casefold()
    else:
        return False
    return {
        "greaterThan": actual > limit,
        "greaterThanOrEqual": actual >= limit,
        "lessThan": actual < limit,
        "lessThanOrEqual": actual <= limit,
    }.get(operator, False)


def key_column(reference: str) -> int | None:
    """The one column a reference names, or None when it spans several or none."""
    corners = range_corners(reference)
    return corners[0] if corners is not None and corners[0] == corners[2] else None


def ranges_overlap(
    first: tuple[int, int, int, int],
    second: tuple[int, int, int, int],
) -> bool:
    """Whether two ranges, as :func:`range_corners` gives them, share a cell."""
    return (
        first[0] <= second[2]
        and second[0] <= first[2]
        and first[1] <= second[3]
        and second[1] <= first[3]
    )


def sort_states(doc: OpenXmlPackage, sheet: str) -> list[ET.Element]:
    """The sort records a worksheet keeps: its own, and those of its tables.

    A sort of a range is recorded on the worksheet, either on its own or in
    its AutoFilter. A sort of a table is recorded in the table's part, in the
    table's AutoFilter or on the table, which is where Excel and LibreOffice
    both write it. A worksheet record over a table's cells is not one Excel
    or LibreOffice keeps, so it does not count.
    """
    root = doc.excel_sheet_root(sheet)
    tables = [
        table
        for path in excel_table_paths(doc, sheet)
        if (table := doc.xml(path)) is not None
    ]
    table_ranges = [
        corners
        for table in tables
        if (corners := range_corners(unqualified_attr(table, "ref", ""))) is not None
    ]
    states: list[ET.Element] = []
    for holder in (root, first_child(root, "autoFilter")):
        for state in child_elements(holder, "sortState"):
            corners = range_corners(unqualified_attr(state, "ref", ""))
            if corners is not None and not any(
                ranges_overlap(corners, table) for table in table_ranges
            ):
                states.append(state)
    for table in tables:
        for holder in (first_child(table, "autoFilter"), table):
            states.extend(child_elements(holder, "sortState"))
    return states


def submitted_sort_states(
    doc: OpenXmlPackage,
    sheet: str,
    context: RuleContext | None,
) -> list[ET.Element]:
    """The sort records of :func:`sort_states`, read from the submission as it was saved.

    A rule that reads computed values is given a copy of the submission
    LibreOffice recalculated, and that save rewrites the records it keeps:
    a condition keyed on the second column of a range comes back keyed on
    the first. The records are therefore read from the submitted file when
    the scorer has it, and from ``doc`` otherwise.
    """
    result_path = context.result_path if context is not None else None
    if result_path is None or not Path(result_path).is_file():
        return sort_states(doc, sheet)
    with OpenXmlPackage(result_path) as submitted:
        return sort_states(submitted, sheet)


def sort_block_columns(
    doc: OpenXmlPackage,
    sheet: str,
    key: int,
    rows: range,
    stated: list[tuple[int, int, int, int]],
) -> list[int]:
    """The columns a sort by one key column moves along with it.

    A stated range over several columns that holds the key is the block the
    task sorts. Without one, the block is the run of columns either side of
    the key that hold something in the sorted rows, which is the block the
    Sort command extends a selection inside a list to. A formula saved
    without its result holds something too.
    """
    spans = [corners for corners in stated if corners[0] <= key <= corners[2] and corners[0] < corners[2]]
    if spans:
        return sorted({column for corners in spans for column in range(corners[0], corners[2] + 1)})
    filled = {
        column
        for address in doc.excel_cell_index(sheet)
        for column, row in (excel_cell_coordinates(address),)
        if row in rows
        and (
            doc.excel_cell_raw_text(sheet, address).strip()
            or formula_without_result(doc.excel_cell(sheet, address))
        )
    }
    first = last = key
    while first - 1 in filled:
        first -= 1
    while last + 1 in filled:
        last += 1
    return list(range(first, last + 1))


def stored_value_key(text: str) -> str:
    """One stored value as rows are matched on: numbers to twelve significant digits, text as stored."""
    number = finite_float_text(text)
    return f"{number:.12g}" if number is not None else text


def rows_rearranged(
    doc: OpenXmlPackage,
    seed: OpenXmlPackage,
    sheet: str,
    rows: range,
    columns: list[int],
    seed_sheet: str,
) -> bool:
    """Whether a run of rows holds the seed's rows over ``columns``, each whole, in some order.

    A sort moves whole rows, so every row keeps the cells it started with
    and none is dropped, added or rewritten; a key column reordered on its
    own leaves rows the seed never had. ``sheet`` is the submission's
    worksheet and ``seed_sheet`` the seed's own name for it
    (:func:`~.excel_dom.seed_sheet_name`).

    The submission is read with its formulas computed, the seed as it was
    given. A seed column holding a formula has no value the row carries with
    it (:func:`seed_known_columns`); it is derived from the row's other
    cells, so the rows are matched on the rest, and with no column left they
    cannot be.
    """
    if seed.excel_sheet_root(seed_sheet) is None:
        return False
    known = seed_known_columns(seed, seed_sheet, rows, columns)
    if not known:
        return False

    def lines(package: OpenXmlPackage, name: str) -> Counter[tuple[str, ...]]:
        return Counter(
            tuple(
                stored_value_key(package.excel_cell_raw_text(name, excel_address_from_coordinates(column, row)).strip())
                for column in known
            )
            for row in rows
        )

    return lines(doc, sheet) == lines(seed, seed_sheet)


def seed_known_columns(seed: OpenXmlPackage, sheet: str, rows: range, columns: list[int]) -> list[int]:
    """The columns whose seed cells over ``rows`` all hold a value the row carries with it.

    That is a value typed in, not a formula. A formula is computed again
    where it lands, so one reading its own position -- ``=ROW()-1``
    numbering the rows, a running total -- shows another value once a sort
    or a deletion moves its row, though the row is the same one; and a seed
    a Python library wrote stores a formula without its result, which the
    scorer, not given the seed recalculated, cannot read at all. A column
    holding a formula in any of the rows is left out: it is derived from the
    row's other cells, and those are what tell the rows apart.
    """
    return [
        column
        for column in columns
        if not any(
            first_child(seed.excel_cell(sheet, excel_address_from_coordinates(column, row)), "f") is not None
            for row in rows
        )
    ]


def seed_valued_columns(seed: OpenXmlPackage, sheet: str, rows: range, columns: list[int]) -> list[int]:
    """The columns whose seed cells over ``rows`` all have a value to read.

    A formula saved with its result has one, the value the seed showed; one
    saved without it (:func:`formula_without_result`) has none.
    """
    return [
        column
        for column in columns
        if not any(
            formula_without_result(seed.excel_cell(sheet, excel_address_from_coordinates(column, row)))
            for row in rows
        )
    ]


LATER_KEY_SEARCH_LIMIT = 3
"""The furthest key place an unrecorded sort is searched for.

Without a sort record the earlier keys of a multi-level sort have to be
found among the block's columns, and each further place multiplies the
candidates; a sort by more keys is confirmed only by its record."""


def sorted_by_column(
    doc: OpenXmlPackage,
    sheet: str,
    key: int,
    rows: range,
    descending: bool,
    position: int | None,
    columns: list[int],
) -> bool:
    """Whether rows stand in the order a sort by column ``key``, in its stated place, leaves them.

    As the first key the column's values run in order down the rows. As a
    later key it orders the rows the earlier keys leave tied. The rule does
    not say which columns those are, so any columns of the block, each in
    either direction, may be them, provided they leave some rows tied that
    the key tells apart: otherwise the key ordered nothing. ``position``
    None accepts the key in any place up to :data:`LATER_KEY_SEARCH_LIMIT`.
    """
    try:
        key_values = column_sort_values(doc, sheet, key, rows)
    except UnreadableValue:
        return False
    if len([value for value in key_values if value is not None]) < 2:
        return False
    places = (position,) if position is not None else range(1, LATER_KEY_SEARCH_LIMIT + 1)
    others: dict[int, list[tuple[int, object] | None]] = {}
    for column in columns:
        if column == key:
            continue
        try:
            others[column] = column_sort_values(doc, sheet, column, rows)
        except UnreadableValue:
            continue
    for place in places:
        if place > LATER_KEY_SEARCH_LIMIT:
            continue
        for earlier in itertools.permutations(others, place - 1):
            for directions in itertools.product((False, True), repeat=place - 1):
                keys = [others[column] for column in earlier] + [key_values]
                if sorted_in_some_collation(keys, [*directions, descending]) and (
                    key_breaks_ties(keys) if place > 1 else key_orders_rows(key_values)
                ):
                    return True
    return False


def key_orders_rows(values: list[tuple[int, object] | None]) -> bool:
    """Whether a first sort key has rows to order: at least two of its values differ.

    A column of one repeated value stands in order whichever way a sort runs,
    so it orders nothing and is no evidence of a sort by it: a sheet sorted by
    another column, beside a column that happens to be constant, must not pass
    as sorted by that constant column.
    """
    return len({value for value in values if value is not None}) >= 2


def key_breaks_ties(keys: list[list[tuple[int, object] | None]]) -> bool:
    """Whether the last key tells apart some rows every earlier key leaves tied."""
    groups: dict[tuple[object, ...], set[object]] = {}
    for position, value in enumerate(keys[-1]):
        tie = tuple(values[position] for values in keys[:-1])
        groups.setdefault(tie, set()).add(value)
    return any(len(values) > 1 for values in groups.values())


def check_excel_sheet_sort_condition(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a worksheet range is sorted, in one direction, by the stated key.

    A sort is judged by the rows it leaves. A single-column reference among
    the acceptable ones names the key column and, by its rows, the data rows
    the sort orders, header excluded. Without one the rows do not say which
    column they were sorted by and only a sort record would, which a
    LibreOffice sort never writes, so such a statement is unreadable and
    fails either direction. The key's rows have to stand in the key's
    order (:func:`sorted_by_column`), text in code-point or pinyin order,
    blanks last. With the seed, the file the submission started from, they
    also have to be the seed's rows rearranged over the block the sort
    moves (:func:`sort_block_columns`, :func:`rows_rearranged`), so a key
    column rewritten on its own is not a sort; the seed is read on its own
    worksheet, which a task renaming it names by its old name
    (:func:`~.excel_dom.seed_sheet_name`). LibreOffice sorts a range
    without recording it, which is why the rows decide.

    A sort record is a second way to pass, and needs its rows in order too.
    The records read are the ones :func:`sort_states` names, as the
    submission saved them (:func:`submitted_sort_states`). One condition
    in the stated direction has to name a key column, whichever rows it
    spans, and the rows of the state's range have to be in the order its
    conditions state (:func:`sort_applied`).

    ``key_position`` makes it the sort's first, second or later key: a
    multi-level sort by department and then amount is not one by amount
    and then department.
    """
    sheet = selected_sheet(doc, rule)
    root = doc.excel_sheet_root(sheet)
    expected_refs = {
        excel_ref_key(value)
        for value in excel_alternatives(rule.params.get("expected_refs"))
        if excel_ref_key(value)
    }
    expected_descending = rule.params.get("expected_descending")
    position = rule.params.get("key_position")
    if root is None or not expected_refs or type(expected_descending) is not bool:
        return False
    if position is not None and (type(position) is not int or position < 1):
        return False
    key_columns = {key_column(ref) for ref in expected_refs} - {None}
    if not key_columns:
        return False
    seed = context.seed_document() if context is not None else None
    seed_sheet = seed_sheet_name(seed, rule, sheet) if seed is not None else sheet
    stated = [corners for ref in expected_refs if (corners := range_corners(ref)) is not None]
    for ref in expected_refs:
        column = key_column(ref)
        corners = range_corners(ref)
        if column is None or corners is None:
            continue
        rows = range(corners[1], corners[3] + 1)
        columns = sort_block_columns(seed if seed is not None else doc, seed_sheet, column, rows, stated)
        if sorted_by_column(doc, sheet, column, rows, expected_descending, position, columns) and (
            seed is None or rows_rearranged(doc, seed, sheet, rows, columns, seed_sheet)
        ):
            return True
    for state in submitted_sort_states(doc, sheet, context):
        state_ref = excel_ref_key(unqualified_attr(state, "ref", ""))
        named = any(
            is_true(unqualified_attr(condition, "descending", "")) == expected_descending
            and key_column(unqualified_attr(condition, "ref", "")) in key_columns
            for index, condition in enumerate(child_elements(state, "sortCondition"), start=1)
            if position is None or index == position
        )
        if not named or not sort_applied(doc, sheet, state):
            continue
        state_corners = range_corners(state_ref)
        first_condition = range_corners(
            unqualified_attr(first_child(state, "sortCondition"), "ref", "")
        )
        if seed is None or (
            state_corners is not None
            and first_condition is not None
            and rows_rearranged(
                doc,
                seed,
                sheet,
                range(first_condition[1], first_condition[3] + 1),
                list(range(state_corners[0], state_corners[2] + 1)),
                seed_sheet,
            )
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Page setup and margins
# ---------------------------------------------------------------------------


def fits_to_pages(root: ET.Element | None) -> bool:
    """Whether a worksheet prints scaled to a number of pages rather than by a percentage.

    The Page Setup dialog's "Fit to" choice is ``pageSetUpPr@fitToPage``;
    while it is on, the page counts decide the scale and ``pageSetup@scale``
    is ignored, and while it is off the page counts are.
    """
    return is_true(unqualified_attr(first_descendant(root, "pageSetUpPr"), "fitToPage", ""))


def check_excel_page_setup_fit_to_height_absent(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that the worksheet fits its width to pages and leaves its height automatic.

    "Fit to 1 page wide by [blank] tall" is stored as ``fitToHeight="0"``,
    which puts no limit on the page count down. Omitting the attribute is
    not that: its schema default is 1, one page tall. The page counts apply
    only while fitting to pages is switched on.
    """
    path = excel_selected_sheet_path(doc, text_value(rule, "sheet"))
    root = doc.xml(path) if path else None
    setup = first_child(root, "pageSetup")
    return (
        setup is not None
        and fits_to_pages(root)
        and xsd_unsigned_int_value(unqualified_attr(setup, "fitToHeight", "1")) == 0
    )


def check_excel_page_setup_scale(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the percentage a selected worksheet prints at.

    The percentage is printed only while the sheet is not fitted to pages,
    so a scale stored under a switched-on "Fit to" is not the one it prints
    at. ``pageSetup@scale`` defaults to 100, and Excel leaves it out at 100.
    """
    path = excel_selected_sheet_path(doc, text_value(rule, "sheet"))
    root = doc.xml(path) if path else None
    expected = rule.params.get("expected_scale")
    actual = xsd_unsigned_int_value(
        unqualified_attr(first_child(root, "pageSetup"), "scale", "100")
    )
    return (
        isinstance(expected, int)
        and not isinstance(expected, bool)
        and root is not None
        and not fits_to_pages(root)
        and actual == expected
    )


def page_margin_matches(
    root: ET.Element | None,
    attribute: str,
    expected: object,
    unit: str,
) -> bool:
    """Whether one ``pageMargins`` attribute states a length, in one unit.

    The format stores every margin in inches, so a task stating one in
    centimetres is compared after converting both sides rather than by
    converting the task's number into the format's unit and losing a digit.
    """
    if (
        unit not in ("inches", "centimeters")
        or isinstance(expected, bool)
        or not isinstance(expected, (int, float))
    ):
        return False
    actual = finite_float_text(
        unqualified_attr(first_child(root, "pageMargins"), attribute, "")
    )
    if actual is None:
        return False
    expected_cm = float(expected) * (2.54 if unit == "inches" else 1.0)
    return numbers_close(actual * 2.54, expected_cm, CENTIMETER_TOLERANCE)


def check_excel_sheet_header_footer_margin(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a worksheet header/footer margin in one explicit unit."""
    part = text_value(rule, "part")
    if part not in ("header", "footer"):
        return False
    return page_margin_matches(
        doc.excel_sheet_root(selected_sheet(doc, rule)),
        part,
        rule.params.get("expected_margin"),
        text_value(rule, "unit"),
    )


def check_excel_page_margin(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one of a worksheet's four page margins in one explicit unit.

    These are the margins the page-setup dialog shows; the distance the header
    and the footer sit from the paper edge is a different pair of attributes
    and is asked for with ``excel_sheet_header_footer_margin``.
    """
    side = text_value(rule, "side")
    if side not in ("left", "right", "top", "bottom"):
        return False
    return page_margin_matches(
        doc.excel_sheet_root(selected_sheet(doc, rule)),
        side,
        rule.params.get("expected_margin"),
        text_value(rule, "unit"),
    )


# ---------------------------------------------------------------------------
# Auto filter: column values
# ---------------------------------------------------------------------------


def shown_number(text: str) -> float | None:
    """The number a value reads as the way a cell displays it: ``1,500``, ``¥1500``, ``12.5%``."""
    stripped = re.sub(rf"[\s,{CURRENCY_SYMBOLS}]", "", str(text or ""))
    percent = stripped.endswith("%")
    number = finite_float_text(stripped[:-1] if percent else stripped)
    return None if number is None else number / 100 if percent else number


def filter_values_match(actual: str, expected: str) -> bool:
    """Whether two filter values, as a task or a filter states them, are one value.

    A filter stores a ticked value as the cell displays it, so ``1,500``
    and ``1500`` are the same value, as are ``12.5%`` and ``0.125``.
    """
    if excel_values_match(actual, expected):
        return True
    actual_number, expected_number = shown_number(actual), shown_number(expected)
    return (
        actual_number is not None
        and expected_number is not None
        and math.isclose(actual_number, expected_number, rel_tol=1e-9, abs_tol=1e-12)
    )


DATE_GROUP_FIELDS = ("year", "month", "day", "hour", "minute", "second")
"""The fields of a ``dateGroupItem``, coarsest first; its ``dateTimeGrouping``
names the finest one it keeps by."""

STATED_DATE = re.compile(
    r"(\d{4})(?:[-/.](\d{1,2})(?:[-/.](\d{1,2})"
    r"(?:[ T]+(\d{1,2})(?::(\d{2})(?::(\d{2}))?)?)?)?)?"
    r"|(\d{4})年(?:(\d{1,2})月(?:(\d{1,2})日)?)?"
)
"""A date written year first, as far as the field it stops at: ``2024``,
``2024-01``, ``2024/1/15``, ``2024-01-15 10:30``, ``2024年1月15日``."""


def date_group_fields(item: ET.Element) -> tuple[int, ...] | None:
    """The date one ``dateGroupItem`` keeps, as its fields down to its grouping, or None when unreadable.

    Excel stores a ticked date of a date column this way rather than as a
    ``filter`` value: ``year="2024" month="1" day="15"`` with grouping
    ``day`` keeps that day, and with grouping ``month`` the whole month.
    """
    grouping = unqualified_attr(item, "dateTimeGrouping", "")
    if grouping not in DATE_GROUP_FIELDS:
        return None
    fields = [
        xsd_unsigned_int_value(unqualified_attr(item, name, ""))
        for name in DATE_GROUP_FIELDS[: DATE_GROUP_FIELDS.index(grouping) + 1]
    ]
    if any(field is None for field in fields):
        return None
    return tuple(field for field in fields if field is not None)


def stated_date_fields(text: str) -> tuple[int, ...] | None:
    """A value read as a year-first date, as its fields down to the last one written, or None.

    A value naming only a year or a month names every date in it, which is
    how the filter's list offers a whole year or month to tick.
    """
    match = STATED_DATE.fullmatch(str(text or "").strip())
    if match is None:
        return None
    fields = tuple(int(group) for group in match.groups() if group is not None)
    try:
        dt.datetime(*fields, *(1, 1, 0, 0, 0)[len(fields) - 1 :])
    except ValueError:
        return None
    return fields


def cell_date_fields(doc: OpenXmlPackage, sheet: str, address: str) -> tuple[int, ...] | None:
    """The date one cell shows, as year to second, or None when it shows no date.

    A cell shows a date when it holds a number under a date format; the
    number counts days in the workbook's date system
    (:func:`~.excel_dom.excel_serial_moment`).
    """
    raw = doc.excel_cell_raw_text(sheet, address).strip()
    kind = unqualified_attr(doc.excel_cell(sheet, address), "t", "") or "n"
    number = finite_float_text(raw) if kind == "n" else None
    section = excel_number_format_sections(excel_cell_number_format(doc, sheet, address))[0]
    if number is None or excel_number_format_kind(section) != "date":
        return None
    moment = excel_serial_moment(number, doc._excel_date1904())
    if moment is None:
        return None
    return (moment.year, moment.month, moment.day, moment.hour, moment.minute, moment.second)


def filter_entry_matches(entry: str | tuple[int, ...] | None, expected: str) -> bool:
    """Whether one value a filter column stores is a value a task stated.

    A ``filter`` or ``customFilter`` value is compared as
    :func:`filter_values_match` compares it. A date group (a tuple of
    :func:`date_group_fields`, None when unreadable) matches a date stated
    year first when one of the two lies within the other: a month a task
    states is kept by ticking each of its days, which is how LibreOffice
    saves a month Excel stored whole, and a day it states by a month group
    that, over the column's dates, keeps that day alone -- which
    :func:`filter_applied` judges on the rows.
    """
    if isinstance(entry, str):
        return filter_values_match(entry, expected)
    stated = stated_date_fields(expected)
    if entry is None or stated is None:
        return False
    common = min(len(entry), len(stated))
    return entry[:common] == stated[:common]


def cell_shows_value(doc: OpenXmlPackage, sheet: str, address: str, value: str) -> bool:
    """Whether one cell holds, or displays, a value a filter keeps.

    A filter's list offers each value as the cell displays it: a number
    formatted with two decimals shows rounded to two, a percent shows a
    hundred times over. So a number matches a stated value it rounds to
    under its own format, as well as one equal to it. A cell showing a date
    matches a date stated year first (:func:`stated_date_fields`) that it
    falls within, so ``2024-01`` keeps every day of that January. A logical
    value is ``TRUE`` or ``FALSE``, as it shows.
    """
    raw = excel_cell_text(doc, sheet, address).strip()
    if excel_values_match(raw, value):
        return True
    shown_date = cell_date_fields(doc, sheet, address)
    if shown_date is not None:
        stated = stated_date_fields(value)
        return stated is not None and shown_date[: len(stated)] == stated
    kind = unqualified_attr(doc.excel_cell(sheet, address), "t", "") or "n"
    number = finite_float_text(raw) if kind == "n" else None
    shown = shown_number(value)
    if number is None or shown is None:
        return False
    section = excel_number_format_sections(excel_cell_number_format(doc, sheet, address))[0]
    family = excel_number_format_kind(section)
    if family not in ("number", "percent", "currency"):
        return False
    decimals = excel_number_format_decimals(excel_number_format_skeleton(section))
    if family == "percent":
        decimals += 2
    return abs(number - shown) <= 0.5 * 10**-decimals + 1e-9


def check_excel_auto_filter_column(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the values one worksheet auto-filter column keeps, and that it keeps them.

    The column's stored values have to be the stated ones, as a set and in
    any order, each matched as :func:`filter_entry_matches` reads a value,
    the dates Excel stores as ``dateGroupItem`` included; and the filter has
    to have been applied: every row whose value in the
    column is not one of them is hidden (:func:`filter_applied`, reading a
    cell as :func:`cell_shows_value` does). The filter is the worksheet's or,
    for a column inside an Excel table, the table's
    (:func:`~.excel_dom.excel_column_auto_filter`).
    """
    sheet = selected_sheet(doc, rule)
    column = text_value(rule, "column")
    stated = rule.params.get("expected_values")
    expected = [str(value) for value in stated] if isinstance(stated, list) else []
    found = excel_column_auto_filter(doc, sheet, column)
    if not expected or found is None:
        return False
    auto_filter, relative_column = found
    for filter_column in child_elements(auto_filter, "filterColumn"):
        if (
            xsd_unsigned_int_value(unqualified_attr(filter_column, "colId", ""))
            != relative_column
        ):
            continue
        actual: list[str | tuple[int, ...] | None] = [
            unqualified_attr(item, "val", "")
            for item in descendants(filter_column, "filter")
        ] + [
            unqualified_attr(item, "val", "")
            for item in descendants(filter_column, "customFilter")
            if (unqualified_attr(item, "operator", "") or "equal") == "equal"
        ] + [
            date_group_fields(item)
            for item in descendants(filter_column, "dateGroupItem")
        ]
        return (
            bool(actual)
            and all(any(filter_entry_matches(value, wanted) for wanted in expected) for value in actual)
            and all(any(filter_entry_matches(value, wanted) for value in actual) for wanted in expected)
            and filter_applied(
                doc,
                sheet,
                auto_filter,
                column,
                lambda address: any(
                    cell_shows_value(doc, sheet, address, value) for value in expected
                ),
            )
        )
    return False


# ---------------------------------------------------------------------------
# Subtotals, outlining and the advanced filter
#
# The Subtotal command writes three things at once: a SUBTOTAL formula in each
# summary cell, an outline level on each detail row, and the switch saying
# which side the summary sits on. The advanced filter writes nothing to the
# worksheet at all -- its three ranges live as built-in workbook names.
# ---------------------------------------------------------------------------


def check_excel_outline_level(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a row or column outline level on selected worksheets.

    A column takes its level from the column element that governs it
    (:func:`~.cell.governing_column_elements`), so an override appended inside
    a span an earlier element already covers outlines nothing.
    """
    expected = rule.params.get("expected_level")
    element_kind = text_value(rule, "element_kind")
    if (
        not isinstance(expected, int)
        or isinstance(expected, bool)
        or expected < 1
        or element_kind not in ("row", "column")
    ):
        return False

    def elements(sheet: str) -> list[ET.Element]:
        root = doc.excel_sheet_root(sheet)
        return descendants(root, "row") if element_kind == "row" else governing_column_elements(root)

    return any(
        spreadsheet_outline_level_value(
            unqualified_attr(element, "outlineLevel", "")
        )
        == expected
        for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet"))
        for element in elements(sheet)
    )


def check_excel_subtotal_function(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Which aggregate the summary cells of a subtotal compute.

    This is the Subtotal dialog's second drop-down. The aggregate is
    SUBTOTAL's first argument, a number rather than a name, and adding 100
    to it makes it skip rows hidden by hand -- both forms name the same
    aggregate and satisfy the same rule. ``addresses`` names the summary
    cells, every one of which has to compute the stated aggregate.
    """
    cells = addresses(rule)
    expected = text_value(rule, "expected_function")
    if not cells or expected not in SUBTOTAL_FUNCTIONS:
        return False
    return any(
        all(
            excel_subtotal_aggregate(doc.excel_formula_text(sheet, address)) == expected
            for address in cells
        )
        for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet"))
    )


SUMMARY_POSITIONS = {"below": "summaryBelow", "right": "summaryRight"}
"""The two checkboxes in the Settings dialog behind the Outline group.

Both default to on, and Excel writes the element out only to turn one off,
so a worksheet stating no outline properties has its summaries below and to
the right of the detail.
"""


def check_excel_subtotal_summary_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Where a subtotal puts its summary row relative to the detail rows.

    ``below`` is the "summary below data" checkbox the Subtotal dialog shows
    directly; ``right`` is its column counterpart. Both are on unless the
    worksheet says otherwise, so the assertion reads an absent element as
    the summary sitting below and to the right. Asking for that default back
    is what a worksheet nobody touched already shows, so it is judged on
    every selected worksheet (:func:`~.excel_dom.on_selected_sheets`).
    """
    attribute = SUMMARY_POSITIONS.get(text_value(rule, "direction"), "")
    expected = rule.boolean("expected_after", default=True)
    if not attribute or expected is None:
        return False
    return on_selected_sheets(
        doc,
        rule,
        lambda sheet: (
            unqualified_attr(
                first_descendant(doc.excel_sheet_root(sheet), "outlinePr"),
                attribute,
                "true",
            ).lower()
            in ("1", "true")
        )
        == expected,
        negated=expected,
    )


def check_excel_outline_group(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that a stated span of rows is grouped at one outline level.

    ``excel_outline_level`` answers that some row of the worksheet reached a
    level; this answers which rows did, which is what a task grouping rows
    3 to 8 asks for. Every named row has to carry the level and -- unless
    ``exactly`` is turned off -- no other row may, so a group spilling into
    the rows around it is not accepted.
    """
    wanted = set(excel_row_numbers(rule.params.get("rows")))
    expected = rule.number("expected_level")
    exactly = rule.boolean("exactly", default=True)
    if not wanted or expected is None or exactly is None or expected < 1:
        return False
    level = int(expected)
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        rows = excel_row_elements(doc, sheet)
        at_level = {
            number
            for number, element in rows.items()
            if spreadsheet_outline_level_value(
                unqualified_attr(element, "outlineLevel", "")
            )
            == level
        }
        if wanted <= at_level and (not exactly or at_level == wanted):
            return True
    return False


def check_excel_outline_collapsed(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that an outline is collapsed to a stated level.

    The buttons numbered 1, 2, 3 above the row headers: showing level 2
    means every row outlined deeper than 2 is hidden and every row at 2 or
    shallower is not. A worksheet whose rows all sit at the stated level or
    above has nothing to collapse and does not satisfy the rule, because
    there is then no way to tell a collapsed outline from an absent one.
    """
    expected = rule.number("expected_level")
    if expected is None or expected < 0:
        return False
    level = int(expected)
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        rows = excel_row_elements(doc, sheet).values()
        deeper = [
            element
            for element in rows
            if (
                spreadsheet_outline_level_value(
                    unqualified_attr(element, "outlineLevel", "")
                )
                or 0
            )
            > level
        ]
        shallower = [element for element in rows if element not in deeper]
        if (
            deeper
            and all(excel_row_hidden(element) for element in deeper)
            and not any(excel_row_hidden(element) for element in shallower)
        ):
            return True
    return False


def check_excel_auto_filter_range(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a worksheet is filtered, and over which range.

    A task turning the filter on names ``expected_ref``; a task asking for
    it to be off states ``expected_present=false`` and no range, which every
    selected worksheet has to answer (:func:`~.excel_dom.on_selected_sheets`).
    The range a table filters is its own and is asked with
    ``excel_table_autofilter``.
    """
    expected = rule.boolean("expected_present", default=True)
    wanted = {
        excel_ref_key(value)
        for value in excel_alternatives(rule.params.get("expected_ref"))
        if excel_ref_key(value)
    }
    if expected is None or (wanted and not expected):
        return False

    def holds(sheet: str) -> bool:
        auto_filter = excel_auto_filter(doc, sheet)
        return (auto_filter is not None) == expected and (
            not wanted or excel_ref_key(unqualified_attr(auto_filter, "ref", "")) in wanted
        )

    return on_selected_sheets(doc, rule, holds, negated=not expected)


CUSTOM_FILTER_OPERATORS = (
    "equal", "notEqual", "greaterThan", "greaterThanOrEqual",
    "lessThan", "lessThanOrEqual",
)
"""The comparisons the Custom AutoFilter dialog offers. A criterion stating
none of them is an equality, which is the attribute's own default."""


def check_excel_auto_filter_custom(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a custom auto-filter criterion: its comparison and its value.

    This is the Custom Filter dialog -- "greater than 1000", "begins with
    甲" -- as opposed to ticking values in the list, which
    ``excel_auto_filter_column`` reads. Stating ``expected_both`` says
    whether the column's two criteria are joined by And or by Or; a column
    with one criterion stores neither and answers neither. The value is
    compared whole, and as a number when both sides are numbers, so ``80``
    and ``80.0`` are one value and ``800`` is another. The filter has to
    have been applied as well: every row the column's criteria reject is
    hidden (:func:`filter_applied`).

    A rule not stating ``expected_both`` states the column's whole filter,
    so the criteria recorded for the column, joined as they are, have to
    keep exactly the cells the stated one keeps: a second criterion Or'd in
    that keeps every row filters nothing, and one And'ed in hides rows the
    task keeps. Criteria that come to the same rows -- the stated one
    written twice, say -- are the same filter. A rule stating
    ``expected_both`` leaves the other criterion unstated, so there the
    rows are judged by the two as recorded.

    The filter is the worksheet's or, for a column inside an Excel table,
    the table's; ``sheet`` offers alternative spellings, and omitting it
    asks about every worksheet.
    """
    column = text_value(rule, "column")
    operator = text_value(rule, "expected_operator")
    expected_value = text_value(rule, "expected_value")
    expected_both = rule.params.get("expected_both")
    if operator and operator not in CUSTOM_FILTER_OPERATORS:
        return False
    if not operator and not expected_value:
        return False
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        found = excel_column_auto_filter(doc, sheet, column)
        if found is None:
            continue
        auto_filter, relative = found
        for filter_column in child_elements(auto_filter, "filterColumn"):
            if (
                xsd_unsigned_int_value(unqualified_attr(filter_column, "colId", ""))
                != relative
            ):
                continue
            block = first_child(filter_column, "customFilters")
            if block is None:
                continue
            criteria = child_elements(block, "customFilter")
            if type(expected_both) is bool and (
                len(criteria) != 2
                or (unqualified_attr(block, "and", "").lower() in ("1", "true")) != expected_both
            ):
                continue
            joined = all if is_true(unqualified_attr(block, "and", "")) else any

            def recorded(address: str) -> bool:
                return joined(custom_criterion_holds(doc, sheet, address, entry) for entry in criteria)

            cells = [f"{column.upper()}{row}" for row in filter_data_rows(doc, sheet, auto_filter)]
            if any(
                (not operator or unqualified_attr(entry, "operator", "equal") == operator)
                and (
                    not expected_value
                    or excel_values_match(unqualified_attr(entry, "val", ""), expected_value)
                )
                and (
                    type(expected_both) is bool
                    or all(
                        custom_criterion_holds(doc, sheet, address, entry) == recorded(address)
                        for address in cells
                    )
                )
                for entry in criteria
            ) and filter_applied(doc, sheet, auto_filter, column, recorded):
                return True
    return False


def check_excel_filter_visible_rows(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check exactly which rows a filter left showing.

    This reads the result rather than the criterion: filtering hides the
    rows that do not match, so a task asking for the records over 1000 is
    answered by those rows and no others still being visible. ``rows`` names
    the survivors and ``over`` the span the filter covers, header included;
    every row in the span that is not named has to be hidden.

    A row nothing was ever written to has no element and is read as the
    sheet's default shows it -- visible unless ``zeroHeight`` hides the rows
    it does not list -- so ``over`` should name the span that actually holds
    the list.
    """
    span = excel_row_numbers(rule.params.get("over"))
    visible = set(excel_row_numbers(rule.params.get("rows")))
    if not span or not visible or not visible <= set(span):
        return False
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        rows = excel_row_elements(doc, sheet)
        if all(
            excel_row_hidden(rows.get(number), excel_unlisted_rows_hidden(doc, sheet)) != (number in visible)
            for number in span
        ):
            return True
    return False


def check_excel_fit_to_width(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how many pages wide a worksheet is configured to print."""
    expected = rule.params.get("expected_pages")
    if not isinstance(expected, int) or isinstance(expected, bool) or expected < 1:
        return False
    for sheet in excel_selected_sheet_names(doc, text_value(rule, "sheet")):
        root = doc.excel_sheet_root(sheet)
        if not fits_to_pages(root):
            continue
        setup = first_child(root, "pageSetup")
        raw = unqualified_attr(setup, "fitToWidth", None)
        actual = 1 if raw is None else xsd_unsigned_int_value(raw)
        if actual == expected:
            return True
    return False


# ---------------------------------------------------------------------------
# Remove Duplicates
# ---------------------------------------------------------------------------
#
# The command compares the rows of a selected block on the columns ticked in
# its dialog and deletes every row but the first of each group of equal ones,
# moving the rows below up within the block. What it leaves is a block whose
# rows are all different on those columns, with empty rows at its foot.


def data_region(
    doc: OpenXmlPackage,
    sheet: str,
    stated_range: str,
    header_row: int,
) -> tuple[int, int, int, int] | None:
    """The block a duplicate check reads, header row first, or None when there is none.

    A stated range is the block itself. Otherwise the block starts at
    ``header_row``: its columns are the unbroken run of non-empty cells that
    row starts with, and its rows go on down to the first row empty across
    those columns, which is the block Excel selects around a cell of the
    header.
    """
    if stated_range:
        return range_corners(stated_range)
    filled = {
        excel_cell_coordinates(address)
        for address in doc.excel_cell_index(sheet)
        if doc.excel_cell_raw_text(sheet, address).strip()
    }
    columns = sorted(column for column, row in filled if row == header_row)
    if not columns:
        return None
    last_column = columns[0]
    while (last_column + 1, header_row) in filled:
        last_column += 1
    last_row = header_row
    while any((column, last_row + 1) in filled for column in range(columns[0], last_column + 1)):
        last_row += 1
    return columns[0], header_row, last_column, last_row


def key_column_numbers(
    doc: OpenXmlPackage,
    sheet: str,
    region: tuple[int, int, int, int],
    stated: list[str],
) -> list[int] | None:
    """The columns a duplicate check compares, or None when one stated column is not in the block.

    A column is named by the text of its header, as the Remove Duplicates
    dialog lists it, or by its letter. Naming none compares every column.
    """
    first_column, header_row, last_column, _ = region
    if not stated:
        return list(range(first_column, last_column + 1))
    headers = {
        column: norm_key(doc.excel_cell_raw_text(sheet, excel_address_from_coordinates(column, header_row)))
        for column in range(first_column, last_column + 1)
    }
    numbers: list[int] = []
    for name in stated:
        by_header = [column for column, text in headers.items() if text and text == norm_key(name)]
        letters = excel_column_index(name) if re.fullmatch(r"[A-Za-z]{1,3}", name.strip()) else 0
        column = by_header[0] if by_header else letters
        if not first_column <= column <= last_column:
            return None
        numbers.append(column)
    return numbers


def duplicate_key(value: str) -> tuple[str, object]:
    """One cell's value as Remove Duplicates compares it: numbers as numbers, text without case."""
    number = finite_float_text(value)
    return ("n", number) if number is not None else ("s", value.casefold())


def check_excel_rows_unique(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a block holds what Remove Duplicates leaves of the seed's block.

    The block is found on the seed, the file the submission started from:
    ``data_range`` or the one around ``header_row`` (see :func:`data_region`),
    with ``key_columns`` resolved against the seed's header
    (:func:`key_column_numbers`). What the command leaves is the seed's data
    rows -- every row under the header not empty across the block -- keeping
    only the first of each group equal on the key columns, text compared
    without case, in their order (:func:`rows_left_by_remove_duplicates`).

    The submission's block has to show the seed's header and, straight below
    it, exactly those rows over every column of the block. Down to the foot of
    the seed's block the rows that follow are either empty, as the command
    leaves them, or the rows that stood below the removed ones, when whole
    worksheet rows were deleted instead. Values are compared with
    :func:`excel_stored_values_equal`. Deleting rows that were not duplicates,
    overwriting a duplicate's key, cutting the block short with an empty row
    or replacing the rows with others all leave a different list. Without the
    seed nothing tells which rows were the duplicates, so the rule fails.

    The submission is read with its formulas computed, the seed as it was
    given, so a seed column holding a formula has no value the row carries
    with it (:func:`seed_known_columns`): ``=ROW()-1`` renumbers the rows
    left. Such a column is computed rather than part of the record, so it is
    left out of the comparison and, when no key column is stated, of the
    keys. A stated key column holding formulas is read as the seed showed
    it, as the command compares it, which a formula saved without its result
    (:func:`seed_valued_columns`) does not allow: such a key, or a block with
    no column left to compare, cannot be judged and fails.
    """
    seed = context.seed_document() if context is not None else None
    sheet_value = text_value(rule, "sheet")
    header_row = rule.integer("header_row", minimum=1) if "header_row" in rule.params else 1
    names = excel_selected_sheet_names(doc, sheet_value)
    seed_names = excel_selected_sheet_names(seed, sheet_value) if seed is not None else []
    if seed is None or header_row is None or not names or not seed_names:
        return False
    sheet, seed_sheet = names[0], seed_names[0]
    region = data_region(seed, seed_sheet, text_value(rule, "data_range"), header_row)
    if region is None:
        return False
    first_column, first_row, last_column, last_row = region
    if (last_column - first_column + 1) * (last_row - first_row + 1) > 200000:
        return False
    stated_keys = excel_alternatives(rule.params.get("key_columns"))
    keys = key_column_numbers(seed, seed_sheet, region, stated_keys)
    if keys is None:
        return False
    block = list(range(first_column, last_column + 1))
    block_rows = range(first_row, last_row + 1)
    known = {
        column - first_column
        for column in seed_known_columns(seed, seed_sheet, block_rows, block)
    }
    valued = set(seed_valued_columns(seed, seed_sheet, block_rows, block))
    if not stated_keys:
        keys = [column for column in keys if column - first_column in known]
    if not known or not keys or any(column not in valued for column in keys):
        return False

    def values(package: OpenXmlPackage, name: str, row: int) -> list[str]:
        return [
            package.excel_cell_raw_text(name, excel_address_from_coordinates(column, row))
            for column in block
        ]

    def same(actual: list[str], expected: list[str]) -> bool:
        return all(
            excel_stored_values_equal(a, b)
            for index, (a, b) in enumerate(zip(actual, expected, strict=True))
            if index in known
        )

    kept = rows_left_by_remove_duplicates(
        [values(seed, seed_sheet, row) for row in range(first_row + 1, last_row + 1)],
        [column - first_column for column in keys],
    )
    if not kept or not same(values(doc, sheet, first_row), values(seed, seed_sheet, first_row)):
        return False
    if not all(same(values(doc, sheet, first_row + 1 + index), row) for index, row in enumerate(kept)):
        return False
    rest = range(first_row + 1 + len(kept), last_row + 1)
    removed = last_row - first_row - len(kept)
    return all(not any(value.strip() for value in values(doc, sheet, row)) for row in rest) or all(
        same(values(doc, sheet, row), values(seed, seed_sheet, row + removed)) for row in rest
    )


def rows_left_by_remove_duplicates(rows: list[list[str]], keys: list[int]) -> list[list[str]]:
    """The rows Remove Duplicates leaves of a block's data rows, in their order.

    A row empty across the block is not data. Of every group of rows equal on
    the ``keys`` (indexes into a row), compared as :func:`duplicate_key` reads
    a value, only the first is kept.
    """
    seen: set[tuple[tuple[str, object], ...]] = set()
    kept: list[list[str]] = []
    for row in rows:
        if not any(value.strip() for value in row):
            continue
        key = tuple(duplicate_key(row[index]) for index in keys)
        if key not in seen:
            seen.add(key)
            kept.append(row)
    return kept


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_header_footer", check_excel_header_footer),
    RuleSpec("excel_sheet_name", check_excel_sheet_name),
    RuleSpec("excel_sheet_position", check_excel_sheet_position),
    RuleSpec("excel_sheet_index", check_excel_sheet_index),
    RuleSpec("excel_sheet_relative_position", check_excel_sheet_relative_position),
    RuleSpec("excel_worksheet_page_orientation", check_excel_sheet_orientation),
    RuleSpec("excel_print_title_rows", check_excel_print_title_rows),
    RuleSpec("excel_gridlines", check_excel_gridlines),
    RuleSpec(
        "excel_sheet_default_dimension",
        check_excel_sheet_default_dimension,
    ),
    RuleSpec("excel_sheet_view_option", check_excel_sheet_view_option),
    RuleSpec("excel_sheet_tab_selected", check_excel_sheet_tab_selected),
    RuleSpec("excel_auto_filter_special", check_excel_auto_filter_special, recalculated=True),
    RuleSpec("excel_sheet_view_kind", check_excel_sheet_view_kind),
    RuleSpec("excel_sheet_zoom_scale", check_excel_sheet_zoom_scale),
    RuleSpec("excel_print_area", check_excel_print_area),
    RuleSpec("excel_print_title_columns", check_excel_print_title_columns),
    RuleSpec("excel_defined_name", check_excel_defined_name),
    RuleSpec("excel_frozen_pane", check_excel_frozen_pane),
    RuleSpec("excel_sheet_state", check_excel_sheet_state),
    RuleSpec(
        "excel_worksheet_print_horizontal_centered",
        check_excel_print_horizontal_centered,
    ),
    RuleSpec("excel_paper_size", check_excel_sheet_paper_size),
    RuleSpec(
        "excel_sheet_sort_condition",
        check_excel_sheet_sort_condition,
        adapter=RuleAdapter.RULE_CONTEXT,
        recalculated=True,
    ),
    RuleSpec("excel_page_break", check_excel_page_break),
    RuleSpec(
        "excel_page_setup_fit_to_height_absent",
        check_excel_page_setup_fit_to_height_absent,
    ),
    RuleSpec("excel_page_setup_scale", check_excel_page_setup_scale),
    RuleSpec(
        "excel_sheet_header_footer_margin",
        check_excel_sheet_header_footer_margin,
    ),
    RuleSpec("excel_page_margin", check_excel_page_margin),
    RuleSpec("excel_print_option", check_excel_print_option),
    RuleSpec("excel_auto_filter_column", check_excel_auto_filter_column, recalculated=True),
    RuleSpec("excel_outline_level", check_excel_outline_level),
    RuleSpec("excel_subtotal_function", check_excel_subtotal_function),
    RuleSpec(
        "excel_subtotal_summary_position",
        check_excel_subtotal_summary_position,
    ),
    RuleSpec("excel_outline_group", check_excel_outline_group),
    RuleSpec("excel_outline_collapsed", check_excel_outline_collapsed),
    RuleSpec("excel_auto_filter_range", check_excel_auto_filter_range),
    RuleSpec("excel_auto_filter_custom", check_excel_auto_filter_custom, recalculated=True),
    RuleSpec("excel_filter_visible_rows", check_excel_filter_visible_rows),
    RuleSpec("excel_fit_to_width", check_excel_fit_to_width),
    RuleSpec(
        "excel_rows_unique",
        check_excel_rows_unique,
        adapter=RuleAdapter.RULE_CONTEXT,
        recalculated=True,
    ),
]
