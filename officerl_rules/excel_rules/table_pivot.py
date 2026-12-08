#!/usr/bin/env python3
"""Excel table, pivot-table, data-model, and slicer rules.

A table, a pivot table or a slicer is judged by what the worksheet shows,
not only by the definition part describing it. Excel and LibreOffice draw a
table's headers and totals from the worksheet cells, a pivot table from the
cells its last refresh wrote and the cache that refresh filled, and a slicer's
buttons from the cache items it indexes, so a definition edited without the
cells or the cache agreeing is not a table, pivot or slicer that looks that
way.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    EXCEL_MAX_COLUMN,
    EXCEL_MAX_ROW,
    OpenXmlPackage,
    child_elements,
    descendants,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    TEXT_COLLATIONS,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    compare_text,
    norm_key,
)
from .excel_dom import (
    excel_formula_calls,
    comparison_if_allowed,
    excel_address_from_coordinates,
    excel_cell_coordinates,
    excel_cell_kept,
    excel_column_index,
    excel_direct_relationship_paths,
    excel_expand_refs,
    excel_ref_key,
    excel_reference_body,
    excel_reference_sheet,
    excel_row_elements,
    excel_row_hidden,
    excel_unlisted_rows_hidden,
    excel_selected_sheet_names,
    excel_selected_sheet_path,
    excel_stored_values_equal,
    excel_subtotal_aggregate,
    excel_table_paths,
    excel_values_match,
    text_matches,
    text_value,
    texts,
)
from ..rules_common import written_by_libreoffice


# ---------------------------------------------------------------------------
# Reading tables and pivots
# ---------------------------------------------------------------------------


def range_corners(value: object) -> tuple[int, int, int, int] | None:
    """The first column, first row, last column and last row of one A1 range."""
    first, _, last = str(value or "").replace("$", "").strip().partition(":")
    start = excel_cell_coordinates(first)
    end = excel_cell_coordinates(last or first)
    if min(*start, *end) <= 0:
        return None
    return (
        min(start[0], end[0]),
        min(start[1], end[1]),
        max(start[0], end[0]),
        max(start[1], end[1]),
    )


def range_area(value: object) -> tuple[int, int, int, int] | None:
    """The first column, first row, last column and last row of one A1 range, as :func:`range_corners`
    reads it, or of whole columns (``A:C``) or whole rows (``2:5``), which span the grid's every row or
    column: ``A:C`` is the area ``A1:C1048576``."""
    text = str(value or "").replace("$", "").strip().lstrip("=").strip()
    first, colon, last = text.partition(":")
    if colon and re.fullmatch(r"[A-Za-z]{1,3}", first) and re.fullmatch(r"[A-Za-z]{1,3}", last):
        columns = sorted((excel_column_index(first), excel_column_index(last)))
        return (columns[0], 1, columns[1], EXCEL_MAX_ROW)
    if colon and first.isdigit() and last.isdigit():
        rows = sorted((int(first), int(last)))
        return (1, rows[0], EXCEL_MAX_COLUMN, rows[1])
    return range_corners(text)


def row_texts(
    doc: OpenXmlPackage,
    sheet: str,
    row: int,
    first_column: int,
    last_column: int,
) -> list[str]:
    """The text the cells of one row show between two columns, stripped."""
    return [
        doc.excel_cell_raw_text(sheet, excel_address_from_coordinates(column, row)).strip()
        for column in range(first_column, last_column + 1)
    ]


def is_true(value: object, default: bool = False) -> bool:
    """One stated xsd:boolean, the schema default when it is absent or unreadable."""
    try:
        return xsd_boolean_value(str(value)) if value is not None else default
    except KeyError:
        return default


def sheet_range_matches(expected: str, sheet: str, ref: str) -> bool:
    """Whether a stated range, with or without a sheet in front, is one range of one worksheet.

    A range stated with its sheet -- ``Source!A1:F31``, quoted or anchored
    or not -- names that worksheet too; one stated without leaves the sheet
    to the rule's own selector. The two are compared as the areas they
    cover (:func:`range_area`), so ``A:C`` and ``A1:C1048576`` are one range.
    """
    area = range_area(excel_reference_body(expected))
    wanted_sheet = excel_reference_sheet(expected)
    return (
        area is not None
        and area == range_area(ref)
        and (not wanted_sheet or excel_ref_key(wanted_sheet) == excel_ref_key(sheet))
    )


def pivot_on_grid(doc: OpenXmlPackage, path: str) -> bool:
    """Whether a pivot table's location is a range of the worksheet grid.

    The location is where the table's cells are, so a table whose location
    does not read as a range, or reaches past column XFD or row 1048576, has
    no cells to show; LibreOffice drops such a table.
    """
    corners = range_corners(unqualified_attr(first_child(doc.xml(path), "location"), "ref", ""))
    return corners is not None and corners[2] <= EXCEL_MAX_COLUMN and corners[3] <= EXCEL_MAX_ROW


def sheet_pivots(doc: OpenXmlPackage, sheet: str = "") -> list[tuple[str, str]]:
    """The pivot tables the selected worksheets show, as (sheet name, part path).

    A pivot table exists only as a worksheet relates to it, so an unscoped
    selector gathers each worksheet's rather than listing
    ``xl/pivotTables/``, where a part nothing relates to may remain. A table
    off the grid (see :func:`pivot_on_grid`) shows nothing and is left out.
    """
    return [
        (name, path)
        for name in excel_selected_sheet_names(doc, sheet)
        if (owner := doc.excel_sheet_path(name)) is not None
        for path in excel_direct_relationship_paths(doc, owner, "pivotTable")
        if pivot_on_grid(doc, path)
    ]


def pivot_paths(doc: OpenXmlPackage, sheet: str = "") -> list[str]:
    """Return the pivot-table parts one worksheet shows, or all when unscoped."""
    if not sheet:
        return sorted({path for _name, path in sheet_pivots(doc)})
    sheet_path = excel_selected_sheet_path(doc, sheet)
    return [
        path
        for path in (
            excel_direct_relationship_paths(doc, sheet_path, "pivotTable")
            if sheet_path is not None
            else []
        )
        if pivot_on_grid(doc, path)
    ]


def pivot_cache_path(doc: OpenXmlPackage, pivot_path: str) -> str | None:
    """Return the cache-definition part directly related to a pivot table."""
    paths = excel_direct_relationship_paths(doc, pivot_path, "pivotCacheDefinition")
    return paths[0] if paths else None


def pivot_cache_field_names(doc: OpenXmlPackage, pivot_path: str) -> list[str]:
    """Return cache-field names in their indexed order."""
    path = pivot_cache_path(doc, pivot_path)
    return [
        unqualified_attr(field, "name", "")
        for field in descendants(doc.xml(path), "cacheField")
    ] if path else []


PIVOT_CONTAINERS = {
    "row": ("rowFields", "field", "x"),
    "column": ("colFields", "field", "x"),
    "page": ("pageFields", "pageField", "fld"),
    "data": ("dataFields", "dataField", "fld"),
}
"""Where each pivot container lists its fields, and the attribute indexing them."""

PIVOT_AXES = {"row": "axisRow", "column": "axisCol", "page": "axisPage"}
"""The ``pivotField@axis`` value that places a field in each axis container."""


def pivot_fields(root: ET.Element | None) -> list[ET.Element]:
    """The pivot table's own field entries, one per cache field, in index order."""
    return child_elements(first_child(root, "pivotFields"), "pivotField")


def pivot_field_placed(fields: list[ET.Element], index: int, container: str) -> bool:
    """Whether a pivot table's own field entry puts one field in an axis container.

    A field sits in an axis because its ``pivotField`` says ``axis`` and the
    axis lists it; Excel draws the table from both and repairs a file where
    they disagree, so a container listing a field its entry does not place
    there is not showing it. A value field is every one ``dataFields`` lists
    (:func:`pivot_data_fields`), whether or not its entry marks it
    ``dataField``.
    """
    if not 0 <= index < len(fields):
        return False
    return unqualified_attr(fields[index], "axis", "") == PIVOT_AXES[container]


def pivot_axis_fields(root: ET.Element | None, containers: tuple[str, ...]) -> set[int]:
    """The fields a pivot table shows on some axes, as cache-field indices.

    A field is on an axis when the axis lists it and its own field entry
    places it there (see :func:`pivot_field_placed`).
    """
    fields = pivot_fields(root)
    shown: set[int] = set()
    for container in containers:
        listing, child_name, index_name = PIVOT_CONTAINERS[container]
        for entry in child_elements(first_child(root, listing), child_name):
            index = xsd_int_value(unqualified_attr(entry, index_name, ""))
            if index is not None and pivot_field_placed(fields, index, container):
                shown.add(index)
    return shown


def pivot_container_fields(root: ET.Element | None, container: str) -> list[int]:
    """The fields one pivot axis -- rows, columns or pages -- shows, as cache-field indices.

    A field the axis lists but the pivot's own field entry does not place
    there contributes nothing (:func:`pivot_field_placed`). The value fields
    are read otherwise (:func:`pivot_data_fields`).
    """
    if container == "page":
        return sorted(pivot_axis_fields(root, ("page",)))
    return pivot_axis_order(root, container)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


def sheet_tables(doc: OpenXmlPackage, rule: RuleDefinition) -> list[tuple[str, ET.Element]]:
    """The tables the selected worksheets carry, with the worksheet each is on."""
    return [
        (name, table)
        for name in excel_selected_sheet_names(doc, text_value(rule, "sheet"))
        if (owner := doc.excel_sheet_path(name)) is not None
        for path in excel_direct_relationship_paths(doc, owner, "table")
        if (table := doc.xml(path)) is not None
    ]


def selected_tables(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element]:
    """Return parsed tables selected by a rule's optional worksheet."""
    return [
        table
        for path in excel_table_paths(doc, text_value(rule, "sheet"))
        if (table := doc.xml(path)) is not None
    ]


def check_excel_table_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether a worksheet has a directly related table.

    ``expected_present`` false asks for Convert to Range, which drops the
    table and leaves its cells as they were: the worksheet relates to no
    table any more, and every cell of each table the seed's worksheet carried
    still holds what it held there (see :func:`table_data_kept`). Deleting the
    table's rows drops it as well, so without the data kept that is not a
    conversion; and without the seed there is nothing to hold the data
    against, so the negation fails.
    """
    sheet = text_value(rule, "sheet")
    expected = rule.boolean("expected_present", default=True)
    if expected is None:
        return False
    if expected:
        return bool(excel_table_paths(doc, sheet))
    seed = context.seed_document() if context is not None else None
    if seed is None or excel_selected_sheet_path(doc, sheet) is None or excel_table_paths(doc, sheet):
        return False
    seed_tables = [
        table for path in excel_table_paths(seed, sheet) if (table := seed.xml(path)) is not None
    ]
    return bool(seed_tables) and all(
        table_data_kept(seed, doc, sheet, unqualified_attr(table, "ref", ""))
        for table in seed_tables
    )


def table_data_kept(seed: OpenXmlPackage, doc: OpenXmlPackage, sheet: str, ref: str) -> bool:
    """Whether every cell of a range the seed's table covered holds what it held in the seed.

    Headers and totals are compared too. A value is compared as a value
    (:func:`excel_cell_kept`), since a writer reprints a stored number in its
    own digits and the recalculated copy recomputes a formula column; a range
    too large to compare cell by cell answers nothing.
    """
    corners = range_corners(ref)
    seed_names = excel_selected_sheet_names(seed, sheet)
    names = excel_selected_sheet_names(doc, sheet)
    if corners is None or not seed_names or not names:
        return False
    first_column, first_row, last_column, last_row = corners
    if (last_column - first_column + 1) * (last_row - first_row + 1) > 10000:
        return False
    return all(
        excel_cell_kept(seed, doc, names[0], excel_address_from_coordinates(column, row), seed_names[0])
        for row in range(first_row, last_row + 1)
        for column in range(first_column, last_column + 1)
    )


def table_display_name(table: ET.Element) -> str:
    """The name a table goes by, case folded.

    ``displayName`` is the name Excel's Table Name box shows and edits and
    the one structured references and formulas use, and LibreOffice writes
    its database range's name there. ``name`` is an internal label nothing
    shows (LibreOffice overwrites it with the display name on save), so a
    table renamed there alone still goes by its old name.
    """
    return unqualified_attr(table, "displayName", "").casefold()


def check_excel_table_name(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a table's exact name, as :func:`table_display_name` reads it."""
    expected = text_value(rule, "expected_name")
    return bool(expected) and any(
        expected.casefold() == table_display_name(table)
        for table in selected_tables(doc, rule)
    )


def check_excel_table_range(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check an exact table reference range and optional table identity.

    A range stated with its sheet names the worksheet the table is on as
    well (:func:`sheet_range_matches`), and a table is named as
    :func:`table_display_name` reads it.
    """
    expected = text_value(rule, "expected_range")
    table_name = text_value(rule, "table_name")
    return bool(excel_ref_key(expected)) and any(
        sheet_range_matches(expected, sheet, unqualified_attr(table, "ref", ""))
        and (
            not table_name
            or table_name.casefold() == table_display_name(table)
        )
        for sheet, table in sheet_tables(doc, rule)
    )


def check_excel_table_autofilter(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether selected table definitions contain autoFilter."""
    expected = rule.params.get("expected_enabled")
    tables = selected_tables(doc, rule)
    return type(expected) is bool and bool(tables) and all(
        (first_child(table, "autoFilter") is not None) == expected
        for table in tables
    )


def style_draws(doc: OpenXmlPackage, name: str, element: str, builtin: re.Pattern[str]) -> bool:
    """Whether a table or pivot style of this name formats one of its style elements."""
    if not name:
        return False
    if builtin.fullmatch(name):
        return True
    styles = first_child(doc.xml("xl/styles.xml"), "tableStyles")
    return any(
        unqualified_attr(style, "name", "") == name
        and any(
            unqualified_attr(entry, "type", "") == element
            for entry in child_elements(style, "tableStyleElement")
        )
        for style in child_elements(styles, "tableStyle")
    )


def check_excel_table_headers(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a table's column headers in order, as the worksheet shows them.

    The header row is ordinary worksheet cells, which is what the grid shows
    and what renaming a header in Excel, LibreOffice or openpyxl edits;
    ``tableColumn@name`` is the table's own record of them. The cells are
    read, so renaming only the record leaves the headers the reader sees
    unchanged. A table showing no header row (``headerRowCount="0"``) has no
    header cells, and its column names are read off the record.
    """
    stated = rule.params.get("expected_headers")
    if not isinstance(stated, list):
        return False
    expected = [str(value).strip() for value in stated]
    if not expected:
        return False
    return any(
        table_header_texts(doc, sheet, table) == expected
        for sheet, table in sheet_tables(doc, rule)
    )


def table_header_texts(doc: OpenXmlPackage, sheet: str, table: ET.Element) -> list[str]:
    """The headers one table's columns show, in column order."""
    corners = range_corners(unqualified_attr(table, "ref", ""))
    if corners is None:
        return []
    if xsd_unsigned_int_value(unqualified_attr(table, "headerRowCount", "1")) == 0:
        return [
            unqualified_attr(column, "name", "").strip()
            for column in child_elements(first_child(table, "tableColumns"), "tableColumn")
        ]
    return row_texts(doc, sheet, corners[1], corners[0], corners[2])


# ---------------------------------------------------------------------------
# Pivot fields and output
# ---------------------------------------------------------------------------


def check_excel_pivot_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a worksheet has a directly related pivot table."""
    return bool(pivot_paths(doc, text_value(rule, "sheet")))


def check_excel_pivot_field(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a named field in one semantic pivot container.

    A field on an axis has to be placed there by the pivot's own field entry
    as well as listed by the container, which is what makes Excel draw it
    there. A value field is every one ``dataFields`` lists, as
    :func:`check_excel_pivot_data_fields` reads them, whether or not its
    ``pivotField`` marks it ``dataField``: LibreOffice shows it all the same
    and writes the mark when it saves. It is named as
    :func:`data_field_answers` reads the name, by its caption or its source
    field, so a caption naming a source field or a function has to be what
    the field summarises and computes.

    The definition is what LibreOffice lays the table out from, while Excel
    shows the cells the last refresh stored, so the stored output has to
    show the field where the definition puts it too
    (:func:`pivot_output_shows_axis_field`,
    :func:`pivot_output_shows_data_fields`): a definition edited without the
    table being refreshed shows the field in one application only.
    """
    expected = text_value(rule, "expected_name")
    container = text_value(rule, "container")
    if not expected or container not in PIVOT_CONTAINERS:
        return False
    if container == "data":
        return any(
            data_field_answers(field, pivot_cache_field_names(doc, path), expected, exactly=True)
            and pivot_output_shows_data_fields(doc, sheet, path, [field])
            for sheet, path in sheet_pivots(doc, text_value(rule, "sheet"))
            for field in pivot_data_fields(doc, path)
        )
    return any(
        0 <= index < len(cache_fields)
        and text_matches(cache_fields[index], expected, exactly=True)
        and pivot_output_shows_axis_field(doc, sheet, path, index, container)
        for sheet, path in sheet_pivots(doc, text_value(rule, "sheet"))
        for cache_fields in [pivot_cache_field_names(doc, path)]
        for index in pivot_container_fields(doc.xml(path), container)
    )


def area_texts(doc: OpenXmlPackage, sheet: str, area: tuple[int, int, int, int]) -> list[str]:
    """The texts the non-empty cells of one area show, row by row, stripped.

    The area is (first column, first row, last column, last row). The
    worksheet's written cells are read rather than every address of the
    area, so a pivot table's output of any size is read whole.
    """
    first_column, first_row, last_column, last_row = area
    if first_column > last_column or first_row > last_row:
        return []
    found = []
    for address in doc.excel_cell_index(sheet):
        column, row = excel_cell_coordinates(address)
        if first_column <= column <= last_column and first_row <= row <= last_row:
            text = doc.excel_cell_raw_text(sheet, address).strip()
            if text:
                found.append((row, column, text))
    return [text for _row, _column, text in sorted(found)]


def pivot_location_corners(doc: OpenXmlPackage, path: str) -> tuple[int, int, int, int] | None:
    """The first column, first row, last column and last row of a pivot table's location."""
    return range_corners(unqualified_attr(first_child(doc.xml(path), "location"), "ref", ""))


def pivot_output_texts(doc: OpenXmlPackage, sheet: str, path: str) -> list[str]:
    """The texts one pivot table's stored output shows, row by row, stripped: the non-empty cells of its location."""
    corners = pivot_location_corners(doc, path)
    return area_texts(doc, sheet, corners) if corners is not None else []


def pivot_axis_label_texts(doc: OpenXmlPackage, sheet: str, path: str, container: str) -> list[str] | None:
    """The texts of the stored output cells where a pivot table labels the items of its row or column axis.

    The location records where the last refresh wrote the table and,
    counted from its top-left cell, the first row (``firstDataRow``) and
    the first column (``firstDataCol``) of the values. The row axis labels
    its items in the columns left of the values -- one column in compact
    form, one per field in outline and tabular form, and the value-field
    captions beside them when the values sit on the rows -- with only the
    table's captions above them; the column axis labels its items in the
    rows above the values, over the value columns. None when the location
    does not say where its values start.

    A page field's filter sits above the location, outside both. A
    location written to start at the filter -- its first cell showing a
    page field's name -- has the table begin below the filter's rows and
    the blank row after them, and the values are counted from there.
    """
    root = doc.xml(path)
    location = first_child(root, "location")
    corners = pivot_location_corners(doc, path)
    data_row = xsd_unsigned_int_value(unqualified_attr(location, "firstDataRow", ""))
    data_column = xsd_unsigned_int_value(unqualified_attr(location, "firstDataCol", ""))
    if corners is None or data_row is None or data_column is None:
        return None
    first_column, first_row, last_column, last_row = corners
    if container == "row":
        return area_texts(doc, sheet, (first_column, first_row, first_column + data_column - 1, last_row))
    page_names = {
        norm_key(name)
        for index in pivot_axis_fields(root, ("page",))
        for name in pivot_field_names(doc, path, index)
        if norm_key(name)
    }
    top = first_row
    while top < last_row and norm_key(
        doc.excel_cell_raw_text(sheet, excel_address_from_coordinates(first_column, top))
    ) in page_names:
        top += 1
    while top > first_row and top < last_row and not any(row_texts(doc, sheet, top, first_column, last_column)):
        top += 1
    return area_texts(doc, sheet, (first_column + data_column, top, last_column, top + data_row - 1))


def pivot_output_shows_data_fields(
    doc: OpenXmlPackage,
    sheet: str,
    path: str,
    fields: list[ET.Element],
) -> bool:
    """Whether a pivot table's stored output shows value fields, in the order given.

    Excel shows the output cells the last refresh stored, LibreOffice lays
    the table out anew from its definition, and both caption every value
    field in it: above its column, or beside its rows when the values sit on
    the row axis. So each field's caption (``dataField@name``; a field
    stating none shows a default naming its source field) has to be the
    text of an output cell, the fields' first such cells following one
    another as the fields do. A definition edited without a refresh -- a
    field added, renamed or moved -- leaves the stored cells showing the old
    captions, which only LibreOffice replaces, unless the cache refreshes
    whenever the workbook opens (:func:`pivot_refreshes_on_load`), when
    Excel lays the table out anew too.
    """
    if pivot_refreshes_on_load(doc, path):
        return True
    cells = [norm_key(text) for text in pivot_output_texts(doc, sheet, path)]
    cache_names = pivot_cache_field_names(doc, path)
    found: list[int] = []
    for field in fields:
        caption = norm_key(unqualified_attr(field, "name", ""))
        index = xsd_int_value(unqualified_attr(field, "fld", ""))
        source = norm_key(cache_names[index]) if index is not None and 0 <= index < len(cache_names) else ""
        position = next(
            (
                place
                for place, cell in enumerate(cells)
                if (cell == caption if caption else bool(source) and source in cell)
            ),
            None,
        )
        if position is None:
            return False
        found.append(position)
    return found == sorted(found)


def pivot_output_shows_axis_field(
    doc: OpenXmlPackage,
    sheet: str,
    path: str,
    index: int,
    container: str,
) -> bool:
    """Whether a pivot table's stored output shows one field on a row, column or page axis.

    Excel shows the cells the last refresh stored and LibreOffice the table
    laid out anew from its definition (see
    :func:`pivot_output_shows_data_fields`), so unless the cache refreshes on
    load the stored cells have to show the field as well, and on the axis
    the definition puts it on: a field moved between the rows and the columns
    without a refresh still shows its labels on the old axis in Excel. A row
    or column field shows its items as labels where its axis labels them
    (:func:`pivot_axis_label_texts`): every item it lays out
    (:func:`axis_field_labels`) has to be the label of one of those cells,
    or one of them when the table narrows its data elsewhere
    (:func:`pivot_narrowed_elsewhere`) or groups the field
    (:func:`pivot_field_grouped`), when some items may have none to show.
    A field with no item to look for -- dates, or no records -- is read off
    its definition. A page field shows its name, or the caption the table
    gives it, beside its selection in the filter area above the table
    (:func:`pivot_page_texts`).
    """
    if pivot_refreshes_on_load(doc, path):
        return True
    if container == "page":
        return any(
            text_matches(text, name, exactly=True)
            for name in pivot_field_names(doc, path, index)
            for text in pivot_page_texts(doc, sheet, path)
        )
    root = doc.xml(path)
    labels = axis_field_labels(doc, path, index)
    if not labels:
        return True
    cells = pivot_axis_label_texts(doc, sheet, path, container)
    if cells is None:
        return False
    texts_shown = {norm_key(cell) for cell in cells}
    numbers_shown = {number for cell in cells if (number := finite_float_text(cell)) is not None}

    def labelled(label: str) -> bool:
        number = finite_float_text(label.strip())
        return number in numbers_shown if number is not None else norm_key(label) in texts_shown

    shown = [label for label in labels if labelled(label)]
    if pivot_narrowed_elsewhere(root, index) or pivot_field_grouped(doc, path, index):
        return bool(shown)
    return len(shown) == len(labels)


def pivot_cache_field(doc: OpenXmlPackage, path: str, index: int) -> ET.Element | None:
    """The cache field one pivot field indexes, None when the cache has none there."""
    cache_path = pivot_cache_path(doc, path)
    cache_fields = child_elements(
        first_child(doc.xml(cache_path) if cache_path else None, "cacheFields"), "cacheField"
    )
    return cache_fields[index] if 0 <= index < len(cache_fields) else None


def pivot_field_grouped(doc: OpenXmlPackage, path: str, index: int) -> bool:
    """Whether a pivot field shows groups of its values -- months of dates, ranges of numbers, items
    put together -- rather than the values themselves.

    A grouped field's items are the cache field's ``fieldGroup/groupItems``.
    A date grouping lists every month, quarter or day of the calendar
    whether or not the data has one, and the records hold the values rather
    than the groups, so which groups have data to lay out is not read, and a
    refresh lays out only some of them.
    """
    return first_child(first_child(pivot_cache_field(doc, path, index), "fieldGroup"), "groupItems") is not None


def group_bound_positions(doc: OpenXmlPackage, path: str, index: int) -> set[int]:
    """The group items of a grouped range that stand for the values outside it, as positions in ``groupItems``.

    Grouping dates or numbers by a range (``rangePr``) lists, first and
    last, an item for the values before its start and one for those after its
    end -- "<1/3/2024" and ">4/15/2024" -- which neither application lays
    out while no value falls there, and the range is set to the data's own
    by default.
    """
    group = first_child(pivot_cache_field(doc, path, index), "fieldGroup")
    if first_child(group, "rangePr") is None:
        return set()
    values = child_elements(first_child(group, "groupItems"))
    texts = [unqualified_attr(value, "v", "") for value in values]
    return {
        position
        for position, text in enumerate(texts)
        if (position == 0 and text.startswith("<")) or (position == len(texts) - 1 and text.startswith(">"))
    }


def axis_field_labels(doc: OpenXmlPackage, path: str, index: int) -> list[str]:
    """The labels a row or column field's items show, for the items a refresh lays out.

    An item shows its caption or its cache value (:func:`pivot_item_labels`);
    a field listing no items of its own, as openpyxl leaves a field it
    places, is laid out from its cache field's items: its groups when it is
    grouped, else its shared items. Hidden items, items no cache record
    holds when the records say (:func:`pivot_items_with_records`), and the
    bounds of a grouped range (:func:`group_bound_positions`) are not laid
    out. Blank and date items are left out: an application writes a date
    label in a format of its own.
    """
    held = pivot_items_with_records(doc, path, index)
    items = pivot_item_labels(doc, path, index)
    listed = [
        (xsd_unsigned_int_value(unqualified_attr(item, "x", "")), label)
        for item, label in items
        if not is_true(unqualified_attr(item, "h", None))
    ]
    if not items:
        cache_field = pivot_cache_field(doc, path, index)
        group_items = first_child(first_child(cache_field, "fieldGroup"), "groupItems")
        listed = [
            (position, unqualified_attr(value, "v", ""))
            for position, value in enumerate(
                child_elements(group_items if group_items is not None else first_child(cache_field, "sharedItems"))
            )
            if local_name(value.tag) in ("s", "n")
        ]
    bounds = group_bound_positions(doc, path, index)
    return [
        label
        for position, label in listed
        if label
        and label != "(blank)"
        and not re.fullmatch(r"\d{4}-\d{2}-\d{2}T[0-9:.]+", label)
        and (held is None or position is None or position in held)
        and position not in bounds
    ]


def pivot_page_texts(doc: OpenXmlPackage, sheet: str, path: str) -> list[str]:
    """The texts of the filter area above a pivot table, where its page fields show.

    Excel and LibreOffice write each page field's name and selection in the
    rows just above the table's location, one row per field and, with
    several fields to a row (``colPageCount``), a pair of columns each, with
    a blank row or none before the table.
    """
    root = doc.xml(path)
    corners = range_corners(unqualified_attr(first_child(root, "location"), "ref", ""))
    if corners is None:
        return []
    first_column, first_row, last_column, _last_row = corners
    count = len(child_elements(first_child(root, "pageFields"), "pageField"))
    across = xsd_unsigned_int_value(unqualified_attr(first_child(root, "location"), "colPageCount", "1")) or 1
    return [
        doc.excel_cell_raw_text(sheet, excel_address_from_coordinates(column, row)).strip()
        for row in range(max(1, first_row - count - 1), first_row)
        for column in range(first_column, max(last_column, first_column + 3 * across) + 1)
    ]


# ---------------------------------------------------------------------------
# Pivot location and layout
# ---------------------------------------------------------------------------


def check_excel_pivot_location(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check where a pivot table sits on its worksheet.

    ``location@ref`` records where the last refresh wrote the table, and the
    table is those cells: Excel shows the cells, and does not move them
    because the record changed. The location has to be the stated range, of
    the size the pivot's own definition lays out (see
    :func:`pivot_layout_sizes`), and the pivot's output has to fill it. A
    range stated with its sheet names the pivot's worksheet as well
    (:func:`sheet_range_matches`).
    """
    expected = text_value(rule, "expected_range")
    return bool(excel_ref_key(expected)) and any(
        sheet_range_matches(
            expected,
            sheet,
            ref := unqualified_attr(first_child(doc.xml(path), "location"), "ref", ""),
        )
        and (corners := range_corners(ref)) is not None
        and (corners[3] - corners[1] + 1, corners[2] - corners[0] + 1)
        in pivot_layout_sizes(doc.xml(path))
        and pivot_output_fills(doc, sheet, ref, pivot_blank_lines(doc.xml(path)))
        for sheet, path in sheet_pivots(doc, text_value(rule, "sheet"))
    )


DATA_LEVEL = -2
"""The field index a row or column axis lists to place the value fields on it."""


def pivot_layout_sizes(root: ET.Element | None) -> set[tuple[int, int]]:
    """The (rows, columns) sizes a pivot table's definition lays its output out in.

    The body has a row for each ``rowItems`` entry and a column for each
    ``colItems`` entry, grand totals included, and at least one of each.
    Above it is one header row, plus one for each column-axis level when the
    column axis holds a field; when the value fields are its only level,
    Excel keeps to the one header row and LibreOffice adds a row for them,
    and both are accepted. Left of the body are the row labels: one column
    for a field and each field after it, except that a field following one
    in compact form (``compact`` and ``outline``, both on by default) shares
    its column. A table with no row field may start its values in its first
    column or after an empty label column, and either is accepted. The
    value-field level counts only when the table has more than one value
    field, and it shares a column like a compact field.
    """
    data_count = len(child_elements(first_child(root, "dataFields"), "dataField"))
    fields = pivot_fields(root)

    def levels(container: str) -> list[int]:
        return [
            index
            for entry in child_elements(first_child(root, container), "field")
            if (index := xsd_int_value(unqualified_attr(entry, "x", ""))) is not None
            and (index != DATA_LEVEL or data_count > 1)
        ]

    def compact(index: int) -> bool:
        if not 0 <= index < len(fields):
            return True
        field = fields[index]
        return is_true(unqualified_attr(field, "compact", None), True) and is_true(
            unqualified_attr(field, "outline", None), True
        )

    column_levels = levels("colFields")
    row_levels = levels("rowFields")
    if not column_levels:
        headers = {1}
    elif column_levels == [DATA_LEVEL]:
        headers = {1, 2}
    else:
        headers = {1 + len(column_levels)}
    if not row_levels:
        labels = {0, 1}
    else:
        labels = {
            1 + sum(not compact(before) for before in row_levels[:-1])
        }
    body_rows = max(1, len(child_elements(first_child(root, "rowItems"), "i")))
    body_columns = max(1, len(child_elements(first_child(root, "colItems"), "i")))
    return {
        (header + body_rows, label + body_columns)
        for header in headers
        for label in labels
    }


def pivot_blank_lines(root: ET.Element | None) -> int:
    """How many empty rows a pivot table's layout puts between its row items.

    "Insert blank line after each item" adds one line to ``rowItems`` per
    item: Excel writes it ``<i t="blank">``, LibreOffice as a line repeating
    the outer items and naming no item of its own (``<i r="1"/>``, no
    ``x``). Such a row of the output is empty. The lone ``<i/>`` of a table
    without row fields repeats nothing and is its values' row.
    """
    return sum(
        unqualified_attr(item, "t", "data") == "blank"
        or (
            unqualified_attr(item, "t", "data") == "data"
            and unqualified_attr(item, "r", None) is not None
            and first_child(item, "x") is None
        )
        for item in child_elements(first_child(root, "rowItems"), "i")
    )


def pivot_output_fills(doc: OpenXmlPackage, sheet: str, ref: str, blank_lines: int = 0) -> bool:
    """Whether a pivot table's written cells fill one range.

    Every row and every column of a pivot's output carries a label, a header
    or a value, so a range with an empty row or column along it is not where
    the output sits -- except for the ``blank_lines`` empty rows the layout
    inserts between items (:func:`pivot_blank_lines`), which never come
    first or last.
    """
    corners = range_corners(ref)
    if corners is None:
        return False
    first_column, first_row, last_column, last_row = corners
    filled = [
        (column, row)
        for address in doc.excel_cell_index(sheet)
        for column, row in (excel_cell_coordinates(address),)
        if first_column <= column <= last_column
        and first_row <= row <= last_row
        and doc.excel_cell_raw_text(sheet, address).strip()
    ]
    filled_rows = {row for _column, row in filled}
    filled_columns = {column for column, _row in filled}
    return (
        first_row in filled_rows
        and last_row in filled_rows
        and (last_row - first_row + 1) - len(filled_rows) <= blank_lines
        and len(filled_columns) == last_column - first_column + 1
    )


PIVOT_BOOLEAN_OPTIONS = {
    "show_drill": ("root", "showDrill", True),
    "merge_items": ("root", "mergeItem", False),
    "show_headers": ("root", "showHeaders", True),
    "row_grand_totals": ("root", "rowGrandTotals", True),
    "column_grand_totals": ("root", "colGrandTotals", True),
    "show_row_stripes": ("style", "showRowStripes", False),
    "show_column_stripes": ("style", "showColStripes", False),
}
"""Each option: which element states it, its attribute, and the schema
default an omitted attribute means. Excel leaves out an option that is at
its default, so a pivot showing grand totals usually says nothing about
them."""

LIBREOFFICE_UNWRITTEN_PIVOT_OPTIONS = frozenset(
    {"merge_items", "show_headers", "row_grand_totals", "column_grand_totals"}
)
"""The options whose attribute LibreOffice never writes. A workbook it last
saved leaves each one out whatever the table was set to, so there an omitted
attribute states nothing rather than its schema default."""

PIVOT_GRAND_TOTAL_LAYOUT = {
    "row_grand_totals": ("column", "colItems"),
    "column_grand_totals": ("row", "rowItems"),
}
"""The grand-total options, each with the axis its total is laid out along
and the item list the table's layout lists that axis's lines in. A grand
total shown is the list's ``<i t="grand">`` line, and only an axis holding a
field has one.

The grand totals for rows (``rowGrandTotals``, Excel's "Show grand totals
for rows") total each row, so they are the Grand Total column at the right:
the last line of the column axis. The grand totals for columns
(``colGrandTotals``) total each column, so they are the Grand Total row at
the bottom: the last line of the row axis. This is Excel's reading of the
attributes. LibreOffice reads them the other way round -- it lays out a
bottom row for ``rowGrandTotals`` -- and writes neither, so a grand-total
option is not one a task built in LibreOffice can ask for."""

PIVOT_STRIPE_ELEMENTS = {
    "show_row_stripes": "firstRowStripe",
    "show_column_stripes": "firstColumnStripe",
}
"""The stripe options, and the style element a pivot style draws each with."""

BUILTIN_PIVOT_STYLE = re.compile(r"PivotStyle(?:Light|Medium|Dark)(?:[1-9]|1[0-9]|2[0-8])")
"""The names of the pivot styles Excel ships, every one of which draws row
and column stripes of its own."""


def pivot_draws_stripes(doc: OpenXmlPackage, root: ET.Element, option: str) -> bool:
    """Whether a pivot table is drawn in a style that draws the stripes one option switches on."""
    return style_draws(
        doc,
        unqualified_attr(first_child(root, "pivotTableStyleInfo"), "name", ""),
        PIVOT_STRIPE_ELEMENTS[option],
        BUILTIN_PIVOT_STYLE,
    )


def pivot_shows_option(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the sheet shows a pivot table on which the option asked about can be seen:
    any pivot for most options, and one drawn in a style drawing them for the stripes."""
    option = text_value(rule, "option")
    if option not in PIVOT_BOOLEAN_OPTIONS:
        return False
    return any(
        option not in PIVOT_STRIPE_ELEMENTS or pivot_draws_stripes(doc, root, option)
        for path in pivot_paths(doc, text_value(rule, "sheet"))
        if (root := doc.xml(path)) is not None
    )


def pivot_grand_total_laid_out(root: ET.Element, option: str) -> bool | None:
    """Whether a pivot table's layout shows one grand total, None when the layout cannot say.

    The layout says when it lists the axis's lines and the axis holds a
    field: a table with no column field has no grand-total column whatever
    ``rowGrandTotals`` states.
    """
    axis, listing = PIVOT_GRAND_TOTAL_LAYOUT[option]
    items = first_child(root, listing)
    if items is None or not pivot_axis_order(root, axis):
        return None
    return any(unqualified_attr(item, "t", "") == "grand" for item in child_elements(items, "i"))


def pivot_refreshes_on_load(doc: OpenXmlPackage, path: str) -> bool:
    """Whether a pivot table's cache is refreshed, and the table laid out anew, whenever the workbook opens."""
    cache_path = pivot_cache_path(doc, path)
    return cache_path is not None and is_true(unqualified_attr(doc.xml(cache_path), "refreshOnLoad", None))


PIVOT_AXIS_LAYOUT = {"row": ("rowFields", "rowItems"), "column": ("colFields", "colItems")}
"""Each axis: the list of its levels and the list of the lines its layout shows."""


def pivot_laid_out_items(root: ET.Element | None, index: int) -> list[list[int]] | None:
    """The items of one row or column field the stored layout shows, None when it does not say.

    Each line of ``rowItems`` or ``colItems`` repeats the items of its first
    ``r`` levels from the line before and states the item of each level
    after them as an ``x``, which indexes the field's own ``items``. The
    field's items are gathered in the order the lines show them, one run
    for each combination of the items outside it. Only data lines are
    read: subtotal, grand-total and blank lines show no item of their own.
    The layout says nothing when the axis does not list its lines.
    """
    for axis, (levels_name, lines_name) in PIVOT_AXIS_LAYOUT.items():
        if index not in pivot_axis_order(root, axis):
            continue
        levels = [
            xsd_int_value(unqualified_attr(entry, "x", ""))
            for entry in child_elements(first_child(root, levels_name), "field")
        ]
        lines = first_child(root, lines_name)
        if lines is None:
            return None
        level = levels.index(index)
        runs: dict[tuple[int, ...], list[int]] = {}
        current: list[int] = []
        for line in child_elements(lines, "i"):
            if unqualified_attr(line, "t", "data") != "data":
                continue
            repeated = xsd_unsigned_int_value(unqualified_attr(line, "r", "0"))
            stated = [
                xsd_unsigned_int_value(unqualified_attr(entry, "v", "0"))
                for entry in child_elements(line, "x")
            ]
            if repeated is None or None in stated or repeated > len(current):
                return None
            current = current[:repeated] + [position for position in stated if position is not None]
            if repeated <= level < len(current):
                runs.setdefault(tuple(current[:level]), []).append(current[level])
        return list(runs.values())
    return None


# ---------------------------------------------------------------------------
# Pivot options and item order
# ---------------------------------------------------------------------------


def pivot_option_enabled(doc: OpenXmlPackage, path: str, root: ET.Element, option_name: str) -> bool | None:
    """Whether one pivot table has a boolean option on, None when what it shows cannot be read.

    An omitted attribute is at its schema default, except in a workbook
    LibreOffice last saved for an option it never writes
    (:data:`LIBREOFFICE_UNWRITTEN_PIVOT_OPTIONS`), where it says nothing.
    A grand total shows only on an axis holding a field, so a table with no
    such field shows neither setting whatever the attribute states. It is
    otherwise also shown by the table's layout
    (:func:`pivot_grand_total_laid_out`), and LibreOffice records a grand
    total switched off only there: it leaves the attribute out and drops the
    total's line. So a layout the attribute does not state is read as stated.
    When both state the option and disagree, Excel shows the laid-out cells
    while LibreOffice lays the table out again from the attribute (reading
    the grand-total ones the other way round,
    :data:`PIVOT_GRAND_TOTAL_LAYOUT`), so the pivot answers neither setting
    -- unless its cache refreshes on load, when Excel too lays it out from
    the attribute.
    """
    location, attribute, default = PIVOT_BOOLEAN_OPTIONS[option_name]
    element = root if location == "root" else first_child(root, "pivotTableStyleInfo")
    stated = unqualified_attr(element, attribute, None)
    laid_out = None
    if option_name in PIVOT_GRAND_TOTAL_LAYOUT:
        if not pivot_axis_order(root, PIVOT_GRAND_TOTAL_LAYOUT[option_name][0]):
            return None
        laid_out = pivot_grand_total_laid_out(root, option_name)
    if stated is None:
        if laid_out is not None:
            return laid_out
        if option_name in LIBREOFFICE_UNWRITTEN_PIVOT_OPTIONS and written_by_libreoffice(doc):
            return None
        return default
    enabled = is_true(stated, default)
    if laid_out is None:
        return enabled
    return enabled if enabled == laid_out or pivot_refreshes_on_load(doc, path) else None


def check_excel_pivot_boolean_option(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one boolean pivot-table option, reading an omitted one as its default
    where the workbook's writer would have stated any other setting.

    A grand total is read off the table's layout as well as its attribute
    (:func:`pivot_option_enabled`). A stripe option shows only through a
    style that draws those stripes (:func:`pivot_draws_stripes`); a pivot
    drawn in no such style, the gallery's None among them, shows no bands
    either way and answers neither setting. One pivot of the sheet with the
    option on answers ``expected_enabled`` true; switched off it has to be
    off on every pivot that shows it, and at least one does, since a second
    pivot left on still shows it, and one whose setting cannot be read
    leaves the sheet answering neither.
    """
    option_name = text_value(rule, "option")
    expected = rule.params.get("expected_enabled")
    if option_name not in PIVOT_BOOLEAN_OPTIONS or type(expected) is not bool:
        return False
    settings = [
        pivot_option_enabled(doc, path, root, option_name)
        for path in pivot_paths(doc, text_value(rule, "sheet"))
        if (root := doc.xml(path)) is not None
        and (option_name not in PIVOT_STRIPE_ELEMENTS or pivot_draws_stripes(doc, root, option_name))
    ]
    if expected:
        return True in settings
    return bool(settings) and all(setting is False for setting in settings)


PIVOT_ITEM_RANKS = {"n": 0, "d": 1, "s": 2, "b": 3, "e": 4}
"""Where each kind of cache item sorts, ascending: numbers, dates, text,
logical values, errors. A blank item is left out of the order."""


def pivot_item_keys(doc: OpenXmlPackage, path: str, index: int) -> list[tuple[int, object] | None] | None:
    """Where each entry of one field's ``items`` sorts, in the order the field lists them.

    Each data item is the cache item it indexes, or its own caption when it
    states one, ranked by :data:`PIVOT_ITEM_RANKS`; a subtotal entry or a
    blank item has no place in the order (None). The keys are None when an
    item indexes no cache item or a number item does not read as one.
    """
    cache_path = pivot_cache_path(doc, path)
    cache_fields = child_elements(
        first_child(doc.xml(cache_path) if cache_path else None, "cacheFields"), "cacheField"
    )
    cache_field = cache_fields[index] if 0 <= index < len(cache_fields) else None
    group_items = first_child(first_child(cache_field, "fieldGroup"), "groupItems")
    values = child_elements(group_items if group_items is not None else first_child(cache_field, "sharedItems"))
    fields = pivot_fields(doc.xml(path))
    items = child_elements(first_child(fields[index], "items"), "item") if 0 <= index < len(fields) else []
    keys: list[tuple[int, object] | None] = []
    for item in items:
        if unqualified_attr(item, "t", "data") != "data":
            keys.append(None)
            continue
        caption = unqualified_attr(item, "n", "")
        position = xsd_unsigned_int_value(unqualified_attr(item, "x", ""))
        if caption:
            keys.append((PIVOT_ITEM_RANKS["s"], caption.casefold()))
            continue
        if position is None or position >= len(values):
            return None
        value = values[position]
        kind = local_name(value.tag)
        if kind not in PIVOT_ITEM_RANKS:
            keys.append(None)
            continue
        text = unqualified_attr(value, "v", "")
        number = finite_float_text(text) if kind == "n" else None
        if kind == "n" and number is None:
            return None
        keys.append((PIVOT_ITEM_RANKS[kind], number if number is not None else text.casefold()))
    return keys


def keys_in_order(keys: list[tuple[int, object]], descending: bool) -> bool:
    """Whether item sort keys stand in ascending or descending order.

    Text is compared in one of the orders Excel and LibreOffice sort it in,
    the same ones a sorted range is judged by
    (:data:`~..rules_common.TEXT_COLLATIONS`).
    """
    for collation in TEXT_COLLATIONS:
        ordered = [
            (rank, collation(value) if isinstance(value, str) else value) for rank, value in keys
        ]
        if ordered == sorted(ordered, reverse=descending):
            return True
    return False


def pivot_items_in_order(doc: OpenXmlPackage, path: str, index: int, descending: bool) -> bool:
    """Whether one field lists its items in ascending or descending order.

    The items stand in the order the field's ``items`` list them, which is
    the order a table laid out from its definition shows them in, each read
    by :func:`pivot_item_keys`. A field with fewer than two items has no
    order to show.
    """
    keys = [key for key in pivot_item_keys(doc, path, index) or [] if key is not None]
    return len(keys) >= 2 and keys_in_order(keys, descending)


COUNTS = frozenset({"count", "countnums"})
"""The ``subtotal`` values a caption naming a count names: ``count``, which
counts every entry, and ``countNums``, which counts the numbers. Excel's
"Count of" and LibreOffice's "Count -" caption both the same way."""

VALUE_FIELD_CAPTIONS: tuple[tuple[re.Pattern[str], dict[str, frozenset[str]]], ...] = (
    (
        re.compile(r"([A-Za-z]+)\s+of\s+\S", re.IGNORECASE),
        {
            "sum": frozenset({"sum"}),
            "count": COUNTS,
            "average": frozenset({"average"}),
            "max": frozenset({"max"}),
            "min": frozenset({"min"}),
            "product": frozenset({"product"}),
            "stddev": frozenset({"stddev"}),
            "stddevp": frozenset({"stddevp"}),
            "var": frozenset({"var"}),
            "varp": frozenset({"varp"}),
        },
    ),
    (
        re.compile(r"\s*(\S+?项)\s*[:：]\s*\S"),
        {
            "求和项": frozenset({"sum"}),
            "计数项": COUNTS,
            "数值计数项": frozenset({"countnums"}),
            "平均值项": frozenset({"average"}),
            "最大值项": frozenset({"max"}),
            "最小值项": frozenset({"min"}),
            "乘积项": frozenset({"product"}),
            "标准偏差项": frozenset({"stddev"}),
            "总体标准偏差项": frozenset({"stddevp"}),
            "方差项": frozenset({"var"}),
            "总体方差项": frozenset({"varp"}),
        },
    ),
    (
        re.compile(r"([^\s\-]+)\s*-\s*\S"),
        {
            "sum": frozenset({"sum"}),
            "count": COUNTS,
            "average": frozenset({"average"}),
            "max": frozenset({"max"}),
            "min": frozenset({"min"}),
            "product": frozenset({"product"}),
            "stdev": frozenset({"stddev", "stddevp"}),
            "var": frozenset({"var", "varp"}),
            "median": frozenset(),
            "求和": frozenset({"sum"}),
            "计数": COUNTS,
            "平均值": frozenset({"average"}),
            "最大值": frozenset({"max"}),
            "最小值": frozenset({"min"}),
            "乘积": frozenset({"product"}),
            "标准偏差": frozenset({"stddev", "stddevp"}),
            "标准差": frozenset({"stddev", "stddevp"}),
            "方差": frozenset({"var", "varp"}),
            "中位数": frozenset(),
        },
    ),
)
"""The default value-field captions, each a pattern whose group is the
caption's function word and the ``subtotal`` values (``norm_key`` keys) each
word names. Excel captions a field "<Function> of <source>" in English and
"<function>项:<source>" in Chinese, one word for each of its functions;
LibreOffice captions it "<Function> - <source>", in Chinese "求和 - 销售额",
with one word for the sample and population forms of StDev and of Var. Its
Median has no ``subtotal`` value: LibreOffice saves such a field without one,
which Excel, and LibreOffice opening the file again, compute as a sum, so
a caption naming a median names a function no saved field computes."""


# ---------------------------------------------------------------------------
# Pivot data fields
# ---------------------------------------------------------------------------


def value_field_function(caption: str) -> frozenset[str] | None:
    """The aggregation a default value-field caption names, or None when it names none.

    A pivot's value field shows "Sum of 销售额", "平均值项:销售额" or
    "Sum - 销售额" by default, the caption Excel or LibreOffice builds from
    the field's function (:data:`VALUE_FIELD_CAPTIONS`); a task naming the
    field that way asks for that function, not merely that caption. A
    caption with no such prefix -- a source field's bare name, or a label of
    the student's own -- names no function and leaves it unconstrained.
    """
    text = str(caption or "").strip()
    for pattern, functions in VALUE_FIELD_CAPTIONS:
        match = pattern.match(text)
        if match is not None and (function := functions.get(match.group(1).casefold())) is not None:
            return function
    return None


def data_field_answers(
    field: ET.Element,
    cache_names: list[str],
    wanted: str,
    *,
    exactly: bool,
) -> bool:
    """Whether one pivot value field is the one a task names.

    A task names a value field by the caption the pivot shows, or by the
    source field it summarises. The caption is free text a student can
    relabel, so when the wanted text names one of the cache's fields --
    "求和项:销售额" names 销售额 -- the value field has to summarise that
    field: relabelling a sum of one column with another column's name does
    not make it a sum of that column. A caption naming no field of the cache
    ("占比") is matched as it stands.

    A default caption also names the field's function -- "平均值项:销售额"
    an average, "Sum of 销售额" and "Sum - 销售额" a sum -- so a task naming
    the field that way asks for that function too
    (:func:`value_field_function`): a sum relabelled "平均值项:销售额", or an
    average relabelled "Sum - 销售额", does not compute what its caption
    says and does not answer it. The function lives in the field's
    ``subtotal``, a sum when it states none; the caption is only its label.
    """
    index = xsd_int_value(unqualified_attr(field, "fld", ""))
    source = cache_names[index] if index is not None and 0 <= index < len(cache_names) else ""
    named = {name for name in cache_names if name and text_matches(wanted, name)}
    # A field name that is only a fragment of another matched name -- 销售 inside the caption
    # 求和项:销售额, which also names 销售额 -- is not the one the caption designates. Keeping only
    # the most specific matches stops a sum of 销售 relabelled "求和项:销售额" from passing.
    named = {
        name
        for name in named
        if not any(other != name and norm_key(name) in norm_key(other) for other in named)
    }
    if named and source not in named:
        return False
    if not (
        text_matches(unqualified_attr(field, "name", ""), wanted, exactly=exactly)
        or (bool(source) and text_matches(source, wanted, exactly=True))
    ):
        return False
    function = value_field_function(wanted)
    if function is not None:
        subtotal = norm_key(unqualified_attr(field, "subtotal", "") or "sum")
        if subtotal not in function:
            return False
    return True


def pivot_data_fields(doc: OpenXmlPackage, path: str) -> list[ET.Element]:
    """The value fields one pivot table lists, in their stored order."""
    return child_elements(first_child(doc.xml(path), "dataFields"), "dataField")


def check_excel_pivot_data_fields(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a pivot table's value fields, all of them and in order.

    Each expected name is compared with the value field in the same position
    through :func:`data_field_answers`, as its caption or its source field,
    and the stored output has to caption the fields in that order too
    (:func:`pivot_output_shows_data_fields`): Excel shows the stored cells,
    which a definition edited without a refresh leaves as they were.
    """
    stated = rule.params.get("expected_names")
    if not isinstance(stated, list) or not stated:
        return False
    expected = [str(value) for value in stated]
    for sheet, path in sheet_pivots(doc, text_value(rule, "sheet")):
        fields = pivot_data_fields(doc, path)
        cache_names = pivot_cache_field_names(doc, path)
        if (
            len(fields) == len(expected)
            and all(
                data_field_answers(field, cache_names, wanted, exactly=True)
                for field, wanted in zip(fields, expected, strict=True)
            )
            and pivot_output_shows_data_fields(doc, sheet, path, fields)
        ):
            return True
    return False


# ---------------------------------------------------------------------------
# Table total row
# ---------------------------------------------------------------------------


def check_excel_table_total_row(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check a table's totals row: that it is shown, and what one column computes.

    The table records how many totals rows it shows, which are the last rows
    of its range, and per column which function the drop-down chose. What a
    totals cell shows is its own formula -- ``SUBTOTAL(109,[金额])`` for a
    sum -- which Excel writes along with the record and which neither Excel
    nor LibreOffice writes for a record that lacks it, so the function is
    read off the cell in the named column's totals row (see
    :func:`total_cell_computes` for the formulas that count).

    A shown totals row is asked of one table. A hidden one is asked of
    every table on the sheet, or of every table carrying ``column_name``
    when one is named, since one table left with its totals row still
    shows it. A column goes by its ``tableColumn@name`` and by the text its
    header cell shows (:func:`table_column_names`).
    """
    expected_present = rule.params.get("expected_present", True)
    column = text_value(rule, "column_name")
    function = text_value(rule, "expected_function")
    if type(expected_present) is not bool:
        return False
    if function and function not in TABLE_TOTAL_FUNCTIONS:
        return False
    tables = sheet_tables(doc, rule)
    if not expected_present:
        hidden = [
            (xsd_unsigned_int_value(unqualified_attr(table, "totalsRowCount", "0")) or 0) == 0
            for sheet, table in tables
            if not column
            or any(
                text_matches(name, column, exactly=True)
                for names in table_column_names(doc, sheet, table)
                for name in names
            )
        ]
        return bool(hidden) and all(hidden)
    for sheet, table in tables:
        count = xsd_unsigned_int_value(unqualified_attr(table, "totalsRowCount", "0")) or 0
        if count == 0:
            continue
        if not function:
            return True
        corners = range_corners(unqualified_attr(table, "ref", ""))
        if corners is None:
            continue
        header_rows = xsd_unsigned_int_value(unqualified_attr(table, "headerRowCount", "1"))
        body = (corners[1] + (1 if header_rows is None else header_rows), corners[3] - count)
        table_name = unqualified_attr(table, "displayName", "") or unqualified_attr(table, "name", "")
        if any(
            (not column or any(text_matches(name, column, exactly=True) for name in names))
            and total_cell_computes(
                doc,
                sheet,
                excel_address_from_coordinates(corners[0] + offset, corners[3]),
                function,
                TableColumnBody(table_name, names, corners[0] + offset, *body),
            )
            for offset, names in enumerate(table_column_names(doc, sheet, table))
        ):
            return True
    return False


def table_column_names(doc: OpenXmlPackage, sheet: str, table: ET.Element) -> list[tuple[str, ...]]:
    """The names each column of one table goes by, in column order, as far as its range reaches.

    A column is named by its ``tableColumn@name`` and, when its header cell
    shows another text, by that text too, as a structured reference finds it
    (:meth:`~.formula_formatting.TableArea.column`): renaming the header cell,
    as openpyxl does, leaves the record as it was, and LibreOffice computes
    the column under the new header and the old name alike.
    """
    corners = range_corners(unqualified_attr(table, "ref", ""))
    if corners is None:
        return []
    width = corners[2] - corners[0] + 1
    records = [
        unqualified_attr(entry, "name", "")
        for entry in child_elements(first_child(table, "tableColumns"), "tableColumn")
    ][:width]
    headers = table_header_texts(doc, sheet, table)
    return [
        (record,) if offset >= len(headers) or norm_key(headers[offset]) in ("", norm_key(record))
        else (record, headers[offset])
        for offset, record in enumerate(records)
    ]


TABLE_TOTAL_FUNCTIONS = (
    "none", "sum", "average", "count", "countNums",
    "min", "max", "stdDev", "var", "custom",
)
"""What a totals-row cell computes, as ``tableColumn@totalsRowFunction`` spells it."""

TABLE_TOTAL_AGGREGATES = {
    "sum": "sum",
    "average": "average",
    "count": "count_all",
    "countNums": "count",
    "min": "min",
    "max": "max",
    "stdDev": "stdev",
    "var": "var",
}
"""The SUBTOTAL aggregate each totals-row function writes into its cell.

The table's ``count`` counts every non-empty cell, which is SUBTOTAL's
COUNTA (103); ``countNums`` counts numbers, which is its COUNT (102)."""


PLAIN_AGGREGATES = {
    "sum": ("SUM",),
    "average": ("AVERAGE",),
    "count_all": ("COUNTA",),
    "count": ("COUNT",),
    "min": ("MIN",),
    "max": ("MAX",),
    "stdev": ("STDEV", "STDEV.S"),
    "var": ("VAR", "VAR.S"),
}
"""The worksheet functions computing each SUBTOTAL aggregate over every row."""


class TableColumnBody(NamedTuple):
    """The data cells of one table column: its table, the names it goes by
    (:func:`table_column_names`), its column and its rows."""

    table: str
    columns: tuple[str, ...]
    index: int
    first_row: int
    last_row: int


def total_cell_computes(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    function: str,
    body: TableColumnBody,
) -> bool:
    """Whether one totals-row cell computes what a totals-row function names.

    ``none`` shows no result, which is a cell without a formula (it may hold
    a label); ``custom`` is any formula of the student's own. Any other
    function is what ``SUBTOTAL`` computes, or, while no row of the table
    is hidden, the plain function over exactly the column's data cells,
    which then shows the same result -- ``STDEV.S`` and ``VAR.S`` written
    with the prefix Excel stores them with (:func:`~.excel_dom.excel_formula_calls`).
    """
    formula = doc.excel_formula_text(sheet, address)
    if function == "none":
        return not formula
    if function == "custom":
        return bool(formula)
    if not formula:
        return False
    aggregate = TABLE_TOTAL_AGGREGATES[function]
    # The argument is read as the text inside the outermost call rather than
    # as the call's split arguments, since a structured reference such as
    # Table[[#Data],[Column]] carries a comma of its own.
    source = formula.strip().lstrip("=").strip()
    whole = re.fullmatch(r"([^(]+?)\s*\((.*)\)", source, re.DOTALL)
    if whole is None:
        return False
    if excel_subtotal_aggregate(formula) == aggregate:
        # SUBTOTAL(code, range): the range after the aggregate code has to be this column's
        # own data cells. Reading only the aggregate number let a totals cell computing the
        # right aggregate over the WRONG column (``=SUBTOTAL(109,A1)`` in a money column) pass.
        _, _, rest = whole.group(2).partition(",")
        return bool(rest.strip()) and reads_column_body(rest, sheet, body)
    calls = excel_formula_calls(source)
    if not calls or calls[0].start != 0 or calls[0].end != len(source):
        return False
    if calls[0].name not in PLAIN_AGGREGATES[aggregate]:
        return False
    rows = excel_row_elements(doc, sheet)
    if any(excel_row_hidden(rows.get(row), excel_unlisted_rows_hidden(doc, sheet)) for row in range(body.first_row, body.last_row + 1)):
        return False
    return reads_column_body(whole.group(2), sheet, body)


def reads_column_body(argument: str, sheet: str, body: TableColumnBody) -> bool:
    """Whether a function argument names exactly one table column's data cells.

    That is the A1 range of those cells, on this sheet, or the structured
    reference to the column (``Table[Column]``, ``Table[[#Data],[Column]]``,
    or ``[Column]`` inside the table) by any name the column goes by; Excel
    and LibreOffice find the column a structured reference names whatever
    its letter case.
    """
    text = argument.strip()
    structured = re.fullmatch(r"([^\[\]]*)\[(.*)\]", text, re.DOTALL)
    if structured:
        table, inner = structured.group(1).strip(), structured.group(2).strip()
        if table and norm_key(table) != norm_key(body.table):
            return False
        parts = re.fullmatch(r"(?:\[\s*#data\s*\]\s*,\s*)?\[(.*)\]", inner, re.DOTALL | re.IGNORECASE)
        name = parts.group(1) if parts else inner
        if "[" in name or "]" in name.replace("']", ""):
            return False
        return re.sub(r"'(.)", r"\1", name).strip().casefold() in {
            column.strip().casefold() for column in body.columns
        }
    reference_sheet = excel_reference_sheet(text)
    if reference_sheet and norm_key(reference_sheet) != norm_key(sheet):
        return False
    wanted = (
        f"{excel_address_from_coordinates(body.index, body.first_row)}:"
        f"{excel_address_from_coordinates(body.index, body.last_row)}"
    )
    return range_corners(excel_reference_body(text)) == range_corners(wanted)


# ---------------------------------------------------------------------------
# Pivot source
# ---------------------------------------------------------------------------


def pivot_location_addresses(doc: OpenXmlPackage, pivot_path: str) -> list[str]:
    """Expand the cell range occupied by one pivot table."""
    location = first_child(doc.xml(pivot_path), "location")
    return excel_expand_refs(unqualified_attr(location, "ref", ""), max_cells=10000)


def check_excel_pivot_source(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the worksheet range a pivot table summarises.

    The pivot shows what its cache holds, and the cache holds what the
    source range held at the last refresh; ``worksheetSource`` only records
    where to read next time. So the stated range has to be the recorded
    source and the cache has to still match it -- the same field names as
    the range's header row, and as many records as it has data rows --
    unless the cache refreshes itself whenever the workbook opens. A source
    recorded by name reads as the range the name stands for
    (:func:`pivot_source_range`), a range stated with its sheet names the
    source's worksheet as well (:func:`sheet_range_matches`), and a source
    of whole columns is ``A:C`` or ``A1:C1048576``, whose data rows end at
    the last row holding a value (:func:`cache_matches_source`).
    """
    expected = text_value(rule, "expected_range")
    if not excel_ref_key(expected):
        return False
    for path in pivot_paths(doc, text_value(rule, "sheet")):
        cache_path = pivot_cache_path(doc, path)
        cache = doc.xml(cache_path) if cache_path else None
        source = pivot_source_range(doc, first_descendant(cache, "worksheetSource"))
        if source is None or not sheet_range_matches(expected, *source):
            continue
        if is_true(unqualified_attr(cache, "refreshOnLoad", None)) or cache_matches_source(
            doc, cache, *source
        ):
            return True
    return False


def pivot_source_range(
    doc: OpenXmlPackage,
    source: ET.Element | None,
) -> tuple[str, str] | None:
    """The worksheet and range a ``worksheetSource`` reads, or None when unreadable.

    A source is a range on a sheet, or a name: a table's, which reads the
    table's header and data rows and not its totals row, or a defined name
    standing for one range. A table is named by its ``displayName``, the name
    Excel shows and references use.
    """
    if source is None:
        return None
    ref = unqualified_attr(source, "ref", "")
    if ref:
        return unqualified_attr(source, "sheet", ""), ref
    name = unqualified_attr(source, "name", "")
    if not name:
        return None
    for sheet in doc.excel_sheet_names():
        for table_path in excel_table_paths(doc, sheet):
            table = doc.xml(table_path)
            if name.casefold() == unqualified_attr(table, "displayName", "").casefold():
                return sheet, table_without_totals(table)
    for defined_name in descendants(doc.xml("xl/workbook.xml"), "definedName"):
        if unqualified_attr(defined_name, "name", "").casefold() != name.casefold():
            continue
        text = "".join(defined_name.itertext()).strip().lstrip("=")
        sheet = excel_reference_sheet(text)
        body = excel_reference_body(text).replace("$", "")
        if sheet and range_area(body) is not None and "," not in text:
            return sheet, body
    return None


def table_without_totals(table: ET.Element | None) -> str:
    """A table's range without its totals row: the header and data rows a pivot reads."""
    ref = unqualified_attr(table, "ref", "")
    corners = range_corners(ref)
    totals = xsd_unsigned_int_value(unqualified_attr(table, "totalsRowCount", "0")) or 0
    if corners is None or not totals or corners[3] - totals < corners[1]:
        return ref
    first_column, first_row, last_column, last_row = corners
    return (
        f"{excel_address_from_coordinates(first_column, first_row)}:"
        f"{excel_address_from_coordinates(last_column, last_row - totals)}"
    )


def cache_matches_source(
    doc: OpenXmlPackage,
    cache: ET.Element | None,
    sheet: str,
    ref: str,
) -> bool:
    """Whether a pivot cache was filled from the range it names.

    Fields the cache adds of its own -- a calculated field, a grouping of
    another field -- are not columns of the source and are left out. A
    source of whole columns (``A:C``, as LibreOffice writes ``A1:C1048576``)
    holds the records down to the last row of those columns holding a value,
    and one of whole rows the fields up to the last column holding one: the
    cache is filled from the data there, not from the empty grid beyond.
    """
    area = range_area(ref)
    if cache is None or area is None or doc.excel_sheet_path(sheet) is None:
        return False
    first_column, first_row, last_column, last_row = area
    if last_row == EXCEL_MAX_ROW or last_column == EXCEL_MAX_COLUMN:
        used = last_value_cell(doc, sheet, area)
        if used is None:
            return False
        if last_row == EXCEL_MAX_ROW:
            last_row = max(used[1], first_row)
        if last_column == EXCEL_MAX_COLUMN:
            last_column = max(used[0], first_column)
    fields = [
        norm_key(unqualified_attr(field, "name", ""))
        for field in descendants(cache, "cacheField")
        if unqualified_attr(field, "databaseField", "1") not in ("0", "false")
        and unqualified_attr(field, "formula", None) is None
    ]
    headers = [norm_key(text) for text in row_texts(doc, sheet, first_row, first_column, last_column)]
    records = xsd_unsigned_int_value(unqualified_attr(cache, "recordCount", ""))
    return fields == headers and (records is None or records == last_row - first_row)


def last_value_cell(
    doc: OpenXmlPackage,
    sheet: str,
    area: tuple[int, int, int, int],
) -> tuple[int, int] | None:
    """The last column and the last row holding a value inside one area of a worksheet, or None when none does."""
    found = [
        (column, row)
        for address in doc.excel_cell_index(sheet)
        for column, row in (excel_cell_coordinates(address),)
        if area[0] <= column <= area[2]
        and area[1] <= row <= area[3]
        and doc.excel_cell_raw_text(sheet, address).strip()
    ]
    if not found:
        return None
    return max(column for column, _ in found), max(row for _, row in found)


def pivot_field_names(doc: OpenXmlPackage, pivot_path: str, index: int | None) -> list[str]:
    """The names one pivot field goes by: its cache field's and the caption the table gives it."""
    if index is None:
        return []
    cache_fields = pivot_cache_field_names(doc, pivot_path)
    fields = pivot_fields(doc.xml(pivot_path))
    names = [cache_fields[index]] if 0 <= index < len(cache_fields) else []
    if 0 <= index < len(fields) and (caption := unqualified_attr(fields[index], "name", "")):
        names.append(caption)
    return names


def caption_pattern(value: str) -> str:
    """A label filter's operand as a regular expression: ``*`` any run of characters, ``?`` any
    one, and ``~`` taking the character after it as written."""
    pieces: list[str] = []
    escaped = False
    for character in value:
        if escaped:
            pieces.append(re.escape(character))
            escaped = False
        elif character == "~":
            escaped = True
        elif character == "*":
            pieces.append(".*")
        elif character == "?":
            pieces.append(".")
        else:
            pieces.append(re.escape(character))
    if escaped:
        pieces.append(re.escape("~"))
    return "".join(pieces)


# ---------------------------------------------------------------------------
# Pivot layout, subtotals and items
# ---------------------------------------------------------------------------
#
# A row field's labels are laid out by its own pivotField: compact form puts
# the next field's labels in the same column, indented; outline form gives
# each field a column and its labels a row above the items under them;
# tabular form puts those labels on the same row as the first item under
# them. The table-level compact and outline switches are only the defaults a
# newly added field takes. What a field's form shows is the column and row
# it gives the level after it -- the next row field, or the value fields when
# the row axis lists them (x=-2) -- so the innermost row level's form is shown
# by nothing, except when no row field has a level inside it: the header then
# reads "Row Labels" in compact form and the field's name otherwise, and
# outline and tabular form lay that field out alike.


def pivot_axis_order(root: ET.Element | None, container: str) -> list[int]:
    """The fields one row or column axis shows, outermost first, as cache-field indices.

    The value-field level an axis may list is not a field, and a field the
    axis lists but its own entry does not place there is not shown.
    """
    fields = pivot_fields(root)
    listing, child_name, index_name = PIVOT_CONTAINERS[container]
    return [
        index
        for entry in child_elements(first_child(root, listing), child_name)
        if (index := xsd_int_value(unqualified_attr(entry, index_name, ""))) is not None
        and index != DATA_LEVEL
        and pivot_field_placed(fields, index, container)
    ]


def named_axis_fields(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    containers: tuple[str, ...],
    *,
    outer_only: bool = False,
) -> list[tuple[str, ET.Element, int]]:
    """The fields ``field`` names on some axes of the sheet's pivot tables, as (part, root, index).

    A field is named by its cache field's name or the caption the table gives
    it. ``outer_only`` keeps a row or column field only when another field of
    its axis sits inside it.
    """
    wanted = text_value(rule, "field")
    found: list[tuple[str, ET.Element, int]] = []
    if not wanted:
        return found
    for path in pivot_paths(doc, text_value(rule, "sheet")):
        root = doc.xml(path)
        for container in containers:
            if container == "page":
                order = sorted(pivot_axis_fields(root, ("page",)))
            else:
                order = pivot_axis_order(root, container)
                order = order[:-1] if outer_only else order
            found.extend(
                (path, root, index)
                for index in order
                if any(text_matches(name, wanted, exactly=True) for name in pivot_field_names(doc, path, index))
            )
    return found


def pivot_item_labels(doc: OpenXmlPackage, path: str, index: int) -> list[tuple[ET.Element, str]]:
    """The data items one pivot field lists, each with the label the table shows for it.

    An item stating ``n`` shows that caption. Otherwise it shows the value
    its ``x`` indexes among its cache field's items: the groups a
    ``fieldGroup`` formed when the field is grouped, else the field's
    ``sharedItems``, where a missing value shows as "(blank)". Subtotal and
    grand-total entries (an item stating ``t``) are not data items.
    """
    cache_path = pivot_cache_path(doc, path)
    cache_fields = child_elements(
        first_child(doc.xml(cache_path) if cache_path else None, "cacheFields"), "cacheField"
    )
    cache_field = cache_fields[index] if 0 <= index < len(cache_fields) else None
    group_items = first_child(first_child(cache_field, "fieldGroup"), "groupItems")
    values = child_elements(group_items if group_items is not None else first_child(cache_field, "sharedItems"))
    fields = pivot_fields(doc.xml(path))
    items = child_elements(first_child(fields[index], "items"), "item") if 0 <= index < len(fields) else []
    labels: list[tuple[ET.Element, str]] = []
    for item in items:
        if unqualified_attr(item, "t", "data") != "data":
            continue
        caption = unqualified_attr(item, "n", "")
        position = xsd_unsigned_int_value(unqualified_attr(item, "x", ""))
        if not caption and position is not None and position < len(values):
            value = values[position]
            caption = "(blank)" if local_name(value.tag) == "m" else unqualified_attr(value, "v", "")
        labels.append((item, caption))
    return labels


def item_label_matches(label: str, expected: str) -> bool:
    """Whether an item's label is the one a task names: a number as a number, a date by its day."""
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}T[0-9:.]+", label) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", expected.strip()):
        return label[:10] == expected.strip()
    return excel_values_match(label, expected)


def pivot_shows_axis_field(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether a pivot table on the sheet shows the named field on its row or column axis, whose
    items the table lists."""
    return bool(named_axis_fields(doc, rule, ("row", "column")))


def check_excel_pivot_field_items(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check which items a pivot row or column field shows: the ticks of its filter drop-down.

    ``expected_visible`` is every item the field shows, no more and no fewer;
    ``expected_hidden`` is every item the field hides, no more and no fewer,
    so hiding more than the task names does not answer it. An item is hidden
    when its entry states ``h``; items are named by the labels the table
    shows (see :func:`pivot_item_labels`). A field whose stored layout shows
    other items than its entries do answers neither
    (:func:`pivot_items_laid_out_as_stated`).
    """
    visible = texts(rule, "expected_visible")
    hidden = texts(rule, "expected_hidden")
    if not visible and not hidden:
        return False
    for path, root, index in named_axis_fields(doc, rule, ("row", "column")):
        if not pivot_items_laid_out_as_stated(doc, path, root, index):
            continue
        labels = pivot_item_labels(doc, path, index)
        shown = [label for item, label in labels if not is_true(unqualified_attr(item, "h", None))]
        concealed = [label for item, label in labels if is_true(unqualified_attr(item, "h", None))]
        if visible and not (
            len(shown) == len(visible)
            and all(any(item_label_matches(label, value) for label in shown) for value in visible)
            and all(any(item_label_matches(label, value) for value in visible) for label in shown)
        ):
            continue
        if all(any(item_label_matches(label, value) for label in concealed) for value in hidden) and (
            not hidden or all(any(item_label_matches(label, value) for value in hidden) for label in concealed)
        ):
            return True
    return False


def pivot_items_laid_out_as_stated(doc: OpenXmlPackage, path: str, root: ET.Element, index: int) -> bool:
    """Whether the stored layout shows the items one field's entries leave unhidden.

    Excel shows the cells the stored layout lists, while LibreOffice lays
    the table out again from the field's entries, so a field whose layout
    shows an item its entry hides, or leaves out one that holds data and
    nothing else narrows, looks one way in each. Unless the cache refreshes
    on load, when Excel too lays the table out anew, such a field shows no
    selection that can be told. A layout that does not say
    (:func:`pivot_laid_out_items`) is read as agreeing.

    An item the layout leaves out is only a disagreement when the cache
    records show it holds data (:func:`pivot_items_with_records`) and the
    table narrows its data nowhere else (:func:`pivot_narrowed_elsewhere`):
    an item without data, such as a date group's "<" and ">" bounds, is
    laid out by neither application.
    """
    runs = pivot_laid_out_items(root, index)
    if runs is None or pivot_refreshes_on_load(doc, path):
        return True
    laid_out = {position for run in runs for position in run}
    items = child_elements(first_child(pivot_fields(root)[index], "items"), "item")
    data = [
        (position, item)
        for position, item in enumerate(items)
        if unqualified_attr(item, "t", "data") == "data"
    ]
    if any(
        position in laid_out
        for position, item in data
        if is_true(unqualified_attr(item, "h", None))
    ):
        return False
    held = pivot_items_with_records(doc, path, index)
    if held is None or pivot_narrowed_elsewhere(root, index):
        return True
    return not any(
        position not in laid_out
        and xsd_unsigned_int_value(unqualified_attr(item, "x", "")) in held
        for position, item in data
        if not is_true(unqualified_attr(item, "h", None))
    )


def pivot_items_with_records(doc: OpenXmlPackage, path: str, index: int) -> set[int] | None:
    """The cache items of one field that a cache record holds, None when the records cannot tell.

    Each ``r`` of the cache records lists one value per cache field, a field
    with shared items as an ``x`` indexing them. A grouped or calculated
    field's items are not what the records index, and a cache saved without
    its records says nothing.
    """
    cache_path = pivot_cache_path(doc, path)
    if cache_path is None:
        return None
    cache_fields = child_elements(first_child(doc.xml(cache_path), "cacheFields"), "cacheField")
    if not 0 <= index < len(cache_fields):
        return None
    field = cache_fields[index]
    if first_child(field, "fieldGroup") is not None or unqualified_attr(field, "formula", None) is not None:
        return None
    records = excel_direct_relationship_paths(doc, cache_path, "pivotCacheRecords")
    if not records:
        return None
    held: set[int] = set()
    for record in child_elements(doc.xml(records[0]), "r"):
        values = child_elements(record)
        if index >= len(values) or local_name(values[index].tag) != "x":
            return None
        position = xsd_unsigned_int_value(unqualified_attr(values[index], "v", "0"))
        if position is None:
            return None
        held.add(position)
    return held


def pivot_narrowed_elsewhere(root: ET.Element | None, index: int) -> bool:
    """Whether a pivot table drops records by anything but one field's hidden items.

    A label, date or value filter, a report filter, or a hidden item of
    another field leaves some items of a field without data to lay out.
    """
    if child_elements(first_child(root, "filters"), "filter"):
        return True
    if child_elements(first_child(root, "pageFields"), "pageField"):
        return True
    return any(
        is_true(unqualified_attr(item, "h", None))
        for position, field in enumerate(pivot_fields(root))
        if position != index
        for item in child_elements(first_child(field, "items"), "item")
    )


def check_excel_pivot_result_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    recalculated_doc: OpenXmlPackage | None,
) -> bool:
    """Check the bottom-right value of a pivot table's output, as both applications show it.

    Excel shows the output cells the pivot's last refresh wrote into the
    worksheet, until the pivot is refreshed or, when its cache says
    ``refreshOnLoad``, every time the workbook opens; LibreOffice lays every
    pivot out anew from its source when it opens the file, which is what the
    copy it recalculated holds. So the value stored in the submission's
    bottom-right output cell is read beside the one the recalculated copy
    shows for the pivot of the same name: when the two are one value
    (:func:`~.excel_dom.excel_stored_values_equal`), or the cache refreshes
    on load, that value is what both applications show and is compared. When
    the stored cell holds another value -- the definition edited and the
    output left as it was, or no output written at all -- Excel and
    LibreOffice show different things, and the pivot answers neither the
    assertion nor its negation. Without a recalculated copy the stored cell
    is read alone. The rule is registered ``recalculated`` as well, so a task
    stating it is generated and proved on files LibreOffice has saved, whose
    stored output is the rebuilt one.
    """
    sheet_selector = text_value(rule, "sheet")
    selected_names = excel_selected_sheet_names(doc, sheet_selector)
    expected = text_value(rule, "expected_text")
    comparison = comparison_if_allowed(
        rule,
        "text_comparison",
        (
            Compare.EQUALS,
            Compare.NOT_EQUALS,
            Compare.CONTAINS,
            Compare.NOT_CONTAINS,
        ),
    )
    if not selected_names or not expected or comparison is None:
        return False
    sheet = selected_names[0]

    def bottom_right(package: OpenXmlPackage, path: str) -> str | None:
        corners = pivot_location_corners(package, path)
        return (
            package.excel_cell_raw_text(sheet, excel_address_from_coordinates(corners[2], corners[3]))
            if corners is not None
            else None
        )

    def shown(path: str) -> str | None:
        stored = bottom_right(doc, path)
        if stored is None or recalculated_doc is None:
            return stored
        name = unqualified_attr(doc.xml(path), "name", "")
        rebuilt = next(
            (
                value
                for other in pivot_paths(recalculated_doc, sheet_selector)
                if unqualified_attr(recalculated_doc.xml(other), "name", "") == name
                and (value := bottom_right(recalculated_doc, other)) is not None
            ),
            None,
        )
        if rebuilt is None:
            return None
        if pivot_refreshes_on_load(doc, path) or excel_stored_values_equal(stored, rebuilt):
            return rebuilt
        return None

    return any(
        (value := shown(path)) is not None and compare_text(value, expected, comparison)
        for path in pivot_paths(doc, sheet_selector)
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec(
        "excel_table_present",
        check_excel_table_present,
        adapter=RuleAdapter.RULE_CONTEXT,
        recalculated=True,
    ),
    RuleSpec("excel_table_name", check_excel_table_name),
    RuleSpec("excel_table_range", check_excel_table_range),
    RuleSpec("excel_table_autofilter", check_excel_table_autofilter),
    RuleSpec("excel_table_headers", check_excel_table_headers),
    RuleSpec("excel_pivot_present", check_excel_pivot_present),
    RuleSpec("excel_pivot_field", check_excel_pivot_field),
    RuleSpec("excel_pivot_location", check_excel_pivot_location),
    RuleSpec(
        "excel_pivot_boolean_option",
        check_excel_pivot_boolean_option,
        target=pivot_shows_option,
    ),
    RuleSpec("excel_pivot_data_fields", check_excel_pivot_data_fields),
    RuleSpec("excel_table_total_row", check_excel_table_total_row),
    RuleSpec("excel_pivot_source", check_excel_pivot_source),
    RuleSpec(
        "excel_pivot_result_text",
        check_excel_pivot_result_text,
        adapter=RuleAdapter.RULE_RECALCULATED,
        recalculated=True,
    ),
    RuleSpec("excel_pivot_field_items", check_excel_pivot_field_items, target=pivot_shows_axis_field),
]
