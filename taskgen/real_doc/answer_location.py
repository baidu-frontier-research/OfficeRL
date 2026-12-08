"""Whether each computed answer's goal says where the answer goes.

An ``excel_answer_*`` rule reads its answer from the cells its ``addresses`` name, and from nowhere else: a policy that
writes the right values one row lower or one column over scores 0. On a generated workbook the Generator builds the
answer's place into the file -- an empty column under its own heading, a labelled field -- so "fill Route Tag for every
completed run" leaves no room for doubt. A real document has no such place unless its author left one, and the file is not
the Generator's to add one to; a goal like "in the unused area below the Step 9 instruction" then leaves the row and the
column to the policy. The pilot's blind solves lost every such rule with the right values in the wrong cells.

So on a real document an answer's place must be fixed by the goal or by the file. It is, when any of these holds:

* the goal names the cells as a user would type them, at least the first one ("in U69:U73", "starting at U69"), or
  names each answer column and a row span holding the first answer row ("in column D, for rows 1 through 83");
* some of the cells already hold content in the initial document, so the answer edits a table that is there;
* every column the answer fills carries a label in the initial document -- text just above its first answer cell, or just left
  of it in the same row -- and the goal quotes it. "Just" is a few rows or columns: a heading far above, over a gap
  of empty cells, says which column but not where in it the answer starts.

Anything else is a finding, with the cells the rule reads so the goal can be made to name them.
"""

from __future__ import annotations

import re
from collections.abc import Iterable, Mapping
from pathlib import Path
from typing import Any

#: An A1 reference in prose: a cell, or a range written with a colon, "to", "through" or a dash.
_A1 = re.compile(
    r"(?<![A-Za-z0-9$])\$?([A-Z]{1,3})\$?([1-9]\d{0,6})"
    r"(?:\s*(?::|\bto\b|\bthrough\b|–|-)\s*\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?(?![A-Za-z0-9])"
)
_ADDRESS = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$")
_COLUMNS = re.compile(r"\bcolumns?\s+([A-Z]{1,3})(?:\s*(?:,|and|to|through|–|-|:)\s*([A-Z]{1,3}))?(?![A-Za-z0-9])")
_ROWS = re.compile(r"\brows?\s+(?:from\s+)?(\d{1,7})(?:\s*(?:to|through|–|-|:)\s*(\d{1,7}))?", re.IGNORECASE)
#: A label shorter than this is too likely to occur in any goal to show the goal means that column.
MIN_LABEL_CHARACTERS = 3
#: How far a label may sit from the first answer cell: rows above it (a units row or a spacer between), columns left of it.
LABEL_ROWS_ABOVE, LABEL_COLUMNS_LEFT = 3, 3


def column_index(letters: str) -> int:
    index = 0
    for letter in letters.upper():
        index = index * 26 + ord(letter) - 64
    return index


def address_cells(addresses: str) -> list[tuple[int, int]]:
    """The (column, row) cells an ``addresses`` parameter names, in reading order: cells and first:last ranges joined by "|"."""
    cells = []
    for part in addresses.split("|"):
        match = _ADDRESS.match(part.strip().split("!")[-1])
        if not match:
            continue
        first_column, first_row = column_index(match[1]), int(match[2])
        last_column, last_row = (column_index(match[3]), int(match[4])) if match[3] else (first_column, first_row)
        cells += [
            (column, row)
            for row in range(min(first_row, last_row), max(first_row, last_row) + 1)
            for column in range(min(first_column, last_column), max(first_column, last_column) + 1)
        ]
    return cells


def mentioned_rectangles(text: str) -> list[tuple[int, int, int, int]]:
    """Every cell or range the text names, as (first column, first row, last column, last row)."""
    rectangles = []
    for match in _A1.finditer(text):
        first_column, first_row = column_index(match[1]), int(match[2])
        last_column, last_row = (column_index(match[3]), int(match[4])) if match[3] else (first_column, first_row)
        rectangles.append(
            (
                min(first_column, last_column),
                min(first_row, last_row),
                max(first_column, last_column),
                max(first_row, last_row),
            )
        )
    return rectangles


def mentioned_columns_and_rows(text: str) -> tuple[set[int], list[tuple[int, int]]]:
    """The columns a text names as "column D" (or "columns D and E", "columns D to F") and the row spans it names as
    "row 3" or "rows 1 through 83"."""
    columns = set()
    for match in _COLUMNS.finditer(text):
        first = column_index(match[1])
        last = column_index(match[2]) if match[2] else first
        columns |= (
            set(range(min(first, last), max(first, last) + 1))
            if "and" not in match[0] and "," not in match[0]
            else {first, last}
        )
    rows = [(int(match[1]), int(match[2] or match[1])) for match in _ROWS.finditer(text)]
    return columns, [(min(first, last), max(first, last)) for first, last in rows]


def _normalized(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text)).strip().strip(":").strip().casefold()


def _sheet_grids(
    workbook_path: Path, sheets: Iterable[str] | None, max_column: int, max_row: int
) -> dict[str, dict[tuple[int, int], Any]]:
    """The non-empty values of columns 1..max_column, rows 1..max_row, of each candidate sheet, by (column, row).

    Read-only, so a workbook merging whole rows costs what its cells cost rather than one object per merged cell.
    """
    from openpyxl import load_workbook

    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        wanted = {name.strip().casefold() for name in sheets} if sheets is not None else None
        grids = {}
        for worksheet in workbook.worksheets:
            if wanted is not None and worksheet.title.strip().casefold() not in wanted:
                continue
            grid = {}
            for row_index, row in enumerate(
                worksheet.iter_rows(min_row=1, max_row=max_row, max_col=max_column, values_only=True), start=1
            ):
                for column_index_, value in enumerate(row, start=1):
                    if value is not None and str(value).strip():
                        grid[(column_index_, row_index)] = value
            grids[worksheet.title] = grid
        return grids
    finally:
        workbook.close()


def _place_is_fixed(
    goal: str, cells: list[tuple[int, int]], grids: Mapping[str, Mapping[tuple[int, int], Any]]
) -> bool:
    first_column, first_row = min(column for column, _ in cells), min(row for _, row in cells)
    if any(
        left <= first_column <= right and top <= first_row <= bottom
        for left, top, right, bottom in mentioned_rectangles(goal)
    ):
        return True
    columns, rows = mentioned_columns_and_rows(goal)
    if {column for column, _ in cells} <= columns and any(top <= first_row <= bottom for top, bottom in rows):
        return True
    wanted = _normalized(goal)
    for grid in grids.values():
        if any(cell in grid for cell in cells):
            return True
        labelled = True
        for column in sorted({column for column, _ in cells}):
            top = min(row for column_, row in cells if column_ == column)
            above = next(
                (
                    grid[(column, row)]
                    for row in range(top - 1, max(0, top - 1 - LABEL_ROWS_ABOVE), -1)
                    if (column, row) in grid
                ),
                None,
            )
            left = next(
                (
                    grid[(left_column, top)]
                    for left_column in range(column - 1, max(0, column - 1 - LABEL_COLUMNS_LEFT), -1)
                    if (left_column, top) in grid
                ),
                None,
            )
            labels = [_normalized(label) for label in (above, left) if isinstance(label, str)]
            if not any(len(label) >= MIN_LABEL_CHARACTERS and label in wanted for label in labels):
                labelled = False
                break
        if labelled:
            return True
    return False


def answer_location_findings(task_spec: Any, workbook_path: Path) -> list[dict[str, str]]:
    """One ``{problem, evidence}`` per computed-answer rule whose goal leaves the answer's cells to the policy."""
    findings = []
    for goal in task_spec.goals:
        for rule in goal.rules:
            if not rule.rule_name.startswith("excel_answer_"):
                continue
            cells = address_cells(str(rule.params.get("addresses", "")))
            if not cells:
                continue
            sheet = rule.params.get("sheet")
            sheets = [name for name in str(sheet).split("|") if name.strip()] if sheet else None
            grids = _sheet_grids(
                workbook_path, sheets, max(column for column, _ in cells), max(row for _, row in cells)
            )
            if _place_is_fixed(goal.instruction_clause, cells, grids):
                continue
            addresses = rule.params["addresses"]
            findings.append(
                {
                    "problem": f"{rule.rule_id}: the goal does not say where its answer goes. {rule.rule_name} reads "
                    f"it only from {addresses}{f' on {sheet}' if sheet else ''}, which are empty in the file and carry "
                    f"no label the goal quotes, so a policy writing the right values in another reasonable place "
                    f"scores 0.",
                    "evidence": f"Goal: {goal.instruction_clause!r}. Answer cells: {addresses}.",
                }
            )
    return findings
