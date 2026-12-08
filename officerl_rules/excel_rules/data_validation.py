#!/usr/bin/env python3
"""Excel data-validation rules.

A validation is stored either as a ``dataValidation`` of the worksheet or, as
Excel writes one whose list comes from another sheet, as an
``x14:dataValidation`` in the worksheet's extension list, whose range is an
``xm:sqref`` child rather than an attribute. The rules read both.
"""

from __future__ import annotations

import datetime
import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Callable

from ..models import RuleDefinition
from ..ooxml import (
    OpenXmlPackage,
    descendants,
    finite_float_text,
    first_child,
    text_of_xml,
    unqualified_attr,
)
from ..rules_common import RuleSpec, norm_key
from .excel_dom import (
    CELL_NAME_RE,
    DEFINED_NAME_RE,
    excel_cell_coordinates,
    excel_defined_name_text,
    excel_expand_refs,
    excel_ref_key,
    excel_ref_rectangles,
    excel_serial_of_date,
    excel_shift_formula,
    excel_sqref_covers,
    sheets,
    text_matches,
    text_value,
)


# ---------------------------------------------------------------------------
# Where a validation applies
# ---------------------------------------------------------------------------


def validation_sqref(validation: ET.Element) -> str:
    """The cells one validation applies to, from its attribute or its ``xm:sqref`` child."""
    return unqualified_attr(validation, "sqref", "") or text_of_xml(
        first_child(validation, "sqref")
    ).strip()


def validations_hold(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[str, ET.Element], bool],
) -> bool:
    """Whether the cells a rule addresses are validated the way ``holds`` asks.

    ``holds`` is asked of each validation on each selected sheet
    (:func:`~.excel_dom.sheets`, so ``|`` offers several names and no
    ``sheet`` selects every sheet), with the sheet's name. A cell keeps one
    validation: where several listed validations cover it, LibreOffice keeps
    the last one listed, and which one Excel keeps is not known, so a cell
    covered both by a validation ``holds`` answers for and by one it does
    not answer for is validated neither way. With an ``address`` the
    validations it holds for have to cover every cell of it between them
    (:func:`~.excel_dom.excel_sqref_covers`) and none it does not hold for
    may reach it: the same setting listed in another order, or saved as two
    validations, is still that setting on each cell asked about. A single
    cell may sit inside a larger validated range; a range has to be the
    validated range exactly, cell for cell. Without an address, one cell
    anywhere on the sheet that only validations it holds for cover is
    enough.
    """
    address = text_value(rule, "address")
    exactly = len(excel_expand_refs(address, max_cells=1)) != 1
    for sheet in sheets(doc, rule):
        passing: list[str] = []
        failing: list[str] = []
        for validation in descendants(doc.excel_sheet_root(sheet), "dataValidation"):
            areas = validation_sqref(validation)
            if excel_ref_rectangles(areas):
                (passing if holds(sheet, validation) else failing).append(areas)
        overridden = " ".join(failing)
        if address:
            if excel_sqref_covers(" ".join(passing), address, exactly=exactly) and not areas_meet(
                excel_ref_rectangles(overridden) or [], excel_ref_rectangles(address) or []
            ):
                return True
        elif any(not excel_sqref_covers(overridden, area) for areas in passing for area in areas.split()):
            return True
    return False


def areas_meet(
    first: list[tuple[int, int, int, int]],
    second: list[tuple[int, int, int, int]],
) -> bool:
    """Whether an area of one list shares a cell with an area of the other (see :func:`~.excel_dom.excel_ref_rectangles`)."""
    return any(
        a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]
        for a in first
        for b in second
    )


def switched_on(validation: ET.Element, name: str) -> bool:
    """Whether a validation's boolean attribute is on; the schema's default is off."""
    return unqualified_attr(validation, name, "").lower() in ("1", "true")


def takes_effect(validation: ET.Element) -> bool:
    """Whether a validation restricts what the cell takes, or a list one offers its list.

    With ``showErrorMessage`` off neither Excel nor LibreOffice stops an
    entry the validation rejects, so the validation restricts nothing; their
    dialogs tick the alert by default and write it out, while ``openpyxl``
    leaves it off unless told otherwise. A list validation is a drop-down
    first: the cell offers its list whether or not the alert is on, so it
    takes effect while its arrow is shown, which ``showDropDown`` on -- the
    schema's inverted name for LibreOffice's "Show selection list" unticked
    -- hides.
    """
    if unqualified_attr(validation, "type", "") == "list":
        return not switched_on(validation, "showDropDown")
    return switched_on(validation, "showErrorMessage")


# ---------------------------------------------------------------------------
# Validation kind and formula
# ---------------------------------------------------------------------------


def check_excel_data_validation_kind(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a validation's type and optional operator.

    A validation stating no operator compares with ``between``, the schema
    default, which is why ``openpyxl`` and Excel both leave it out for one.
    Only a validation that takes effect (:func:`takes_effect`) answers.
    """
    expected_type = text_value(rule, "expected_type")
    expected_operator = text_value(rule, "expected_operator")
    if not expected_type and not expected_operator:
        return False
    return validations_hold(
        doc,
        rule,
        lambda _sheet, validation: takes_effect(validation)
        and (
            not expected_type
            or unqualified_attr(validation, "type", "") == expected_type
        )
        and (
            not expected_operator
            or (unqualified_attr(validation, "operator", "") or "between") == expected_operator
        ),
    )


def check_excel_data_validation_formula(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check formula1 or formula2 on a selected data validation.

    The formula is compared whole (:func:`formula_matches`): a longer source
    range, another cell or a list with an item added is a different source,
    and the spelling a task gives in the formula bar's form -- a leading
    ``=``, quotes around a sheet name -- is the stored one. The formula is
    compared as each validated cell reads it (:class:`FormulaReading`), so a
    relative reference, which moves from cell to cell, is not the anchored
    one a task states, unless the cells asked about never move it. A task stating a
    single plain choice asks for a drop-down that offers it
    (:func:`offers_choice`). A bound of a validation comparing numbers --
    whole, decimal, date, time or text length -- is also compared by the
    number it comes to (:func:`bound_value`), so a date bound stored as the
    serial ``45292``, as LibreOffice's and Excel's dialogs store a typed date,
    is the ``DATE(2024,1,1)`` a task states; a workbook counting its dates
    from 1904 stores that day as ``43830``. Only a validation that takes
    effect (:func:`takes_effect`) answers.
    """
    expected = text_value(rule, "expected_formula")
    formula_index = rule.params.get("formula_index", 1)
    if not expected or formula_index not in (1, 2):
        return False
    child_name = f"formula{formula_index}"

    address = text_value(rule, "address")
    date1904 = doc._excel_date1904()

    def holds(sheet: str, validation: ET.Element) -> bool:
        if not takes_effect(validation):
            return False
        stored = text_of_xml(first_child(validation, child_name))
        reading = FormulaReading(validation_sqref(validation), address)
        return (
            formula_matches(doc, sheet, stored, expected, reading)
            or (
                unqualified_attr(validation, "type", "") == "list"
                and offers_choice(doc, sheet, stored, expected, reading)
            )
            or (
                unqualified_attr(validation, "type", "") in NUMERIC_VALIDATION_TYPES
                and bounds_equal(stored, expected, date1904)
            )
        )

    return validations_hold(doc, rule, holds)


NUMERIC_VALIDATION_TYPES = ("whole", "decimal", "date", "time", "textLength")
"""The validation types whose formulas are bounds a number is compared with."""


BOUND_TERM = re.compile(
    r"(?P<number>-?[0-9]*\.?[0-9]+(?:[eE][+-]?[0-9]+)?)"
    r"|(?P<function>DATE|TIME)\(\s*(?P<a>-?\d+)\s*,\s*(?P<b>-?\d+)\s*,\s*(?P<c>-?\d+)\s*\)"
    r'|(?P<parse>DATEVALUE|TIMEVALUE)\(\s*"(?P<text>[^"]*)"\s*\)',
    re.IGNORECASE,
)
"""One constant term of a bound: a number, a ``DATE`` or ``TIME`` call of
three whole numbers, or a ``DATEVALUE`` or ``TIMEVALUE`` of a text."""
BOUND_PLUS = re.compile(r"(?<![0-9.][eE])\+")
"""A plus sign joining two terms of a bound, not the sign of an exponent (``1E+2``)."""

ISO_DATE_TEXT = re.compile(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})")
TIME_TEXT = re.compile(r"(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?")


def date_serial(year: int, month: int, day: int, date1904: bool = False) -> float | None:
    """The serial ``DATE(year, month, day)`` returns, or None off the calendar.

    As in Excel, a year below 1900 is counted from 1900, and a month or day
    beyond its range carries into the next year or month. The serial counts
    from the start of the workbook's date system
    (:func:`~.excel_dom.excel_serial_of_date`), which has no day before it.
    """
    if 0 <= year < 1900:
        year += 1900
    year += (month - 1) // 12
    month = (month - 1) % 12 + 1
    try:
        date = datetime.date(year, month, 1) + datetime.timedelta(days=day - 1)
    except (OverflowError, ValueError):
        return None
    serial = excel_serial_of_date(date, date1904)
    return float(serial) if serial >= 0 else None


def time_serial(hours: int, minutes: int, seconds: int) -> float:
    """The fraction of a day ``TIME(hours, minutes, seconds)`` returns."""
    return (hours * 3600 + minutes * 60 + seconds) % 86400 / 86400


def bound_term_value(match: re.Match[str], date1904: bool = False) -> float | None:
    """The number one :data:`BOUND_TERM` comes to, or None for one off the calendar.

    A date is counted in the workbook's date system, 1904 when ``date1904``.
    """
    if match.group("number"):
        return finite_float_text(match.group("number"))
    if match.group("function"):
        a, b, c = (int(match.group(name)) for name in ("a", "b", "c"))
        if match.group("function").upper() == "DATE":
            return date_serial(a, b, c, date1904)
        return time_serial(a, b, c) if min(a, b, c) >= 0 else None
    text = match.group("text").strip()
    if match.group("parse").upper() == "DATEVALUE":
        date = ISO_DATE_TEXT.fullmatch(text)
        return date_serial(*(int(part) for part in date.groups()), date1904) if date else None
    time = TIME_TEXT.fullmatch(text)
    return time_serial(*(int(part or 0) for part in time.groups())) if time else None


def bound_value(formula: str, date1904: bool = False) -> float | None:
    """The number a validation bound comes to, or None when it is not a constant.

    A bound is a sum of constant terms (:data:`BOUND_TERM`) after an optional
    leading ``=``, so ``DATE(2024,1,1)+TIME(9,0,0)`` is a moment. A bound
    reading cells or calling any other function is left to the whole
    comparison of its text.
    """
    text = formula.strip().lstrip("=").strip()
    if not text:
        return None
    total = 0.0
    for term in BOUND_PLUS.split(text):
        match = BOUND_TERM.fullmatch(term.strip())
        value = bound_term_value(match, date1904) if match else None
        if value is None:
            return None
        total += value
    return total


def bounds_equal(stored: str, expected: str, date1904: bool = False) -> bool:
    """Whether a stored bound and a stated one come to the same number, dates counted in
    the workbook's date system."""
    stored_value, expected_value = bound_value(stored, date1904), bound_value(expected, date1904)
    return (
        stored_value is not None
        and expected_value is not None
        and math.isclose(stored_value, expected_value, rel_tol=1e-9, abs_tol=1e-9)
    )


def list_items(formula: str, *, quoted: bool = True) -> list[str] | None:
    """The choices a literal list states, or None when the formula is not one.

    A list typed into the Source box is stored as one quoted string of
    comma-separated choices, and a stored formula without the quotes is a
    reference or a name. A task may state a list without them, so with
    ``quoted`` off an expectation made of plain words is read as one too.
    """
    text = formula.strip().lstrip("=").strip()
    if len(text) >= 2 and text.startswith('"') and text.endswith('"'):
        text = text[1:-1]
    elif quoted or any(char in text for char in "!()$:\""):
        return None
    return [item.strip() for item in text.split(",")]


def is_bare_name(text: str) -> bool:
    """Whether a validation source is spelled as a defined name, not a cell.

    A name may start with any letter, so ``部门列表`` is one, while ``B2`` or
    ``R1C1`` is a cell's address however it is spelled
    (:data:`~.excel_dom.DEFINED_NAME_RE`, :data:`~.excel_dom.CELL_NAME_RE`).
    """
    return bool(DEFINED_NAME_RE.fullmatch(text)) and not CELL_NAME_RE.fullmatch(text)


def referenced_items(doc: OpenXmlPackage, sheet: str, formula: str) -> list[str] | None:
    """The choices a list validation reads from the cells its source names.

    The source is a range, on this sheet or another, or a defined name for
    one. A whole column or row (``Lists!$A:$A``), or a range too large to
    visit cell by cell, offers the cells the sheet stores inside it, in
    order down the column or along the row. Blank cells offer nothing and
    are left out. None means the source is not a range the rule can read.
    """
    text = formula.strip().lstrip("=").strip()
    if is_bare_name(text):
        text = excel_defined_name_text(doc, sheet, text).strip().lstrip("=")
    prefix, bang, body = text.rpartition("!")
    source = prefix.strip("'").replace("''", "'") if bang else sheet
    if doc.excel_sheet_root(source) is None:
        return None
    cells = excel_expand_refs(body)
    if not cells:
        areas = excel_ref_rectangles(body)
        if areas is None or len(areas) != 1:
            return None
        left, top, right, bottom = areas[0]
        stored = [
            (row, column, address)
            for address in doc.excel_cell_index(source)
            for column, row in [excel_cell_coordinates(address)]
            if left <= column <= right and top <= row <= bottom
        ]
        cells = [address for _row, _column, address in sorted(stored)]
    return [
        value
        for value in (doc.excel_cell_raw_text(source, address).strip() for address in cells)
        if value
    ]


def _resolved_ref(doc: OpenXmlPackage, sheet: str, value: str) -> str:
    """A validation source as a reference, resolving a bare defined name to its region.

    ``=ProductList`` and the ``Sheet1!$A$1:$A$3`` it points at are the same
    drop-down, so a bare name is replaced by its definition before the two
    sides are compared as reference keys.
    """
    text = value.strip().lstrip("=").strip()
    if is_bare_name(text):
        resolved = excel_defined_name_text(doc, sheet, text).strip().lstrip("=").strip()
        if resolved:
            return resolved
    return text


SHEETLESS_REFERENCE = re.compile(
    r"\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r"|\$?\d+:\$?\d+"
)
"""A cell, a range, whole columns or whole rows, written without a sheet."""


def _sheet_qualified(sheet: str, reference: str) -> str:
    """A validation source naming no sheet, as the reference to its own sheet it is.

    Excel stores a source range on the validation's own sheet without the
    sheet's name (``$A$2:$A$4``), while a task or another writer may name
    it (``Sheet1!$A$2:$A$4``); both are the same cells. Anything but a bare
    reference is returned as it is.
    """
    if SHEETLESS_REFERENCE.fullmatch(reference.strip()):
        return f"{sheet}!{reference.strip()}"
    return reference


class FormulaReading:
    """The cells a validation's formula is read at, and the cell each side is written for.

    A relative reference in a validation formula is written for the top-left
    cell of the validated range and moves with each other cell, as a filled
    formula does, while an anchored part stays put; Excel and LibreOffice
    both test each cell with the formula moved to it. The stored formula is
    written for the top-left of its own range, and a task's for the top-left
    of the range it asks about, or of the stored range when it names none.
    Both are read at the corners of each validated area the task asks about:
    a reference moves in a straight line with the cell, so two formulas that
    read the same cells at both ends of an area read the same cells all
    through it, and a single cell, or a range a reference never moves along,
    reads the same whether that reference is anchored or not. Without a
    readable range both are read in place, which leaves anchoring aside.
    """

    def __init__(self, cells: str = "", asked: str = "") -> None:
        stored = excel_ref_rectangles(cells) or []
        wanted = (excel_ref_rectangles(asked) or []) if asked else stored
        region = [
            (max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3]))
            for a in stored
            for b in wanted
            if max(a[0], b[0]) <= min(a[2], b[2]) and max(a[1], b[1]) <= min(a[3], b[3])
        ] or stored
        self.stored_origin = _top_left(stored)
        self.stated_origin = _top_left(wanted) if wanted else self.stored_origin
        self.points = sorted(
            {corner for area in region for corner in ((area[0], area[1]), (area[2], area[3]))}
        ) or [self.stored_origin]

    def stored(self, formula: str) -> list[str]:
        """The stored formula as each cell read reads it."""
        return self._moved(formula, self.stored_origin)

    def stated(self, formula: str) -> list[str]:
        """The task's formula as each cell read reads it."""
        return self._moved(formula, self.stated_origin)

    def _moved(self, formula: str, origin: tuple[int, int]) -> list[str]:
        return [
            excel_shift_formula(formula, column - origin[0], row - origin[1])
            for column, row in self.points
        ]


def _top_left(areas: list[tuple[int, int, int, int]]) -> tuple[int, int]:
    """The top-left cell of a list of areas, as ``(column, row)``; A1 for none."""
    if not areas:
        return (1, 1)
    return (min(area[0] for area in areas), min(area[1] for area in areas))


def _referenced_choices(
    doc: OpenXmlPackage, sheet: str, stored: str, reading: FormulaReading
) -> list[str] | None:
    """The choices a list validation's source range offers every cell it is read at.

    A relative source moves with the cell, so a range that offers other cells
    further down offers no one list, and is read as None.
    """
    sources = reading.stored(stored)
    if len({excel_ref_key(source) for source in sources}) != 1:
        return None
    return referenced_items(doc, sheet, sources[0])


def formula_matches(
    doc: OpenXmlPackage,
    sheet: str,
    stored: str,
    expected: str,
    reading: FormulaReading | None = None,
) -> bool:
    """Whether a validation's stored formula is the one a task stated.

    References and names are compared as :func:`~.excel_dom.excel_ref_key`
    keys, whole, as each cell of ``reading`` reads them (:class:`FormulaReading`),
    so anchoring matters exactly where it moves a reference; a bare defined
    name is first resolved to the region it stands for, so a stated region
    matches a stored name and the other way round, and a reference naming no
    sheet is read as one to the validation's own sheet (:func:`_sheet_qualified`).
    A stated list of choices is also met by a source range whose cells hold
    exactly those choices in that order, which is the same drop-down.
    """
    if not stored.strip():
        return False
    reading = reading or FormulaReading()
    stored_reads = reading.stored(_sheet_qualified(sheet, _resolved_ref(doc, sheet, stored)))
    stated_reads = reading.stated(_sheet_qualified(sheet, _resolved_ref(doc, sheet, expected)))
    if [excel_ref_key(text) for text in stored_reads] == [excel_ref_key(text) for text in stated_reads]:
        return True
    wanted = list_items(expected, quoted=False)
    if wanted is None:
        return False
    offered = list_items(stored)
    if offered is None:
        offered = _referenced_choices(doc, sheet, stored, reading)
    return offered is not None and [norm_key(item) for item in offered] == [
        norm_key(item) for item in wanted
    ]


def offers_choice(
    doc: OpenXmlPackage,
    sheet: str,
    stored: str,
    expected: str,
    reading: FormulaReading | None = None,
) -> bool:
    """Whether a list validation offers the one choice a task stated.

    A single plain choice is not a whole list anyone asks for: a task naming
    one choice asks that the drop-down offer it, among whatever else it
    offers, and the choice has to be one of the items whole. A quoted list, a
    stated formula (a leading ``=``), a cell address or a defined name of the
    workbook is still compared whole by :func:`formula_matches`.
    """
    text = expected.strip()
    wanted = list_items(text, quoted=False)
    if (
        text.startswith(("=", '"'))
        or wanted is None
        or len(wanted) != 1
        or not wanted[0]
        or re.fullmatch(r"[A-Za-z]{1,3}\d+", wanted[0])
        or excel_defined_name_text(doc, sheet, wanted[0])
    ):
        return False
    offered = list_items(stored)
    if offered is None:
        offered = _referenced_choices(doc, sheet, stored, reading or FormulaReading())
    return offered is not None and norm_key(wanted[0]) in {norm_key(item) for item in offered}


# ---------------------------------------------------------------------------
# Error alert, input prompt, and blank
# ---------------------------------------------------------------------------


def check_excel_data_validation_error(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a validation's error message and optional error style.

    The message and the style are stored whether or not the alert is
    switched on, and with ``showErrorMessage`` off Excel shows no alert and
    accepts any entry, so the switch is asserted as well, as the prompt rule
    asserts its own. ``openpyxl`` leaves it off unless told otherwise.
    """
    expected_message = text_value(rule, "expected_message")
    expected_style = text_value(rule, "expected_style")
    if not expected_message:
        return False
    return validations_hold(
        doc,
        rule,
        lambda _sheet, validation: switched_on(validation, "showErrorMessage")
        and text_matches(unqualified_attr(validation, "error", ""), expected_message)
        and (
            not expected_style
            or unqualified_attr(validation, "errorStyle", "stop")
            == expected_style
        ),
    )


def check_excel_data_validation_prompt(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the input message a data validation shows before a cell is typed in.

    The message and the title are stored on the validation whether or not the
    box is switched on, so the switch is asserted as well: a task asking for a
    prompt is asking for one the student will see.
    """
    expected_message = text_value(rule, "expected_message")
    expected_title = text_value(rule, "expected_title")
    if not expected_message and not expected_title:
        return False
    return validations_hold(
        doc,
        rule,
        lambda _sheet, validation: switched_on(validation, "showInputMessage")
        and (
            not expected_message
            or text_matches(
                unqualified_attr(validation, "prompt", ""),
                expected_message,
            )
        )
        and (
            not expected_title
            or text_matches(
                unqualified_attr(validation, "promptTitle", ""),
                expected_title,
            )
        ),
    )


def check_excel_data_validation_allow_blank(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Whether a data validation lets a cell be left empty.

    Excel ticks "ignore blank" by default and writes the attribute out, so a
    validation that states nothing is one written by something other than
    Excel and is read as not ignoring blanks. Without an address, ignoring
    blanks is asked of one validated cell on the worksheet
    (:func:`validations_hold`), and not ignoring them of every validation
    there, so a second validation still ignoring blanks does not answer, and
    neither does a worksheet with none.
    """
    expected = rule.params.get("expected_allow_blank")
    if type(expected) is not bool:
        return False

    def allows_blank(validation: ET.Element) -> bool:
        return switched_on(validation, "allowBlank")

    if not expected and not text_value(rule, "address"):
        found = [
            validation
            for sheet in sheets(doc, rule)
            for validation in descendants(doc.excel_sheet_root(sheet), "dataValidation")
        ]
        return bool(found) and not any(allows_blank(validation) for validation in found)
    return validations_hold(
        doc,
        rule,
        lambda _sheet, validation: allows_blank(validation) == expected,
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_data_validation_kind", check_excel_data_validation_kind),
    RuleSpec("excel_data_validation_prompt", check_excel_data_validation_prompt),
    RuleSpec(
        "excel_data_validation_allow_blank",
        check_excel_data_validation_allow_blank,
    ),
    RuleSpec("excel_data_validation_formula", check_excel_data_validation_formula),
    RuleSpec("excel_data_validation_error", check_excel_data_validation_error),
]
