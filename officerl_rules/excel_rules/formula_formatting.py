#!/usr/bin/env python3
"""What a worksheet cell computes and how it is painted.

Every rule here is scoped by ``sheet``, which offers alternative spellings
separated by ``|`` and selects each worksheet it names, or every worksheet in
the workbook when it is omitted; the rule is satisfied when one selected
worksheet satisfies it. ``addresses`` names the cells inside a worksheet, as
A1 addresses or ranges separated by ``|``, and every named cell has to satisfy
a cell rule.

The conditional-format rules share one selector. ``applies_to`` names cells
the format has to paint, ``rule_kind`` names the condition it tests,
``operator`` and ``formulas`` state that condition's comparison and its
formula text, and ``rank`` states how many cells a top or bottom rule keeps,
or what percentage of them for the ``_percent`` kinds.
Each rule then asserts one thing about what the format paints -- its fill
colour, its font colour, its pattern, its border, its icon set -- so a task
that asks for a fill and a font states two rules.

Colours are compared as sRGB values: a colour recorded as a theme index or a
palette index is resolved through the theme and palette the workbook uses,
with its tint applied, so a comparison is always between the colours a reader
sees. Text is compared with whitespace removed and case ignored, and a number
format additionally with the backslashes and quotation marks that only escape
a character which would print as itself anyway.
"""
from __future__ import annotations

import math
import re
import weakref
import xml.etree.ElementTree as ET
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    EXCEL_MAX_COLUMN,
    X14_NS,
    EXCEL_MAX_ROW,
    Compare,
    OpenXmlPackage,
    child_elements,
    descendants,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    text_of_xml,
    unqualified_attr,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    excel_number_format_sections,
    excel_number_format_skeleton,
    number_format_key,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    stated_choice,
    compare_color,
    compare_count,
    compare_font,
    norm_key,
    spreadsheet_color_rgb,
)
from .excel_dom import (
    BORDER_SIDES,
    BORDER_STYLED_SIDES,
    FORMAT_COLORS,
    NUMBER_FORMAT_KINDS,
    NUMBER_FORMAT_SECTIONS,
    REFERENCE_ANCHORINGS,
    FormulaCall,
    addresses,
    choice,
    comparison_if_allowed,
    excel_address_from_coordinates,
    excel_border_line_drawn,
    excel_border_named_sides,
    excel_border_side_name,
    excel_cell_border_element,
    excel_cell_coordinates,
    excel_cell_font,
    excel_cell_fonts,
    excel_cell_kept,
    excel_cell_number_format,
    excel_cell_runs,
    excel_cell_xf,
    excel_column_index,
    excel_currency_symbol_key,
    excel_default_font,
    excel_direct_relationship_paths,
    excel_dxf,
    excel_format_code_alternatives,
    excel_formula_calls,
    excel_formula_code,
    excel_formula_references,
    excel_function_name_key,
    excel_is_reference,
    excel_number_format_color,
    excel_number_format_currency,
    excel_number_format_decimals,
    excel_number_format_groups_thousands,
    excel_number_format_integer_digits,
    excel_number_format_kind,
    excel_number_format_literals,
    excel_ref_key,
    excel_reference_anchoring,
    excel_reference_body,
    excel_reference_sheet,
    excel_references_match,
    excel_shift_formula,
    excel_sqref_contains,
    excel_stored_values_equal,
    excel_values_match,
    on_selected_sheets,
    relation,
    seed_sheet_name,
    selected_sheet,
    sheets,
    text_matches,
    text_value,
    texts,
    theme_color_rgb,
    theme_color_slot,
)
from .cell import EDGE_NEIGHBOURS, drawn_cells, edge_lines, is_set
from collections.abc import Callable, Iterator, Sequence

# A conditional format states its condition as a ``cfRule`` type, and two of
# those types carry flags that turn the condition around: ``top10`` keeps the
# lowest values when ``bottom`` is set and counts ``rank`` as a percentage of
# the cells when ``percent`` is set, and ``aboveAverage`` keeps the values
# below the average when ``aboveAverage`` is cleared. Each entry names the
# type and the value every one of its flags has to take.
RULE_KINDS: dict[str, tuple[str, tuple[tuple[str, bool], ...]]] = {
    "cell_value": ("cellIs", ()),
    "expression": ("expression", ()),
    "contains_text": ("containsText", ()),
    "not_contains_text": ("notContainsText", ()),
    "begins_with": ("beginsWith", ()),
    "ends_with": ("endsWith", ()),
    "contains_errors": ("containsErrors", ()),
    "duplicate_values": ("duplicateValues", ()),
    "unique_values": ("uniqueValues", ()),
    "time_period": ("timePeriod", ()),
    "top_rank": ("top10", (("bottom", False), ("percent", False))),
    "bottom_rank": ("top10", (("bottom", True), ("percent", False))),
    "top_rank_percent": ("top10", (("bottom", False), ("percent", True))),
    "bottom_rank_percent": ("top10", (("bottom", True), ("percent", True))),
    "above_average": ("aboveAverage", (("aboveAverage", True),)),
    "below_average": ("aboveAverage", (("aboveAverage", False),)),
    "data_bar": ("dataBar", ()),
    "color_scale": ("colorScale", ()),
    "icon_set": ("iconSet", ()),
}
RULE_KIND_FLAG_DEFAULTS: dict[str, str] = {"bottom": "0", "percent": "0", "aboveAverage": "1"}
OPERATORS = (
    "lessThan",
    "lessThanOrEqual",
    "equal",
    "notEqual",
    "greaterThanOrEqual",
    "greaterThan",
    "between",
    "notBetween",
    "containsText",
    "notContains",
    "beginsWith",
    "endsWith",
)
ICON_SETS = (
    "3Arrows",
    "3ArrowsGray",
    "3Flags",
    "3TrafficLights1",
    "3TrafficLights2",
    "3Signs",
    "3Symbols",
    "3Symbols2",
    "3Stars",
    "3Triangles",
    "4Arrows",
    "4ArrowsGray",
    "4RedToBlack",
    "4Rating",
    "4TrafficLights",
    "5Arrows",
    "5ArrowsGray",
    "5Quarters",
    "5Rating",
    "5Boxes",
)
# The cell style every cell starts with, which a task asking for "a cell
# style" is asking the student to replace. A cell naming no style at all is
# using it too.
DEFAULT_CELL_STYLES = ("", "normal", "常规")


BUILTIN_CELL_STYLE_NAMES: dict[int, tuple[str, ...]] = {
    0: ("Normal", "常规"),
    3: ("Comma", "千位分隔"),
    4: ("Currency", "货币"),
    5: ("Percent", "百分比"),
    6: ("Comma [0]", "千位分隔[0]"),
    7: ("Currency [0]", "货币[0]"),
    8: ("Hyperlink", "超链接"),
    9: ("Followed Hyperlink", "已访问的超链接"),
    10: ("Note", "注释"),
    11: ("Warning Text", "警告文本"),
    12: ("Emphasis 1",),
    13: ("Emphasis 2",),
    14: ("Emphasis 3",),
    15: ("Title", "标题"),
    16: ("Heading 1", "Headline 1", "标题 1"),
    17: ("Heading 2", "Headline 2", "标题 2"),
    18: ("Heading 3", "Headline 3", "标题 3"),
    19: ("Heading 4", "Headline 4", "标题 4"),
    20: ("Input", "输入"),
    21: ("Output", "输出"),
    22: ("Calculation", "计算"),
    23: ("Check Cell", "检查单元格"),
    24: ("Linked Cell", "链接单元格"),
    25: ("Total", "汇总"),
    26: ("Good", "好"),
    27: ("Bad", "差"),
    28: ("Neutral", "适中"),
    # Each accent colour has four built-in styles from id 29 on, four ids
    # apiece: the plain accent, then its 20%, 40% and 60% tints.
    **{
        25 + 4 * number: (f"Accent{number}", f"强调文字颜色 {number}", f"着色 {number}")
        for number in range(1, 7)
    },
    **{
        25 + 4 * number + offset: (
            f"{share}% - Accent{number}",
            f"{share}% - 强调文字颜色 {number}",
            f"{share}% - 着色 {number}",
        )
        for number in range(1, 7)
        for offset, share in enumerate((20, 40, 60), start=1)
    },
    53: ("Explanatory Text", "解释性文本"),
}
"""The names a built-in cell style goes by, keyed by ``cellStyle@builtinId``.

A built-in style is identified by its id; ``name`` is only the label the
saving application showed, which Excel localises (a Chinese build writes
``标题`` for Title and has renamed the accent styles between versions) and
openpyxl spells its own way (``Headline 1``). Every one of these labels
names the same style.
"""


def stated_comparison(rule: RuleDefinition, name: str) -> Compare | None:
    """A comparison parameter, equality when the rule leaves it out, or None when it names no comparison.

    A comparison the rule spells as no :class:`~..ooxml.Compare` says nothing
    a selection can be held to, so the rule answers neither it nor its
    negation, rather than failing as a fault of the scorer.
    """
    return comparison_if_allowed(rule, name, tuple(Compare))


# ---------------------------------------------------------------------------
# Cell formulas
# ---------------------------------------------------------------------------


def array_formulas(doc: OpenXmlPackage, sheet: str) -> list[ET.Element]:
    """The array formulas of one worksheet that compute more than one cell.

    Such a formula is written once, on the top-left cell of its range, with
    ``ref`` naming the whole range; the other cells of the range store only
    the value it gave them.
    """
    return [
        formula
        for formula in descendants(doc.excel_sheet_root(sheet), "f")
        if unqualified_attr(formula, "t", "") == "array"
        and ":" in unqualified_attr(formula, "ref", "")
    ]


def covering_array_formula(
    arrays: Sequence[ET.Element],
    address: str,
) -> ET.Element | None:
    """The multi-cell array formula whose range holds one cell, or None."""
    return next(
        (
            formula
            for formula in arrays
            if excel_sqref_contains(unqualified_attr(formula, "ref", ""), address)
        ),
        None,
    )


def cell_formula_text(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    arrays: Sequence[ET.Element],
) -> str:
    """The formula one cell computes with, or "" when it computes nothing.

    A cell inside a multi-cell array formula's range computes with that
    formula although it stores none of its own, so it reads as the array
    formula's text; ``arrays`` is :func:`array_formulas` of the worksheet,
    read once per selection rather than once per cell.
    """
    text = doc.excel_formula_text(sheet, address)
    if text:
        return text
    covering = covering_array_formula(arrays, address)
    return text_of_xml(covering) if covering is not None else ""


def check_excel_cell_formula_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether every listed cell computes its value with a formula.

    ``expected_present`` false asks for what Paste Values leaves behind, and is
    judged against the seed, the file the submission started from. It reads
    the worksheets on which the seed computes every listed cell with a formula,
    and on each of them every listed cell has to hold, as typed-in content
    rather than as a result (see :func:`holds_typed_value`), the value the
    seed's formula had cached there (:func:`excel_stored_values_equal`). A
    cell cleared or overwritten with another value was not pasted over, a
    worksheet the seed does not compute the cells on is not the one asked
    about, and without the seed, or without a cached result to paste, the
    negation fails.

    The rule reads the recalculated copy, because the negation needs the
    seed's cached results and so the seed resaved by LibreOffice. A cell
    computes its value only when its formula reads input (:func:`reads_input`),
    on the submission and on the seed alike: ``=1234+0``, ``=SUM(1234)`` or
    ``=ROUND(1234,0)`` shows a value typed in behind an ``=``, which a change
    to the data never moves, and so does ``=600``, or the ``TRUE()`` and
    ``#N/A`` LibreOffice imports a typed logical or error value as.
    """
    cells = addresses(rule)
    expected = rule.boolean("expected_present", default=True)
    if not cells or expected is None:
        return False
    if expected:
        return any(
            (formulas := formulas_of(doc, sheet, cells))
            and all(reads_input(formula) for formula in formulas)
            for sheet in sheets(doc, rule)
        )
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return False
    computed = [
        sheet
        for sheet in sheets(seed, rule)
        for arrays in (array_formulas(seed, sheet),)
        if all(
            (formula := cell_formula_text(seed, sheet, address, arrays))
            and reads_input(formula)
            for address in cells
        )
    ]
    return bool(computed) and all(
        doc.excel_sheet_path(sheet) is not None
        and all(
            holds_typed_value(doc, sheet, address, arrays)
            and (cached := seed.excel_cell_raw_text(sheet, address)) != ""
            and excel_stored_values_equal(doc.excel_cell_raw_text(sheet, address), cached)
            for address in cells
        )
        for sheet in computed
        for arrays in (array_formulas(doc, sheet),)
    )


def holds_typed_value(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    arrays: Sequence[ET.Element],
) -> bool:
    """Whether one cell holds a value that no formula computes.

    Any formula element makes the cell a computed one, whatever it states --
    a shared formula's follower, a data table's ``dataTable`` entry -- and so
    does lying inside a multi-cell array formula's range, except an ordinary
    formula that only restates a constant, which is how LibreOffice stores a
    typed logical or error value (:func:`restates_constant`). The value is
    what the cell stores; an empty cell holds none.
    """
    cell = doc.excel_cell(sheet, address)
    formula = first_child(cell, "f") if cell is not None else None
    return (
        cell is not None
        and (
            formula is None
            or (
                unqualified_attr(formula, "t", "normal") == "normal"
                and restates_constant(text_of_xml(formula))
            )
        )
        and covering_array_formula(arrays, address) is None
        and doc.excel_cell_raw_text(sheet, address) != ""
    )


CONSTANT_FORMULA = re.compile(
    r"(?:TRUE|FALSE)(?:\s*\(\s*\))?"
    r"|#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA)"
    r"|(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?(?:\s*%)*"
    r'|"(?:[^"]|"")*"',
    re.IGNORECASE,
)
"""A formula that is one constant and nothing else: a logical value, bare or
as a call of ``TRUE`` or ``FALSE``, the functions returning the logical
values; an error literal; a number, percent signs included; or a string
literal."""


def restates_constant(formula: str) -> bool:
    """Whether a formula's whole text only restates a constant (:data:`CONSTANT_FORMULA`).

    LibreOffice has no logical or error cell value of its own: it reads a
    typed ``TRUE`` from an xlsx file as the formula ``TRUE()`` and a typed
    ``#N/A`` as the formula ``#N/A``, and writes them back that way, so such
    a formula is the constant a user typed or pasted rather than a
    computation. A formula that is a number or a text typed after ``=``, such
    as ``=600`` or ``="abc"``, likewise computes nothing, also behind unary
    signs and parentheses (``=-(3.5)``). Anything else -- a reference, a
    function call, arithmetic on constants -- is a formula.
    """
    text = str(formula or "").strip().lstrip("=")
    while True:
        text = text.strip()
        if text[:1] in ("+", "-"):
            text = text[1:]
        elif text[:1] == "(" and text[-1:] == ")":
            text = text[1:-1]
        else:
            return bool(CONSTANT_FORMULA.fullmatch(text))


CONSTANT_CALLS = frozenset({"TRUE", "FALSE", "PI", "NA"})
"""The functions that take no argument and always return the same value."""

VOLATILE_CALLS = frozenset({"RAND", "RANDBETWEEN", "RANDARRAY", "NOW", "TODAY", "INDIRECT", "CELL", "INFO"})
"""The functions whose result changes each time the workbook computes, whatever their arguments."""

LINKING_CALLS = frozenset({"HYPERLINK"})
"""The functions that make the cell more than the value they return: ``HYPERLINK``
turns it into a link Excel and LibreOffice follow when it is clicked, which no
typed value does, whatever its arguments."""


def reads_input(formula: str) -> bool:
    """Whether a formula, or the text of one call inside it, computes from more than the constants typed into it.

    It does when it reads a cell, a range, a defined name or a table -- a
    reference, a name or a bracketed structured reference -- or calls a
    function that reads the workbook, the clock or the environment: one
    called with no argument, such as ``TODAY()`` or ``ROW()``, other than the
    constants ``TRUE()``, ``FALSE()``, ``PI()`` and ``NA()``, a random number,
    or ``INDIRECT``, ``CELL`` and ``INFO``, which read what their text
    arguments name. ``=SUM(210)``, ``=ROUND(3.14159,2)``, ``=1+2`` and
    ``=SUM(2.1E+2)`` read nothing: they show a value typed in behind an
    ``=``, which a change to the data never moves. A call of ``HYPERLINK``
    (:data:`LINKING_CALLS`) that is the whole text counts whatever it is
    given: ``=HYPERLINK("#Summary!A1","Back")`` makes a link no typed value
    makes, and both applications show it as the formula it is. Wrapped in
    another call it only hands that call its value, so
    ``=SUM(HYPERLINK("",1000))`` is the total 1000 typed in. The exponent of
    a number and the letters of an error literal such as ``#N/A`` are not
    names (:data:`FORMULA_NAME_TOKEN`).
    """
    source = str(formula or "").strip().lstrip("=")
    if "[" in excel_formula_code(source) or excel_formula_references(source):
        return True
    if any(name.upper() not in ("TRUE", "FALSE") for name in formula_names(source)):
        return True
    return any(
        call.name in VOLATILE_CALLS
        or (call.name in LINKING_CALLS and spans_formula(source, call))
        or (call.name not in CONSTANT_CALLS and not any(argument for argument in call.arguments))
        for call in excel_formula_calls(source)
    )


def spans_formula(formula: str, call: FormulaCall) -> bool:
    """Whether one call is the whole formula, the spaces around it and a leading ``=`` aside."""
    body = str(formula or "").lstrip("=")
    return call.start == len(body) - len(body.lstrip()) and call.end == len(body.rstrip())


def formula_contains(formula: str, value: str) -> bool:
    """Whether one expected text is part of what a formula computes with.

    A text literal is something the formula prints rather than runs, so a
    function or reference spelled inside one does not count. An expected
    text that quotes a literal itself is asking about that printed text, and
    is looked for in the formula as written. A logical constant is one value
    however it is spelled, so ``FALSE()`` -- how LibreOffice writes the
    ``FALSE`` a user typed -- reads as ``FALSE`` on both sides
    (:func:`logical_calls_as_constants`).
    """
    formula = logical_calls_as_constants(formula)
    value = logical_calls_as_constants(value)
    source = formula if '"' in value else excel_formula_code(formula)
    return text_matches(source, value)


LOGICAL_CALL_IN_FORMULA = re.compile(r"(?<![A-Za-z0-9_.$])(TRUE|FALSE)\s*\(\s*\)", re.IGNORECASE)
"""A call of ``TRUE`` or ``FALSE`` anywhere inside a formula."""


def logical_calls_as_constants(text: str) -> str:
    """One formula with every ``TRUE()`` and ``FALSE()`` call written as the constant it returns.

    The calls are found in the text with its string literals blanked
    (:func:`~.excel_dom.excel_formula_code`), so a literal that spells one is
    left as it was printed.
    """
    source = str(text or "")
    pieces: list[str] = []
    last = 0
    for match in LOGICAL_CALL_IN_FORMULA.finditer(excel_formula_code(source)):
        pieces.extend((source[last:match.start()], match.group(1)))
        last = match.end()
    pieces.append(source[last:])
    return "".join(pieces)


def check_excel_cell_formula_contains(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the text every listed cell's formula is written with.

    One expected text has to appear in every listed formula, so a task naming
    several alternative spellings of one formula is satisfied by the spelling
    the student used, and a task naming several functions is not satisfied by
    using each of them in a different cell.
    """
    expected = texts(rule, "expected_texts")
    return one_alternative_matches(doc, rule, expected, formula_contains)


FORMULA_KINDS = ("normal", "array", "dataTable")
"""How a cell computes, as ``f@t`` spells it. ``normal`` is the attribute
being absent, which is the ordinary formula a cell is given. ``shared`` is
not a kind of its own: it is how Excel stores an ordinary formula filled
across a range, which a user cannot tell apart from typing it into each
cell, so it reads as ``normal``."""


def check_excel_cell_formula_kind(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how every listed cell computes: as an ordinary formula, an array
    formula, or a what-if data table.

    An array formula entered over a range stores its type on the top-left
    cell only, but every cell of the range computes with it, so each of them
    answers ``array``.
    """
    cells = addresses(rule)
    expected = text_value(rule, "expected_kind")
    if not cells or expected not in FORMULA_KINDS:
        return False
    for sheet in sheets(doc, rule):
        arrays = array_formulas(doc, sheet)
        kinds = []
        for address in cells:
            formula = cell_formula_element(doc, sheet, address)
            if formula is None:
                formula = covering_array_formula(arrays, address)
            kinds.append(formula_kind(formula) if formula is not None else "")
        if all(kind == expected for kind in kinds):
            return True
    return False


def formula_kind(formula: ET.Element) -> str:
    """The kind one formula element computes as, in :data:`FORMULA_KINDS` terms."""
    stated = unqualified_attr(formula, "t", "")
    return {"shared": "normal"}.get(stated, stated) or "normal"


def cell_formula_element(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> ET.Element | None:
    """The formula element one cell computes with, or None when it holds none."""
    cell = doc.excel_cell(sheet, address)
    return first_child(cell, "f") if cell is not None else None


def formulas_of(
    doc: OpenXmlPackage,
    sheet: str,
    cells: Sequence[str],
    ranges: bool = False,
) -> list[str]:
    """The formula in every listed cell, or [] when one of them holds none.

    Every rule below asks its question of each listed cell, so a listed cell
    computing nothing is what makes the whole selection fail rather than
    something the remaining cells can make up for. With ``ranges`` each
    formula reads with its structured references and its defined names
    written as the ranges they name (:func:`ranges_in_formula`), for a rule
    asking which cells a formula reads.
    """
    arrays = array_formulas(doc, sheet)
    formulas = [cell_formula_text(doc, sheet, address, arrays) for address in cells]
    if not all(formulas):
        return []
    if ranges:
        return [
            ranges_in_formula(doc, sheet, address, formula)
            for address, formula in zip(cells, formulas, strict=True)
        ]
    return formulas


def every_formula_matches(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    predicate: Callable[[str], bool],
) -> bool:
    """Whether one selected worksheet has every listed cell satisfy a test."""
    cells = addresses(rule)
    if not cells:
        return False
    return any(
        (formulas := formulas_of(doc, sheet, cells))
        and all(predicate(formula) for formula in formulas)
        for sheet in sheets(doc, rule)
    )


def one_alternative_matches(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    values: Sequence[str],
    predicate: Callable[[str, str], bool],
    ranges: bool = False,
) -> bool:
    """Whether one of the stated alternatives holds in every listed cell.

    The alternative is chosen once for the whole selection, following
    :func:`check_excel_cell_formula_contains`: a task offering two ways to
    write one column is satisfied by the way the student used, and a task
    naming two things is not satisfied by doing each of them in a different
    cell.
    """
    cells = addresses(rule)
    if not cells or not values:
        return False
    for sheet in sheets(doc, rule):
        formulas = formulas_of(doc, sheet, cells, ranges)
        if formulas and any(
            all(predicate(formula, value) for formula in formulas) for value in values
        ):
            return True
    return False


def check_excel_cell_formula_function(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which function every listed cell's formula calls.

    The name is matched as a whole call, so ``SUMIF`` is not answered by
    ``SUMIFS`` and a function named inside a text literal does not count.
    Several names separated by ``|`` are alternatives: one of them has to be
    called in every listed cell, which is what a task offering two ways to
    compute the same column asks for. ``expected_present=false`` asks for the
    opposite -- that none of the named functions is used anywhere in the
    formula, at any nesting depth. A call counts only when it computes from
    more than the constants typed into it (:func:`reads_input`):
    ``SUM(210)`` is a total typed in, not one computed with SUM. A function
    Excel stores with a prefix, written without it (:func:`~.excel_dom.excel_formula_calls`),
    computes ``#NAME?`` and is no call of that function; the negation still
    reads it as one, so such a formula answers neither.
    """
    wanted = [excel_function_name_key(name) for name in texts(rule, "expected_function")]
    expected = rule.boolean("expected_present", default=True)
    if not wanted or expected is None:
        return False

    if not expected:
        # A negation holds on every selected worksheet whose listed cells
        # compute; one where none of them does has no formula to answer it.
        cells = addresses(rule)

        def uses_none(sheet: str) -> bool | None:
            arrays = array_formulas(doc, sheet)
            formulas = [cell_formula_text(doc, sheet, address, arrays) for address in cells]
            if not any(formulas):
                return None
            return all(formulas) and not any(
                {call.name for call in excel_formula_calls(formula, unknown=True)} & set(wanted) for formula in formulas
            )

        return bool(cells) and on_selected_sheets(doc, rule, uses_none, negated=True)
    return one_alternative_matches(
        doc,
        rule,
        wanted,
        lambda formula, name: any(
            call.name == name and reads_input(call_text(formula, call))
            for call in excel_formula_calls(formula)
        ),
    )


def call_text(formula: str, call: FormulaCall) -> str:
    """The text of one call inside a formula, its name and its parenthesised arguments."""
    return str(formula or "").lstrip("=")[call.start : call.end]


def check_excel_cell_formula_outer_function(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the function that produces every listed formula's result.

    This is the function wrapped around everything else:
    ``IFERROR(VLOOKUP(...),"")`` answers ``IFERROR`` and not ``VLOOKUP``. A
    formula that is not one call -- ``SUM(A1:A3)/2``, or ``SUM(A1)+SUM(B1)``
    -- has no outer function and satisfies nothing, which is the distinction
    from :func:`check_excel_cell_formula_function`. Neither does a formula
    computing from nothing but its own constants (:func:`reads_input`), nor
    one whose outer function is written without the prefix Excel stores it
    with (:func:`~.excel_dom.excel_formula_calls`).
    """
    wanted = [excel_function_name_key(name) for name in texts(rule, "expected_function")]
    if not wanted:
        return False

    def outermost(formula: str, name: str) -> bool:
        calls = excel_formula_calls(formula)
        return bool(calls) and (
            calls[0].name == name
            and spans_formula(formula, calls[0])
            and reads_input(formula)
        )

    return one_alternative_matches(doc, rule, wanted, outermost)


def check_excel_cell_formula_nests(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that one function is called inside another's arguments.

    A nested ``IF`` and a lookup wrapped in ``IFERROR`` are both asked here,
    and both are questions the two names alone cannot answer: a formula may
    call ``IF`` twice side by side without either sitting inside the other.
    The two calls are compared by where they sit in the text, so the inner
    one has to be an argument of that particular outer call. A function
    written without the prefix Excel stores it with is no call of it
    (:func:`~.excel_dom.excel_formula_calls`).
    """
    outer_name = excel_function_name_key(text_value(rule, "outer_function"))
    inner_name = excel_function_name_key(text_value(rule, "inner_function"))
    if not outer_name or not inner_name:
        return False

    def nested(formula: str) -> bool:
        calls = excel_formula_calls(formula)
        return any(
            outer.name == outer_name
            and inner.name == inner_name
            and inner.depth > outer.depth
            and outer.start < inner.start
            and inner.end <= outer.end
            for outer in calls
            for inner in calls
        )

    return every_formula_matches(doc, rule, nested)


def check_excel_cell_formula_reference(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which cells or ranges every listed formula reads.

    References are compared as :func:`~.excel_dom.excel_references_match`
    compares them, with their ``$`` signs, sheet quoting and letter case
    ignored, so this asks what the formula reads and not how it is anchored,
    which is :func:`check_excel_cell_formula_reference_anchoring`. A
    whole-column ``B:B`` or whole-row ``2:2`` reference is one reference of
    its own. Naming ``expected_sheet`` additionally requires the reference to
    be qualified with that worksheet, which is how a task asks for a
    cross-sheet formula: an unqualified ``A1:C9`` reads the formula's own
    sheet and does not satisfy it. A structured reference reads the cells of
    the table it names (:func:`table_ranges_in_formula`), so ``Sales[Amount]``
    is the A1 range of that column's data, qualified with the table's
    worksheet when the table is on another one, and a defined name standing
    for one range reads that range (:func:`defined_name_ranges_in_formula`),
    so ``BaseRate`` defined as ``'Package Rates'!$B$5`` reads ``B5`` of
    Package Rates. A range is read corner to corner whichever corner is
    written first (:func:`ordered_reference`), so ``B9:B2`` is ``B2:B9``.
    """
    wanted = [value for value in texts(rule, "expected_reference") if excel_ref_key(value)]
    expected_sheet = text_value(rule, "expected_sheet")
    if not wanted:
        return False

    def reads_one(formula: str, value: str) -> bool:
        return any(
            excel_references_match(ordered_reference(reference), ordered_reference(value))
            for reference in excel_formula_references(formula)
            if not expected_sheet
            or norm_key(excel_reference_sheet(reference)) == norm_key(expected_sheet)
        )

    return one_alternative_matches(doc, rule, wanted, reads_one, ranges=True)


REFERENCE_END = re.compile(r"(\$?)([A-Za-z]{1,3})?(\$?)([0-9]{1,7})?")
"""One end of an A1 range: a cell, a column or a row, each part with its anchor."""


def ordered_reference(reference: object) -> str:
    """One reference with its range written top-left corner first.

    Excel and LibreOffice read ``B9:B2`` as ``B2:B9`` and ``D:B`` as ``B:D``,
    so the columns and the rows of the two ends are each put in order, every
    column and row keeping its own ``$``. A reference that is not one
    two-ended range is returned as it is, without a leading ``=``.
    """
    text = str(reference or "").strip().lstrip("=")
    prefix, bang, body = text.rpartition("!")
    ends = body.split(":")
    matches = [REFERENCE_END.fullmatch(end.strip()) for end in ends]
    if len(ends) != 2 or any(match is None or not (match.group(2) or match.group(4)) for match in matches):
        return text
    first, last = matches
    if bool(first.group(2)) != bool(last.group(2)) or bool(first.group(4)) != bool(last.group(4)):
        return text
    columns = sorted(
        ((excel_column_index(match.group(2)), match.group(1), match.group(2)) for match in (first, last) if match.group(2)),
        key=lambda item: item[0],
    )
    rows = sorted(
        ((int(match.group(4)), match.group(3), match.group(4)) for match in (first, last) if match.group(4)),
        key=lambda item: item[0],
    )
    corners = [
        "".join(
            (columns[index][1] + columns[index][2] if columns else "")
            + (rows[index][1] + rows[index][2] if rows else "")
        )
        for index in (0, 1)
    ]
    return f"{prefix}{bang}{corners[0]}:{corners[1]}"


class TableArea(NamedTuple):
    """One table as a structured reference reads it: where it is and what its columns are called.

    ``names`` holds the table's ``displayName``, the name Excel's Table Name
    box shows and the one a formula reads a table by. The internal ``name``
    beside it names nothing a formula can read: Excel does not take it, and
    LibreOffice computes ``#VALUE!`` for it, so a table renamed by its
    ``displayName`` alone leaves a formula still spelling the old name broken.
    ``columns`` holds each column's ``tableColumn@name`` and ``headers`` the
    text its header cell shows, both case-folded (:meth:`column`).
    """

    sheet: str
    names: tuple[str, ...]
    columns: tuple[str, ...]
    first_column: int
    first_row: int
    last_column: int
    last_row: int
    header_rows: int
    totals_rows: int
    headers: tuple[str, ...] = ()

    def column(self, name: str) -> int | None:
        """Where the column a structured reference names by ``name`` (case-folded) sits, or None.

        A column is named by its ``tableColumn@name`` and, where its header
        cell shows another text, by that text too: renaming the header cell,
        as openpyxl does, leaves the record as it was, and LibreOffice then
        computes the column under the new header and the old name alike.
        """
        if name in self.columns:
            return self.columns.index(name)
        if name in self.headers:
            return self.headers.index(name)
        return None

    def rows(self, item: str, row: int) -> range | None:
        """The rows one special item (``#All``, ``#Data`` ...) names, or None when it names none."""
        data = range(self.first_row + self.header_rows, self.last_row - self.totals_rows + 1)
        if item == "#all":
            return range(self.first_row, self.last_row + 1)
        if item == "#data":
            return data
        if item == "#headers":
            return range(self.first_row, self.first_row + self.header_rows) if self.header_rows else None
        if item == "#totals":
            return range(self.last_row - self.totals_rows + 1, self.last_row + 1) if self.totals_rows else None
        if item == "#this row":
            return range(row, row + 1) if row in data else None
        return None


_WORKBOOK_TABLES: weakref.WeakKeyDictionary[OpenXmlPackage, list[TableArea]] = weakref.WeakKeyDictionary()
"""Each open workbook's tables, read once."""


def workbook_tables(doc: OpenXmlPackage) -> list[TableArea]:
    """Every table a worksheet of the workbook relates to, with a readable range."""
    cached = _WORKBOOK_TABLES.get(doc)
    if cached is not None:
        return cached
    found: list[TableArea] = []
    for sheet, sheet_path in doc.excel_sheet_paths().items():
        for path in excel_direct_relationship_paths(doc, sheet_path, "table"):
            table = doc.xml(path)
            if table is None or local_name(table.tag) != "table":
                continue
            first, _, last = unqualified_attr(table, "ref", "").replace("$", "").partition(":")
            start = excel_cell_coordinates(first)
            end = excel_cell_coordinates(last or first)
            if min(*start, *end) <= 0:
                continue
            first_column, first_row = min(start[0], end[0]), min(start[1], end[1])
            last_column, last_row = max(start[0], end[0]), max(start[1], end[1])
            header_rows = xsd_unsigned_int_value(unqualified_attr(table, "headerRowCount", "1")) or 0
            found.append(
                TableArea(
                    sheet,
                    tuple(
                        norm_key(name)
                        for name in [unqualified_attr(table, "displayName", "")]
                        if name
                    ),
                    tuple(
                        unqualified_attr(column, "name", "").strip().casefold()
                        for column in child_elements(first_child(table, "tableColumns"), "tableColumn")
                    ),
                    first_column,
                    first_row,
                    last_column,
                    last_row,
                    header_rows,
                    xsd_unsigned_int_value(unqualified_attr(table, "totalsRowCount", "0")) or 0,
                    tuple(
                        doc.excel_cell_raw_text(sheet, excel_address_from_coordinates(column, first_row))
                        .strip()
                        .casefold()
                        for column in range(first_column, last_column + 1)
                    )
                    if header_rows
                    else (),
                )
            )
    _WORKBOOK_TABLES[doc] = found
    return found


TABLE_NAME_START = re.compile(r"[A-Za-z_\\À-￿][\w.\\À-￿]*")
"""A table name, which is spelled as a defined name is."""


def table_ranges_in_formula(doc: OpenXmlPackage, sheet: str, address: str, formula: str) -> str:
    """One formula with every structured reference written as the A1 range it names.

    A structured reference reads a table's cells by the table's name and its
    column headers: ``Sales[Amount]`` and ``Sales[[#Data],[Amount]]`` are the
    column's data cells, ``Sales[#All]`` the whole table, ``Sales`` alone its
    data, ``Sales[[Amount]:[Tax]]`` a span of columns, and
    ``Sales[[#This Row],[Amount]]`` -- what Excel and LibreOffice store for
    ``[@Amount]`` -- the column's cell on the formula's own row. A reference
    without a table name reads the table the formula sits in. The range is
    qualified with the table's worksheet when that is not the formula's own.
    A bracketed reference no table answers -- an unknown table or column, a
    row the table does not have -- reads no cells and is written as
    ``#REF!``, which is what Excel shows for it; an external workbook's
    ``[1]Sheet!A1`` is left alone. String literals and quoted sheet names are
    never read as references.
    """
    source = str(formula or "")
    tables = workbook_tables(doc)
    if not tables or ("[" not in source and not any(table.names for table in tables)):
        return source
    code = excel_formula_code(source)
    row = excel_cell_coordinates(address)[1]
    out: list[str] = []
    index = 0
    while index < len(code):
        char = code[index]
        if char == "'":
            close = index + 1
            while close < len(code) and not (code[close] == "'" and code[close + 1 : close + 2] != "'"):
                close += 2 if code[close] == "'" else 1
            out.append(source[index : close + 1])
            index = close + 1
            continue
        previous = code[index - 1] if index else ""
        starts_name = not previous or not (previous.isalnum() or previous in "_.\\$!")
        name = TABLE_NAME_START.match(code, index) if starts_name else None
        if name is not None:
            after = name.end()
            if code[after : after + 1] == "[":
                close = structured_reference_end(code, after)
                if close is None:
                    out.append(source[index:])
                    break
                table = named_table(tables, name.group(0))
                out.append(
                    table_range_text(table, source[after + 1 : close - 1], sheet, row)
                    if table is not None
                    else "#REF!"
                )
                index = close
                continue
            table = named_table(tables, name.group(0))
            rest = code[after:].lstrip()[:1]
            if table is not None and rest not in ("(", "!"):
                out.append(table_range_text(table, "", sheet, row))
            else:
                out.append(source[index:after])
            index = after
            continue
        if char == "[" and not re.match(r"\[[^\[\]]*\][^\s(),;:+\-*/^&=<>{}]*!", code[index:]):
            close = structured_reference_end(code, index)
            if close is not None:
                own = containing_table(tables, sheet, address)
                out.append(
                    table_range_text(own, source[index + 1 : close - 1], sheet, row)
                    if own is not None
                    else "#REF!"
                )
                index = close
                continue
        out.append(source[index])
        index += 1
    return "".join(out)


def structured_reference_end(code: str, start: int) -> int | None:
    """The position just past the bracket closing the one at ``start``, or None when none closes it.

    Inside a structured reference ``'`` escapes the character after it, so
    ``[Q']1]`` is the column named ``Q]1``.
    """
    depth = 0
    index = start
    while index < len(code):
        char = code[index]
        if char == "'":
            index += 2
            continue
        if char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
            if depth == 0:
                return index + 1
        index += 1
    return None


def named_table(tables: Sequence[TableArea], name: str) -> TableArea | None:
    """The table a formula names, its letter case aside."""
    key = norm_key(name)
    return next((table for table in tables if key in table.names), None)


def containing_table(tables: Sequence[TableArea], sheet: str, address: str) -> TableArea | None:
    """The table whose range holds one cell, which a reference naming no table reads."""
    column, row = excel_cell_coordinates(address)
    return next(
        (
            table
            for table in tables
            if norm_key(table.sheet) == norm_key(sheet)
            and table.first_column <= column <= table.last_column
            and table.first_row <= row <= table.last_row
        ),
        None,
    )


def table_range_text(table: TableArea, specifier: str, sheet: str, row: int) -> str:
    """The A1 range one structured reference's bracketed ``specifier`` names, or ``#REF!``."""
    parsed = structured_reference_parts(specifier)
    if parsed is None:
        return "#REF!"
    items, spans = parsed
    rows: set[int] = set()
    for item in items or ["#data"]:
        named = table.rows(item, row)
        if named is None:
            return "#REF!"
        rows.update(named)
    columns: set[int] = set()
    for first, last in spans:
        start, end = table.column(first), table.column(last)
        if start is None or end is None:
            return "#REF!"
        low, high = sorted((start, end))
        columns.update(range(low, high + 1))
    if not spans:
        columns = set(range(len(table.columns)))
    width = table.last_column - table.first_column + 1
    if not rows or not columns or max(columns) >= width:
        return "#REF!"
    if sorted(rows) != list(range(min(rows), max(rows) + 1)) or sorted(columns) != list(
        range(min(columns), max(columns) + 1)
    ):
        return "#REF!"
    start = excel_address_from_coordinates(table.first_column + min(columns), min(rows))
    end = excel_address_from_coordinates(table.first_column + max(columns), max(rows))
    body = start if start == end else f"{start}:{end}"
    if norm_key(table.sheet) == norm_key(sheet):
        return body
    return "'" + table.sheet.replace("'", "''") + "'!" + body


STRUCTURED_REFERENCE_PART = re.compile(r"\s*(@?)\s*(?:\[((?:[^\[\]']|'.)*)\]|((?:[^\[\]',:]|'.)+))?\s*([,:]?)", re.DOTALL)
"""One part of a structured reference's specifier: an optional ``@``, then a
bracketed name or a bare one, then the separator after it."""


def structured_reference_parts(specifier: str) -> tuple[list[str], list[tuple[str, str]]] | None:
    """The special items and the column spans one specifier names, or None when it is not one.

    Items are lower-cased (``#data``, ``#this row``) and ``@`` is the
    ``#This Row`` item; a column span is its first and last column name,
    unescaped and case-folded, one name spanning itself. A part is an item
    when it is written starting with ``#``: a header starting with one is
    written escaped, ``Sales['# Units]``, and names that column.
    """
    text = specifier.strip()
    items: list[str] = []
    spans: list[tuple[str, str]] = []
    pending: str | None = None
    index = 0
    if text.startswith("[") or text.startswith("@"):
        parts = text
    else:
        # A specifier without brackets of its own is one name: ``Sales[Unit Price]``.
        parts = f"[{text}]" if text else ""
    while index < len(parts):
        match = STRUCTURED_REFERENCE_PART.match(parts, index)
        if match is None or match.end() == index:
            return None
        at, bracketed, bare, separator = match.groups()
        written = (bracketed if bracketed is not None else bare or "").strip()
        name = re.sub(r"'(.)", r"\1", written).strip()
        if at:
            items.append("#this row")
        if written.startswith("#"):
            if pending is not None:
                return None
            items.append(" ".join(name.casefold().split()))
        elif name:
            key = name.casefold()
            if pending is not None:
                spans.append((pending, key))
                pending = None
            elif separator == ":":
                pending = key
            else:
                spans.append((key, key))
            if pending is not None and separator != ":":
                return None
        elif not at:
            return None
        index = match.end()
    if pending is not None or len(spans) > 1:
        return None
    return items, spans


_WORKBOOK_NAMED_RANGES: weakref.WeakKeyDictionary[OpenXmlPackage, dict[tuple[str, str], str]] = (
    weakref.WeakKeyDictionary()
)
"""Each open workbook's defined names standing for one range, read once."""


def workbook_named_ranges(doc: OpenXmlPackage) -> dict[tuple[str, str], str]:
    """The defined names of the workbook that stand for one range, keyed by their scope and their name.

    The scope is the worksheet a sheet-level name belongs to -- its
    ``localSheetId`` counts the workbook's sheets from zero -- or "" for a
    name the whole workbook shares, and both keys are :func:`norm_key`
    keys; the value is the sheet-qualified reference the name stands for.
    A name standing for anything else -- a constant, a formula, several
    areas, another workbook's cells -- reads no one range and is left out.
    """
    cached = _WORKBOOK_NAMED_RANGES.get(doc)
    if cached is not None:
        return cached
    workbook = doc.xml("xl/workbook.xml")
    sheet_names = [unqualified_attr(item, "name", "") for item in descendants(workbook, "sheet")]
    found: dict[tuple[str, str], str] = {}
    for item in descendants(workbook, "definedName"):
        reference = text_of_xml(item).strip().lstrip("=").strip()
        if not excel_is_reference(reference) or not excel_reference_sheet(reference):
            continue
        local = unqualified_attr(item, "localSheetId", "")
        index = xsd_unsigned_int_value(local) if local else None
        if local and (index is None or index >= len(sheet_names)):
            continue
        scope = norm_key(sheet_names[index]) if index is not None else ""
        found.setdefault((scope, norm_key(unqualified_attr(item, "name", ""))), reference)
    _WORKBOOK_NAMED_RANGES[doc] = found
    return found


def defined_name_ranges_in_formula(doc: OpenXmlPackage, sheet: str, formula: str) -> str:
    """One formula with every defined name standing for one range written as that range.

    A name is read where :func:`formula_names` reads one -- not a function,
    a sheet prefix or a table -- and is looked up among the names of the
    formula's own worksheet first, then among the workbook's, which is the
    name Excel and LibreOffice compute with; a name after a sheet prefix,
    ``Rates!Base``, is that sheet's own. A name standing for no one range
    (:func:`workbook_named_ranges`) is left as written. The range is
    qualified with its worksheet when that is not the formula's own, as a
    structured reference's is (:func:`table_ranges_in_formula`).
    """
    source = str(formula or "")
    named = workbook_named_ranges(doc)
    if not named:
        return source
    code = excel_formula_code(source)
    out: list[str] = []
    last = 0
    previous: re.Match[str] | None = None
    for match in FORMULA_NAME_TOKEN.finditer(code):
        prefix, previous = previous, match
        name = match.group(1)
        if name is None:
            continue
        before = code[match.start() - 1 : match.start()] if match.start() else ""
        if code[match.end():].lstrip()[:1] in ("(", "!", "[", ":") or before in ("$", ":"):
            continue
        start = match.start()
        if before == "!":
            if prefix is None or prefix.end() != start - 1:
                continue
            owner = prefix.group(0)
            if owner.startswith("'"):
                owner = owner[1:-1].replace("''", "'")
            start = prefix.start()
            reference = named.get((norm_key(owner), norm_key(name)))
        else:
            reference = named.get((norm_key(sheet), norm_key(name))) or named.get(("", norm_key(name)))
        if reference is None:
            continue
        if norm_key(excel_reference_sheet(reference)) == norm_key(sheet):
            reference = excel_reference_body(reference)
        out.extend((source[last:start], reference))
        last = match.end()
    out.append(source[last:])
    return "".join(out)


def ranges_in_formula(doc: OpenXmlPackage, sheet: str, address: str, formula: str) -> str:
    """One formula with every structured reference and every defined name standing for one range
    written as the A1 range it names (:func:`table_ranges_in_formula`,
    :func:`defined_name_ranges_in_formula`), for a rule asking which cells a formula reads."""
    return defined_name_ranges_in_formula(doc, sheet, table_ranges_in_formula(doc, sheet, address, formula))


def check_excel_cell_formula_reference_anchoring(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how one reference inside every listed formula is anchored.

    This is what the F4 key cycles through, and what a lookup table needs to
    survive being filled down: ``$A$2:$C$10`` is absolute, ``A2:C10``
    relative, ``$A2`` holds its column and ``A$2`` its row. The reference is
    found by what it reads, so the task names it in whichever spelling, and
    a range whose two ends are anchored differently answers none of the four.
    A whole-column or whole-row reference states one part at each end, so
    ``$F:$G`` is absolute and ``F:G`` relative.
    """
    reference = text_value(rule, "reference")
    expected = stated_choice(rule.params.get("expected_anchoring"), REFERENCE_ANCHORINGS)
    if not excel_ref_key(reference) or not expected:
        return False

    def anchored(formula: str) -> bool:
        return any(
            excel_references_match(ordered_reference(found), ordered_reference(reference))
            and excel_reference_anchoring(found) == expected
            for found in excel_formula_references(formula)
        )

    return every_formula_matches(doc, rule, anchored)


def check_excel_cell_formula_uses_defined_name(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that every listed formula computes through a defined name.

    The workbook has to define the name as well as the formula use it: a
    formula reading a name nothing defines is a ``#NAME?`` error, not a task
    done. The name is found among the names the formula reads
    (:func:`formula_names`), so a sheet or table sharing its spelling --
    ``Prices!A2:B20``, ``'Tax Rate'!B2``, ``Sales[Rate]`` -- is not a use of
    it. A name is defined for the whole workbook or for one worksheet
    (``localSheetId``), and one defined for a worksheet is read only on that
    worksheet or after its sheet prefix, ``Rates!TaxRate``
    (:func:`formula_scoped_names`): on any other worksheet Excel and
    LibreOffice compute ``#NAME?`` for it. A name written after a sheet
    prefix is that sheet's own and nothing else, so ``Rates!TaxRate`` needs a
    TaxRate defined for Rates: LibreOffice computes ``#NAME?`` for it when only
    the workbook defines one, as :func:`defined_name_ranges_in_formula` reads
    it too.
    """
    expected = norm_key(text_value(rule, "expected_name"))
    cells = addresses(rule)
    if not expected or not cells:
        return False
    defined = defined_name_scopes(doc)

    def reads_name(sheet: str, formula: str) -> bool:
        return any(
            norm_key(name) == expected
            and (
                (norm_key(owner), expected) in defined
                if owner
                else (norm_key(sheet), expected) in defined or ("", expected) in defined
            )
            for owner, name in formula_scoped_names(formula)
        )

    return any(
        (formulas := formulas_of(doc, sheet, cells)) and all(reads_name(sheet, formula) for formula in formulas)
        for sheet in sheets(doc, rule)
    )


def defined_name_scopes(doc: OpenXmlPackage) -> set[tuple[str, str]]:
    """Every defined name of the workbook as (scope, name), both :func:`norm_key` keys.

    The scope is the worksheet a name's ``localSheetId`` indexes, counting the
    workbook's sheets from zero, or "" for a name the whole workbook shares;
    a ``localSheetId`` indexing no sheet scopes the name to nothing.
    """
    workbook = doc.xml("xl/workbook.xml")
    sheet_names = [unqualified_attr(item, "name", "") for item in descendants(workbook, "sheet")]
    found: set[tuple[str, str]] = set()
    for item in descendants(workbook, "definedName"):
        local = unqualified_attr(item, "localSheetId", "")
        index = xsd_unsigned_int_value(local) if local else None
        if local and (index is None or index >= len(sheet_names)):
            continue
        scope = norm_key(sheet_names[index]) if index is not None else ""
        found.add((scope, norm_key(unqualified_attr(item, "name", ""))))
    return found


FORMULA_NAME_TOKEN = re.compile(
    r"'(?:[^']|'')*'"
    r"|\[(?:[^\[\]]|\[[^\[\]]*\])*\]"
    r"|#(?:N/A|GETTING_DATA|[A-Za-z0-9_/]+[!?])"
    r"|(?<![0-9.])([A-Za-z_\\À-￿][\w.\\?À-￿]*)"
)
"""One token of a formula as :func:`formula_names` scans it: a quoted sheet
name, a bracketed structured-reference or external-workbook part, an error
literal, or an identifier (captured). Letters straight after a digit or a
decimal point are the exponent of a number written in scientific notation --
the ``E`` of ``2.1E+2``, the ``E1`` of ``21E1`` -- and no identifier, and the
letters of an error literal (``#N/A``, ``#DIV/0!``) are part of that
constant."""


def formula_names(formula: str) -> list[str]:
    """The names a formula reads, in source order.

    An identifier is a name unless something makes it another part of the
    formula: followed by ``(`` it is a function, by ``!`` (or ``:Sheet!``,
    for a range of sheets) a sheet prefix, and by ``[`` a table whose
    column the brackets name. Text literals, quoted sheet names, error
    literals, the exponent of a number and everything inside brackets are
    skipped (:data:`FORMULA_NAME_TOKEN`). A name after a sheet prefix,
    ``Calc!Prices``, is that sheet's own name, and is read.
    """
    return [name for _sheet, name in formula_scoped_names(formula)]


def formula_scoped_names(formula: str) -> list[tuple[str, str]]:
    """The names a formula reads (:func:`formula_names`), each with the sheet its prefix names.

    Each is (sheet, name): the worksheet written before ``!`` -- ``Rates`` of
    ``Rates!TaxRate``, unquoted from ``'Tax Rates'!TaxRate`` -- or "" for a
    name written bare, which the formula's own worksheet reads.
    """
    code = excel_formula_code(str(formula or "").lstrip("="))
    found: list[tuple[str, str]] = []
    previous: re.Match[str] | None = None
    for match in FORMULA_NAME_TOKEN.finditer(code):
        prefix, previous = previous, match
        name = match.group(1)
        if name is None:
            continue
        rest = code[match.end():].lstrip()
        if rest[:1] in ("(", "!", "[") or re.match(r":\s*[\w.]+!", rest):
            continue
        owner = ""
        if prefix is not None and match.start() and prefix.end() == match.start() - 1 and code[prefix.end()] == "!":
            owner = prefix.group(0)
            if owner.startswith("'"):
                owner = owner[1:-1].replace("''", "'")
        found.append((owner, name))
    return found


def check_excel_cell_formula_argument(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one argument of one function call in every listed formula.

    ``argument_index`` counts from one, so asking for ``FALSE`` as VLOOKUP's
    fourth argument is how a task requires an exact-match lookup, and asking
    for its third is how a task fixes which column is returned. The argument
    is compared whole, with whitespace removed and case ignored, so ``FALSE``
    and ``false`` are the same answer and ``NOT(FALSE)`` is not; a number is
    compared as a number, so ``3`` and ``3.0`` are one answer and ``13`` is
    another. ``FALSE()`` and ``TRUE()`` call the functions returning those
    logical values, which is how LibreOffice writes them, so they are the
    same answer as ``FALSE`` and ``TRUE``. An argument the function reads as
    a logical or as a number (:data:`COERCED_ARGUMENTS`) is compared as the
    value the function reads from it: VLOOKUP's fourth argument is a
    logical, so ``0`` there is ``FALSE`` and ``1`` is ``TRUE``, and MATCH's
    third is a number, so ``FALSE`` there is ``0``. Anywhere else ``0`` and
    ``FALSE`` are different answers -- ``IF``'s second argument returns the
    one it is given, and a cell shows them differently -- and a task
    accepting either states both, separated by ``|``. Such a flag or mode
    argument left out of the call is the default the function then applies
    (:data:`OMITTED_ARGUMENTS`), so ``XLOOKUP("b",A2:A4,B2:B4)`` is the exact
    match a ``match_mode`` of ``0`` asks for and ``VLOOKUP(D2,A2:B4,2)`` the
    approximate one ``TRUE`` asks for; any other argument left out answers
    nothing. One written empty between its commas reads as 0 (see
    :func:`coerced_constant`), except where the function applies its default
    to it (:data:`EMPTY_ARGUMENTS_DEFAULTED`), so ``SORT(A2:A9,,-1)`` sorts by
    the first column as ``1`` asks. A function written without the prefix
    Excel stores it with is no call of it (:func:`~.excel_dom.excel_formula_calls`). An argument
    that is one reference is compared with a stated
    reference as :func:`~.excel_dom.excel_references_match` compares them:
    the argument names the cells a call reads, so ``$F$2:$G$10`` is the
    ``F2:G10`` a task states and ``'Price List'!A2:C20`` the same with or
    without the quotes, while how it is anchored is
    :func:`check_excel_cell_formula_reference_anchoring`. A structured
    reference, and a defined name standing for one range, is the range it
    names (:func:`ranges_in_formula`), so ``Sales[Amount]`` is the ``B2:B6``
    holding that column's data and ``BaseRate`` defined as
    ``'Package Rates'!$B$5`` is that cell.
    """
    function = excel_function_name_key(text_value(rule, "function"))
    index = rule.number("argument_index")
    expected = texts(rule, "expected_texts")
    if not function or not expected or index is None or index != int(index) or index < 1:
        return False
    position = int(index)

    reads_as = COERCED_ARGUMENTS.get(function, {}).get(position)
    omitted = OMITTED_ARGUMENTS.get(function, {}).get(position)
    empty = omitted if position in EMPTY_ARGUMENTS_DEFAULTED.get(function, ()) else None

    def same_argument(stated: str, value: str) -> bool:
        if excel_is_reference(stated) and excel_is_reference(value):
            return excel_references_match(ordered_reference(stated.strip()), ordered_reference(value.strip()))
        if reads_as is not None:
            read = coerced_constant(stated, reads_as)
            wanted = coerced_constant(value, reads_as)
            if read is not None and wanted is not None:
                return read == wanted
        return excel_values_match(logical_constant(stated), logical_constant(value))

    def argument_matches(formula: str, values: Sequence[str]) -> bool:
        return any(
            stated is not None and any(same_argument(stated, value) for value in values)
            for call in excel_formula_calls(formula)
            if call.name == function
            for written in [call.arguments[position - 1] if len(call.arguments) >= position else omitted]
            for stated in [empty if empty is not None and written is not None and not written.strip() else written]
        )

    # A stated structured reference or name names the same cells as the
    # formula's, so it is resolved the same way, from the cell the formula sits in.
    cells = addresses(rule)
    return bool(cells) and any(
        (formulas := formulas_of(doc, sheet, cells))
        and all(
            argument_matches(
                ranges_in_formula(doc, sheet, address, formula),
                [ranges_in_formula(doc, sheet, address, value) for value in expected],
            )
            for address, formula in zip(cells, formulas, strict=True)
        )
        for sheet in sheets(doc, rule)
    )


LOGICAL_FUNCTION_CALL = re.compile(r"\s*(TRUE|FALSE)\s*\(\s*\)\s*", re.IGNORECASE)
"""A call of ``TRUE`` or ``FALSE``, the functions that return the logical constants."""


def logical_constant(argument: object) -> str:
    """One argument with a bare ``TRUE()`` or ``FALSE()`` call read as the value it returns."""
    text = str(argument or "")
    match = LOGICAL_FUNCTION_CALL.fullmatch(text)
    return match.group(1).upper() if match else text


COERCED_ARGUMENTS: dict[str, dict[int, str]] = {
    "VLOOKUP": {4: "logical"},
    "HLOOKUP": {4: "logical"},
    "MATCH": {3: "number"},
    "XMATCH": {3: "number", 4: "number"},
    "XLOOKUP": {5: "number", 6: "number"},
    "RANK": {3: "logical"},
    "RANK.EQ": {3: "logical"},
    "RANK.AVG": {3: "logical"},
    "SORT": {2: "number", 3: "number", 4: "logical"},
    "UNIQUE": {2: "logical", 3: "logical"},
    "TEXTJOIN": {2: "logical"},
    "DAYS360": {3: "logical"},
    "INDIRECT": {2: "logical"},
    "ADDRESS": {3: "number", 4: "logical"},
    "WEEKDAY": {2: "number"},
    "WEEKNUM": {2: "number"},
}
"""The flag and mode arguments, by function and position counted from one,
that a function converts to a logical or to a number, whichever is written.

Excel and LibreOffice convert a constant written there: a logical
argument reads any number other than zero as ``TRUE`` and zero as
``FALSE`` (RANK's order ranks ascending for any value but zero), and a
numeric one reads ``TRUE`` as 1 and ``FALSE`` as 0. So
``VLOOKUP(D2,A2:B4,2,0)`` is the exact-match lookup ``FALSE`` asks for, and
``MATCH(D2,A2:A4,FALSE)`` the exact match ``0`` asks for."""

OMITTED_ARGUMENTS: dict[str, dict[int, str]] = {
    "VLOOKUP": {4: "TRUE"},
    "HLOOKUP": {4: "TRUE"},
    "MATCH": {3: "1"},
    "XMATCH": {3: "0", 4: "1"},
    "XLOOKUP": {5: "0", 6: "1"},
    "RANK": {3: "0"},
    "RANK.EQ": {3: "0"},
    "RANK.AVG": {3: "0"},
    "SORT": {2: "1", 3: "1", 4: "FALSE"},
    "UNIQUE": {2: "FALSE", 3: "FALSE"},
    "DAYS360": {3: "FALSE"},
    "INDIRECT": {2: "TRUE"},
    "ADDRESS": {3: "1", 4: "TRUE"},
    "WEEKDAY": {2: "1"},
    "WEEKNUM": {2: "1"},
}
"""The value each optional flag or mode argument of :data:`COERCED_ARGUMENTS`
takes when the call leaves it out, by function and position counted from one.

Excel and LibreOffice compute an omitted argument as this default: a
``VLOOKUP`` without its fourth argument is the approximate match ``TRUE``
states, an ``XLOOKUP`` without its fifth the exact match ``0`` states, and a
``RANK`` without its third ranks descending as ``0`` does. ``TEXTJOIN``'s
``ignore_empty`` cannot be left out."""

EMPTY_ARGUMENTS_DEFAULTED: dict[str, frozenset[int]] = {
    "SORT": frozenset({2, 3}),
    "ADDRESS": frozenset({3, 4}),
    "WEEKNUM": frozenset({2}),
}
"""The flag and mode arguments, by function and position counted from one,
that LibreOffice computes as their default (:data:`OMITTED_ARGUMENTS`) when
written empty between commas, as if left out: ``SORT(A2:A9,,-1)`` sorts by
the first column and ``ADDRESS(2,3,,,"S")`` is the absolute ``S!$C$2``, while
``0`` there is ``#VALUE!``. Every other function reads such an argument as
0 (:func:`coerced_constant`): ``VLOOKUP(D2,A2:B4,2,)`` is an exact match and
``WEEKDAY(B2,)`` the ``#VALUE!`` a return type of 0 gives."""


def coerced_constant(argument: object, reads_as: str) -> float | bool | None:
    """The value a function reads from a constant argument of the kind it expects.

    ``reads_as`` is ``logical`` or ``number``, as :data:`COERCED_ARGUMENTS`
    states it. An argument left empty between its commas is read as 0, so
    ``VLOOKUP(D2,A2:B4,2,)`` is an exact-match lookup, as Excel and
    LibreOffice compute it, save where the function applies its default
    instead (:data:`EMPTY_ARGUMENTS_DEFAULTED`, which the caller resolves).
    Anything but a logical or a number constant -- a
    reference, an expression, a text -- is None, and is compared as written.
    """
    text = logical_constant(str(argument or "").strip()).strip().upper()
    if not text:
        number = 0.0
    elif text in ("TRUE", "FALSE"):
        number = 1.0 if text == "TRUE" else 0.0
    else:
        number = finite_float_text(text)
        if number is None:
            return None
    return number != 0 if reads_as == "logical" else number


def check_excel_cell_formula_filled(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check that a range holds one formula filled across it.

    This is the fill handle: every cell after the first has to hold the first
    cell's formula with its relative references moved by its own offset and
    its anchored ones left alone, which is what makes a lookup column right
    in every row rather than only in the row it was typed in.

    Excel stores a filled range two ways: each cell's own text, or the
    formula written once and the rest marked ``t="shared"``. Both are read
    through :meth:`excel_formula_text`, which gives a shared cell the
    master's text shifted to its own position, so the two encodings of one
    fill read the same and each cell is compared by what it computes.
    """
    cells = addresses(rule)
    if len(cells) < 2:
        return False
    origin = excel_cell_coordinates(cells[0])
    if origin[0] <= 0:
        return False
    for sheet in sheets(doc, rule):
        formulas = formulas_of(doc, sheet, cells)
        if formulas and all(
            formula_repeats(formulas[0], origin, formula, address)
            for formula, address in zip(formulas[1:], cells[1:], strict=True)
        ):
            return True
    return False


def formula_repeats(
    master_text: str,
    origin: tuple[int, int],
    own_text: str,
    address: str,
) -> bool:
    """Whether one cell continues the fill the first cell of a range began."""
    column, row = excel_cell_coordinates(address)
    if column <= 0 or row <= 0:
        return False
    shifted = excel_shift_formula(master_text, column - origin[0], row - origin[1])
    return norm_key(own_text.lstrip("=")) == norm_key(shifted)


# ---------------------------------------------------------------------------
# Number formats
# ---------------------------------------------------------------------------


def check_excel_cell_number_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the number format every listed cell shows its value in.

    A cell a merge covers shows the merge's top-left cell's value in that
    cell's format, so it is read as that cell (:func:`every_cell_holds`).
    not_contains is a negation, judged on every selected worksheet.
    """
    expected = [
        number_format_key(value)
        for value in excel_format_code_alternatives(rule.params.get("expected_formats"))
    ]
    kind = stated_comparison(rule, "format_comparison")
    if not expected or kind is None:
        return False
    return every_cell_holds(
        doc,
        rule,
        lambda sheet, address: number_format_matches(
            number_format_key(excel_cell_number_format(doc, sheet, address)),
            expected,
            kind,
        ),
        negated=kind == Compare.NOT_CONTAINS,
    )


def number_format_matches(
    actual: str,
    expected: Sequence[str],
    kind: Compare,
) -> bool:
    """Whether one number-format code relates to the codes asked for."""
    if kind == Compare.NOT_CONTAINS:
        return all(value not in actual for value in expected)
    if not actual:
        return False
    if kind == Compare.CONTAINS:
        return any(value in actual for value in expected)
    if kind == Compare.EQUALS:
        return any(value == actual for value in expected)
    raise ValueError(f"unsupported number-format comparison: {kind.value}")


# ---------------------------------------------------------------------------
# Number-format properties
#
# excel_cell_number_format compares the whole code, which is right when a task
# dictates the code and wrong when it dictates a property: a student asked for
# two decimals may write 0.00 or #,##0.00, and both are right. The rules here
# ask one property at a time, off the section the code applies to positives
# unless the task names another.
# ---------------------------------------------------------------------------


def sheet_format_sections(
    doc: OpenXmlPackage,
    sheet: str,
    cells: Sequence[str],
) -> list[list[str]] | None:
    """The sections of every listed cell's format on one worksheet, None when one cannot be read.

    A cell a merge covers shows the merge's top-left cell's value in that
    cell's format, so it is read as that cell (:func:`~.cell.drawn_cells`).
    A cell showing no format code at all -- one whose style is missing, or
    whose format id nothing declares -- leaves the worksheet unread, rather
    than that cell being read as the General format it is not known to have.
    """
    codes = [excel_cell_number_format(doc, sheet, address) for address in drawn_cells(doc, sheet, cells)]
    return [excel_number_format_sections(code) for code in codes] if codes and all(codes) else None


def format_sections_hold(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[list[list[str]]], bool],
    negated: bool = False,
) -> bool:
    """Whether the listed cells' format sections satisfy a test on the worksheets the rule selects.

    The worksheets are judged as :func:`~.excel_dom.on_selected_sheets`
    judges them: one is enough for an assertion, and a negation has to hold
    on every selected worksheet whose formats can be read. A negation also
    has to leave the listed cells holding what they held in the seed
    (:func:`~.excel_dom.seed_cells_kept`): rows deleted so that unformatted
    rows move up into their place take the format away with the values
    rather than taking it off them.
    """
    cells = addresses(rule)
    return bool(cells) and on_selected_sheets(
        doc,
        rule,
        lambda sheet: None if (selected := sheet_format_sections(doc, sheet, cells)) is None else holds(selected),
        negated,
        kept=(lambda _seed, _seed_sheet: cells) if negated else None,
    )


def stated_section(rule: RuleDefinition) -> str:
    """Which of the four sections a rule asks about, "" when it names none it knows."""
    return stated_choice(
        rule.params.get("section"), NUMBER_FORMAT_SECTIONS, default="positive"
    )


def section_of(sections: Sequence[str], name: str) -> str | None:
    """One named section of a code, or None when the code does not state it.

    A code of one section formats every value with it, so asking about the
    negatives of ``0.00`` is answered by ``0.00`` itself. Past that, a
    section the code never wrote is unstated: ``0.00;-0.00`` says nothing
    about zero, and a rule asking about zero there answers nothing rather
    than falling back to the positives. The fourth section is the text
    section, and so is the second when it holds ``@``: the date formats
    Excel's dialog writes, such as ``yyyy-mm-dd;@``, format every number with
    their first section. Text is formatted only by such a section, and a code
    without one leaves it unstated.
    """
    numbers = list(sections)
    text = None
    if len(numbers) == 4 or (len(numbers) == 2 and "@" in excel_number_format_skeleton(numbers[-1])):
        text = numbers.pop()
    if name == "text":
        return text
    index = NUMBER_FORMAT_SECTIONS.index(name)
    if index < len(numbers):
        return numbers[index]
    return numbers[0] if len(numbers) == 1 else None


def every_section_matches(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    predicate: Callable[[str], bool],
    negated: bool = False,
) -> bool:
    """Whether the named section of every listed cell satisfies a test (see :func:`format_sections_hold`)."""
    name = stated_section(rule)
    if not name:
        return False
    return format_sections_hold(
        doc,
        rule,
        lambda selected: all(
            (part := section_of(sections, name)) is not None and predicate(part) for sections in selected
        ),
        negated,
    )


def check_excel_number_format_decimals(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """How many decimal places the listed cells show.

    This is the "decimal places" spinner, and it is a property of the code
    rather than the code itself: a task asking for two decimals is answered
    by ``0.00`` and by ``#,##0.00`` alike, which comparing the whole code
    cannot do. ``General`` and a text section fix no number of decimals --
    General shows 3.14159 as it is -- so they answer no count, zero
    included.
    """
    expected = rule.integer("expected_decimals", minimum=0)
    if expected is None or expected > 30:
        return False
    return every_section_matches(
        doc,
        rule,
        lambda part: excel_number_format_kind(part) not in ("general", "text", "")
        and excel_number_format_decimals(excel_number_format_skeleton(part))
        == expected,
    )


def check_excel_number_format_integer_digits(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """How many integer digits the listed cells pad out to.

    ``0000`` shows 7 as 0007 and ``####`` shows it as 7, so this is what a
    task asking for a four-digit id number is asking for. Only the forced
    placeholder counts; the optional ones pad nothing.
    """
    expected = rule.integer("expected_digits", minimum=0)
    if expected is None or expected > 30:
        return False
    return every_section_matches(
        doc,
        rule,
        lambda part: excel_number_format_integer_digits(
            excel_number_format_skeleton(part)
        )
        == expected,
    )


def check_excel_number_format_thousands(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Whether the listed cells separate thousands.

    This is the "use 1000 separator" checkbox. The same comma scales the
    value by a thousand when it trails the digits instead of standing
    between them, so ``0.0,`` shows thousands rather than separating them
    and does not satisfy the rule.
    """
    expected = rule.boolean("expected_present", default=True)
    if expected is None:
        return False
    return every_section_matches(
        doc,
        rule,
        lambda part: excel_number_format_groups_thousands(
            excel_number_format_skeleton(part)
        )
        == expected,
        negated=not expected,
    )


def check_excel_number_format_kind(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Which family the listed cells' format belongs to.

    This is the list down the left of the Format Cells dialog. A literal
    suffix does not move a code out of its family -- ``0.00"万元"`` is a
    number format that prints a suffix -- which is what lets a task ask for
    a custom format and still say what it has to be built on.
    """
    expected = stated_choice(rule.params.get("expected_kind"), NUMBER_FORMAT_KINDS)
    if not expected:
        return False
    return every_section_matches(
        doc, rule, lambda part: excel_number_format_kind(part) == expected
    )


def check_excel_number_format_literal(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The text the listed cells print beside their value.

    A custom format ending ``"万元"`` shows the unit without it becoming
    part of the value, which is the point of asking for a custom format
    rather than typing the unit in. Excel stores the same suffix quoted or
    escaped one character at a time, so both are read to the same text.
    """
    expected = texts(rule, "expected_texts")
    if not expected:
        return False
    return every_section_matches(
        doc,
        rule,
        lambda part: any(
            text_matches(excel_number_format_literals(part), value)
            for value in expected
        ),
    )


def check_excel_number_format_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The colour the listed cells' format paints a value in.

    Asking for negatives in red is asking about the second section, so this
    rule is normally stated with ``section="negative"``. The colour is part
    of the format rather than of the cell, so it survives the value
    changing sign, which is what tells it apart from a font colour.
    """
    expected = stated_choice(
        rule.params.get("expected_color"), sorted(set(FORMAT_COLORS.values()))
    )
    if not expected:
        return False
    return every_section_matches(
        doc, rule, lambda part: excel_number_format_color(part) == expected
    )


def check_excel_number_format_currency(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The currency symbol the listed cells show.

    Excel writes the symbol either on its own or inside a ``[$symbol-locale]``
    block recording where it came from; both are read to the symbol itself,
    because the two spellings display the same thing. The full-width ``￥``
    and the half-width ``¥`` are one symbol (:func:`excel_currency_symbol_key`).
    """
    expected = {excel_currency_symbol_key(value) for value in texts(rule, "expected_symbols")}
    if not expected:
        return False
    return every_section_matches(
        doc,
        rule,
        lambda part: excel_number_format_currency(part, excel_number_format_skeleton(part))
        in expected,
    )


def check_excel_number_format_section_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """How many sections the listed cells' format code states.

    A code says what it formats by how many parts it has: one formats every
    value, two split positives from negatives, three add zero, four add
    text. A task asking for zeros to be shown as a dash is asking for at
    least three, and this is the rule that says so.
    """
    expected = rule.integer("expected_sections", minimum=1)
    comparison = relation(rule, "match", ("exactly", "at_least"), "exactly")
    if expected is None or expected > 4 or not comparison:
        return False
    return format_sections_hold(
        doc,
        rule,
        lambda selected: all(
            len(sections) == expected if comparison == "exactly" else len(sections) >= expected
            for sections in selected
        ),
    )


# ---------------------------------------------------------------------------
# Colours
# ---------------------------------------------------------------------------


def resolved_color(doc: OpenXmlPackage, color: ET.Element | None) -> str:
    """The sRGB value one colour element paints, or "" when it names none.

    A theme index is resolved through the theme the workbook relates to, an
    ``@indexed`` colour through the workbook's own palette or the legacy one,
    and a tint applies to whichever source the element states.
    """
    return spreadsheet_color_rgb(
        color, doc.excel_theme_root(), doc.excel_indexed_palette()
    )


def colors_of(
    doc: OpenXmlPackage,
    holder: ET.Element | None,
    *names: str,
) -> list[str]:
    """The sRGB values the named colour children of one element state."""
    return [
        value
        for name in names
        for value in [resolved_color(doc, first_child(holder, name))]
        if value
    ]


def colors_match(
    doc: OpenXmlPackage,
    actual: Sequence[str],
    expected: Sequence[str],
    kind: Compare,
) -> bool:
    """Whether the colours found relate to the colours asked for.

    A tinted colour is derived rather than read, and Excel and LibreOffice
    round the same tint to swatches a unit or two apart, so the comparison
    allows that much per channel; a colour that close is the same swatch to
    a reader whichever way it was stated. A theme colour asked for by name
    (``accent1``, ``Text 1``) is the hex the workbook's theme gives it
    (:func:`~.excel_dom.theme_color_rgb`), since the colours found are
    resolved to hex whether the file states them as a theme index or as
    RGB; a name the theme does not define is no colour, so it answers
    neither relation.
    """
    if not actual or not expected:
        return False
    theme = doc.excel_theme_root()
    expected = [
        theme_color_rgb(wanted, theme) if theme_color_slot(wanted) else wanted
        for wanted in expected
    ]
    if kind == Compare.NOT_EQUALS:
        return all(
            compare_color(
                value,
                wanted,
                Compare.NOT_EQUALS,
                channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
            )
            for value in actual
            for wanted in expected
        )
    return any(
        compare_color(value, wanted, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
        for value in actual
        for wanted in expected
    )


# ---------------------------------------------------------------------------
# Direct cell formatting
# ---------------------------------------------------------------------------


def excel_cell_fill(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
) -> ET.Element | None:
    """The fill one cell's style applies."""
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    fill_id = xsd_unsigned_int_value(unqualified_attr(xf, "fillId", "")) or 0
    fills = child_elements(first_descendant(doc.xml("xl/styles.xml"), "fills"), "fill")
    return fills[fill_id] if 0 <= fill_id < len(fills) else None


def cell_fill_colors(doc: OpenXmlPackage, sheet: str, address: str) -> list[str]:
    """The colours one cell's fill paints with.

    What a pattern fill paints depends on its pattern. ``none``, which is
    also what an omitted ``patternType`` means for a cell's own fill, paints
    nothing whatever colours the element carries. ``solid`` covers the cell
    in the foreground colour, so a background colour stated beside it is
    never seen; a foreground colour left unstated, or stated as automatic, is
    the automatic one, black, which is what Excel and LibreOffice paint for
    ``PatternFill(fill_type="solid", bgColor=...)``. Any other pattern draws
    the foreground colour over the background colour, so both are read. A
    gradient fill paints the colour of each of its stops
    (:func:`cell_fill_blends` tells one of several colours apart).
    """
    fill = excel_cell_fill(doc, sheet, address)
    gradient = first_child(fill, "gradientFill")
    if gradient is not None:
        return gradient_stop_colors(doc, gradient)
    pattern = first_child(fill, "patternFill")
    kind = unqualified_attr(pattern, "patternType", "none")
    if kind == "none":
        return []
    foreground = colors_of(doc, pattern, "fgColor") or [AUTOMATIC_TEXT_COLOR]
    if kind == "solid":
        return foreground
    return foreground + colors_of(doc, pattern, "bgColor")


def gradient_stop_colors(doc: OpenXmlPackage, gradient: ET.Element) -> list[str]:
    """The sRGB values the stops of one ``gradientFill`` blend between, in order."""
    return [
        value
        for stop in child_elements(gradient, "stop")
        for value in [resolved_color(doc, first_child(stop, "color"))]
        if value
    ]


def cell_fill_blends(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Whether one cell's fill is a gradient blending two colours or more.

    Such a fill is no one colour: none of its stops is the colour the cell is
    filled with, though the cell is filled, and none of them is a colour it
    is not. A gradient whose stops all repeat one colour paints it solid.
    """
    gradient = first_child(excel_cell_fill(doc, sheet, address), "gradientFill")
    return (
        gradient is not None
        and len({value.upper() for value in gradient_stop_colors(doc, gradient)}) > 1
    )


def cell_text_matches_colors(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    expected: Sequence[str],
    kind: Compare,
) -> bool:
    """Whether the text of one cell is written in the colour asked for.

    A rich-text cell is drawn run by run, and a run stating its own
    properties overrides the style's font for its piece of the text, so the
    comparison has to hold for the font of every piece. A font stating no
    colour, or ``auto``, draws its text in the automatic colour, which is
    black (see :func:`text_shows_automatic_color`): such text is not red, and
    it is black. The cell has to be on the worksheet, so a cell cleared away
    entirely shows no text whose colour could be "not" anything.
    """
    fonts = excel_cell_fonts(doc, sheet, address) if doc.excel_cell(sheet, address) is not None else []
    return bool(fonts) and all(
        colors_match(doc, colors_of(doc, font, "color") or [AUTOMATIC_TEXT_COLOR], expected, kind)
        for font in fonts
    )


AUTOMATIC_TEXT_COLOR = "000000"
"""The colour automatic text is drawn in: the window text colour, black."""


LIBREOFFICE_BUILTIN_PREFIX = "Excel Built-in "
"""What LibreOffice puts in front of an Excel built-in style's name.

LibreOffice keeps its own styles apart from Excel's, so on opening a workbook
it renames each built-in style it has no counterpart for -- ``Title`` becomes
``Excel Built-in Title`` -- and saves it under that name without the
``builtinId`` that identified it."""


def builtin_style_id(name: str) -> int | None:
    """The built-in style one recorded style name is a label of, or None.

    The LibreOffice prefix is dropped first, and the rest is looked up among
    every label :data:`BUILTIN_CELL_STYLE_NAMES` lists. That also reads a
    style LibreOffice created under its own name, such as ``Heading 1``,
    ``Accent 1`` or ``Good``, as the Excel style it corresponds to.
    """
    text = name.strip()
    if text.casefold().startswith(LIBREOFFICE_BUILTIN_PREFIX.casefold()):
        text = text[len(LIBREOFFICE_BUILTIN_PREFIX):]
    key = norm_key(text)
    return next(
        (
            builtin
            for builtin, labels in BUILTIN_CELL_STYLE_NAMES.items()
            if any(norm_key(label) == key for label in labels)
        ),
        None,
    )


def cell_style_names(doc: OpenXmlPackage, sheet: str, address: str) -> set[str]:
    """Every name the cell style one cell uses goes by, as :func:`norm_key` keys.

    That is the name the file records and, for a built-in style, every label
    :data:`BUILTIN_CELL_STYLE_NAMES` gives its id. The id is ``builtinId``,
    or, where the file records none, the one the name is a label of
    (:func:`builtin_style_id`), which is how a style LibreOffice saved is
    recognised. A cell whose format names no style reads as ``{""}``.
    """
    xf = excel_cell_xf(doc, sheet, address)
    style_id = unqualified_attr(xf, "xfId", "")
    if not style_id:
        return {""}
    cell_style = next(
        (
            item
            for item in descendants(doc.xml("xl/styles.xml"), "cellStyle")
            if unqualified_attr(item, "xfId", "") == style_id
        ),
        None,
    )
    if cell_style is None:
        return {""}
    name = unqualified_attr(cell_style, "name", "")
    builtin = xsd_unsigned_int_value(unqualified_attr(cell_style, "builtinId", ""))
    if builtin is None:
        builtin = builtin_style_id(name)
    return {
        norm_key(label)
        for label in (name, *BUILTIN_CELL_STYLE_NAMES.get(builtin, ()))
    }


EXCEL_AUTOMATIC_COLOR = frozenset({"automatic", "auto", "自动"})
"""The expected_colors a task names the automatic font colour by."""
EXCEL_NO_FILL = frozenset({"none", "nofill", "无填充"})
"""The expected_colors a task names a cell with no fill by."""


def text_shows_automatic_color(doc: OpenXmlPackage, sheet: str, address: str) -> bool:
    """Whether every piece of one cell's text is drawn in the automatic colour.

    Automatic text is drawn in the window text colour, black: a font stating
    no colour, one stating ``auto``, and one stating black all show it alike.
    """
    fonts = excel_cell_fonts(doc, sheet, address)
    return bool(fonts) and all(
        all(compare_color(value, AUTOMATIC_TEXT_COLOR, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE) for value in colors_of(doc, font, "color"))
        for font in fonts
    )


def every_cell_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    cell_holds: Callable[[str, str], bool],
    *,
    negated: bool,
    drawn: bool = True,
) -> bool:
    """Whether every listed cell satisfies a test on the worksheets the rule selects.

    The worksheets are judged as :func:`~.excel_dom.on_selected_sheets`
    judges them: one is enough for an assertion, while a negation -- a
    colour taken off, a fill cleared, a format put back -- has to hold on
    every selected worksheet holding one of the listed cells, and a
    worksheet holding none of them has nothing to answer it with. A
    negation also has to leave the listed cells holding what they held in
    the seed (:func:`~.excel_dom.seed_cells_kept`): a cell cleared, or a row
    deleted so that the row below moves up into its place, takes the colour
    or format with it rather than taking it off. With ``drawn`` a cell a
    merge covers is read as the merge's top-left cell, which draws it
    (:func:`~.cell.drawn_cells`).
    """
    cells = addresses(rule)

    def holds(sheet: str) -> bool | None:
        listed = drawn_cells(doc, sheet, cells) if drawn else cells
        if negated and all(doc.excel_cell(sheet, address) is None for address in listed):
            return None
        return all(cell_holds(sheet, address) for address in listed)

    return bool(cells) and on_selected_sheets(
        doc, rule, holds, negated, kept=(lambda _seed, _seed_sheet: cells) if negated else None
    )


def check_excel_cell_font_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour every listed cell writes its own text in.

    ``expected_colors`` "automatic" asks for the automatic colour
    (:func:`text_shows_automatic_color`), with not_equals for any other.
    Putting the automatic colour back and not_equals for a colour are
    negations, judged on every selected worksheet (:func:`every_cell_holds`).
    """
    expected = texts(rule, "expected_colors")
    kind = stated_comparison(rule, "color_comparison")
    if kind is None:
        return False
    if len(expected) == 1 and norm_key(expected[0]) in EXCEL_AUTOMATIC_COLOR:
        wanted = kind != Compare.NOT_EQUALS
        return every_cell_holds(
            doc,
            rule,
            lambda sheet, address: text_shows_automatic_color(doc, sheet, address) == wanted,
            negated=wanted,
        )
    return every_cell_holds(
        doc,
        rule,
        lambda sheet, address: cell_text_matches_colors(doc, sheet, address, expected, kind),
        negated=kind == Compare.NOT_EQUALS,
    )


def check_excel_cell_fill_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour every listed cell is filled with.

    ``expected_colors`` "none" asks that the cell paints no fill (No Fill),
    with not_equals for any fill. A white fill is not No Fill: it hides the
    gridlines the cell would otherwise show. A cell painting no fill is not
    filled in any colour, so it satisfies not_equals for every colour; the
    cell has to be on the worksheet, so a cell cleared away entirely
    satisfies no negation. A gradient of one colour is filled in it; one
    blending several colours is filled but in no one of them, and is not
    filled in a colour only when none of its stops is it. Clearing the fill
    and not_equals for a colour are negations, judged on every selected
    worksheet (:func:`every_cell_holds`).
    """
    expected = texts(rule, "expected_colors")
    kind = stated_comparison(rule, "color_comparison")
    if kind is None:
        return False
    if len(expected) == 1 and norm_key(expected[0]) in EXCEL_NO_FILL:
        wanted = kind != Compare.NOT_EQUALS
        return every_cell_holds(
            doc,
            rule,
            lambda sheet, address: (not cell_fill_colors(doc, sheet, address)) == wanted,
            negated=wanted,
        )

    def filled_as_asked(sheet: str, address: str) -> bool:
        colors = cell_fill_colors(doc, sheet, address)
        if kind == Compare.NOT_EQUALS and not colors:
            return bool(expected) and doc.excel_cell(sheet, address) is not None
        if kind != Compare.NOT_EQUALS and cell_fill_blends(doc, sheet, address):
            return False
        return colors_match(doc, colors, expected, kind)

    return every_cell_holds(doc, rule, filled_as_asked, negated=kind == Compare.NOT_EQUALS)


def border_side_colors(doc: OpenXmlPackage, side: ET.Element | None) -> list[str]:
    """The colour one drawn border side is drawn in.

    A side stating no colour, or ``auto``, is drawn in the automatic colour,
    black, as automatic text is (:data:`AUTOMATIC_TEXT_COLOR`).
    """
    return colors_of(doc, side, "color") or [AUTOMATIC_TEXT_COLOR]


def cell_side_colors(doc: OpenXmlPackage, sheet: str, address: str, name: str) -> list[str]:
    """The colours the line along one side of a cell is drawn in, [] when not all of it is drawn.

    An edge is the line either cell sharing it draws there, as
    :func:`~.cell.edge_lines` reads it: a bottom border on B2 is the top edge
    of B3. Where both cells draw a line, the wider one
    (:data:`~.cell.EDGE_LINE_WEIGHTS`) is drawn, in its colour, and of two
    lines of one width the line of the cell to the right or below, as
    LibreOffice draws it. The edge of a merged cell is the merge's, read
    piece by piece, as Excel draws each piece from the cell the merge covers
    there and as LibreOffice draws the whole edge from one corner cell, and
    every reading of every piece has to draw a line: a border given to a
    merge's top-left cell alone draws no right or bottom edge. The colours
    are every colour those readings draw, whatever their styles, which is
    :func:`~.cell.check_excel_cell_border_style`'s question. A side that
    states a colour but no line style draws no line, so its colour is never
    seen. The diagonal is the cell's own, and is drawn only in the
    directions its ``diagonalUp`` and ``diagonalDown`` flags turn on, so a
    diagonal line with neither flag is not there to have a colour.
    """
    if name not in EDGE_NEIGHBOURS:
        border = excel_cell_border_element(doc, sheet, address)
        side = first_child(border, name)
        flagged = any(is_set(unqualified_attr(border, flag, "")) for flag in ("diagonalUp", "diagonalDown"))
        return border_side_colors(doc, side) if flagged and excel_border_line_drawn(side) else []
    lines = edge_lines(doc, sheet, address, name)
    if not lines or any(line is None for line in lines):
        return []
    return list(dict.fromkeys(color for line in lines for color in border_side_colors(doc, line)))


def check_excel_cell_border_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour the listed cells are bordered in.

    ``all`` asks about every one of the four edges, as in
    :func:`~.cell.check_excel_cell_border_style`: a box with one red edge is
    not a red box. Each named side is read by :func:`cell_side_colors`, so
    an edge the neighbouring cell draws counts, a merged cell's edge is the
    merge's, every piece of it drawn in a stated colour, and a side not
    drawn all along has no colour, answering neither equals nor not_equals.
    A side drawn in the automatic colour records no colour child at all, or
    one stating ``auto``, and Excel and LibreOffice draw it black, so it is
    black and not any other colour. Where two lines of one width meet on an
    edge in different colours, the line of the cell to the right or below is
    the one LibreOffice draws, and its colour is the edge's. not_equals is a
    negation, judged on every selected worksheet (:func:`every_cell_holds`);
    each listed cell is read itself, a cell a merge covers by the merge's
    edges it lies on.
    """
    expected = texts(rule, "expected_colors")
    side = excel_border_side_name(text_value(rule, "border_side"))
    kind = stated_comparison(rule, "color_comparison")
    if not expected or side not in BORDER_STYLED_SIDES or kind is None:
        return False

    def side_holds(sheet: str, address: str, name: str) -> bool:
        found = cell_side_colors(doc, sheet, address, name)
        if kind == Compare.NOT_EQUALS:
            return colors_match(doc, found, expected, kind)
        return bool(found) and all(colors_match(doc, [value], expected, kind) for value in found)

    return every_cell_holds(
        doc,
        rule,
        lambda sheet, address: all(
            side_holds(sheet, address, name) for name in excel_border_named_sides(side)
        ),
        negated=kind == Compare.NOT_EQUALS,
        drawn=False,
    )


def check_excel_cell_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the named cell style every listed cell uses.

    A built-in style answers to each name it goes by, so a task asking for
    ``Title`` is answered by a Chinese workbook's ``标题`` and the other way
    round.
    """
    expected = [key for value in texts(rule, "expected_styles") if (key := norm_key(value))]
    cells = addresses(rule)
    return bool(expected and cells) and any(
        all(
            cell_style_names(doc, sheet, address) & set(expected)
            for address in cells
        )
        for sheet in sheets(doc, rule)
    )


def check_excel_cell_styled(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check that every listed cell uses a cell style other than the default."""
    cells = addresses(rule)
    return bool(cells) and any(
        all(
            not cell_style_names(doc, sheet, address) & set(DEFAULT_CELL_STYLES)
            for address in cells
        )
        for sheet in sheets(doc, rule)
    )


def check_excel_sheet_tab_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour a worksheet's tab is painted.

    not_equals is a negation and holds on every selected worksheet
    (:func:`~.excel_dom.on_selected_sheets`); a tab painted no colour is
    painted none of the colours named.
    """
    expected = texts(rule, "expected_colors")
    kind = stated_comparison(rule, "color_comparison")
    if kind is None:
        return False
    negated = kind == Compare.NOT_EQUALS

    def holds(sheet: str) -> bool:
        colors = colors_of(doc, first_child(doc.excel_sheet_root(sheet), "sheetPr"), "tabColor")
        if negated and not colors:
            return bool(expected)
        return colors_match(doc, colors, expected, kind)

    return on_selected_sheets(doc, rule, holds, negated)


# ---------------------------------------------------------------------------
# Conditional formats
# ---------------------------------------------------------------------------


def painted_cells(block: ET.Element) -> str:
    """The cells one conditional-format block paints.

    A worksheet states them as the block's ``sqref``, and the extension list
    that carries the conditional formats added in Excel 2010 states them as a
    child element instead.
    """
    return unqualified_attr(block, "sqref", "") or text_of_xml(
        first_child(block, "sqref")
    )


Area = tuple[int, int, int, int]
"""One rectangle of cells: first column, first row, last column, last row."""


def range_areas(value: str) -> list[Area] | None:
    """The rectangles one list of ranges covers, or None when one is unreadable.

    The list is separated by spaces, as ``sqref`` writes it, or by commas, as
    the formula bar does. A range may be one cell, two corners, whole
    columns (``D:D``) or whole rows (``3:5``); anchoring is ignored.
    """
    areas: list[Area] = []
    for item in re.split(r"[\s,]+", str(value or "").replace("$", "").strip()):
        if not item:
            continue
        first, _, last = item.rpartition("!")[2].partition(":")
        last = last or first
        if re.fullmatch(r"[A-Za-z]{1,3}", first) and re.fullmatch(r"[A-Za-z]{1,3}", last):
            columns = sorted((excel_column_index(first), excel_column_index(last)))
            areas.append((columns[0], 1, columns[1], EXCEL_MAX_ROW))
            continue
        if first.isdigit() and last.isdigit():
            rows = sorted((int(first), int(last)))
            areas.append((1, rows[0], EXCEL_MAX_COLUMN, rows[1]))
            continue
        start, end = excel_cell_coordinates(first), excel_cell_coordinates(last)
        if min(*start, *end) <= 0:
            return None
        areas.append(
            (min(start[0], end[0]), min(start[1], end[1]),
             max(start[0], end[0]), max(start[1], end[1]))
        )
    return areas


def area_inside(inner: Area, outer: Area) -> bool:
    """Whether one rectangle lies wholly inside another."""
    return (
        outer[0] <= inner[0]
        and outer[1] <= inner[1]
        and inner[2] <= outer[2]
        and inner[3] <= outer[3]
    )


def bare_column(asked: str) -> int | None:
    """The column a range naming one whole column by its letter (``F``, ``F:F``) names, else None."""
    column = re.fullmatch(
        r"([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?", str(asked or "").replace("$", "").strip()
    )
    if column and (column.group(2) or column.group(1)).upper() == column.group(1).upper():
        return excel_column_index(column.group(1))
    return None


def paints_asked_cells(painted: str, asked: str) -> bool:
    """Whether a conditional format's range paints the cells a rule names.

    Every asked-for cell has to be painted: a format over ``F3:F32`` paints
    ``F3:F32`` and ``F5``, but a format over ``F3`` does not paint
    ``F3:F32``, however the two spell alike. A bare column letter asks that
    the format be applied down that column, which is a range lying inside
    it. An asked-for range spread over several of the format's areas is
    checked cell by cell.
    """
    stated = range_areas(painted)
    if not stated:
        return False
    index = bare_column(asked)
    if index is not None:
        return any(area[0] == area[2] == index for area in stated)
    wanted = range_areas(asked)
    if not wanted:
        return False
    for area in wanted:
        if any(area_inside(area, outer) for outer in stated):
            continue
        cells = (area[2] - area[0] + 1) * (area[3] - area[1] + 1)
        if cells > 4096 or not all(
            any(area_inside((column, row, column, row), outer) for outer in stated)
            for column in range(area[0], area[2] + 1)
            for row in range(area[1], area[3] + 1)
        ):
            return False
    return True


def paints_some_asked_cell(painted: str, asked: str) -> bool:
    """Whether a conditional format's range reaches any cell a rule names.

    A bare column letter names the whole column, so a format anywhere down
    it reaches it.
    """
    return any(
        outer[0] <= inner[2]
        and inner[0] <= outer[2]
        and outer[1] <= inner[3]
        and inner[1] <= outer[3]
        for outer in range_areas(painted) or []
        for inner in range_areas(asked) or []
    )


TEXT_CONDITION_KINDS = ("containsText", "notContainsText", "beginsWith", "endsWith")
"""The conditions a rule states as a text to look for, in ``@text`` beside its formula."""

STRING_LITERAL = r'"(?:[^"]|"")*"'
_CELL_IN_FORMULA = re.compile(r"(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_.(!\[])")
"""A cell reference inside a conditional-format formula. The trailing guard
keeps a function such as ``LOG10(`` from reading as the cell ``LOG10``."""


def _canonical_cell(match: "re.Match[str]", row0: int, col0: int, one_column: bool, one_row: bool) -> str:
    """One cell reference rewritten so an equivalent format over a differently placed
    single-column or single-row region keys the same: a relative reference along the
    varying axis becomes its offset from the region's top-left, and the anchor of an
    axis the region does not vary along (which decides nothing there) is dropped. A
    single cell varies along neither, so every reference over it is keyed as the cell
    it reads, however it is anchored."""
    col_dollar, col, row_dollar, row = match.groups()
    if one_column:
        col_part = col
    elif one_row and not col_dollar:
        col_part = f"C[{excel_column_index(col) - col0}]"
    else:
        col_part = f"{col_dollar}{col}"
    if one_row:
        row_part = row
    elif one_column and not row_dollar:
        row_part = f"R[{int(row) - row0}]"
    else:
        row_part = f"{row_dollar}{row}"
    return col_part + row_part


def formula_key(value: object, cells: str = "") -> str:
    """One conditional-format formula as it is compared.

    The leading ``=`` is dropped. A format painting cells of one column reads the same
    cells whether a reference anchors its column or not, and likewise a one-row format
    for the row, so over ``cells`` that anchor is dropped; over a single cell both are.
    Along the axis the region
    varies in, a relative reference is Excel's per-cell reference anchored at the
    region's top-left, so it is keyed as its offset from that top-left -- a whole-column
    format entered as ``B1`` over ``B1:B1048576`` and one entered as ``B2`` over
    ``B2:B13`` read the same cell and key alike. Across several columns or rows the
    anchor decides which cells each one reads and is kept.
    """
    text = str(value or "").strip().lstrip("=")
    areas = range_areas(cells) if cells else None
    if not areas:
        return text
    one_column = len({area[0] for area in areas} | {area[2] for area in areas}) == 1
    one_row = len({area[1] for area in areas} | {area[3] for area in areas}) == 1
    if not (one_column or one_row):
        return text
    row0 = min(area[1] for area in areas)
    col0 = min(area[0] for area in areas)
    parts = re.split(f"({STRING_LITERAL})", text)
    for index in range(0, len(parts), 2):
        parts[index] = _CELL_IN_FORMULA.sub(
            lambda m: _canonical_cell(m, row0, col0, one_column, one_row), parts[index]
        )
    return "".join(parts)


def formula_moved(formula: str, cells: str, asked_cells: str) -> str:
    """One formula of a format over ``cells`` as it reads from the top-left of ``asked_cells``.

    A conditional-format formula is written for the top-left cell of the
    range it paints and read in each other cell with its relative references
    moved by that cell's offset (:func:`excel_shift_formula`). A
    format painting a whole row band as ``$G2="Pending"`` over ``A2:H11`` so
    tests ``$G2="Pending"`` in ``G2`` too, and one entered over ``A1:H11`` as
    ``$G1="Pending"`` tests ``$G2="Pending"`` in ``A2``: moved to the cells a
    task names, a stored formula reads as the one the task writes for them,
    whatever range the format was entered over.
    """
    stored = range_areas(cells)
    asked = range_areas(asked_cells)
    if not stored or not asked:
        return formula
    columns = min(area[0] for area in asked) - min(area[0] for area in stored)
    rows = min(area[1] for area in asked) - min(area[1] for area in stored)
    if not (columns or rows):
        return formula
    return excel_shift_formula(formula, columns, rows)


def literal_text(formula: str) -> str | None:
    """The text a formula that is one string literal stands for, or None when it is not one."""
    match = re.fullmatch(STRING_LITERAL, formula.strip())
    return match.group(0)[1:-1].replace('""', '"') if match else None


def numeric_operand(formula: str) -> float | None:
    """The number a condition that is one number states, a percentage as its value; None for anything else."""
    text = str(formula or "").strip()
    percent = text.endswith("%")
    number = finite_float_text(text[:-1].strip() if percent else text)
    if number is None:
        return None
    return number / 100 if percent else number


CELL_IN_NAME_POSITION = re.compile(r"[A-Za-z]{1,3}[0-9]{1,7}")
"""An identifier that is a cell reference rather than a name."""


def workbook_names(doc: OpenXmlPackage) -> set[str]:
    """The names a formula of the workbook can read, as :func:`norm_key` keys: its defined names and its tables'."""
    defined = {
        norm_key(unqualified_attr(item, "name", ""))
        for item in descendants(doc.xml("xl/workbook.xml"), "definedName")
    }
    return defined | {name for table in workbook_tables(doc) for name in table.names}


def reads_undefined_name(formula: str, defined: set[str]) -> bool:
    """Whether a formula reads a name the workbook does not define, which makes it the error ``#NAME?``.

    A bare word in a condition is such a name: ``At Risk`` written without its
    quotation marks is no text, and a rule testing it never matches a cell.
    Cell references, whole-column ranges (``B:B``), ``TRUE`` and ``FALSE``,
    and the letters of a number's exponent or of an error literal are not
    names. An absolute marker inside a reference is dropped first, so the
    column letter of ``G$6`` is read as part of the cell and not a name.
    """
    code = excel_formula_code(str(formula or "").strip().lstrip("=")).replace("$", "")
    for match in FORMULA_NAME_TOKEN.finditer(code):
        name = match.group(1)
        before = code[: match.start()].rstrip()[-1:]
        rest = code[match.end():].lstrip()
        if (
            name is None
            or code[match.start() - 1 : match.start()] in tuple("0123456789.#$")
            or rest[:1] in ("(", "!", "[", ":")
            or before == ":"
            or re.match(r":\s*[\w.]+!", rest)
            or CELL_IN_NAME_POSITION.fullmatch(name)
            or name.upper() in ("TRUE", "FALSE")
        ):
            continue
        if norm_key(name) not in defined:
            return True
    return False


TEXT_CONDITION_TESTS: dict[str, tuple[str, ...]] = {
    "containsText": ("NOT(ISERROR(SEARCH({text},{cell})))", "ISNUMBER(SEARCH({text},{cell}))"),
    "notContainsText": ("ISERROR(SEARCH({text},{cell}))", "NOT(ISNUMBER(SEARCH({text},{cell})))"),
    "beginsWith": ("LEFT({cell},LEN({text}))={text}", "LEFT({cell},{length})={text}"),
    "endsWith": ("RIGHT({cell},LEN({text}))={text}", "RIGHT({cell},{length})={text}"),
}
"""The formulas that test a text condition, as Excel and LibreOffice write them.

``{text}`` is the quoted ``@text``, ``{length}`` its length and ``{cell}``
the first cell the format paints, which the formula's relative reference is
read from. ``SEARCH`` ignores case, as the condition does, where ``FIND``
would not.
"""


def comparable_formula(formula: str) -> str:
    """A formula with its spacing, anchoring and letter case made uniform outside its text literals.

    The literals keep their spacing and lose only their case, which the text
    conditions ignore.
    """
    parts = re.split(f"({STRING_LITERAL})", formula.strip().lstrip("="))
    return "".join(
        part.casefold() if index % 2 else re.sub(r"[\s$]", "", part).upper()
        for index, part in enumerate(parts)
    )


def first_painted_cells(areas: Sequence[Area]) -> set[tuple[int, int]]:
    """The cells, as (column, row), a format's formula may be written for: the
    top-left of its first range, or of all its ranges together."""
    return {(areas[0][0], areas[0][1]), (min(a[0] for a in areas), min(a[1] for a in areas))}


def tests_text(kind: str, formula: str, text: str, cells: str) -> bool:
    """Whether one formula tests the text condition ``kind`` (a ``cfRule`` type) for ``text`` against the cells it paints."""
    areas = range_areas(cells)
    if not areas:
        return False
    quoted = f'"{text.replace(chr(34), chr(34) * 2)}"'
    actual = comparable_formula(formula)
    return any(
        actual
        == comparable_formula(
            template.format(
                text=quoted,
                length=len(text),
                cell=excel_address_from_coordinates(column, row),
            )
        )
        for template in TEXT_CONDITION_TESTS.get(kind, ())
        for column, row in first_painted_cells(areas)
    )


def stated_conditions(conditional_rule: ET.Element, cells: str, asked_cells: str = "") -> list[str]:
    """The conditions one conditional-format rule over ``cells`` states, as its formulas are compared.

    Each formula is read as it stands at the top-left of ``asked_cells``
    (:func:`formula_moved`) and keyed over them (:func:`formula_key`), so it
    compares with a formula a task writes for those cells; ``asked_cells``
    defaults to the rule's own ``cells``.

    A rule looking for a text states it in ``@text``, which is what the
    dialog shows, and in the formula that tests it, which is what Excel
    evaluates. Such a rule states a condition only when it has a formula and
    every formula tests that text in one of the ways
    :data:`TEXT_CONDITION_TESTS` lists; it then states the text and the
    formulas. A dialog entry the formula does not carry, or a formula that is
    not such a test -- a bare word, which Excel reads as an undefined name --
    names no condition at all.
    """
    formulas = [
        text_of_xml(formula)
        for formula in (
            *child_elements(conditional_rule, "formula"),
            *child_elements(conditional_rule, "f"),
        )
    ]
    asked_cells = asked_cells or cells

    def keyed(formula: str) -> str:
        return formula_key(formula_moved(formula, cells, asked_cells), asked_cells)

    kind = unqualified_attr(conditional_rule, "type", "")
    if kind not in TEXT_CONDITION_KINDS:
        return [keyed(formula) for formula in formulas]
    text = unqualified_attr(conditional_rule, "text", "")
    if text and formulas and all(tests_text(kind, formula, text, cells) for formula in formulas):
        return [
            f'"{text.replace(chr(34), chr(34) * 2)}"',
            *(keyed(formula) for formula in formulas),
        ]
    return []


def asked_formula_cells(cells: str, wanted_cells: str) -> str:
    """The cells a task's formula is written for, given a stored rule over ``cells``.

    They are ``wanted_cells``, the cells the task asks the format be applied
    to. A task asking for a format down a bare column (``F`` or ``F:F``) names
    no top-left of its own: any range down the column answers it
    (:func:`paints_asked_cells`), and its formula is written for the first
    cell the format paints, so they are the stored rule's cells; so they are
    too when the task names no cells.
    """
    return wanted_cells if wanted_cells and bare_column(wanted_cells) is None else cells


def condition_matches(stated: str, wanted: str, asked_cells: str) -> bool:
    """Whether one stated condition is the one a task names.

    Both are compared whole, a number as a number. The stated condition is
    the stored formula moved to and keyed over ``asked_cells``, the cells the
    task's formula is written for (:func:`stated_conditions`,
    :func:`asked_formula_cells`), and the task's formula is keyed over the
    same cells, so a relative reference each author anchored at the top-left
    of their own range matches whatever shape either range has. A condition
    that is one string literal, as a rule comparing cells to a text states
    it, is also the text it stands for, which is how a task names that text.
    A number the task names is a threshold and matches only a number, a
    percentage read as its value: a quoted ``"70"`` is a text, which Excel
    and LibreOffice never rank against a number.
    """
    asked = formula_key(wanted, asked_cells)
    threshold = numeric_operand(asked)
    if threshold is not None:
        value = numeric_operand(stated)
        return value is not None and math.isclose(value, threshold, rel_tol=1e-12, abs_tol=1e-15)
    if excel_values_match(stated, asked):
        return True
    text = literal_text(stated)
    if text is None:
        return False
    asked_text = literal_text(asked)
    return excel_values_match(text, asked if asked_text is None else asked_text)


def kind_matches(conditional_rule: ET.Element, wanted: str) -> bool:
    """Whether one conditional-format rule tests the condition asked for."""
    kind, flags = RULE_KINDS[wanted]
    if norm_key(unqualified_attr(conditional_rule, "type", "")) != norm_key(kind):
        return False
    try:
        return all(
            xsd_boolean_value(
                unqualified_attr(conditional_rule, attribute, RULE_KIND_FLAG_DEFAULTS[attribute])
            )
            == expected
            for attribute, expected in flags
        )
    except KeyError:
        return False


COMPARISON_OPERATORS: dict[str, tuple[str, str]] = {
    "=": ("equal", "equal"),
    "<>": ("notEqual", "notEqual"),
    ">": ("greaterThan", "lessThan"),
    ">=": ("greaterThanOrEqual", "lessThanOrEqual"),
    "<": ("lessThan", "greaterThan"),
    "<=": ("lessThanOrEqual", "greaterThanOrEqual"),
}
"""Each comparison a formula makes, as the cell-value operator it is with the
compared cell on its left and on its right: ``D5>150`` and ``150<D5`` both
keep the cells greater than 150."""

TEXT_CONDITION_OPERATORS: dict[str, str] = {
    "containsText": "containsText",
    "notContainsText": "notContains",
    "beginsWith": "beginsWith",
    "endsWith": "endsWith",
}
"""The ``operator`` Excel and LibreOffice write beside each text condition's type."""


def one_comparison(formula: str) -> tuple[str, str, str] | None:
    """The left side, the operator and the right side of a formula that is one comparison, or None.

    Comparison binds loosest of Excel's operators, so a formula comparing
    once outside any parentheses, braces, quoted names and string literals is
    that comparison of its two sides whole: ``D5>150+E5`` compares D5 with
    ``150+E5``. A formula comparing twice at that level -- ``D5>150=TRUE``
    -- compares the result of a comparison, and is none.
    """
    source = str(formula or "").strip().lstrip("=")
    code = excel_formula_code(source)
    found: list[tuple[int, str]] = []
    depth = 0
    quoted = False
    index = 0
    while index < len(code):
        char = code[index]
        if char == "'":
            quoted = not quoted
        elif quoted:
            pass
        elif char in "({":
            depth += 1
        elif char in ")}":
            depth -= 1
        elif depth == 0 and char in "<>=":
            operator = code[index : index + 2] if code[index : index + 2] in ("<=", ">=", "<>") else char
            found.append((index, operator))
            index += len(operator)
            continue
        index += 1
    if len(found) != 1:
        return None
    position, operator = found[0]
    left, right = source[:position].strip(), source[position + len(operator):].strip()
    return (left, operator, right) if left and right else None


CELL_REFERENCE = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})")
"""One cell reference, its column and row each with its anchor."""


def reads_each_painted_cell(reference: str, areas: Sequence[Area]) -> bool:
    """Whether a reference in a format's formula reads, in every cell the format paints, that cell itself.

    The formula is written for the format's first cell (:func:`first_painted_cells`)
    and read in each other cell with its relative references moved by that
    cell's offset, so the reference has to be that first cell, relative
    along each axis the format spans more than one cell of; an anchor along
    an axis it does not vary in moves nothing.
    """
    match = CELL_REFERENCE.fullmatch(reference.strip())
    if match is None:
        return False
    column_anchor, column, row_anchor, row = match.groups()
    one_column = len({area[0] for area in areas} | {area[2] for area in areas}) == 1
    one_row = len({area[1] for area in areas} | {area[3] for area in areas}) == 1
    return (
        (excel_column_index(column), int(row)) in first_painted_cells(areas)
        and (one_column or not column_anchor)
        and (one_row or not row_anchor)
    )


def equivalent_rules(conditional_rule: ET.Element, cells: str) -> list[ET.Element]:
    """The cell-value and text rules an expression rule over ``cells`` keeps exactly the cells of.

    An expression whose one formula compares each painted cell itself with
    an operand (:func:`one_comparison`, :func:`reads_each_painted_cell`) --
    ``D5>150`` or ``150<D5`` over ``D5:D19`` -- keeps the cells a cell-value
    rule comparing them with that operand keeps, and one that is the test a
    text rule evaluates (:data:`TEXT_CONDITION_TESTS`) --
    ``ISNUMBER(SEARCH("Review",I5))`` over ``I5:I19`` -- keeps the cells
    that text rule keeps. Each such rule is returned as Excel writes it,
    with its type, its operator, its formula and, for a text rule, its
    ``@text``, so the selector reads it as it reads that rule; the format it
    paints with stays the expression's own. ``FIND`` heeds case where a text
    rule does not, so a test written with it keeps other cells and is no
    text rule.
    """
    if norm_key(unqualified_attr(conditional_rule, "type", "")) != "expression":
        return []
    elements = [*child_elements(conditional_rule, "formula"), *child_elements(conditional_rule, "f")]
    areas = range_areas(cells)
    if len(elements) != 1 or not areas:
        return []
    formula = text_of_xml(elements[0])

    def written(kind: str, operator: str, operand: str, text: str = "") -> ET.Element:
        stated = {"type": kind, "operator": operator, **({"text": text} if text else {})}
        element = ET.Element(conditional_rule.tag, stated)
        ET.SubElement(element, elements[0].tag).text = operand
        return element

    found: list[ET.Element] = []
    comparison = one_comparison(formula)
    if comparison is not None:
        left, operator, right = comparison
        if reads_each_painted_cell(left, areas):
            found.append(written("cellIs", COMPARISON_OPERATORS[operator][0], right))
        if reads_each_painted_cell(right, areas):
            found.append(written("cellIs", COMPARISON_OPERATORS[operator][1], left))
    for literal in re.findall(STRING_LITERAL, formula):
        text = literal[1:-1].replace('""', '"')
        found.extend(
            written(kind, operator, formula, text)
            for kind, operator in TEXT_CONDITION_OPERATORS.items()
            if text and tests_text(kind, formula, text, cells)
        )
    return found


def conditional_blocks(root: ET.Element | None) -> Iterator[tuple[str, ET.Element]]:
    """Every conditional-format rule of one worksheet, with the cells it paints."""
    for block in descendants(root, "conditionalFormatting"):
        cells = painted_cells(block)
        for conditional_rule in child_elements(block, "cfRule"):
            yield cells, conditional_rule


def conditional_formats(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    sheet: str,
    *,
    touching: bool = False,
) -> Iterator[ET.Element]:
    """The conditional-format rules of one worksheet a rule's selector picks out.

    A selector the rule leaves out asks nothing, so a rule stating only a
    worksheet reads every conditional format that worksheet carries. A
    selector the rule states but this module does not offer picks out nothing,
    so an unknown condition or comparison never widens the rule. A stated
    formula names a whole condition and is compared whole, a number as a
    number: a threshold of ``1000`` is not answered by ``10000`` or by
    ``$D6>1000`` (see :func:`stated_conditions` and :func:`condition_matches`
    for the forms one condition is written in). A ``between`` or
    ``notBetween`` rule is named by both of its bounds, each one of the
    stated formulas (:func:`states_two_bounds`). The extension list states
    its formulas as ``xm:f``. A rule whose condition reads a name the
    workbook does not define -- a text compared without its quotation marks
    -- is an error that matches no cell (:func:`reads_undefined_name`), so it
    paints nothing and is never picked out. An expression rule keeping
    exactly the cells a cell-value or text rule keeps answers a selector as
    that rule too (:func:`equivalent_rules`): ``D5>150`` over ``D5:D19`` is
    a cell-value rule greater than ``150``.

    ``touching`` widens ``applies_to`` from the cells a format has to paint
    to the cells it may not reach: a format is kept when it paints any one of
    them, which is what asking for them to be cleared has to find.
    """
    wanted_cells = text_value(rule, "applies_to")
    wanted_kind = choice(rule, "rule_kind", tuple(RULE_KINDS))
    if text_value(rule, "rule_kind") and not wanted_kind:
        return
    wanted_operator = choice(rule, "operator", OPERATORS)
    if text_value(rule, "operator") and not wanted_operator:
        return
    wanted_formulas = texts(rule, "formulas")
    wanted_rank = rule.integer("rank", minimum=1)
    defined = workbook_names(doc)

    def answers(conditional_rule: ET.Element, cells: str) -> bool:
        if wanted_kind and not kind_matches(conditional_rule, wanted_kind):
            return False
        if wanted_operator and norm_key(
            unqualified_attr(conditional_rule, "operator", "")
        ) != norm_key(wanted_operator):
            return False
        if wanted_formulas:
            asked_cells = asked_formula_cells(cells, wanted_cells)
            conditions = stated_conditions(conditional_rule, cells, asked_cells)
            matched = [
                any(condition_matches(stated, value, asked_cells) for value in wanted_formulas)
                for stated in conditions
            ]
            if not (all(matched) if states_two_bounds(conditional_rule, conditions) else any(matched)):
                return False
        return wanted_rank is None or wanted_rank == xsd_unsigned_int_value(
            unqualified_attr(conditional_rule, "rank", "")
        )

    for cells, conditional_rule in conditional_blocks(doc.excel_sheet_root(sheet)):
        if wanted_cells and not (
            paints_some_asked_cell(cells, wanted_cells)
            if touching
            else paints_asked_cells(cells, wanted_cells)
        ):
            continue
        if norm_key(unqualified_attr(conditional_rule, "type", "")) in FORMULA_CONDITION_KINDS and any(
            reads_undefined_name(text_of_xml(formula), defined)
            for formula in (
                *child_elements(conditional_rule, "formula"),
                *child_elements(conditional_rule, "f"),
            )
        ):
            continue
        if answers(conditional_rule, cells) or any(
            answers(equivalent, cells) for equivalent in equivalent_rules(conditional_rule, cells)
        ):
            yield conditional_rule


RANGE_OPERATORS = frozenset(norm_key(operator) for operator in ("between", "notBetween"))
"""The cell-value comparisons whose condition is two formulas, the range's two bounds."""


def states_two_bounds(conditional_rule: ET.Element, conditions: Sequence[str]) -> bool:
    """Whether a rule compares cells with a range, whose two bounds are both its condition.

    Such a rule tests between two formulas, so a task names it by both: every
    bound has to be one of the formulas the task states, and one bound alone
    does not describe it -- ``between 60 and 999`` is not ``between 60 and 100``.
    """
    return (
        norm_key(unqualified_attr(conditional_rule, "type", "")) == "cellis"
        and norm_key(unqualified_attr(conditional_rule, "operator", "")) in RANGE_OPERATORS
        and len(conditions) > 1
    )


def rule_differential(doc: OpenXmlPackage, conditional_rule: ET.Element) -> ET.Element | None:
    """The differential format one conditional-format rule paints with, or None when it names none.

    A rule of the worksheet names one of the stylesheet's ``dxfs`` by
    ``dxfId``; a rule Excel 2010 keeps in the extension list carries its own
    as an inline ``x14:dxf``.
    """
    if is_extension_rule(conditional_rule):
        return first_child(conditional_rule, "dxf", ns=X14_NS)
    return excel_dxf(doc, unqualified_attr(conditional_rule, "dxfId", ""))


def conditional_dxfs(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    sheet: str,
    *,
    painted: bool = True,
    filled: bool = False,
    told_only: bool = False,
) -> list[ET.Element] | None:
    """The differential formats the selected conditional-format rules paint with, or None when one of them is untold.

    A selected rule painting with a differential format (:func:`rule_differential`)
    is untold when the order it paints in among the rules reaching its cells
    is not settled (:func:`priority_shared`), and, with ``painted``, when a
    rule painting before it may paint those cells instead
    (:func:`painted_over`); with ``filled`` also when a colour scale reaches
    them (:func:`scaled_over`). A rule asking how every such format paints,
    or how many there are, cannot be answered either way. With
    ``told_only`` an untold rule is left out instead: a rule asking whether
    one selected format paints something is answered by the formats that are
    shown, and an untold one may not be.
    """
    placed = placed_rules(doc, sheet)
    found: list[ET.Element] = []
    stated_cells = text_value(rule, "applies_to")
    asked = range_areas(stated_cells) if stated_cells else None

    def told(target: PlacedRule | None) -> bool:
        if target is None or priority_shared(placed, target):
            return False
        reach = [
            shared
            for area in target.areas
            for other in (asked or [area])
            if (shared := area_intersection(area, other)) is not None
        ]
        return not (painted and painted_over(doc, placed, target, reach)) and not (
            filled and scaled_over(placed, target, reach)
        )

    for conditional_rule in conditional_formats(doc, rule, sheet):
        differential = rule_differential(doc, conditional_rule)
        if differential is None:
            continue
        if not told(next((item for item in placed if item.element is conditional_rule), None)):
            if told_only:
                continue
            return None
        found.append(differential)
    return found


class PlacedRule(NamedTuple):
    """One conditional-format rule of a worksheet, with the cells it paints, its priority and its block.

    ``block`` counts the worksheet's ``conditionalFormatting`` blocks, the
    extension list's after the worksheet's own, in the order the file
    writes them.
    """

    element: ET.Element
    cells: str
    areas: list[Area]
    priority: int | None
    block: int


def placed_rules(doc: OpenXmlPackage, sheet: str) -> list[PlacedRule]:
    """Every conditional-format rule of one worksheet, the extension list's among them, in file order.

    The rules are those :func:`conditional_blocks` reads, each with the
    index of its block. A ``priority`` that is not a number reads as None.
    An Excel 2010 extension twin (:func:`twinned`) states no priority of its
    own -- Excel and LibreOffice write it without one -- since it is the 2006
    rule written again: it takes that rule's priority and block, and paints
    where that rule does in the order.
    """
    placed = [
        PlacedRule(
            conditional_rule,
            cells,
            range_areas(cells) or [],
            xsd_int_value(unqualified_attr(conditional_rule, "priority", "")),
            index,
        )
        for index, block in enumerate(descendants(doc.excel_sheet_root(sheet), "conditionalFormatting"))
        for cells in [painted_cells(block)]
        for conditional_rule in child_elements(block, "cfRule")
    ]
    mains = {
        twin_id: item
        for item in reversed(placed)
        if not is_extension_rule(item.element) and (twin_id := extension_twin_id(item.element))
    }
    return [
        item._replace(priority=main.priority, block=main.block)
        if item.priority is None
        and is_extension_rule(item.element)
        and (main := mains.get(unqualified_attr(item.element, "id", "").strip())) is not None
        else item
        for item in placed
    ]


def area_intersection(first: Area, second: Area) -> Area | None:
    """The rectangle two rectangles share, or None when they share no cell."""
    shared = (
        max(first[0], second[0]),
        max(first[1], second[1]),
        min(first[2], second[2]),
        min(first[3], second[3]),
    )
    return shared if shared[0] <= shared[2] and shared[1] <= shared[3] else None


def areas_meet(first: Sequence[Area], second: Sequence[Area]) -> bool:
    """Whether two lists of rectangles share a cell."""
    return any(area_intersection(one, other) is not None for one in first for other in second)


def twinned(first: ET.Element, second: ET.Element) -> bool:
    """Whether two rules are one rule written twice: a 2006 rule and the Excel 2010 extension twin its own extension names."""
    for main, extension in ((first, second), (second, first)):
        twin_id = extension_twin_id(main) if not is_extension_rule(main) else ""
        if twin_id and is_extension_rule(extension) and unqualified_attr(extension, "id", "").strip() == twin_id:
            return True
    return False


def priority_shared(placed: Sequence[PlacedRule], target: PlacedRule) -> bool:
    """Whether another rule of ``target``'s block, reaching a cell ``target`` paints, states the same priority.

    ``priority`` orders the rules painting one cell, Excel's and
    LibreOffice's alike, and two rules of one priority in one block have
    none: LibreOffice keeps one rule for each priority of a block and drops
    the other. Two rules of one priority in different blocks -- openpyxl
    numbers a rule it adds over a range of its own after the rules a
    LibreOffice-saved file numbers from 2 so -- are both kept and painted,
    the earlier block's first (:func:`paints_before`), and LibreOffice
    numbers them apart when it saves. A 2006 rule and its extension twin
    (:func:`twinned`) are one rule.
    """
    return target.priority is not None and any(
        other.element is not target.element
        and other.block == target.block
        and other.priority == target.priority
        and areas_meet(other.areas, target.areas)
        and not twinned(other.element, target.element)
        for other in placed
    )


def paints_before(other: PlacedRule, target: PlacedRule) -> bool:
    """Whether a rule comes before ``target`` in the order the rules reaching one cell paint it.

    A lower priority number paints first. Of two rules stating one
    priority in different blocks, the block the file writes first paints
    first, as LibreOffice reads and renumbers them; a rule whose priority is
    not a number may paint before any rule. A 2006 rule and its extension
    twin (:func:`twinned`) are one rule and paint together.
    """
    if twinned(other.element, target.element):
        return False
    if other.priority is None or target.priority is None:
        return True
    return other.priority < target.priority or (
        other.priority == target.priority and other.block < target.block
    )


PAINTED_BESIDE_KINDS = frozenset(norm_key(kind) for kind in ("colorScale", "dataBar", "iconSet"))
"""The rule types that grade or mark a cell rather than paint a differential
format, beside which a later rule's format still shows -- save a fill under a
colour scale (:func:`scaled_over`)."""


def painted_over(
    doc: OpenXmlPackage,
    placed: Sequence[PlacedRule],
    target: PlacedRule,
    reach: Sequence[Area],
) -> bool:
    """Whether a rule painting before ``target`` may paint the cells of ``reach`` instead of it.

    In a cell more than one rule holds for, LibreOffice paints the format of
    the first of them in priority order alone, whatever it sets, while Excel
    paints each one's settings that no earlier rule set, unless an earlier
    one stops there (``stopIfTrue``). So a rule painting a differential
    format before ``target`` (:func:`paints_before`), reaching those cells
    and holding for some value ``target`` holds for, leaves ``target``'s
    format unpainted in LibreOffice, and in Excel too when it sets the same
    thing. A rule whose condition reads a name the workbook does not define
    holds for no cell (:func:`reads_undefined_name`), and two conditions
    comparing each cell with constants hold for no value in common when
    :func:`conditions_disjoint` says so.
    """
    defined = workbook_names(doc)
    for other in placed:
        if (
            other.element is target.element
            or norm_key(unqualified_attr(other.element, "type", "")) in PAINTED_BESIDE_KINDS
            or rule_differential(doc, other.element) is None
            or not paints_before(other, target)
            or not areas_meet(other.areas, reach)
        ):
            continue
        if norm_key(unqualified_attr(other.element, "type", "")) in FORMULA_CONDITION_KINDS and any(
            reads_undefined_name(text_of_xml(formula), defined)
            for formula in (*child_elements(other.element, "formula"), *child_elements(other.element, "f"))
        ):
            continue
        if not conditions_disjoint(other, target):
            return True
    return False


def scaled_over(placed: Sequence[PlacedRule], target: PlacedRule, reach: Sequence[Area]) -> bool:
    """Whether a colour scale reaches the cells of ``reach``, whose fill it then paints over ``target``'s.

    LibreOffice fills a cell a colour scale grades with the scale's colour
    whatever the two rules' priorities, so ``target``'s fill is not the one
    it shows there.
    """
    return any(
        other.element is not target.element
        and norm_key(unqualified_attr(other.element, "type", "")) == "colorscale"
        and areas_meet(other.areas, reach)
        for other in placed
    )


def grading_shown(placed: Sequence[PlacedRule], target: PlacedRule, asked: Sequence[Area] | None) -> bool:
    """Whether a colour scale, data bar or icon set is the one of its kind drawn over the cells it is asked about.

    A cell shows one colour scale, one data bar and one icon set at most, in
    Excel and LibreOffice alike: the first of each kind in the order the
    rules reaching it paint (:func:`paints_before`), beside the rules of the
    other kinds. So ``target`` is not the one drawn where a rule of its kind
    painting before it reaches the cells of ``asked`` (``target``'s own
    when none are asked), and its place in that order is not settled when
    another rule of its block reaching its cells states its priority
    (:func:`priority_shared`). A 2006 data bar and its extension twin are
    one rule.
    """
    if priority_shared(placed, target):
        return False
    kind = grading_kind(target.element)
    reach = [
        shared
        for area in target.areas
        for other in (asked or [area])
        if (shared := area_intersection(area, other)) is not None
    ]
    return not any(
        other.element is not target.element
        and grading_kind(other.element) == kind
        and paints_before(other, target)
        and areas_meet(other.areas, reach)
        for other in placed
    )


def grading_kind(conditional_rule: ET.Element) -> str:
    """Which of :data:`PAINTED_BESIDE_KINDS` a rule grades or marks its cells as, "" for another rule.

    A rule is read as its ``type`` says and as the element it carries
    (``colorScale``, ``dataBar``, ``iconSet``), whichever states one.
    """
    stated = norm_key(unqualified_attr(conditional_rule, "type", ""))
    if stated in PAINTED_BESIDE_KINDS:
        return stated
    return next(
        (
            norm_key(name)
            for name in ("colorScale", "dataBar", "iconSet")
            if first_child(conditional_rule, name) is not None
        ),
        "",
    )


def selected_gradings(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    sheet: str,
    element: str,
) -> list[tuple[ET.Element, bool]]:
    """The selected rules carrying ``element`` (``colorScale``, ``dataBar``, ``iconSet``), each told or not.

    A rule is told, the one drawn, when :func:`grading_shown` says so over
    the cells ``applies_to`` names.
    """
    placed = placed_rules(doc, sheet)
    stated = text_value(rule, "applies_to")
    asked = range_areas(stated) if stated else None
    return [
        (
            conditional_rule,
            (target := next((item for item in placed if item.element is conditional_rule), None)) is not None
            and grading_shown(placed, target, asked),
        )
        for conditional_rule in conditional_formats(doc, rule, sheet)
        if first_child(conditional_rule, element) is not None
    ]


Interval = tuple[float, bool, float, bool]
"""Numbers from a low to a high bound, each saying whether the bound itself is kept."""

KEPT_INTERVALS: dict[str, Callable[[float, float], list[Interval]]] = {
    "equal": lambda low, high: [(low, True, low, True)],
    "notequal": lambda low, high: [(-math.inf, False, low, False), (low, False, math.inf, False)],
    "greaterthan": lambda low, high: [(low, False, math.inf, False)],
    "greaterthanorequal": lambda low, high: [(low, True, math.inf, False)],
    "lessthan": lambda low, high: [(-math.inf, False, low, False)],
    "lessthanorequal": lambda low, high: [(-math.inf, False, low, True)],
    "between": lambda low, high: [(low, True, high, True)],
    "notbetween": lambda low, high: [(-math.inf, False, low, False), (high, False, math.inf, False)],
}
"""The numbers each cell-value comparison keeps, between bounds stated in order."""


def kept_values(conditional_rule: ET.Element, cells: str) -> tuple[str, object] | None:
    """What a rule comparing each cell it paints with constants keeps, or None for any other rule.

    That is a cell-value rule, or an expression rule that is one
    (:func:`equivalent_rules`), comparing with numbers -- ``("number",
    intervals)`` -- or testing equality with a text -- ``("equal", text)``
    or ``("notequal", text)``.
    """
    candidates = (
        [conditional_rule]
        if norm_key(unqualified_attr(conditional_rule, "type", "")) == "cellis"
        else [
            equivalent
            for equivalent in equivalent_rules(conditional_rule, cells)
            if norm_key(unqualified_attr(equivalent, "type", "")) == "cellis"
        ]
    )
    for candidate in candidates:
        operator = norm_key(unqualified_attr(candidate, "operator", ""))
        formulas = [
            text_of_xml(formula)
            for formula in (*child_elements(candidate, "formula"), *child_elements(candidate, "f"))
        ]
        if operator not in KEPT_INTERVALS or len(formulas) != (2 if operator in RANGE_OPERATORS else 1):
            continue
        numbers = [numeric_operand(formula) for formula in formulas]
        if all(number is not None for number in numbers):
            low, high = sorted(numbers) if len(numbers) == 2 else (numbers[0], numbers[0])
            return "number", KEPT_INTERVALS[operator](low, high)
        text = literal_text(formulas[0]) if len(formulas) == 1 else None
        if text is not None and operator in ("equal", "notequal"):
            return operator, text
    return None


def intervals_meet(first: Interval, second: Interval) -> bool:
    """Whether two runs of numbers share a number."""
    low = max((first[0], not first[1]), (second[0], not second[1]))
    high = min((first[2], first[3]), (second[2], second[3]))
    return low[0] < high[0] or (low[0] == high[0] and not low[1] and high[1])


def conditions_disjoint(first: PlacedRule, second: PlacedRule) -> bool:
    """Whether two rules provably hold for no cell value in common.

    Both have to compare each cell with constants (:func:`kept_values`): with
    numbers whose runs share no number -- ``> 100`` and ``< 50`` -- or by
    equality with texts no value equals both of -- ``= "Late"`` and
    ``= "Done"``, which differ whether letter case counts or not, or
    ``= "Late"`` and ``<> "Late"``. Anything else may hold for one value
    together.
    """
    one = kept_values(first.element, first.cells)
    other = kept_values(second.element, second.cells)
    if one is None or other is None:
        return False
    if one[0] == "number" and other[0] == "number":
        return not any(intervals_meet(a, b) for a in one[1] for b in other[1])
    if "number" in (one[0], other[0]) or one[0] == other[0] == "notequal":
        return False
    if one[0] == other[0]:
        return str(one[1]).casefold() != str(other[1]).casefold()
    return one[1] == other[1]


def conditional_fill_colors(
    doc: OpenXmlPackage,
    differential: ET.Element,
) -> list[str]:
    """The colours one conditional format fills a cell with.

    A conditional fill records a plain colour as the pattern's background:
    for a ``solid`` fill Excel and LibreOffice paint the background colour,
    and the foreground colour only when it is stated alone with the
    pattern, as ``openpyxl``'s ``PatternFill(fill_type="solid", fgColor=...)``
    writes it; a fill stating no pattern paints its background colour alone
    (:func:`conditional_pattern`). Any other pattern draws its foreground
    colour over the background colour, so both are read. A fill whose
    pattern is ``none`` paints neither.
    """
    pattern = first_child(first_child(differential, "fill"), "patternFill")
    kind = conditional_pattern(pattern)
    if kind in ("", "none"):
        return []
    if kind == "solid":
        return colors_of(doc, pattern, "bgColor" if first_child(pattern, "bgColor") is not None else "fgColor")
    return colors_of(doc, pattern, "bgColor", "fgColor")


def conditional_pattern(pattern: ET.Element | None) -> str:
    """The pattern one conditional format's fill paints, "" when it states no fill.

    A differential format states only what it changes, and the plain fill
    Excel's dialog and openpyxl's ``PatternFill(bgColor=...)`` write is a
    background colour with no ``patternType`` at all; Excel and LibreOffice
    paint that solid. A foreground colour stated with no ``patternType``, as
    openpyxl's ``PatternFill(start_color=...)`` writes it without a
    ``fill_type``, is no such fill: LibreOffice paints nothing for it and
    drops it when it saves. A fill stating neither a pattern nor a
    background colour changes nothing.
    """
    if pattern is None:
        return ""
    stated = unqualified_attr(pattern, "patternType", None)
    if stated is not None:
        return stated
    if first_child(pattern, "bgColor") is not None:
        return "solid"
    return ""


def conditional_font_colors(
    doc: OpenXmlPackage,
    differential: ET.Element,
) -> list[str]:
    """The colour one conditional format writes a cell's text in."""
    return colors_of(doc, first_child(differential, "font"), "color")


def check_excel_conditional_format_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether a worksheet carries the conditional format described.

    ``expected_present`` false asks for it to have been cleared, and is judged
    against the seed, the file the submission started from: the selector has
    to pick out a rule there, reaching a cell of ``applies_to`` (or any cell
    when it names none), and on every selected worksheet of the submission no
    such rule may be left. Every kind of rule counts -- a cell rule, a data
    bar, a colour scale, an icon set -- and so does one written only into the
    worksheet's extension list, where Excel 2010 keeps the rules the 2006
    schema cannot state; Excel draws it all the same.

    Clearing takes rules away and changes none: every rule that still reaches
    ``applies_to`` has to test a condition a rule of the seed tested there
    (see :func:`conditional_rule_signature`). Otherwise a rule edited instead of
    cleared -- its threshold moved from 1000 to 1001, ``>`` made ``>=`` --
    would leave the selector nothing to find while the cells are painted as
    before. A selector the rule cannot read, a worksheet the workbook does not
    have, or a missing seed answers neither form, so a mistyped condition is
    never taken for a cleared one. A selected rule sharing its priority with
    another rule of its block reaching its cells (:func:`priority_shared`)
    may be the one LibreOffice drops, so it does not answer
    ``expected_present`` true, which one other selected rule still does; the
    negation fails on any rule still selected.
    """
    expected = rule.boolean("expected_present", default=True)
    if expected is None:
        return False
    selected = sheets(doc, rule)
    if expected:
        return any(
            not priority_shared(placed, item)
            for sheet in selected
            for placed in [placed_rules(doc, sheet)]
            for conditional_rule in conditional_formats(doc, rule, sheet)
            for item in placed
            if item.element is conditional_rule
        )
    seed = context.seed_document() if context is not None else None
    if seed is None or not selected or not conditional_selector_readable(rule):
        return False
    if not any(
        next(conditional_formats(seed, rule, sheet, touching=True), None) is not None
        for sheet in sheets(seed, rule)
    ):
        return False
    wanted_cells = text_value(rule, "applies_to")

    def left(package: OpenXmlPackage, sheet: str) -> set[tuple[object, ...]]:
        return {
            conditional_rule_signature(cells, conditional_rule)
            for cells, conditional_rule in conditional_blocks(package.excel_sheet_root(sheet))
            if not wanted_cells or paints_some_asked_cell(cells, wanted_cells)
        }

    return all(
        next(conditional_formats(doc, rule, sheet, touching=True), None) is None
        and left(doc, sheet) <= left(seed, sheet)
        and cleared_cells_kept(seed, doc, rule, sheet)
        for sheet in selected
    )


def cleared_cells_kept(seed: OpenXmlPackage, doc: OpenXmlPackage, rule: RuleDefinition, sheet: str) -> bool:
    """Whether the cells a cleared conditional format painted are still there, holding their content.

    Deleting the rows or columns a format paints takes the format with them
    -- LibreOffice drops a format whose cells are all deleted -- while the
    cells after them move into their place, and clearing every cell's
    contents clears its formats too: neither takes the format off the data.
    So of the cells holding a value in the seed that a rule the selector
    picks out painted there (within ``applies_to`` when it is stated), one
    at least has to hold that value still (:func:`~.excel_dom.excel_cell_kept`);
    not every one, since a task clearing a format may change some of the
    values too. A worksheet the seed does not have, or a format over no
    value, asks nothing.
    """
    seed_sheet = seed_sheet_name(seed, rule, sheet)
    root = seed.excel_sheet_root(seed_sheet)
    if root is None:
        return True
    chosen = {id(item) for item in conditional_formats(seed, rule, seed_sheet, touching=True)}
    stated = text_value(rule, "applies_to")
    asked = range_areas(stated) if stated else None
    areas = [
        shared
        for cells, conditional_rule in conditional_blocks(root)
        if id(conditional_rule) in chosen
        for area in range_areas(cells) or []
        for other in (asked or [area])
        if (shared := area_intersection(area, other)) is not None
    ]
    held = [
        address
        for address in seed.excel_cell_index(seed_sheet)
        for column, row in (excel_cell_coordinates(address),)
        if any(area[0] <= column <= area[2] and area[1] <= row <= area[3] for area in areas)
        and seed.excel_cell_raw_text(seed_sheet, address).strip()
    ]
    return not held or any(excel_cell_kept(seed, doc, sheet, address, seed_sheet) for address in held)


CONDITION_SWITCHES: dict[str, str] = {
    "percent": "0",
    "bottom": "0",
    "aboveAverage": "1",
    "equalAverage": "0",
}
"""The switches a rule's condition may state, with the value each takes when omitted."""
CONDITION_NUMBERS = ("rank", "stdDev")
"""The counts a rule's condition may state, an omitted one read as 0."""
CONDITION_ATTRIBUTES: dict[str, tuple[str, ...]] = {
    "cellis": ("operator",),
    "containstext": ("text",),
    "notcontainstext": ("text",),
    "beginswith": ("text",),
    "endswith": ("text",),
    "top10": ("rank", "percent", "bottom"),
    "aboveaverage": ("aboveAverage", "equalAverage", "stdDev"),
    "timeperiod": ("timePeriod",),
}
"""The attributes that state the condition of each rule type, keyed by the
type as :func:`norm_key` spells it. Any other attribute a rule carries says
nothing about what it tests: LibreOffice writes ``rank="0"``, ``text=""``
and every average switch on each rule it saves, a cell-value rule among
them."""


def condition_attribute(conditional_rule: ET.Element, name: str) -> object:
    """One attribute stating a rule's condition, read with its schema default.

    A switch is read as a boolean, None when unreadable, and a count as a
    number, so an omitted ``bottom`` and ``bottom="0"``, or an omitted
    ``stdDev`` and ``stdDev="0"``, agree.
    """
    value = unqualified_attr(conditional_rule, name, "")
    if name in CONDITION_SWITCHES:
        try:
            return xsd_boolean_value(value or CONDITION_SWITCHES[name])
        except KeyError:
            return None
    if name in CONDITION_NUMBERS:
        return xsd_int_value(value or "0")
    return norm_key(value)


def conditional_rule_signature(cells: str, conditional_rule: ET.Element) -> tuple[object, ...]:
    """The condition one conditional-format rule tests, as every writer of it states it.

    That is its type, the attributes stating a condition of that type
    (:data:`CONDITION_ATTRIBUTES`, each read as :func:`condition_attribute`
    reads it), and, for the types whose condition is a formula
    (:data:`FORMULA_CONDITION_KINDS`), its formulas as :func:`formula_key`
    compares them. Any other type states its whole condition in attributes,
    and the formula a writer adds beside them is its own rendering of that
    condition: LibreOffice writes ``<formula>0</formula>`` into an
    above-average rule and drops the formula of a date rule. How a matching
    cell is painted is left out: LibreOffice writes a data bar's defaults out
    and adds its Excel 2010 twin in the extension list, and renumbers
    priorities and differential formats, when it saves a rule it did not
    change; and a rule whose condition is kept is still found by the
    selector, whatever it paints.
    """
    kind = norm_key(unqualified_attr(conditional_rule, "type", ""))
    return (
        kind,
        tuple(
            (name, condition_attribute(conditional_rule, name))
            for name in CONDITION_ATTRIBUTES.get(kind, ())
        ),
        tuple(
            norm_key(formula_key(text_of_xml(formula), cells))
            for formula in (
                *child_elements(conditional_rule, "formula"),
                *child_elements(conditional_rule, "f"),
            )
        )
        if kind in FORMULA_CONDITION_KINDS
        else (),
    )


FORMULA_CONDITION_KINDS = frozenset(
    norm_key(kind) for kind in ("cellIs", "expression", *TEXT_CONDITION_KINDS)
)
"""The rule types, as :func:`norm_key` spells them, whose formulas state
their condition: a cell-value rule's operands, an expression rule's test and
the test a text rule evaluates."""


def conditional_selector_readable(rule: RuleDefinition) -> bool:
    """Whether every conditional-format selector a rule states is one this module reads.

    :func:`conditional_formats` picks out nothing for a selector it cannot
    read, which fails a rule asking for a format and would pass one asking
    for its absence.
    """
    stated_cells = text_value(rule, "applies_to")
    return (
        (not stated_cells or bool(range_areas(stated_cells)))
        and (not text_value(rule, "rule_kind") or bool(choice(rule, "rule_kind", tuple(RULE_KINDS))))
        and (not text_value(rule, "operator") or bool(choice(rule, "operator", OPERATORS)))
        and ("rank" not in rule.params or rule.integer("rank", minimum=1) is not None)
    )


RICH_TEXT_PROPERTIES = {
    "bold": "b",
    "italic": "i",
    "underline": "u",
    "strikethrough": "strike",
    "color": "color",
    "font": "rFont",
    "size": "sz",
}
"""The run properties a cell can set on part of its own text."""

FONT_TOGGLES = ("b", "i", "strike", "u")
"""The run and font properties that switch a style on or off.

The three plain toggles are ``CT_BooleanProperty``, on unless ``val`` says
``0`` or ``false``, so Excel's bare ``<b/>`` is bold. Underline carries the
kind of line instead, defaulting to ``single`` and switched off by
``none``."""


def toggle_on(element: ET.Element) -> bool:
    """Whether one stated font toggle switches its style on."""
    if local_name(element.tag) == "u":
        return unqualified_attr(element, "val", "single").strip() != "none"
    return not is_cleared(unqualified_attr(element, "val", "1"))


def stated_switch(value: str) -> bool | None:
    """The on/off an expected value spells, or None when it spells neither."""
    return {"1": True, "true": True, "0": False, "false": False}.get(value.strip().lower())


def check_excel_cell_rich_text_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Part of a cell's text carries formatting of its own.

    A cell whose text is formatted in one piece stores a plain string. Only
    when part of it is formatted differently does the workbook split it into
    runs, so this rule reads the runs of the cell's string -- a shared string,
    or the inline string openpyxl's ``CellRichText`` writes -- rather than
    the cell's own format, which the other cell rules read.

    A string written as one run covering all of it looks the same as a plain
    string in a cell whose own font carries that run's formatting, and
    LibreOffice saves it that way, so a plain string is read off the cell's
    font (see :func:`plain_text_states`).
    """
    cells = addresses(rule)
    stated = RICH_TEXT_PROPERTIES.get(text_value(rule, "property"))
    expected = text_value(rule, "expected_value")
    if not cells or stated is None:
        return False
    return any(
        all(cell_text_states(doc, sheet, address, stated, expected) for address in cells)
        for sheet in sheets(doc, rule)
    )


def cell_text_states(doc: OpenXmlPackage, sheet: str, address: str, name: str, expected: str) -> bool:
    """Whether the text of one cell is drawn with the property asked for."""
    runs = excel_cell_runs(doc, sheet, address)
    if runs:
        if name not in FONT_TOGGLES and not expected:
            return run_property_varies(doc, sheet, address, runs, name)
        return any(rich_run_states(doc, run, name, expected) for run in runs)
    return plain_text_states(doc, sheet, address, name, expected)


def run_property_varies(
    doc: OpenXmlPackage,
    sheet: str,
    address: str,
    runs: Sequence[ET.Element],
    name: str,
) -> bool:
    """Whether a colour, typeface or size asked for without a value sets part of a cell's text apart.

    Every run LibreOffice saves states its size and typeface, whether or
    not the user changed them, so a run stating one is not yet formatting
    of its own: some run has to draw its text with a value that another
    run, or the cell's own font, does not have. A run leaving the property
    unstated draws it in the cell's font.
    """
    font = excel_cell_font(doc, sheet, address)
    own = font_property_key(doc, first_child(font, "name" if name == "rFont" else name), name)
    drawn = [
        font_property_key(doc, element, name) if element is not None else own
        for run in runs
        for element in (first_child(first_child(run, "rPr"), name),)
    ]
    return any(value != own for value in drawn) or len(set(drawn)) > 1


def font_property_key(doc: OpenXmlPackage, element: ET.Element | None, name: str) -> object:
    """One stated colour, typeface or size as two of them are compared: an sRGB value, a
    case-folded name, a number; None when nothing is stated."""
    if element is None:
        return None
    if name == "color":
        return resolved_color(doc, element) or "auto"
    value = unqualified_attr(element, "val", "").strip()
    if name == "sz":
        return finite_float_text(value)
    return value.casefold()


def plain_text_states(doc: OpenXmlPackage, sheet: str, address: str, name: str, expected: str) -> bool:
    """Whether a cell holding a plain string draws all of it with the property asked for.

    The whole string is drawn in the cell's font. A toggle, or a stated
    value, is read off that font as :func:`property_states` reads a run. A
    colour, typeface or size asked for without a value has to differ from
    the workbook's default font, since every font states one and only a
    different one is formatting of the text's own.
    """
    cell = doc.excel_cell(sheet, address)
    if unqualified_attr(cell, "t", "") not in ("s", "inlineStr") or not doc.excel_cell_raw_text(
        sheet, address
    ).strip():
        return False
    font = excel_cell_font(doc, sheet, address)
    element = first_child(font, "name" if name == "rFont" else name)
    if element is None:
        return False
    if name not in FONT_TOGGLES and not expected:
        default = first_child(excel_default_font(doc), local_name(element.tag))
        return default is None or dict(default.attrib) != dict(element.attrib)
    return property_states(doc, element, name, expected)


def rich_run_states(doc: OpenXmlPackage, run: ET.Element, name: str, expected: str) -> bool:
    """Whether one run of a cell's text states the property asked for (see :func:`property_states`)."""
    element = first_child(first_child(run, "rPr"), name)
    return element is not None and property_states(doc, element, name, expected)


def property_states(doc: OpenXmlPackage, element: ET.Element, name: str, expected: str) -> bool:
    """Whether one stated font property is the one asked for.

    A toggle is asked about by whether it is on: a run stating ``<b val="0"/>``
    is not bold, and an expected value of ``1`` or ``0`` asks for on or off.
    An underline may instead be asked for by its kind, ``double``. A colour
    is resolved through the theme, palette and tint as the cell-level colour
    rules resolve it, a typeface through its aliases, and a size as a
    number.
    """
    if name in FONT_TOGGLES:
        switch = stated_switch(expected) if expected else True
        if switch is not None:
            return toggle_on(element) == switch
        return name == "u" and norm_key(
            unqualified_attr(element, "val", "single")
        ) == norm_key(expected)
    if not expected:
        return True
    if name == "color":
        return colors_match(doc, [resolved_color(doc, element)], [expected], Compare.EQUALS)
    if name == "rFont":
        return compare_font(unqualified_attr(element, "val", ""), expected)
    return excel_values_match(unqualified_attr(element, "val", ""), expected)


def check_excel_conditional_format_fill_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colour a conditional format fills its cells with."""
    return conditional_colors_hold(doc, rule, conditional_fill_colors, filled=True)


def check_excel_conditional_format_font_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colour a conditional format writes its cells' text in."""
    return conditional_colors_hold(doc, rule, conditional_font_colors)


def conditional_colors_hold(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    colors_of: Callable[[OpenXmlPackage, ET.Element], list[str]],
    *,
    filled: bool = False,
) -> bool:
    """Whether the selected conditional formats paint the colours a rule asks about.

    Only a format stating the colour paints it. One such format painting a
    colour asked for is enough, but ``not_equals`` has to hold for every
    format that states one: a second format painting the forbidden colour
    over the same cells shows it all the same. A rule whose format may not
    be the one shown (:func:`conditional_dxfs`; a fill also under a colour
    scale) paints no colour asked for, and a selection holding one answers
    ``not_equals`` neither way.
    """
    expected = texts(rule, "expected_colors")
    kind = stated_comparison(rule, "color_comparison")
    if kind is None:
        return False
    selected = [
        conditional_dxfs(doc, rule, sheet, filled=filled, told_only=kind != Compare.NOT_EQUALS)
        for sheet in sheets(doc, rule)
    ]
    if any(differentials is None for differentials in selected):
        return False
    painted = [
        colors
        for differentials in selected
        for differential in differentials or []
        if (colors := colors_of(doc, differential))
    ]
    if kind == Compare.NOT_EQUALS:
        return bool(painted) and all(colors_match(doc, colors, expected, kind) for colors in painted)
    return any(colors_match(doc, colors, expected, kind) for colors in painted)


DXF_FONT_STYLES = {"bold": "b", "italic": "i", "underline": "u", "strikethrough": "strike"}
"""The font toggles a conditional format can paint with."""


def check_excel_conditional_format_font_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the font style a conditional format paints its cells with.

    The differential format holds only what the condition *changes*, so a
    toggle it does not name is left as the cell already had it, which is why
    an absent element answers neither expectation: switching a style off has
    to be stated, as ``val="0"`` or, for an underline, ``val="none"``. One
    format turning the toggle on is enough, but turning it off has to hold
    for every format that names it. A rule whose format may not be the one
    shown (:func:`conditional_dxfs`) turns no toggle on, and a selection
    holding one does not answer ``expected_present`` false.
    """
    name = DXF_FONT_STYLES.get(text_value(rule, "font_style"))
    expected = rule.params.get("expected_present", True)
    if name is None or type(expected) is not bool:
        return False
    selected = [conditional_dxfs(doc, rule, sheet, told_only=expected) for sheet in sheets(doc, rule)]
    if any(differentials is None for differentials in selected):
        return False
    states = [
        toggle_on(element)
        for differentials in selected
        for differential in differentials or []
        for element in [first_child(first_child(differential, "font"), name)]
        if element is not None
    ]
    if expected:
        return any(states)
    return bool(states) and not any(states)


def is_cleared(value: object) -> bool:
    """Whether one boolean attribute of a differential format is turned off."""
    return str(value or "").strip().lower() in ("0", "false")


def check_excel_conditional_format_border(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the border a conditional format draws around its cells.

    One selected format drawing the border is enough, but leaving it off has
    to hold for every selected format. ``all`` is Excel's All Borders, as
    the cell rule reads it: every one of the four edges drawn, or, negated,
    none of them, so a format drawing some edges answers neither. A rule
    whose format may not be the one shown (:func:`conditional_dxfs`) draws
    no border asked for, and a selection holding one does not answer
    ``expected_present`` false.
    """
    side = choice(rule, "border_side", BORDER_SIDES)
    expected = rule.boolean("expected_present", default=True)
    if expected is None or not side:
        return False
    selected = [conditional_dxfs(doc, rule, sheet, told_only=expected) for sheet in sheets(doc, rule)]
    if any(differentials is None for differentials in selected):
        return False
    drawn = [
        [
            excel_border_line_drawn(first_child(first_child(differential, "border"), name))
            for name in excel_border_named_sides(side)
        ]
        for differentials in selected
        for differential in differentials or []
    ]
    if expected:
        return any(all(lines) for lines in drawn)
    return bool(drawn) and not any(any(lines) for lines in drawn)


def check_excel_conditional_format_icon_set(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the icon set a conditional format marks its cells with.

    ``3TrafficLights1`` is the schema default, and Excel leaves the attribute
    out when it is the set chosen. A cell shows one icon set, so only a
    selected set that is the one drawn there (:func:`grading_shown`)
    answers.
    """
    expected = choice(rule, "expected_icon_set", ICON_SETS)
    return bool(expected) and any(
        shown
        and norm_key(unqualified_attr(first_child(conditional_rule, "iconSet"), "iconSet", "3TrafficLights1"))
        == norm_key(expected)
        for sheet in sheets(doc, rule)
        for conditional_rule, shown in selected_gradings(doc, rule, sheet, "iconSet")
    )


def color_scale_stops(doc: OpenXmlPackage, conditional_rule: ET.Element) -> list[str]:
    """The colours one conditional colour scale fades between."""
    scale = first_child(conditional_rule, "colorScale")
    return [
        value
        for color in child_elements(scale, "color")
        for value in [resolved_color(doc, color)]
        if value
    ]


def color_scale_matches(doc: OpenXmlPackage, stops: Sequence[str], expected: Sequence[str]) -> bool:
    """Whether a scale's stops, read from its lowest to its highest, are the colours a task names in that order.

    A colour scale is named by the whole run of colours it fades between, and
    the run has a direction: Excel and LibreOffice both store and draw the
    stops from the lowest value to the highest, so a scale fading red-to-green
    and its reverse, green-to-red, are different scales that each keep their
    own order through a save. The run therefore has to be the named colours
    one for one and in the same order, not merely the same colours in any
    order.
    """
    return len(stops) == len(expected) and all(
        colors_match(doc, [stop], [wanted], Compare.EQUALS)
        for stop, wanted in zip(stops, expected)
    )


def check_excel_conditional_format_color_scale(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the colours a conditional colour scale grades its cells through.

    The scale's stops, read from its lowest value to its highest, have to be
    the colours a task names in that order (:func:`color_scale_matches`): a
    colour scale is named by the whole run of colours it fades between, and a
    reversed run is a different scale. A cell shows one colour scale, so only
    a selected scale that is the one drawn there (:func:`grading_shown`)
    answers.
    """
    expected = texts(rule, "expected_colors")
    return bool(expected) and any(
        shown and color_scale_matches(doc, color_scale_stops(doc, conditional_rule), expected)
        for sheet in sheets(doc, rule)
        for conditional_rule, shown in selected_gradings(doc, rule, sheet, "colorScale")
    )


def check_excel_conditional_format_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how many conditional formats paint a colour.

    They are counted on the worksheet ``sheet`` names, or across the whole
    workbook when it names none. A count is one number for what the task
    names: compared per worksheet, a bound such as "none" or "fewer than
    two" would be met by any worksheet nobody touched. A ``sheet`` naming no
    worksheet of the workbook counts nothing and fails, and so does a counted
    rule sharing its priority with another rule of its block reaching its
    cells (:func:`priority_shared`), which LibreOffice may drop.
    """
    kind = stated_comparison(rule, "count_comparison")
    if kind is None:
        return False
    if text_value(rule, "sheet"):
        named = selected_sheet(doc, rule)
        if not named:
            return False
        counted = [named]
    else:
        counted = doc.excel_sheet_names()
    selected = [conditional_dxfs(doc, rule, sheet, painted=False) for sheet in counted]
    if any(differentials is None for differentials in selected):
        return False
    return compare_count(
        sum(
            1
            for differentials in selected
            for differential in differentials or []
            if conditional_fill_colors(doc, differential)
            or conditional_font_colors(doc, differential)
        ),
        rule.params.get("expected_count"),
        kind,
    )


# ---------------------------------------------------------------------------
# Data bars
#
# Excel 2010 added data-bar options the 2006 schema has no room for -- a solid
# fill instead of the fade, negative bars, an axis -- and writes every data bar
# twice: the 2006 ``dataBar`` in the worksheet's conditional formats, and an
# ``x14:dataBar`` twin in the worksheet's extension list, joined by the id the
# 2006 rule's own extension names. What a bar looks like is read off the pair.
# ---------------------------------------------------------------------------


class DataBar:
    """One data bar as the pair Excel writes it in.

    ``base`` is the 2006 ``dataBar`` and ``extension`` its ``x14:dataBar``
    twin; either may be missing, when an application wrote only the 2006
    form or only the extension. ``shown`` says whether it is the bar drawn
    in the cells it is asked about (:func:`grading_shown`).
    """

    __slots__ = ("base", "extension", "shown")

    def __init__(self, base: ET.Element | None, extension: ET.Element | None, shown: bool = True) -> None:
        self.base = base
        self.extension = extension
        self.shown = shown


def extension_twin_id(conditional_rule: ET.Element) -> str:
    """The id of the extension rule one 2006 conditional-format rule is paired with."""
    for extension in child_elements(first_child(conditional_rule, "extLst"), "ext"):
        twin = first_child(extension, "id", ns=X14_NS)
        if twin is not None:
            return text_of_xml(twin).strip()
    return ""


def is_extension_rule(conditional_rule: ET.Element) -> bool:
    """Whether a conditional-format rule is the extension list's ``x14:cfRule``."""
    return conditional_rule.tag == f"{{{X14_NS}}}cfRule"


def data_bars(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    sheet: str,
) -> Iterator[DataBar]:
    """The data bars the selected conditional formats draw inside cells.

    A 2006 bar comes with its extension twin. An extension bar is yielded on
    its own only when no 2006 rule of the worksheet claims it, so one bar is
    never read twice with the two halves answering differently. A cell shows
    one data bar, the first in the order the rules reaching it paint, so a
    bar another bar paints before, or whose priority another rule of its
    block shares, is yielded as not shown (:func:`grading_shown`).
    """
    root = doc.excel_sheet_root(sheet)
    extension_rules: dict[str, ET.Element] = {}
    claimed: set[str] = set()
    for _cells, conditional_rule in conditional_blocks(root):
        if is_extension_rule(conditional_rule):
            extension_rules.setdefault(
                unqualified_attr(conditional_rule, "id", ""), conditional_rule
            )
        elif twin_id := extension_twin_id(conditional_rule):
            claimed.add(twin_id)
    for conditional_rule, shown in selected_gradings(doc, rule, sheet, "dataBar"):
        bar = first_child(conditional_rule, "dataBar")
        if not is_extension_rule(conditional_rule):
            twin_id = extension_twin_id(conditional_rule)
            twin = extension_rules.get(twin_id) if twin_id else None
            yield DataBar(bar, first_child(twin, "dataBar") if twin is not None else None, shown)
        elif unqualified_attr(conditional_rule, "id", "") not in claimed:
            yield DataBar(None, bar, shown)


def check_excel_data_bar_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the colour a data bar is drawn in.

    The 2006 bar states the colour and its Excel 2010 twin states it again as
    ``fillColor``. Excel 2010 and later, and LibreOffice, draw the twin's
    ``fillColor`` when it states one, so it is read first; the 2006 colour is
    what a bar without one shows. Only a bar that is drawn (:func:`data_bars`)
    answers.
    """
    expected = texts(rule, "expected_colors")
    return any(
        bar.shown
        and colors_match(
            doc,
            colors_of(doc, bar.extension, "fillColor") or colors_of(doc, bar.base, "color"),
            expected,
            Compare.EQUALS,
        )
        for sheet in sheets(doc, rule)
        for bar in data_bars(doc, rule, sheet)
    )


def bar_switch(element: ET.Element, name: str, default: str) -> bool | None:
    """One boolean attribute of a data bar, read with its schema default; None when unreadable.

    A value that is not an ``xsd:boolean`` says neither yes nor no, so it
    answers neither an assertion nor its negation.
    """
    try:
        return xsd_boolean_value(unqualified_attr(element, name, default))
    except KeyError:
        return None


def bars_switched(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    expected: bool,
    switch: Callable[[DataBar], bool | None],
) -> bool:
    """Whether the selected data bars have one switch as expected.

    A switch on, as a bar is by default, is shown by one drawn bar having
    it. Turned off it has to be off on every selected bar, and at least one
    is selected: a second bar left on is still a bar that shows the default,
    and a bar that is not drawn (:func:`data_bars`) leaves unsettled what
    the cells show, so the negation fails on it.
    """
    bars = [bar for sheet in sheets(doc, rule) for bar in data_bars(doc, rule, sheet)]
    if expected:
        return any(bar.shown and switch(bar) is True for bar in bars)
    return bool(bars) and all(bar.shown and switch(bar) is False for bar in bars)


def check_excel_data_bar_gradient(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a data bar fades out along its length.

    Only the extension can say a bar is filled solid, as ``gradient="0"``;
    its default, and the only bar the 2006 form can describe, fades. A
    ``gradient`` written on the 2006 element is outside its schema and is
    not read; one the extension states unreadably (:func:`bar_switch`)
    answers neither expectation. A solid bar is asked of every selected bar
    (:func:`bars_switched`).
    """
    expected = rule.boolean("expected_gradient", default=True)
    if expected is None:
        return False
    return bars_switched(
        doc,
        rule,
        expected,
        lambda bar: bar_switch(bar.extension, "gradient", "1") if bar.extension is not None else True,
    )


def check_excel_data_bar_shows_value(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether a data bar leaves the cell's own number visible.

    ``showValue`` belongs to the 2006 bar and defaults to true, so a data bar
    that states nothing shows the number; the extension twin cannot hide it,
    so it does not answer for the pair. A ``showValue`` that is not an
    ``xsd:boolean`` answers neither expectation (:func:`bar_switch`). The
    number hidden is asked of every selected bar (:func:`bars_switched`); an
    extension bar without a 2006 one shows the number.
    """
    expected = rule.boolean("expected_shown", default=True)
    if expected is None:
        return False
    return bars_switched(
        doc,
        rule,
        expected,
        lambda bar: bar_switch(bar.base, "showValue", "1") if bar.base is not None else True,
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec(
        "excel_cell_formula_present",
        check_excel_cell_formula_present,
        adapter=RuleAdapter.RULE_CONTEXT,
        recalculated=True,
    ),
    RuleSpec("excel_cell_formula_contains", check_excel_cell_formula_contains),
    RuleSpec("excel_cell_formula_kind", check_excel_cell_formula_kind),
    RuleSpec("excel_cell_formula_function", check_excel_cell_formula_function),
    RuleSpec(
        "excel_cell_formula_outer_function",
        check_excel_cell_formula_outer_function,
    ),
    RuleSpec("excel_cell_formula_nests", check_excel_cell_formula_nests),
    RuleSpec("excel_cell_formula_reference", check_excel_cell_formula_reference),
    RuleSpec(
        "excel_cell_formula_reference_anchoring",
        check_excel_cell_formula_reference_anchoring,
    ),
    RuleSpec(
        "excel_cell_formula_uses_defined_name",
        check_excel_cell_formula_uses_defined_name,
    ),
    RuleSpec("excel_cell_formula_argument", check_excel_cell_formula_argument),
    RuleSpec("excel_cell_formula_filled", check_excel_cell_formula_filled),
    RuleSpec("excel_cell_number_format", check_excel_cell_number_format),
    RuleSpec("excel_number_format_decimals", check_excel_number_format_decimals),
    RuleSpec(
        "excel_number_format_integer_digits",
        check_excel_number_format_integer_digits,
    ),
    RuleSpec("excel_number_format_thousands", check_excel_number_format_thousands),
    RuleSpec("excel_number_format_kind", check_excel_number_format_kind),
    RuleSpec("excel_number_format_literal", check_excel_number_format_literal),
    RuleSpec("excel_number_format_color", check_excel_number_format_color),
    RuleSpec("excel_number_format_currency", check_excel_number_format_currency),
    RuleSpec(
        "excel_number_format_section_count",
        check_excel_number_format_section_count,
    ),
    RuleSpec("excel_cell_font_color", check_excel_cell_font_color),
    RuleSpec("excel_cell_fill_color", check_excel_cell_fill_color),
    RuleSpec("excel_cell_border_color", check_excel_cell_border_color),
    RuleSpec("excel_cell_style", check_excel_cell_style),
    RuleSpec("excel_cell_styled", check_excel_cell_styled),
    RuleSpec("excel_sheet_tab_color", check_excel_sheet_tab_color),
    RuleSpec(
        "excel_conditional_format_present",
        check_excel_conditional_format_present,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("excel_cell_rich_text_format", check_excel_cell_rich_text_format),
    RuleSpec("excel_conditional_format_fill_color", check_excel_conditional_format_fill_color),
    RuleSpec("excel_conditional_format_font_color", check_excel_conditional_format_font_color),
    RuleSpec(
        "excel_conditional_format_font_style",
        check_excel_conditional_format_font_style,
    ),
    RuleSpec("excel_conditional_format_border", check_excel_conditional_format_border),
    RuleSpec("excel_conditional_format_icon_set", check_excel_conditional_format_icon_set),
    RuleSpec("excel_conditional_format_color_scale", check_excel_conditional_format_color_scale),
    RuleSpec("excel_conditional_format_count", check_excel_conditional_format_count),
    RuleSpec("excel_data_bar_color", check_excel_data_bar_color),
    RuleSpec("excel_data_bar_gradient", check_excel_data_bar_gradient),
    RuleSpec("excel_data_bar_shows_value", check_excel_data_bar_shows_value),
]
