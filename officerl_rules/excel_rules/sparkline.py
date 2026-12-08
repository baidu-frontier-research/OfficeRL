#!/usr/bin/env python3
"""Excel sparkline rules."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass

from ..models import RuleDefinition
from ..ooxml import (
    SPREADSHEETML_NS,
    X14_NS,
    OpenXmlPackage,
    child_elements,
    first_child,
    text_of_xml,
    unqualified_attr,
)
from ..rules_common import (
    RuleSpec,
    seed_in_scope,
)
from .excel_dom import excel_ref_key, excel_selected_sheet_name, selected_sheet, text_value


XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
"""The namespace of ``xm:f`` and ``xm:sqref``, a sparkline's data and cell."""
SPARKLINE_EXTENSION_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
"""The worksheet extension Excel reads sparkline groups from.

Excel picks an extension by its URI and skips one it does not know, so a
group under another URI is not drawn there, even though LibreOffice loads it
and writes it back under this URI. The URI is a GUID and is compared without
regard to case.
"""

_CELL = re.compile(r"\$?[A-Za-z]{1,3}\$?[0-9]+")
_RANGE = re.compile(r"\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?")
_QUOTED_SHEET = re.compile(r"'((?:[^']|'')+)'")
_UNQUOTED_SHEET = re.compile(r"[A-Za-z0-9_.\u0080-\U0010FFFF]+")
"""The characters a sheet name may hold without quotes in a formula; any
other, such as a space or a hyphen, makes the name need quoting."""


@dataclass(frozen=True)
class Sparkline:
    """One sparkline an application draws: the sheet and range of its data, and its cell."""

    source_sheet: str
    source: str
    target: str


def sparkline_groups(root: ET.Element | None) -> list[ET.Element]:
    """The sparkline groups a worksheet's sparkline extension holds.

    Only ``x14:sparklineGroup`` elements under ``x14:sparklineGroups`` in a
    ``worksheet/extLst/ext`` carrying :data:`SPARKLINE_EXTENSION_URI` are
    read, because those are the ones Excel loads.
    """
    wanted = SPARKLINE_EXTENSION_URI.upper()
    return [
        group
        for extension in child_elements(
            first_child(root, "extLst", ns=SPREADSHEETML_NS), "ext", ns=SPREADSHEETML_NS
        )
        if unqualified_attr(extension, "uri", "").strip().upper() == wanted
        for holder in child_elements(extension, "sparklineGroups", ns=X14_NS)
        for group in child_elements(holder, "sparklineGroup", ns=X14_NS)
    ]


def sheet_named(doc: OpenXmlPackage, name: str) -> str:
    """The workbook's own spelling of a sheet name, or "" when no sheet has it.

    Sheet names are compared without regard to case, as Excel compares them.
    """
    wanted = name.casefold()
    return next(
        (sheet for sheet in doc.excel_sheet_names() if sheet.casefold() == wanted),
        "",
    )


def sparkline_source(doc: OpenXmlPackage, formula: str) -> tuple[str, str] | None:
    """The sheet and A1 range a sparkline's ``xm:f`` names, or None when it names none.

    The formula has to name its sheet, as Excel writes it: LibreOffice reads
    a bare range against the first worksheet, whichever sheet holds the
    sparkline. The sheet name has to be quoted when it holds a character a
    bare name cannot, and has to name a sheet of the workbook; otherwise the
    formula does not parse and the sparkline has no data to draw.
    """
    text = formula.strip()
    if "!" not in text:
        return None
    name, body = text.rsplit("!", 1)
    quoted = _QUOTED_SHEET.fullmatch(name)
    if quoted:
        name = quoted.group(1).replace("''", "'")
    elif not _UNQUOTED_SHEET.fullmatch(name):
        return None
    sheet = sheet_named(doc, name)
    if not sheet or not _RANGE.fullmatch(body):
        return None
    return sheet, excel_ref_key(body)


def drawn_sparklines(doc: OpenXmlPackage, group: ET.Element) -> list[Sparkline]:
    """The sparklines of one group that have data to draw and one cell to draw in.

    ``xm:f`` and ``xm:sqref`` have to be in their own namespace, and the cell
    has to be one cell: a sparkline spread over a range, like one with no data,
    is not drawn.
    """
    found: list[Sparkline] = []
    for item in child_elements(
        first_child(group, "sparklines", ns=X14_NS), "sparkline", ns=X14_NS
    ):
        source = sparkline_source(doc, text_of_xml(first_child(item, "f", ns=XM_NS)))
        target = text_of_xml(first_child(item, "sqref", ns=XM_NS)).strip()
        if source is not None and _CELL.fullmatch(target):
            found.append(Sparkline(source[0], source[1], excel_ref_key(target)))
    return found


def drawn_groups(doc: OpenXmlPackage, sheet: str) -> list[tuple[ET.Element, list[Sparkline]]]:
    """Each sparkline group on one worksheet that draws something, with what it draws."""
    return [
        (group, drawn)
        for group in sparkline_groups(doc.excel_sheet_root(excel_selected_sheet_name(doc, sheet)))
        if (drawn := drawn_sparklines(doc, group))
    ]


CUSTOM_AXIS_BOUNDS = (("minAxisType", "manualMin"), ("maxAxisType", "manualMax"))
"""The attribute fixing each end of a group's vertical axis at a custom value,
and the attribute stating that value."""


def axis_bound_missing(group: ET.Element) -> bool:
    """Whether a group fixes an end of its axis at a custom value it does not state.

    LibreOffice neither draws nor saves such a group, and what Excel draws
    for it is not known, so it answers no rule either way: its sparklines
    are not ones the worksheet shows, and its type is neither the one asked
    for nor another.
    """
    return any(
        unqualified_attr(group, kind, "") == "custom" and not unqualified_attr(group, value, "").strip()
        for kind, value in CUSTOM_AXIS_BOUNDS
    )


def sparkline_reference(value: object) -> str:
    """Return the A1 reference portion of a sparkline formula or sqref."""
    text = str(value or "").strip()
    return excel_ref_key(text.rsplit("!", 1)[-1])


def expected_source_sheet(value: object) -> str:
    """The sheet a stated source range names, or "" when it names none."""
    text = str(value or "").strip().lstrip("=")
    if "!" not in text:
        return ""
    name = text.rsplit("!", 1)[0].strip()
    quoted = _QUOTED_SHEET.fullmatch(name)
    return quoted.group(1).replace("''", "'") if quoted else name


def check_excel_sparkline_reference(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one sparkline's source range and optional target cell.

    The source has to be the stated range on the stated sheet: the sheet a
    source range names, or the sparkline's own sheet when it names none. A
    sparkline of a group whose axis cannot be drawn (:func:`axis_bound_missing`)
    does not answer.
    """
    sheet = selected_sheet(doc, rule)
    expected_source = sparkline_reference(rule.params.get("source_range"))
    expected_target = sparkline_reference(rule.params.get("target_cell"))
    expected_sheet = expected_source_sheet(rule.params.get("source_range")) or sheet
    if not expected_source:
        return False
    return any(
        item.source == expected_source
        and item.source_sheet.casefold() == expected_sheet.casefold()
        and (not expected_target or item.target == expected_target)
        for group, drawn in drawn_groups(doc, sheet)
        if not axis_bound_missing(group)
        for item in drawn
    )


SPARKLINE_TYPES = ("line", "column", "stacked")
"""The three sparklines Excel draws, as ``sparklineGroup@type`` spells them.

``stacked`` is the win/loss sparkline: the ribbon and the format disagree on
its name, and the format's name is the one a task has to state.
"""


def check_excel_sparkline_type(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check which of the three sparklines a group draws.

    A group that states no type draws a line, which is the sparkline Excel
    inserts before the author picks another one. A column or win/loss
    sparkline is asked of one group on the worksheet. A line is what a group
    draws once that choice is taken off, so it is asked of every group, and
    a second group still drawing columns does not answer. A group whose
    axis cannot be drawn (:func:`axis_bound_missing`) answers neither way,
    so it is never the one group asked for and keeps every group from
    drawing a line.

    A group the submission adds beside the one a task is about -- one
    sparkline of the asked type in a far cell -- would answer for it while
    the task's group is unchanged. So where the seed's worksheet drew
    sparklines, the groups asked are those drawing in a cell a seed
    sparkline was drawn in (:func:`seed_groups_kept`), and a column or
    win/loss sparkline is asked of every one of them.
    """
    expected = text_value(rule, "expected_type")
    if expected not in SPARKLINE_TYPES:
        return False
    sheet = text_value(rule, "sheet")
    groups = drawn_groups(doc, sheet)
    asked = seed_groups_kept(doc, sheet, groups)
    if asked is None:
        return False

    def draws(found: list[tuple[ET.Element, list[Sparkline]]]) -> list[bool | None]:
        return [
            None if axis_bound_missing(group) else unqualified_attr(group, "type", "line") == expected
            for group, _ in found
        ]

    if expected == "line":
        return bool(asked) and all(draws(groups))
    if asked is groups:
        return True in draws(groups)
    return bool(asked) and all(draws(asked))


def seed_groups_kept(
    doc: OpenXmlPackage,
    sheet: str,
    groups: list[tuple[ET.Element, list[Sparkline]]],
) -> list[tuple[ET.Element, list[Sparkline]]] | None:
    """The groups a type is asked of, given the seed: ``groups`` itself when the seed's worksheet drew no sparkline.

    Where it drew some, they are the groups drawing in a cell a seed
    sparkline was drawn in, and None -- the type answers neither way -- when
    the submission holds more groups there than the seed did, since which
    group the task means is then not settled.
    """
    seed = seed_in_scope(doc)
    seed_groups = drawn_groups(seed, sheet) if seed is not None else []
    if not seed_groups:
        return groups
    if len(groups) > len(seed_groups):
        return None
    cells = {item.target for _group, drawn in seed_groups for item in drawn}
    return [(group, drawn) for group, drawn in groups if any(item.target in cells for item in drawn)]


def sheet_draws_sparklines(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the worksheet has a sparkline group Excel draws: what the type, colour and point
    rules set a property of."""
    return any(not axis_bound_missing(group) for group, _ in drawn_groups(doc, text_value(rule, "sheet")))


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_sparkline_reference", check_excel_sparkline_reference),
    RuleSpec("excel_sparkline_type", check_excel_sparkline_type, target=sheet_draws_sparklines),
]
