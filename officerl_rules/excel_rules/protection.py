#!/usr/bin/env python3
"""Excel workbook-, worksheet- and cell-protection rules."""

from __future__ import annotations

import xml.etree.ElementTree as ET

from ..models import RuleDefinition
from ..ooxml import (
    OpenXmlPackage,
    first_child,
    unqualified_attr,
)
from ..rules_common import RuleSpec
from .excel_dom import excel_cell_locked, excel_cell_xf, excel_expand_refs, selected_sheet, text_value


def sheet_protection(doc: OpenXmlPackage, sheet: object) -> ET.Element | None:
    """The protection a worksheet is under, or None when it is not protected.

    ``sheetProtection`` protects the sheet only when its ``sheet`` attribute
    is set; the attribute defaults to off, so the element on its own, however
    many options and hashes it carries, leaves every cell editable -- which is
    how Excel and LibreOffice open it.
    """
    root = doc.excel_sheet_root(str(sheet or ""))
    protection = first_child(root, "sheetProtection")
    if unqualified_attr(protection, "sheet", "").strip().lower() not in ("1", "true"):
        return None
    return protection


def check_excel_sheet_protection_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether the worksheet is protected.

    ``expected_present`` false asks for Unprotect Sheet: the worksheet is
    there and no protection holds it (see :func:`sheet_protection`, which is
    why an element left behind with ``sheet`` cleared reads as unprotected).
    A worksheet the workbook does not have is protected or unprotected by
    nobody, so it answers neither form.
    """
    expected = rule.boolean("expected_present", default=True)
    sheet = selected_sheet(doc, rule)
    if expected is None or doc.excel_sheet_root(sheet) is None:
        return False
    return (sheet_protection(doc, sheet) is not None) == expected


def check_excel_cell_array_protection_locked(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check locked protection state across an expanded cell range.

    A locked cell is kept from being edited only while its worksheet is
    protected; on an unprotected sheet every cell is editable, and every cell
    starts out locked, so asking for cells to be locked is answered only on a
    protected sheet. Unlocking is a setting that takes effect whenever the
    sheet is protected, so it is read on its own.
    """
    addresses = excel_expand_refs(rule.params["address_range"], max_cells=2048)
    if not addresses:
        return False
    expected = rule.params.get("expected_locked", False)
    if expected and sheet_protection(doc, selected_sheet(doc, rule)) is None:
        return False
    return all(
        excel_cell_locked(doc, selected_sheet(doc, rule), address) == expected
        for address in addresses
    )


def cell_protection_flag(doc: OpenXmlPackage, sheet: str, address: str, name: str) -> bool | None:
    """One protection flag a cell's format gives it, or None when there is no such cell.

    The cell format's own ``protection`` states it, and a flag it does not
    state is at its default -- ``locked`` on, ``hidden`` off -- as
    :func:`excel_cell_locked` reads it. The cell style the format is based on
    (``cellStyleXfs[xfId]``) is not consulted: Excel and LibreOffice draw a
    cell format without ``protection`` as locked and not hidden, whatever
    the style states.
    """
    xf = excel_cell_xf(doc, sheet, address)
    if xf is None:
        return None
    stated = unqualified_attr(first_child(xf, "protection"), name, "")
    return is_on(stated) if stated.strip() else name == "locked"


def is_on(value: str) -> bool:
    """One xsd:boolean attribute as it reads, off when it is unreadable."""
    return value.strip().lower() in ("1", "true")


def check_excel_cell_formula_hidden(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check whether the listed cells keep their formulas out of the formula bar.

    Format Cells > Protection > Hidden takes effect only once the worksheet
    is protected: on an unprotected sheet the formula bar shows every
    formula whatever the flag says. So a cell's formula is hidden exactly
    when its format sets ``hidden`` and the sheet is protected, and
    ``expected_hidden`` is compared with that. A cell the worksheet does not
    write is read with the format it is drawn with
    (:func:`~.excel_dom.excel_cell_style_index`); a worksheet the workbook
    lacks answers neither form.
    """
    addresses = excel_expand_refs(text_value(rule, "address_range"), max_cells=2048)
    expected = rule.boolean("expected_hidden", default=True)
    sheet = selected_sheet(doc, rule)
    if not addresses or expected is None or doc.excel_sheet_root(sheet) is None:
        return False
    protected = sheet_protection(doc, sheet) is not None
    flags = [cell_protection_flag(doc, sheet, address, "hidden") for address in addresses]
    return None not in flags and all((protected and flag) == expected for flag in flags)


def check_excel_sheet_protection_password(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Whether a worksheet's protection is locked behind a password.

    The password itself is never stored, only a hash of it, so this reads
    whether one was set -- which is the part a task can actually ask for.
    """
    expected = rule.params.get("expected_present", True)
    protection = sheet_protection(doc, selected_sheet(doc, rule))
    if type(expected) is not bool or protection is None:
        return False
    hashed = any(
        unqualified_attr(protection, name, "")
        for name in ("password", "hashValue")
    )
    return hashed == expected


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("excel_sheet_protection_present", check_excel_sheet_protection_present),
    RuleSpec(
        "excel_sheet_protection_password",
        check_excel_sheet_protection_password,
    ),
    RuleSpec("excel_cell_array_locked", check_excel_cell_array_protection_locked),
    RuleSpec("excel_cell_formula_hidden", check_excel_cell_formula_hidden),
]
