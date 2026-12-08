"""Whether an initial document built on a real document is still that document.

On a real document, BUILD_INITIAL leaves the file as its author saved it, or makes the one edit that puts a goal's
target into its initial state. A Generator used to building files has another way to a passing initial document: rebuild the
document with its library and write the plan into it. The rules cannot tell -- each reads one property -- and the task
would be a python-docx template again, which is what generating on real files is for. This is the check that says no,
run on every attempt against the original as it was fetched.

**What is compared.** Parts after parsing, never bytes: a library that opens and saves a package re-serializes every
part it loaded, with other quotes in the declaration and no whitespace between elements, where nothing changed.

* No part the original's relationships reach may be missing. A part nothing reaches is left out: a library drops those on
  save, and no reader ever saw them.
* The parts that carry the document's design -- its theme, styles, numbering, settings and fonts, its slide masters and
  layouts -- must be unchanged. A rebuild replaces them with its template's, and an edit to one target has no reason to
  touch them.
* The content parts must keep most of the original's element paths, the structure a rebuild writes differently, and most of
  its text. Either floor leaves room for the edit itself.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from lxml import etree

from taskgen.core.office.package_scan import reachable_parts, scan_package, text_shingles

#: The parts that carry a document's design, by app.
DESIGN_PARTS = {
    "Word": re.compile(r"^word/(styles|numbering|settings|fontTable|theme/theme\d+)\.xml$"),
    "PPT": re.compile(r"^ppt/(theme/theme\d+|slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+)\.xml$"),
    "Excel": re.compile(r"^xl/(styles|theme/theme\d+)\.xml$"),
}
#: Shares of the original's content-part element paths and text shingles the initial document must still hold.
PATH_RETENTION_FLOOR, TEXT_RETENTION_FLOOR = 0.9, 0.8
_CANONICAL_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True, remove_blank_text=True)
#: Names quoted per finding, so a rebuild's hundred parts do not crowd out the rest of a repair packet.
NAMES_SHOWN = 8


def canonical_xml(data: bytes) -> bytes:
    """A part as C14N after dropping whitespace between elements: equal for two serializations of one tree."""
    return etree.tostring(etree.fromstring(data, _CANONICAL_PARSER), method="c14n")


def retention(original: set, kept: set) -> float:
    return len(original & kept) / len(original) if original else 1.0


def _listed(names: list[str]) -> str:
    more = [f"... and {len(names) - NAMES_SHOWN} more"] if len(names) > NAMES_SHOWN else []
    return ", ".join([*names[:NAMES_SHOWN], *more])


def original_comparison(original_path: Path, initial_path: Path) -> dict[str, object]:
    """What Python finds comparing the initial document with the original, for the Auditor: whether they are byte for byte the same
    file, and otherwise which parts were added, removed or changed -- an XML part compared after parsing, as above."""
    original_bytes, initial_bytes = original_path.read_bytes(), initial_path.read_bytes()
    if original_bytes == initial_bytes:
        return {"byte_identical": True, "added_parts": [], "removed_parts": [], "changed_parts": []}
    original, initial = zipfile.ZipFile(io.BytesIO(original_bytes)), zipfile.ZipFile(io.BytesIO(initial_bytes))
    before, after = set(original.namelist()), set(initial.namelist())
    changed = []
    for part in sorted(before & after):
        old, new = original.read(part), initial.read(part)
        if old == new:
            continue
        if part.endswith((".xml", ".rels")):
            try:
                if canonical_xml(old) == canonical_xml(new):
                    continue
            except etree.XMLSyntaxError:
                pass
        changed.append(part)
    return {
        "byte_identical": False,
        "added_parts": sorted(after - before),
        "removed_parts": sorted(before - after),
        "changed_parts": changed,
    }


def preservation_findings(original_path: Path, initial_path: Path, app: str) -> list[dict[str, str]]:
    """What the initial document lost or replaced of the original, one ``{problem, evidence}`` per kind; empty when it is still the original."""
    original_bytes, initial_bytes = original_path.read_bytes(), initial_path.read_bytes()
    if original_bytes == initial_bytes:
        return []
    try:
        original, initial = zipfile.ZipFile(io.BytesIO(original_bytes)), zipfile.ZipFile(io.BytesIO(initial_bytes))
    except zipfile.BadZipFile:
        return []  # an unreadable package is already a finding of the inspection
    findings, kept = [], set(initial.namelist())
    fix = (
        f"Start again from the original {original_path.name} as it was supplied and make only the edit a goal's initial "
        f"state requires, through the package's own parts; never rebuild the file or save it through a library that "
        f"rewrites parts it does not model."
    )

    missing = sorted(
        part for part in reachable_parts(original) if part not in kept and not part.startswith("docProps/")
    )
    if missing:
        findings.append(
            {
                "problem": f"The initial document is missing {len(missing)} part(s) the original {original_path.name} holds.",
                "evidence": f"Missing: {_listed(missing)}. {fix}",
            }
        )

    changed = []
    for part in sorted(part for part in original.namelist() if DESIGN_PARTS[app].match(part) and part in kept):
        try:
            if canonical_xml(original.read(part)) != canonical_xml(initial.read(part)):
                changed.append(part)
        except etree.XMLSyntaxError:
            changed.append(part)
    if changed:
        findings.append(
            {
                "problem": f"The initial document changed {len(changed)} part(s) that carry the original's design: its theme, "
                f"styles, masters or layouts.",
                "evidence": f"Changed: {_listed(changed)}. No initial state needs these changed, and a rebuilt file "
                f"replaces them with its library's template. {fix}",
            }
        )

    before, after = scan_package(original_bytes, app), scan_package(initial_bytes, app)
    paths, text = (
        retention(before["paths"], after["paths"]),
        retention(text_shingles(before["visible_text"]), text_shingles(after["visible_text"])),
    )
    if paths < PATH_RETENTION_FLOOR or text < TEXT_RETENTION_FLOOR:
        findings.append(
            {
                "problem": f"The initial document keeps {paths:.0%} of the original's content structure and {text:.0%} of its "
                f"text, short of {PATH_RETENTION_FLOOR:.0%} and {TEXT_RETENTION_FLOOR:.0%}: it is not the "
                f"original document any more.",
                "evidence": f"Element paths of the original's content parts still present: {paths:.1%}; text kept: "
                f"{text:.1%}. {fix}",
            }
        )
    return findings
