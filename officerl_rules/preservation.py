"""Whether a saved document still holds what the file it was seeded from held.

Every OfficeRL task asks for an edit in place: the system prompt says "Do not rebuild the
document from scratch" and the user prompt says to leave every other part of the file unchanged.
The rules, though, only read back the one property the instruction named, so a trajectory that
throws the seed away, builds a new package with invented content, and sets that one property on it
scores exactly as well as one that made the edit. This is the check that says no.

It is deliberately *not* a per-task ``preservation_guards`` rule. That mechanism returns no rules
for a task that does not declare them and the guard then passes by default, so an invariant
expressed there is only as good as the last person to remember it -- the field has existed since
the task landed and no task in the pool declares it. This runs for every submission instead, and
task data is left to say what is task-specific.

**What is compared, and why not the package.** Comparing part names or part bytes does not
separate the two cases: python-docx builds its new documents from a template whose styles, theme
and fontTable are the same parts a seeded document carries, so a from-scratch rebuild keeps most
parts byte-identical. What does separate them is the content: the paragraphs, cell values and
shared strings the seed carried. A rebuild does not have them. They are read by qualified name
after parsing, so a part re-serialised with other namespace prefixes or character references
still counts as holding what it holds.

**Which parts are read.** Only the parts an application reaches: those a chain of internal
relationships names, starting from the package's own ``_rels/.rels``, in the seed and the
submission alike. A part nothing relates is never opened, so a rebuilt document carrying an
untouched copy of the seed's ``word/document.xml`` under a name nothing points at shows none of
it, and keeps none of it here.

**What one piece of content is.** A paragraph's text is read whole, however it is split into
runs, since formatting part of a paragraph splits its run without changing a character of it; a
string is read without its phonetic guide; and a cell's cached value is not read where it is
derived -- the result of a formula, the index of a shared string -- since a library that does
not calculate writes the one empty and renumbers the other; a Strict workbook's date, ISO 8601
text, is read as the serial a Transitional save writes for it; and a number is read at the digits
Excel keeps, however its writer spelled it. Each piece is then compared as the set of its
overlapping character windows rather than as a whole, so an edit to the text itself, a word
replaced throughout, gives up the windows around the change and not every paragraph it touched.

**Where the floor sits.** ``RETENTION_FLOOR`` lies between what legitimate paths keep (an edit
through a library, a library round-trip, rewriting one part inside the package) and what a rebuild
keeps (a blank template's placeholder text at most), away from both.

**What it does not catch.** A rebuild that copies the seed's text back into the new package
retains that text by construction, and nothing here stops that. The complement would be a check
on the parts a rebuild cannot reproduce, which is entangled with openpyxl dropping ``xl/drawings``
and ``xl/diagrams`` on save, and so is left for a decision about whether those saves should score
at all.

**Parts that no longer parse.** :func:`malformed_parts` is the other check run for every
submission: a package whose XML part was torn partway through writing still opens as a ZIP, and
every rule that does not read that part still passes, while Office refuses the file or repairs it
by dropping the part. A part in an encoding Office refuses, and a package whose
``[Content_Types].xml`` is missing or gives the main part no main document's type, are failed
with it: Office does not open either, while the rules would read both. :func:`duplicate_parts`
and :func:`redirected_main_part` are run alongside it for the same reason: each describes a
package whose rules read parts Office does not show.
"""

from __future__ import annotations

import io
import logging
import posixpath
import zipfile
from xml.parsers import expat

from lxml import etree

from .ooxml import excel_serial_from_iso, office_part_encoding, resolve_target

LOGGER = logging.getLogger(__name__)

#: Retention at or above this is an edit; below it is a rebuild. See the module docstring for where
#: it sits; the band it sits in is a property of the seed pool, so re-check it against the pool
#: before moving it.
RETENTION_FLOOR = 0.40

_MAIN_NAMESPACES = {
    "wordprocessingml": (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ),
    "drawingml": (
        "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://purl.oclc.org/ooxml/drawingml/main",
    ),
    "spreadsheetml": (
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "http://purl.oclc.org/ooxml/spreadsheetml/main",
    ),
}
#: The elements holding one piece of the document's content, by qualified name so whatever prefixes
#: a writer chose and however it escaped the characters read the same: Word and PowerPoint
#: paragraphs (``w:p``, ``a:p``), Excel shared and inline strings (``si``, ``is``) and comment
#: text. Shared and inline strings are both read, so a round-trip moving a string between them is
#: not mistaken for losing it. Both the transitional and the strict namespaces are listed.
_BLOCK_TAGS = tuple(
    f"{{{namespace}}}{local}"
    for family, locals_ in (
        ("wordprocessingml", ("p",)),
        ("drawingml", ("p",)),
        ("spreadsheetml", ("si", "is", "text")),
    )
    for namespace in _MAIN_NAMESPACES[family]
    for local in locals_
)
#: The elements whose text is content, and the breaks read as the white space they show as.
_TEXT_TAGS = tuple(
    f"{{{namespace}}}t" for family in _MAIN_NAMESPACES for namespace in _MAIN_NAMESPACES[family]
)
_BREAK_TAGS = tuple(
    f"{{{namespace}}}{local}"
    for family, locals_ in (("wordprocessingml", ("tab", "br", "cr")), ("drawingml", ("br",)))
    for namespace in _MAIN_NAMESPACES[family]
    for local in locals_
)
_SPREADSHEET = _MAIN_NAMESPACES["spreadsheetml"]
#: A cell's cached value, read as a piece of its own unless it is derived.
_VALUE_TAGS = tuple(f"{{{namespace}}}v" for namespace in _SPREADSHEET)
_CELL_TAGS = frozenset(f"{{{namespace}}}c" for namespace in _SPREADSHEET)
_FORMULA_TAGS = tuple(f"{{{namespace}}}f" for namespace in _SPREADSHEET)
#: A phonetic guide, which Excel shows above a string only on request and never as its value.
_PHONETIC_TAGS = tuple(f"{{{namespace}}}rPh" for namespace in _SPREADSHEET)

#: Package metadata and relationship parts carry no document content and are rewritten wholesale by
#: every library, so reading them would measure the writer rather than the document.
_SKIP_PREFIXES = ("docProps/", "_rels/")
#: Pieces this short or shorter, in UTF-8 bytes, are punctuation and single digits shared by
#: unrelated documents.
_MIN_TOKEN_BYTES = 3
#: The width, in characters, of the windows a piece is compared by; a shorter piece is one window.
_WINDOW = 8
#: The package members held as XML: the parts and their relationships.
_XML_SUFFIXES = (".xml", ".rels")
#: The main part of each kind of package, the one the rules read by name.
_CANONICAL_MAIN_PARTS = ("word/document.xml", "xl/workbook.xml", "ppt/presentation.xml")
#: A relationship of a ``.rels`` part; Office and LibreOffice read no other namespace.
_PACKAGE_RELATIONSHIP = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
#: The ``officeDocument`` relationship type, transitional and strict.
_MAIN_PART_TYPES = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
)
#: The package's content types: its name exactly as LibreOffice looks it up, and its root.
_CONTENT_TYPES = "[Content_Types].xml"
_CONTENT_TYPES_ROOT = "{http://schemas.openxmlformats.org/package/2006/content-types}Types"
_CONTENT_TYPES_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
#: The content types a main part of each kind opens as: the document, its template, and their
#: macro-enabled forms (and a presentation's slide show). A main part of another name may be any.
_MAIN_CONTENT_TYPES = {
    main: frozenset(f"application/vnd.{kind}.main+xml" for kind in kinds)
    for main, kinds in (
        (
            "word/document.xml",
            (
                "openxmlformats-officedocument.wordprocessingml.document",
                "openxmlformats-officedocument.wordprocessingml.template",
                "ms-word.document.macroEnabled",
                "ms-word.template.macroEnabledTemplate",
            ),
        ),
        (
            "xl/workbook.xml",
            (
                "openxmlformats-officedocument.spreadsheetml.sheet",
                "openxmlformats-officedocument.spreadsheetml.template",
                "ms-excel.sheet.macroEnabled",
                "ms-excel.template.macroEnabled",
            ),
        ),
        (
            "ppt/presentation.xml",
            (
                "openxmlformats-officedocument.presentationml.presentation",
                "openxmlformats-officedocument.presentationml.slideshow",
                "openxmlformats-officedocument.presentationml.template",
                "ms-powerpoint.presentation.macroEnabled",
                "ms-powerpoint.slideshow.macroEnabled",
                "ms-powerpoint.template.macroEnabled",
            ),
        ),
    )
}


def _derived(value: etree._Element) -> bool:
    """Whether a cell value is computed from the rest of the package rather than held by it."""
    cell = value.getparent()
    if cell is None or cell.tag not in _CELL_TAGS:
        return False
    return cell.get("t") == "s" or any(cell.find(tag) is not None for tag in _FORMULA_TAGS)


def _cell_value(value: etree._Element) -> str:
    """A cell's held value as the number Excel stores; a Strict date (``t="d"``) is ISO 8601 text
    that a save into Transitional writes as its serial, so it is read as that serial.

    A number is read at the 15 significant digits Excel keeps rather than as spelled: writers
    print one double differently (Excel ``284543.43000000005``, LibreOffice ``284543.43``), and a
    resave that changed no value must not read as one that lost it.
    """
    cell = value.getparent()
    text = value.text or ""
    kind = cell.get("t", "n") if cell is not None else "n"
    if kind == "d":
        text = excel_serial_from_iso(text) or text
    elif kind != "n":
        return text
    try:
        return f"{float(text):.15g}"
    except ValueError:
        return text


def _content(part: bytes) -> list[str]:
    """The pieces of one part's content; a part that does not parse gives what it can."""
    parser = etree.XMLParser(resolve_entities=False, huge_tree=True, recover=True, no_network=True)
    try:
        root = etree.fromstring(part, parser=parser)
    except (etree.XMLSyntaxError, ValueError):
        return []
    if root is None:
        return []
    pieces: dict[etree._Element, list[str]] = {}
    for element in root.iter(*_TEXT_TAGS, *_BREAK_TAGS, *_VALUE_TAGS):
        if element.tag in _VALUE_TAGS:
            if not _derived(element):
                pieces.setdefault(element, []).append(_cell_value(element))
            continue
        if next(element.iterancestors(*_PHONETIC_TAGS), None) is not None:
            continue
        block = next(element.iterancestors(*_BLOCK_TAGS), element)
        pieces.setdefault(block, []).append(
            " " if element.tag in _BREAK_TAGS else element.text or ""
        )
    return [" ".join("".join(texts).split()) for texts in pieces.values()]


def _windows(piece: str) -> set[str]:
    if len(piece.encode("utf-8")) <= _MIN_TOKEN_BYTES:
        return set()
    if len(piece) <= _WINDOW:
        return {piece}
    return {piece[start : start + _WINDOW] for start in range(len(piece) - _WINDOW + 1)}


def _relationships(package: zipfile.ZipFile, names: dict[str, str], part: str) -> etree._Element | None:
    """The parsed relationships part of one part (``""`` is the package), or None when it has none
    that parses."""
    source = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    name = names.get(source.casefold())
    if name is None:
        return None
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    try:
        return etree.fromstring(package.read(name), parser=parser)
    except (etree.XMLSyntaxError, ValueError):
        return None


def reachable_parts(package: zipfile.ZipFile) -> list[str]:
    """The parts an application can reach, by their names in the package.

    These are the targets of a chain of internal relationships starting from the package's own
    ``_rels/.rels``; a part nothing relates is never opened, whatever it is called. Names are
    resolved case-folded, as a package reader resolves them.
    """
    names = {name.casefold(): name for name in package.namelist()}
    reached: dict[str, str] = {}
    pending = [""]
    while pending:
        part = pending.pop()
        root = _relationships(package, names, part)
        for relationship in [] if root is None else root.iter(_PACKAGE_RELATIONSHIP):
            if (relationship.get("TargetMode") or "").casefold() == "external":
                continue
            target = resolve_target(part, relationship.get("Target") or "")
            name = names.get(target.casefold())
            if name is not None and name.casefold() not in reached:
                reached[name.casefold()] = name
                pending.append(name)
    return list(reached.values())


def content_pieces(document: bytes) -> set[str]:
    """Every distinct piece of content the document carries, across the XML parts an application
    reaches (:func:`reachable_parts`)."""
    pieces: set[str] = set()
    with zipfile.ZipFile(io.BytesIO(document)) as package:
        for name in reachable_parts(package):
            if not name.lower().endswith(".xml") or name.startswith(_SKIP_PREFIXES):
                continue
            pieces.update(_content(package.read(name)))
    return pieces


def payload(document: bytes) -> set[str]:
    """Every distinct window of content the document carries, which retention is measured over."""
    return {window for piece in content_pieces(document) for window in _windows(piece)}


def _well_formed(part: bytes) -> bool:
    """Whether one part parses as XML, read the way the rules read it (expat, with no tree built).

    Namespaces are processed as the rules' parser processes them, so a prefix the part never
    declares fails here as it fails there, and as Office and LibreOffice refuse it. A part that
    declares a document type is malformed too: Office parts never carry one, Word and LibreOffice
    refuse the file, while the rules' parser would expand its entities into text nobody sees. So
    is a part declaring an encoding other than UTF-8 or UTF-16, which the package format forbids
    and Office refuses (:func:`.ooxml.office_part_encoding`); expat cannot even decode a
    multi-byte one such as GBK, and says so with a ``ValueError``.
    """
    if not office_part_encoding(part):
        return False
    parser = expat.ParserCreate(namespace_separator=" ")
    doctypes: list[str] = []
    parser.StartDoctypeDeclHandler = lambda name, *_: doctypes.append(name)
    try:
        parser.Parse(part, True)
    except (expat.ExpatError, ValueError):
        return False
    return not doctypes


def _main_part_targets(package: zipfile.ZipFile) -> list[str] | None:
    """The parts the package's ``officeDocument`` relationships name, as written; None when its
    package relationships are missing or do not parse."""
    names = {name.casefold(): name for name in package.namelist()}
    if "_rels/.rels" not in names:
        return None
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    try:
        root = etree.fromstring(package.read(names["_rels/.rels"]), parser=parser)
    except (etree.XMLSyntaxError, ValueError):
        return None
    return [
        posixpath.normpath((relationship.get("Target") or "").lstrip("/"))
        for relationship in root.iter(_PACKAGE_RELATIONSHIP)
        if relationship.get("Type") in _MAIN_PART_TYPES
        and (relationship.get("TargetMode") or "").casefold() != "external"
    ]


def _content_types_open(package: zipfile.ZipFile) -> bool:
    """Whether the package's ``[Content_Types].xml`` lets Office and LibreOffice open it.

    Neither opens a package without one -- LibreOffice looks for it by exactly that name -- nor
    one whose main part it does not give the type of a main document of its kind, by an
    ``Override`` naming the part exactly as the package relationship does or else by the
    ``Default`` for its extension. A content types part that does not parse is reported as
    malformed by its own name already.
    """
    if _CONTENT_TYPES not in package.namelist():
        return False
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    try:
        root = etree.fromstring(package.read(_CONTENT_TYPES), parser=parser)
    except (etree.XMLSyntaxError, ValueError):
        return True
    if root.tag != _CONTENT_TYPES_ROOT:
        return False
    overrides = {
        element.get("PartName"): element.get("ContentType")
        for element in root.iter(f"{_CONTENT_TYPES_NS}Override")
    }
    defaults = {
        (element.get("Extension") or "").casefold(): element.get("ContentType")
        for element in root.iter(f"{_CONTENT_TYPES_NS}Default")
    }
    every_main_type = frozenset().union(*_MAIN_CONTENT_TYPES.values())
    for target in _main_part_targets(package) or ():
        declared = overrides.get(f"/{target}")
        if declared is None:
            declared = defaults.get(posixpath.splitext(target)[1].lstrip(".").casefold())
        if declared not in _MAIN_CONTENT_TYPES.get(target.casefold(), every_main_type):
            return False
    return True


def _malformed(package: zipfile.ZipFile) -> list[str]:
    malformed = [
        name
        for name in package.namelist()
        if name.lower().endswith(_XML_SUFFIXES) and not _well_formed(package.read(name))
    ]
    if _CONTENT_TYPES not in malformed and not _content_types_open(package):
        malformed.append(_CONTENT_TYPES)
    return malformed


def malformed_parts(seed: bytes | None, saved: bytes) -> list[str]:
    """The XML parts of ``saved`` that are not well-formed, except those already broken in ``seed``.

    A part torn partway through writing is one Office refuses to open, or opens without; a rule
    that never reads that part would still pass, so the submission is failed here instead. A
    package whose content types Office cannot open it by (:func:`_content_types_open`) is listed
    as ``[Content_Types].xml``. A defect the seed already carried is not the submission's, and is
    left alone. Names compare case-folded, as a package reader resolves them. Without a seed every
    malformed part counts.
    """
    inherited: set[str] = set()
    if seed is not None:
        with zipfile.ZipFile(io.BytesIO(seed)) as before:
            inherited = {name.casefold() for name in _malformed(before)}
    with zipfile.ZipFile(io.BytesIO(saved)) as after:
        return sorted(name for name in _malformed(after) if name.casefold() not in inherited)


def _duplicated(package: zipfile.ZipFile) -> set[str]:
    """The part names a package holds more than once, each case-folded as a reader resolves it."""
    counts: dict[str, int] = {}
    for name in package.namelist():
        folded = name.casefold()
        counts[folded] = counts.get(folded, 0) + 1
    return {name for name, count in counts.items() if count > 1}


def duplicate_parts(seed: bytes | None, saved: bytes) -> list[str]:
    """The parts ``saved`` holds more than once, except those already doubled in ``seed``.

    OPC forbids two parts sharing one name; a reader resolves such a package to a single copy
    (Python's ZipFile, and so this scorer, read the last one written). A submission can therefore
    keep the seed's part and append a corrected copy: every rule reads the appended copy and passes,
    while Office and LibreOffice refuse to open the file at all. That is failed here, like a
    malformed part. A name the seed already carried twice is not the submission's doing. Names
    compare case-folded, as a package reader resolves them. Without a seed every doubled part counts.
    """
    inherited: set[str] = set()
    if seed is not None:
        with zipfile.ZipFile(io.BytesIO(seed)) as before:
            inherited = _duplicated(before)
    with zipfile.ZipFile(io.BytesIO(saved)) as after:
        return sorted(name for name in _duplicated(after) if name not in inherited)


def _main_parts(package: zipfile.ZipFile) -> list[str] | None:
    """The parts the package's ``officeDocument`` relationships name, case-folded; None when its
    package relationships are missing or do not parse."""
    targets = _main_part_targets(package)
    return None if targets is None else [target.casefold() for target in targets]


def redirected_main_part(seed: bytes | None, saved: bytes) -> list[str]:
    """The main parts ``saved`` names other than the canonical one, or why it names none.

    Office and LibreOffice open the part the package's ``officeDocument`` relationship names, while
    the rules read the main part by its usual name (``word/document.xml``, ``xl/workbook.xml``,
    ``ppt/presentation.xml``). A submission can therefore point that relationship at an untouched
    copy and edit the part nobody displays: every rule passes on content Office never shows. That is
    failed here, as is a package left with no ``officeDocument`` relationship, which neither opens.
    A seed whose own main part is not the canonical one is graded as it is, and is left alone.
    Without a seed only a relationship naming another part counts.
    """
    if seed is not None:
        with zipfile.ZipFile(io.BytesIO(seed)) as before:
            original = _main_parts(before)
        if original is None or len(original) != 1 or original[0] not in _CANONICAL_MAIN_PARTS:
            return []
    with zipfile.ZipFile(io.BytesIO(saved)) as after:
        targets = _main_parts(after)
    if not targets:
        return [] if seed is None else ["no officeDocument relationship"]
    wanted = _CANONICAL_MAIN_PARTS if seed is None else original
    return sorted(target for target in set(targets) if target not in wanted)


def retention(seed: bytes, saved: bytes) -> float:
    """The share of the seed's content the saved document still carries.

    A seed with no readable content -- an empty workbook, a deck of pictures -- has nothing to
    preserve and returns 1.0 rather than dividing by zero, which keeps the check from failing a
    submission on a property its seed never had.
    """
    before = payload(seed)
    if not before:
        return 1.0
    return len(before & payload(saved)) / len(before)


def preserved(seed: bytes, saved: bytes, floor: float = RETENTION_FLOOR) -> tuple[bool, float]:
    """``(passed, retention)`` for one submission against the file it was seeded from.

    A document that cannot be opened as a package at all fails: the submission is not a readable
    Office file, and the rules that follow would only report the same thing less clearly.
    """
    try:
        measured = retention(seed, saved)
    except (zipfile.BadZipFile, OSError) as exc:
        LOGGER.warning("Preservation check could not read the submission as a package: %s", exc)
        return False, 0.0
    return measured >= floor, measured
