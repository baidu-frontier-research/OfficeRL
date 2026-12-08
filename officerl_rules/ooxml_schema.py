"""Schema validity of an OOXML package's parts, and which errors an edit introduced.

A rule reads the one element or attribute its check names, so markup around it can be anything:
an attribute the schema does not have, children in the wrong order, a PowerPoint shape structure
written inside a Word shape. Office rejects or repairs such a file, while the rule still passes.
This validates every part against the ISO/IEC 29500-4 (Transitional) schemas bundled beside it,
so a caller can hold an edited package to the schema rather than to the one thing a rule reads.

Markup compatibility is resolved first, the way a consumer that understands exactly the bundled
namespaces would: an ``mc:AlternateContent`` keeps the first ``mc:Choice`` whose ``Requires`` it
understands, otherwise its ``mc:Fallback``, and elements and attributes of an ``mc:Ignorable``
namespace it does not understand are dropped. An element of such a namespace that sits where
the schema admits any element (a ``graphicData``, for example) is out of scope rather than an
error, since there is no schema here to hold it to.

An edit is judged by :func:`new_errors`: the errors the edited package has that its seed did not.
A seed's own defects are the seed's, and an edit that leaves them alone introduces nothing.
"""

from __future__ import annotations

import collections
import functools
import io
import re
import zipfile
from pathlib import Path

from lxml import etree

SCHEMA_ROOT = Path(__file__).with_name("schemas")
MC_NAMESPACE = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_MC = f"{{{MC_NAMESPACE}}}"
#: SpreadsheetML types a cell's text as a plain string, so the schema admits no attribute on it, yet
#: Excel itself writes ``xml:space="preserve"`` there to keep leading and trailing spaces.
_XML_SPACE = re.compile(
    r"^Element '[^']*', attribute '\{http://www\.w3\.org/XML/1998/namespace\}space': "
    r"The attribute '[^']*' is not allowed\.$"
)
#: What the libraries the policy and the generator edit with write on every save, and Office opens
#: as written: openpyxl gives each pivot table definition an ``r:id`` the schema does not declare,
#: and python-pptx's chart templates number axes with negative ids where the schema wants unsigned.
_LIBRARY_OUTPUT = re.compile(
    r"^Element '\{http://schemas\.openxmlformats\.org/spreadsheetml/2006/main\}pivotTableDefinition', "
    r"attribute '\{http://schemas\.openxmlformats\.org/officeDocument/2006/relationships\}id': "
    r"The attribute '[^']*' is not allowed\.$"
    r"|^Element '\{http://schemas\.openxmlformats\.org/drawingml/2006/chart\}(?:axId|crossAx)', "
    r"attribute 'val': '-\d+' is not a valid value of the atomic type 'xs:unsignedInt'\.$"
)
_UNDECLARED = re.compile(
    r"^Element '\{(?P<ns>[^}]*)\}[^']*': No matching global element declaration available, "
    r"but demanded by the strict wildcard\.$"
)


@functools.lru_cache(maxsize=1)
def bundle_schema() -> etree.XMLSchema:
    return etree.XMLSchema(etree.parse(str(SCHEMA_ROOT / "bundle.xsd")))


@functools.lru_cache(maxsize=1)
def understood_namespaces() -> frozenset[str]:
    """Every target namespace the bundle declares, plus markup compatibility itself."""
    namespaces = {MC_NAMESPACE}
    for path in SCHEMA_ROOT.rglob("*.xsd"):
        target = etree.parse(str(path)).getroot().get("targetNamespace")
        if target and not target.startswith("urn:office-rl-tasktrain:"):
            namespaces.add(target)
    return frozenset(namespaces)


def _namespace(tag: object) -> str:
    return tag[1:].split("}", 1)[0] if isinstance(tag, str) and tag.startswith("{") else ""


def _prefixes(element: etree._Element, value: str | None) -> set[str]:
    """The namespaces a space-separated prefix list names; a prefix not bound here names none."""
    return {element.nsmap[prefix] for prefix in (value or "").split() if prefix in element.nsmap}


def _choose(alternate: etree._Element, understood: frozenset[str]) -> list[etree._Element]:
    """The children an AlternateContent stands for: the first understood Choice, else Fallback."""
    for branch in alternate:
        if branch.tag == f"{_MC}Choice" and _prefixes(branch, branch.get("Requires")) <= understood:
            return list(branch)
        if branch.tag == f"{_MC}Fallback":
            return list(branch)
    return []


def _resolve(element: etree._Element, ignorable: frozenset[str], understood: frozenset[str]) -> None:
    ignorable = ignorable | frozenset(_prefixes(element, element.get(f"{_MC}Ignorable")) - understood)
    for name in list(element.attrib):
        if _namespace(name) == MC_NAMESPACE or _namespace(name) in ignorable:
            del element.attrib[name]
    index = 0
    while index < len(element):
        child = element[index]
        if not isinstance(child.tag, str):
            index += 1
            continue
        if child.tag == f"{_MC}AlternateContent":
            chosen = _choose(child, understood)
            element.remove(child)
            for offset, replacement in enumerate(chosen):
                element.insert(index + offset, replacement)
            continue
        if _namespace(child.tag) in ignorable:
            element.remove(child)
            continue
        _resolve(child, ignorable, understood)
        index += 1


def _error_element(root: etree._Element, path: str | None, namespaces: dict[str, str]) -> etree._Element | None:
    """The element one schema error is about, found by the path the error log gives it."""
    if not path:
        return None
    try:
        found = root.getroottree().xpath(path, namespaces=namespaces)
    except etree.XPathError:
        return None
    return next((item for item in found if isinstance(item, etree._Element)), None)


def part_error_elements(xml: bytes) -> list[tuple[etree._Element | None, str]] | None:
    """The schema errors of one part with the element each is about, or None when the bundle has
    no schema for its root.

    The element is the one in the part as the schema reads it, alternate content resolved; it is
    None for an error that names no element, such as XML that is not well formed.
    """
    try:
        root = etree.fromstring(xml, parser=etree.XMLParser(resolve_entities=False, huge_tree=True))
    except etree.XMLSyntaxError as error:
        return [(None, f"not well-formed XML: {error}")]
    understood = understood_namespaces()
    if _namespace(root.tag) not in understood:
        return None
    _resolve(root, frozenset(), understood)
    schema = bundle_schema()
    schema.validate(root)
    errors = []
    namespaces: dict[str, str] = {}
    if schema.error_log:
        namespaces = {prefix: uri for element in root.iter() for prefix, uri in element.nsmap.items() if prefix}
    for entry in schema.error_log:
        match = _UNDECLARED.match(entry.message)
        if match and match["ns"] not in understood:
            continue
        if _XML_SPACE.match(entry.message) or _LIBRARY_OUTPUT.match(entry.message):
            continue
        errors.append((_error_element(root, entry.path, namespaces), entry.message))
    return errors


def part_errors(xml: bytes) -> list[str] | None:
    """The schema errors of one part, or None when the bundle has no schema for its root."""
    errors = part_error_elements(xml)
    return None if errors is None else [message for _, message in errors]


def package_errors(package: str | Path | bytes) -> dict[str, list[str]]:
    """Schema errors per XML part of a package, for the parts the bundle has a schema for."""
    source = io.BytesIO(package) if isinstance(package, bytes) else package
    found: dict[str, list[str]] = {}
    with zipfile.ZipFile(source) as archive:
        for name in archive.namelist():
            if not name.endswith(".xml"):
                continue
            errors = part_errors(archive.read(name))
            if errors is not None:
                found[name] = errors
    return found


def new_errors(seed: str | Path | bytes, edited: str | Path | bytes) -> dict[str, list[str]]:
    """The schema errors the edited package has that the seed did not, per part.

    Errors are compared as messages, counted per part, so an edit that repeats a defect the seed
    already had in that part once more introduces the one extra instance.
    """
    before = package_errors(seed)
    introduced: dict[str, list[str]] = {}
    for part, errors in package_errors(edited).items():
        extra = collections.Counter(errors) - collections.Counter(before.get(part, []))
        if extra:
            introduced[part] = sorted(extra.elements())
    return introduced
