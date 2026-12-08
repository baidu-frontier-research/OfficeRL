"""What the checks on a real Office package read from its XML: its own text, every text it carries, and its structure.

taskgen/real_doc/fetch_real_docs.py reads these to qualify a document, and the generator to check that an initial document built on a document is
still that document. Nothing here needs more than lxml, so the generator's environment can import it.
"""

from __future__ import annotations

import collections
import hashlib
import io
import posixpath
import re
import urllib.parse
import zipfile

from lxml import etree

#: A web document's XML is untrusted: no entity is expanded and nothing is fetched while parsing it.
XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True, remove_blank_text=False)

#: The parts holding a document's own content, by app: what an edit reads and changes. Masters, layouts, styles and
#: themes are left out, so their placeholder prompts ("Click to edit Master title style") do not count as its text.
CONTENT_PARTS = {
    "Word": re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$"),
    "PPT": re.compile(r"^ppt/(slides/slide\d+|notesSlides/notesSlide\d+)\.xml$"),
    "Excel": re.compile(
        r"^xl/(workbook|sharedStrings|worksheets/sheet\d+|drawings/drawing\d+|tables/table\d+|comments\d*)\.xml$"
    ),
}
#: Charts and diagrams hold visible text too, though not the document's structure.
CHART_AND_DIAGRAM_PARTS = re.compile(r"^(word|ppt|xl)/(charts/chart\d+|diagrams/data\d+)\.xml$")
#: Elements whose text a reader sees: w:t, a:t and x:t (runs, shapes, cell strings, comments), and deleted text.
VISIBLE_TEXT_ELEMENTS = frozenset({"t", "delText"})
PATH_DEPTH = 9

NAMESPACE_PREFIXES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
    "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "x",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": "wp",
    "http://schemas.openxmlformats.org/drawingml/2006/picture": "pic",
    "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
    "http://schemas.openxmlformats.org/drawingml/2006/diagram": "dgm",
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "xdr",
    "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
    "http://schemas.openxmlformats.org/officeDocument/2006/math": "m",
    "urn:schemas-microsoft-com:vml": "v",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape": "wps",
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main": "x14",
    "http://schemas.microsoft.com/office/powerpoint/2010/main": "p14",
}
#: Text is compared as a consistent sample of its character shingles: windows this long, one in this many by hash.
SHINGLE_CHARACTERS, SHINGLE_SAMPLE = 5, 4


def qualified_name(tag) -> str | None:
    """``{namespace}local`` as ``prefix:local``; None for a comment or processing instruction."""
    if not isinstance(tag, str):
        return None
    if tag.startswith("{"):
        namespace, local = tag[1:].split("}", 1)
        return f"{NAMESPACE_PREFIXES.get(namespace, namespace.rstrip('/').rsplit('/', 1)[-1])}:{local}"
    return tag


def relationship_source_dir(rels_name: str) -> str:
    """The folder a .rels part's relative targets resolve against: ``word/_rels/document.xml.rels`` -> ``word``."""
    return posixpath.dirname(posixpath.dirname(rels_name))


def resolve_target(rels_name: str, target: str) -> str:
    """The part name an internal relationship target points to."""
    target = urllib.parse.unquote(target.split("#", 1)[0])
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(relationship_source_dir(rels_name), target))


def rels_part_of(part: str) -> str:
    """The relationships part of ``part``: ``word/vbaProject.bin`` -> ``word/_rels/vbaProject.bin.rels``."""
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", f"{name}.rels")


def reachable_parts(archive: zipfile.ZipFile) -> set[str]:
    """The parts an application reaches: those a chain of internal relationships names, from the package's ``_rels/.rels``."""
    names, reached, queue = set(archive.namelist()), set(), ["_rels/.rels"]
    while queue:
        rels_name = queue.pop()
        if rels_name not in names:
            continue
        for relationship in etree.fromstring(archive.read(rels_name), XML_PARSER):
            if relationship.get("TargetMode") == "External":
                continue
            part = resolve_target(rels_name, relationship.get("Target", ""))
            if part in names and part not in reached:
                reached.add(part)
                queue.append(rels_part_of(part))
    return reached


def scan_package(package: bytes, app: str) -> dict:
    """What the checks read from a package's XML in one pass.

    ``visible_text`` is the document's own text, which the language check reads; ``screen_text`` is every text the
    package carries -- masters, field codes, docProps and external link targets too -- which the instruction and
    contact checks read. ``tags`` counts the elements of the content parts, ``paths`` holds their element paths
    (the structure the near-duplicate check compares), and ``parts`` names every part.
    """
    archive = zipfile.ZipFile(io.BytesIO(package))
    names = archive.namelist()
    visible, screen, tags, paths = [], [], collections.Counter(), set()
    for name in names:
        lower = name.casefold()
        if lower.endswith(".rels"):
            for relationship in etree.fromstring(archive.read(name), XML_PARSER):
                if relationship.get("TargetMode") == "External":
                    screen.append(relationship.get("Target", ""))
            continue
        if not lower.endswith(".xml"):
            continue
        root = etree.fromstring(archive.read(name), XML_PARSER)
        if name.startswith("docProps/"):
            screen.extend(text for text in root.itertext() if text.strip())
            continue
        content, text_scope = (
            bool(CONTENT_PARTS[app].match(name)),
            bool(CONTENT_PARTS[app].match(name) or CHART_AND_DIAGRAM_PARTS.match(name)),
        )
        part_type = re.sub(r"\d+", "N", name)
        stack = [(root, qualified_name(root.tag))]
        while stack:
            element, path = stack.pop()
            local = etree.QName(element).localname
            if element.text and local in VISIBLE_TEXT_ELEMENTS | {"instrText"}:
                screen.append(element.text)
                if text_scope and local in VISIBLE_TEXT_ELEMENTS:
                    visible.append(element.text)
            if content:
                tags[qualified_name(element.tag)] += 1
                paths.add(f"{part_type}|{path}")
            for child in element:
                child_name = qualified_name(child.tag)
                if child_name is not None:
                    stack.append((child, f"{path}/{child_name}" if path.count("/") < PATH_DEPTH else f"{path}/…"))
    return {
        "visible_text": "\n".join(visible),
        "screen_text": "\n".join(screen),
        "tags": tags,
        "paths": paths,
        "parts": names,
    }


def text_shingles(text: str) -> set[int]:
    """A consistent sample of the text's character shingles, whitespace removed: one in ``SHINGLE_SAMPLE`` by hash."""
    compact = re.sub(r"\s+", "", text)
    hashes = {
        int.from_bytes(hashlib.md5(compact[index : index + SHINGLE_CHARACTERS].encode()).digest()[:4], "big")
        for index in range(max(0, len(compact) - SHINGLE_CHARACTERS + 1))
    }
    return {value for value in hashes if value % SHINGLE_SAMPLE == 0}


def jaccard(left: set, right: set) -> float:
    return len(left & right) / len(left | right) if left or right else 1.0
