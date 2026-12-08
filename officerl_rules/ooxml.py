#!/usr/bin/env python3
from __future__ import annotations

import datetime
import functools
import hashlib
import io
import math
import os
import posixpath
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Iterator
from contextvars import ContextVar
from decimal import Decimal, ROUND_HALF_UP
from enum import StrEnum
from typing import Any, Self, TypeVar, TypedDict, overload

try:
    from PIL import Image as PillowImage
except ImportError:  # Pillow is optional: without it images are told apart by their bytes.
    PillowImage = None


_DefaultT = TypeVar("_DefaultT")


class Relationship(TypedDict):
    """Resolved attributes of one OOXML package relationship."""

    target: str
    type: str
    mode: str
    path: str


class Compare(StrEnum):
    """The relation a rule asks an observed value to satisfy.

    Not every relation is meaningful for every kind of value. Comparison
    helpers accept only the relations defined by their value domain.
    """

    EQUALS = "equals"
    GREATER_THAN = "greater_than"
    GREATER_OR_EQUAL = "greater_or_equal"
    LESS_THAN = "less_than"
    LESS_OR_EQUAL = "less_or_equal"
    NOT_EQUALS = "not_equals"
    CONTAINS = "contains"
    NOT_CONTAINS = "not_contains"


REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
"""The namespace of a ``.rels`` part's elements, in transitional and strict
packages alike; a ``Relationship`` in any other namespace is not one."""
WORDPROCESSINGML_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SPREADSHEETML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PRESENTATIONML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
DRAWINGML_CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
WORDPROCESSING_DRAWING_NS = (
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
)
MARKUP_COMPATIBILITY_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EXTENDED_PROPERTIES_NS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
)
XML_NS = "http://www.w3.org/XML/1998/namespace"
VML_NS = "urn:schemas-microsoft-com:vml"
OFFICE_NS = "urn:schemas-microsoft-com:office:office"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
"""The Excel 2010 ``x14`` extension namespace: sparkline groups, the 2010
data-bar twins and the other worksheet extensions Excel 2010 added."""
WORD_2010_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
"""The Word 2010 ``w14`` extension namespace: text effects such as
``w14:glow`` and ``w14:textFill``, and the other run properties Word 2010 added."""
POWERPOINT_2010_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
"""The PowerPoint 2010 ``p14`` extension namespace: sections, embedded media,
transition durations and the 2010 transition presets."""
DIAGRAM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
"""The SmartArt data model's namespace, which also names a graphic frame holding one."""
DIAGRAM_DRAWING_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"
"""The namespace of the shapes Office caches for a SmartArt graphic, and of the
``dsp:dataModelExt`` naming the part that holds them."""

def relationship_uri(part_kind: str) -> str:
    """Return the officeDocument relationship type URI for one part kind.

    ``part_kind`` is the final URI segment as spelled in the OOXML spec, for
    example "header", "slideLayout", or "pivotCacheDefinition".
    """
    return f"{REL_NS}/{part_kind}"


_TRANSITIONAL = "http://schemas.openxmlformats.org/"
_STRICT = "http://purl.oclc.org/ooxml/"
STRICT_NAMESPACES: dict[str, str] = {
    f"{_STRICT}{strict}": f"{_TRANSITIONAL}{transitional}"
    for strict, transitional in (
        ("wordprocessingml/main", "wordprocessingml/2006/main"),
        ("spreadsheetml/main", "spreadsheetml/2006/main"),
        ("presentationml/main", "presentationml/2006/main"),
        ("drawingml/main", "drawingml/2006/main"),
        ("drawingml/chart", "drawingml/2006/chart"),
        ("drawingml/chartDrawing", "drawingml/2006/chartDrawing"),
        ("drawingml/diagram", "drawingml/2006/diagram"),
        ("drawingml/picture", "drawingml/2006/picture"),
        ("drawingml/lockedCanvas", "drawingml/2006/lockedCanvas"),
        ("drawingml/compatibility", "drawingml/2006/compatibility"),
        ("drawingml/spreadsheetDrawing", "drawingml/2006/spreadsheetDrawing"),
        ("drawingml/wordprocessingDrawing", "drawingml/2006/wordprocessingDrawing"),
        ("officeDocument/relationships", "officeDocument/2006/relationships"),
        ("officeDocument/math", "officeDocument/2006/math"),
        ("officeDocument/bibliography", "officeDocument/2006/bibliography"),
        ("officeDocument/characteristics", "officeDocument/2006/characteristics"),
        ("officeDocument/customXml", "officeDocument/2006/customXml"),
        ("officeDocument/customProperties", "officeDocument/2006/custom-properties"),
        ("officeDocument/docPropsVTypes", "officeDocument/2006/docPropsVTypes"),
        ("officeDocument/extendedProperties", "officeDocument/2006/extended-properties"),
        ("officeDocument/sharedTypes", "officeDocument/2006/sharedTypes"),
        ("schemaLibrary/main", "schemaLibrary/2006/main"),
    )
}
"""Each Strict (ISO/IEC 29500-1) namespace and the Transitional one it stands
for. Excel and Word save "Strict Open XML" with these and LibreOffice opens it;
the rules are written against the Transitional names, so a part is read with
its Strict names renamed (:func:`transitional_markup`)."""
_STRICT_GRAPHIC_DATA_URIS: dict[str, str] = {
    **STRICT_NAMESPACES,
    f"{_STRICT}drawingml/table": f"{_TRANSITIONAL}drawingml/2006/table",
    f"{_STRICT}presentationml/ole": f"{_TRANSITIONAL}presentationml/2006/ole",
}
"""What an ``a:graphicData@uri`` names in Strict -- a chart, diagram, picture,
table or OLE object -- and the Transitional URI it stands for."""
_STRICT_RELATIONSHIP_TYPE = f"{_STRICT}officeDocument/relationships/"
_STRICT_RELATIONSHIP_KINDS = {
    "extendedProperties": "extended-properties",
    "customProperties": "custom-properties",
}
"""The relationship kinds Strict spells differently; every other kind keeps its name."""


def transitional_relationship_type(value: str) -> str:
    """A relationship type with a Strict type replaced by its Transitional one."""
    if not value.startswith(_STRICT_RELATIONSHIP_TYPE):
        return value
    kind = value[len(_STRICT_RELATIONSHIP_TYPE):]
    return relationship_uri(_STRICT_RELATIONSHIP_KINDS.get(kind, kind))


def mentions_strict(data: bytes) -> bool:
    """Whether a part's bytes name a Strict namespace or relationship type at all."""
    return any(
        marker in data
        for marker in (_STRICT.encode(), _STRICT.encode("utf-16-le"), _STRICT.encode("utf-16-be"))
    )


def transitional_markup(root: Any) -> None:
    """Rename one parsed part's Strict namespaces and relationship types to their Transitional ones.

    The names of elements and attributes are rewritten in place, and so is the
    ``Type`` of each relationship and the ``uri`` naming what a graphic frame
    holds, so every reader sees one vocabulary whichever conformance class wrote
    the file. It takes an ``xml.etree`` or an ``lxml`` tree alike.
    """
    relationship = qname(PACKAGE_RELATIONSHIPS_NS, "Relationship")
    graphic_data = qname(DRAWINGML_NS, "graphicData")
    for element in root.iter():
        tag = element.tag
        if not isinstance(tag, str):
            continue
        if tag.startswith("{"):
            namespace, _, local = tag[1:].partition("}")
            if namespace in STRICT_NAMESPACES:
                element.tag = qname(STRICT_NAMESPACES[namespace], local)
        for name in [name for name in element.attrib if name.startswith("{")]:
            namespace, _, local = name[1:].partition("}")
            if namespace in STRICT_NAMESPACES:
                value = element.attrib[name]
                del element.attrib[name]
                element.set(qname(STRICT_NAMESPACES[namespace], local), value)
        if element.tag == relationship and element.get("Type"):
            element.set("Type", transitional_relationship_type(element.get("Type")))
        elif element.tag == graphic_data and element.get("uri") in _STRICT_GRAPHIC_DATA_URIS:
            element.set("uri", _STRICT_GRAPHIC_DATA_URIS[element.get("uri")])


BUILTIN_FORMATS: dict[int, str] = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yyyy h:mm", 37: "#,##0_);(#,##0)", 38: "#,##0_);[Red](#,##0)",
    39: "#,##0.00_);(#,##0.00)", 40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
    27: 'yyyy"年"m"月"', 28: 'm"月"d"日"', 29: 'm"月"d"日"', 30: "m-d-yy",
    31: 'yyyy"年"m"月"d"日"', 32: 'h"时"mm"分"', 33: 'h"时"mm"分"ss"秒"',
    34: '上午/下午h"时"mm"分"', 35: '上午/下午h"时"mm"分"ss"秒"', 36: 'yyyy"年"m"月"',
    50: 'yyyy"年"m"月"', 51: 'm"月"d"日"', 52: 'yyyy"年"m"月"', 53: 'm"月"d"日"',
    54: 'm"月"d"日"', 55: '上午/下午h"时"mm"分"', 56: '上午/下午h"时"mm"分"ss"秒"',
    57: 'yyyy"年"m"月"', 58: 'm"月"d"日"',
}
"""The codes the built-in format ids stand for, as Excel (en-US) displays them.

Excel and LibreOffice draw ids 14 and 22 with the locale's short date, ``m/d/yyyy``, which is
also the code LibreOffice writes for them on save; the ECMA list's ``mm-dd-yy`` is not what
either shows. Ids 37-40 and 47 are the codes Excel uses, not the ECMA list's.

Ids 27-36 and 50-58 are built in only for the East Asian locales, and are read as zh-CN Excel
defines them: Chinese Excel writes its own date and time formats by these ids with no ``numFmt``
entry, and a workbook naming one is a workbook Chinese Excel saved. A ``numFmt`` entry for any id
still overrides the code listed here.
"""


def local_name(name: str) -> str:
    """Return the local XML tag or attribute name."""
    return name.rsplit("}", 1)[-1] if "}" in name else name


def qname(ns: str, local: str) -> str:
    """Return the expanded ``{namespace}local`` name ElementTree uses.

    Use this for the typed OOXML checks that compare ``element.tag`` or read
    ``element.attrib`` directly, where a foreign look-alike element must not
    match. For loose local-name lookups use :func:`tag_matcher` instead.
    """
    return f"{{{ns}}}{local}"


@overload
def ns_attr(
    element: ET.Element | None,
    ns: str,
    local: str,
    default: None = None,
) -> str | None: ...


@overload
def ns_attr(
    element: ET.Element | None,
    ns: str,
    local: str,
    default: _DefaultT,
) -> str | _DefaultT: ...


def ns_attr(
    element: ET.Element | None,
    ns: str,
    local: str,
    default: _DefaultT | None = None,
) -> str | _DefaultT | None:
    """Return an attribute value by exact namespace, or ``default`` when absent.

    Absence is reported as ``default``, which left at ``None`` lets callers
    tell a missing attribute apart from one explicitly set to the empty
    string.
    """
    if element is None:
        return default
    return element.attrib.get(qname(ns, local), default)


@overload
def unqualified_attr(
    element: ET.Element | None,
    name: str,
    default: None = None,
) -> str | None: ...


@overload
def unqualified_attr(
    element: ET.Element | None,
    name: str,
    default: str,
) -> str: ...


def unqualified_attr(
    element: ET.Element | None,
    name: str,
    default: str | None = None,
) -> str | None:
    """Return an attribute value that must carry no namespace at all."""
    if element is None:
        return default
    return element.attrib.get(name, default)


def descendants(element: ET.Element | None, local: str) -> list[ET.Element]:
    """Return descendant XML elements with the requested local name."""
    if element is None:
        return []
    return [e for e in element.iter() if local_name(e.tag) == local]


def tag_matcher(local: str, ns: str | None = None) -> Callable[[str], bool]:
    """Return a tag test for one local name.

    Without ``ns`` any namespace matches, which is what the loose local-name
    lookups want. With ``ns`` only that exact namespace matches, which is what
    the typed OOXML checks need to reject foreign look-alike elements.
    """
    if ns is None:
        return lambda tag: local_name(tag) == local
    qualified = f"{{{ns}}}{local}"
    return lambda tag: tag == qualified


def child_elements(
    element: ET.Element | None,
    local: str | None = None,
    ns: str | None = None,
) -> list[ET.Element]:
    """Return direct child XML elements with the requested local name."""
    if element is None:
        return []
    if local is None:
        return list(element)
    matches = tag_matcher(local, ns)
    return [e for e in element if matches(e.tag)]


def first_child(
    element: ET.Element | None,
    local: str,
    ns: str | None = None,
) -> ET.Element | None:
    """Return the first direct child XML element with the requested local name."""
    if element is None:
        return None
    matches = tag_matcher(local, ns)
    return next((child for child in element if matches(child.tag)), None)


def first_descendant(
    element: ET.Element | None,
    local: str,
) -> ET.Element | None:
    """Return the first descendant XML element with the requested local name."""
    found = descendants(element, local)
    return found[0] if found else None


def text_of_xml(element: ET.Element | None) -> str:
    """Return all text contained in an XML element."""
    if element is None:
        return ""
    return "".join(element.itertext())


_XSTRING_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def decode_xstring(text: str) -> str:
    """The text a SpreadsheetML ``ST_Xstring`` value shows.

    A character XML cannot hold, such as a carriage return, is written as its
    code point, ``_x000D_``, and a literal ``_x`` sequence behind ``_x005F_``,
    which escapes the underscore: LibreOffice stores a typed ``_x0041_`` as
    ``_x005F_x0041_``. Decoding left to right gives both back.
    """
    if "_x" not in text:
        return text
    return _XSTRING_ESCAPE.sub(lambda match: chr(int(match.group(1), 16)), text)


TYPOGRAPHIC_FORMS = str.maketrans(
    {
        **dict.fromkeys("‘’‚‛", "'"),
        **dict.fromkeys("“”„‟", '"'),
        "…": "...",
        **dict.fromkeys("‐‑–—", "-"),
        **{
            char: unicodedata.normalize("NFKC", char).replace("⁄", "/")
            for char in map(chr, (*range(0xBC, 0xBF), *range(0x2150, 0x2160), 0x2189))
            if unicodedata.name(char, "").startswith("VULGAR FRACTION")
        },
    }
)
"""The typographic characters text compares as the ones typed for them.

LibreOffice's AutoCorrect, on by default, turns typed ``'`` and ``"`` into
curly quotes, ``...`` into an ellipsis, `` - `` into an en dash and ``1/2``
into ``½``, and Word's own AutoFormat does the same; a non-breaking hyphen
(U+2011) is saved as ``w:noBreakHyphen`` and read back as ``-``. Text a task
states and text a solver typed differ in these only by how they were typed.
"""


DEFAULT_IGNORABLE_MARKS = re.compile(
    "[\u034f\u115f\u1160\u17b4\u17b5\u180b-\u180d\u180f\u2800\u3164\ufe00-\ufe0f\uffa0\ufff0-\ufff8"
    "\U000e0100-\U000e01ef]"
)
"""The default-ignorable code points that are not format characters (Cf): the combining
grapheme joiner, the Hangul fillers, the Khmer inherent vowels and the variation selectors;
and the blank Braille pattern, a letter drawn as an empty cell. Like a format character, each
draws nothing where it stands."""


def normalize_text(value: str | None) -> str:
    """Normalize text for comparisons by removing whitespace and invisible characters.

    A format character (Unicode category Cf: a zero-width space, a byte-order mark, a soft hyphen)
    or another default-ignorable code point (:data:`DEFAULT_IGNORABLE_MARKS`: a combining grapheme
    joiner, a variation selector) draws no glyph where it stands, so text holding one reads the
    same as text without it.
    Typographic quotes, dashes, ellipses and fractions read as the characters typed for them
    (:data:`TYPOGRAPHIC_FORMS`). The text is composed (NFC), so a letter stored as a base letter
    and a combining mark reads as the precomposed letter it draws the same as: ``e`` with a
    combining acute is ``é``. Compatibility forms are kept apart (not NFKC), since a full-width
    ``Ａ`` draws differently from ``A``.
    """
    text = re.sub(r"\s+", "", value or "")
    if text.isascii():
        return text
    visible = DEFAULT_IGNORABLE_MARKS.sub("", "".join(char for char in text if unicodedata.category(char) != "Cf"))
    return unicodedata.normalize("NFC", visible.translate(TYPOGRAPHIC_FORMS))


IMAGE_THUMBNAIL_SIDE = 16
"""The side, in cells, of the thumbnail an image digest carries (:func:`image_digest`)."""

IMAGE_ALIKE_TOLERANCE = (4.0, 80)
"""How far two thumbnails may differ for their images to look alike (:func:`images_alike`): the mean
and the largest difference of a colour channel of a cell, out of 255."""


@functools.lru_cache(maxsize=64)
def image_digest(data: bytes) -> str:
    """A digest of what an image draws: of its decoded pixels when Pillow reads it, else of its bytes.

    The bytes of an image change without what it draws changing -- bytes appended after its end, a
    PNG compressed otherwise, a BMP saved as a PNG -- so an object is not told from another by them.
    Two digests are equal when the pixels are; each also carries a thumbnail of the image on a white
    page, :data:`IMAGE_THUMBNAIL_SIDE` cells a side, for telling whether two images look alike
    (:func:`images_alike`). An image Pillow cannot decode -- its decoders raise more than ``OSError``
    on a damaged file or a metafile it only half reads -- is told by its bytes.
    """
    if PillowImage is not None:
        try:
            with PillowImage.open(io.BytesIO(data)) as image:
                pixels = image.convert("RGBA")
                page = PillowImage.new("RGBA", pixels.size, (255, 255, 255, 255))
                page.alpha_composite(pixels)
                side = IMAGE_THUMBNAIL_SIDE
                thumbnail = page.convert("RGB").resize((side, side), PillowImage.Resampling.BOX).tobytes()
                return f"pixels:{hashlib.sha1(pixels.tobytes()).hexdigest()}:{thumbnail.hex()}"
        except Exception:
            pass
    return "bytes:" + hashlib.sha1(data).hexdigest()


def images_alike(one: str | None, other: str | None) -> bool:
    """Whether two image digests (:func:`image_digest`) are of images that look alike.

    Equal digests are; so are two images whose thumbnails differ by no more than
    :data:`IMAGE_ALIKE_TOLERANCE`, since a few pixels changed -- one edited, a JPEG encoded again --
    leave what the image shows as it was.
    """
    if not one or not other:
        return False
    if one == other:
        return True
    first, second = one.split(":"), other.split(":")
    if len(first) != 3 or len(second) != 3 or first[0] != "pixels" or second[0] != "pixels":
        return False
    try:
        thumbnail, compared = bytes.fromhex(first[2]), bytes.fromhex(second[2])
    except ValueError:
        return False
    if len(thumbnail) != len(compared) or not thumbnail:
        return False
    differences = [abs(a - b) for a, b in zip(thumbnail, compared)]
    mean, largest = IMAGE_ALIKE_TOLERANCE
    return sum(differences) / len(differences) <= mean and max(differences) <= largest


def split_values(value: str) -> list[str]:
    """Split a pipe-delimited parameter value into items."""
    return [part for part in value.split("|") if part]


_FINITE_FLOAT_PATTERN = re.compile(
    r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?"
)


def finite_float_text(value: str | None) -> float | None:
    """Parse finite ASCII decimal text, or ``None`` when none is stated."""
    if value is None:
        return None
    text = value.strip(" \t\r\n")
    if _FINITE_FLOAT_PATTERN.fullmatch(text) is None:
        return None
    number = float(text)
    return number if math.isfinite(number) else None


class UnreadableDocument(Exception):
    """The submission states something its applications do not read as one thing.

    Raised from deep inside a rule when the document, not the task, holds what
    cannot be read the way Office and LibreOffice would both read it: a switch
    spelled so that the two may read it differently, a part in an encoding
    Office refuses. The rule then has no verdict to give, and
    :func:`.engine.evaluate_rule` fails it -- the assertion and its negation
    alike -- without reporting a scorer fault, since the scorer worked and the
    submission is what could not be read.
    """

    # The message as written, rather than the quoted key a ``KeyError`` prints.
    __str__ = BaseException.__str__


class UnreadableValue(UnreadableDocument, KeyError):
    """A stated value outside the spellings Office and LibreOffice read alike.

    A ``KeyError`` too, so a reader that already treats an unknown spelling as
    unstated -- catching the ``KeyError`` a table lookup raised -- keeps doing so.
    """


class UnreadablePart(UnreadableDocument, ET.ParseError):
    """A package part that does not parse, or that Office refuses to read.

    An ``ET.ParseError`` too, so a reader that already catches a part that does
    not parse keeps doing so.
    """


XSD_BOOLEAN_VALUES: dict[str, bool] = {
    "false": False,
    "0": False,
    "true": True,
    "1": True,
}
"""The four spellings of an ``xsd:boolean``; see :func:`xsd_boolean_value` for
how white space around them is read."""

WORD_ON_OFF_VALUES: dict[str, bool] = {
    **XSD_BOOLEAN_VALUES,
    "off": False,
    "on": True,
    "True": True,
    "On": True,
    "False": False,
    "Off": False,
}
"""The spellings of a WordprocessingML on/off value, including the capitalised
ones a script writing ``str(True)`` leaves, which LibreOffice reads as their
lower-case forms; :func:`word_on_off_value` says how every other one is read."""

_LIBREOFFICE_WORD_ON = frozenset({"true", "True", "1", "on", "On"})
"""The on/off spellings LibreOffice's Word import reads as on, compared exactly
as written; it reads every other value as off."""


def xsd_boolean_value(value: str) -> bool:
    """Read an ``xsd:boolean`` as Office and LibreOffice both read it.

    The schema collapses the white space around the value and spells it
    ``true``, ``false``, ``1`` or ``0``. LibreOffice compares ``true`` exactly
    as written, takes a number for its truth (white space and all), and reads
    any other text as off -- ``True`` among them, which no Office schema
    allows. So a value padded with white space reads on only as ``1``, and a
    spelling outside the four, which Office and LibreOffice may read
    differently, raises :class:`UnreadableValue` rather than being guessed at.
    """
    text = value.strip()
    if text in ("false", "0"):
        return False
    if text == "1" or value == "true":
        return True
    raise UnreadableValue(f"{value!r} is not an xsd:boolean Office and LibreOffice read alike")


def word_on_off_value(value: str) -> bool:
    """Read a WordprocessingML on/off value as Word and LibreOffice both read it.

    The schema's spellings are read with white space collapsed and case
    folded, so ``True`` -- what a script writing ``str(True)`` leaves -- is on,
    as LibreOffice also shows it. LibreOffice reads on only ``true``, ``True``,
    ``on``, ``On`` and ``1``, exactly as written, and every other value off; a
    value that folds to on but that LibreOffice reads off (``TRUE``,
    `` true ``), and a spelling that is no on/off value at all, raise
    :class:`UnreadableValue`.
    """
    folded = value.strip().casefold()
    if folded in ("false", "0", "off"):
        return False
    if folded in ("true", "1", "on") and value in _LIBREOFFICE_WORD_ON:
        return True
    raise UnreadableValue(f"{value!r} is not an on/off value Word and LibreOffice read alike")


_XML_DECLARED_ENCODING = re.compile(
    rb"""\A(?:\xef\xbb\xbf)?\s*<\?xml\s[^>]*?\bencoding\s*=\s*["']([^"']*)["']"""
)


def office_part_encoding(data: bytes) -> bool:
    """Whether a part's XML declaration names an encoding Office reads: UTF-8, UTF-16 or none.

    The package format (ECMA-376 Part 2, M1.17) allows a part no other
    encoding, and Office refuses a package holding one, while LibreOffice and
    the rules' parser may read it -- or, for a multi-byte encoding such as
    GBK, the parser raises. A part declaring another encoding is therefore
    malformed (:func:`.preservation.malformed_parts`) and read by no rule. A
    UTF-16 part's declaration is in UTF-16, which the pattern does not read;
    such a part is UTF-16 whatever it goes on to declare.
    """
    declared = _XML_DECLARED_ENCODING.match(data)
    return declared is None or declared.group(1).strip().lower() in (b"utf-8", b"utf-16")


XSD_INT_MIN = -(1 << 31)
XSD_INT_MAX = (1 << 31) - 1
XSD_UNSIGNED_INT_MAX = (1 << 32) - 1
XSD_UNSIGNED_LONG_MAX = (1 << 64) - 1
DML_COORDINATE_MIN = -27273042329600
DML_COORDINATE_MAX = 27273042316900

_INTEGER_PATTERN = re.compile(r"[+-]?[0-9]+")
_UNSIGNED_INTEGER_PATTERN = re.compile(r"\+?[0-9]+")
_UNIVERSAL_MEASURE_PATTERN = re.compile(
    r"(-?[0-9]+(?:\.[0-9]+)?)(mm|cm|in|pt|pc|pi)"
)
_PERCENTAGE_PATTERN = re.compile(r"-?[0-9]+(?:\.[0-9]+)?%")
# The arithmetic the formats are written in. A length, an angle and a
# proportion are each stored as a whole number of some fixed sub-unit, so
# every rule that reads one converts it the same way; stating each conversion
# once is what keeps two rules from disagreeing about what a stored value
# means.
EMU_PER_CENTIMETER = 360000.0
EMU_PER_INCH = 914400.0
EMU_PER_POINT = 12700.0
EMU_PER_PICA = 152400.0
EMU_PER_DEGREE = 60000.0
TWIPS_PER_CENTIMETER = 567.0
"""A twip is a twentieth of a point, so a centimetre is 566.93 of them; Word
writes and reads the rounded 567, which is what a page margin is compared as."""
TWIPS_PER_POINT = 20.0
TWIPS_PER_LINE = 240.0
HUNDREDTHS_PER_POINT = 100.0
THOUSANDTHS_PER_PERCENT = 1000.0
THOUSANDTHS_PER_MULTIPLE = 100000.0

_EMU_PER_MEASURE_UNIT = {
    "mm": Decimal(EMU_PER_CENTIMETER) / 10,
    "cm": Decimal(EMU_PER_CENTIMETER),
    "in": Decimal(EMU_PER_INCH),
    "pt": Decimal(EMU_PER_POINT),
    "pc": Decimal(EMU_PER_PICA),
    "pi": Decimal(EMU_PER_PICA),
}


def _bounded_integer_text(
    value: str | None,
    pattern: re.Pattern[str],
    low: int,
    high: int,
) -> int | None:
    """Parse collapsed integer text within inclusive bounds."""
    if value is None:
        return None
    text = value.strip()
    if pattern.fullmatch(text) is None:
        return None
    number = int(text, 10)
    return number if low <= number <= high else None


def xsd_int_value(value: str | None) -> int | None:
    """Parse one ``xsd:int``, or ``None`` when the value states no such integer.

    An absent value, a lexical form the schema does not allow, and one outside
    the signed 32-bit range all say the same thing to a rule: this integer is
    not stated. That is an answer about the submission rather than a scorer
    fault, so rules compare against ``None`` instead of raising.
    """
    return _bounded_integer_text(value, _INTEGER_PATTERN, XSD_INT_MIN, XSD_INT_MAX)


def xsd_unsigned_int_value(value: str | None) -> int | None:
    """Parse one ``xsd:unsignedInt``, or ``None`` when nothing states it.

    Negative values are outside the lexical space, so they read as unstated
    for the same reason a missing attribute does.
    """
    return _bounded_integer_text(
        value,
        _UNSIGNED_INTEGER_PATTERN,
        0,
        XSD_UNSIGNED_INT_MAX,
    )


def dml_coordinate_value(value: str | None) -> int | None:
    """Read a DrawingML ``ST_Coordinate`` value as EMUs."""
    coordinate = _bounded_integer_text(
        value,
        _INTEGER_PATTERN,
        DML_COORDINATE_MIN,
        DML_COORDINATE_MAX,
    )
    if coordinate is not None or value is None:
        return coordinate
    measure = _UNIVERSAL_MEASURE_PATTERN.fullmatch(value.strip())
    if measure is None:
        return None
    emus = Decimal(measure.group(1)) * _EMU_PER_MEASURE_UNIT[measure.group(2)]
    if emus != emus.to_integral_value():
        return None
    coordinate = int(emus)
    return coordinate if DML_COORDINATE_MIN <= coordinate <= DML_COORDINATE_MAX else None


def dml_positive_coordinate_value(value: str | None) -> int | None:
    """Read a DrawingML ``ST_PositiveCoordinate`` value as EMUs."""
    return _bounded_integer_text(
        value,
        _UNSIGNED_INTEGER_PATTERN,
        0,
        DML_COORDINATE_MAX,
    )


def presentation_slide_size_coordinate_value(value: str | None) -> int | None:
    """Read a PresentationML slide width or height in EMUs."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 914400, 51206400)


def dml_text_font_size_value(value: str | None) -> int | None:
    """Read DrawingML text size in hundredths of a point."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 100, 400000)


def dml_text_spacing_point_value(value: str | None) -> int | None:
    """Read a DrawingML ``ST_TextSpacingPoint`` in hundredths of a point.

    Unlike a font size, spacing may be nothing at all: ``0`` is the space a
    task removing the gap between paragraphs asks for.
    """
    return _bounded_integer_text(value, _INTEGER_PATTERN, 0, 158400)


def dml_text_column_count_value(value: str | None) -> int | None:
    """Read a DrawingML text-column count."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 1, 16)


def dml_text_indent_level_value(value: str | None) -> int | None:
    """Read a zero-based DrawingML text indentation level."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 0, 8)


def dml_text_margin_value(value: str | None) -> int | None:
    """Read a DrawingML text margin in EMUs."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 0, 51206400)


def dml_text_indent_value(value: str | None) -> int | None:
    """Read a DrawingML text indentation in EMUs."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, -51206400, 51206400)


def dml_line_width_value(value: str | None) -> int | None:
    """Read a DrawingML line width in EMUs."""
    return _bounded_integer_text(value, _INTEGER_PATTERN, 0, 20116800)


def dml_chart_marker_size_value(value: str | None) -> int | None:
    """Read a DrawingML chart marker size in points."""
    return _bounded_integer_text(value, _UNSIGNED_INTEGER_PATTERN, 2, 72)


def dml_chart_gap_amount_value(value: str | None) -> int | None:
    """Read a DrawingML chart gap amount as an integer percentage."""
    if value is None:
        return None
    text = value.strip()
    if text.endswith("%"):
        if re.fullmatch(r"[0-9]+%", text) is None:
            return None
        text = text[:-1]
    return _bounded_integer_text(text, _UNSIGNED_INTEGER_PATTERN, 0, 500)


def dml_chart_overlap_value(value: str | None) -> int | None:
    """Read a DrawingML chart overlap as an integer percentage."""
    if value is None:
        return None
    text = value.strip()
    if text.endswith("%"):
        if re.fullmatch(r"-?[0-9]+%", text) is None:
            return None
        text = text[:-1]
    return _bounded_integer_text(text, _INTEGER_PATTERN, -100, 100)


def _dml_percentage_value(
    value: str | None,
    low: int | None,
    high: int | None,
) -> Decimal | None:
    """Read transitional integer or strict percent lexical forms."""
    if value is None:
        return None
    text = value.strip()
    if text.endswith("%") and _PERCENTAGE_PATTERN.fullmatch(text) is None:
        return None
    if text.endswith("%"):
        percentage = Decimal(text[:-1]) * 1000
    else:
        integer = _bounded_integer_text(
            text,
            _INTEGER_PATTERN,
            XSD_INT_MIN,
            XSD_INT_MAX,
        )
        if integer is None:
            return None
        percentage = Decimal(integer)
    if low is not None and percentage < low:
        return None
    if high is not None and percentage > high:
        return None
    return percentage


def dml_percentage_value(value: str | None) -> Decimal | None:
    """Read a DrawingML percentage in thousandths of one percent."""
    return _dml_percentage_value(value, None, None)


def dml_positive_percentage_value(value: str | None) -> Decimal | None:
    """Read a nonnegative DrawingML percentage."""
    return _dml_percentage_value(value, 0, None)


def dml_positive_fixed_percentage_value(value: str | None) -> Decimal | None:
    """Read a DrawingML percentage from zero through one hundred."""
    return _dml_percentage_value(value, 0, 100000)


def presentation_time_value(value: str | None) -> int | None:
    """Read the numeric branch of PresentationML ``ST_TLTime``."""
    return xsd_unsigned_int_value(value)


def spreadsheet_outline_level_value(value: str | None) -> int | None:
    """Read a SpreadsheetML row or column outline level."""
    return _bounded_integer_text(value, _UNSIGNED_INTEGER_PATTERN, 0, 7)


def word_decimal_number_value(value: str | None) -> int | None:
    """Read a WordprocessingML decimal-number value."""
    if value is None:
        return None
    text = value.strip()
    return int(text, 10) if _INTEGER_PATTERN.fullmatch(text) is not None else None


def word_twips_measure_value(value: str | None) -> Decimal | None:
    """Read a nonnegative WordprocessingML twips measure."""
    if value is None:
        return None
    text = value.strip()
    if _UNSIGNED_INTEGER_PATTERN.fullmatch(text) is not None:
        number = int(text, 10)
        return Decimal(number) if number <= XSD_UNSIGNED_LONG_MAX else None
    measure = _UNIVERSAL_MEASURE_PATTERN.fullmatch(text)
    if measure is None:
        return None
    twips = (
        Decimal(measure.group(1))
        * _EMU_PER_MEASURE_UNIT[measure.group(2)]
        / Decimal(635)
    )
    return twips if twips >= 0 else None


def word_signed_twips_measure_value(value: str | None) -> Decimal | None:
    """Read a WordprocessingML signed twips measure: whole twips, or a universal measure such as ``-1.5pt``."""
    if value is None:
        return None
    text = value.strip()
    if _INTEGER_PATTERN.fullmatch(text) is not None:
        return Decimal(int(text, 10))
    measure = _UNIVERSAL_MEASURE_PATTERN.fullmatch(text)
    if measure is None:
        return None
    return Decimal(measure.group(1)) * _EMU_PER_MEASURE_UNIT[measure.group(2)] / Decimal(635)


def word_half_points_measure_value(value: str | None) -> Decimal | None:
    """Read a WordprocessingML ``ST_HpsMeasure``: whole half-points, or a positive universal measure."""
    if value is None:
        return None
    text = value.strip()
    if _UNSIGNED_INTEGER_PATTERN.fullmatch(text) is not None:
        return Decimal(int(text, 10))
    if _UNIVERSAL_MEASURE_PATTERN.fullmatch(text) is None:
        return None
    twips = word_twips_measure_value(text)
    return None if twips is None or twips <= 0 else twips / 10


def word_text_scale_value(value: str | None) -> int | None:
    """Read WordprocessingML text scale as a whole percentage."""
    if value is None:
        return None
    text = value.strip()
    if text.endswith("%"):
        if re.fullmatch(r"[0-9]+%", text) is None:
            return None
        text = text[:-1]
    return _bounded_integer_text(text, _UNSIGNED_INTEGER_PATTERN, 0, 600)


def quantize_decimal(
    number: Decimal,
    places: int,
) -> Decimal:
    """Round a Decimal to fixed places, with midpoint ties away from zero."""
    quantum = Decimal(1).scaleb(-places)
    return number.quantize(quantum, rounding=ROUND_HALF_UP)


def numbers_close(actual: float, expected: float, tolerance: float) -> bool:
    """Whether two numbers agree within an absolute tolerance."""
    return abs(actual - expected) <= tolerance


def compare_number(
    actual: float,
    expected: float,
    compare_kind: Compare | str,
    tolerance: float,
) -> bool:
    """Compare numeric values using the requested comparison mode.

    ``tolerance`` is how far apart two values may be and still be one value,
    and a bound admits it the way equality does. A length is stored in a unit
    of its own and read back converted, so one set to exactly the bound reads
    back a hair either side of it: a 2.5 cm margin is 1417 twips, 2.4991 cm,
    and is at least 2.5 cm; a value within the tolerance of the bound equals
    it, so it is not more or less than it either.
    """
    kind = Compare(str(compare_kind))
    if kind == Compare.EQUALS:
        return numbers_close(actual, expected, tolerance)
    if kind == Compare.GREATER_THAN:
        return actual > expected + tolerance
    if kind == Compare.GREATER_OR_EQUAL:
        return actual >= expected - tolerance
    if kind == Compare.LESS_THAN:
        return actual < expected - tolerance
    if kind == Compare.LESS_OR_EQUAL:
        return actual <= expected + tolerance
    if kind == Compare.NOT_EQUALS:
        return not numbers_close(actual, expected, tolerance)
    raise ValueError(f"unsupported numeric comparison: {compare_kind}")


def resolve_target(part_path: str, target: str) -> str:
    """Resolve a relationship target path relative to its owning OOXML part."""
    if not target:
        return ""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part_path), target))


def _word_block_items(element: ET.Element) -> list[ET.Element]:
    """The paragraphs and tables one body child stands for, content controls opened."""
    local = local_name(element.tag)
    if local in ("p", "tbl"):
        return [element]
    if local != "sdt":
        return []
    content = first_child(element, "sdtContent")
    return [
        block
        for child in child_elements(content)
        for block in _word_block_items(child)
    ]


EXCEL_MAX_COLUMN = 16384
EXCEL_MAX_ROW = 1048576

_FORMULA_OPAQUE_SPANS = re.compile(r"\"(?:[^\"]|\"\")*\"?|'(?:[^']|'')*'?|\[[^\]]*\]?")
"""The parts of a formula that are never references: string literals, quoted
sheet names and the bracketed parts of structured and external references."""

_FORMULA_REFERENCE = re.compile(
    r"(?<![A-Za-z0-9_.$\\])"
    r"(?:"
    r"\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r"|\$?[0-9]{1,7}:\$?[0-9]{1,7}"
    r")"
    r"(?![A-Za-z0-9_.(!\[])"
)
"""The body of one A1 cell, range, whole-column or whole-row reference.

A sheet prefix is left in front of the body untouched. The trailing guard
rejects ``LOG10(`` and the ``Q1`` of a sheet named ``Q1!``; the leading one
rejects the ``A1`` inside a name like ``Tax_A1``."""

_REFERENCE_PART = re.compile(r"(?:(\$?)([A-Za-z]{1,3}))?(\$?)([0-9]{0,7})")
"""One end of a reference: an optionally anchored column, then an optionally anchored row.

The ``$`` before a whole-row reference's number (``$1:$1``) anchors the row, as
there is no column for it to anchor."""


def _column_number(letters: str) -> int:
    """The one-based index of a column spelled in letters."""
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def _column_letters(number: int) -> str:
    """The letters of a one-based column index."""
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def _cell_coordinates(address: str) -> tuple[int, int] | None:
    """The one-based column and row of an A1 cell address, or None."""
    match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})", address.strip())
    if match is None:
        return None
    column, row = _column_number(match.group(1)), int(match.group(2))
    if not (1 <= column <= EXCEL_MAX_COLUMN and 1 <= row <= EXCEL_MAX_ROW):
        return None
    return column, row


def _shift_reference_part(part: str, columns: int, rows: int) -> str | None:
    """One end of a reference moved by an offset, or None when it leaves the sheet."""
    match = _REFERENCE_PART.fullmatch(part)
    if match is None:
        return part
    column_lock, letters, row_lock, digits = match.groups("")
    shifted = ""
    if letters:
        column = _column_number(letters) + (0 if column_lock else columns)
        if not 1 <= column <= EXCEL_MAX_COLUMN:
            return None
        shifted += column_lock + _column_letters(column)
    if digits:
        row = int(digits) + (0 if row_lock else rows)
        if not 1 <= row <= EXCEL_MAX_ROW:
            return None
        shifted += row_lock + str(row)
    return shifted


def excel_shift_formula_references(text: str, columns: int, rows: int) -> str:
    """One formula as it reads after being filled ``columns`` right and ``rows`` down.

    This is how a shared formula reads in each cell it covers: the master's
    text with every unanchored column and row moved by the cell's offset from
    the master and every ``$``-anchored part held. String literals, quoted
    sheet names and structured-reference brackets are left exactly as written.
    A reference moved off the sheet reads ``#REF!``, as Excel shows it.
    """
    code = _FORMULA_OPAQUE_SPANS.sub(lambda match: " " * len(match.group(0)), text)
    out: list[str] = []
    at = 0
    for match in _FORMULA_REFERENCE.finditer(code):
        ends = [
            _shift_reference_part(part, columns, rows)
            for part in text[match.start() : match.end()].split(":")
        ]
        out.append(text[at : match.start()])
        out.append("#REF!" if None in ends else ":".join(ends))
        at = match.end()
    out.append(text[at:])
    return "".join(out)


RELATED_PARTS: dict[str, tuple[str, str]] = {
    "xl/sharedstrings.xml": ("xl/workbook.xml", "sharedStrings"),
    "xl/styles.xml": ("xl/workbook.xml", "styles"),
    "word/styles.xml": ("word/document.xml", "styles"),
    "word/settings.xml": ("word/document.xml", "settings"),
    "word/numbering.xml": ("word/document.xml", "numbering"),
    "word/footnotes.xml": ("word/document.xml", "footnotes"),
    "word/endnotes.xml": ("word/document.xml", "endnotes"),
    "word/comments.xml": ("word/document.xml", "comments"),
    "ppt/presprops.xml": ("ppt/presentation.xml", "presProps"),
    "ppt/commentauthors.xml": ("ppt/presentation.xml", "commentAuthors"),
}
"""The parts rules read by their usual name, with the main part and relationship
kind Office and LibreOffice find them through instead.

An application opens ``xl/styles.xml`` because the workbook's ``styles``
relationship names it, not because of its name. A package whose relationship
names another part is drawn from that part, so reading the usual name would judge
text, formats or settings nobody sees; :meth:`OpenXmlPackage.canonical_name`
follows the relationship instead.
"""

READ_BY_USUAL_NAME = frozenset({"xl/sharedstrings.xml", "ppt/commentauthors.xml"})
"""The :data:`RELATED_PARTS` LibreOffice still reads by their usual name when the
main part relates none: the shared strings, and the comment authors it always
looks up by that name. It ignores every other unrelated one -- the cells keep the
default format, the paragraphs no style or list, the document and slide show the
default settings, the notes and comments are not there -- so such a part is absent.
"""


# ---------------------------------------------------------------------------
# Markup compatibility
#
# Office writes content a reader of an earlier edition could not draw twice,
# inside ``mc:AlternateContent``: once in an ``mc:Choice`` that requires the
# namespaces it uses, and once, in plainer markup, in ``mc:Fallback``. A
# consumer takes the first choice every one of whose namespaces it implements
# and passes over the rest (ECMA-376 Part 3), so of the copies only one is in
# the document. ``Requires`` names the namespaces by prefix, which the parsed
# tree no longer knows, so each part's choices are given, as it is parsed, the
# namespaces their prefixes are bound to there (:data:`MCE_REQUIRED_NAMESPACES`).
# ---------------------------------------------------------------------------

SCORER_NS = "urn:office-rl-score"
"""A namespace no document uses, for what the scorer notes on a parsed element."""

MCE_REQUIRED_NAMESPACES = f"{{{SCORER_NS}}}required"
"""The attribute :meth:`OpenXmlPackage.xml` gives each ``mc:Choice``: the namespace each prefix of its
``Requires`` is bound to where it stands, in order and space-separated, ``?`` for a prefix bound to none."""

_STANDARD_NAMESPACE = re.compile(
    r"http://schemas\.openxmlformats\.org/"
    r"(?:wordprocessingml|drawingml|presentationml|spreadsheetml|officeDocument|markup-compatibility|schemaLibrary)"
    r"/2006/[A-Za-z/-]+"
    r"|http://purl\.oclc\.org/ooxml/"
    r"(?:wordprocessingml|drawingml|presentationml|spreadsheetml|officeDocument|schemaLibrary)/[A-Za-z/-]+"
    r"|urn:schemas-microsoft-com:(?:vml|office:office|office:word|office:excel|office:powerpoint)"
)
"""The namespaces of the standard itself, transitional and strict, and of VML."""

OFFICE_EXTENSION_NAMESPACES = frozenset({
    "http://schemas.microsoft.com/office/drawing/2007/8/2/chart",
    "http://schemas.microsoft.com/office/drawing/2008/diagram",
    "http://schemas.microsoft.com/office/drawing/2010/main",
    "http://schemas.microsoft.com/office/drawing/2010/diagram",
    "http://schemas.microsoft.com/office/drawing/2010/slicer",
    "http://schemas.microsoft.com/office/drawing/2012/main",
    "http://schemas.microsoft.com/office/drawing/2012/chart",
    "http://schemas.microsoft.com/office/drawing/2012/chartStyle",
    "http://schemas.microsoft.com/office/drawing/2012/timeslicer",
    "http://schemas.microsoft.com/office/drawing/2014/main",
    "http://schemas.microsoft.com/office/drawing/2014/chart",
    "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
    "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
    "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex",
    "http://schemas.microsoft.com/office/drawing/2015/06/chart",
    "http://schemas.microsoft.com/office/drawing/2016/ink",
    "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "http://schemas.microsoft.com/office/drawing/2016/11/diagram",
    "http://schemas.microsoft.com/office/drawing/2016/12/diagram",
    "http://schemas.microsoft.com/office/drawing/2017/model3d",
    "http://schemas.microsoft.com/office/drawing/2017/decorative",
    "http://schemas.microsoft.com/office/drawing/2017/03/chart",
    "http://schemas.microsoft.com/office/drawing/2018/animation",
    "http://schemas.microsoft.com/office/drawing/2018/animation/model3d",
    "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor",
    "http://schemas.microsoft.com/office/word/2006/wordml",
    "http://schemas.microsoft.com/office/word/2010/wordml",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "http://schemas.microsoft.com/office/word/2012/wordml",
    "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "http://schemas.microsoft.com/office/word/2018/wordml",
    "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
    "http://schemas.microsoft.com/office/word/2023/wordml/word16du",
    "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock",
    "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "http://schemas.microsoft.com/office/powerpoint/2013/main/command",
    "http://schemas.microsoft.com/office/powerpoint/2014/inkAction",
    "http://schemas.microsoft.com/office/powerpoint/2015/main",
    "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "http://schemas.microsoft.com/office/powerpoint/2015/10/main",
    "http://schemas.microsoft.com/office/powerpoint/2017/10/main",
    "http://schemas.microsoft.com/office/powerpoint/2017/3/main",
    "http://schemas.microsoft.com/office/powerpoint/2018/4/main",
    "http://schemas.microsoft.com/office/powerpoint/2018/8/main",
    "http://schemas.microsoft.com/office/powerpoint/2019/9/main",
    "http://schemas.microsoft.com/office/powerpoint/2020/02/main",
    "http://schemas.microsoft.com/office/powerpoint/2021/06/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
    "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac",
    "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision5",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
    "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
    "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2",
    "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures",
    "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
    "http://schemas.microsoft.com/office/thememl/2012/main",
})
"""The namespaces of Office's own extensions, each one Office implements: the ``a14``/``p14``/``w14``
of 2010 onwards, Word's shapes, groups, canvases and ink, Excel's 2009 to 2018 additions, chartex.

A namespace not listed -- one under ``schemas.microsoft.com/office/`` with a made-up year or name, a
``urn`` of one's own -- is one no Office application implements, so a choice requiring it is passed
over for its fallback."""

LIBREOFFICE_CHOICE_NAMESPACES = frozenset({
    "http://schemas.microsoft.com/office/drawing/2010/main",
    "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac",
    "urn:schemas-microsoft-com:vml",
})
"""The namespaces a choice may require for LibreOffice to take it in a presentation or a workbook:
``a14``, ``p14``, ``p15``, ``x12ac`` and VML. It passes over every other choice for its fallback."""

LIBREOFFICE_WRITER_CHOICE_PREFIXES = frozenset({"wps", "wpg", "w14"})
"""The ``Requires`` LibreOffice takes a choice for in a Word document: it reads the prefix by its name,
whatever namespace it is bound to, and passes over every other choice for its fallback."""


CONVENTIONAL_NAMESPACE_PREFIXES = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "w10": "urn:schemas-microsoft-com:office:word",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "a15": "http://schemas.microsoft.com/office/drawing/2012/main",
    "a16": "http://schemas.microsoft.com/office/drawing/2014/main",
    "aink": "http://schemas.microsoft.com/office/drawing/2016/ink",
    "am3d": "http://schemas.microsoft.com/office/drawing/2017/model3d",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "c14": "http://schemas.microsoft.com/office/drawing/2007/8/2/chart",
    "c15": "http://schemas.microsoft.com/office/drawing/2012/chart",
    "c16": "http://schemas.microsoft.com/office/drawing/2014/chart",
    "c16r2": "http://schemas.microsoft.com/office/drawing/2015/06/chart",
    "c16r3": "http://schemas.microsoft.com/office/drawing/2017/03/chart",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "cx1": "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
    "cx2": "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
    "cx3": "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
    "cx4": "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
    "cx5": "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
    "cx6": "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
    "cx7": "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
    "cx8": "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex",
    "dgm14": "http://schemas.microsoft.com/office/drawing/2010/diagram",
    "dsp": "http://schemas.microsoft.com/office/drawing/2008/diagram",
    "sle15": "http://schemas.microsoft.com/office/drawing/2010/slicer",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16": "http://schemas.microsoft.com/office/word/2018/wordml",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16du": "http://schemas.microsoft.com/office/word/2023/wordml/word16du",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16sdtdh": "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
    "w16sdtfl": "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "x15": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "x15ac": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
    "x12ac": "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "xr2": "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "xr3": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
    "x16r2": "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main",
    "thm15": "http://schemas.microsoft.com/office/thememl/2012/main",
}
"""The namespace each prefix Office writes is bound to by convention.

A ``Requires`` naming a prefix its part never declares -- markup written by a tool that renamed the
declarations, or a fragment written without them -- is read as naming the namespace Office binds that
prefix to; a prefix declared in the part is read as it is declared there, so ``p14`` bound to a
namespace of one's own names that one."""


def mce_required_namespaces(choice: ET.Element) -> list[str]:
    """The namespace each prefix an ``mc:Choice`` requires is bound to (:data:`MCE_REQUIRED_NAMESPACES`).

    A choice parsed by lxml knows its bindings itself. A prefix the part does not bind -- or every
    prefix, for a choice parsed otherwise than by :meth:`OpenXmlPackage.xml` -- is read by convention
    (:data:`CONVENTIONAL_NAMESPACE_PREFIXES`), and is ``?`` when it has none."""
    prefixes = unqualified_attr(choice, "Requires", "").split()
    noted = choice.get(MCE_REQUIRED_NAMESPACES)
    in_scope = getattr(choice, "nsmap", None)
    if noted is not None:
        bound = noted.split()
    elif in_scope is not None:
        bound = [in_scope.get(prefix) or "?" for prefix in prefixes]
    else:
        bound = ["?"] * len(prefixes)
    return [
        CONVENTIONAL_NAMESPACE_PREFIXES.get(prefix, "?") if uri == "?" else uri
        for prefix, uri in zip(prefixes, bound, strict=True)
    ]


def _office_takes(choice: ET.Element) -> bool:
    """Whether Office implements every namespace an ``mc:Choice`` requires."""
    required = mce_required_namespaces(choice)
    return bool(required) and all(
        uri in OFFICE_EXTENSION_NAMESPACES or _STANDARD_NAMESPACE.fullmatch(uri) is not None for uri in required
    )


def _libreoffice_takes(choice: ET.Element, application: str) -> bool:
    """Whether LibreOffice takes an ``mc:Choice`` (:data:`LIBREOFFICE_CHOICE_NAMESPACES`,
    :data:`LIBREOFFICE_WRITER_CHOICE_PREFIXES`)."""
    if application == "word":
        return unqualified_attr(choice, "Requires", "").strip() in LIBREOFFICE_WRITER_CHOICE_PREFIXES
    required = mce_required_namespaces(choice)
    return len(required) == 1 and required[0] in LIBREOFFICE_CHOICE_NAMESPACES


def mce_taken_branch(alternate: ET.Element, application: str) -> ET.Element | None:
    """The branch of an ``mc:AlternateContent`` the document shows: the first ``mc:Choice`` Office
    implements every namespace of, else the ``mc:Fallback`` -- None when there is neither.

    ``application`` is ``"word"``, ``"powerpoint"`` or ``"excel"``. Office is the application
    followed where LibreOffice passes over a choice Office takes, an extension it has not
    implemented, since the fallback Office writes beside it shows the same thing in plainer markup.
    LibreOffice taking a choice Office passes over -- in a Word document it reads ``wps``, ``wpg``
    and ``w14`` by name, so one bound to a namespace of one's own still counts -- leaves the two
    applications showing different content, and the document is then unreadable
    (:class:`UnreadableDocument`).
    """
    choice_tag = qname(MARKUP_COMPATIBILITY_NS, "Choice")
    fallback_tag = qname(MARKUP_COMPATIBILITY_NS, "Fallback")
    office = libreoffice = None
    office_found = libreoffice_found = False
    for branch in alternate:
        if branch.tag == choice_tag:
            if not office_found and _office_takes(branch):
                office, office_found = branch, True
            if not libreoffice_found and _libreoffice_takes(branch, application):
                libreoffice, libreoffice_found = branch, True
        elif branch.tag == fallback_tag:
            if not office_found:
                office, office_found = branch, True
            if not libreoffice_found:
                libreoffice, libreoffice_found = branch, True
    if libreoffice is not office and libreoffice is not None and libreoffice.tag == choice_tag:
        raise UnreadableDocument(
            "LibreOffice takes an mc:Choice whose namespaces Office does not implement, so the two show different content"
        )
    return office


def mce_shown_iter(element: ET.Element | None, application: str) -> Iterator[ET.Element]:
    """``element`` and every element below it, in document order, leaving out the ``mc:AlternateContent``
    branches the document does not show (:func:`mce_taken_branch`)."""
    if element is None:
        return
    yield element
    for child in element:
        if child.tag == qname(MARKUP_COMPATIBILITY_NS, "AlternateContent"):
            branch = mce_taken_branch(child, application)
            for item in () if branch is None else branch:
                yield from mce_shown_iter(item, application)
        else:
            yield from mce_shown_iter(child, application)


def _note_required_namespaces(data: bytes) -> ET.Element:
    """Parse a part that holds ``mc:AlternateContent``, noting on each ``mc:Choice`` the namespaces its
    ``Requires`` names where it stands (:data:`MCE_REQUIRED_NAMESPACES`)."""
    choice_tag = qname(MARKUP_COMPATIBILITY_NS, "Choice")
    scopes: list[dict[str, str]] = [{}]
    declared: list[tuple[str, str]] = []
    parser = ET.iterparse(io.BytesIO(data), events=("start-ns", "start", "end"))
    for event, item in parser:
        if event == "start-ns":
            declared.append(item)
        elif event == "start":
            scope = dict(scopes[-1])
            scope.update(declared)
            declared = []
            scopes.append(scope)
            if item.tag == choice_tag:
                item.set(
                    MCE_REQUIRED_NAMESPACES,
                    " ".join(scope.get(prefix, "?") for prefix in unqualified_attr(item, "Requires", "").split()),
                )
        else:
            scopes.pop()
    return parser.root


def _mentions_alternate_content(data: bytes) -> bool:
    """Whether a part's bytes hold ``AlternateContent`` at all, in any of the encodings a part may use."""
    return any(marker in data for marker in (b"AlternateContent", "AlternateContent".encode("utf-16-le"), "AlternateContent".encode("utf-16-be")))


class OpenXmlPackage:
    def __init__(self: Self, filename: str | os.PathLike[str] | bytes) -> None:
        """Open a package from a file, or from its bytes when it is not on disk.

        A package opened from bytes -- the seed a submission is compared with -- has no
        ``filename``, so nothing that looks for files beside it finds any.
        """
        if isinstance(filename, bytes):
            self.filename = ""
            self.zip = zipfile.ZipFile(io.BytesIO(filename))
        else:
            self.filename = os.path.abspath(filename)
            self.zip = zipfile.ZipFile(self.filename)
        self.names: set[str] = set(self.zip.namelist())
        self._lower_names: dict[str, str] = {
            name.lower(): name for name in self.names
        }
        self._xml_cache: dict[str, ET.Element] = {}
        self._rels_cache: dict[str, dict[str, Relationship]] = {}
        self._shared_strings: list[str] | None = None
        self._sheet_paths: dict[str, str] | None = None
        self._number_format_codes: dict[int, str] | None = None
        self._cell_index: dict[str, dict[str, ET.Element]] = {}
        self._shared_formula_masters: dict[tuple[str | None, str], tuple[str, str]] = {}
        self._smartart_readings_differ: bool | None = None

    def close(self: Self) -> None:
        """Close the open Office package resources."""
        self.zip.close()

    def __enter__(self: Self) -> OpenXmlPackage:
        """Return this package for context-manager use."""
        return self

    def __exit__(self: Self, *_args: object) -> None:
        """Close the package when leaving a context manager."""
        self.close()

    def canonical_name(self: Self, path: str) -> str | None:
        """Return the case-correct package member name for a path.

        A part listed in :data:`RELATED_PARTS` is the one its main part relates,
        whatever it is called. When the main part relates none, only the parts in
        :data:`READ_BY_USUAL_NAME` are found by their usual name; any other is absent.
        """
        related = RELATED_PARTS.get(path.lower())
        if related is not None:
            owner, kind = related
            wanted = relationship_uri(kind)
            targets = [
                rel["path"]
                for rel in self.rels(owner).values()
                if rel["type"] == wanted and rel["mode"].lower() != "external"
            ]
            if targets:
                return self._member_name(targets[0])
            if path.lower() not in READ_BY_USUAL_NAME:
                return None
        return self._member_name(path)

    def _member_name(self: Self, path: str) -> str | None:
        """The case-correct name of a package member, or None when there is none."""
        if path in self.names:
            return path
        return self._lower_names.get(path.lower())

    def has(self: Self, path: str) -> bool:
        """Return whether the package contains a member path."""
        return self.canonical_name(path) is not None

    def read_bytes(self: Self, path: str) -> bytes:
        """Read raw bytes for a package member, or empty bytes if missing."""
        name = self.canonical_name(path)
        if name is None:
            return b""
        return self.zip.read(name)

    def read_text(self: Self, path: str) -> str:
        """Read a UTF-8 or UTF-16 XML package member without replacement."""
        data = self.read_bytes(path)
        if data.startswith((b"\xff\xfe", b"\xfe\xff")):
            return data.decode("utf-16")
        if data.startswith(b"<\x00?\x00"):
            return data.decode("utf-16-le")
        if data.startswith(b"\x00<\x00?"):
            return data.decode("utf-16-be")
        return data.decode("utf-8-sig")

    def xml(self: Self, path: str) -> ET.Element | None:
        """Parse and cache a package XML part.

        A part that does not parse, or that declares an encoding Office refuses
        (:func:`office_part_encoding`), raises :class:`UnreadablePart`: the rule
        reading it has no verdict, and the package is failed as malformed.
        """
        name = self.canonical_name(path)
        if name is None:
            return None
        if name not in self._xml_cache:
            data = self.zip.read(name)
            if not office_part_encoding(data):
                raise UnreadablePart(f"{name} declares an encoding Office does not read")
            try:
                root = _note_required_namespaces(data) if _mentions_alternate_content(data) else ET.fromstring(data)
            except (ET.ParseError, ValueError) as exc:
                # ValueError is pyexpat refusing a multi-byte encoding it cannot decode.
                raise UnreadablePart(f"{name} is not well-formed XML: {exc}") from exc
            if mentions_strict(data):
                transitional_markup(root)
            if root.tag.startswith(f"{{{WORDPROCESSINGML_NS}}}"):
                _join_adjacent_word_tables(root)
            elif root.tag == qname(SPREADSHEETML_NS, "worksheet"):
                _implicit_cell_references(root)
                if _ISO_DATE_CELL.search(data):
                    _serial_date_cells(root, self._excel_date1904())
            self._xml_cache[name] = root
        return self._xml_cache[name]

    def _excel_date1904(self: Self) -> bool:
        """Whether the workbook counts its dates from 1904 rather than 1900."""
        properties = first_child(self.xml("xl/workbook.xml"), "workbookPr", ns=SPREADSHEETML_NS)
        stated = unqualified_attr(properties, "date1904", None)
        return stated is not None and xsd_boolean_value(stated)

    def rels(self: Self, part_path: str) -> dict[str, Relationship]:
        """Return relationships for an OOXML part keyed by relationship ID."""
        key = self.canonical_name(part_path)
        if key is None:
            return {}
        if key in self._rels_cache:
            return self._rels_cache[key]
        rel_path = posixpath.join(
            posixpath.dirname(key),
            "_rels",
            posixpath.basename(key) + ".rels",
        )
        result: dict[str, Relationship] = {}
        root = self.xml(rel_path)
        if root is not None and root.tag == qname(PACKAGE_RELATIONSHIPS_NS, "Relationships"):
            for rel in root:
                # Office and LibreOffice read only the package-relationships namespace.
                if rel.tag != qname(PACKAGE_RELATIONSHIPS_NS, "Relationship"):
                    continue
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if not rid or not target:
                    continue
                result[rid] = {
                    "target": target,
                    "type": rel.attrib.get("Type", ""),
                    "mode": rel.attrib.get("TargetMode", ""),
                    "path": resolve_target(key, target),
                }
        self._rels_cache[key] = result
        return result

    def related_part_paths(self: Self, part_path: str, part_kind: str) -> list[str]:
        """The package parts one part relates to by one relationship kind.

        This is how an application finds a part: through its owner's
        relationships, not by where it sits in the package. An orphan part
        that nothing relates to is never listed, and neither is an external
        target or a relationship whose target is missing.
        """
        wanted = relationship_uri(part_kind)
        return [
            rel["path"]
            for rel in self.rels(part_path).values()
            if rel["type"] == wanted
            and rel["mode"].lower() != "external"
            and self.has(rel["path"])
        ]

    def xml_parts(self: Self, prefix: str | None = None) -> list[str]:
        """Return package XML part paths, optionally filtered by prefix."""
        names = sorted(n for n in self.names if n.endswith(".xml"))
        if prefix:
            names = [n for n in names if n.startswith(prefix)]
        return names

    # Word helpers
    def word_document(self: Self) -> ET.Element | None:
        """Return the parsed main Word document XML root."""
        return self.xml("word/document.xml")

    def word_tables(self: Self) -> list[ET.Element]:
        """Return top-level Word table elements from the document body.

        A table wrapped in a block-level content control is still a table of
        the body as Word shows it, so ``w:sdt`` is looked through rather than
        skipped; skipping it would hide the table from every table rule and
        shift the index of every table after it. Tables nested inside a table's
        cells are not top-level and are not listed. Two tables with nothing
        between them are one table (:func:`_join_adjacent_word_tables`).
        """
        body = first_child(self.word_document(), "body")
        return [
            block
            for child in child_elements(body)
            for block in _word_block_items(child)
            if local_name(block.tag) == "tbl"
        ]

    def word_headers_footers(self: Self) -> list[str]:
        """Return the header and footer parts the main document relates to.

        Word finds a header or footer through the document's relationships, so
        a part only named like one is never shown and is not listed, and a
        related part is listed whatever its name.
        """
        parts = {
            name
            for kind in ("header", "footer")
            for path in self.related_part_paths("word/document.xml", kind)
            if (name := self.canonical_name(path)) is not None
        }
        return sorted(parts)

    def word_style_name_for_id(self: Self, style_id: str) -> str:
        """Return the display name for a Word style ID."""
        root = self.xml("word/styles.xml")
        if root is None:
            return ""
        for style in descendants(root, "style"):
            if ns_attr(style, WORDPROCESSINGML_NS, "styleId", "") == style_id:
                name = first_child(style, "name")
                return ns_attr(name, WORDPROCESSINGML_NS, "val", "")
        return ""

    # Excel helpers
    def _excel_string_item_text(self: Self, item: ET.Element | None) -> str:
        """Return the text a shared-string ``si`` or inline ``is`` shows.

        The value is the item's own ``t`` or the ``t`` of each rich-text run
        in turn, with its escaped characters decoded (:func:`decode_xstring`).
        The phonetic guide (``rPh``) Excel may draw above East Asian text also
        holds a ``t``, but it is not part of the value.
        """
        pieces: list[str] = []
        for child in child_elements(item):
            name = local_name(child.tag)
            if name == "t":
                pieces.append(child.text or "")
            elif name == "r":
                pieces.append(text_of_xml(first_child(child, "t")))
        return decode_xstring("".join(pieces))

    def excel_shared_strings(self: Self) -> list[str]:
        """Return the workbook shared-string table values (:meth:`_excel_string_item_text`)."""
        if self._shared_strings is not None:
            return self._shared_strings
        root = self.xml("xl/sharedStrings.xml")
        values: list[str] = []
        if root is not None:
            for si in descendants(root, "si"):
                values.append(self._excel_string_item_text(si))
        self._shared_strings = values
        return values

    def excel_sheet_paths(self: Self) -> dict[str, str]:
        """Return workbook sheet names mapped to worksheet part paths."""
        if self._sheet_paths is not None:
            return self._sheet_paths
        root = self.xml("xl/workbook.xml")
        result: dict[str, str] = {}
        if root is None:
            self._sheet_paths = result
            return result
        rels = self.rels("xl/workbook.xml")
        for sheet in descendants(root, "sheet"):
            name = unqualified_attr(sheet, "name", "")
            rid = ns_attr(sheet, REL_NS, "id", "")
            rel = rels.get(rid)
            if rel:
                result[name] = rel["path"]
        self._sheet_paths = result
        return result

    def excel_sheet_names(self: Self) -> list[str]:
        """Return workbook sheet names in package order."""
        return list(self.excel_sheet_paths().keys())

    def excel_sheet_path(self: Self, sheet_name: str) -> str | None:
        """Resolve a worksheet by case-insensitive exact sheet-name matching."""
        wanted = sheet_name.lower()
        return next(
            (
                path
                for name, path in self.excel_sheet_paths().items()
                if name.lower() == wanted
            ),
            None,
        )

    def excel_sheet_root(self: Self, sheet_name: str) -> ET.Element | None:
        """Return the parsed worksheet root for a sheet name."""
        path = self.excel_sheet_path(sheet_name)
        return self.xml(path) if path else None

    def excel_cell(
        self: Self,
        sheet_name: str,
        address: str,
    ) -> ET.Element | None:
        """Return the worksheet cell element for an A1-style address."""
        wanted = address.upper()
        return self.excel_cell_index(sheet_name).get(wanted) if wanted else None

    def excel_cell_index(self: Self, sheet_name: str) -> dict[str, ET.Element]:
        """Return one worksheet's cells keyed by uppercase A1 address.

        Rules read many cells from the same sheet, and reading a single cell
        already resolves its value, its format and its style, so the index is
        built once per worksheet rather than walking every ``c`` element again
        for each lookup.
        """
        path = self.excel_sheet_path(sheet_name)
        if path is None:
            return {}
        if path not in self._cell_index:
            cells: dict[str, ET.Element] = {}
            for cell in descendants(self.xml(path), "c"):
                reference = unqualified_attr(cell, "r", "").upper()
                if reference and reference not in cells:
                    cells[reference] = cell
            self._cell_index[path] = cells
        return self._cell_index[path]

    def excel_cell_raw_text(self: Self, sheet_name: str, address: str) -> str:
        """Return the unformatted stored text for an Excel cell."""
        cell = self.excel_cell(sheet_name, address)
        return self._excel_cell_raw_text(cell) if cell is not None else ""

    def _excel_cell_raw_text(self: Self, cell: ET.Element) -> str:
        """Return unformatted text from an already resolved Excel cell.

        A string, whether shared, inline or a formula's ``str`` result, is
        the text it shows, its escaped characters decoded.
        """
        cell_type = unqualified_attr(cell, "t", "")
        value = text_of_xml(first_child(cell, "v"))
        if cell_type == "s":
            strings = self.excel_shared_strings()
            value = value.strip()
            index = int(value) if re.fullmatch(r"\d+", value) else -1
            return strings[index] if 0 <= index < len(strings) else ""
        if cell_type == "inlineStr":
            return self._excel_string_item_text(first_child(cell, "is"))
        if cell_type == "str":
            return decode_xstring(value)
        return value

    def excel_formula_text(self: Self, sheet_name: str, address: str) -> str:
        """Return the formula a cell computes, as its formula bar shows it.

        A cell Excel filled from a shared formula stores only the formula's
        ``si``; what it computes is the master cell's text with the unanchored
        references moved by the cell's offset from the master, so that is the
        text returned. Returning the master's text unshifted would read every
        filled cell as pointing at the master's own row.
        """
        cell = self.excel_cell(sheet_name, address)
        formula = first_child(cell, "f") if cell is not None else None
        if formula is None:
            return ""
        text = text_of_xml(formula)
        if text:
            return text
        if unqualified_attr(formula, "t", "") != "shared":
            return ""
        master_text, master_address = self._excel_shared_formula_master(
            sheet_name,
            unqualified_attr(formula, "si", ""),
        )
        origin = _cell_coordinates(master_address)
        target = _cell_coordinates(unqualified_attr(cell, "r", "") or address)
        if not master_text or origin is None or target is None:
            return ""
        return excel_shift_formula_references(
            master_text,
            target[0] - origin[0],
            target[1] - origin[1],
        )

    def excel_shared_formula_text(
        self: Self,
        sheet_name: str,
        shared_index: str,
    ) -> str:
        """Return the master cell's own text for a shared formula index."""
        return self._excel_shared_formula_master(sheet_name, shared_index)[0]

    def _excel_shared_formula_master(
        self: Self,
        sheet_name: str,
        shared_index: str,
    ) -> tuple[str, str]:
        """The text and cell address of the master a shared formula index names."""
        if not shared_index:
            return "", ""
        root = self.excel_sheet_root(sheet_name)
        if root is None:
            return "", ""
        cache_key = (self.excel_sheet_path(sheet_name), shared_index)
        if cache_key in self._shared_formula_masters:
            return self._shared_formula_masters[cache_key]
        master = ("", "")
        for cell in descendants(root, "c"):
            formula = first_child(cell, "f")
            if (
                formula is not None
                and unqualified_attr(formula, "t", "") == "shared"
                and unqualified_attr(formula, "si", "") == shared_index
                and text_of_xml(formula)
            ):
                master = (text_of_xml(formula), unqualified_attr(cell, "r", ""))
                break
        self._shared_formula_masters[cache_key] = master
        return master

    def excel_theme_root(self: Self) -> ET.Element | None:
        """The theme part the workbook relates to, which is the one Excel paints with."""
        paths = self.related_part_paths("xl/workbook.xml", "theme")
        return self.xml(paths[0]) if paths else None

    def excel_indexed_palette(self: Self) -> list[str]:
        """The workbook's own ``indexedColors`` palette in index order, or [] for the legacy one."""
        colors = first_child(self.xml("xl/styles.xml"), "colors", ns=SPREADSHEETML_NS)
        palette = first_child(colors, "indexedColors", ns=SPREADSHEETML_NS)
        return [
            unqualified_attr(entry, "rgb", "")
            for entry in child_elements(palette, "rgbColor", ns=SPREADSHEETML_NS)
        ]

    def excel_number_format_codes(self: Self) -> dict[int, str]:
        """Return number format codes by format ID, custom codes over builtins.

        Only ``numFmts`` declares a workbook's format codes. ``dxfs`` spells its
        own ``numFmt`` children for conditional formats, and those reuse format
        IDs freely, so reading them here would let a conditional format redefine
        what a cell's own style means.
        """
        if self._number_format_codes is not None:
            return self._number_format_codes
        codes = dict(BUILTIN_FORMATS)
        numbering_formats = first_child(self.xml("xl/styles.xml"), "numFmts")
        for fmt in child_elements(numbering_formats, "numFmt"):
            format_id = xsd_unsigned_int_value(
                unqualified_attr(fmt, "numFmtId", None)
            )
            if format_id is not None:
                codes[format_id] = unqualified_attr(fmt, "formatCode", "")
        self._number_format_codes = codes
        return codes

    def excel_cell_number_format(self: Self, sheet_name: str, address: str) -> str:
        """Return the effective number format for an Excel cell address."""
        cell = self.excel_cell(sheet_name, address)
        if cell is None:
            return ""
        style_index_text = unqualified_attr(cell, "s", None)
        style_index = 0 if style_index_text is None else xsd_unsigned_int_value(
            style_index_text
        )
        if style_index is None:
            return ""
        cell_xfs = first_child(self.xml("xl/styles.xml"), "cellXfs")
        xfs = child_elements(cell_xfs, "xf")
        if not 0 <= style_index < len(xfs):
            return ""
        format_id = xsd_unsigned_int_value(
            unqualified_attr(xfs[style_index], "numFmtId", None)
        )
        if format_id is None:
            return ""
        return self.excel_number_format_codes().get(format_id, "")

    # PPT helpers
    def ppt_slide_paths(self: Self) -> list[str]:
        """Return PowerPoint slide part paths in presentation order."""
        root = self.xml("ppt/presentation.xml")
        if root is None:
            return []
        rels = self.rels("ppt/presentation.xml")
        paths: list[str] = []
        sld_id_list = first_descendant(root, "sldIdLst")
        for sld_id in child_elements(sld_id_list, "sldId"):
            rid = ns_attr(sld_id, REL_NS, "id", "")
            rel = rels.get(rid)
            if rel:
                paths.append(rel["path"])
        return paths

    def ppt_slide_path(self: Self, one_based_index: int) -> str | None:
        """Return the slide part path for a one-based slide index."""
        paths = self.ppt_slide_paths()
        if 1 <= one_based_index <= len(paths):
            return paths[one_based_index - 1]
        return None

    def ppt_slide_count(self: Self) -> int:
        """Return the number of slides in the presentation package."""
        return len(self.ppt_slide_paths())

    def ppt_slide_shape_texts(self: Self, one_based_index: int) -> list[str]:
        """The text each object on one slide shows, in drawing order.

        One entry is one shape's text frame, one table cell, one shape of a
        SmartArt graphic or one chart or axis title, its paragraphs joined by
        line breaks, so words of separate shapes never run together. A shape
        PowerPoint does not draw is not read: one marked hidden
        (``cNvPr@hidden``, which hides a group's members too), one in an
        ``mc:AlternateContent`` branch PowerPoint passes over, and one lying
        wholly beyond the slide's edges, a group's member judged by where its
        groups draw it (:func:`~.ppt_rules.ppt_dom.ppt_shown_objects`): the
        slide show, a print and an export show none of it, so a copy of a
        phrase parked beside the slide is not on the slide.

        The objects of the slide's layout and master that are not
        placeholders -- a text box placed there is drawn on every slide using
        them -- are on the slide as much as its own, unless the slide or the
        layout hides background graphics (:func:`~.ppt_rules.ppt_dom.ppt_slide_drawn_parts`);
        they are drawn first, the master's before the layout's.

        A SmartArt graphic is read as the reading :func:`ppt_holds_as_shown`
        selects shows it (:meth:`_ppt_diagram_texts`).
        """
        from .ppt_rules.ppt_dom import ppt_shown_objects, ppt_slide_drawn_parts

        return [
            text
            for part in reversed(ppt_slide_drawn_parts(self, one_based_index))
            for text in _ppt_drawn_texts(
                part.objects,
                lambda frame, part_path=part.path: self._ppt_graphic_frame_texts(part_path, frame),
                frozenset(ppt_shown_objects(self, part.path)[0]),
            )
        ]

    def _ppt_graphic_frame_texts(self: Self, part_path: str, frame: ET.Element) -> list[str]:
        """The texts one graphic frame shows: a table's cells, a SmartArt graphic's shapes, a chart's titles.

        A table cell a merge swallowed is not drawn, so the text it still
        holds is not read (:func:`ppt_table_drawn_cells`).
        """
        graphic_data = first_child(first_child(frame, "graphic", ns=DRAWINGML_NS), "graphicData", ns=DRAWINGML_NS)
        kind = unqualified_attr(graphic_data, "uri", "")
        if kind == DIAGRAM_NS:
            return self._ppt_diagram_texts(part_path, graphic_data, _SMARTART_READER.get())
        if kind == DRAWINGML_CHART_NS:
            return self._ppt_chart_titles(part_path, graphic_data)
        return [
            _ppt_text_frame_text(first_child(cell, "txBody", ns=DRAWINGML_NS)) for cell in ppt_table_drawn_cells(frame)
        ]

    def _internal_target(
        self: Self,
        part_path: str,
        relationship_id: str | None,
        relationship_type: str = "",
    ) -> str | None:
        """The part one of a part's relationships names, or None when it names none inside the package.

        With ``relationship_type`` the relationship also has to be of that
        type (compared by its last path segment, so the transitional and
        Microsoft extension spellings both answer): an id another part
        carries over can outlive the relationship it once named, as
        LibreOffice leaves a SmartArt data model's ``dsp:dataModelExt`` id
        pointing at whatever the slide relates under that id after it drops
        the drawing part.
        """
        relationship = self.rels(part_path).get(relationship_id or "")
        if relationship is None or relationship["mode"].lower() == "external":
            return None
        if relationship_type and relationship["type"].rsplit("/", 1)[-1] != relationship_type:
            return None
        return relationship["path"]

    def _ppt_diagram_texts(self: Self, part_path: str, graphic_data: ET.Element, reader: str) -> list[str]:
        """The texts a SmartArt graphic shows, as ``reader`` (``powerpoint`` or ``libreoffice``) draws it.

        The graphic's text is held twice: in the data model the frame's
        ``dgm:relIds@r:dm`` names, one text per node, and in the shapes Office
        caches in the drawing part the data model's ``dsp:dataModelExt`` names
        (through the slide's relationships). PowerPoint lays the data model out
        afresh and shows its nodes; LibreOffice draws the cached shapes, and
        lays the data model out itself only when there are none. A file whose
        two copies say different things shows different text in each.
        """
        data_path = self._internal_target(
            part_path, ns_attr(first_child(graphic_data, "relIds", ns=DIAGRAM_NS), REL_NS, "dm"), "diagramData"
        )
        data = self.xml(data_path) if data_path else None
        if data is None or data.tag != qname(DIAGRAM_NS, "dataModel"):
            return []
        if reader == "libreoffice":
            extension = next(data.iter(qname(DIAGRAM_DRAWING_NS, "dataModelExt")), None)
            drawing_path = self._internal_target(part_path, unqualified_attr(extension, "relId"), "diagramDrawing")
            drawing = self.xml(drawing_path) if drawing_path else None
            if drawing is not None and drawing.tag == qname(DIAGRAM_DRAWING_NS, "drawing"):
                return [
                    _ppt_text_frame_text(first_child(shape, "txBody", ns=DIAGRAM_DRAWING_NS))
                    for shape in drawing.iter(qname(DIAGRAM_DRAWING_NS, "sp"))
                ]
        return [
            _ppt_text_frame_text(first_child(point, "t", ns=DIAGRAM_NS))
            for point in child_elements(first_child(data, "ptLst", ns=DIAGRAM_NS), "pt", ns=DIAGRAM_NS)
            if unqualified_attr(point, "type", "node") in ("node", "asst")
        ]

    def _ppt_chart_titles(self: Self, part_path: str, graphic_data: ET.Element) -> list[str]:
        """The titles a chart shows: its own and those of the axes it draws.

        A title states its text as rich text or as the cached value of the
        cell it is linked to; a title stating neither is one the application
        composes, and is not read. An axis marked deleted draws no title.
        """
        chart_path = self._internal_target(
            part_path, ns_attr(first_child(graphic_data, "chart", ns=DRAWINGML_CHART_NS), REL_NS, "id"), "chart"
        )
        chart = first_child(self.xml(chart_path) if chart_path else None, "chart", ns=DRAWINGML_CHART_NS)
        if chart is None:
            return []
        titles = [first_child(chart, "title", ns=DRAWINGML_CHART_NS)]
        for axis in child_elements(first_child(chart, "plotArea", ns=DRAWINGML_CHART_NS)):
            if local_name(axis.tag) not in ("catAx", "valAx", "dateAx", "serAx"):
                continue
            deleted = first_child(axis, "delete", ns=DRAWINGML_CHART_NS)
            if deleted is None or not xsd_boolean_value(unqualified_attr(deleted, "val", "1")):
                titles.append(first_child(axis, "title", ns=DRAWINGML_CHART_NS))
        texts = []
        for title in titles:
            text = first_child(title, "tx", ns=DRAWINGML_CHART_NS)
            rich = first_child(text, "rich", ns=DRAWINGML_CHART_NS)
            cache = first_child(first_child(text, "strRef", ns=DRAWINGML_CHART_NS), "strCache", ns=DRAWINGML_CHART_NS)
            if rich is not None:
                texts.append(_ppt_text_frame_text(rich))
            elif cache is not None:
                texts.append("".join(
                    text_of_xml(first_child(point, "v", ns=DRAWINGML_CHART_NS))
                    for point in child_elements(cache, "pt", ns=DRAWINGML_CHART_NS)
                ))
        return texts

    def ppt_smartart_readings_differ(self: Self) -> bool:
        """Whether a SmartArt graphic on some slide shows different text in PowerPoint and in LibreOffice.

        Each graphic is read both ways (:meth:`_ppt_diagram_texts`) and the
        two are compared as the folded texts they show, whatever shapes hold
        them.
        """
        if self._smartart_readings_differ is None:
            self._smartart_readings_differ = False
            for path in self.ppt_slide_paths():
                root = self.xml(path)
                for graphic_data in [] if root is None else root.iter(qname(DRAWINGML_NS, "graphicData")):
                    if unqualified_attr(graphic_data, "uri", "") != DIAGRAM_NS:
                        continue
                    readings = [
                        sorted(filter(None, map(normalize_text, self._ppt_diagram_texts(path, graphic_data, reader))))
                        for reader in ("powerpoint", "libreoffice")
                    ]
                    if readings[0] != readings[1]:
                        self._smartart_readings_differ = True
                        return True
        return self._smartart_readings_differ


_ISO_DATE_CELL = re.compile(rb"""\bt\s*=\s*["']d["']""")
"""A cell typed ``t="d"`` somewhere in a worksheet's bytes."""


def excel_serial_from_iso(text: str, date1904: bool = False) -> str | None:
    """The serial number Excel stores for an ISO 8601 date or time, as cell text; None when it is not one.

    Days count from 1899-12-30 (so 1900-01-01 is 1, past the 1900 leap day Excel
    keeps), or from 1904-01-01 in a 1904 workbook; the time of day is the fraction.
    """
    text = text.strip()
    try:
        moment = datetime.datetime.fromisoformat(text).replace(tzinfo=None)
    except ValueError:
        try:
            clock = datetime.time.fromisoformat(text).replace(tzinfo=None)
        except ValueError:
            return None
        # A time of day alone is the fraction of day zero.
        moment = datetime.datetime.combine(datetime.date(2000, 1, 1), clock)
        epoch = datetime.datetime(2000, 1, 1)
    else:
        if date1904:
            epoch = datetime.datetime(1904, 1, 1)
        elif moment < datetime.datetime(1900, 3, 1):
            epoch = datetime.datetime(1899, 12, 31)
        else:
            epoch = datetime.datetime(1899, 12, 30)
    delta = moment - epoch
    serial = Decimal(delta.days) + Decimal(delta.seconds * 1_000_000 + delta.microseconds) / Decimal(86_400_000_000)
    if serial < 0:
        return None
    if serial == serial.to_integral_value():
        return str(int(serial))
    return repr(float(serial))


def _implicit_cell_references(root: ET.Element) -> None:
    """Give every row and cell that leaves out its ``r`` the place its order implies.

    Both references are optional: a row without one is the row after the row before it, and a cell
    without one is the column after the cell before it in its row, the first of either being row or
    column 1. Excel and LibreOffice place them so, and the rules find rows and cells by reference.
    A row whose stated reference does not read as a row number leaves its cells as they are.
    """
    row_tag, cell_tag = qname(SPREADSHEETML_NS, "row"), qname(SPREADSHEETML_NS, "c")
    sheet_data = first_child(root, "sheetData", ns=SPREADSHEETML_NS)
    row_number = 0
    for row in sheet_data if sheet_data is not None else ():
        if row.tag != row_tag:
            continue
        if row.get("r") is None:
            row_number += 1
            if row_number > EXCEL_MAX_ROW:
                return
            row.set("r", str(row_number))
        else:
            stated = xsd_unsigned_int_value(row.get("r"))
            if stated is None or not 1 <= stated <= EXCEL_MAX_ROW:
                continue
            row_number = stated
        column = 0
        for cell in row:
            if cell.tag != cell_tag:
                continue
            if cell.get("r") is None:
                column += 1
                if column > EXCEL_MAX_COLUMN:
                    break
                cell.set("r", f"{_column_letters(column)}{row_number}")
            elif (coordinates := _cell_coordinates(cell.get("r", ""))) is not None:
                column = coordinates[0]


def _serial_date_cells(root: ET.Element, date1904: bool) -> None:
    """Store each ``t="d"`` cell as the serial number a ``t="n"`` cell would hold.

    A Strict workbook Excel saves keeps a date as ISO 8601 text in a cell typed
    ``d``; Excel shows it as the number its format draws, exactly as the serial
    a Transitional workbook stores. The rules read the serial.
    """
    for cell in root.iter(qname(SPREADSHEETML_NS, "c")):
        if cell.get("t") != "d":
            continue
        value = first_child(cell, "v", ns=SPREADSHEETML_NS)
        serial = excel_serial_from_iso(value.text or "", date1904) if value is not None else None
        if serial is not None:
            del cell.attrib["t"]
            value.text = serial


def _join_adjacent_word_tables(root: ET.Element) -> None:
    """Make every run of sibling ``w:tbl`` with nothing between them one table.

    Word draws such tables as one, and LibreOffice joins them on save into the
    first: its properties and grid, then every table's rows in turn. The parsed
    part is joined the same way, so a table index, a row index and a section's
    tables count what Word shows whichever of the two wrote the file.
    """
    table_tag = qname(WORDPROCESSINGML_NS, "tbl")
    for parent in list(root.iter()):
        into: ET.Element | None = None
        for child in list(parent):
            if child.tag != table_tag:
                into = None
            elif into is None:
                into = child
            else:
                into.extend(row for row in child if local_name(row.tag) not in ("tblPr", "tblGrid"))
                parent.remove(child)


def _ppt_hidden(shape: ET.Element) -> bool:
    """Whether a slide object is marked hidden in its ``cNvPr``.

    The flag is an ``xsd:boolean`` (:func:`xsd_boolean_value`). One spelled
    outside the schema's forms, such as ``hidden="True"``, which LibreOffice
    reads as not hidden, raises :class:`UnreadableValue`: whether the shape is
    drawn cannot be told.
    """
    properties = next((child for child in shape if local_name(child.tag).startswith("nv")), None)
    flag = unqualified_attr(first_child(properties, "cNvPr", ns=PRESENTATIONML_NS), "hidden", None)
    return flag is not None and xsd_boolean_value(flag)


PPT_TABLE_MERGE_MARKS = ("hMerge", "vMerge")
"""The ``a:tc`` flags marking a cell a merge swallowed: continued from the cell
to its left, or from the cell above it."""


def ppt_table_cell_merged_away(cell: ET.Element) -> bool:
    """Whether a table cell carries a mark saying a merge swallowed it (:data:`PPT_TABLE_MERGE_MARKS`).

    The marks are ``xsd:boolean`` values (:func:`xsd_boolean_value`): one
    spelled outside the schema's forms raises :class:`UnreadableValue`, since
    whether the cell is drawn cannot be told. A cell can be swallowed without
    the mark (:func:`ppt_table_drawn_cells`).
    """
    return any(
        (flag := unqualified_attr(cell, mark, None)) is not None and xsd_boolean_value(flag)
        for mark in PPT_TABLE_MERGE_MARKS
    )


def ppt_table_drawn_cells(frame: ET.Element) -> list[ET.Element]:
    """The cells of the tables in one graphic frame that are drawn, row by row.

    A cell a merge swallowed is not drawn: the merged cell is drawn over it,
    so text the swallowed cell still holds is not shown, and LibreOffice
    drops it when it saves. A cell is swallowed when it carries a merge mark
    (:func:`ppt_table_cell_merged_away`) or lies within the ``gridSpan``
    columns and ``rowSpan`` rows of a drawn cell before it, since
    LibreOffice merges by the spans alone: a covered cell whose mark is left
    out, or written ``0``, is not drawn either.
    """
    drawn: list[ET.Element] = []
    for table in frame.iter(qname(DRAWINGML_NS, "tbl")):
        rows = [child_elements(row, "tc", ns=DRAWINGML_NS) for row in child_elements(table, "tr", ns=DRAWINGML_NS)]
        width = max(map(len, rows), default=0)
        covered: set[tuple[int, int]] = set()
        for row_number, cells in enumerate(rows):
            for column_number, cell in enumerate(cells):
                if ppt_table_cell_merged_away(cell) or (row_number, column_number) in covered:
                    continue
                down = max(xsd_int_value(unqualified_attr(cell, "rowSpan", None)) or 1, 1)
                across = max(xsd_int_value(unqualified_attr(cell, "gridSpan", None)) or 1, 1)
                down, across = min(down, len(rows) - row_number), min(across, width - column_number)
                covered.update(
                    (row_number + below, column_number + beside) for below in range(down) for beside in range(across)
                )
                drawn.append(cell)
    return drawn


def _ppt_text_frame_text(body: ET.Element | None) -> str:
    """The text one ``txBody`` shows, a line break between its paragraphs."""
    text_tag, break_tag = qname(DRAWINGML_NS, "t"), qname(DRAWINGML_NS, "br")
    return "\n".join(
        "".join(
            "\n" if element.tag == break_tag else element.text or ""
            for element in paragraph.iter()
            if element.tag in (text_tag, break_tag)
        )
        for paragraph in child_elements(body, "p", ns=DRAWINGML_NS)
    )


def _ppt_drawn_texts(
    tree: ET.Element | list[ET.Element] | None,
    frame_texts: Callable[[ET.Element], list[str]],
    shown: frozenset[ET.Element],
) -> list[str]:
    """The texts the objects below a shape tree or group, or in a list, show (:meth:`OpenXmlPackage.ppt_slide_shape_texts`).

    ``frame_texts`` reads a graphic frame, whose text lives in the part it relates;
    ``shown`` holds the part's objects the slide draws, a group's members among
    them, and an object not in it is not read.
    """
    texts: list[str] = []
    for child in [] if tree is None else tree:
        if child.tag == qname(MARKUP_COMPATIBILITY_NS, "AlternateContent"):
            texts.extend(_ppt_drawn_texts(mce_taken_branch(child, "powerpoint"), frame_texts, shown))
            continue
        kind = local_name(child.tag)
        if not child.tag.startswith(f"{{{PRESENTATIONML_NS}}}") or kind not in ("sp", "grpSp", "graphicFrame"):
            continue
        if _ppt_hidden(child) or child not in shown:
            continue
        if kind == "grpSp":
            texts.extend(_ppt_drawn_texts(child, frame_texts, shown))
        elif kind == "sp":
            texts.append(_ppt_text_frame_text(first_child(child, "txBody", ns=PRESENTATIONML_NS)))
        else:
            texts.extend(frame_texts(child))
    return [text for text in texts if text.strip()]


_SMARTART_READER: ContextVar[str] = ContextVar("ppt_smartart_reader", default="libreoffice")
"""Which application's drawing of a SmartArt graphic :meth:`OpenXmlPackage.ppt_slide_shape_texts`
reads: ``libreoffice`` (the cached shapes, the default) or ``powerpoint`` (the data model)."""


def ppt_holds_as_shown(doc: OpenXmlPackage, check: Callable[[], bool]) -> bool:
    """Whether a check holds both as PowerPoint and as LibreOffice show a deck's SmartArt text.

    PowerPoint lays a SmartArt graphic out from its data model, and
    LibreOffice draws the shapes cached beside it
    (:meth:`OpenXmlPackage._ppt_diagram_texts`); a file whose two copies of
    the text differ -- one edited and not the other -- shows different text in
    each. The check is run under each reading and passes only when both pass,
    so a phrase only one of them shows fails the assertion and its negation
    alike. A deck whose graphics read the same both ways is checked once.
    """
    if not check():
        return False
    if not doc.ppt_smartart_readings_differ():
        return True
    token = _SMARTART_READER.set("powerpoint")
    try:
        return check()
    finally:
        _SMARTART_READER.reset(token)


def max_word_table_cols(table: ET.Element | None) -> int:
    """Return the maximum physical cell count across rows in a Word table."""
    max_cols = 0
    for row in child_elements(table, "tr"):
        max_cols = max(max_cols, len(child_elements(row, "tc")))
    return max_cols
