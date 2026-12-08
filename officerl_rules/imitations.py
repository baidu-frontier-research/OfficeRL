"""Content a submission added to imitate an effect rather than to make it.

An effect that one renderer does not draw -- a reflection, a page background -- invites a
submission to fake its appearance with ordinary content: a mirrored copy of the shape, a
page-sized picture behind the header. The rule for the effect reads the effect's own markup and
passes, while the copy shows in Office as a second shape, or covers the real background and
prints. A rule that finds its object by text, name or order invites the converse: an object no
one can see, added so that the rule finds it in place of the object the task is about and reads
the edit on it while the document shows none. This finds the three such kinds of content that
have occurred, each by a signature narrow enough that an edit a task asks for does not carry it:

* **A duplicated shape.** A shape whose text another shape in the same slide, header or footer
  already carried in the seed, where the submission has more shapes with that text than the seed
  had. A copy of an existing shape is not an edit of it. Of ``mc:AlternateContent`` only the
  branch the document shows is read, so a shape stored both as DrawingML and as its VML fallback
  counts once.
* **A page-covering shape behind a Word header or footer.** A drawing anchored behind text in a
  header or footer part whose extent covers most of the page, and that is not one the seed already
  had: a drawing showing the same pictures, text and colours at the same size is the seed's,
  wherever it sits, so giving the first page its own header with the seed's drawing in it is not
  an imitation. Its colours are the ones its fill and outline paint, a theme or style colour
  resolved to the colour it shows, since LibreOffice writes a shape style's colours out as plain
  ones when it saves.
* **An object no one can see.** A drawing, slide object or worksheet object the submission added
  that is hidden, or drawn too small to show what it holds (:func:`_too_small`); a slide object
  lying wholly outside the slide; a Word drawing anchored wholly off every page it is drawn on; a
  worksheet object parked farther from the sheet's content than a window shows at the smallest
  zoom. A group's members are judged one by one, where the group draws them. It shows nothing,
  so its one use is to answer a rule in place of the visible object: the label again in a text
  box off the slide or a text box too flat to show it, a copy of a picture under its name off the
  page, a chart a pixel wide inserted before the seed's, a watermark with the asked text hidden
  behind the seed's, a speck carrying the asked outline. Objects are paired with the seed's by
  their kind, text and pictures, wherever they sit: one counts as added out of sight only where
  the submission has both more objects of its kind, text and pictures than the seed had and more
  of them out of sight; and one out of sight with the kind, name and place of an object the seed
  already kept out of sight is that object, edited. So a template's note parked beside the slide,
  a slide copied with it, a seed object hidden by the edit, a hidden seed object whose text the
  edit changes, and a seed picture a save shrinks to a speck with no copy added are not
  imitations.

Parts are found the way Office finds them -- the main part through the package's
``officeDocument`` relationship, slides through the presentation's relationships, headers and
footers through the document's, a worksheet's drawing through the sheet the workbook relates --
with part names compared case-folded, so renaming a part does not move it out of view. Parts
named like slides, headers or footers are read as well, for a package that states no
relationships. A slide, header or footer is compared with the seed's part of its kind whose
shapes it shares most, not with the seed's part of its name: python-pptx renames slide parts into
presentation order and LibreOffice renumbers slides, headers and footers on every save, so a part
name does not identify a slide across a save. A worksheet's drawing is compared with the drawing
of the seed's sheet of its name. A Strict package's parts are read with their Strict namespaces
renamed to the Transitional ones (:func:`.ooxml.transitional_markup`).

A task scored on the object the signature describes is exempt from it: slide duplication from
the first, header drawings and watermarks from the second.
"""

from __future__ import annotations

import collections
import hashlib
import io
import math
import posixpath
import re
import zipfile
from collections.abc import Callable, Iterator
from typing import NamedTuple

from lxml import etree

from .excel_rules.drawing_misc import SheetGrid
from .ooxml import (
    EMU_PER_POINT,
    PACKAGE_RELATIONSHIPS_NS,
    UnreadableDocument,
    mce_taken_branch,
    mentions_strict,
    resolve_target,
    transitional_markup,
)
from .rules_common import TINTED_COLOR_CHANNEL_TOLERANCE, drawing_color_rgb, drawing_color_transformed, preset_color_rgb
from .word_rules.drawing_picture import (
    WORD_DML_FILLS,
    WORD_DML_LINE_FILLS,
    first_fill,
    paint_shown,
    style_reference,
    theme_format_entry,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V = "urn:schemas-microsoft-com:vml"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CHART_EX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
O = "urn:schemas-microsoft-com:office:office"
W10 = "urn:schemas-microsoft-com:office:word"
SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
#: The namespace of relationship-id attributes (``r:embed``, ``r:id``); a Strict part is read with
#: its namespaces renamed to these Transitional ones.
R = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships",)

#: Rules whose task asks for exactly what a signature describes.
DUPLICATION_RULES = frozenset({"ppt_slides_duplicate"})
HEADER_DRAWING_RULES = frozenset({"word_header_drawing", "word_header_watermark"})
#: Shorter text is a label two shapes can legitimately share ("Yes", "1").
MIN_TEXT = 4
#: A header or footer drawing at least this share of the page in both directions covers it.
PAGE_COVER = 0.8
EMU_PER_TWIP = 635
#: Two drawings this close in each extent are the same size; a VML length is written in points.
SAME_EXTENT_EMU = EMU_PER_POINT
#: An object drawn narrower and lower than this, one millimetre, cannot be seen.
MIN_VISIBLE_EMU = 36000
#: A generous height for one line of header text whose size no run states, the line of a
#: 24-point letterhead: what a header can push the text down by is never taken as less.
LINE_BOUND_EMU = 36 * EMU_PER_POINT
#: Characters of header text taken to fill one line, few enough that a long header line is never
#: taken as fewer lines than it wraps to.
LINE_CHARACTERS = 30
#: How much of a worksheet a full-HD window (1920 by 1080 pixels) shows at Excel's smallest zoom,
#: 10%, across and down: an object starting farther than this beyond the sheet's content never
#: shares a window with any of it.
FARTHEST_WINDOW_EMU = (1920 * 10 * 9525, 1080 * 10 * 9525)

#: The kinds of part :class:`_Story` distinguishes; a part is compared only with the seed's of its kind.
_DOCUMENT, _SLIDE_KIND, _HEADER_KIND, _SHEET_KIND = "document", "slide", "header", "sheet"
#: The attributes that point a drawing at a related part: DrawingML's ``r:embed`` and ``r:link``,
#: VML's ``r:id`` and ``o:relid``.
_RELATIONSHIP_ATTRIBUTES = frozenset(
    {f"{{{namespace}}}{local}" for namespace in R for local in ("embed", "link", "id")} | {f"{{{O}}}relid"}
)
_DRAWINGML_COLORS = frozenset(
    f"{{{A}}}{local}" for local in ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr")
)
#: The objects of a slide's shape tree or of a Word group that draw something of their own, by
#: local name: shapes, pictures, connectors, graphic frames, and a Word group's shapes.
_DRAWN_OBJECTS = frozenset({"sp", "pic", "cxnSp", "graphicFrame", "wsp"})
#: The groups, which draw their members: a group within a slide or a Word group, and the group a
#: Word drawing shows.
_GROUPS = frozenset({"grpSp", "wgp"})
#: The wrappings of a Word anchor that let text flow round it, DrawingML's elements and VML's
#: ``w10:wrap`` types. LibreOffice draws a drawing so anchored beyond the page's edge on the page,
#: at the edge; one that wraps no text (``wp:wrapNone``, VML type none) is drawn where it is
#: anchored, and so is one stating no wrapping -- LibreOffice draws a DrawingML one on the page as
#: well, but the schema requires a DrawingML anchor to state its wrapping.
_DML_WRAPPED = ("wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom")
_VML_WRAPPED = frozenset({"square", "tight", "through", "topandbottom"})
_HEX_COLOR = re.compile(r"[0-9A-F]{6}")
_SLIDE = re.compile(r"^ppt/slides/slide\d+\.xml$", re.I)
_WORD_HEADER_FOOTER = re.compile(r"^word/(?:header|footer)\d*\.xml$", re.I)
_VML_LENGTH = re.compile(r"([+-]?(?:\d+\.?\d*|\.\d+))\s*(pt|in|cm|mm|px|pc|emu)?", re.I)
_VML_UNIT_EMU = {"pt": EMU_PER_POINT, "in": 914400, "cm": 360000, "mm": 36000, "px": 9525, "pc": 152400, "emu": 1, None: 9525}
#: The frame each ``mso-position-*-relative`` of a VML shape names, as the ``relativeFrom`` of a
#: DrawingML anchor names it; a shape stating none is placed from its column and its paragraph.
_VML_FRAMES = (
    {"page": "page", "margin": "margin", "text": "column", "char": "character", "left-margin-area": "leftMargin",
     "right-margin-area": "rightMargin", "inner-margin-area": "insideMargin", "outer-margin-area": "outsideMargin"},
    {"page": "page", "margin": "margin", "text": "paragraph", "line": "line", "top-margin-area": "topMargin",
     "bottom-margin-area": "bottomMargin", "inner-margin-area": "insideMargin", "outer-margin-area": "outsideMargin"},
)
#: A VML colour's trailing palette or theme index, ``#e8f1f2 [3212]``.
_VML_COLOR_INDEX = re.compile(r"\s*\[\d+\]\s*$")
_VML_RGB_FUNCTION = re.compile(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", re.I)


class _Package:
    """One package's parts, found by case-folded name and by relationship."""

    def __init__(self, archive: zipfile.ZipFile) -> None:
        self.archive = archive
        self.names = {name.casefold(): name for name in archive.namelist()}
        self._parsed: dict[str, etree._Element | None] = {}
        self._relationships: dict[str, dict[str, tuple[str, str]]] = {}

    def name(self, path: str) -> str | None:
        return self.names.get(path.casefold())

    def parse(self, path: str) -> etree._Element | None:
        name = self.name(path)
        if name is None:
            return None
        if name not in self._parsed:
            data = self.archive.read(name)
            try:
                parser = etree.XMLParser(
                    resolve_entities=False, huge_tree=True, no_network=True, remove_comments=True, remove_pis=True
                )
                self._parsed[name] = etree.fromstring(data, parser=parser)
            except etree.XMLSyntaxError:
                self._parsed[name] = None
            else:
                if mentions_strict(data):
                    transitional_markup(self._parsed[name])
        return self._parsed[name]

    def relationships(self, part: str) -> dict[str, tuple[str, str]]:
        """``{id: (kind, target part)}`` for one part's internal relationships; ``""`` is the package."""
        if part in self._relationships:
            return self._relationships[part]
        root = self.parse(posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"))
        found: dict[str, tuple[str, str]] = {}
        for relationship in [] if root is None or root.tag != f"{{{PACKAGE_RELATIONSHIPS_NS}}}Relationships" else root:
            if relationship.tag != f"{{{PACKAGE_RELATIONSHIPS_NS}}}Relationship":
                continue
            if (relationship.get("TargetMode") or "").casefold() == "external":
                continue
            kind = (relationship.get("Type") or "").rsplit("/", 1)[-1]
            target = self.name(resolve_target(part, relationship.get("Target") or ""))
            if target is not None:
                found[relationship.get("Id") or ""] = (kind, target)
        self._relationships[part] = found
        return found

    def related(self, part: str, kind: str) -> list[str]:
        return [target for found, target in self.relationships(part).values() if found == kind]


class _Story(NamedTuple):
    """One part whose shapes are compared: its kind (the main document, a slide, a header or
    footer, a worksheet's drawing), its name and its root, and for a worksheet's drawing the
    sheet showing it, by its case-folded name."""

    kind: str
    name: str
    root: etree._Element
    sheet: str = ""


def _main_part(package: _Package) -> str | None:
    for target in package.related("", "officeDocument"):
        return target
    return package.name("word/document.xml") or package.name("ppt/presentation.xml") or package.name("xl/workbook.xml")


def _stories(package: _Package) -> tuple[list[_Story], list[_Story]]:
    """``(every part holding shapes, the Word headers and footers among them)``.

    The parts holding shapes are the slides, or the Word document with its headers and footers.
    """
    main = _main_part(package)
    root = None if main is None else package.parse(main)
    slides: dict[str, str] = {}
    headers: dict[str, str] = {}
    document = None
    if root is not None and root.tag == f"{{{W}}}document":
        document = main
        for kind in ("header", "footer"):
            for name in package.related(main, kind):
                headers[name.casefold()] = name
    elif root is not None and root.tag == f"{{{P}}}presentation":
        for name in package.related(main, "slide"):
            slides[name.casefold()] = name
    for key, name in package.names.items():
        if _SLIDE.match(name):
            slides.setdefault(key, name)
        elif _WORD_HEADER_FOOTER.match(name):
            headers.setdefault(key, name)

    def parsed(kind: str, parts: dict[str, str]) -> list[_Story]:
        return [
            _Story(kind, name, part_root)
            for _key, name in sorted(parts.items())
            if (part_root := package.parse(name)) is not None
        ]

    main_stories = parsed(_DOCUMENT, {"": document}) if document is not None else []
    header_stories = parsed(_HEADER_KIND, headers)
    return main_stories + parsed(_SLIDE_KIND, slides) + header_stories, header_stories


def _shown_in(element: etree._Element, application: str, taken: dict) -> bool:
    """Whether the document shows ``element``: whether each ``mc:AlternateContent`` branch holding it
    is the branch shown (:func:`~.ooxml.mce_taken_branch`) -- where Office and LibreOffice show
    different ones, any ``mc:Choice`` but not the ``mc:Fallback``, so content stored beside its
    fallback counts once. ``taken`` keeps each ``mc:AlternateContent``'s shown branches."""
    for branch in element.iterancestors(f"{{{MC}}}Choice", f"{{{MC}}}Fallback"):
        alternate = branch.getparent()
        if alternate is None or alternate.tag != f"{{{MC}}}AlternateContent":
            continue
        if alternate not in taken:
            try:
                shown = mce_taken_branch(alternate, application)
            except UnreadableDocument:
                taken[alternate] = [choice for choice in alternate if choice.tag == f"{{{MC}}}Choice"]
            else:
                taken[alternate] = [] if shown is None else [shown]
        if branch not in taken[alternate]:
            return False
    return True


#: The elements that end a word where they stand: a paragraph, a line break, a Word tab.
_WORD_BREAKS = frozenset({f"{{{A}}}p", f"{{{A}}}br", f"{{{W}}}p", f"{{{W}}}br", f"{{{W}}}cr", f"{{{W}}}tab"})


def _text(element: etree._Element) -> str:
    """The text a shape shows, its whitespace collapsed and its case folded.

    Runs join as they are drawn, side by side, while a paragraph or a line break between two
    pieces of text parts them as a space does: LibreOffice saves a line break in a shape's text
    as a new paragraph, and ``CASE`` over ``WORKER`` is not the ``CASEWORKER`` of another shape.
    VML WordArt, the shape a text watermark is, draws the string of its ``v:textpath``.
    """
    pieces = [
        node.text or ""
        if node.tag in (f"{{{A}}}t", f"{{{W}}}t")
        else f" {node.get('string') or ''} "
        if node.tag == f"{{{V}}}textpath"
        else " "
        for node in element.iter(f"{{{A}}}t", f"{{{W}}}t", f"{{{V}}}textpath", *_WORD_BREAKS)
    ]
    return " ".join("".join(pieces).split()).casefold()


def _shapes(root: etree._Element) -> list[etree._Element]:
    """The shapes of a slide, or the drawings of a Word part, that the document shows (:func:`_shown_in`)."""
    if root.tag == f"{{{P}}}sld":
        shapes, application = root.iter(f"{{{P}}}sp"), "powerpoint"
    else:
        shapes, application = root.iter(f"{{{W}}}drawing", f"{{{W}}}pict"), "word"
    taken: dict = {}
    return [element for element in shapes if _shown_in(element, application, taken)]


def _shape_texts(package: _Package) -> list[tuple[_Story, collections.Counter]]:
    """Per part holding shapes, how many of its shapes carry each (long enough) text."""
    return [
        (story, collections.Counter(text for text in map(_text, _shapes(story.root)) if len(text) >= MIN_TEXT))
        for story in _stories(package)[0]
    ]


def _excess(texts: collections.Counter, original: collections.Counter) -> dict[str, int]:
    """The texts of an existing shape ``texts`` carries more often than ``original`` did."""
    return {text: count - original[text] for text, count in texts.items() if original[text] and count > original[text]}


def _counterpart(story: _Story, texts: collections.Counter, seed: list[tuple[_Story, collections.Counter]]) -> collections.Counter:
    """The shape texts of the seed part ``story`` is a version of; empty for a part the seed lacked.

    ``texts`` counts what each shape carries -- its text, or for :func:`_added_unseen` what each
    object is. The counterpart is the seed part of the same kind sharing the most of them -- a
    part's shapes survive a save that renames it, its name does not. Of parts sharing as many, the
    one it repeats least is taken, so a part is never judged against a stranger when its own seed
    would clear it.
    """
    candidates = [original for seed_story, original in seed if seed_story.kind == story.kind]
    best = max((sum((texts & original).values()) for original in candidates), default=0)
    if not best:
        return collections.Counter()
    return min(
        (original for original in candidates if sum((texts & original).values()) == best),
        key=lambda original: sum(_excess(texts, original).values()),
    )


class _Page(NamedTuple):
    """The page of one Word section: its width and height; where its ``w:pgMar`` states them all,
    its left, right, top and bottom margins and its gutter, in EMU; and how far its headers can
    push the text below its top margin (:func:`_header_overflow`)."""

    width: int
    height: int
    margins: tuple[int, int, int, int, int] | None
    overflow: float = 0.0


def _section_page(properties: etree._Element | None) -> _Page | None:
    """The page one ``w:sectPr`` lays out, or None when it states no whole page size."""
    size = None if properties is None else properties.find(f"{{{W}}}pgSz")
    width, height = ("", "") if size is None else (size.get(f"{{{W}}}w") or "", size.get(f"{{{W}}}h") or "")
    if not (width.isdigit() and height.isdigit()):
        return None
    margin = properties.find(f"{{{W}}}pgMar")
    stated = [None if margin is None else _integer(margin.get(f"{{{W}}}{side}")) for side in ("left", "right", "top", "bottom")]
    gutter = 0 if margin is None else _integer(margin.get(f"{{{W}}}gutter")) or 0
    margins = None if None in stated else tuple(abs(value) * EMU_PER_TWIP for value in [*stated, gutter])
    return _Page(int(width) * EMU_PER_TWIP, int(height) * EMU_PER_TWIP, margins)


def _paragraph_height(paragraph: etree._Element) -> float:
    """A height one paragraph of a header cannot outgrow, in EMU.

    Each line is taken as high as the largest size a run states half again, and never less than
    :data:`LINE_BOUND_EMU`, or as its exact or least line height, or that many times over for a
    multiple; the lines are its breaks and as many more as its text fills at
    :data:`LINE_CHARACTERS` a line; its tallest inline drawing and its spacing before and after
    are added whole.
    """
    sizes = [_integer(size.get(f"{{{W}}}val")) or 0 for size in paragraph.iter(f"{{{W}}}sz")]
    line = max(LINE_BOUND_EMU, 1.5 * max(sizes, default=0) / 2 * EMU_PER_POINT)
    spacing = paragraph.find(f"{{{W}}}pPr/{{{W}}}spacing")
    stated = {} if spacing is None else {
        side: abs(_integer(spacing.get(f"{{{W}}}{side}")) or 0) * EMU_PER_TWIP for side in ("before", "after", "line")
    }
    if stated.get("line"):
        if spacing.get(f"{{{W}}}lineRule") in ("exact", "atLeast"):
            line = max(line, stated["line"])
        else:
            line *= max(1.0, stated["line"] / (240 * EMU_PER_TWIP))
    characters = sum(len(text.text or "") for text in paragraph.iter(f"{{{W}}}t"))
    lines = 1 + sum(1 for _ in paragraph.iter(f"{{{W}}}br", f"{{{W}}}cr")) + characters // LINE_CHARACTERS
    drawings = [
        _integer(extent.get("cy")) or 0
        for extent in paragraph.iter(f"{{{WP}}}extent")
        if extent.getparent().tag == f"{{{WP}}}inline"
    ]
    return lines * line + max(drawings, default=0) + stated.get("before", 0) + stated.get("after", 0)


def _blocks_height(container: etree._Element | None) -> float:
    """A height the paragraphs and tables of a header (or of a table cell or content control in
    it) cannot outgrow, in EMU (:func:`_paragraph_height`): a table row is its stated height or
    its tallest cell's content, whichever is more, and a line more for the cell's margins."""
    total = 0.0
    for block in () if container is None else container:
        if block.tag == f"{{{W}}}p":
            total += _paragraph_height(block)
        elif block.tag == f"{{{W}}}tbl":
            for row in block.iter(f"{{{W}}}tr"):
                if row.getparent() is not block:
                    continue
                height = row.find(f"{{{W}}}trPr/{{{W}}}trHeight")
                stated = 0 if height is None else abs(_integer(height.get(f"{{{W}}}val")) or 0) * EMU_PER_TWIP
                cells = [_blocks_height(cell) for cell in row.iter(f"{{{W}}}tc") if cell.getparent() is row]
                total += max([stated, *cells]) + LINE_BOUND_EMU
        elif block.tag == f"{{{W}}}sdt":
            total += _blocks_height(block.find(f"{{{W}}}sdtContent"))
        elif block.tag in (f"{{{W}}}customXml", f"{{{W}}}ins", f"{{{W}}}moveTo"):
            total += _blocks_height(block)
    return total


def _header_overflow(package: _Package, properties: etree._Element, parts: set[str]) -> float:
    """How far the headers among ``parts`` can push a section's text below its top margin, in EMU.

    A header starts at its distance from the page's top edge (``w:pgMar@w:header``, half an inch
    when unstated) and is no higher than :func:`_blocks_height` of its content; the text starts at
    the top margin or below the header, whichever is lower. A negative top margin holds the text
    at the margin whatever the header holds.
    """
    margin = properties.find(f"{{{W}}}pgMar")
    top = None if margin is None else _integer(margin.get(f"{{{W}}}top"))
    if top is None or top < 0:
        return 0.0
    distance = _integer(margin.get(f"{{{W}}}header"))
    reach = max(
        (
            _blocks_height(root)
            for name in parts
            if (root := package.parse(name)) is not None and root.tag == f"{{{W}}}hdr"
        ),
        default=0.0,
    )
    if not reach:
        return 0.0
    return max(0.0, (720 if distance is None else abs(distance)) * EMU_PER_TWIP + reach - top * EMU_PER_TWIP)


def _space_before(paragraph: etree._Element) -> float:
    """The spacing a paragraph states before itself, in EMU."""
    spacing = paragraph.find(f"{{{W}}}pPr/{{{W}}}spacing")
    return 0.0 if spacing is None else abs(_integer(spacing.get(f"{{{W}}}before")) or 0) * EMU_PER_TWIP


class _Layout(NamedTuple):
    """Where a Word document's drawings are drawn: the page of the section holding each block of
    its body, the pages each header or footer part is drawn on, and the paragraphs that open a
    section's first page, each with the spacing it states before itself."""

    blocks: dict[etree._Element, _Page | None]
    headers: dict[str, list[_Page]]
    pages: list[_Page]
    tops: dict[etree._Element, float]

    def _block(self, element: etree._Element) -> etree._Element | None:
        node: etree._Element | None = element
        while node is not None and node not in self.blocks:
            node = node.getparent()
        return node

    def body_pages(self, element: etree._Element) -> list[_Page]:
        """The page a drawing of the main document is drawn on, found through its body block."""
        node = self._block(element)
        page = None if node is None else self.blocks[node]
        return [] if page is None else [page]

    def page_top(self, element: etree._Element) -> float | None:
        """For a drawing of the main document in a paragraph that opens its section's first page,
        the spacing that paragraph states before itself; None for any other."""
        node = self._block(element)
        return None if node is None else self.tops.get(node)

    def header_pages(self, story: _Story) -> list[_Page]:
        """The pages a header or footer part is drawn on; every page for one no section names."""
        return self.headers.get(story.name.casefold(), self.pages)


def _layout(package: _Package) -> _Layout:
    """The sections of a Word document (:class:`_Layout`).

    A section ends with the paragraph carrying its ``w:sectPr`` and the last one with the body's.
    A section draws the headers and footers its own references name and, for each kind and page
    type it names none of, the ones the section before it draws, as Word carries them on; they
    push its text down as far as :func:`_header_overflow` allows. The first section starts a page,
    and so does every other unless its ``w:type`` continues the page or the column, so a paragraph
    starting it at its first block starts at the top of the text.
    """
    main = _main_part(package)
    root = None if main is None else package.parse(main)
    body = None if root is None or root.tag != f"{{{W}}}document" else root.find(f"{{{W}}}body")
    sections: list[tuple[etree._Element, list[etree._Element]]] = []
    pending: list[etree._Element] = []
    for child in [] if body is None else body:
        if child.tag == f"{{{W}}}sectPr":
            sections.append((child, pending))
            pending = []
            continue
        pending.append(child)
        if child.tag != f"{{{W}}}tbl":
            ending = next(
                (found for found in child.iter(f"{{{W}}}sectPr") if found.getparent().tag == f"{{{W}}}pPr"), None
            )
            if ending is not None:
                sections.append((ending, pending))
                pending = []
    blocks: dict[etree._Element, _Page | None] = {child: None for child in pending}
    relationships = {} if main is None else package.relationships(main)
    carried: dict[tuple[str, str], str] = {}
    headers: dict[str, list[_Page]] = collections.defaultdict(list)
    pages: list[_Page] = []
    tops: dict[etree._Element, float] = {}
    for number, (properties, members) in enumerate(sections):
        page = _section_page(properties)
        for reference in properties:
            if reference.tag in (f"{{{W}}}headerReference", f"{{{W}}}footerReference"):
                target = relationships.get(reference.get(f"{{{R[0]}}}id") or "")
                if target is not None:
                    carried[(reference.tag, reference.get(f"{{{W}}}type") or "default")] = target[1].casefold()
        if page is not None:
            page = page._replace(overflow=_header_overflow(package, properties, set(carried.values())))
            pages.append(page)
            for name in set(carried.values()):
                headers[name].append(page)
        blocks.update(dict.fromkeys(members, page))
        start = properties.find(f"{{{W}}}type")
        continued = start is not None and start.get(f"{{{W}}}val") in ("continuous", "nextColumn")
        if members and members[0].tag == f"{{{W}}}p" and (number == 0 or not continued):
            tops[members[0]] = _space_before(members[0])
    return _Layout(blocks, dict(headers), pages, tops)


def _vml_style(element: etree._Element | None) -> dict[str, str]:
    """The properties a VML element's ``style`` states, by their case-folded names."""
    found = {}
    for declaration in ("" if element is None else element.get("style") or "").split(";"):
        name, colon, value = declaration.partition(":")
        if colon:
            found[name.strip().casefold()] = value.strip().casefold()
    return found


def _vml_length(value: str | None) -> float | None:
    """One length a VML style states, in EMU, or None when it states none it can be read as."""
    match = _VML_LENGTH.fullmatch((value or "").strip())
    return None if match is None else float(match.group(1)) * _VML_UNIT_EMU[(match.group(2) or "").lower() or None]


def _vml_extent(element: etree._Element) -> tuple[float, float]:
    style = _vml_style(element)
    return _vml_length(style.get("width")) or 0.0, _vml_length(style.get("height")) or 0.0


class _Drawing(NamedTuple):
    """What one page-covering drawing shows: its size, the pictures it draws, its text and colours."""

    width: float
    height: float
    pictures: frozenset[str]
    text: str
    colors: frozenset[str]

    def same_as(self, other: _Drawing) -> bool:
        return (
            (self.pictures, self.text) == (other.pictures, other.text)
            and _same_colors(self.colors, other.colors)
            and abs(self.width - other.width) <= SAME_EXTENT_EMU
            and abs(self.height - other.height) <= SAME_EXTENT_EMU
        )


def _close_colors(first: str, second: str) -> bool:
    """Whether two colours :func:`_color_key` spelled are one, a colour two applications derive
    from a theme within :data:`.rules_common.TINTED_COLOR_CHANNEL_TOLERANCE` of itself."""
    if first == second:
        return True
    if not (_HEX_COLOR.fullmatch(first) and _HEX_COLOR.fullmatch(second)):
        return False
    return all(
        abs(int(first[start : start + 2], 16) - int(second[start : start + 2], 16)) <= TINTED_COLOR_CHANNEL_TOLERANCE
        for start in (0, 2, 4)
    )


def _same_colors(first: frozenset[str], second: frozenset[str]) -> bool:
    """Whether two drawings paint the same colours, each of either close to one of the other's."""
    return all(any(_close_colors(color, other) for other in second) for color in first) and all(
        any(_close_colors(color, other) for other in first) for color in second
    )


def _color_key(value: str) -> str:
    """One colour a drawing states, spelled as :class:`_Drawing` compares it.

    A colour is six upper-case hex digits whichever way it is written -- a DrawingML ``srgbClr``
    value, a preset name, a VML ``#rrggbb`` or ``#rgb`` with or without its trailing
    ``[index]``, a VML ``rgb(r, g, b)`` or colour name -- since LibreOffice rewrites a seed's VML
    shape as DrawingML on every save. Anything else (a scheme slot, a VML ``fill darken(...)``)
    is kept case-folded.
    """
    text = _VML_COLOR_INDEX.sub("", value).strip()
    hexadecimal = text.removeprefix("#")
    if re.fullmatch(r"[0-9A-Fa-f]{3}", hexadecimal) and text.startswith("#"):
        hexadecimal = "".join(digit * 2 for digit in hexadecimal)
    if re.fullmatch(r"[0-9A-Fa-f]{6}", hexadecimal):
        return hexadecimal.upper()
    if function := _VML_RGB_FUNCTION.fullmatch(text):
        return "".join(f"{min(255, int(channel)):02X}" for channel in function.groups())
    return preset_color_rgb(text) or text.casefold()


def _theme(package: _Package) -> etree._Element | None:
    """The theme part the main part relates to, which is the one its scheme colours are painted from."""
    main = _main_part(package)
    themes = [] if main is None else package.related(main, "theme")
    return package.parse(themes[0]) if themes else None


def _paint_colors(
    paint: etree._Element | None, theme: etree._Element | None, reference: etree._Element | None = None
) -> list[str]:
    """The colours one DrawingML fill choice paints, each as :func:`_color_key` spells it.

    A colour is resolved through ``theme`` with its transforms applied
    (:func:`.rules_common.drawing_color_rgb`), since LibreOffice writes a scheme colour that a
    style supplies out as the colour it paints. The placeholder colour (``phClr``) of a theme
    style entry is the colour of the style ``reference`` pointing at the entry, under the entry's
    own transforms. A colour that cannot be resolved is kept as it is stated.
    """
    if paint is None or etree.QName(paint).localname == "noFill":
        return []
    colors = []
    for color in paint.iter(*_DRAWINGML_COLORS):
        if color.tag == f"{{{A}}}schemeClr" and color.get("val") == "phClr":
            base = _paint_colors(reference, theme)[:1] if reference is not None and reference is not paint else []
            if base and _HEX_COLOR.fullmatch(base[0]):
                colors.append(drawing_color_transformed(base[0], color) or base[0])
            continue
        painted, _derived = drawing_color_rgb(color, theme)
        stated = color.get("lastClr") if color.tag == f"{{{A}}}sysClr" and color.get("lastClr") else color.get("val")
        colors.append(painted.upper() or _color_key(stated or ""))
    return colors


def _shape_colors(shape: etree._Element, properties: etree._Element, theme: etree._Element | None) -> list[str]:
    """The colours one DrawingML shape paints: its fill and its outline.

    Each is what the shape ``properties`` state, or where they state none, the theme entry the
    shape style's ``fillRef`` or ``lnRef`` points at -- the reference's own colour when there is
    no theme -- and none for a reference of 0. The style's ``fontRef`` and ``effectRef`` paint
    no fill or outline; LibreOffice writes the font reference's colour onto the text.
    """
    colors = []
    for fills, kinds, reference_name, entries in (
        (properties, WORD_DML_FILLS, "fillRef", "fillStyleLst"),
        (properties.find(f"{{{A}}}ln"), WORD_DML_LINE_FILLS, "lnRef", "lnStyleLst"),
    ):
        paint, reference = first_fill(fills, kinds), None
        if paint is None:
            index, reference = style_reference(shape, reference_name)
            entry = theme_format_entry(theme, entries, index) if index else None
            if entry is not None and reference_name == "lnRef":
                entry = first_fill(entry, kinds)
            paint = entry if entry is not None else reference if index else None
        colors.extend(_paint_colors(paint, theme, reference))
    return colors


def _vml_off(value: str | None) -> bool:
    return (value or "").strip().casefold() in ("f", "false", "0")


def _vml_painted_colors(node: etree._Element) -> tuple[str, ...]:
    """The colour attributes of one VML element that paint something.

    A shape whose outline or fill is switched off (``stroked="f"``, ``filled="f"``, or a
    ``v:stroke``/``v:fill`` child with ``on="f"``) does not draw that colour, and LibreOffice
    drops it when it rewrites the shape, so it is not part of what the drawing shows.
    """
    if node.tag in (f"{{{V}}}stroke", f"{{{V}}}fill"):
        return () if _vml_off(node.get("on")) else ("color", "color2")
    stroke, fill = node.find(f"{{{V}}}stroke"), node.find(f"{{{V}}}fill")
    shown = ["color", "color2"]
    if not (_vml_off(node.get("stroked")) or (stroke is not None and _vml_off(stroke.get("on")))):
        shown.append("strokecolor")
    if not (_vml_off(node.get("filled")) or (fill is not None and _vml_off(fill.get("on")))):
        shown.append("fillcolor")
    return tuple(shown)


def _drawing(package: _Package, story: _Story, element: etree._Element, width: float, height: float) -> _Drawing:
    """The drawing ``element`` of ``story`` as :class:`_Drawing` compares it.

    A picture is identified by its bytes (:func:`_pictures`), and the text is the one it shows
    (:func:`_text`), a watermark's WordArt string included. The colours of a DrawingML shape are
    the ones its fill and outline paint (:func:`_shape_colors`), and all colours are compared as
    :func:`_color_key` spells them, so the seed's VML shape and LibreOffice's DrawingML rewrite of
    it are one drawing.
    """
    theme = _theme(package)
    colors = set()
    for node in element.iter():
        if etree.QName(node).localname == "spPr" and not node.tag.startswith(f"{{{V}}}"):
            colors.update(_shape_colors(node.getparent(), node, theme))
        elif node.tag.startswith(f"{{{V}}}"):
            colors.update(_color_key(node.get(attribute)) for attribute in _vml_painted_colors(node) if node.get(attribute))
    return _Drawing(width, height, _pictures(package, story, element), _text(element), frozenset(colors))


def _pictures(package: _Package, story: _Story, element: etree._Element) -> frozenset[str]:
    """The pictures an object of ``story`` shows, each identified by its bytes rather than its
    part name, so a part that carries its own copy of the seed's image still shows the seed's
    picture."""
    relationships = package.relationships(story.name)
    pictures = set()
    for node in element.iter():
        for attribute, value in node.attrib.items():
            target = relationships.get(value) if attribute in _RELATIONSHIP_ATTRIBUTES else None
            if target is not None and target[0] == "image":
                pictures.add(hashlib.sha1(package.archive.read(target[1])).hexdigest())
    return frozenset(pictures)


def _covering_shapes(package: _Package) -> list[_Drawing]:
    """The header and footer drawings that sit behind the text and cover most of a page they are
    drawn on (:class:`_Layout`); an extent that is not a whole number of EMU is not read."""
    layout = _layout(package)
    covering = []
    for story in _stories(package)[1]:
        pages = layout.header_pages(story)
        taken: dict = {}
        for anchor in story.root.iter(f"{{{WP}}}anchor"):
            extent = anchor.find(f"{{{WP}}}extent")
            if extent is None or anchor.get("behindDoc") not in ("1", "true") or not _shown_in(anchor, "word", taken):
                continue
            shape_width, shape_height = _integer(extent.get("cx")), _integer(extent.get("cy"))
            if shape_width is not None and shape_height is not None and _covers(shape_width, shape_height, pages):
                covering.append(_drawing(package, story, anchor, shape_width, shape_height))
        for shape in story.root.iter(f"{{{V}}}shape", f"{{{V}}}rect", f"{{{V}}}roundrect"):
            if not (_vml_style(shape).get("z-index") or "").startswith("-") or not _shown_in(shape, "word", taken):
                continue
            shape_width, shape_height = _vml_extent(shape)
            if _covers(shape_width, shape_height, pages):
                covering.append(_drawing(package, story, shape, shape_width, shape_height))
    return covering


def _covers(width: float, height: float, pages: list[_Page]) -> bool:
    """Whether a drawing of this extent covers most of one of the pages it is drawn on."""
    return any(width >= PAGE_COVER * page.width and height >= PAGE_COVER * page.height for page in pages)


def _integer(value: str | None) -> int | None:
    try:
        return int(value or "")
    except ValueError:
        return None


class _Object(NamedTuple):
    """One drawn object: the part holding it, what it is -- its kind, text and pictures, which pair
    it with the seed's objects -- and why no one can see it, empty when it can be seen; its name
    and its place, which pair an object out of sight with one the seed kept out of sight
    (:func:`_same_object`); for a bare speck, its shape, which tells what it paints
    (:func:`_look`); and for a worksheet's object the cell its anchor starts in, which a save
    that redraws it in another form keeps."""

    story: _Story
    identity: tuple[str, str, frozenset[str]]
    unseen: str
    name: str = ""
    cell: tuple[int, int] | None = None
    place: tuple | None = None
    speck: etree._Element | None = None


def _kind(element: etree._Element) -> str:
    """What an object is for :class:`_Object`: a chart, a table, a SmartArt graphic, or another drawing.

    A Word shape is a drawing whether it is written in DrawingML or VML, since LibreOffice
    rewrites a VML shape as DrawingML on save; a picture is told by the pictures it shows. A
    SmartArt graphic shows text its graphic frame does not hold, from a part of its own."""
    for node in element.iter(f"{{{CHART}}}chart", f"{{{CHART_EX}}}chart", f"{{{A}}}tbl", f"{{{A}}}graphicData"):
        if node.tag == f"{{{A}}}tbl":
            return "table"
        if node.tag != f"{{{A}}}graphicData":
            return "chart"
        if node.get("uri") == DIAGRAM:
            return "diagram"
    return "drawing"


def _identity(package: _Package, story: _Story, element: etree._Element) -> tuple[str, str, frozenset[str]]:
    """What an object of ``story`` is, as :class:`_Object` pairs it: its kind, text and pictures."""
    return _kind(element), _text(element), _pictures(package, story, element)


def _too_small(
    width: float,
    height: float,
    identity: tuple[str, str, frozenset[str]],
    fits: tuple[bool, bool] | None,
    paints: Callable[[], bool],
) -> bool:
    """Whether an object of this drawn size and identity cannot be seen.

    A picture, a chart or a SmartArt graphic is drawn into its box, so one less than a millimetre
    across or down shows nothing of it. Word cuts a text box's text to the box unless the box
    grows to fit it, which ``fits`` tells across and down (:func:`_text_fits`), so text in a Word
    box less than a millimetre across or down that does not grow that way shows none of it; a
    slide's or worksheet's text (``fits`` None) runs on past its box, and a table's rows grow to
    their text, so these are unseen only less than a millimetre each way. A bare shape that small
    is a speck that still answers a rule reading a shape's fill or outline, unless it ``paints``
    neither, when it draws nothing at any size. A rule drawn a point high across the page shows,
    and so does a line or connector of no height.
    """
    kind, text, pictures = identity
    if pictures or kind in ("chart", "diagram"):
        return min(width, height) < MIN_VISIBLE_EMU
    if text or kind == "table":
        if fits is None:
            return max(width, height) < MIN_VISIBLE_EMU
        return (width < MIN_VISIBLE_EMU and not fits[0]) or (height < MIN_VISIBLE_EMU and not fits[1])
    return max(width, height) < MIN_VISIBLE_EMU and paints()


def _text_fits(shape: etree._Element | None) -> tuple[bool, bool]:
    """Whether a Word shape's text box grows to fit its text, across and down: down where its body
    states ``a:spAutoFit`` (VML ``mso-fit-shape-to-text``), and across as well where its text
    does not wrap (``wrap="none"``, ``mso-wrap-style:none``)."""
    if shape is None:
        return False, False
    if shape.tag.startswith(f"{{{V}}}"):
        box = shape.find(f"{{{V}}}textbox")
        style = {**_vml_style(shape), **_vml_style(box)}
        grows = box is not None and style.get("mso-fit-shape-to-text") in ("t", "true")
        return grows and style.get("mso-wrap-style") == "none", grows
    body = shape.find(f"{{{WPS}}}bodyPr")
    grows = body is not None and body.find(f"{{{A}}}spAutoFit") is not None
    return grows and body.get("wrap") == "none", grows


#: The fill choices of DrawingML shape properties and of an outline, by tag.
_FILL_TAGS = frozenset(f"{{{A}}}{local}" for local in WORD_DML_FILLS)
_LINE_FILL_TAGS = frozenset(f"{{{A}}}{local}" for local in WORD_DML_LINE_FILLS)


def _first_paint(holder: etree._Element | None, tags: frozenset[str]) -> etree._Element | None:
    """The fill choice an element states, of the ``tags`` given
    (:func:`.word_rules.drawing_picture.first_fill`)."""
    return None if holder is None else next((child for child in holder if child.tag in tags), None)


def _drawingml_paints(shape: etree._Element) -> bool:
    """Whether a DrawingML shape paints a fill or an outline: the one its shape properties state
    (:func:`.word_rules.drawing_picture.paint_shown`, a group's fill counting as one), else the
    one its style's ``fillRef`` or ``lnRef`` names when its ``idx`` is not 0."""
    properties = next(
        (node for node in shape if isinstance(node.tag, str) and etree.QName(node).localname == "spPr"), None
    )
    line = None if properties is None else properties.find(f"{{{A}}}ln")
    for holder, kinds, reference in ((properties, _FILL_TAGS, "fillRef"), (line, _LINE_FILL_TAGS, "lnRef")):
        paint = _first_paint(holder, kinds)
        if paint is not None:
            if paint_shown(paint):
                return True
        elif style_reference(shape, reference)[0]:
            return True
    return False


def _vml_paints(shape: etree._Element) -> bool:
    """Whether a VML shape paints a fill or an outline, as it does unless it turns them off
    (:func:`_vml_painted_colors`)."""
    shown = _vml_painted_colors(shape)
    return "fillcolor" in shown or "strokecolor" in shown


_SPECK = "drawn under 1 mm across"


def _speck(
    identity: tuple[str, str, frozenset[str]], unseen: str, shape: etree._Element | None
) -> etree._Element | None:
    """The shape of a bare speck (:attr:`_Object.speck`), None for any other object."""
    return shape if unseen == _SPECK and identity == ("drawing", "", frozenset()) else None


def _look(shape: etree._Element) -> tuple:
    """What a bare speck paints, which tells a dot of a pattern from a speck carrying something new:
    its geometry, the fill and outline it paints -- each as its shape properties state it or its
    style's reference names it -- and its outline's width and dash (a VML shape's type, colours and
    dash). Its size is left out, as LibreOffice rounds it on save."""
    if shape.tag.startswith(f"{{{V}}}"):
        stroke = shape.find(f"{{{V}}}stroke")
        return (
            etree.QName(shape).localname,
            shape.get("type"),
            _vml_painted_colors(shape),
            tuple(_color_key(shape.get(name) or "") for name in ("fillcolor", "strokecolor")),
            None if stroke is None else stroke.get("dashstyle"),
        )
    properties = next(
        (node for node in shape if isinstance(node.tag, str) and etree.QName(node).localname == "spPr"), None
    )
    line = None if properties is None else properties.find(f"{{{A}}}ln")
    geometry = None if properties is None else properties.find(f"{{{A}}}prstGeom")
    paints = []
    for holder, kinds, reference_name in ((properties, _FILL_TAGS, "fillRef"), (line, _LINE_FILL_TAGS, "lnRef")):
        paint = _first_paint(holder, kinds)
        if paint is None:
            index, reference = style_reference(shape, reference_name)
            paint = reference if index else None
        colors = () if paint is None else tuple(color.get("val") for color in paint.iter(*_DRAWINGML_COLORS))
        paints.append(None if paint is None else (etree.QName(paint).localname, colors))
    dash = None if line is None else line.find(f"{{{A}}}prstDash")
    return (
        None if geometry is None else geometry.get("prst"),
        *paints,
        None if line is None else line.get("w"),
        None if dash is None else dash.get("val"),
    )


def _turns(transform: etree._Element | None) -> bool:
    """Whether an ``a:xfrm`` turns what it places by other than a multiple of a half turn, which
    changes the box it is drawn in."""
    return transform is not None and bool((_integer(transform.get("rot")) or 0) % (180 * 60000))


def _rotation(transform: etree._Element | None) -> float:
    """How far an ``a:xfrm`` turns what it places, in degrees."""
    return (_integer(None if transform is None else transform.get("rot")) or 0) / 60000


def _sideways(turned: float) -> bool:
    """Whether a turn of this many degrees lays a box on its side, its width running down."""
    return 45 <= turned % 180 < 135


def _circle_spans(left: float, top: float, width: float, height: float) -> list[tuple[float, float]]:
    """The spans across and down of the circle around a box, which holds it however it is turned."""
    reach = math.hypot(width, height) / 2
    return [(left + width / 2 - reach, left + width / 2 + reach), (top + height / 2 - reach, top + height / 2 + reach)]


class _Site(NamedTuple):
    """Where a Word drawing is drawn: the pages it is drawn on, the spacing before the paragraph
    holding it when that paragraph opens its section's first page (None otherwise), and whether
    it stands in a text box or a table cell."""

    pages: list[_Page]
    lead: float | None
    in_box: bool
    in_cell: bool


def _word_objects(package: _Package, story: _Story, layout: _Layout) -> Iterator[_Object]:
    """The objects of one Word part, a group's members one by one, each with why no one can see it.

    A drawing of the body is drawn on its section's page, one of a header or footer on the page of
    every section showing that part (:class:`_Layout`). A DrawingML drawing is placed by its
    anchor (:func:`_drawingml_objects`), a VML one by its style (:func:`_vml_objects`).
    """
    for drawing in _shapes(story.root):
        ancestors = {ancestor.tag for ancestor in drawing.iterancestors()}
        site = _Site(
            layout.body_pages(drawing) if story.kind == _DOCUMENT else layout.header_pages(story),
            layout.page_top(drawing) if story.kind == _DOCUMENT else None,
            f"{{{W}}}txbxContent" in ancestors,
            f"{{{W}}}tc" in ancestors,
        )
        if drawing.tag == f"{{{W}}}drawing":
            yield from _drawingml_objects(package, story, drawing, site)
        else:
            yield from _vml_objects(package, story, drawing, site)


def _drawingml_objects(package: _Package, story: _Story, drawing: etree._Element, site: _Site) -> Iterator[_Object]:
    """The objects one ``w:drawing`` draws (:func:`_word_objects`), each with why no one can see it.

    A drawing is sized by its ``wp:extent`` (:func:`_too_small`). An anchor draws its drawing from
    the point its ``wp:simplePos`` (when ``simplePos`` is on) or its ``wp:positionH`` and
    ``wp:positionV`` offsets give, over its extent widened by its ``wp:effectExtent`` -- by the
    circle around that extent when the drawing is turned, which holds it at any angle. It lies off
    the page when that draws it wholly beyond an edge of every page it is drawn on
    (:func:`_off_page`). An offset given by alignment draws the drawing on the page, and so does
    LibreOffice draw an anchor that lets text wrap round it (:data:`_DML_WRAPPED`), at the page's
    edge, so only one wrapping none can lie off it. A drawing in a text box, or in a table cell where
    it is laid out in the cell (``layoutInCell``, on unless turned off), measures from the box or
    cell. A hidden drawing (``wp:docPr@hidden``) shows nothing.

    A group (``wpg:wgp``), its box placed at the anchor, or a drawing canvas (``wpc:wpc``) draws its
    members where it maps them (:func:`_drawn_box`), and each is judged by its own box; a group
    whose box is not its extent is judged whole.
    """
    frame = next((child for child in drawing if child.tag in (f"{{{WP}}}inline", f"{{{WP}}}anchor")), None)
    if frame is None:
        yield _Object(story, _identity(package, story, drawing), "")
        return
    properties = frame.find(f"{{{WP}}}docPr")
    name = "" if properties is None else properties.get("name") or ""
    hidden = properties is not None and properties.get("hidden") in ("1", "true")
    extent = frame.find(f"{{{WP}}}extent")
    width, height = (None, None) if extent is None else (_integer(extent.get("cx")), _integer(extent.get("cy")))
    positions: list[tuple[float | None, str]] | None = None
    place: tuple = ("inline",)
    if frame.tag == f"{{{WP}}}anchor":
        if frame.get("simplePos") in ("1", "true"):
            point = frame.find(f"{{{WP}}}simplePos")
            stated = [(None if point is None else _integer(point.get(axis)), "page") for axis in ("x", "y")]
        else:
            stated = []
            for axis in ("positionH", "positionV"):
                position = frame.find(f"{{{WP}}}{axis}")
                offset = None if position is None else position.find(f"{{{WP}}}posOffset")
                relative = "" if position is None else position.get("relativeFrom") or ""
                stated.append((None if offset is None else _integer((offset.text or "").strip()), relative))
        place = tuple(value for pair in stated for value in pair)
        if not any(frame.find(f"{{{WP}}}{wrap}") is not None for wrap in _DML_WRAPPED):
            positions = stated
    boxed = site.in_box or (site.in_cell and frame.get("layoutInCell") not in ("0", "false"))
    data = frame.find(f"{{{A}}}graphic/{{{A}}}graphicData")
    container = next(
        (
            child
            for child in (() if data is None else data)
            if isinstance(child.tag, str) and etree.QName(child).localname in ("wgp", "wpc")
        ),
        None,
    )
    if container is not None and width is not None and height is not None:
        canvas = etree.QName(container).localname == "wpc"
        transform = None if canvas else _own_transform(container)
        box = _transform_box(transform)
        if canvas or (box is not None and max(abs(box[1][0] - width), abs(box[1][1] - height)) <= SAME_EXTENT_EMU):
            for member in _members(container, "word"):
                element = member.element
                identity = _identity(package, story, element)
                unseen, member_place, speck = "hidden" if hidden or member.hidden else "", None, None
                member_box = _transform_box(member.transform)
                if member_box is not None:
                    (x, y), (cx, cy) = member_box
                    groups = member.groups if canvas else (transform, *member.groups)
                    rectangle, turned, swept = _drawn_box(
                        (float(x), float(y), float(cx), float(cy)),
                        _rotation(member.transform),
                        groups,
                        None if canvas else (0, 0),
                    )
                    left, top, cx, cy = rectangle
                    member_place = (*place, round(left), round(top))
                    if unseen:
                        pass
                    elif _too_small(
                        cx, cy, identity, _text_fits(element), lambda shape=element: _drawingml_paints(shape)
                    ):
                        unseen = _SPECK
                    elif positions is not None:
                        spans = [(left, left + cx), (top, top + cy)]
                        if swept or turned % 180:
                            spans = _circle_spans(left, top, cx, cy)
                        if _off_page(positions, spans, site.pages, boxed, site.lead):
                            unseen = "anchored off the page"
                    speck = _speck(identity, unseen, element)
                yield _Object(story, identity, unseen, member.name, None, member_place, speck)
            return
    identity = _identity(package, story, drawing)
    shape = next(drawing.iter(f"{{{WPS}}}wsp"), None)
    unseen = ""
    if hidden:
        unseen = "hidden"
    elif width is None or height is None:
        pass
    elif _too_small(width, height, identity, _text_fits(shape), lambda: shape is not None and _drawingml_paints(shape)):
        unseen = _SPECK
    elif positions is not None:
        effect = frame.find(f"{{{WP}}}effectExtent")
        grown = [0 if effect is None else max(0, _integer(effect.get(side)) or 0) for side in ("l", "t", "r", "b")]
        spans = [(-grown[0], width + grown[2]), (-grown[1], height + grown[3])]
        if _turns(frame.find(f".//{{{A}}}xfrm")):
            circle = _circle_spans(0, 0, width, height)
            spans = [(min(start, low), max(end, high)) for (start, end), (low, high) in zip(spans, circle, strict=True)]
        if _off_page(positions, spans, site.pages, boxed, site.lead):
            unseen = "anchored off the page"
    yield _Object(story, identity, unseen, name, None, place, _speck(identity, unseen, shape))


def _vml_objects(package: _Package, story: _Story, drawing: etree._Element, site: _Site) -> Iterator[_Object]:
    """The objects one ``w:pict`` draws (:func:`_word_objects`), each with why no one can see it.

    A VML shape is sized by the width and height its style states, judged too small only when it
    states both (:func:`_too_small`). One placed with ``position:absolute`` is drawn from its
    ``margin-left`` and ``margin-top`` (plus any ``left`` and ``top``), measured from the frames
    its ``mso-position-horizontal-relative`` and ``mso-position-vertical-relative`` name -- the
    column and the paragraph when it names none -- unless ``mso-position-horizontal`` or
    ``mso-position-vertical`` aligns it instead, or it lets text wrap round it (``w10:wrap``,
    :data:`_DML_WRAPPED`), which LibreOffice draws on the page at its edge. A ``rotation`` turns it
    within the circle around its box. In a table cell it measures from the cell unless
    ``o:allowincell`` is off. A group (``v:group``) draws its members where it maps them
    (:func:`_vml_members`), each judged by its own box -- off the page only where Word, which
    mirrors a flipped group, and LibreOffice, which does not, both draw it off. A hidden shape
    (``visibility:hidden``, ``display:none``) shows nothing.
    """
    shape = next(
        (child for child in drawing if child.tag.startswith(f"{{{V}}}") and child.tag != f"{{{V}}}shapetype"), None
    )
    if shape is None:
        yield _Object(story, _identity(package, story, drawing), "")
        return
    style = _vml_style(shape)
    hidden = style.get("visibility") == "hidden" or style.get("display") == "none"
    width, height = _vml_length(style.get("width")), _vml_length(style.get("height"))
    stated = []
    for axis, (direction, names) in enumerate((("horizontal", ("margin-left", "left")), ("vertical", ("margin-top", "top")))):
        lengths = [_vml_length(style.get(name, "0")) for name in names]
        aligned = style.get(f"mso-position-{direction}", "absolute") != "absolute"
        frame = _VML_FRAMES[axis].get(style.get(f"mso-position-{direction}-relative", "text"), "")
        stated.append((None if aligned or None in lengths else sum(lengths), frame))
    absolute = style.get("position") == "absolute"
    wrap = shape.find(f"{{{W10}}}wrap")
    wrapped = wrap is not None and (wrap.get("type") or "").casefold() in _VML_WRAPPED
    positions = stated if absolute and not wrapped else None
    place = tuple(value for pair in stated for value in pair) if absolute else ("inline",)
    boxed = site.in_box or (site.in_cell and not _vml_off(shape.get(f"{{{O}}}allowincell")))
    if shape.tag == f"{{{V}}}group" and width is not None and height is not None:
        angle, box = _vml_angle(style.get("rotation")), (0.0, 0.0, width, height)
        for mirrored, unmirrored in zip(
            _vml_members(shape, box, angle, hidden, True), _vml_members(shape, box, angle, hidden, False), strict=True
        ):
            element, rectangle, turned, concealed = mirrored
            identity = _identity(package, story, element)
            unseen, member_place, speck = "hidden" if concealed else "", None, None
            if rectangle is not None and unmirrored[1] is not None:
                left, top, cx, cy = rectangle
                member_place = (*place, round(left), round(top))
                if unseen:
                    pass
                elif _too_small(cx, cy, identity, _text_fits(element), lambda shape=element: _vml_paints(shape)):
                    unseen = _SPECK
                elif positions is not None:
                    reaches = [
                        _circle_spans(*placed)
                        if turned is None or turned % 180
                        else [(placed[0], placed[0] + placed[2]), (placed[1], placed[1] + placed[3])]
                        for placed in (rectangle, unmirrored[1])
                    ]
                    spans = [
                        (min(one[0], other[0]), max(one[1], other[1])) for one, other in zip(*reaches, strict=True)
                    ]
                    if _off_page(positions, spans, site.pages, boxed, site.lead):
                        unseen = "anchored off the page"
                speck = _speck(identity, unseen, element)
            yield _Object(story, identity, unseen, element.get("id") or "", None, member_place, speck)
        return
    identity = _identity(package, story, drawing)
    unseen = ""
    if hidden:
        unseen = "hidden"
    elif width is None or height is None:
        pass
    elif _too_small(width, height, identity, _text_fits(shape), lambda: _vml_paints(shape)):
        unseen = _SPECK
    elif positions is not None:
        spans = [(0.0, width), (0.0, height)]
        if _vml_turns(style.get("rotation")):
            spans = _circle_spans(0.0, 0.0, width, height)
        if _off_page(positions, spans, site.pages, boxed, site.lead):
            unseen = "anchored off the page"
    speck = _speck(identity, unseen, shape)
    yield _Object(story, identity, unseen, shape.get("id") or "", None, place, speck)


def _vml_numbers(value: str | None, default: tuple[float, float]) -> tuple[float, float]:
    """The two numbers a VML ``coordorigin`` or ``coordsize`` states, each its default when unstated."""
    parts = (value or "").split(",")
    found = []
    for index, fallback in enumerate(default):
        match = _VML_LENGTH.fullmatch(parts[index].strip()) if index < len(parts) else None
        found.append(float(match.group(1)) if match else fallback)
    return found[0], found[1]


def _vml_number(value: str | None) -> float | None:
    """One coordinate a VML group's member states in the group's child space, a bare number."""
    match = _VML_LENGTH.fullmatch((value or "").strip())
    return None if match is None else float(match.group(1))


def _vml_angle(rotation: str | None) -> float | None:
    """How far a VML ``rotation`` turns a shape, in degrees -- in 65536ths of one with an ``fd``
    suffix -- or None when it cannot be read."""
    text = (rotation or "0").strip()
    try:
        return float(text.removesuffix("fd")) / (65536 if text.endswith("fd") else 1)
    except ValueError:
        return None


def _vml_members(
    group: etree._Element, box: tuple[float, float, float, float], turned: float | None, hidden: bool, flips: bool
) -> Iterator[tuple[etree._Element, tuple[float, float, float, float] | None, float | None, bool]]:
    """The shapes a VML group draws, an inner group's members one by one: each with the box it is
    drawn in, relative to where the outermost group is placed (None when its style does not state
    it); how far it is turned, in degrees (None when that cannot be read); and whether it or a
    group holding it is hidden.

    ``box`` is where ``group`` is drawn and ``turned`` how far it is turned. Its ``coordorigin``
    (0,0 unless stated) and ``coordsize`` (1000 by 1000 unless stated) give the child space mapped
    onto the box, in which a member's ``left`` and ``top`` (or ``margin-left`` and ``margin-top``),
    ``width`` and ``height`` are stated. A group turns its members' centres about its own by its
    ``rotation``, and with ``flips`` mirrors them about it where it is flipped (``flip``), as Word
    draws it; LibreOffice draws a flipped group's members unmirrored.
    """
    origin = _vml_numbers(group.get("coordorigin"), (0.0, 0.0))
    size = _vml_numbers(group.get("coordsize"), (1000.0, 1000.0))
    left, top, width, height = box
    scale_x, scale_y = (extent / span if span else 1.0 for extent, span in zip((width, height), size, strict=True))
    flip = _vml_style(group).get("flip", "")
    angle = math.radians(turned or 0.0)
    for child in group:
        if not isinstance(child.tag, str) or not child.tag.startswith(f"{{{V}}}") or child.tag == f"{{{V}}}shapetype":
            continue
        style = _vml_style(child)
        concealed = hidden or style.get("visibility") == "hidden" or style.get("display") == "none"
        own = _vml_angle(style.get("rotation"))
        member_turned = None if turned is None or own is None else turned + own
        x = sum(_vml_number(style.get(name)) or 0.0 for name in ("left", "margin-left"))
        y = sum(_vml_number(style.get(name)) or 0.0 for name in ("top", "margin-top"))
        cx, cy = _vml_number(style.get("width")), _vml_number(style.get("height"))
        if cx is None or cy is None:
            if child.tag != f"{{{V}}}group":
                yield child, None, member_turned, concealed
            continue
        member_width, member_height = abs(cx) * scale_x, abs(cy) * scale_y
        centre_x = left + (x + cx / 2 - origin[0]) * scale_x
        centre_y = top + (y + cy / 2 - origin[1]) * scale_y
        group_x, group_y = left + width / 2, top + height / 2
        if flips and "x" in flip:
            centre_x = 2 * group_x - centre_x
        if flips and "y" in flip:
            centre_y = 2 * group_y - centre_y
        across, down = centre_x - group_x, centre_y - group_y
        centre_x = group_x + across * math.cos(angle) - down * math.sin(angle)
        centre_y = group_y + across * math.sin(angle) + down * math.cos(angle)
        rectangle = (centre_x - member_width / 2, centre_y - member_height / 2, member_width, member_height)
        if child.tag == f"{{{V}}}group":
            yield from _vml_members(child, rectangle, member_turned, concealed, flips)
        else:
            yield child, rectangle, member_turned, concealed


def _vml_turns(rotation: str | None) -> bool:
    """Whether a VML ``rotation`` turns a shape by other than a multiple of a half turn; one that
    cannot be read is taken to (:func:`_vml_angle`)."""
    angle = _vml_angle(rotation)
    return angle is None or bool(angle % 180)


def _frame_origin(page: _Page, axis: int, relative: str, boxed: bool, lead: float | None = None) -> tuple[float, float]:
    """The nearest and farthest a Word anchor's frame can start from the page's edge on one axis
    (0 across, 1 down), ``relative`` being its ``relativeFrom``.

    The page and the margin area at its near edge start at the edge. A margin starts at the
    narrower or the wider margin, plus the gutter, since mirrored margins swap them on even
    pages; the far margin area ends at the page's far edge; a column starts anywhere across the
    text; the inside or outside margin area is the near or far one by the page. Down the page the
    text's top margin moves down only as far as a header can push the text
    (:attr:`_Page.overflow`), and so does a paragraph opening a section's first page, by the
    spacing ``lead`` it states before itself as well. Any other paragraph, a line or a character
    can be anywhere on the page, and so can every frame of a drawing measured from a table cell or
    a text box (``boxed``), or on a page whose margins are not all stated.
    """
    extent = page.width if axis == 0 else page.height
    if relative in ("page", "leftMargin" if axis == 0 else "topMargin") and not boxed:
        return 0.0, 0.0
    if boxed or page.margins is None:
        return 0.0, float(extent)
    left, right, top, bottom, gutter = page.margins
    if axis == 0:
        near, far = min(left, right), max(left, right) + gutter
        ranges = {
            "margin": (near, far),
            "column": (near, extent - near),
            "rightMargin": (extent - far, extent - near),
            "insideMargin": (0, extent - near),
            "outsideMargin": (0, extent - near),
        }
    else:
        text_top = top + gutter + page.overflow
        ranges = {
            "margin": (top, text_top),
            "bottomMargin": (top, extent - bottom),
            "insideMargin": (0, extent - bottom),
            "outsideMargin": (0, extent - bottom),
        }
        if lead is not None:
            ranges["paragraph"] = (top, text_top + lead)
    low, high = ranges.get(relative, (0, extent))
    return float(low), float(max(low, high))


def _off_page(
    positions: list[tuple[float | None, str]],
    spans: list[tuple[float, float]],
    pages: list[_Page],
    boxed: bool,
    lead: float | None = None,
) -> bool:
    """Whether a Word drawing lies wholly beyond an edge of every page in ``pages``.

    ``positions`` holds, across and down, the offset the drawing is placed at (None when it is
    aligned or states none) and the frame it is measured from; ``spans`` how far before and past
    that point it draws. On an axis the drawing is beyond the near edge when it ends there
    however far along the page its frame starts, and beyond the far edge when it starts there
    however near its frame starts (:func:`_frame_origin`, ``boxed`` and ``lead`` passed on), so a
    layout this cannot tell never puts a drawing out of sight that the page shows. A drawing of
    no extent on an axis -- a line -- lying on the edge is drawn on the page.
    """
    if not pages:
        return False
    for page in pages:
        beyond = False
        for axis, ((offset, relative), (start, end)) in enumerate(zip(positions, spans)):
            if offset is None:
                continue
            low, high = _frame_origin(page, axis, relative, boxed, lead)
            limit = page.width if axis == 0 else page.height
            nearest, farthest = high + offset + end, low + offset + start
            if end > start:
                beyond = beyond or nearest <= 0 or farthest >= limit
            else:
                beyond = beyond or nearest < 0 or farthest > limit
        if not beyond:
            return False
    return True


def _slide_size_emu(package: _Package) -> tuple[int, int] | None:
    main = _main_part(package)
    root = None if main is None else package.parse(main)
    size = None if root is None or root.tag != f"{{{P}}}presentation" else root.find(f"{{{P}}}sldSz")
    width, height = (None, None) if size is None else (_integer(size.get("cx")), _integer(size.get("cy")))
    return (width, height) if width and height else None


class _Member(NamedTuple):
    """One object a slide's shape tree or a Word group draws: the object, the ``a:xfrm`` placing
    it, those of the groups holding it (outermost first), whether it or a group holding it is
    hidden (``cNvPr@hidden``), and its name."""

    element: etree._Element
    transform: etree._Element | None
    groups: tuple[etree._Element | None, ...]
    hidden: bool
    name: str


def _names(element: etree._Element) -> etree._Element | None:
    """An object's or group's ``cNvPr``: its own child, or its non-visual properties' child."""
    for node in element:
        if not isinstance(node.tag, str):
            continue
        local = etree.QName(node).localname
        if local == "cNvPr":
            return node
        if local.startswith("nv"):
            return next(
                (child for child in node if isinstance(child.tag, str) and etree.QName(child).localname == "cNvPr"),
                None,
            )
    return None


def _own_transform(element: etree._Element) -> etree._Element | None:
    """The ``a:xfrm`` placing an object or a group: its shape or group properties', or a graphic frame's own."""
    for node in element:
        if not isinstance(node.tag, str):
            continue
        local = etree.QName(node).localname
        if local in ("spPr", "grpSpPr"):
            return node.find(f"{{{A}}}xfrm")
        if local == "xfrm":
            return node
    return None


def _members(
    tree: etree._Element, application: str, groups: tuple[etree._Element | None, ...] = (), hidden: bool = False
) -> Iterator[_Member]:
    """The objects ``tree`` -- a slide's shape tree or a Word group -- draws, a group's members one
    by one (:class:`_Member`); of an ``mc:AlternateContent``, the objects of the branch shown
    (:func:`_shown_branches`)."""
    for child in tree:
        if child.tag == f"{{{MC}}}AlternateContent":
            for branch in _shown_branches(child, application):
                yield from _members(branch, application, groups, hidden)
            continue
        if not isinstance(child.tag, str):
            continue
        local = etree.QName(child).localname
        if local not in _DRAWN_OBJECTS and local not in _GROUPS:
            continue
        names = _names(child)
        concealed = hidden or (names is not None and names.get("hidden") in ("1", "true"))
        transform = _own_transform(child)
        if local in _GROUPS:
            yield from _members(child, application, (*groups, transform), concealed)
        else:
            yield _Member(child, transform, groups, concealed, "" if names is None else names.get("name") or "")


def _stroke(element: etree._Element) -> float:
    """The width of the outline an object's shape properties state (``a:ln@w``), 0 when they state none."""
    properties = next(
        (node for node in element if isinstance(node.tag, str) and etree.QName(node).localname == "spPr"), None
    )
    line = None if properties is None else properties.find(f"{{{A}}}ln")
    return float(_integer(None if line is None else line.get("w")) or 0)


def _slide_objects(package: _Package, story: _Story, slide: tuple[int, int] | None) -> Iterator[_Object]:
    """The objects of one slide -- shapes, pictures, connectors and graphic frames, a group's
    members one by one (:func:`_members`) -- each with why no one can see it.

    Each is placed by its own transform, a group's member through each enclosing group's mapping
    of its child space (:func:`_drawn_box`), and is too small (:func:`_too_small`) or off the
    slide (:func:`_outside`) by its box there. A table is drawn at least as large as its grid
    columns and row heights, however small its frame. A rotated object lies off the slide by the
    box its rotation sweeps, and a member of a group turned by other than a half turn by the
    circle around its box, which holds it however the turns compose. An object stating no
    transform, a placeholder taking its layout's, is not judged; a hidden object (``cNvPr@hidden``,
    which hides a group's members too) shows nothing.
    """
    tree = story.root.find(f"{{{P}}}cSld/{{{P}}}spTree")
    for member in () if tree is None else _members(tree, "powerpoint"):
        child = member.element
        identity = _identity(package, story, child)
        box = _transform_box(member.transform)
        unseen, place, speck = "hidden" if member.hidden else "", None, None
        if box is not None:
            (left, top), (width, height) = box
            table = child.find(f"{{{A}}}graphic/{{{A}}}graphicData/{{{A}}}tbl")
            if table is not None:
                width = max(width, sum(_integer(column.get("w")) or 0 for column in table.iter(f"{{{A}}}gridCol")))
                height = max(height, sum(_integer(row.get("h")) or 0 for row in table.iter(f"{{{A}}}tr")))
            rectangle, turned, swept = _drawn_box(
                (float(left), float(top), float(width), float(height)), _rotation(member.transform), member.groups
            )
            left, top, width, height = rectangle
            place = (round(left), round(top))
            if unseen:
                pass
            elif _too_small(width, height, identity, None, lambda child=child: _drawingml_paints(child)):
                unseen = _SPECK
            elif slide is not None and _outside(left, top, width, height, turned, slide, swept, _stroke(child)):
                unseen = "off the slide"
            speck = _speck(identity, unseen, child)
        yield _Object(story, identity, unseen, member.name, None, place, speck)


def _transform_box(transform: etree._Element | None) -> tuple[tuple[int, int], tuple[int, int]] | None:
    """The offset and extent one ``xfrm`` states, or None when it states neither in full."""
    offset = None if transform is None else transform.find(f"{{{A}}}off")
    extent = None if transform is None else transform.find(f"{{{A}}}ext")
    if offset is None or extent is None:
        return None
    values = [_integer(offset.get(name)) for name in ("x", "y")] + [_integer(extent.get(name)) for name in ("cx", "cy")]
    if None in values:
        return None
    left, top, width, height = values
    return (left, top), (width, height)


def _transform_child_space(transform: etree._Element) -> tuple[tuple[int, int], tuple[int, int]]:
    """The origin and extent of a group's child space, its own box when it states none."""
    offset, extent = transform.find(f"{{{A}}}chOff"), transform.find(f"{{{A}}}chExt")
    box = _transform_box(transform)
    origin = (_integer(offset.get("x")) or 0, _integer(offset.get("y")) or 0) if offset is not None else box[0]
    span = (_integer(extent.get("cx")) or 0, _integer(extent.get("cy")) or 0) if extent is not None else box[1]
    return origin, span


class _Frame(NamedTuple):
    """Where a group draws its child space: the centre and size of its box as drawn, how far that
    box is turned (degrees) and whether it is mirrored, and the origin and extent of its child space."""

    centre: tuple[float, float]
    size: tuple[float, float]
    turned: float
    mirrored: bool
    child_origin: tuple[float, float]
    child_span: tuple[float, float]


def _in_frame(
    frame: _Frame | None, box: tuple[float, float, float, float], turned: float
) -> tuple[tuple[float, float], tuple[float, float], float, bool]:
    """Where a box stated in ``frame``'s child space (or on the slide or page, for None), turned there
    by ``turned`` degrees, is drawn: its centre, its size, how far it is turned and whether it is
    mirrored.

    The frame scales its child space onto its box as drawn, moving the box's centre, and turns and
    mirrors the centre with it. The box's own sides are scaled in its own frame, so one laid on its
    side (:func:`_sideways`) takes the scale down along its width and the scale across along its
    height, as PowerPoint and LibreOffice keep a turned member a rectangle; a mirrored frame turns
    it the other way.
    """
    left, top, width, height = box
    if frame is None:
        return (left + width / 2, top + height / 2), (width, height), turned, False
    scale_x, scale_y = (size / span if span else 1.0 for size, span in zip(frame.size, frame.child_span, strict=True))
    across = (left + width / 2 - frame.child_origin[0] - frame.child_span[0] / 2) * scale_x
    down = (top + height / 2 - frame.child_origin[1] - frame.child_span[1] / 2) * scale_y
    if frame.mirrored:
        across = -across
    angle = math.radians(frame.turned)
    centre = (
        frame.centre[0] + across * math.cos(angle) - down * math.sin(angle),
        frame.centre[1] + across * math.sin(angle) + down * math.cos(angle),
    )
    size = (width * scale_y, height * scale_x) if _sideways(turned) else (width * scale_x, height * scale_y)
    return centre, size, frame.turned + (-turned if frame.mirrored else turned), frame.mirrored


def _drawn_box(
    rectangle: tuple[float, float, float, float],
    turned: float,
    groups: tuple[etree._Element | None, ...],
    origin: tuple[float, float] | None = None,
) -> tuple[tuple[float, float, float, float], float, bool]:
    """Where a rectangle stated in the child space of the innermost of ``groups`` (outermost first),
    turned there by ``turned`` degrees, is drawn: the rectangle, how far it is turned, and whether
    a group turns it by other than a half turn.

    Groups are resolved from the outermost in, as LibreOffice draws them: each group's box is drawn
    where the groups holding it put it (:func:`_in_frame`) -- the outermost at ``origin`` rather
    than at its own offset where something else places it, as a Word drawing's anchor places its
    group -- then mirrored about its centre where it is flipped, and its child space is scaled onto
    the box so drawn. So a group turned within a group scaled more one way than the other is
    scaled first and turned within its scaled box. A group stating no box of its own draws its
    members where they say, as LibreOffice draws it.
    """
    frame: _Frame | None = None
    swept = False
    for depth, transform in enumerate(groups):
        box = _transform_box(transform)
        if box is None:
            continue
        (left, top), (width, height) = box
        if depth == 0 and origin is not None:
            left, top = origin
        centre, size, angle, mirrored = _in_frame(frame, (left, top, width, height), _rotation(transform))
        if transform.get("flipH") in ("1", "true"):
            mirrored = not mirrored
        if transform.get("flipV") in ("1", "true"):
            mirrored, angle = not mirrored, angle + 180
        swept = swept or _turns(transform)
        child_origin, span = _transform_child_space(transform)
        frame = _Frame(centre, size, angle, mirrored, child_origin, span)
    centre, size, angle, _mirrored = _in_frame(frame, rectangle, turned)
    return (centre[0] - size[0] / 2, centre[1] - size[1] / 2, size[0], size[1]), angle, swept


def _beyond(start: float, length: float, limit: float) -> bool:
    """Whether a span of ``length`` from ``start`` lies wholly before 0 or past ``limit``; one of
    no length lying on either edge does not."""
    if length > 0:
        return start + length <= 0 or start >= limit
    return start < 0 or start > limit


def _outside(
    left: float,
    top: float,
    width: float,
    height: float,
    turned: float,
    slide: tuple[int, int],
    swept: bool = False,
    stroke: float = 0.0,
) -> bool:
    """Whether a box, turned by ``turned`` degrees about its centre, lies wholly outside the slide;
    with ``swept``, whether the circle around it does. Its outline, ``stroke`` wide, is drawn half
    outside the box, and a box of no height or width on the slide's edge -- a line along it -- is
    drawn on the slide (:func:`_beyond`)."""
    if swept:
        reach = math.hypot(width, height) / 2
        left, top = left + width / 2 - reach, top + height / 2 - reach
        turned_width = turned_height = 2 * reach
    else:
        angle = math.radians(turned)
        turned_width = abs(width * math.cos(angle)) + abs(height * math.sin(angle))
        turned_height = abs(width * math.sin(angle)) + abs(height * math.cos(angle))
        left, top = left + (width - turned_width) / 2, top + (height - turned_height) / 2
    left, top = left - stroke / 2, top - stroke / 2
    return _beyond(left, turned_width + stroke, slide[0]) or _beyond(top, turned_height + stroke, slide[1])


#: The objects a worksheet drawing's anchor holds.
_SHEET_OBJECTS = frozenset(f"{{{XDR}}}{local}" for local in ("sp", "pic", "cxnSp", "graphicFrame", "grpSp", "contentPart"))
_SHEET_ANCHORS = frozenset(f"{{{XDR}}}{local}" for local in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"))


def _sheet_stories(package: _Package) -> list[tuple[_Story, etree._Element]]:
    """The drawing each worksheet shows, as a part of its own, with the worksheet's root.

    A worksheet shows the drawing its ``drawing`` element names by relationship id. A chart
    sheet's chart is drawn to fill the window whatever its anchor says, and is not read.
    """
    main = _main_part(package)
    root = None if main is None else package.parse(main)
    if root is None or root.tag != f"{{{SML}}}workbook":
        return []
    relationships = package.relationships(main)
    stories = []
    for sheet in root.iter(f"{{{SML}}}sheet"):
        target = relationships.get(sheet.get(f"{{{R[0]}}}id") or "")
        sheet_root = None if target is None or target[0] != "worksheet" else package.parse(target[1])
        holder = None if sheet_root is None else sheet_root.find(f"{{{SML}}}drawing")
        drawing = None if holder is None else package.relationships(target[1]).get(holder.get(f"{{{R[0]}}}id") or "")
        drawing_root = None if drawing is None else package.parse(drawing[1])
        if drawing_root is not None:
            stories.append((_Story(_SHEET_KIND, drawing[1], drawing_root, (sheet.get("name") or "").casefold()), sheet_root))
    return stories


def _sheet_names(package: _Package) -> frozenset[str]:
    """The case-folded names of a workbook's sheets."""
    main = _main_part(package)
    root = None if main is None else package.parse(main)
    if root is None or root.tag != f"{{{SML}}}workbook":
        return frozenset()
    return frozenset((sheet.get("name") or "").casefold() for sheet in root.iter(f"{{{SML}}}sheet"))


def _shown_branches(alternate: etree._Element, application: str) -> list[etree._Element]:
    """The branches of an ``mc:AlternateContent`` whose objects are judged: the one the document shows
    (:func:`~.ooxml.mce_taken_branch`), or every branch where Office and LibreOffice show different ones."""
    try:
        branch = mce_taken_branch(alternate, application)
    except UnreadableDocument:
        return [branch for branch in alternate if isinstance(branch.tag, str)]
    return [] if branch is None else [branch]


def _taken(element: etree._Element) -> Iterator[etree._Element]:
    """The children of an element, those of an ``mc:AlternateContent`` taken from the branch Excel shows."""
    for child in element:
        if child.tag == f"{{{MC}}}AlternateContent":
            for branch in _shown_branches(child, "excel"):
                yield from _taken(branch)
        else:
            yield child


def _grid_edge(sizes: dict[int, int], default: int, index: int) -> int:
    """How far the near edge of zero-based column or row ``index`` lies from the sheet's corner."""
    return default * index + sum(size - default for at, size in sizes.items() if at < index)


def _anchor_box(anchor: etree._Element, grid: SheetGrid) -> tuple[float, float, float, float] | None:
    """The box a worksheet drawing's anchor draws its object in, in EMU from the sheet's corner.

    A corner is its column's and row's near edge plus its offsets, a hidden column or row taking
    no room (:class:`.excel_rules.drawing_misc.SheetGrid`). A two-cell anchor spans its two
    corners, a one-cell anchor its corner and extent, an absolute anchor its position and extent.
    None when the anchor states its box incompletely or inside out.
    """
    def corner(name: str) -> tuple[int, int] | None:
        node = anchor.find(f"{{{XDR}}}{name}")
        values = [None if node is None else _integer(node.findtext(f"{{{XDR}}}{part}")) for part in ("col", "colOff", "row", "rowOff")]
        if None in values or values[0] < 0 or values[2] < 0:
            return None
        column, column_offset, row, row_offset = values
        return (
            _grid_edge(grid.columns, grid.default_column, column) + column_offset,
            _grid_edge(grid.rows, grid.default_row, row) + row_offset,
        )

    kind = etree.QName(anchor).localname
    if kind == "twoCellAnchor":
        start, end = corner("from"), corner("to")
        size = None if start is None or end is None else (end[0] - start[0], end[1] - start[1])
    else:
        if kind == "oneCellAnchor":
            start = corner("from")
        else:
            position = anchor.find(f"{{{XDR}}}pos")
            start = None if position is None else (_integer(position.get("x")), _integer(position.get("y")))
        extent = anchor.find(f"{{{XDR}}}ext")
        size = None if extent is None else (_integer(extent.get("cx")), _integer(extent.get("cy")))
    if start is None or size is None or None in (*start, *size) or min(size) < 0:
        return None
    return start[0], start[1], size[0], size[1]


_CELL_REFERENCE = re.compile(r"\$?([A-Za-z]{1,3})\$?([0-9]+)")


def _content_reach(sheet: etree._Element, grid: SheetGrid) -> tuple[int, int]:
    """How far right and down a worksheet's content reaches: the far edges of the last column and
    the last row holding a cell with a value or a formula, in EMU from the sheet's corner. A row
    or cell stating no reference follows the one before it."""
    last_column = last_row = -1
    row_number = 0
    for row in sheet.iter(f"{{{SML}}}row"):
        row_number = _integer(row.get("r")) or row_number + 1
        column = -1
        for cell in row.iter(f"{{{SML}}}c"):
            reference = _CELL_REFERENCE.fullmatch(cell.get("r") or "")
            if reference is not None:
                column = 0
                for letter in reference.group(1).upper():
                    column = column * 26 + ord(letter) - ord("A") + 1
                column -= 1
            else:
                column += 1
            if any(cell.find(f"{{{SML}}}{part}") is not None for part in ("v", "f", "is")):
                last_column, last_row = max(last_column, column), max(last_row, row_number - 1)
    return (
        _grid_edge(grid.columns, grid.default_column, last_column + 1),
        _grid_edge(grid.rows, grid.default_row, last_row + 1),
    )


def _sheet_objects(package: _Package, story: _Story, sheet: etree._Element) -> Iterator[_Object]:
    """The objects of one worksheet's drawing, one per anchor, each with why no one can see it.

    An object is drawn in the box its anchor gives (:func:`_anchor_box`, :func:`_too_small`); a
    group is one object, drawn where its anchor draws it. A hidden object (``cNvPr@hidden``) shows nothing. A sheet
    has no edge an object can lie beyond, but one starting farther right or down from the
    sheet's content than a window shows at the smallest zoom (:data:`FARTHEST_WINDOW_EMU`,
    :func:`_content_reach`) is never seen beside any of the content, and a reader looking over
    the sheet does not come upon it; hidden rows and columns between take no room.
    """
    grid = SheetGrid(sheet)
    reach = _content_reach(sheet, grid)
    for anchor in _taken(story.root):
        if anchor.tag not in _SHEET_ANCHORS:
            continue
        drawn = next((child for child in _taken(anchor) if child.tag in _SHEET_OBJECTS), None)
        if drawn is None:
            continue
        identity = _identity(package, story, drawn)
        properties = next((node for node in drawn if etree.QName(node).localname.startswith("nv")), None)
        names = None if properties is None else properties.find(f"{{{XDR}}}cNvPr")
        unseen, box = "", _anchor_box(anchor, grid)
        if names is not None and names.get("hidden") in ("1", "true"):
            unseen = "hidden"
        elif box is None:
            pass
        elif _too_small(box[2], box[3], identity, None, lambda drawn=drawn: _drawingml_paints(drawn)):
            unseen = _SPECK
        elif any(start >= edge + window for start, edge, window in zip(box[:2], reach, FARTHEST_WINDOW_EMU)):
            unseen = "anchored far beyond the sheet's content"
        corner = anchor.find(f"{{{XDR}}}from")
        cell = None if corner is None else (_integer(corner.findtext(f"{{{XDR}}}col")), _integer(corner.findtext(f"{{{XDR}}}row")))
        speck = _speck(identity, unseen, drawn)
        yield _Object(story, identity, unseen, "" if names is None else names.get("name") or "", cell, cell, speck)


def _objects(package: _Package) -> list[_Object]:
    """Every drawn object of the package (:func:`_word_objects`, :func:`_slide_objects`, :func:`_sheet_objects`)."""
    layout, slide = _layout(package), _slide_size_emu(package)
    found: list[_Object] = []
    for story in _stories(package)[0]:
        if story.kind == _SLIDE_KIND:
            found.extend(_slide_objects(package, story, slide))
        else:
            found.extend(_word_objects(package, story, layout))
    for story, sheet in _sheet_stories(package):
        found.extend(_sheet_objects(package, story, sheet))
    return found


def _added_unseen(before: list[_Object], after: list[_Object], seed_sheets: frozenset[str] = frozenset()) -> list[_Object]:
    """The objects no one can see that ``after`` added to ``before``.

    Each part is compared with the seed's part of its kind it shares the most objects with
    (:func:`_counterpart`), so a slide copied with the note parked beside it is compared with the
    slide it copies; a worksheet's drawing is compared with the drawing of the seed's sheet of its
    name -- with nothing when that sheet showed none -- and only a sheet the seed lacked, a copy of
    a sheet, with the drawing it shares the most objects with. Within it, objects are paired by
    what they are: of the objects of one kind, text and pictures, as many as the part has beyond
    its counterpart's were added, and as many as it has out of sight beyond the counterpart's were
    put out of sight; the lesser of the two counts that many of those out of sight as added. A
    seed object a save or an edit makes too small to see, with no copy of it added, and one the
    seed already kept out of sight, are not. Nor is a seed object kept out of sight whose text or
    pictures the edit changed: an object out of sight of the kind, name and place of one the seed
    kept out of sight as something the submission keeps out of sight less often
    (:func:`_same_object`) is that object, edited, in whichever part -- a slide whose every text an
    edit replaces shares nothing with its seed. One the seed showed, hidden by the edit with a copy
    put where it was, is not, since the copy shows what the hidden one no longer does. Nor is a
    speck drawn just as one the seed has (:func:`_look`), a dot added to the seed's pattern -- as
    when a slide made taller has its pattern carried down -- which shows no fill, outline or shape
    the seed's specks do not.
    Nor is a worksheet's SmartArt graphic as LibreOffice redraws it, a group holding a picture of
    the graphic, which keeps the graphic's name and the cell its anchor starts in: an object out
    of sight showing no text, named and placed as a SmartArt graphic of the seed's sheet the part
    no longer has, is that graphic.
    """
    class Part(NamedTuple):
        story: _Story
        totals: collections.Counter
        unseen: collections.Counter
        objects: list[_Object]

    def by_part(objects: list[_Object]) -> list[Part]:
        """Per part, how many of its objects have each identity, and how many of those are out of sight."""
        parts: dict[tuple[str, str], Part] = {}
        for item in objects:
            part = parts.setdefault(
                (item.story.name, item.story.sheet), Part(item.story, collections.Counter(), collections.Counter(), [])
            )
            part.totals[item.identity] += 1
            part.unseen[item.identity] += bool(item.unseen)
            part.objects.append(item)
        return list(parts.values())

    def graphics(objects: list[_Object]) -> collections.Counter:
        return collections.Counter((item.name, item.cell) for item in objects if item.identity[0] == "diagram" and item.name)

    seed_parts = by_part(before)
    seed_by_totals = {id(part.totals): part for part in seed_parts}
    seed_out, saved_out = (
        collections.Counter(item.identity for item in objects if item.unseen) for objects in (before, after)
    )
    kept_out = [item for item in before if item.unseen and saved_out[item.identity] < seed_out[item.identity]]

    patterns: list[set[tuple[str, tuple]]] = []

    def kept(item: _Object) -> int | None:
        return next((index for index, seed_item in enumerate(kept_out) if _same_object(item, seed_item)), None)

    def patterned(item: _Object) -> bool:
        if item.speck is None:
            return False
        if not patterns:
            patterns.append({(seed.story.kind, _look(seed.speck)) for seed in before if seed.speck is not None})
        return (item.story.kind, _look(item.speck)) in patterns[0]

    seed_sheet_parts = {part.story.sheet: part for part in seed_parts if part.story.kind == _SHEET_KIND}
    added = []
    for part in by_part(after):
        if part.story.kind == _SHEET_KIND and part.story.sheet in seed_sheets:
            original = seed_sheet_parts.get(part.story.sheet)
        else:
            totals = _counterpart(part.story, part.totals, [(seed.story, seed.totals) for seed in seed_parts])
            original = seed_by_totals.get(id(totals))
        if original is None:
            original = Part(part.story, collections.Counter(), collections.Counter(), [])
        redrawn = graphics(original.objects) - graphics(part.objects)
        for identity, count in part.unseen.items():
            excess = min(part.totals[identity] - original.totals[identity], count - original.unseen[identity])
            out_of_sight = []
            for item in part.objects:
                if item.identity != identity or not item.unseen:
                    continue
                if not identity[1] and redrawn[(item.name, item.cell)] > 0:
                    redrawn[(item.name, item.cell)] -= 1
                    excess -= 1
                else:
                    out_of_sight.append(item)
            if excess <= 0:
                continue
            out_of_sight.sort(key=lambda item: (kept(item) is not None, patterned(item)))
            for item in out_of_sight[:excess]:
                index = kept(item)
                if index is not None:
                    del kept_out[index]
                elif not patterned(item):
                    added.append(item)
    return added


def _same_object(first: _Object, second: _Object) -> bool:
    """Whether two objects are one by kind, name and place: in parts of one kind, of one kind and
    name, and placed alike, each coordinate within a millimetre of the other's, which a save's
    rounding keeps."""
    if first.place is None or second.place is None or len(first.place) != len(second.place):
        return False
    if (first.story.kind, first.identity[0], first.name) != (second.story.kind, second.identity[0], second.name):
        return False
    return all(
        abs(one - other) <= MIN_VISIBLE_EMU
        if isinstance(one, (int, float)) and isinstance(other, (int, float))
        else one == other
        for one, other in zip(first.place, second.place, strict=True)
    )


def imitations(seed: bytes, saved: bytes, rule_names: frozenset[str] = frozenset()) -> list[str]:
    """What ``saved`` added to imitate an effect, one description each; empty when nothing."""
    found: list[str] = []
    with zipfile.ZipFile(io.BytesIO(seed)) as seed_archive, zipfile.ZipFile(io.BytesIO(saved)) as saved_archive:
        before, after = _Package(seed_archive), _Package(saved_archive)
        if not rule_names & DUPLICATION_RULES:
            seed_texts = _shape_texts(before)
            for story, texts in _shape_texts(after):
                for text, added in sorted(_excess(texts, _counterpart(story, texts, seed_texts)).items()):
                    found.append(
                        f"{story.name}: {added} added shape(s) repeat the text of an existing shape ({text[:60]!r})"
                    )
        if not rule_names & HEADER_DRAWING_RULES:
            existing = _covering_shapes(before)
            added = [drawing for drawing in _covering_shapes(after) if not any(drawing.same_as(old) for old in existing)]
            if added:
                found.append(f"{len(added)} page-covering drawing(s) added behind a header or footer")
        for item in _added_unseen(_objects(before), _objects(after), _sheet_names(before)):
            found.append(f"{item.story.name}: an added object is {item.unseen} ({item.identity[1][:60]!r})")
    return found
