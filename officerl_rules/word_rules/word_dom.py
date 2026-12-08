#!/usr/bin/env python3
"""Document helpers shared by the WordprocessingML rule modules.

The rule modules are split by subject, but the helpers that walk the
document are shared across those subjects. Keeping them here lets each
rule module depend on one layer instead of on its siblings, which is
what previously forced the package into an import cycle.
"""
from __future__ import annotations

import bisect
import functools
import re
import unicodedata
import weakref
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import (
    Callable,
    Iterable,
    Iterator,
    Mapping,
    Sequence,
)
from contextvars import ContextVar
from pathlib import Path
from typing import (
    NamedTuple,
    TypedDict,
)

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    Compare,
    descendants,
    DRAWINGML_NS,
    finite_float_text,
    first_child,
    first_descendant,
    local_name,
    MARKUP_COMPATIBILITY_NS,
    mce_taken_branch,
    normalize_text,
    ns_attr,
    OpenXmlPackage,
    qname,
    REL_NS,
    split_values,
    text_of_xml,
    unqualified_attr,
    OFFICE_NS,
    VML_NS,
    WORD_2010_NS,
    word_decimal_number_value,
    word_half_points_measure_value,
    word_on_off_value,
    WORDPROCESSINGML_NS,
)
from ..rules_common import (
    RuleContext,
    SYMBOL_FONT_CODES,
    SeenObject,
    TextSegments,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    WORD_HIGHLIGHT_COLORS,
    canonical_font,
    compare_color,
    compare_text,
    drawn_key,
    norm_key,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
    scale_luminance,
    seed_in_scope,
    theme_scheme_rgb,
)


RunPredicate = Callable[[ET.Element, ET.Element], bool]
WordRunGroup = list[tuple[ET.Element, ET.Element]]


WORD_SCHEMA_FILES = (
    Path(__file__).resolve().parent.parent / "schemas" / "iso29500-4" / "wml.xsd",
    Path(__file__).resolve().parent.parent / "schemas" / "iso29500-4" / "shared-commonSimpleTypes.xsd",
)
"""The bundled ISO/IEC 29500-4 (Transitional) schemas a WordprocessingML attribute's simple type is defined in."""

_XSD_NS = "http://www.w3.org/2001/XMLSchema"


@functools.cache
def word_schema_values(type_name: str) -> frozenset[str]:
    """The values one schema enumeration (``ST_Jc``, ``ST_Border`` ...) allows, as the schema spells them.

    A file's attribute value outside its type's enumeration is not one Word
    or LibreOffice applies: LibreOffice reads ``w:jc="justify"`` as left and
    ``w:val="solid"`` on a border as no border. So a rule checks the value a
    file states against this set, case included, before reading it through
    the aliases a task's own parameters are given in.
    """
    for path in WORD_SCHEMA_FILES:
        for simple_type in ET.parse(path).getroot().iter(qname(_XSD_NS, "simpleType")):
            if simple_type.get("name") == type_name:
                return frozenset(
                    value
                    for enumeration in simple_type.iter(qname(_XSD_NS, "enumeration"))
                    if (value := enumeration.get("value")) is not None
                )
    raise KeyError(f"no schema enumeration named {type_name!r}")


def word_part_field_code_list(doc: OpenXmlPackage, path: str) -> list[str]:
    """Return separate field instructions from one package part."""
    return word_element_field_code_list(doc.xml(path), doc)


WORD_LAYOUT_FIELDS = frozenset({"PAGE", "NUMPAGES", "SECTIONPAGES"})
"""The fields Word computes afresh as it lays the pages out, whatever result the file caches."""


def word_field_shown(
    instruction: str,
    instruction_hidden: Sequence[bool],
    result_hidden: Sequence[bool],
) -> bool | None:
    """Whether Word and LibreOffice both print a complex field (True), neither does (False), or they differ (None).

    ``instruction_hidden`` says, for each run holding the field's
    instruction, whether it is hidden with ``w:vanish``
    (:func:`word_run_hidden_test`), and ``result_hidden`` the same for each
    run of the cached result it shows. LibreOffice prints a field in the
    formatting of the run its instruction starts in, whatever the cached
    result says, so hiding that run hides the field and hiding the result
    alone hides nothing. Word shows a field's cached result in the result's
    own formatting, except where it computes the result as it lays the
    pages out (:data:`WORD_LAYOUT_FIELDS`) or the file caches none: a result
    it computes takes the formatting of the field code, unless the
    instruction's ``\\* MERGEFORMAT`` keeps the formatting of the result it
    replaces. So a PAGE field whose instruction is hidden prints no number
    in either application, while one keeping its result's formatting, or a
    field Word does not recompute, prints the result in Word and nothing in
    LibreOffice, and the two differ. A result partly hidden still prints
    the rest. Hiding only the field's ``begin`` or ``end`` character hides
    nothing either application draws.
    """
    if not instruction_hidden:
        return True
    libreoffice = not instruction_hidden[0]
    keeps_result = any(
        norm_key(argument) == "mergeformat" for argument in word_field_switch_arguments(instruction, "*")
    )
    computed = not result_hidden or (word_field_name(instruction) in WORD_LAYOUT_FIELDS and not keeps_result)
    word = libreoffice if computed else not all(result_hidden)
    return word if word == libreoffice else None


def word_field_hidden(
    instruction_hidden: Sequence[bool],
    result_hidden: Sequence[bool],
    instruction: str = "",
) -> bool:
    """Whether a complex field prints nothing in Word and in LibreOffice (:func:`word_field_shown`).

    One the two print differently is not hidden: it reads as shown, as a
    run they would hide differently does (:func:`word_run_hidden_test`),
    and a rule asking whether it is there can leave it out
    (:func:`word_element_field_code_list`). Without ``instruction`` the
    field is read as one Word shows the cached result of.
    """
    return word_field_shown(instruction, instruction_hidden, result_hidden) is False


class WordField(NamedTuple):
    """One field below an element, as :func:`_word_fields` reads it."""

    begun: int
    """Where the field begins, counting elements in document order."""
    ended: int
    """Where it ends, counting the same way."""
    begin: ET.Element
    """Its ``w:fldChar`` begin, or the ``w:fldSimple``."""
    instruction: str
    """Its instruction."""
    instruction_run: ET.Element | None
    """The run holding the start of a complex field's instruction; None for a ``w:fldSimple``."""
    shows_result: bool
    """Whether a cached result shows text; a ``w:fldSimple`` counts as showing it."""
    disputed: bool = False
    """Whether Word prints the field and LibreOffice does not, or the other way round (:func:`word_field_shown`)."""


def _word_fields(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
) -> list[WordField]:
    """Each field below an element (:class:`WordField`).

    Positions count elements in document order. A complex field is the
    ``w:instrText`` between a ``w:fldChar`` begin and its separate (or end),
    wherever in the element they fall, so a field Word spreads over several
    paragraphs is one field. Both are run content: one standing anywhere but
    directly in a ``w:r`` is not part of a field, and an instruction outside
    a begun field, or in a field that never ends, is not a field either --
    LibreOffice shows such text as plain text or drops it. Only the markup
    Word shows is read (:func:`word_shown_children`), so a field in a text
    box is one field, not one per ``mc:AlternateContent`` branch, and a
    deleted field is none. A complex field whose runs are hidden so that
    neither application prints it (:func:`word_field_hidden`, through the
    styles with ``doc``) is no field, and one only one of them prints is
    marked ``disputed``. A ``w:fldSimple`` is a field: LibreOffice prints
    it whatever the runs it wraps say.
    """
    if root is None:
        return []
    parents = {child: parent for parent in root.iter() for child in parent}
    run = qname(WORDPROCESSINGML_NS, "r")
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    simple = qname(WORDPROCESSINGML_NS, "fldSimple")
    hidden = word_run_hidden_test(doc)

    def run_hidden(element: ET.Element) -> bool:
        holder = parents[element]
        paragraph = parents.get(holder)
        while paragraph is not None and paragraph.tag != paragraph_tag:
            paragraph = parents.get(paragraph)
        return hidden(holder, paragraph)

    fields: list[WordField] = []
    # Each open field: where it began, its begin element, its instruction
    # pieces and runs, whether each instruction and result run is hidden,
    # and whether its instruction is still being read.
    stack: list[tuple[int, ET.Element, list[str], list[ET.Element], list[bool], list[bool], list[bool]]] = []
    for position, element in enumerate([root, *word_shown_descendants(root)]):
        if element.tag == simple:
            instruction = ns_attr(element, WORDPROCESSINGML_NS, "instr", "")
            fields.append(WordField(position, position, element, instruction, None, True))
            continue
        local = local_name(element.tag)
        in_run = getattr(parents.get(element), "tag", None) == run
        if local in ("fldChar", "instrText") and not in_run:
            continue
        if local == "fldChar":
            field_type = norm_key(
                ns_attr(element, WORDPROCESSINGML_NS, "fldCharType", "")
            )
            if field_type == "begin":
                stack.append((position, element, [], [], [], [], [True]))
            elif field_type == "separate" and stack:
                stack[-1][6][0] = False
            elif field_type == "end" and stack:
                begun, begin, pieces, runs, instruction_hidden, result_hidden, _ = stack.pop()
                instruction = "".join(pieces)
                shown = word_field_shown(instruction, instruction_hidden, result_hidden)
                if pieces and shown is not False:
                    shows = not all(result_hidden)
                    fields.append(WordField(begun, position, begin, instruction, runs[0], shows, shown is None))
            continue
        if local == "instrText" and stack and stack[-1][6][0]:
            stack[-1][2].append(text_of_xml(element))
            stack[-1][3].append(parents[element])
            stack[-1][4].append(run_hidden(element))
        elif in_run and stack and (local == "t" or word_run_character_text(element) is not None):
            result_run_hidden = run_hidden(element)
            for *_, result_hidden, reading in stack:
                if not reading[0]:
                    result_hidden.append(result_run_hidden)
    return [field for field in fields if field.instruction]


def word_element_field_code_list(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
    *,
    disputed: bool = True,
) -> list[str]:
    """Return separate simple and complex field instructions below an element.

    The simple fields come first, then the complex ones in the order they end
    (see :func:`_word_fields` for what counts as a field; ``doc`` resolves
    whether a run is hidden through its styles). A field Word and
    LibreOffice do not both print, its runs hidden so that one of them
    prints it and the other does not (:func:`word_field_shown`), is listed
    unless ``disputed`` is false: a rule asking that a field be there leaves
    it out, so that it fails the assertion as it fails the negation.
    """
    fields = [field for field in _word_fields(root, doc) if disputed or not field.disputed]
    simple = qname(WORDPROCESSINGML_NS, "fldSimple")
    return [field.instruction for field in fields if field.begin.tag == simple] + [
        field.instruction for field in fields if field.begin.tag != simple
    ]


_PARAGRAPH_FIELDS: weakref.WeakKeyDictionary[ET.Element, tuple[dict[ET.Element, list[WordField]], set[ET.Element]]] = (
    weakref.WeakKeyDictionary()
)
"""The fields of a document body by the paragraph each begins in, and the body's paragraphs, cached per body."""


def word_paragraph_field_instructions(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    *,
    disputed: bool = True,
) -> list[str]:
    """The instructions of the fields that begin in one paragraph of the body.

    The fields are read over the whole body as :func:`_word_fields` reads
    them, so a field that begins in the paragraph and ends in a later one --
    a table of contents, whose result is paragraphs of its own -- is the
    paragraph's, while one that never ends, or whose field characters stand
    outside a run, is no field: LibreOffice draws neither. A field in a text
    box anchored in the paragraph begins in the text box's own paragraph. A
    paragraph outside the body, a header's, has its own content read.
    Without ``disputed`` a field only one of Word and LibreOffice prints is
    left out, as :func:`word_element_field_code_list` leaves it out, for a
    rule asking that a field be there.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if body is None or paragraph not in (cached := _word_paragraph_fields(body, doc))[1]:
        fields = _word_fields(paragraph, doc)
    else:
        fields = cached[0].get(paragraph, [])
    return [field.instruction for field in fields if disputed or not field.disputed]


def _word_paragraph_fields(
    body: ET.Element,
    doc: OpenXmlPackage,
) -> tuple[dict[ET.Element, list[WordField]], set[ET.Element]]:
    """The body's fields by the paragraph each begins in, and the body's paragraphs (:data:`_PARAGRAPH_FIELDS`)."""
    cached = _PARAGRAPH_FIELDS.get(body)
    if cached is None:
        parents = {child: parent for parent in body.iter() for child in parent}
        by_paragraph: dict[ET.Element, list[WordField]] = {}
        for field in _word_fields(body, doc):
            holder = parents.get(field.begin)
            while holder is not None and holder.tag != qname(WORDPROCESSINGML_NS, "p"):
                holder = parents.get(holder)
            if holder is not None:
                by_paragraph.setdefault(holder, []).append(field)
        cached = (by_paragraph, set(body.iter(qname(WORDPROCESSINGML_NS, "p"))))
        _PARAGRAPH_FIELDS[body] = cached
    return cached


def word_field_format_runs(root: ET.Element | None, doc: OpenXmlPackage | None = None) -> list[tuple[str, ET.Element]]:
    """Each complex field below ``root`` that shows no stored result, as its instruction and the run holding it.

    Such a field -- python-docx writes PAGE as a begin, an instruction and
    an end, with no result -- still prints what it computes, and both
    applications draw that in the formatting of its instruction: Word
    formats a result it computes like the field code, and LibreOffice draws
    a field in its instruction's formatting. So that run is where the
    printed result's size, weight and colour are read. A field hidden with
    ``w:vanish`` prints nothing and is not among them (:func:`_word_fields`).
    """
    return [
        (field.instruction, field.instruction_run)
        for field in _word_fields(root, doc)
        if field.instruction_run is not None and not field.shows_result
    ]


def word_element_field_codes(root: ET.Element | None) -> str:
    """Return all field instruction text below an OOXML element."""
    codes = word_element_field_code_list(root)
    return " ".join(code for code in codes if code)


WORD_FIELD_RUN_CONTENT = frozenset(
    qname(WORDPROCESSINGML_NS, name) for name in ("fldChar", "instrText", "t", "tab")
)
"""The field characters, instructions and text a complex field is read from,
all of which are run content."""


def word_field_result_elements(root: ET.Element | None) -> list[tuple[str, list[ET.Element]]]:
    """Each field below ``root`` as its instruction and the elements its result shows.

    The elements are the ``w:t`` and ``w:tab`` the result shows, in
    document order, and the ``w:p`` it crosses into when it spans
    paragraphs. A complex field's result runs from its ``separate`` to its
    ``end`` ``w:fldChar``; a field nested in the result (the PAGEREF of a
    TOC entry) adds its text to every field it sits in. A ``w:fldSimple``
    shows the ``w:t`` it wraps. Field characters, instructions and text
    count only as run content: ``w:p`` does not allow them as children, and
    a ``w:fldChar`` placed there makes no field, so only its text would show.
    Only the markup Word shows is read (:func:`word_shown_children`).
    """
    if root is None:
        return []
    parents = {child: parent for parent in root.iter() for child in parent}
    shown = [root, *word_shown_descendants(root)]
    text_tag = qname(WORDPROCESSINGML_NS, "t")
    fields: list[tuple[str, list[ET.Element]]] = [
        (
            ns_attr(simple, WORDPROCESSINGML_NS, "instr", ""),
            [element for element in word_shown_descendants(simple) if element.tag == text_tag],
        )
        for simple in shown
        if simple.tag == qname(WORDPROCESSINGML_NS, "fldSimple")
    ]
    result_pieces = {text_tag, qname(WORDPROCESSINGML_NS, "tab"), qname(WORDPROCESSINGML_NS, "p")}
    stack: list[tuple[list[str], list[ET.Element], list[bool]]] = []
    for element in shown:
        tag = element.tag
        if tag in WORD_FIELD_RUN_CONTENT and (
            (parent := parents.get(element)) is None
            or parent.tag != qname(WORDPROCESSINGML_NS, "r")
        ):
            continue
        if tag == qname(WORDPROCESSINGML_NS, "fldChar"):
            kind = ns_attr(element, WORDPROCESSINGML_NS, "fldCharType", "")
            if kind == "begin":
                stack.append(([], [], [False]))
            elif kind == "separate" and stack:
                stack[-1][2][0] = True
            elif kind == "end" and stack:
                instruction, result, _state = stack.pop()
                fields.append(("".join(instruction), result))
        elif tag == qname(WORDPROCESSINGML_NS, "instrText"):
            if stack and not stack[-1][2][0]:
                stack[-1][0].append(element.text or "")
        elif tag in result_pieces:
            for _instruction, result, state in stack:
                if state[0]:
                    result.append(element)
    return fields


WORD_LISTING_FIELDS = frozenset({"TOC", "INDEX", "TOA"})
"""The fields whose cached result lists text found elsewhere in the document:
a table of contents or of figures, an index, a table of authorities."""

WORD_LISTING_STYLE_NAME = re.compile(r"(?:toc|index|contents) [1-9]|table of (?:figures|authorities)")
"""The built-in names of the paragraph styles generated listing entries are
shown in, as Word and LibreOffice write them."""


def word_listing_entry_text(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
) -> set[ET.Element]:
    """The text elements below ``root`` that belong to a generated listing's entries.

    A table of contents repeats the heading text it lists, so its cached
    entries are not where that text is: a task naming a heading means the
    heading. Listing text is the ``w:t`` a TOC, INDEX or TOA field's result
    shows and, with ``doc``, the text of a paragraph in a TOC, index or
    table-of-figures style. Text beside a listing, such as a "目录" title
    written before the TOC field in its paragraph, is not. A hyperlink to a
    ``_Toc`` bookmark outside both is not either: the entries of a table of
    contents link so, but a link draws its text as it was, and wrapping a
    heading in one, which changes nothing on the page, does not make it a
    listing. Since a field or a style can be wrapped around a heading as
    unseen, a seed guard counts text that became listing text where a seed
    place was lost (:func:`word_guarded_places`).
    """
    if root is None:
        return set()
    text_tag = qname(WORDPROCESSINGML_NS, "t")
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    listed: set[ET.Element] = set()
    for instruction, elements in word_field_result_elements(root):
        if word_field_name(instruction) in WORD_LISTING_FIELDS:
            listed.update(element for element in elements if element.tag == text_tag)
    listing_styles: set[str] = set()
    for style in child_elements(doc.xml("word/styles.xml") if doc is not None else None):
        name = ns_attr(first_child(style, "name", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
        if (
            ns_attr(style, WORDPROCESSINGML_NS, "type", "") == "paragraph"
            and WORD_LISTING_STYLE_NAME.fullmatch(" ".join(name.lower().split()))
            and (style_id := ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""))
        ):
            listing_styles.add(style_id)
    if listing_styles:
        for paragraph in word_effective_elements(root, {"p"}):
            if paragraph.tag == paragraph_tag and word_paragraph_style_id(paragraph) in listing_styles:
                listed.update(element for element, _text in word_shown_text_pieces(paragraph, nested_paragraphs=False))
    return listed


def word_unlisted_text_segments(
    paragraph: ET.Element,
    listed: set[ET.Element],
    doc: OpenXmlPackage | None = None,
) -> list[str]:
    """One paragraph's visible text (:func:`word_paragraph_text`) split at the
    generated listing text in ``listed`` (:func:`word_listing_entry_text`),
    which is left out, so no match runs across it."""
    return ["".join(text for text, _drawn in segment) for segment in word_unlisted_text_places(paragraph, listed, doc)]


def word_unlisted_text_places(
    paragraph: ET.Element,
    listed: set[ET.Element],
    doc: OpenXmlPackage | None = None,
    drawn: Callable[[ET.Element, ET.Element | None], bool] | None = None,
    *,
    whole: bool = False,
) -> list[TextSegments]:
    """One paragraph's stretches of :func:`word_unlisted_text_segments` as runs, each with whether it is drawn.

    Each piece of text is given with what ``drawn`` (:func:`word_run_drawn_test`)
    says of the run it stands in, every piece drawn without it, as a seed
    guard reads a place (:data:`~..rules_common.TextSegments`). With
    ``whole`` the listing text is kept and the paragraph is one stretch.
    """
    run_tag = qname(WORDPROCESSINGML_NS, "r")
    parents = {child: parent for parent in paragraph.iter() for child in parent} if drawn is not None else {}
    verdicts: dict[ET.Element | None, bool] = {}

    def piece_drawn(element: ET.Element) -> bool:
        if drawn is None:
            return True
        run = parents.get(element)
        while run is not None and run.tag != run_tag:
            run = parents.get(run)
        if run not in verdicts:
            verdicts[run] = True if run is None else drawn(run, paragraph)
        return verdicts[run]

    segments: list[list[tuple[str, bool]]] = [[]]
    for element, text in word_shown_text_pieces(paragraph, doc, nested_paragraphs=False):
        if element in listed and not whole:
            if segments[-1]:
                segments.append([])
        else:
            segments[-1].append((text, piece_drawn(element)))
    return segments


WORD_GROUP_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
"""The namespace of a DrawingML group in a Word document (``wpg:wgp``)."""


REPEAT_PLACE_TOLERANCE = 0.02
"""How far apart, as a fraction of its size, a text box a group repeats may be placed and still stand
where the first does (:func:`_word_repeated_text_box_paragraphs`)."""


def _word_repeated_text_box_paragraphs(root: ET.Element | None) -> set[ET.Element]:
    """The paragraphs of each text box a group repeats, at the place of an earlier one in it, word for word.

    LibreOffice saves a shape holding text as a group of the shape and a text
    frame laid over it, each holding the same ``w:txbxContent`` -- a
    ``v:group`` once, a ``wpg:wgp`` when it saves the file again, the frame
    a hair off the shape (:data:`REPEAT_PLACE_TOLERANCE`): one drawn object,
    read twice. The repeat's paragraphs are listed, so a seed guard counts
    the object once (:func:`word_guarded_places`). A copy differing in any
    way -- its text, its formatting, its place -- is not a repeat.
    """
    repeated: set[ET.Element] = set()
    if root is None:
        return repeated
    content_tag = qname(WORDPROCESSINGML_NS, "txbxContent")

    def vml_place(shape: ET.Element) -> tuple[str, ...]:
        style = {
            key.strip(): value.strip()
            for key, _sep, value in (item.partition(":") for item in unqualified_attr(shape, "style", "").split(";"))
        }
        return tuple(style.get(key, "") for key in ("left", "top", "width", "height"))

    def drawingml_place(shape: ET.Element) -> tuple[str, ...]:
        transform = first_descendant(first_child(shape, "spPr"), "xfrm")
        offset, extent = first_child(transform, "off"), first_child(transform, "ext")
        return tuple(
            unqualified_attr(element, name, "")
            for element, name in ((offset, "x"), (offset, "y"), (extent, "cx"), (extent, "cy"))
        )

    def same_place(one: tuple[str, ...], other: tuple[str, ...]) -> bool:
        numbers = [finite_float_text(re.sub(r"[a-z%]+$", "", value.strip().lower())) for value in (*one, *other)]
        if any(number is None for number in numbers):
            return one == other
        first, second = numbers[:4], numbers[4:]
        allowed = REPEAT_PLACE_TOLERANCE * max(abs(value) for value in (*first[2:], *second[2:], 1.0))
        return all(abs(a - b) <= allowed for a, b in zip(first, second))

    groups = [(group, vml_place) for group in root.iter(qname(VML_NS, "group"))]
    groups += [(group, drawingml_place) for group in root.iter(qname(WORD_GROUP_NS, "wgp"))]
    for group, place in groups:
        seen: list[tuple[tuple[str, ...], bytes]] = []
        for shape in group:
            content = next(shape.iter(content_tag), None) if local_name(shape.tag) not in ("group", "grpSp") else None
            if content is None:
                continue
            where, said = place(shape), ET.tostring(content)
            if any(said == earlier_said and same_place(where, earlier) for earlier, earlier_said in seen):
                repeated.update(content.iter(qname(WORDPROCESSINGML_NS, "p")))
            seen.append((where, said))
    return repeated


def word_guarded_places(
    package: OpenXmlPackage,
    scope: Callable[[OpenXmlPackage], Iterable[ET.Element]] | None = None,
) -> list[TextSegments]:
    """The places a seed guard counts for a selector finding text in the body's paragraphs.

    ``scope`` gives the paragraphs the selector reads in one package, every
    body paragraph (:func:`word_body_paragraphs`) without it. Each is read
    as :func:`word_paragraphs_containing` reads it, in stretches between the
    generated listing text it shows, and each stretch is given as its runs
    with whether each is drawn (:func:`word_unlisted_text_places`,
    :func:`word_run_drawn_test`), so a 1 pt or white letter slipped into a
    phrase does not hide it from :func:`~..rules_common.phrase_places_outgrow_seed`.
    A text box LibreOffice writes twice over one place is one place
    (:func:`_word_repeated_text_box_paragraphs`).

    Listing text is not a place, but a field or a style that makes it one
    can be wrapped around a heading without changing what the page shows
    -- a TOC field's result, a paragraph style named ``toc 1`` -- leaving a
    copy the only place. So, given the seed, a paragraph of ``package``
    showing listing text the seed's listings do not show counts, whole, as
    a place when it draws just what a place of the seed drew
    (:func:`~..rules_common.drawn_key`): the seed's place made listing text.
    An entry of a table of contents the task adds draws its page number
    beside the heading it lists, and is not counted.
    """
    body = first_child(package.word_document(), "body", ns=WORDPROCESSINGML_NS)
    listed = word_listing_entry_text(body, package)
    drawn = word_run_drawn_test(package)
    repeated = _word_repeated_text_box_paragraphs(body)
    paragraphs = [
        paragraph
        for paragraph in dict.fromkeys(scope(package) if scope is not None else word_body_paragraphs(package))
        if paragraph not in repeated
    ]
    places = [place for paragraph in paragraphs for place in word_unlisted_text_places(paragraph, listed, package, drawn)]
    seed = seed_in_scope(package)
    if seed is None or not listed:
        return places

    def shows(place: TextSegments) -> str:
        return drawn_key("".join(text for text, seen in place if seen))

    def listing(document: OpenXmlPackage, found: set[ET.Element], chosen: list[ET.Element]) -> list[ET.Element]:
        return [
            paragraph
            for paragraph in chosen
            if any(element in found for element, _text in word_shown_text_pieces(paragraph, document, nested_paragraphs=False))
        ]

    seed_body = first_child(seed.word_document(), "body", ns=WORDPROCESSINGML_NS)
    seed_listed = word_listing_entry_text(seed_body, seed)
    seed_drawn = word_run_drawn_test(seed)
    seed_repeated = _word_repeated_text_box_paragraphs(seed_body)
    seed_paragraphs = [
        paragraph
        for paragraph in dict.fromkeys(scope(seed) if scope is not None else word_body_paragraphs(seed))
        if paragraph not in seed_repeated
    ]
    seed_listings = Counter(
        shows(word_unlisted_text_places(paragraph, seed_listed, seed, seed_drawn, whole=True)[0])
        for paragraph in listing(seed, seed_listed, seed_paragraphs)
    )
    seed_places: set[str] | None = None
    for paragraph in listing(package, listed, paragraphs):
        whole = word_unlisted_text_places(paragraph, listed, package, drawn, whole=True)[0]
        text = shows(whole)
        if seed_listings[text] > 0:
            seed_listings[text] -= 1
            continue
        if seed_places is None:
            seed_places = {
                shows(place)
                for paragraph in seed_paragraphs
                for place in word_unlisted_text_places(paragraph, seed_listed, seed, seed_drawn)
            }
        if text and text in seed_places:
            places.append(whole)
    return places


def word_field_code_present(code: str, field_name: object) -> bool:
    """Return whether a field instruction invokes a named field.

    Only the field the instruction names counts (:func:`word_field_name`), the
    whole token, so ``PAGE`` is the PAGE field and not the text ``page`` sitting
    inside a hyperlink target or any other instruction's argument, nor a prefix
    of ``NUMPAGES``.
    """
    name = str(field_name or "").strip().upper()
    return bool(name) and word_field_name(code) == name


def word_document_property_values(
    doc: OpenXmlPackage,
    property_name: str,
) -> list[str]:
    """Return the core or app property values Word shows under a requested name.

    Each name reads the one element Word's document properties show it
    from: the author is ``dc:creator``, not the last person to save, and a
    name with no such element, or a document without it, has no value. A
    custom property or any other docProps text never stands in for it.
    Word's Comments box (备注) is ``dc:description``, so ``comments`` and
    ``description`` name the same element; the Status box is
    ``cp:contentStatus`` and the Manager box is the extended property
    ``Manager``.
    """
    key = norm_key(property_name)
    core = doc.xml("docProps/core.xml")
    app = doc.xml("docProps/app.xml")
    mapping = {
        "author": [(core, "creator")],
        "title": [(core, "title")],
        "subject": [(core, "subject")],
        "keywords": [(core, "keywords")],
        "company": [(app, "Company")],
        "category": [(core, "category")],
        "description": [(core, "description")],
        "comments": [(core, "description")],
        "content_status": [(core, "contentStatus")],
        "manager": [(app, "Manager")],
    }
    values: list[str] = []
    for root, tag in mapping.get(key, []):
        values.extend(text_of_xml(elem) for elem in descendants(root, tag))
    return values


def word_body_block_items(element: ET.Element) -> Iterator[ET.Element]:
    """Yield paragraph and table block items, including inside content controls."""
    local = local_name(element.tag)
    if local in ("p", "tbl"):
        yield element
        return
    if local == "sdt":
        content = first_child(element, "sdtContent")
        for child in child_elements(content):
            yield from word_body_block_items(child)


CSS_LENGTH_CM = {"cm": 1.0, "mm": 0.1, "in": 2.54, "pt": 2.54 / 72.0, "pc": 2.54 / 6.0, "px": 2.54 / 96.0}
"""Centimeters per unit of a VML style length; a unitless length is in
pixels, as LibreOffice reads it."""


def word_css_length_cm(style: object, prop: str) -> float | None:
    """Extract a CSS length property and convert it to centimeters.

    The length keeps its sign: a negative margin places a shape left of or
    above its anchor.
    """
    match = re.search(
        rf"(?<![\w-]){re.escape(prop)}\s*:\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+))\s*(cm|mm|in|pt|pc|px)?(?![\w%])",
        str(style or ""),
        flags=re.IGNORECASE,
    )
    if not match:
        return None
    return float(match.group(1)) * CSS_LENGTH_CM[(match.group(2) or "px").lower()]


def word_border_style_key(value: object) -> str:
    """Normalize user-facing and OOXML paragraph/table border styles."""
    key = norm_key(value)
    compact = key.replace("_", "").replace("-", "")
    return {
        "nil": "none",
        "none": "none",
        "single": "single",
        "double": "double",
        "dash": "dashed",
        "dashed": "dashed",
        "dot": "dotted",
        "dotted": "dotted",
        "dotdash": "dotDash",
        "dashsmallgap": "dashSmallGap",
    }.get(compact, key)


def word_shading_percent_value(value: str) -> str:
    """Normalize shading percentage labels to OOXML fill values."""
    key = norm_key(value)
    named = {
        "5%": "pct5",
        "pct5": "pct5",
        "15%": "pct15",
        "pct15": "pct15",
        "35%": "pct35",
        "pct35": "pct35",
        "auto": "auto",
        "clear": "clear",
    }.get(key, "")
    if named:
        return named
    match = re.fullmatch(r"(?:percent|pct)?\s*(\d+)\s*%?", key)
    return f"pct{match.group(1)}" if match else key


WORD_SHADING_PATTERNS = frozenset(
    {
        "nil", "clear", "solid",
        "horzStripe", "vertStripe", "reverseDiagStripe", "diagStripe", "horzCross", "diagCross",
        "thinHorzStripe", "thinVertStripe", "thinReverseDiagStripe", "thinDiagStripe",
        "thinHorzCross", "thinDiagCross",
        "pct5", "pct10", "pct12", "pct15", "pct20", "pct25", "pct30", "pct35", "pct37", "pct40",
        "pct45", "pct50", "pct55", "pct60", "pct62", "pct65", "pct70", "pct75", "pct80", "pct85",
        "pct87", "pct90", "pct95",
    }
)
"""The ``ST_Shd`` values a ``w:shd@w:val`` may take."""


def word_shading_pattern(shading: ET.Element | None) -> str:
    """The pattern one ``w:shd`` draws, or "" when it states none that is valid.

    A shading written without ``w:val`` (the form the common python-docx
    cell-shading recipe writes) is drawn by Word and LibreOffice as
    ``clear``, showing its fill. An empty or unknown ``w:val`` is not an
    ``ST_Shd`` value and draws nothing.
    """
    if shading is None:
        return ""
    pattern = ns_attr(shading, WORDPROCESSINGML_NS, "val")
    if pattern is None:
        return "clear"
    return pattern if pattern in WORD_SHADING_PATTERNS else ""


def word_shading_colors(
    doc: OpenXmlPackage,
    shading: ET.Element | None,
    reader: str = "word",
) -> list[str]:
    """The colours one ``w:shd`` paints, theme colours resolved as ``reader`` paints them.

    ``w:val`` is a pattern drawn in ``w:color`` over the ``w:fill``
    background (see :func:`word_shading_pattern`). ``clear`` draws no
    pattern, so only the fill shows; ``solid`` covers the fill with the
    pattern colour; any other pattern shows both. ``nil``, or a pattern that
    is not an ``ST_Shd`` value, paints nothing. An ``auto`` or unstated fill
    is the absence of one, but a pattern's ``auto`` or unstated colour is
    Word's "Automatic" pattern colour, which Word and LibreOffice draw
    black: a ``solid`` or ``pct20`` shading in it paints, black or grey.
    ``reader`` is passed to :func:`word_color_attribute_rgb`.
    """
    pattern = word_shading_pattern(shading)
    if pattern in ("", "nil"):
        return []
    colors: list[str] = []
    for attribute in {"clear": ("fill",), "solid": ("color",)}.get(pattern, ("fill", "color")):
        value = word_color_attribute_rgb(doc, shading, attribute, reader)
        if norm_key(value) in {"", "auto"}:
            if attribute == "fill":
                continue
            value = WORD_AUTOMATIC_COLOR
        colors.append(value)
    return colors


def _rgb_channels(value: str) -> tuple[int, int, int] | None:
    """The red, green and blue of a six-digit hex colour, or None when it is not one."""
    text = str(value or "").strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", text):
        return None
    return int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16)


def word_shading_over(
    doc: OpenXmlPackage,
    shading: ET.Element | None,
    below: str,
    reader: str = "word",
) -> list[str]:
    """The colours showing where one ``w:shd`` is painted over the colour ``below``.

    A shading that paints nothing (:func:`word_shading_colors`) leaves
    ``below`` showing, and so does an ``auto`` fill under the pattern. A
    ``pctNN`` pattern shows as one colour, its pattern colour mixed into the
    fill at that percentage, as LibreOffice paints it and Word's dots look;
    ``solid`` shows the pattern colour; a stripe or cross pattern shows its
    two colours side by side, both listed.
    """
    pattern = word_shading_pattern(shading)
    if pattern in ("", "nil"):
        return [below]
    fill = word_color_attribute_rgb(doc, shading, "fill", reader)
    fill = below if norm_key(fill) in {"", "auto"} else fill
    if pattern == "clear":
        return [fill]
    color = word_automatic_color(word_color_attribute_rgb(doc, shading, "color", reader))
    if pattern == "solid":
        return [color]
    percent = re.fullmatch(r"pct(\d+)", pattern)
    if percent is None:
        return [fill, color]
    channels = [_rgb_channels(value) for value in (fill, color)]
    if any(value is None for value in channels):
        return [fill, color]
    share = int(percent.group(1)) / 100
    return [
        "".join(
            f"{round(back * (1 - share) + front * share):02X}"
            for back, front in zip(*channels)
        )
    ]


def word_shading_shown_colors(doc: OpenXmlPackage, shading: ET.Element | None) -> list[str] | None:
    """The colours one ``w:shd`` paints in Word and in LibreOffice (:func:`word_shading_colors`), or None where they differ.

    Word paints a theme fill or theme colour stated beside the plain value
    and LibreOffice the plain value, so a shading whose plain value is not
    its theme colour's cache shows no one colour.
    """
    readings = [word_shading_colors(doc, shading, reader) for reader in WORD_TABLE_STYLE_READERS]
    first = readings[0]
    if any(
        len(other) != len(first) or any(word_agreed_color([a, b]) is None for a, b in zip(first, other))
        for other in readings[1:]
    ):
        return None
    return first


def word_shading_matches(
    doc: OpenXmlPackage,
    shading: ET.Element | None,
    params: Mapping[str, object],
) -> bool:
    """One ``w:shd`` shows the ``fill_color`` and/or ``pattern`` a rule asks for.

    ``fill_color`` has to be one of the colours it paints in Word and in
    LibreOffice alike (:func:`word_shading_shown_colors`), a theme colour
    name read as the hex the document's theme gives it; a shading whose
    plain colour is not its theme colour's cache shows neither colour. A
    shading element that paints nothing, such as ``nil``, answers neither
    question, and a rule stating neither asserts nothing.
    """
    if shading is None or not ("fill_color" in params or "pattern" in params):
        return False
    pattern = word_shading_pattern(shading)
    if pattern in ("", "nil"):
        return False
    if "fill_color" in params and not any(
        compare_color(
            value,
            word_expected_color(doc, params["fill_color"]),
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )
        for value in word_shading_shown_colors(doc, shading) or ()
    ):
        return False
    if "pattern" in params and word_shading_percent_value(pattern) != word_shading_percent_value(
        params["pattern"]
    ):
        return False
    return True


def word_text_direction_key(value: object) -> str:
    """Normalize WordprocessingML and DrawingML text-direction values.

    A section, a table cell and a text box each spell the same two directions
    differently, and a task names one of them, so the mapping is stated once
    here rather than once per rule module. ``lrTbV`` lays lines out left to
    right and top to bottom and only turns East Asian glyphs, so it reads
    horizontal. ISO/IEC 29500 also spells ``w:textDirection`` by where the
    lines go -- ``tb``, ``rl`` and ``lr`` for ``lrTb``, ``tbRl`` and
    ``btLr``, with ``V`` turning the glyphs as in ``lrTbV``, ``tbRlV`` and
    ``tbLrV`` -- and LibreOffice reads those as the legacy values they
    stand for.
    """
    key = norm_key(value)
    return {
        "horz": "horizontal",
        "lrtb": "horizontal",
        "tb": "horizontal",
        "vert": "vertical",
        "vert270": "vertical",
        "tbrl": "vertical",
        "rl": "vertical",
        "tblr": "vertical",
        "btlr": "vertical",
        "lr": "vertical",
        "lrtbv": "horizontal",
        "tbv": "horizontal",
        "tbrlv": "vertical",
        "rlv": "vertical",
        "tblrv": "vertical",
        "lrv": "vertical",
        "eavert": "vertical",
    }.get(key, key)


def word_shown_text_direction(value: str) -> str:
    """The canonical direction a ``w:textDirection`` value lays text out in.

    The value is read as the schema spells it: a ``w:val`` outside
    ``ST_TextDirection`` (:func:`word_schema_values`), such as the DrawingML
    text-box spelling ``vert``, is no direction Word or LibreOffice applies to
    a table cell or section -- LibreOffice saves such a cell as ``lrTb`` and
    shows the text across -- so it reads horizontal. A stated, in-enumeration
    value is read through :func:`word_text_direction_key`.
    """
    if value and value not in word_schema_values("ST_TextDirection"):
        return "horizontal"
    return word_text_direction_key(value)


def word_property_on(element: ET.Element | None) -> bool:
    """Return whether an on/off Word property element is enabled.

    A missing element is off and one without ``w:val`` on; a stated
    ``w:val`` is read as Word and LibreOffice both read it
    (:func:`~..ooxml.word_on_off_value`), and a spelling the two read
    differently raises :class:`~..ooxml.UnreadableValue`.
    """
    if element is None:
        return False
    value = ns_attr(element, WORDPROCESSINGML_NS, "val")
    return True if value is None else word_on_off_value(value)


def word_find_source_file(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    wanted: str,
) -> Path | None:
    """Find a referenced source file via context or neighboring question directory."""
    if not wanted:
        return None
    if context:
        source = context.find_question_file(wanted)
        if source:
            return Path(source)
        result_path = getattr(context, "result_path", None)
        if result_path:
            question_dir = Path(result_path).resolve().parent.parent / "question"
            source = word_find_source_file_in_dir(question_dir, wanted)
            if source:
                return source
    question_dir = Path(doc.filename).resolve().parent.parent / "question"
    source = word_find_source_file_in_dir(question_dir, wanted)
    if source:
        return source
    return None


def word_find_source_file_in_dir(
    question_dir: Path,
    wanted: str,
) -> Path | None:
    """Return a matching file from a question directory by name or unique stem."""
    if not question_dir.is_dir():
        return None
    wanted_key = norm_key(wanted)
    for candidate in question_dir.iterdir():
        if norm_key(candidate.name) == wanted_key:
            return candidate
    wanted_stem = norm_key(Path(wanted).stem)
    stem_matches = [
        candidate
        for candidate in question_dir.iterdir()
        if candidate.is_file() and wanted_stem and norm_key(candidate.stem) == wanted_stem
    ]
    if len(stem_matches) == 1:
        return stem_matches[0]
    return None


def word_outline_level_value(value: object) -> int:
    """The zero-based ``w:outlineLvl`` an outline level a task names stands for, or -1.

    Both a number and a label (``Heading 2``, ``level 2``, ``2级``) are the
    one-based level Word's and LibreOffice's outline-level lists show, as
    :func:`check_word_paragraph_outline_level` reads its level.
    """
    if type(value) is int:
        return value - 1 if value >= 1 else -1
    match = re.search(r"(\d+)", str(value or ""))
    if match:
        return max(0, int(match.group(1)) - 1)
    return -1


def word_prst_geom_alias(value: str) -> str:
    """Normalize shape geometry labels to preset geometry names."""
    key = norm_key(value)
    return {
        "stealth": "stealth",
        "notchedRightArrow": "notchedRightArrow",
        "rect": "rect",
        "roundRect": "roundRect",
        "ellipse": "ellipse",
        "diamond": "diamond",
    }.get(key, value)


def word_element_display_text(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
) -> str:
    """Return visible text below a WordprocessingML element, text boxes included.

    The text is :func:`word_shown_text_pieces`'s: field instructions,
    tracked deletions and moved-away text, and runs hidden with
    ``w:vanish`` (resolved through the run's styles when ``doc`` is given)
    are left out, and a text box offered both as an ``mc:Choice`` and its
    ``mc:Fallback`` is read once.
    """
    return "".join(text for _element, text in word_shown_text_pieces(root, doc))


def word_part_display_text(doc: OpenXmlPackage, path: str) -> str:
    """Return visible text for a Word package part."""
    return word_element_display_text(doc.xml(path), doc)


def word_reference_type_name(ref_type: object) -> str:
    """Normalize header/footer reference type labels."""
    key = norm_key(ref_type or "default")
    if key in ("first", "firstpage"):
        return "first"
    if key in ("even", "evenpages"):
        return "even"
    return "default"


def word_settings_even_and_odd(doc: OpenXmlPackage) -> bool:
    """Return whether even and odd headers are enabled, honouring ``w:val``."""
    settings = doc.xml("word/settings.xml")
    return word_property_on(first_child(settings, "evenAndOddHeaders", ns=WORDPROCESSINGML_NS))


_VML_GEOMETRY_TAGS = {
    "rect": "rect",
    "roundrect": "roundrect",
    "oval": "ellipse",
    "line": "line",
}

_VML_SHAPE_TYPE_GEOMETRIES = {"1": "rect", "2": "roundrect", "3": "ellipse", "20": "line"}
"""The ``o:spt`` numbers of the VML shape types that draw the shapes of :data:`_VML_GEOMETRY_TAGS`:
a ``v:shape`` drawing a rounded rectangle names a ``v:shapetype`` of ``o:spt="2"`` rather than
being a ``v:roundrect``."""


def _vml_shape_type_geometry(shape: ET.Element, shape_types: Mapping[str, ET.Element]) -> str:
    """The preset a ``v:shape`` draws through its own ``o:spt`` or the ``v:shapetype`` it names, or "".

    Word defines a shape type once, in the first drawing using it, and names a built-in one
    ``_x0000_t`` and its ``o:spt`` number, so a later drawing naming a type it does not define
    is read by that name.
    """
    spt = ns_attr(shape, OFFICE_NS, "spt", "")
    if not spt:
        reference = unqualified_attr(shape, "type", "").lstrip("#")
        shape_type = shape_types.get(reference)
        if shape_type is not None:
            spt = ns_attr(shape_type, OFFICE_NS, "spt", "")
        elif match := re.fullmatch(r"_x0000_t(\d+)", reference):
            spt = match.group(1)
    return _VML_SHAPE_TYPE_GEOMETRIES.get(spt.strip().split(".")[0], "")


WORD_PICTURE_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
"""The namespace of ``pic:pic``, a DrawingML picture."""


def word_drawing_picture_elements(drawing: ET.Element) -> list[ET.Element]:
    """The pictures one drawing shows itself: ``pic:pic`` and VML ``v:imagedata``.

    Only the markup Word shows is read. A picture inside a text box's
    content belongs to that text (and to the drawing nested there), not
    to the text box, and a shape filled with a picture (``a:blipFill`` in
    its ``spPr``) is a shape, not a picture.
    """
    parents = {child: parent for parent in drawing.iter() for child in parent}
    pictures: list[ET.Element] = []
    for element in word_effective_elements(drawing, {"pic", "imagedata"}):
        if element.tag not in {qname(WORD_PICTURE_NS, "pic"), qname(VML_NS, "imagedata")}:
            continue
        ancestor = parents.get(element)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is None:
            pictures.append(element)
    return pictures


def word_drawing_kinds(drawing: ET.Element) -> set[str]:
    """Structural kinds of one ``w:drawing`` or ``w:pict`` element.

    ``picture`` shows a picture of its own (:func:`word_drawing_picture_elements`),
    ``chart`` references a chart part,
    ``textbox`` holds text-box content, ``canvas`` is a drawing canvas,
    ``smartart`` references a diagram, and ``shape`` is a DrawingML or VML
    shape. A drawing can be several kinds at once; a text box is also a shape.
    A text box holding a picture, or a shape with a picture fill, is not a
    picture.
    """
    tags = {local_name(element.tag) for element in drawing.iter()}
    kinds: set[str] = set()
    if word_drawing_picture_elements(drawing):
        kinds.add("picture")
    if "chart" in tags:
        kinds.add("chart")
    if tags & {"txbx", "textbox", "txbxContent"}:
        kinds.add("textbox")
    if "wpc" in tags:
        kinds.add("canvas")
    if "relIds" in tags:
        kinds.add("smartart")
    if tags & {"wsp", "sp", "cxnSp"} or (
        tags & {"shape", "rect", "roundrect", "oval", "line"}
        and "imagedata" not in tags
    ):
        kinds.add("shape")
    return kinds


def word_drawing_geometries(drawing: ET.Element) -> set[str]:
    """Normalized preset geometry names one drawing declares.

    DrawingML ``prstGeom`` presets are read as written; VML ``rect``,
    ``roundrect``, ``oval`` and ``line`` elements map to the matching preset,
    and so does a ``v:shape`` of the shape type drawing one
    (:data:`_VML_SHAPE_TYPE_GEOMETRIES`).
    """
    geometries = {
        norm_key(unqualified_attr(element, "prst", ""))
        for element in descendants(drawing, "prstGeom")
    }
    shape_types = {
        unqualified_attr(element, "id", ""): element
        for element in drawing.iter(qname(VML_NS, "shapetype"))
    }
    for element in drawing.iter():
        if element.tag.startswith(f"{{{VML_NS}}}"):
            name = local_name(element.tag).lower()
            preset = (
                _vml_shape_type_geometry(element, shape_types)
                if name == "shape"
                else _VML_GEOMETRY_TAGS.get(name)
            )
            if preset:
                geometries.add(preset)
    geometries.discard("")
    return geometries


def word_drawing_shape_matches(
    drawing: ET.Element,
    shape_type: object,
) -> bool:
    """Return whether a drawing declares one exact preset geometry."""
    expected = norm_key(shape_type)
    return bool(expected) and expected in word_drawing_geometries(drawing)


def word_section_drawings(
    doc: OpenXmlPackage,
    section_index: int,
) -> list[ET.Element]:
    """Return drawings and pict elements from a selected section.

    ``section_index`` is resolved as :func:`word_select_section_indexes`
    resolves it: one-based, negative from the end, and 0 or an index past
    either end selects no section, so no drawing.
    """
    result: list[ET.Element] = []
    for section in word_select_sections(doc, {"section_index": section_index}):
        for block in section["blocks"]:
            result.extend(word_effective_elements(block, {"drawing", "pict"}))
    return result


def word_textbox_elements(
    doc: OpenXmlPackage,
    shape_name: str = "",
) -> list[ET.Element]:
    """Return structural text boxes, optionally selected by drawing metadata."""
    expected_name = norm_key(shape_name)
    return [
        drawing
        for drawing in word_effective_elements(
            doc.word_document(),
            {"drawing", "pict"},
        )
        if "textbox" in word_drawing_kinds(drawing)
        and (
            not expected_name
            or any(
                expected_name in norm_key(value)
                for value in word_drawing_name_values(drawing)
            )
        )
    ]


def word_mce_selected_branch(alternate: ET.Element) -> ET.Element | None:
    """The branch of an ``mc:AlternateContent`` Word reads (:func:`~.ooxml.mce_taken_branch`)."""
    return mce_taken_branch(alternate, "word")


WORD_RUN_OBJECTS = frozenset({qname(WORDPROCESSINGML_NS, "drawing"), qname(WORDPROCESSINGML_NS, "pict")})
"""Objects the schema allows only inside a run (``w:r``)."""

WORD_UNSHOWN_REVISIONS = frozenset(
    qname(WORDPROCESSINGML_NS, name)
    for name in (
        "del",
        "moveFrom",
        "delText",
        "delInstrText",
        "rPrChange",
        "pPrChange",
        "sectPrChange",
        "tblPrChange",
        "tblPrExChange",
        "tblGridChange",
        "trPrChange",
        "tcPrChange",
        "numberingChange",
        "cellDel",
    )
)
"""Tracked-revision markup whose content Word no longer shows: deleted and
moved-away content, deleted text and field instructions, and the former
properties a formatting change keeps for its record."""

OFFICE_MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
"""The namespace of Office Math (``m:oMath``) markup."""


def word_row_deleted(row: ET.Element) -> bool:
    """Whether a table row is a tracked deletion (``w:trPr/w:del``)."""
    return first_child(first_child(row, "trPr", ns=WORDPROCESSINGML_NS), "del", ns=WORDPROCESSINGML_NS) is not None


def _word_shown_children(parent: ET.Element, effective_parent: ET.Element) -> list[ET.Element]:
    """The children of ``parent`` Word shows; see :func:`word_shown_children`."""
    shown: list[ET.Element] = []
    for child in parent:
        if child.tag == qname(MARKUP_COMPATIBILITY_NS, "AlternateContent"):
            selected = word_mce_selected_branch(child)
            if selected is not None:
                shown.extend(_word_shown_children(selected, effective_parent))
            continue
        if child.tag in WORD_UNSHOWN_REVISIONS:
            continue
        if child.tag == qname(WORDPROCESSINGML_NS, "tr") and word_row_deleted(child):
            continue
        if child.tag in WORD_RUN_OBJECTS and effective_parent.tag != qname(WORDPROCESSINGML_NS, "r"):
            continue
        shown.append(child)
    return shown


def word_shown_children(element: ET.Element) -> list[ET.Element]:
    """The children of one element in the markup Word shows, in order.

    This is the one walk every Word selector reads the document through.
    An ``mc:AlternateContent`` stands for the children of the branch Word
    takes (:func:`word_mce_selected_branch`), so a text box offered both as
    an ``mc:Choice`` and as its ``mc:Fallback`` copy is read once. Tracked
    deletions and moved-away content (:data:`WORD_UNSHOWN_REVISIONS`), and
    a row whose deletion is tracked, are no longer shown. A ``w:drawing``
    or ``w:pict`` whose parent, once markup compatibility is resolved, is
    not a run is not shown either: the schema allows these objects only
    inside a ``w:r``, and LibreOffice drops one placed directly in a
    paragraph or cell.
    """
    return _word_shown_children(element, element)


def word_shown_descendants(root: ET.Element | None) -> list[ET.Element]:
    """Every element below ``root`` Word shows (:func:`word_shown_children`), in document order."""
    result: list[ET.Element] = []

    def visit(parent: ET.Element) -> None:
        for child in word_shown_children(parent):
            result.append(child)
            visit(child)

    if root is not None:
        visit(root)
    return result


def word_effective_elements(
    root: ET.Element | None,
    names: set[str],
) -> list[ET.Element]:
    """The elements below ``root`` with one of ``names`` (local names, case
    ignored) in the markup Word shows (:func:`word_shown_children`)."""
    wanted = {norm_key(name) for name in names}
    return [element for element in word_shown_descendants(root) if norm_key(local_name(element.tag)) in wanted]


WORD_TEXT_SKIPPED = frozenset(
    qname(WORDPROCESSINGML_NS, name)
    for name in ("pPr", "rPr", "sdtPr", "sdtEndPr", "tblPr", "trPr", "tcPr", "sectPr", "instrText", "rt")
)
"""What text is never read from: properties (whose ``w:tabs`` are tab stops,
not tab characters), field instructions, and a ruby's guide text (``w:rt``),
which is drawn above its base text (``w:rubyBase``) and is not part of it."""

WORD_TEXT_ELEMENTS = frozenset(
    {qname(WORDPROCESSINGML_NS, "t"), qname(OFFICE_MATH_NS, "t"), qname(DRAWINGML_NS, "t")}
)
"""The elements holding text: a run's ``w:t``, an equation's ``m:t`` and a
DrawingML shape's ``a:t``."""


def word_run_character_text(element: ET.Element) -> str | None:
    """The text one character element of a run shows, or None for any other element.

    A ``w:tab`` is a tab. A ``w:noBreakHyphen`` is a hyphen the line does
    not break at and reads as an ordinary one, so ``e-mail`` is found
    however its hyphen was typed. A ``w:sym`` shows the character its
    ``w:char`` gives in hex, "" when that is unreadable; a symbol font's
    glyph (Wingdings ``F04A``) has no ordinary character, so its code is
    kept as given and matches only the same symbol. A ``w:softHyphen`` is
    drawn only where a line breaks at it and is not text here.
    """
    if element.tag == qname(WORDPROCESSINGML_NS, "tab"):
        return "\t"
    if element.tag == qname(WORDPROCESSINGML_NS, "noBreakHyphen"):
        return "-"
    if element.tag == qname(WORDPROCESSINGML_NS, "sym"):
        try:
            return chr(int(ns_attr(element, WORDPROCESSINGML_NS, "char", "").strip(), 16))
        except (ValueError, OverflowError):
            return ""
    return None


def word_run_hidden_test(doc: OpenXmlPackage | None) -> Callable[[ET.Element, ET.Element | None], bool]:
    """A test of whether a run of one document is hidden with ``w:vanish``.

    The test takes the run and its paragraph. With ``doc`` the hidden state
    is resolved through the run's styles (:func:`word_run_toggle`), without
    it from the run's own properties; the styles are consulted only when
    one of them mentions ``w:vanish``, since otherwise the run's own
    properties decide. A run Word and LibreOffice would hide differently
    reads as shown, so its text stays findable.
    """
    styles = doc.xml("word/styles.xml") if doc is not None else None
    styles_hide = styles is not None and next(styles.iter(qname(WORDPROCESSINGML_NS, "vanish")), None) is not None

    def hidden(run: ET.Element, paragraph: ET.Element | None) -> bool:
        direct = first_child(first_child(run, "rPr", ns=WORDPROCESSINGML_NS), "vanish", ns=WORDPROCESSINGML_NS)
        if direct is not None or not styles_hide:
            return word_property_on(direct)
        return bool(word_run_toggle(doc, run, "vanish", paragraph))

    return hidden


def word_run_caps_test(doc: OpenXmlPackage | None) -> Callable[[ET.Element, ET.Element | None], bool]:
    """A test of whether a run of one document shows its letters upper-cased.

    That is the run's effective ``w:caps`` (All Caps, what LibreOffice's
    Case UPPERCASE writes), resolved as :func:`word_run_hidden_test`
    resolves ``w:vanish``. Small capitals (``w:smallCaps``) are left as
    stored: they draw a lower-case letter as a smaller capital, so the case
    the text was typed in still shows. A run the two applications would
    case differently reads as typed.
    """
    styles = doc.xml("word/styles.xml") if doc is not None else None
    styles_caps = styles is not None and next(styles.iter(qname(WORDPROCESSINGML_NS, "caps")), None) is not None

    def caps(run: ET.Element, paragraph: ET.Element | None) -> bool:
        direct = first_child(first_child(run, "rPr", ns=WORDPROCESSINGML_NS), "caps", ns=WORDPROCESSINGML_NS)
        if direct is not None or not styles_caps:
            return word_property_on(direct)
        return bool(word_run_toggle(doc, run, "caps", paragraph))

    return caps


WORD_NOTE_PARTS = ("footnotes", "endnotes", "comments")
"""The relationship kinds of the parts holding a document's footnotes, endnotes and comments, stories
of their own beside the body's."""

WORD_UNDRAWN_POINTS = 2.0
"""The type size below which a run's letters are specks: 1 pt text is a line of
dots nobody reads, so a phrase in it is not one the page shows (:func:`word_run_drawn_test`)."""

WORD_NEAR_WHITE_CHANNEL = 0xF0
"""The least every channel of a colour has for text in it to be lost on a white
page: ``F2F2F2`` (white darkened 5 %) is, ``D9D9D9`` and yellow are not."""


def word_page_color(doc: OpenXmlPackage, reader: str = "word") -> str:
    """The colour of the page a document's text is shown on, as ``reader`` paints it.

    The page colour (``w:background``) shows only where the settings'
    ``w:displayBackgroundShape`` turns its display on, in Word and in
    LibreOffice alike; otherwise, and for an ``auto`` page colour, the page
    is white.
    """
    if not word_property_on(
        first_child(doc.xml("word/settings.xml"), "displayBackgroundShape", ns=WORDPROCESSINGML_NS)
    ):
        return "FFFFFF"
    background = first_child(doc.word_document(), "background", ns=WORDPROCESSINGML_NS)
    color = word_color_attribute_rgb(doc, background, "color", reader)
    return "FFFFFF" if norm_key(color) in {"", "auto"} else color


def word_near_white(color: str | None) -> bool:
    """Whether a hex colour is white or nearly (:data:`WORD_NEAR_WHITE_CHANNEL`); anything else, or no colour, is not."""
    channels = _rgb_channels(color or "")
    return channels is not None and min(channels) >= WORD_NEAR_WHITE_CHANNEL


def _word_paints_dark(doc: OpenXmlPackage, shading: ET.Element | None) -> bool:
    """Whether a ``w:shd`` paints, in Word or in LibreOffice, a colour that is not near-white."""
    return any(
        not word_near_white(color)
        for reader in WORD_TABLE_STYLE_READERS
        for color in word_shading_colors(doc, shading, reader)
    )


def word_run_drawn_test(doc: OpenXmlPackage | None) -> Callable[[ET.Element, ET.Element | None], bool]:
    """A test of whether a run of one document draws letters a reader sees.

    The test takes the run and its paragraph. A run hidden with ``w:vanish``
    (:func:`word_run_hidden_test`) draws nothing, nor does one smaller than
    :data:`WORD_UNDRAWN_POINTS`, nor one whose letters are white or nearly
    (:func:`word_near_white`) on a white page with nothing behind them to
    show them on: no highlight, no run or paragraph shading, no shading of a
    cell it sits in, its table or its table's style, no text effect that
    outlines, fills or shadows its letters, and no text box around it, whose
    fill may be dark. It is what a seed guard's places mark undrawn
    (:data:`~..rules_common.TextSegments`), so that a 1 pt or white letter
    slipped into a phrase is seen through. Wherever one of these cannot be
    told the run counts as drawn, so text is never taken away from what a
    place shows on a guess. The run may stand in the body, a header or
    footer, or a note or comment (:data:`WORD_NOTE_PARTS`). Without ``doc``
    only the run's own ``w:vanish`` is read. A document stating, in those
    parts and its styles, no small size and no near-white ``w:val`` draws
    every shown run, and is not read further: a theme colour Word
    paints white is one LibreOffice paints as its ``w:val`` says, and text
    the two paint differently is not white.
    """
    hidden = word_run_hidden_test(doc)
    if doc is None:
        return lambda run, paragraph: not hidden(run, paragraph)
    notes = [path for kind in WORD_NOTE_PARTS for path in doc.related_part_paths("word/document.xml", kind)]
    stories = [doc.word_document(), *(doc.xml(path) for path in (*doc.word_headers_footers(), *notes))]
    stories = [root for root in stories if root is not None]
    roots = [*stories, *(root for root in (doc.xml("word/styles.xml"),) if root is not None)]
    sized = any(
        (value := word_half_points_measure_value(ns_attr(size, WORDPROCESSINGML_NS, "val", ""))) is not None
        and value < 2 * WORD_UNDRAWN_POINTS
        for root in roots
        for name in ("sz", "szCs")
        for size in root.iter(qname(WORDPROCESSINGML_NS, name))
    )
    light = any(
        word_near_white(ns_attr(color, WORDPROCESSINGML_NS, "val", ""))
        for root in roots
        for color in root.iter(qname(WORDPROCESSINGML_NS, "color"))
    )
    boxed: set[ET.Element] | None = None
    white_page: bool | None = None

    def on_white(run: ET.Element, paragraph: ET.Element | None) -> bool:
        nonlocal boxed, white_page
        if white_page is None:
            white_page = all(word_near_white(word_page_color(doc, reader)) for reader in WORD_TABLE_STYLE_READERS)
        if not white_page or paragraph is None:
            return False
        if boxed is None:
            boxed = {
                item
                for root in stories
                for content in root.iter()
                if content.tag in _WORD_TEXT_BOX_CONTENT_TAGS
                for item in content.iter(qname(WORDPROCESSINGML_NS, "p"))
            }
        if paragraph in boxed:
            return False
        sources = word_run_property_sources(doc, run, paragraph)
        highlight = word_resolved_element(sources, "highlight")
        if highlight is not None and not word_near_white(
            WORD_HIGHLIGHT_COLORS.get(ns_attr(highlight, WORDPROCESSINGML_NS, "val", "").strip(), "FFFFFF") or "FFFFFF"
        ):
            return False
        if _word_paints_dark(doc, word_resolved_element(sources, "shd")) or _word_paints_dark(
            doc, word_resolved_element(word_paragraph_property_sources(doc, paragraph), "shd")
        ):
            return False
        if word_run_text_effect_matches(doc, run, paragraph, "any") or any(
            word_resolved_toggle(sources, name) for name in ("emboss", "imprint")
        ):
            return False
        shading_tag = qname(WORDPROCESSINGML_NS, "shd")
        for position in word_paragraph_cell_positions(doc, paragraph):
            rows = word_table_rows(position.table)
            row = rows[position.row] if position.row < len(rows) else None
            cells = word_row_cells(row)
            cell = cells[position.column] if position.column < len(cells) else None
            holders = [
                first_child(cell, "tcPr", ns=WORDPROCESSINGML_NS),
                first_child(row, "tblPrEx", ns=WORDPROCESSINGML_NS),
                first_child(position.table, "tblPr", ns=WORDPROCESSINGML_NS),
                *word_style_chain(doc, word_table_style(doc, position.table)),
            ]
            if cell is None or any(
                _word_paints_dark(doc, shading)
                for holder in holders
                if holder is not None
                for shading in holder.iter(shading_tag)
            ):
                return False
        return True

    def drawn(run: ET.Element, paragraph: ET.Element | None) -> bool:
        if hidden(run, paragraph):
            return False
        if sized and 0 <= word_run_size(doc, run, paragraph) < WORD_UNDRAWN_POINTS:
            return False
        if light:
            color = word_run_shown_color(doc, run, paragraph)
            if word_near_white(color) and on_white(run, paragraph):
                return False
        return True

    return drawn


def word_shown_text_pieces(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
    *,
    nested_paragraphs: bool = True,
) -> list[tuple[ET.Element, str]]:
    """The text below ``root`` Word shows, as (element, text) pieces in order.

    Only the markup Word shows is read (:func:`word_shown_children`). A
    ``w:t`` or ``m:t`` shows its text, and a tab, hyphen or symbol the
    character :func:`word_run_character_text` gives it; field instructions
    and properties show nothing, while a field's cached result is document
    text. A ruby's text is its base text, not the guide drawn above it. A
    run hidden with ``w:vanish`` is not shown (:func:`word_run_hidden_test`),
    and a run in All Caps shows its letters upper-cased
    (:func:`word_run_caps_test`), so a case-sensitive reading sees the case
    the page shows. Without ``nested_paragraphs`` a paragraph nested below
    ``root`` -- a text box's -- is left out, because its text belongs to
    that paragraph.
    """
    if root is None:
        return []
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    run_tag = qname(WORDPROCESSINGML_NS, "r")
    hidden = word_run_hidden_test(doc)
    caps = word_run_caps_test(doc)
    pieces: list[tuple[ET.Element, str]] = []

    def visit(node: ET.Element, paragraph: ET.Element | None, upper: bool) -> None:
        # ``upper`` is the All Caps state of the run ``node`` is, and holds
        # only for that run's own characters: a drawing anchored in the run
        # formats its text apart from it.
        for child in word_shown_children(node):
            if child.tag in WORD_TEXT_SKIPPED:
                continue
            if child.tag == paragraph_tag and not nested_paragraphs:
                continue
            if child.tag == run_tag and hidden(child, paragraph):
                continue
            if child.tag in WORD_TEXT_ELEMENTS:
                pieces.append((child, (child.text or "").upper() if upper else child.text or ""))
            elif (character := word_run_character_text(child)) is not None:
                pieces.append((child, character.upper() if upper else character))
            elif child.tag == run_tag:
                visit(child, paragraph, caps(child, paragraph))
            else:
                visit(child, child if child.tag == paragraph_tag else paragraph, False)

    visit(root, root if root.tag == paragraph_tag else None, root.tag == run_tag and caps(root, None))
    return pieces


def word_effective_parent(
    element: ET.Element | None,
    parents: Mapping[ET.Element, ET.Element],
) -> ET.Element | None:
    """Return an element's parent once markup-compatibility wrappers are resolved.

    An ``mc:Choice`` or ``mc:Fallback`` stands in the place of its
    ``mc:AlternateContent``, so the element the chosen content belongs to is
    the one above the wrapper.
    """
    parent = parents.get(element) if element is not None else None
    while parent is not None and parent.tag.startswith(f"{{{MARKUP_COMPATIBILITY_NS}}}"):
        parent = parents.get(parent)
    return parent


WORD_VML_NAMED_SHAPES = frozenset(
    {"shape", "rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "image"}
)
"""VML shape elements, each of which Word names in its Selection Pane."""


def word_drawing_name_values(drawing: ET.Element, *, include_alt_text: bool = True) -> list[str]:
    """Return names and accessibility labels attached to one drawing.

    A DrawingML ``wp:docPr`` or ``cNvPr`` carries a name, title,
    description and id. A VML shape -- ``v:shape`` or a predefined one such
    as ``v:rect``, ``v:roundrect`` or ``v:oval`` (:data:`WORD_VML_NAMED_SHAPES`)
    -- has no name attribute: Word keeps the name its Selection Pane shows in
    ``id`` (``Text Box 2``), and ``title`` and ``alt`` are its alt text.

    ``include_alt_text`` false drops the alternative-text labels (a DrawingML
    ``title`` and ``descr``, a VML ``title`` and ``alt``), leaving the name and
    id a drawing is identified by. A rule that asserts the alternative text
    selects by that identity, so writing the asserted text on the wrong
    drawing does not make it answer to the name.
    """
    labels = ("name", "id") if not include_alt_text else ("name", "title", "descr", "id")
    vml_labels = ("id",) if not include_alt_text else ("id", "title", "alt")
    values: list[str] = []
    for element in drawing.iter():
        vml = element.tag.startswith(f"{{{VML_NS}}}")
        if vml:
            if local_name(element.tag) not in WORD_VML_NAMED_SHAPES:
                continue
        elif local_name(element.tag) not in {"docPr", "cNvPr", "shape"}:
            continue
        for name in vml_labels if vml else labels:
            value = unqualified_attr(element, name, "")
            if value:
                values.append(value)
    return values


def word_drawing_part_path(
    doc: OpenXmlPackage,
    drawing: ET.Element,
) -> str:
    """Return the package part that owns one parsed drawing element."""
    for path in ["word/document.xml"] + doc.word_headers_footers():
        root = doc.xml(path)
        if root is not None and any(element is drawing for element in root.iter()):
            return path
    return ""


def word_drawing_media_paths(
    doc: OpenXmlPackage,
    drawing: ET.Element,
) -> list[str]:
    """Return media paths referenced by a drawing."""
    paths: list[str] = []
    part = word_drawing_part_path(doc, drawing)
    for rel_id in [
        ns_attr(elem, REL_NS, "embed", "")
        or ns_attr(elem, REL_NS, "link", "")
        or ns_attr(elem, REL_NS, "id", "")
        for elem in descendants(drawing, "blip") + descendants(drawing, "imagedata")
    ]:
        if not rel_id:
            continue
        rel = doc.rels(part).get(rel_id) if part else None
        path = rel.get("path", "") if rel else ""
        if path:
            paths.append(path)
    return paths


def word_part_has_picture(doc: OpenXmlPackage, path: str) -> bool:
    """Return whether a package part shows a picture.

    A picture is an ``a:blip`` or ``v:imagedata`` in the markup Word renders
    whose relationship names an image the package holds, or an image linked
    from outside it. A drawing that is only a shape or a text box shows no
    picture, and an image relationship nothing in the part refers to -- what
    deleting a picture's run leaves behind -- shows nothing either.
    """
    root = doc.xml(path)
    if root is None:
        return False
    return any(
        word_element_shows_image(doc, path, element)
        for element in word_effective_elements(root, {"blip", "imagedata"})
    )


def word_element_shows_image(doc: OpenXmlPackage, path: str, element: ET.Element) -> bool:
    """Whether one ``a:blip`` or ``v:imagedata`` of a part draws an image.

    It does when one of its relationships names an image the package holds,
    or an image linked from outside it.
    """
    rels = doc.rels(path)
    for rel_id in (
        ns_attr(element, REL_NS, "embed", ""),
        ns_attr(element, REL_NS, "link", ""),
        ns_attr(element, REL_NS, "id", ""),
    ):
        rel = rels.get(rel_id) if rel_id else None
        if rel is None or not rel["type"].endswith("/image"):
            continue
        if rel["mode"].lower() == "external" or doc.has(rel["path"]):
            return True
    return False


class WordSection(TypedDict):
    paragraphs: list[ET.Element]
    tables: list[ET.Element]
    blocks: list[ET.Element]
    sectPr: ET.Element | None


def word_sections(doc: OpenXmlPackage) -> list[WordSection]:
    """Return section metadata with sectPr elements and block ranges."""
    root = doc.word_document()
    body = first_descendant(root, "body")
    sections: list[WordSection] = []
    paragraphs: list[ET.Element] = []
    tables: list[ET.Element] = []
    blocks: list[ET.Element] = []
    body_sect: ET.Element | None = None
    if body is None:
        return sections
    for child in child_elements(body):
        if local_name(child.tag) == "sectPr":
            body_sect = child
            continue
        for block in word_body_block_items(child):
            if local_name(block.tag) == "tbl":
                tables.append(block)
                blocks.append(block)
                continue
            if local_name(block.tag) != "p":
                continue
            paragraphs.append(block)
            blocks.append(block)
            ppr = first_child(block, "pPr")
            sect_pr = first_child(ppr, "sectPr") if ppr is not None else None
            if sect_pr is not None:
                sections.append({"paragraphs": paragraphs, "tables": tables, "blocks": blocks, "sectPr": sect_pr})
                paragraphs = []
                tables = []
                blocks = []
    if paragraphs or tables or body_sect is not None:
        sections.append({"paragraphs": paragraphs, "tables": tables, "blocks": blocks, "sectPr": body_sect})
    return sections


def word_select_section_indexes(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[int]:
    """Return one-based indexes selected by text, indexes, or all sections."""
    sections = word_sections(doc)
    if "text" in params:
        paragraph = word_paragraph_by_text(
            doc,
            params["text"],
            params.get("occurrence", 1),
        )
        section = (
            word_section_containing_paragraph(doc, paragraph)
            if paragraph is not None
            else None
        )
        if section is None:
            return []
        return [
            index
            for index, candidate in enumerate(sections, start=1)
            if candidate["sectPr"] is section["sectPr"]
            and (
                candidate["sectPr"] is not None
                or any(
                    left is right
                    for left in candidate["blocks"]
                    for right in section["blocks"]
                )
            )
        ]

    raw_indexes: Sequence[object]
    if "section_indexes" in params:
        value = params["section_indexes"]
        raw_indexes = (
            value
            if isinstance(value, Sequence) and not isinstance(value, str)
            else []
        )
    elif "section_index" in params:
        raw_indexes = [params["section_index"]]
    else:
        return list(range(1, len(sections) + 1))

    indexes: list[int] = []
    for raw in raw_indexes:
        if type(raw) is not int or raw == 0 or abs(raw) > len(sections):
            return []
        index = raw if raw > 0 else len(sections) + raw + 1
        if index not in indexes:
            indexes.append(index)
    return indexes


def word_select_sections(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[WordSection]:
    """Select sections through the shared Word section selector."""
    sections = word_sections(doc)
    return [sections[index - 1] for index in word_select_section_indexes(doc, params)]


def word_section_part_paths(
    doc: OpenXmlPackage,
    section_index: int,
    part_kind: str,
    ref_type: object,
) -> list[str]:
    """Return explicit or inherited section header/footer part paths."""
    sections = word_sections(doc)
    indexes = range(1, len(sections) + 1) if section_index <= 0 else [section_index]
    ref_types = split_values(ref_type) or [ref_type]
    paths: list[str] = []
    for index in indexes:
        for ref in ref_types:
            path = word_section_reference_part_path(doc, index, part_kind, ref)
            if path and doc.has(path) and path not in paths:
                paths.append(path)
    return paths


def word_section_reference_part_path(
    doc: OpenXmlPackage,
    section_index: int,
    part_kind: str,
    ref_type: object,
    seen: set[tuple[int, str, str]] | None = None,
) -> str:
    """Resolve a section header/footer reference with inheritance rules."""
    sections = word_sections(doc)
    if not sections:
        return ""
    if section_index <= 0 or section_index > len(sections):
        return ""
    requested = word_reference_type_name(ref_type)
    seen = set(seen or ())
    key = (section_index, part_kind, requested)
    if key in seen:
        return ""
    seen.add(key)
    has_title_page = word_section_has_title_page(sections[section_index - 1]["sectPr"])
    even_and_odd = word_settings_even_and_odd(doc)
    if requested == "first" and not has_title_page:
        return word_section_reference_part_path(doc, section_index, part_kind, "default", seen)
    if requested == "even" and not even_and_odd:
        return word_section_reference_part_path(doc, section_index, part_kind, "default", seen)
    explicit = word_section_explicit_part_path(doc, sections[section_index - 1]["sectPr"], part_kind, requested)
    if explicit is not None:
        return explicit
    if requested in ("first", "even"):
        for previous in range(section_index - 1, 0, -1):
            inherited = word_section_explicit_part_path(
                doc,
                sections[previous - 1]["sectPr"],
                part_kind,
                requested,
            )
            if inherited is not None:
                return inherited
        return ""
    if section_index <= 1:
        return ""
    return word_section_reference_part_path(doc, section_index - 1, part_kind, requested, seen)


def word_section_explicit_part_path(
    doc: OpenXmlPackage,
    sect_pr: ET.Element | None,
    part_kind: str,
    requested: str,
) -> str | None:
    """Return an explicitly referenced header or footer part path."""
    rels = doc.rels("word/document.xml")
    for ref in child_elements(sect_pr, f"{part_kind}Reference"):
        if word_reference_type_name(
            ns_attr(ref, WORDPROCESSINGML_NS, "type", "") or "default"
        ) != requested:
            continue
        rel = rels.get(ns_attr(ref, REL_NS, "id", ""))
        return rel.get("path", "") if rel else ""
    return None


def word_section_has_title_page(sect_pr: ET.Element | None) -> bool:
    """Return whether a section has a distinct title-page part.

    ``w:titlePg`` is an on/off property, so ``w:val="0"`` switches the first
    page back to the default header and footer.
    """
    title_page = first_child(sect_pr, "titlePg")
    if title_page is None:
        title_page = first_child(sect_pr, "titlePage")
    return word_property_on(title_page)


def word_textboxes_found_again(
    doc: OpenXmlPackage,
    matches: Callable[[OpenXmlPackage, ET.Element], bool],
    seed: OpenXmlPackage | None = None,
) -> list[ET.Element]:
    """The text boxes of ``doc`` that ``matches`` selects, and the ones it selects in ``seed`` found again.

    A rule names a text box by its name or title, which LibreOffice does not
    keep for every box: it saves a VML box (named by its ``id``, titled by
    its ``title``) as a DrawingML shape named ``Frame1``. So, given the seed,
    each box ``matches`` selects there is found again in ``doc`` as well --
    the box showing the same text, else, when ``doc`` has as many boxes as
    the seed, the box in the same place among them. ``matches`` is asked
    with the package the box belongs to. The boxes come in document order.
    """
    boxes = word_textbox_elements(doc)
    found = [box for box in boxes if matches(doc, box)]
    if seed is None:
        return found
    originals = word_textbox_elements(seed)
    shown = [norm_key(word_element_display_text(box, doc)) for box in boxes]
    for position, original in enumerate(originals):
        if not matches(seed, original):
            continue
        text = norm_key(word_element_display_text(original, seed))
        counterpart = next((box for box, box_text in zip(boxes, shown) if box_text == text), None)
        if counterpart is None and len(boxes) == len(originals):
            counterpart = boxes[position]
        if counterpart is not None:
            found.append(counterpart)
    return [box for box in boxes if any(box is chosen for chosen in found)]


def word_textbox_paragraph_matching(
    doc: OpenXmlPackage,
    box_name: str,
    text: str,
    occurrence: int = 1,
    seed: OpenXmlPackage | None = None,
) -> ET.Element | None:
    """Return the best matching paragraph inside a text box.

    ``box_name`` narrows the text boxes searched to those whose name, title,
    description or id, or whose own text, contains it; given ``seed``, the
    boxes it selects there are found again (:func:`word_textboxes_found_again`),
    since LibreOffice renames a VML box when it saves. A paragraph's text is
    matched as the body's selectors match it, whitespace and letter case
    ignored (:func:`~..rules_common.norm_key`), so a paragraph shown in All
    Caps is found by the text it was typed in. Where the text boxes show
    ``text`` in more places than the seed's did
    (:func:`word_textbox_text_outgrows_seed`) none is selected: a text box
    the submission adds holding the text formatted as asked -- a tenth of a
    millimetre high, behind a picture, in 1 pt type -- would otherwise be
    the one found.
    """
    wanted = norm_key(text)
    occurrence = max(1, occurrence)
    box_key = norm_key(box_name)
    if word_textbox_text_outgrows_seed(doc, text):
        return None

    def selected(package: OpenXmlPackage, textbox: ET.Element) -> bool:
        return not box_key or any(
            box_key in norm_key(value)
            for value in (*word_drawing_name_values(textbox), word_element_display_text(textbox, package))
        )

    matches = []
    for textbox in word_textboxes_found_again(doc, selected, seed if box_key else None):
        for paragraph in word_effective_elements(textbox, {"p"}):
            if paragraph.tag != qname(WORDPROCESSINGML_NS, "p"):
                continue
            paragraph_text = norm_key(word_paragraph_text(paragraph, doc))
            if wanted and wanted in paragraph_text:
                matches.append((paragraph_text != wanted, len(paragraph_text), paragraph))
    matches.sort(key=lambda item: (item[0], item[1]))
    return matches[occurrence - 1][2] if len(matches) >= occurrence else None


def word_textbox_paragraphs(doc: OpenXmlPackage) -> list[ET.Element]:
    """The paragraphs of every text box of the body (:func:`word_textbox_elements`), in document order."""
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    return [
        paragraph
        for textbox in word_textbox_elements(doc)
        for paragraph in word_effective_elements(textbox, {"p"})
        if paragraph.tag == paragraph_tag
    ]


def word_textbox_text_outgrows_seed(doc: OpenXmlPackage, text: object) -> bool:
    """Whether the body's text boxes show ``text`` in more places than the seed's did.

    A text-box selector finds text in every text box, or in those a name
    picks, which a box the submission adds can be given; so the paragraphs
    of every text box (:func:`word_textbox_paragraphs`), read as
    :func:`word_guarded_places` reads them, are compared with the seed's by
    :func:`~..rules_common.phrase_places_outgrow_seed`.
    """
    return phrase_places_outgrow_seed(doc, text, lambda package: word_guarded_places(package, word_textbox_paragraphs))


def word_numbering_level_from_num_pr(
    doc: OpenXmlPackage,
    num_pr: ET.Element,
    style_id: str = "",
) -> ET.Element | None:
    """Resolve numbering properties to the level Word numbers with.

    ``style_id`` names the paragraph style the properties came from; when
    they state no ``w:ilvl`` the level is the one bound to that style (see
    :func:`word_numbering_level_by_num_id`).
    """
    num_id = ns_attr(
        first_child(num_pr, "numId"), WORDPROCESSINGML_NS, "val", ""
    )
    if not num_id:
        return None
    ilvl = ns_attr(first_child(num_pr, "ilvl"), WORDPROCESSINGML_NS, "val", "")
    return word_numbering_level_by_num_id(doc, num_id, ilvl, style_id=style_id)


def word_section_containing_paragraph(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> WordSection | None:
    """Return the section whose blocks contain a paragraph, nested ones included."""
    if paragraph is None:
        return None
    for section in word_sections(doc):
        if any(
            element is paragraph
            for block in section["blocks"]
            for element in block.iter()
        ):
            return section
    return None


WORD_ALIGNMENT_ALIASES = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "both",
    "justify": "both",
    "distribute": "distribute",
}


def word_alignment_key(value: object) -> str:
    """Canonical alignment for an OOXML justification value or rule label."""
    key = str(value or "").strip().lower().replace(" ", "").replace("_", "")
    return WORD_ALIGNMENT_ALIASES.get(key, key)


def compare_word_justification(actual: str, expected: str) -> bool:
    """Compare a stated table justification (``ST_JcTable``, "" when unstated) with an expected one.

    The stated value is read as the schema spells it (:func:`word_schema_values`):
    one outside the enumeration, such as ``Center``, is no justification the
    applications apply and matches nothing. The expected value is read
    through the aliases a task gives it in.
    """
    if actual and actual not in word_schema_values("ST_JcTable"):
        return False
    return (word_alignment_key(actual) or "left") == word_alignment_key(expected)


def word_shown_alignment(sources: Sequence[ET.Element]) -> str:
    """The canonical alignment a paragraph with these property sources shows.

    The nearest source stating ``w:jc`` decides it, so a table style's
    alignment reaches the paragraphs of its cells (see
    :func:`word_paragraph_property_sources`), and unstated alignment is the
    leading edge. A right-to-left paragraph (an effective ``w:bidi``) leads
    from the right, and its ``left`` and ``right`` name the leading and
    trailing edges: LibreOffice shows ``start``, ``left`` and an unstated
    alignment there at the right margin and ``end`` and ``right`` at the
    left one, so left and right swap.

    A ``w:jc`` value outside ``ST_Jc`` as the schema spells it
    (:func:`word_schema_values`), such as ``justify`` or ``Center``, is no
    alignment the applications apply -- LibreOffice shows such a paragraph
    left-aligned -- so the alignment cannot be told and is "", which no
    expected alignment matches.
    """
    stated = word_resolved_attributes(sources, "jc", ("val",)).get("val")
    if stated is not None and stated not in word_schema_values("ST_Jc"):
        return ""
    key = word_alignment_key(stated) or "left"
    if word_resolved_toggle(sources, "bidi"):
        return {"left": "right", "right": "left"}.get(key, key)
    return key


def word_paragraph_justification(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> str:
    """Return the canonical justification a paragraph shows (:func:`word_shown_alignment`)."""
    return word_shown_alignment(word_paragraph_property_sources(doc, paragraph))


def word_paragraph_keep_next(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> bool:
    """Return whether a paragraph keeps with the next paragraph.

    The nearest property source stating ``w:keepNext`` decides it, so the
    setting is inherited through the style's ``w:basedOn`` chain.
    """
    return word_resolved_toggle(word_paragraph_property_sources(doc, paragraph), "keepNext")


def word_level_number_format(level: ET.Element | None) -> str:
    """The ``ST_NumberFormat`` one numbering level numbers with.

    Word 2010 and later write a custom format such as ``001, 002`` as an
    ``mc:AlternateContent`` whose fallback is the nearest built-in format, and
    that fallback is the value a task can name. A level stating no format
    numbers in decimal, which is the schema default.
    """
    if level is None:
        return ""
    direct = first_child(level, "numFmt", ns=WORDPROCESSINGML_NS)
    if direct is None:
        direct = next(
            (
                element
                for choice in child_elements(level, "AlternateContent", ns=MARKUP_COMPATIBILITY_NS)
                for element in descendants(first_child(choice, "Fallback", ns=MARKUP_COMPATIBILITY_NS), "numFmt")
            ),
            None,
        )
    return ns_attr(direct, WORDPROCESSINGML_NS, "val", "") or "decimal"


CHINESE_DIGITS = "〇一二三四五六七八九"
CHINESE_LEGAL_DIGITS = {
    "chineselegalsimplified": "零壹贰叁肆伍陆柒捌玖",
    "ideographlegaltraditional": "零壹貳參肆伍陸柒捌玖",
}
"""The financial digits each legal Chinese format counts with, tens written ``拾``."""
HEAVENLY_STEMS = "甲乙丙丁戊己庚辛壬癸"
EARTHLY_BRANCHES = "子丑寅卯辰巳午未申酉戌亥"
CIRCLED_IDEOGRAPHS = "㊀㊁㊂㊃㊄㊅㊆㊇㊈㊉"
ROMAN_NUMERALS = (
    (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
    (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
)


def word_number_forms(number: int, number_format: str) -> tuple[str, ...]:
    """How a numbering format writes one number, or () for a form not rendered here.

    Letters repeat past Z the way Word writes them (``AA``, ``BB``), and the
    Chinese counting and legal forms cover numbers below one hundred. A form
    is rendered only where Word and LibreOffice show the same label, or as
    each label one of them shows: ``ideographDigital`` writes ten as ``一〇``
    in Word and ``十`` in LibreOffice, so it is rendered below ten only, and
    ``ideographEnclosedCircle`` is Word's circled ideograph ``㊀`` and
    LibreOffice's circled digit ``①``, either of which is the label.
    """
    key = norm_key(number_format)
    if key in {"decimal", "decimalhalfwidth"}:
        return (str(number),)
    if key == "decimalzero":
        return (f"{number:02d}" if 0 <= number < 10 else str(number),)
    if key == "decimalfullwidth" and number >= 0:
        return ("".join(chr(ord(digit) - ord("0") + ord("０")) for digit in str(number)),)
    if key in {"decimalenclosedcircle", "decimalenclosedcirclechinese"} and 1 <= number <= 20:
        return (chr(ord("①") + number - 1),)
    if key == "ideographenclosedcircle" and 1 <= number <= 10:
        return (CIRCLED_IDEOGRAPHS[number - 1], chr(ord("①") + number - 1))
    if key in {"upperletter", "lowerletter"} and number >= 1:
        letter = chr(ord("A") + (number - 1) % 26) * ((number - 1) // 26 + 1)
        return (letter if key == "upperletter" else letter.lower(),)
    if key in {"upperroman", "lowerroman"} and 1 <= number < 4000:
        roman = ""
        remainder = number
        for value, numeral in ROMAN_NUMERALS:
            count, remainder = divmod(remainder, value)
            roman += numeral * count
        return (roman if key == "upperroman" else roman.lower(),)
    if key in {
        "chinesecounting", "chinesecountingthousand", "japanesecounting",
        "taiwanesecounting", "taiwanesecountingthousand",
    } and 0 <= number < 100:
        if number < 10:
            return (CHINESE_DIGITS[number],)
        tens, ones = divmod(number, 10)
        return ((CHINESE_DIGITS[tens] if tens > 1 else "") + "十" + (CHINESE_DIGITS[ones] if ones else ""),)
    if key == "ideographdigital" and 1 <= number <= 9:
        return (CHINESE_DIGITS[number],)
    if key in CHINESE_LEGAL_DIGITS and 1 <= number < 100:
        digits = CHINESE_LEGAL_DIGITS[key]
        tens, ones = divmod(number, 10)
        return ((digits[tens] + "拾" if tens else "") + (digits[ones] if ones else ""),)
    if key == "ideographtraditional" and 1 <= number <= 10:
        return (HEAVENLY_STEMS[number - 1],)
    if key == "ideographzodiac" and 1 <= number <= 12:
        return (EARTHLY_BRANCHES[number - 1],)
    return ()


WORD_NUMBER_FORMAT_LABEL_RANGE = range(1, 100)
"""The numbers two numbering formats are compared on by the labels they show."""


def word_number_formats_match(actual: object, expected: object) -> bool:
    """Whether a level numbering in format ``actual`` shows the numbering ``expected`` names.

    Formats are compared by name, case ignored, and also by the labels they
    show: two formats that write every number from 1 to 99 alike
    (:func:`word_number_forms`) number a list the same way, as
    ``chineseCounting``, ``chineseCountingThousand`` and
    ``taiwaneseCountingThousand`` all write 一、二、三, and LibreOffice saves
    one of them as another. A number neither format renders here -- a
    circled one past 20 -- is left out, so ``decimalEnclosedCircleChinese``,
    which LibreOffice saves as ``decimalEnclosedCircle``, matches it over
    the twenty both write as ①..⑳; a number only one of them renders is
    one they do not write alike.
    """
    actual_key, expected_key = norm_key(actual), norm_key(expected)
    if not actual_key or not expected_key:
        return False
    if actual_key == expected_key:
        return True
    labels = [
        (word_number_forms(number, actual_key), word_number_forms(number, expected_key))
        for number in WORD_NUMBER_FORMAT_LABEL_RANGE
    ]
    compared = [pair for pair in labels if any(pair)]
    return bool(compared) and all(actual_labels == expected_labels for actual_labels, expected_labels in compared)


WORD_SYMBOL_FONT_CHARACTERS: dict[str, dict[int, str]] = {
    "symbol": {
        start + offset: glyph
        for start, glyphs in SYMBOL_FONT_CODES
        for offset, glyph in enumerate(glyphs)
        if glyph != "\0"
    },
    "wingdings": {
        0x6C: "●", 0x6D: "❍", 0x6E: "■", 0x6F: "□", 0x70: "◻", 0x71: "❑",
        0x72: "❒", 0x73: "⬧", 0x74: "⧫", 0x75: "◆", 0x76: "❖", 0x77: "⬥",
        0x9F: "•", 0xA1: "○", 0xA4: "◉", 0xA5: "◎", 0xA7: "▪", 0xA8: "◻",
        0xAA: "✦", 0xAB: "★", 0xD8: "➢", 0xE8: "➔", 0xFB: "✗", 0xFC: "✓",
        0xFD: "☒", 0xFE: "☑",
    },
    "wingdings2": {0x4F: "✗", 0x50: "✓", 0x52: "☑", 0x53: "☒", 0x54: "☒", 0xA3: "□"},
    "wingdings3": {
        0x70: "▲", 0x71: "▼", 0x72: "△", 0x73: "▽", 0x74: "◀", 0x75: "▶", 0x76: "◁", 0x77: "▷",
    },
}
"""What each symbol-encoded font draws, by code: all of Symbol (the table a
slide's bullet is read with), and in Wingdings, Wingdings 2 and Wingdings 3
the shapes a bullet is set with --
dots, squares, boxes, diamonds, stars, arrowheads, triangles, check marks
and crosses -- among them the codes LibreOffice saves its own bullets as
(its round bullet as Symbol ``U+F0B7``, its square and diamond as
Wingdings ``n`` and ``u``)."""

OPENSYMBOL_PRIVATE_CHARACTERS = {
    0xE006: "➔", 0xE007: "✓", 0xE008: "●", 0xE00A: "■", 0xE00C: "◆", 0xE00D: "❖",
}
"""What OpenSymbol draws at the private-use codes of LibreOffice's bullet
palette. OpenSymbol is otherwise a Unicode font, drawing each character as
itself."""

WORD_BULLET_GLYPH_FAMILIES = ("•●∙", "■▪", "□◻☐", "◆⬥", "✓✔", "✗✘")
"""Characters that name one bullet shape drawn at different sizes: a solid
round bullet, a solid square, a hollow square or box, a diamond, a check
mark and a cross. A bullet is drawn at the size the paragraph sets, so which
of them a file stores, or a task names, does not change the shape shown."""


def word_symbol_font_text(text: str, font: str) -> str:
    """The characters ``text`` set in ``font`` draws.

    Symbol and the Wingdings fonts are symbol-encoded: they draw their glyphs
    by their code, which a file stores either as the code itself or moved to
    ``U+F000`` upwards, as Word and LibreOffice write a Symbol bullet
    (``U+F0B7`` draws the round bullet ``•``). A code with no character
    listed for the font, and text in any other font, is kept as stored.
    """
    key = canonical_font(font)
    if key == "opensymbol":
        return "".join(OPENSYMBOL_PRIVATE_CHARACTERS.get(ord(char), char) for char in text)
    characters = WORD_SYMBOL_FONT_CHARACTERS.get(key)
    if characters is None:
        return text
    return "".join(
        characters.get(ord(char) - 0xF000 if 0xF020 <= ord(char) <= 0xF0FF else ord(char), char)
        for char in text
    )


def bullet_shape_text(text: str) -> str:
    """``text`` with each bullet character replaced by the first of its family (:data:`WORD_BULLET_GLYPH_FAMILIES`)."""
    return "".join(
        next((family[0] for family in WORD_BULLET_GLYPH_FAMILIES if char in family), char) for char in text
    )


def word_level_shown_text(level: ET.Element, text: str | None = None) -> str:
    """The characters one numbering level's ``w:lvlText``, or ``text`` set as its label, draws, placeholders kept.

    The label is drawn in the level's own run font, so a bullet stored as a
    code of a symbol-encoded font is the character that font draws there
    (:func:`word_symbol_font_text`). The ``w:ascii`` font draws the label's
    ASCII characters and the ``w:hAnsi`` font the others, as Word picks a
    font slot per character.
    """
    if text is None:
        text = ns_attr(first_child(level, "lvlText", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
    fonts = first_child(first_child(level, "rPr", ns=WORDPROCESSINGML_NS), "rFonts", ns=WORDPROCESSINGML_NS)
    ascii_font = ns_attr(fonts, WORDPROCESSINGML_NS, "ascii", "")
    other_font = ns_attr(fonts, WORDPROCESSINGML_NS, "hAnsi", "") or ascii_font
    return "".join(
        word_symbol_font_text(char, ascii_font if char.isascii() else other_font) for char in text
    )


def word_numbering_level_text_matches(level: ET.Element | None, expected: object) -> bool:
    """Whether one numbering level's text is ``expected``.

    An ``expected`` written with a ``%N`` placeholder is the level's
    ``w:lvlText`` itself and is compared whole, so ``%1`` is not ``%1.`` and
    ``%1.%2.`` is not ``%1.``. Otherwise it is the label the reader sees: a
    level numbering with its own placeholder alone shows its first label
    with that placeholder replaced by ``w:start`` (zero when unstated, the
    schema default) in the level's format (:func:`word_number_forms`),
    decimal under ``w:isLgl``; a literal ``1.`` with no placeholder shows
    ``1.`` on every item and is not that numbering. An ``expected`` with no
    digit may instead be a word or mark the label contains, such as ``Part``
    in ``Part %1.`` or a bullet character, compared as whole words. The mark
    is the character the label draws (:func:`word_level_shown_text`), and a
    bullet is its shape (:data:`WORD_BULLET_GLYPH_FAMILIES`): Word's default
    bullet, Symbol ``U+F0B7``, is ``•`` and also ``●``, and so is that code
    asked for as stored, which the level's font draws as ``•`` too.
    """
    if level is None:
        return False
    level_text = ns_attr(first_child(level, "lvlText", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
    wanted = str(expected or "")
    if not normalize_text(wanted):
        return False
    if "%" in wanted:
        return compare_text(level_text, wanted, Compare.EQUALS)
    ilvl = word_decimal_number_value(ns_attr(level, WORDPROCESSINGML_NS, "ilvl"))
    own = f"%{ilvl + 1}" if ilvl is not None and 0 <= ilvl <= 8 else ""
    if own and set(re.findall(r"%[1-9]", level_text)) == {own}:
        start = word_decimal_number_value(
            ns_attr(first_child(level, "start", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "0")
        )
        legal = word_property_on(first_child(level, "isLgl", ns=WORDPROCESSINGML_NS))
        labels = (
            word_number_forms(start, "decimal" if legal else word_level_number_format(level))
            if start is not None
            else ()
        )
        if any(compare_text(level_text.replace(own, label), wanted, Compare.EQUALS) for label in labels):
            return True
    if re.search(r"\d", wanted):
        return False
    literal = bullet_shape_text(
        " ".join(re.sub(r"%[1-9]", " ", word_level_shown_text(level)).split()).casefold()
    )
    token = bullet_shape_text(" ".join(word_level_shown_text(level, wanted).split()).casefold())
    pattern = (
        (r"(?<!\w)" if re.match(r"\w", token) else "")
        + re.escape(token)
        + (r"(?!\w)" if re.search(r"\w$", token) else "")
    )
    return re.search(pattern, literal) is not None


def word_paragraph_numbering_matches(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    expected_format: str = "",
    expected_text: str = "",
) -> bool:
    """Return whether the level a paragraph numbers with has this format and text.

    The level is the effective one (:func:`word_paragraph_numbering_level`),
    so numbering a paragraph gets from its style counts. The format is
    compared by name or by the labels it shows
    (:func:`word_number_formats_match`), so ``decimalZero`` is not
    ``decimal``, and the text as :func:`word_numbering_level_text_matches`
    reads it, so ``%1.%2.`` is not ``%1.`` and ``•`` is Word's Symbol bullet.
    """
    level = word_paragraph_numbering_level(doc, paragraph)
    if level is None:
        return False
    if expected_format and not word_number_formats_match(word_level_number_format(level), expected_format):
        return False
    if expected_text and not word_numbering_level_text_matches(level, expected_text):
        return False
    return True


def word_numbering_level_by_num_id(
    doc: OpenXmlPackage,
    num_id: object,
    ilvl: object,
    *,
    style_id: str = "",
) -> ET.Element | None:
    """Return the level one numbering instance numbers ``ilvl`` with.

    A ``w:lvlOverride`` that carries its own ``w:lvl`` replaces the abstract
    level for this instance, and an abstract definition that is only a
    ``w:numStyleLink`` takes its levels from the numbering style it names.
    An empty ``ilvl`` means the paragraph stated none: the level is then the
    one whose ``w:pStyle`` is ``style_id``, and otherwise level 0.
    """
    numbering = doc.xml("word/numbering.xml")
    if numbering is None:
        return None
    instance = _word_numbering_instance(numbering, num_id)
    if instance is None:
        return None
    abstract = _word_abstract_numbering(doc, numbering, instance)
    levels = child_elements(abstract, "lvl", ns=WORDPROCESSINGML_NS)
    wanted = str(ilvl if ilvl is not None else "").strip()
    if not wanted:
        wanted = next(
            (
                ns_attr(level, WORDPROCESSINGML_NS, "ilvl", "")
                for level in levels
                if style_id
                and ns_attr(first_child(level, "pStyle", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
                == style_id
            ),
            "0",
        )
    for override in child_elements(instance, "lvlOverride", ns=WORDPROCESSINGML_NS):
        if ns_attr(override, WORDPROCESSINGML_NS, "ilvl", "") != wanted:
            continue
        level = first_child(override, "lvl", ns=WORDPROCESSINGML_NS)
        if level is not None:
            return level
    return next(
        (level for level in levels if ns_attr(level, WORDPROCESSINGML_NS, "ilvl", "") == wanted),
        None,
    )


def _word_numbering_instance(numbering: ET.Element, num_id: object) -> ET.Element | None:
    """The ``w:num`` with one ``w:numId``."""
    return next(
        (
            num
            for num in child_elements(numbering, "num", ns=WORDPROCESSINGML_NS)
            if ns_attr(num, WORDPROCESSINGML_NS, "numId", "") == str(num_id)
        ),
        None,
    )


def _word_abstract_numbering(
    doc: OpenXmlPackage,
    numbering: ET.Element,
    instance: ET.Element,
) -> ET.Element | None:
    """The abstract definition whose levels one ``w:num`` numbers with.

    A ``w:numStyleLink`` defers to the numbering style of that name, whose
    own ``w:numId`` leads to the abstract definition that holds the levels.
    """
    seen: set[str] = set()
    while True:
        abstract_id = ns_attr(
            first_child(instance, "abstractNumId", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", ""
        )
        abstract = next(
            (
                item
                for item in child_elements(numbering, "abstractNum", ns=WORDPROCESSINGML_NS)
                if ns_attr(item, WORDPROCESSINGML_NS, "abstractNumId", "") == abstract_id
            ),
            None,
        )
        link = ns_attr(
            first_child(abstract, "numStyleLink", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", ""
        )
        if not link or link in seen:
            return abstract
        seen.add(link)
        style = word_style_by_id(doc, "numbering", link)
        num_pr = first_child(first_child(style, "pPr", ns=WORDPROCESSINGML_NS), "numPr", ns=WORDPROCESSINGML_NS)
        linked = _word_numbering_instance(
            numbering,
            ns_attr(first_child(num_pr, "numId", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", ""),
        )
        if linked is None:
            return abstract
        instance = linked


def _word_level_number(level: ET.Element | None, name: str) -> int | None:
    """The integer ``w:val`` of one child of a numbering level, or None when unstated."""
    return word_decimal_number_value(
        ns_attr(first_child(level, name, ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val")
    )


def word_list_reference(doc: OpenXmlPackage, paragraph: ET.Element) -> tuple[str, int, ET.Element] | None:
    """The list instance, level and level definition one paragraph is numbered with, or None."""
    return _word_paragraph_list_reference(doc, paragraph)


def _word_paragraph_list_reference(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
) -> tuple[str, int, ET.Element] | None:
    """The list instance, level and level definition one paragraph is numbered with.

    Resolved as :func:`word_paragraph_numbering_level` resolves it, and the
    level is read off the definition it lands on, so a paragraph that states
    no ``w:ilvl`` takes the level its style is bound to.
    """
    direct = first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS)
    style = word_paragraph_style(doc, paragraph)
    candidates = ([direct] if direct is not None else []) + word_style_property_sources(doc, style)
    num_id: str | None = None
    ilvl: str | None = None
    for properties in candidates:
        num_pr = first_child(properties, "numPr", ns=WORDPROCESSINGML_NS)
        num_id_element = first_child(num_pr, "numId", ns=WORDPROCESSINGML_NS)
        ilvl_element = first_child(num_pr, "ilvl", ns=WORDPROCESSINGML_NS)
        if num_id is None and num_id_element is not None:
            num_id = ns_attr(num_id_element, WORDPROCESSINGML_NS, "val", "")
        if ilvl is None and ilvl_element is not None:
            ilvl = ns_attr(ilvl_element, WORDPROCESSINGML_NS, "val", "")
    if num_id in (None, "", "0"):
        return None
    level = word_numbering_level_by_num_id(
        doc,
        num_id,
        ilvl or "",
        style_id=ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""),
    )
    number = word_decimal_number_value(ns_attr(level, WORDPROCESSINGML_NS, "ilvl"))
    if level is None or number is None or not 0 <= number <= 8:
        return None
    return num_id, number, level


def word_list_numbers(doc: OpenXmlPackage) -> dict[ET.Element, int]:
    """The number each numbered body paragraph shows at its own level (see :func:`word_list_counts`)."""
    return word_list_counts(doc)[0]


def word_list_counts(doc: OpenXmlPackage) -> tuple[dict[ET.Element, int], set[ET.Element]]:
    """The number each numbered body paragraph shows at its own level, and the paragraphs a level
    starts (or restarts) counting at rather than counting on from an earlier item.

    Word counts in document order, and its counter belongs to the list
    definition (``w:abstractNum``) rather than to the ``w:num`` a paragraph
    names, so two instances of one definition carry on each other's
    numbering. An instance whose ``w:lvlOverride`` states a
    ``w:startOverride`` restarts the level at that number where the
    instance is first used at that level, which is how Word's "restart at"
    is stored. A level otherwise begins at its ``w:start`` (0 when
    unstated, the schema default). Numbering a level resets every deeper
    level, unless the deeper level's ``w:lvlRestart`` names a shallower
    level to restart after, or 0 for never.

    Only the body's own paragraphs are counted: a text box holds a separate
    story, whose numbered paragraphs do not carry the body's list on.
    """
    numbering = doc.xml("word/numbering.xml")
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if numbering is None or body is None:
        return {}, set()
    parents = {child: parent for parent in body.iter() for child in parent}
    text_box = qname(WORDPROCESSINGML_NS, "txbxContent")

    def in_text_box(element: ET.Element) -> bool:
        node = parents.get(element)
        while node is not None:
            if node.tag == text_box:
                return True
            node = parents.get(node)
        return False

    counters: dict[int, dict[int, int]] = {}
    overridden: set[tuple[str, int]] = set()
    numbers: dict[ET.Element, int] = {}
    starts: set[ET.Element] = set()
    for paragraph in word_effective_elements(body, {"p"}):
        if paragraph.tag != qname(WORDPROCESSINGML_NS, "p") or in_text_box(paragraph):
            continue
        reference = _word_paragraph_list_reference(doc, paragraph)
        if reference is None:
            continue
        num_id, ilvl, level = reference
        instance = _word_numbering_instance(numbering, num_id)
        abstract = _word_abstract_numbering(doc, numbering, instance) if instance is not None else None
        if abstract is None:
            continue
        state = counters.setdefault(id(abstract), {})
        override = next(
            (
                _word_level_number(item, "startOverride")
                for item in child_elements(instance, "lvlOverride", ns=WORDPROCESSINGML_NS)
                if word_decimal_number_value(ns_attr(item, WORDPROCESSINGML_NS, "ilvl")) == ilvl
                and first_child(item, "startOverride", ns=WORDPROCESSINGML_NS) is not None
            ),
            None,
        )
        if override is not None and (num_id, ilvl) not in overridden:
            overridden.add((num_id, ilvl))
            state[ilvl] = override
            starts.add(paragraph)
        elif ilvl in state:
            state[ilvl] += 1
        else:
            state[ilvl] = _word_level_number(level, "start") or 0
            starts.add(paragraph)
        for deeper in [item for item in state if item > ilvl]:
            deeper_level = word_numbering_level_by_num_id(doc, num_id, str(deeper))
            restart = _word_level_number(deeper_level, "lvlRestart")
            if restart is None or (restart != 0 and ilvl < restart):
                del state[deeper]
        numbers[paragraph] = state[ilvl]
    return numbers, starts


def word_paragraph_list_number(doc: OpenXmlPackage, paragraph: ET.Element | None) -> int | None:
    """The number a paragraph's list label shows for its own level, or None when it shows none.

    The count is :func:`word_list_numbers`'. A level that numbers with
    bullets or with ``none``, or whose ``w:lvlText`` has no placeholder for
    its own level, shows no number of its own.
    """
    if paragraph is None:
        return None
    number = word_list_numbers(doc).get(paragraph)
    reference = _word_paragraph_list_reference(doc, paragraph)
    if number is None or reference is None:
        return None
    _num_id, ilvl, level = reference
    if norm_key(word_level_number_format(level)) in {"bullet", "none"}:
        return None
    text = ns_attr(first_child(level, "lvlText", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
    return number if f"%{ilvl + 1}" in text else None


WORD_UNDRAWN_BORDER_VALUES = frozenset({"", "none", "nil"})
"""``w:val`` values of a border side that draw nothing."""


def word_border_drawn(border: ET.Element | None) -> bool:
    """Whether a border side element draws a line.

    It does when present with an ``ST_Border`` style other than ``none`` or
    ``nil``, as the schema spells it (:func:`word_schema_values`): a value
    outside the enumeration, such as ``solid`` or ``Single``, is no style
    Word or LibreOffice draws, and LibreOffice saves such a side as none.
    """
    if border is None:
        return False
    value = ns_attr(border, WORDPROCESSINGML_NS, "val", "")
    return value not in WORD_UNDRAWN_BORDER_VALUES and value in word_schema_values("ST_Border")


def word_paragraph_border(
    sources: Sequence[ET.Element],
    side: str,
) -> ET.Element | None:
    """The nearest paragraph-border side among paragraph-property sources.

    Each side of ``w:pBdr`` resolves on its own, so a paragraph that states
    only its bottom border keeps the top border its style draws, and a side
    stated ``nil`` or ``none`` removes the one a style draws. Test the result
    with :func:`word_border_drawn`.
    """
    for properties in sources:
        border = first_child(
            first_child(properties, "pBdr", ns=WORDPROCESSINGML_NS),
            side,
            ns=WORDPROCESSINGML_NS,
        )
        if border is not None:
            return border
    return None


def word_paragraph_has_bottom_border(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
) -> bool:
    """Return whether a paragraph shows a bottom border.

    The nearest property source whose ``w:pBdr`` states a bottom border
    decides it (:func:`word_paragraph_border`), so a direct ``nil`` removes a
    border the style draws and a border inherited through ``w:basedOn``
    counts.
    """
    return word_border_drawn(
        word_paragraph_border(word_paragraph_property_sources(doc, paragraph), "bottom")
    )


WORD_TEXT_EFFECT_ELEMENTS: dict[str, frozenset[str]] = {
    "glow": frozenset({"glow"}),
    "shadow": frozenset(
        {"shadow", "shadow14", "outerShdw", "innerShdw", "prstShdw"}
    ),
    "reflection": frozenset({"reflection"}),
    "outline": frozenset({"outline", "textOutline", "textOutlineEffect"}),
    "fill": frozenset({"textFill", "fillTextEffect", "gradFill"}),
    "three_d": frozenset(
        {"scene3d", "props3d", "bevel", "bevelT", "bevelB"}
    ),
}
"""The run-property elements that state each text-effect family.

``w:shadow`` and ``w:outline`` are the WordprocessingML toggles older files
and LibreOffice write; the others are the Word 2010 ``w14`` effects and, in
DrawingML text, the members of ``a:effectLst``.
"""


def _any_namespace_attr(element: ET.Element, name: str) -> str | None:
    """One attribute by local name, whether ``w14:`` qualifies it or nothing does."""
    for key, value in element.attrib.items():
        if local_name(key) == name:
            return value
    return None


def _positive_length(element: ET.Element, name: str) -> bool:
    """Whether an EMU length attribute states more than nothing; absent is zero."""
    value = word_decimal_number_value(_any_namespace_attr(element, name))
    return value is not None and value > 0


WORD_EFFECT_COLOR_ELEMENTS = frozenset(
    {"srgbClr", "schemeClr", "scrgbClr", "hslClr", "sysClr", "prstClr"}
)
"""The colour choices a ``w14`` or DrawingML effect states its colour with."""


def word_text_effect_element_on(element: ET.Element) -> bool:
    """Whether one text-effect element paints anything.

    A WordprocessingML toggle honours ``w:val``, so the explicit
    ``<w:shadow w:val="0"/>`` LibreOffice writes is off. A glow with no
    radius and a shadow with neither blur nor distance are hidden behind the
    text, and an outline filled with ``noFill`` draws no line.

    WordprocessingML itself has only the ``w:shadow`` and ``w:outline``
    toggles; a ``w:glow`` or similar does not exist and is dropped. The other
    effects count only in the ``w14`` or DrawingML namespace, and a glow
    needs the colour its schema requires.
    """
    local = local_name(element.tag)
    if element.tag.startswith(f"{{{WORDPROCESSINGML_NS}}}"):
        return local in {"shadow", "outline"} and word_property_on(element)
    if not (element.tag.startswith(f"{{{WORD_2010_NS}}}") or element.tag.startswith(f"{{{DRAWINGML_NS}}}")):
        return False
    if local == "glow":
        return _positive_length(element, "rad") and any(
            local_name(child.tag) in WORD_EFFECT_COLOR_ELEMENTS for child in element
        )
    if local in {"shadow", "outerShdw", "innerShdw"}:
        return _positive_length(element, "blurRad") or _positive_length(element, "dist")
    if local in {"textOutline", "textOutlineEffect"}:
        return not any(local_name(child.tag) == "noFill" for child in element)
    return True


def _word_text_effect_elements(rpr: ET.Element) -> Iterator[ET.Element]:
    """The effect-bearing children of one run-property element.

    Only the run's current properties count: ``w:rPrChange`` holds the
    formatting a tracked change replaced. An ``a:effectLst`` is opened because
    DrawingML text states its effects inside it.
    """
    for child in rpr:
        local = local_name(child.tag)
        if local == "rPrChange":
            continue
        if local in {"effectLst", "effectDag"}:
            yield from child
        else:
            yield child


def _word_text_effect_state(rpr: ET.Element | None, names: frozenset[str]) -> bool | None:
    """Whether one source turns an effect family on, off, or says nothing (None)."""
    if rpr is None:
        return None
    found = [element for element in _word_text_effect_elements(rpr) if local_name(element.tag) in names]
    if not found:
        return None
    return any(word_text_effect_element_on(element) for element in found)


def _word_text_effect_families(effect: str) -> list[frozenset[str]]:
    """The element sets one requested effect names; ``any`` names every family."""
    if effect == "any":
        return list(WORD_TEXT_EFFECT_ELEMENTS.values())
    names = WORD_TEXT_EFFECT_ELEMENTS.get(effect)
    return [names] if names else []


def word_run_has_text_effect(
    rpr: ET.Element | None,
    effect: str = "any",
) -> bool:
    """Return whether run properties turn one text-effect family on."""
    return any(
        _word_text_effect_state(rpr, names) is True
        for names in _word_text_effect_families(effect)
    )


def word_run_text_effect_matches(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element | None,
    effect: str,
) -> bool:
    """Return whether a run shows one text effect.

    Each family resolves to the nearest property source that states it, so
    a run switching off a shadow its style gives it shows none.
    """
    sources = word_run_property_sources(doc, run, paragraph)
    for names in _word_text_effect_families(effect):
        state = next(
            (
                found
                for properties in sources
                if (found := _word_text_effect_state(properties, names)) is not None
            ),
            False,
        )
        if state:
            return True
    return False


def word_run_font(
    doc: OpenXmlPackage,
    run: ET.Element,
    kind: str,
    paragraph: ET.Element | None = None,
) -> str:
    """Return the font a run shows in one slot, theme fonts resolved.

    The nearest property source whose ``w:rFonts`` states the slot, directly
    or through its theme attribute, decides it (see :func:`word_font_value`);
    the document defaults are the last source. A slot nothing states shows
    :data:`WORD_DEFAULT_FONTS`. A source holding more than one ``w:rFonts``
    is not valid markup, and Word and LibreOffice may apply either, so it
    states no font.
    """
    for properties in word_run_property_sources(doc, run, paragraph):
        fonts = child_elements(properties, "rFonts", ns=WORDPROCESSINGML_NS)
        if len(fonts) > 1:
            return ""
        actual = word_font_value(fonts[0] if fonts else None, kind, doc)
        if actual:
            return actual
    return WORD_DEFAULT_FONTS.get(word_font_slot(kind), "")


WORD_DEFAULT_FONTS = {
    "ascii": "Times New Roman",
    "hAnsi": "Times New Roman",
    "cs": "Times New Roman",
    "eastAsia": "宋体",
}
"""The font of a slot no run property, style or document default names.

A theme font applies only where some ``w:rFonts`` refers to it, so text no
source gives a font falls back to the application's own defaults: Times New
Roman for Latin and complex scripts in Word and LibreOffice alike, and for
East Asian text 宋体 (SimSun), the default of the Chinese Word and WPS these
documents are made in."""


WORD_EAST_ASIAN_CHARACTER_RANGES = (
    (0x1100, 0x11FF),
    (0x2E80, 0x9FFF),
    (0xA000, 0xA4CF),
    (0xA960, 0xA97F),
    (0xAC00, 0xD7FF),
    (0xF900, 0xFAFF),
    (0xFE10, 0xFE1F),
    (0xFE30, 0xFE4F),
    (0xFF00, 0xFFEF),
    (0x20000, 0x3FFFF),
)
"""Code points Word draws in the East Asian font: CJK ideographs and
punctuation, kana, Hangul, Yi, and the full- and half-width forms."""

WORD_COMPLEX_SCRIPT_CHARACTER_RANGES = (
    (0x0590, 0x08FF),
    (0x0E00, 0x0E7F),
    (0xFB1D, 0xFDFF),
    (0xFE70, 0xFEFF),
)
"""Code points Word draws in the complex-script font: Hebrew, Arabic,
Syriac, Thaana, Thai and their presentation forms."""


def word_character_script_shared(character: str) -> bool:
    """Whether a character belongs to no script of its own: a punctuation mark or symbol shared between them.

    That is a character outside Basic Latin and the East Asian and
    complex-script ranges that is not a letter -- a curly quote, a dash, an
    ellipsis, a degree sign. Its font slot is decided by the run's
    ``w:hint`` (:func:`word_character_font_slot`), not by the text it
    stands in.
    """
    code = ord(character)
    return (
        code >= 0x80
        and not character.isspace()
        and not unicodedata.category(character).startswith("L")
        and not any(low <= code <= high for low, high in WORD_EAST_ASIAN_CHARACTER_RANGES)
        and not any(low <= code <= high for low, high in WORD_COMPLEX_SCRIPT_CHARACTER_RANGES)
    )


def word_character_font_slot(character: str, east_asia_hint: bool = False) -> str:
    """The ``w:rFonts`` slot Word draws one character in, or "" for whitespace.

    Basic Latin is ``ascii``; East Asian and complex-script characters take
    their own slots; every other letter is ``hAnsi``. A character shared
    between scripts (:func:`word_character_script_shared`: a curly quote, a
    dash) is ``hAnsi`` too, unless the run's ``w:hint`` is ``eastAsia``,
    which moves it to the East Asian font. The hint decides only such
    characters: a Latin letter keeps the Latin font.
    """
    if character.isspace():
        return ""
    code = ord(character)
    if code < 0x80:
        return "ascii"
    if any(low <= code <= high for low, high in WORD_EAST_ASIAN_CHARACTER_RANGES):
        return "eastAsia"
    if any(low <= code <= high for low, high in WORD_COMPLEX_SCRIPT_CHARACTER_RANGES):
        return "cs"
    return "eastAsia" if east_asia_hint and word_character_script_shared(character) else "hAnsi"


def word_text_font_slots(text: str, east_asia_hint: bool = False) -> set[str]:
    """The ``w:rFonts`` slots Word draws the characters of a text in (see :func:`word_character_font_slot`).

    A character shared between scripts (:func:`word_character_script_shared`)
    takes its slot from the run's hint rather than from the text it stands
    in, so it counts only in a text that has nothing else: the font of
    "COACH’S NOTE" is the font of its letters, whichever font the
    apostrophe is drawn in.
    """
    own = {
        slot
        for character in text
        if not word_character_script_shared(character) and (slot := word_character_font_slot(character))
    }
    return own or {slot for character in text if (slot := word_character_font_slot(character, east_asia_hint))}


def word_run_font_slots(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
    text: object = None,
) -> set[str]:
    """The ``w:rFonts`` slots the characters a run shows are drawn from.

    A font set in a slot none of the run's characters use changes nothing
    on the page, so a font rule asks a run only for these. A run marked
    ``w:cs`` or ``w:rtl`` shows every character in the complex-script font,
    and a symbol (``w:sym``) is drawn in its own font, in none of the slots.

    With ``text``, the phrase a rule selected the run by, only the slots the
    phrase's own characters are drawn from count, as Word draws each
    character in its slot: ``Python`` inside a run showing
    ``本课程使用Python语言`` is drawn in the Latin font alone. A run sharing
    no slot with the phrase (one showing typographic forms of the characters
    the phrase types) keeps all its slots, except that a run showing only
    characters shared between scripts (:func:`word_character_script_shared`,
    the apostrophe Chinese Word files in a run of its own) has none when the
    phrase has letters: the phrase's font is theirs.
    """
    shown = word_run_display_text(run, symbols=False)
    if not shown.strip():
        return set()
    if word_run_toggle(doc, run, "cs", paragraph) or word_run_toggle(doc, run, "rtl", paragraph):
        return {"cs"}
    hint = next(
        (
            value
            for properties in word_run_property_sources(doc, run, paragraph)
            if (value := ns_attr(first_child(properties, "rFonts", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "hint"))
        ),
        "",
    )
    used = word_text_font_slots(shown, hint == "eastAsia")
    if text in (None, ""):
        return used

    def own_script(value: str) -> bool:
        return any(not character.isspace() and not word_character_script_shared(character) for character in value)

    if own_script(str(text)) and not own_script(shown):
        return set()
    return (used & word_text_font_slots(str(text), hint == "eastAsia")) or used


def word_run_uses_font_slot(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    kind: str,
    paragraph: ET.Element | None = None,
) -> bool:
    """Whether some character a run shows is drawn from one font slot (see :func:`word_run_font_slots`)."""
    slot = word_font_slot(kind) or kind
    return slot in word_run_font_slots(doc, run, paragraph)


def word_font_rule_slot(
    doc: OpenXmlPackage,
    runs: Iterable[tuple[ET.Element | None, ET.Element | None]],
    kind: object,
    text: object = None,
) -> object:
    """The slot a font rule asks a selection of ``(run, paragraph)`` pairs about.

    A stated slot is kept. With none stated, text that shows East Asian
    characters is asked for its East Asian font, the 中文字体 a font set on
    such text names, and other text for every slot it is drawn from (None).
    A selection made by a phrase (``text``) is judged by the phrase's own
    characters (:func:`word_run_font_slots`), not by the rest of its runs.
    """
    if kind not in (None, ""):
        return kind
    shows_east_asian = any(
        "eastAsia" in word_run_font_slots(doc, run, paragraph, text) for run, paragraph in runs
    )
    return "east_asia" if shows_east_asian else None


def word_run_asked_font_slots(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    kind: object,
    paragraph: ET.Element | None = None,
    text: object = None,
) -> list[str]:
    """The font slots a font rule asks one run about.

    A stated slot is asked only of a run that draws characters from it; with
    no slot (None), a run is asked for every slot its characters are drawn
    from, of the phrase ``text`` when the run was selected by one
    (:func:`word_run_font_slots`). :func:`word_font_rule_slot` decides which
    a selection is asked.
    """
    used = word_run_font_slots(doc, run, paragraph, text)
    if kind in (None, ""):
        return sorted(used)
    slot = word_font_slot(kind) or str(kind)
    return [slot] if slot in used else []


WORD_DEFAULT_RUN_POINTS = 10.0
"""The size of text no run property, style or document default sizes: the
``w:sz`` default of 20 half-points, which Word and LibreOffice show."""


def word_run_size(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
) -> float:
    """The point size a run is shown in, from direct formatting, its styles or the document defaults.

    When no source states a size Word shows the schema default,
    :data:`WORD_DEFAULT_RUN_POINTS`. A run drawn wholly in the complex-script
    slot (:func:`word_run_font_slots`: Arabic or Hebrew text, or a run
    marked ``w:rtl`` or ``w:cs``) is shown in its ``w:szCs``, which resolves
    through the same sources on its own; when none states one the size is
    left to the application (LibreOffice shows its own default, not the
    ``w:sz``) and is unreadable (-1).
    """
    name = "szCs" if word_run_font_slots(doc, run, paragraph) == {"cs"} else "sz"
    for properties in word_run_property_sources(doc, run, paragraph):
        direct = word_run_size_from_rpr(properties, name)
        if direct >= 0:
            return direct
    return WORD_DEFAULT_RUN_POINTS if name == "sz" else -1


class WordRunPropertyLevels(NamedTuple):
    """The run-property sources of one run, grouped by where Word applies them.

    Each group lists its elements nearest first. ``character`` is the
    ``w:rStyle`` style and the styles it is based on, ``paragraph`` the
    paragraph style's chain, and ``table`` what the style of the table the
    paragraph sits in gives that cell (see :func:`word_table_style_properties`).
    """

    direct: list[ET.Element]
    character: list[ET.Element]
    paragraph: list[ET.Element]
    table: list[ET.Element]
    defaults: list[ET.Element]


def word_run_property_levels(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
) -> WordRunPropertyLevels:
    """Every run-property source of one run, grouped by style level."""
    direct = first_child(run, "rPr", ns=WORDPROCESSINGML_NS)
    style_id = ns_attr(
        first_child(direct, "rStyle", ns=WORDPROCESSINGML_NS),
        WORDPROCESSINGML_NS,
        "val",
        "",
    )
    character = (
        word_style_run_property_sources(doc, word_style_by_id(doc, "character", style_id))
        if style_id
        else []
    )
    default_properties = word_document_default_rpr(doc)
    return WordRunPropertyLevels(
        direct=[direct] if direct is not None else [],
        character=character,
        paragraph=word_style_run_property_sources(doc, word_paragraph_style(doc, paragraph)),
        table=word_table_style_properties(doc, paragraph, "rPr"),
        defaults=[default_properties] if default_properties is not None else [],
    )


def word_document_default_rpr(doc: OpenXmlPackage) -> ET.Element | None:
    """The run properties in ``w:docDefaults``."""
    defaults = first_child(doc.xml("word/styles.xml"), "docDefaults", ns=WORDPROCESSINGML_NS)
    return first_child(first_child(defaults, "rPrDefault", ns=WORDPROCESSINGML_NS), "rPr", ns=WORDPROCESSINGML_NS)


def word_run_property_sources(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
) -> list[ET.Element]:
    """Effective run-property sources, from most to least specific.

    Order: the run's own ``w:rPr``, its character style chain, its paragraph
    style chain, the table style, then the document defaults, which is the
    style hierarchy ECMA-376 states. A paragraph style's linked character
    style is not among them: Word applies it only to a run whose
    ``w:rStyle`` names it.
    """
    levels = word_run_property_levels(doc, run, paragraph)
    return [
        *levels.direct,
        *levels.character,
        *levels.paragraph,
        *levels.table,
        *levels.defaults,
    ]


def word_style_run_property_sources(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    seen: set[tuple[str, str]] | None = None,
) -> list[ET.Element]:
    """Run properties of a style and the styles it is based on, nearest first.

    The style's ``w:link`` is not followed: a paragraph style and its linked
    character style are two definitions Word keeps in step, and text in the
    paragraph style shows the paragraph style's own properties. ``seen`` is
    kept for callers that pass it and no longer changes the result.
    """
    del seen
    return [
        properties
        for item in word_style_chain(doc, style)
        if (properties := first_child(item, "rPr", ns=WORDPROCESSINGML_NS)) is not None
    ]


# ---------------------------------------------------------------------------
# Theme colours and fonts
# ---------------------------------------------------------------------------


def word_document_theme(doc: OpenXmlPackage) -> ET.Element | None:
    """The theme part the main document relates to, which is the one Word paints with."""
    paths = doc.related_part_paths("word/document.xml", "theme")
    return doc.xml(paths[0]) if paths else None


WORD_THEME_COLOR_MAPPING_ATTRIBUTES = {
    "background1": "bg1",
    "text1": "t1",
    "background2": "bg2",
    "text2": "t2",
}
"""The ``w:themeColor`` values that go through ``w:clrSchemeMapping``, and its attribute for each."""

WORD_THEME_COLOR_SLOTS = {
    "dark1": "dk1",
    "light1": "lt1",
    "dark2": "dk2",
    "light2": "lt2",
    "accent1": "accent1",
    "accent2": "accent2",
    "accent3": "accent3",
    "accent4": "accent4",
    "accent5": "accent5",
    "accent6": "accent6",
    "hyperlink": "hlink",
    "followedHyperlink": "folHlink",
}
"""``ST_WmlColorSchemeIndex`` and the theme ``a:clrScheme`` slot each names."""

WORD_DEFAULT_COLOR_MAPPING = {"bg1": "light1", "t1": "dark1", "bg2": "light2", "t2": "dark2"}
"""Where the text and background colours point when settings state no mapping."""


def word_theme_color_rgb(
    doc: OpenXmlPackage,
    theme_color: object,
    tint: object = "",
    shade: object = "",
) -> str:
    """The six-digit hex a ``w:themeColor`` paints, or "" when the theme does not say.

    ``text1``, ``background1`` and their second pair go through the
    document's ``w:clrSchemeMapping``. ``tint`` and ``shade`` are the hex
    bytes of ``w:themeTint`` and ``w:themeShade``: a shade scales lightness
    by its fraction of 255, a tint moves it that fraction of the way back
    from white.
    """
    name = str(theme_color or "").strip()
    mapped = WORD_THEME_COLOR_MAPPING_ATTRIBUTES.get(name)
    if mapped:
        mapping = first_child(doc.xml("word/settings.xml"), "clrSchemeMapping", ns=WORDPROCESSINGML_NS)
        name = ns_attr(mapping, WORDPROCESSINGML_NS, mapped, "") or WORD_DEFAULT_COLOR_MAPPING[mapped]
    slot = WORD_THEME_COLOR_SLOTS.get(name)
    rgb = theme_scheme_rgb(word_document_theme(doc), slot) if slot else ""
    if not rgb:
        return ""
    shade_fraction = _hex_byte_fraction(shade)
    tint_fraction = _hex_byte_fraction(tint)
    if shade_fraction is not None:
        return scale_luminance(rgb, shade_fraction)
    if tint_fraction is not None:
        return scale_luminance(rgb, tint_fraction, 1.0 - tint_fraction)
    return rgb


WORD_THEME_COLOR_NAMES = {
    **{name.lower(): name for name in (*WORD_THEME_COLOR_SLOTS, *WORD_THEME_COLOR_MAPPING_ATTRIBUTES)},
    "tx1": "text1",
    "tx2": "text2",
    "bg1": "background1",
    "bg2": "background2",
    "dk1": "dark1",
    "dk2": "dark2",
    "lt1": "light1",
    "lt2": "light2",
    "hlink": "hyperlink",
    "folhlink": "followedHyperlink",
}
"""Theme colour names a rule may give as its expected colour, lower-cased
without spaces, and the ``w:themeColor`` value each names."""


def word_expected_color(doc: OpenXmlPackage, expected: object) -> str:
    """An expected colour, a theme colour name (``accent1``, ``Text 1``) resolved to the hex the document's theme gives it.

    A rule reads the colour a file paints as hex (:func:`word_color_attribute_rgb`),
    so a theme name asked for has to be read the same way to compare. A
    name the theme does not define, and any other value, is returned as given.
    """
    text = str(expected or "")
    name = WORD_THEME_COLOR_NAMES.get(re.sub(r"[\s_]", "", text).lower())
    return (word_theme_color_rgb(doc, name) if name else "") or text


def _hex_byte_fraction(value: object) -> float | None:
    """A two-digit ``ST_UcharHexNumber`` as a fraction of 255, or None when not one."""
    text = str(value or "").strip()
    if not re.fullmatch(r"[0-9A-Fa-f]{2}", text):
        return None
    return int(text, 16) / 255.0


def word_color_attribute_rgb(
    doc: OpenXmlPackage,
    element: ET.Element | None,
    attribute: str = "val",
    reader: str = "word",
) -> str:
    """The colour one WordprocessingML colour-bearing element paints.

    ``attribute`` is the element's plain colour: ``val`` on ``w:color``,
    ``color`` on a border or on the pattern of ``w:shd``, ``fill`` on the
    fill of ``w:shd``. A theme colour stated beside it (``w:themeColor``, or
    ``w:themeFill`` for a fill, with its tint or shade) is what Word paints,
    so it wins; the plain value is then only Word's cache of it, and is
    returned instead when it agrees with the derived colour, since Word
    rounds the same derivation its own way. Without a theme colour, or when
    the document's theme does not define it, the plain value stands; with
    neither, the theme colour's name is returned so a comparison with a hex
    colour fails rather than passes.

    ``reader`` "libreoffice" asks for the colour LibreOffice paints instead,
    which is the plain value whatever theme colour is stated beside it:
    LibreOffice keeps the theme colour only to write it back. The two agree
    wherever the plain value is the theme colour's cache.
    """
    if element is None:
        return ""
    if reader == "libreoffice":
        return ns_attr(element, WORDPROCESSINGML_NS, attribute, "")
    if attribute == "fill":
        theme_attr, tint_attr, shade_attr = "themeFill", "themeFillTint", "themeFillShade"
    else:
        theme_attr, tint_attr, shade_attr = "themeColor", "themeTint", "themeShade"
    stated = ns_attr(element, WORDPROCESSINGML_NS, attribute, "")
    theme_name = ns_attr(element, WORDPROCESSINGML_NS, theme_attr, "")
    if not theme_name or theme_name == "none":
        return stated
    derived = word_theme_color_rgb(
        doc,
        theme_name,
        ns_attr(element, WORDPROCESSINGML_NS, tint_attr, ""),
        ns_attr(element, WORDPROCESSINGML_NS, shade_attr, ""),
    )
    if not derived:
        return stated or theme_name
    if compare_color(stated, derived, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE):
        return stated
    return derived


WORD_AUTOMATIC_COLOR = "000000"
"""The colour Word and LibreOffice paint text, lines and borders in when
their colour is ``auto`` or unstated: black."""


def word_automatic_color(value: str) -> str:
    """A read colour value with ``auto`` and the unstated colour shown as black."""
    return WORD_AUTOMATIC_COLOR if norm_key(value) in {"", "auto"} else value


WORD_DARK_BACKGROUND = (0.18, 0.5)
"""The relative luminance and the luma at or below which a background is dark
to Word and to LibreOffice alike, so automatic text on it shows white."""

WORD_LIGHT_BACKGROUND = (0.5, 0.65)
"""The relative luminance and the luma at or above which a background is
light to Word and to LibreOffice alike, so automatic text on it shows black."""


def word_automatic_text_color(background: str) -> str | None:
    """The colour text in the automatic colour shows on one background colour, or None when that cannot be told.

    Word and LibreOffice draw automatic text black on a light background
    and white on a dark one, each drawing its own line between the two:
    LibreOffice weighs a colour by its relative luminance (WCAG's, from the
    linear sRGB channels) and Word documents no rule. A background decides
    the colour only where it is dark (:data:`WORD_DARK_BACKGROUND`) or light
    (:data:`WORD_LIGHT_BACKGROUND`) both by its relative luminance and by its
    luma (the Rec. 601 weighting of its channels as stored); one between,
    and a value that is no hex colour, cannot be told.
    """
    channels = _rgb_channels(background)
    if channels is None:
        return None

    def linear(channel: int) -> float:
        value = channel / 255
        return value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4

    red, green, blue = channels
    luminance = 0.2126 * linear(red) + 0.7152 * linear(green) + 0.0722 * linear(blue)
    luma = (0.299 * red + 0.587 * green + 0.114 * blue) / 255
    if luminance <= WORD_DARK_BACKGROUND[0] and luma <= WORD_DARK_BACKGROUND[1]:
        return "FFFFFF"
    if luminance >= WORD_LIGHT_BACKGROUND[0] and luma >= WORD_LIGHT_BACKGROUND[1]:
        return WORD_AUTOMATIC_COLOR
    return None


def word_element_color(
    doc: OpenXmlPackage,
    element: ET.Element | None,
    attribute: str = "val",
    reader: str = "word",
) -> str:
    """The colour a ``w:color``, border or underline element paints, automatic as black.

    Reads the element through :func:`word_color_attribute_rgb`, as ``reader``
    paints it; a missing element, a missing attribute and ``auto`` are all
    the automatic colour.
    """
    return word_automatic_color(word_color_attribute_rgb(doc, element, attribute, reader))


def word_run_stated_color(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
    reader: str = "word",
) -> str:
    """The colour a run's text is given, theme colours resolved; "" or ``auto`` when it is automatic.

    The nearest source stating ``w:color`` decides it, read through
    :func:`word_color_attribute_rgb` as ``reader`` paints it; text no source
    colours is automatic too.
    """
    for properties in word_run_property_sources(doc, run, paragraph):
        color = first_child(properties, "color", ns=WORDPROCESSINGML_NS)
        if color is not None:
            return word_color_attribute_rgb(doc, color, "val", reader)
    return ""


def word_run_color(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
    reader: str = "word",
) -> str:
    """Return the colour a run's text paints, theme colours resolved (:func:`word_run_stated_color`).

    ``auto``, and text no source colours, reads black
    (:data:`WORD_AUTOMATIC_COLOR`), the colour it shows on a light
    background; :func:`~.text_style.run_text_color` resolves it against the
    background the text is shown on.
    """
    return word_automatic_color(word_run_stated_color(doc, run, paragraph, reader))


def word_agreed_color(colors: Sequence[str]) -> str | None:
    """The colour every application paints, given each one's reading, or None when they differ.

    Two readings of one theme colour that Word and LibreOffice round apart
    (:data:`~..rules_common.TINTED_COLOR_CHANNEL_TOLERANCE`) are one colour.
    """
    first = colors[0] if colors else ""
    if all(
        color == first or compare_color(color, first, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
        for color in colors[1:]
    ):
        return first
    return None


def word_element_shown_color(
    doc: OpenXmlPackage,
    element: ET.Element | None,
    attribute: str = "val",
) -> str | None:
    """The colour a ``w:color`` or border element paints in Word and in LibreOffice, or None where they differ.

    Word paints a theme colour stated beside the plain value and LibreOffice
    the plain value (:func:`word_color_attribute_rgb`), so an element whose
    plain value is not its theme colour's cache shows no one colour. A
    missing element, a missing attribute and ``auto`` are the automatic
    colour, black.
    """
    return word_agreed_color([word_element_color(doc, element, attribute, reader) for reader in WORD_TABLE_STYLE_READERS])


def word_run_shown_color(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    paragraph: ET.Element | None = None,
) -> str | None:
    """The colour a run's text paints in Word and in LibreOffice (:func:`word_run_color`), or None where they differ."""
    return word_agreed_color([word_run_color(doc, run, paragraph, reader) for reader in WORD_TABLE_STYLE_READERS])


WORD_THEME_FONT_ATTRIBUTES = {
    "ascii": "asciiTheme",
    "hAnsi": "hAnsiTheme",
    "eastAsia": "eastAsiaTheme",
    "cs": "cstheme",
}
"""The ``w:rFonts`` attribute that names a theme font for each font slot.

The schema spells the complex-script one ``w:cstheme``, in lower case."""

_THEME_FONT_SCRIPTS = {"Ascii": "latin", "HAnsi": "latin", "EastAsia": "ea", "Bidi": "cs"}

_THEME_FONT_LANGUAGE_SCRIPTS = {
    "zh-cn": "Hans",
    "zh-sg": "Hans",
    "zh-tw": "Hant",
    "zh-hk": "Hant",
    "zh-mo": "Hant",
    "ja-jp": "Jpan",
    "ko-kr": "Hang",
    "ar": "Arab",
    "fa": "Arab",
    "ur": "Arab",
    "he": "Hebr",
    "th": "Thai",
}
"""The ``a:font`` script a theme uses for a ``w:themeFontLang`` language."""


def word_theme_font(doc: OpenXmlPackage, theme_font: object) -> str:
    """The typeface one ``ST_Theme`` value (``minorHAnsi``, ``majorEastAsia``) names.

    The theme's ``a:majorFont`` or ``a:minorFont`` holds a Latin, an East
    Asian and a complex-script typeface. An East Asian or complex-script
    slot a theme leaves empty is taken from the ``a:font`` entry for the
    script of the document's ``w:themeFontLang``, which is how Word picks
    the Chinese or Japanese face of one theme. "" when the theme does not
    say.
    """
    match = re.fullmatch(r"(major|minor)(Ascii|HAnsi|EastAsia|Bidi)", str(theme_font or "").strip())
    if match is None:
        return ""
    elements = first_child(word_document_theme(doc), "themeElements", ns=DRAWINGML_NS)
    scheme = first_child(elements, "fontScheme", ns=DRAWINGML_NS)
    fonts = first_child(scheme, f"{match.group(1)}Font", ns=DRAWINGML_NS)
    script = _THEME_FONT_SCRIPTS[match.group(2)]
    typeface = unqualified_attr(first_child(fonts, script, ns=DRAWINGML_NS), "typeface", "")
    if typeface or script == "latin":
        return typeface
    language = ns_attr(
        first_child(doc.xml("word/settings.xml"), "themeFontLang", ns=WORDPROCESSINGML_NS),
        WORDPROCESSINGML_NS,
        "eastAsia" if script == "ea" else "bidi",
        "",
    ).lower()
    wanted = _THEME_FONT_LANGUAGE_SCRIPTS.get(language) or _THEME_FONT_LANGUAGE_SCRIPTS.get(
        language.split("-")[0], ""
    )
    return next(
        (
            unqualified_attr(font, "typeface", "")
            for font in child_elements(fonts, "font", ns=DRAWINGML_NS)
            if wanted and unqualified_attr(font, "script", "") == wanted
        ),
        "",
    )


# ---------------------------------------------------------------------------
# Toggle properties
# ---------------------------------------------------------------------------


def _nearest_toggle(sources: Sequence[ET.Element], name: str) -> ET.Element | None:
    """The nearest element of one toggle property among a style level's sources."""
    return next(
        (
            element
            for properties in sources
            if (element := first_child(properties, name, ns=WORDPROCESSINGML_NS)) is not None
        ),
        None,
    )


def word_run_toggle(
    doc: OpenXmlPackage,
    run: ET.Element | None,
    name: str,
    paragraph: ET.Element | None = None,
) -> bool | None:
    """Resolve an OOXML toggle through defaults, styles, and direct formatting; None where it cannot be told.

    A run property states the final value. Otherwise the document default is
    the starting state, and each style level -- the paragraph style and the
    character style -- that turns the property on inverts it, so bold text
    given a bold character style shows plain. Within one level the nearest
    style of its ``w:basedOn`` chain decides, because a style inherits from
    the style it is based on rather than toggling against it.

    A table style stating the property is where Word and LibreOffice part.
    ECMA-376 makes the table style one more level that inverts the state,
    while LibreOffice gives table text the table style's value only where no
    paragraph or character style states the property, and keeps the
    document default's out of it. So a table style turning the property on
    turns it on where nothing else states it or turns it on, and where the
    document default turns it on or a paragraph or character style states
    it, the two show it differently and it cannot be told (None) -- a bold
    header row's text in the Strong character style is bold in LibreOffice.
    A table style turning it off changes nothing unless the document default
    turns it on, which again cannot be told.
    """
    levels = word_run_property_levels(doc, run, paragraph)
    direct_toggle = _nearest_toggle(levels.direct, name)
    if direct_toggle is not None:
        return word_property_on(direct_toggle)
    state = word_property_on(_nearest_toggle(levels.defaults, name))
    styled = [_nearest_toggle(level, name) for level in (levels.paragraph, levels.character)]
    table_toggle = _nearest_toggle(levels.table, name)
    if table_toggle is not None:
        if state:
            return None
        if word_property_on(table_toggle):
            return None if any(toggle is not None for toggle in styled) else True
    for toggle in styled:
        if word_property_on(toggle):
            state = not state
    return state


def word_style_toggle(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    name: str,
) -> bool:
    """Whether text in one style shows a toggle property such as ``w:b``.

    The nearest style of the ``w:basedOn`` chain that states the property
    decides it, and a style that turns it on inverts the document default.
    """
    state = word_property_on(first_child(word_document_default_rpr(doc), name, ns=WORDPROCESSINGML_NS))
    if word_property_on(_nearest_toggle(word_style_run_property_sources(doc, style), name)):
        state = not state
    return state


def word_doc_default_run_size(doc: OpenXmlPackage) -> float:
    """Return the document default run font size."""
    styles = doc.xml("word/styles.xml")
    defaults = first_child(styles, "docDefaults") if styles is not None else None
    rpr_default = first_child(defaults, "rPrDefault") if defaults is not None else None
    return word_run_size_from_rpr(first_child(rpr_default, "rPr") if rpr_default is not None else None)


def word_run_size_from_rpr(rpr: ET.Element | None, name: str = "sz") -> float:
    """Return font size in points from run properties; ``name`` is ``szCs`` for the complex-script size."""
    size = first_child(rpr, name) if rpr is not None else None
    half_points = word_half_points_measure_value(ns_attr(size, WORDPROCESSINGML_NS, "val", ""))
    return -1 if half_points is None else float(half_points) / 2.0


def word_style_run_size(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    seen: set[str] | None = None,
) -> float:
    """Return the run font size a style states or inherits through ``w:basedOn``.

    The linked character style is not consulted (see
    :func:`word_style_run_property_sources`); ``seen`` is kept for callers
    that pass it.
    """
    del seen
    for properties in word_style_run_property_sources(doc, style):
        size = word_run_size_from_rpr(properties)
        if size >= 0:
            return size
    return -1


def word_font_slot(value: object) -> str:
    """Return the exact OOXML font slot named by a contract value."""
    return {
        "east_asia": "eastAsia",
        "eastasia": "eastAsia",
        "ascii": "ascii",
        "hansi": "hAnsi",
        "cs": "cs",
        "complex_script": "cs",
        "complexscript": "cs",
    }.get(norm_key(value), "")


def word_font_value(
    fonts: ET.Element | None,
    kind: str,
    doc: OpenXmlPackage | None = None,
) -> str:
    """Return the font one ``w:rFonts`` element gives the requested slot.

    A theme attribute on the slot (``w:asciiTheme`` and its siblings) wins
    over the explicit typeface beside it, because Word renders the theme
    font and keeps the explicit one only as a fallback. With ``doc`` the
    theme font is resolved to its typeface, and the explicit one stands only
    when the theme does not name one. Without ``doc`` the theme reference
    itself (``minorHAnsi``) is returned, which no typeface compares equal to.
    """
    if fonts is None:
        return ""
    slot = word_font_slot(kind)
    if not slot:
        return ""
    explicit = ns_attr(fonts, WORDPROCESSINGML_NS, slot, "")
    theme_font = ns_attr(fonts, WORDPROCESSINGML_NS, WORD_THEME_FONT_ATTRIBUTES[slot], "")
    if not theme_font:
        return explicit
    if doc is None:
        return theme_font
    return word_theme_font(doc, theme_font) or explicit or theme_font


_STYLES: weakref.WeakKeyDictionary[ET.Element, list[ET.Element]] = weakref.WeakKeyDictionary()
"""The style definitions of each parsed styles part, cached per part root."""


def word_styles_of(root: ET.Element) -> list[ET.Element]:
    """The ``style`` elements of one styles part, in order: every style lookup walks them, so they are listed once."""
    cached = _STYLES.get(root)
    if cached is None:
        cached = _STYLES[root] = descendants(root, "style")
    return cached


def word_style_by_id(
    doc: OpenXmlPackage,
    style_type: str,
    style_id: str,
) -> ET.Element | None:
    """The style a document's own reference names: ``w:pStyle``, ``w:rStyle``, ``w:basedOn``,
    ``w:tblStyle`` or a numbering style link.

    Word resolves such a reference by ``w:styleId`` alone, exactly as written, so a reference
    that only matches a style's name, an alias, or its id in another letter case names no style
    and is shown in the default one. :func:`word_style_matching`, which also matches names and
    aliases, is for the style a task names.
    """
    root = doc.xml("word/styles.xml")
    if root is None or not style_id:
        return None
    for style in word_styles_of(root):
        if ns_attr(style, WORDPROCESSINGML_NS, "styleId", "") != style_id:
            continue
        actual_type = ns_attr(style, WORDPROCESSINGML_NS, "type", "") or "paragraph"
        if style_type and actual_type != style_type:
            continue
        return style
    return None


def word_style_matching(
    doc: OpenXmlPackage,
    style_type: str,
    style_name: str,
    seed: OpenXmlPackage | None = None,
) -> ET.Element | None:
    """Return a style matching type, id, name, or aliases.

    LibreOffice does not keep ``w:aliases``, so once it saves a document a
    style a task names by an alias the seed gives it is no longer found by
    that alias. With ``seed``, a name the document matches to no style but
    that is an alias of a seed style names the document's style with that
    seed style's id, else its name: the style the alias stood for.
    """
    style = word_style_matching_in(doc, style_type, style_name)
    if style is not None or seed is None:
        return style
    seed_style = word_style_matching_in(seed, style_type, style_name)
    if seed_style is None or not style_lookup_keys(style_name) & word_style_alias_keys(seed_style):
        return None
    for reference in (
        ns_attr(seed_style, WORDPROCESSINGML_NS, "styleId", ""),
        ns_attr(first_child(seed_style, "name"), WORDPROCESSINGML_NS, "val", ""),
    ):
        if reference and (style := word_style_matching_in(doc, style_type, reference)) is not None:
            return style
    return None


def word_style_alias_keys(style: ET.Element) -> set[str]:
    """Lookup keys (:func:`style_lookup_keys`) of the names one style's ``w:aliases`` lists.

    ``w:aliases`` lists several names, separated by commas.
    """
    aliases = first_child(style, "aliases")
    keys: set[str] = set()
    for alias in re.split(r"[,，;；]+", ns_attr(aliases, WORDPROCESSINGML_NS, "val", "")):
        keys.update(style_lookup_keys(alias))
    return keys


def word_style_matching_in(
    doc: OpenXmlPackage,
    style_type: str,
    style_name: str,
) -> ET.Element | None:
    """The style of one document matching type, id, name, or aliases, the id first."""
    root = doc.xml("word/styles.xml")
    if root is None:
        return None
    wanted_type = norm_key(style_type)
    wanted_style_id = norm_key(style_name)
    wanted_names = style_lookup_keys(style_name)
    for style in word_styles_of(root):
        actual_type = norm_key(
            ns_attr(style, WORDPROCESSINGML_NS, "type", "")
        )
        if wanted_type and actual_type and wanted_type != actual_type and wanted_type in ("paragraph", "character", "table", "numbering"):
            continue
        if wanted_style_id and norm_key(
            ns_attr(style, WORDPROCESSINGML_NS, "styleId", "")
        ) == wanted_style_id:
            return style
    for style in word_styles_of(root):
        actual_type = norm_key(
            ns_attr(style, WORDPROCESSINGML_NS, "type", "")
        )
        if wanted_type and actual_type and wanted_type != actual_type and wanted_type in ("paragraph", "character", "table", "numbering"):
            continue
        candidates = style_lookup_keys(
            ns_attr(style, WORDPROCESSINGML_NS, "styleId", "")
        )
        name = first_child(style, "name")
        candidates.update(
            style_lookup_keys(ns_attr(name, WORDPROCESSINGML_NS, "val", ""))
        )
        candidates.update(word_style_alias_keys(style))
        if wanted_names & candidates:
            return style
    return None


def style_lookup_keys(value: str) -> set[str]:
    """Return normalized lookup keys for a style name.

    "Normal" and "正文" name one built-in style, and so do "Heading N" and
    "标题 N". A built-in style whose ``w:styleId`` is what Chinese Word
    saves -- "a" for Normal, the bare number for a heading -- is found
    through its ``w:name`` ("Normal", "heading N"), not through that id:
    LibreOffice drops the non-ASCII letters of a style id when it saves, so
    a custom style such as "样式1" ends with the id "1", and one named
    "重点A" with the id "A".
    """
    key = norm_key(value)
    keys = {key} if key else set()
    if key in ("normal", "正文"):
        keys.update({"normal", "正文"})
    match = re.fullmatch(r"(heading|标题)(\d+)", key)
    if match:
        number = match.group(2)
        keys.update({f"heading{number}", f"标题{number}"})
    return keys


def word_style_for_paragraph(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> ET.Element | None:
    """Return the style element applied to a paragraph (see :func:`word_paragraph_style`)."""
    return word_paragraph_style(doc, paragraph)


def word_default_style(
    doc: OpenXmlPackage,
    style_type: str,
) -> ET.Element | None:
    """Return the default style for a style type."""
    root = doc.xml("word/styles.xml")
    if root is None:
        return None
    wanted_type = norm_key(style_type)
    for style in word_styles_of(root):
        default_value = ns_attr(style, WORDPROCESSINGML_NS, "default", None)
        if (
            norm_key(ns_attr(style, WORDPROCESSINGML_NS, "type", ""))
            == wanted_type
            and default_value is not None
            and word_on_off_value(default_value)
        ):
            return style
    return word_style_matching(doc, style_type, "Normal") if wanted_type == "paragraph" else None


def word_style_ppr_child_attr(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    child_name: str,
    attr_name: str,
    seen: set[str] | None = None,
) -> str:
    """Return inherited paragraph-property child attributes from styles."""
    if style is None:
        return ""
    style_id = ns_attr(style, WORDPROCESSINGML_NS, "styleId", "")
    seen = set(seen or ())
    if style_id in seen:
        return ""
    seen.add(style_id)
    ppr = first_child(style, "pPr")
    child = first_child(ppr, child_name) if ppr is not None else None
    value = ns_attr(child, WORDPROCESSINGML_NS, attr_name, "")
    if value:
        return value
    based_on = ns_attr(
        first_child(style, "basedOn"), WORDPROCESSINGML_NS, "val", ""
    )
    if based_on:
        based_style = word_style_by_id(
            doc,
            ns_attr(style, WORDPROCESSINGML_NS, "type", ""),
            based_on,
        )
        value = word_style_ppr_child_attr(doc, based_style, child_name, attr_name, seen)
        if value:
            return value
    return ""


def word_style_keep_next(
    style: ET.Element | None,
    doc: OpenXmlPackage | None = None,
) -> bool:
    """Return whether text in a style keeps with the next paragraph.

    With ``doc`` the setting is resolved through the styles the style is
    based on and the document defaults; without it only the style's own
    ``w:pPr`` is read.
    """
    if doc is not None:
        return word_resolved_toggle(word_style_property_sources(doc, style), "keepNext")
    ppr = first_child(style, "pPr") if style is not None else None
    return word_property_on(first_child(ppr, "keepNext") if ppr is not None else None)


def word_paragraph_style_ppr(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> ET.Element | None:
    """Return paragraph properties from a paragraph style id."""
    ppr = first_child(paragraph, "pPr") if paragraph is not None else None
    style_id = (
        ns_attr(first_child(ppr, "pStyle"), WORDPROCESSINGML_NS, "val", "")
        if ppr is not None
        else ""
    )
    if not style_id:
        return None
    style = word_style_by_id(doc, "paragraph", style_id)
    return first_child(style, "pPr") if style is not None else None


# ---------------------------------------------------------------------------
# Paragraph selection shared by the rule modules
# ---------------------------------------------------------------------------
#
# ``text`` selects the ``occurrence``-th body paragraph whose text contains
# it, ``paragraph_index`` selects among the non-blank paragraphs, and both
# comparisons ignore whitespace and letter case.


def word_paragraph_text(paragraph: ET.Element | None, doc: OpenXmlPackage | None = None) -> str:
    """Visible text of one paragraph (:func:`word_shown_text_pieces`).

    Text inside a nested paragraph belongs to a text box and is left out, as
    are field instructions, tracked deletions and moved-away text, and runs
    hidden with ``w:vanish`` -- resolved through the run's styles when
    ``doc`` is given, else from the run's own properties.
    """
    return "".join(text for _element, text in word_shown_text_pieces(paragraph, doc, nested_paragraphs=False))


def word_paragraph_runs(paragraph: ET.Element | None) -> list[ET.Element]:
    """Runs belonging to one paragraph in the markup Word shows
    (:func:`word_shown_children`), excluding nested text boxes.

    A run holding a ruby (拼音指南, ``w:ruby``) stands for the runs of its
    base text (``w:rubyBase``): they carry the text and the formatting it
    shows in, while the guide text (``w:rt``) is drawn above it and is not
    among the paragraph's runs.
    """
    if paragraph is None:
        return []
    runs: list[ET.Element] = []

    def visit(node: ET.Element) -> None:
        for child in word_shown_children(node):
            if child.tag in (qname(WORDPROCESSINGML_NS, "p"), qname(WORDPROCESSINGML_NS, "rt")):
                continue
            if child.tag == qname(WORDPROCESSINGML_NS, "r") and first_child(
                child, "ruby", ns=WORDPROCESSINGML_NS
            ) is None:
                runs.append(child)
            else:
                visit(child)

    visit(paragraph)
    return runs


def word_run_display_text(run: ET.Element | None, *, symbols: bool = True) -> str:
    """Visible text carried by one WordprocessingML run.

    A text box anchored in the run sits inside its ``w:drawing`` or
    ``w:pict`` (or the ``mc:AlternateContent`` offering both), and its text
    belongs to the text box's own paragraphs, not to the run. Field
    instructions, deleted text and a ruby's guide text (``w:rt``) are left
    out too; a tab, hyphen or symbol shows the character
    :func:`word_run_character_text` gives it. Without ``symbols`` a
    ``w:sym`` is left out, for a reading of the characters drawn in the
    run's fonts: a symbol is drawn in the font its ``w:font`` names.
    """
    if run is None:
        return ""
    parts: list[str] = []
    skipped = {"drawing", "pict", "object", "AlternateContent", "del", "delText", "instrText", "rt"}
    if not symbols:
        skipped.add("sym")

    def visit(node: ET.Element) -> None:
        for child in node:
            if local_name(child.tag) in skipped:
                continue
            if child.tag == qname(WORDPROCESSINGML_NS, "t"):
                parts.append(child.text or "")
            elif (character := word_run_character_text(child)) is not None:
                parts.append(character)
            else:
                visit(child)

    visit(run)
    return "".join(parts)


def word_element_text_run_groups(
    root: ET.Element | None,
    text: object = "",
    doc: OpenXmlPackage | None = None,
    *,
    include_hidden: bool = False,
) -> list[WordRunGroup]:
    """Runs that carry each visible occurrence of text below an element.

    A phrase split across adjacent runs is one group; callers can therefore
    require every contributing run to share the requested formatting.
    Without text, each visible run forms an independent candidate group.

    Paragraphs and runs are read from the markup Word shows
    (:func:`word_shown_children`), so a text box offered both as an
    ``mc:Choice`` and as its ``mc:Fallback`` copy is one occurrence, not
    two, and deleted text is none. A run hidden with ``w:vanish``
    (:func:`word_run_hidden_test`, through its styles with ``doc``) shows
    nothing: text is found in what the page shows, so a hidden copy is not
    an occurrence and a hidden run inside a phrase does not split it. Only
    a rule asking whether text is hidden reads hidden runs too, with
    ``include_hidden``. A generated listing's entries
    (:func:`word_listing_entry_text`, which reads paragraph styles with
    ``doc``) repeat text found elsewhere, so text is not looked for in
    their runs, nor matched across them.
    """
    if root is None:
        return []
    wanted = norm_key(text)
    if not wanted:
        hidden = word_run_hidden_test(doc)
        return [
            [(run, paragraph)]
            for paragraph in _word_text_paragraphs(root)
            for run in word_paragraph_runs(paragraph)
            if (include_hidden or not hidden(run, paragraph)) and norm_key(word_run_display_text(run))
        ]
    groups: list[WordRunGroup] = []
    for paragraph, segment, run_texts in _word_text_run_segments(root, doc, include_hidden=include_hidden):
        combined = "".join(run_texts)
        start = 0
        while (found := combined.find(wanted, start)) >= 0:
            end = found + len(wanted)
            offset = 0
            group: list[tuple[ET.Element, ET.Element]] = []
            for run, value in zip(segment, run_texts):
                next_offset = offset + len(value)
                if value and found < next_offset and end > offset:
                    group.append((run, paragraph))
                offset = next_offset
            if group:
                groups.append(group)
            start = found + max(1, len(wanted))
    return groups


def _word_text_paragraphs(root: ET.Element) -> list[ET.Element]:
    """The paragraphs below an element text is looked for in, the element itself when it is one."""
    return ([root] if root.tag == qname(WORDPROCESSINGML_NS, "p") else []) + word_effective_elements(root, {"p"})


def _word_text_run_segments(
    root: ET.Element,
    doc: OpenXmlPackage | None,
    *,
    include_hidden: bool = False,
) -> Iterator[tuple[ET.Element, list[ET.Element], list[str]]]:
    """Each stretch of runs below an element that text is matched across, with its paragraph and run texts.

    A paragraph's shown runs (:func:`word_run_hidden_test`), hidden ones
    too with ``include_hidden``, make one stretch, split where a generated
    listing's text stands
    (:func:`word_listing_entry_text`), which is left out; each run's text is
    given as :func:`norm_key` reads it.
    """
    listed = word_listing_entry_text(root, doc)
    hidden = word_run_hidden_test(doc)
    for paragraph in _word_text_paragraphs(root):
        segments: list[list[ET.Element]] = [[]]
        for run in word_paragraph_runs(paragraph):
            if not include_hidden and hidden(run, paragraph):
                continue
            if listed and any(element in listed for element in run.iter(qname(WORDPROCESSINGML_NS, "t"))):
                segments.append([])
            else:
                segments[-1].append(run)
        for segment in segments:
            yield paragraph, segment, [norm_key(word_run_display_text(run)) for run in segment]


def word_element_text_segments(
    root: ET.Element | None,
    doc: OpenXmlPackage | None = None,
    *,
    include_hidden: bool = False,
) -> list[tuple[ET.Element, TextSegments]]:
    """The texts :func:`word_element_text_run_groups` looks for a phrase in below an element, with their paragraphs.

    Each is one stretch of a paragraph's shown runs, between the generated
    listing text it leaves out, given as its runs with whether each is drawn
    (:func:`word_run_drawn_test`): what a seed guard
    (:func:`~..rules_common.phrase_places_outgrow_seed`) compares with the
    seed's, so a 1 pt or white letter slipped into a phrase is seen through.
    With ``include_hidden`` hidden runs are read too, as a rule asking
    whether text is hidden finds it, and are not drawn.
    """
    if root is None:
        return []
    drawn = word_run_drawn_test(doc)
    return [
        (paragraph, [(text, drawn(run, paragraph)) for run, text in zip(segment, run_texts)])
        for paragraph, segment, run_texts in _word_text_run_segments(root, doc, include_hidden=include_hidden)
    ]


def word_any_run_group_matches(
    groups: Iterable[WordRunGroup],
    predicate: RunPredicate,
) -> bool:
    """Whether every contributing run of at least one occurrence matches."""
    return any(
        group and all(predicate(run, paragraph) for run, paragraph in group)
        for group in groups
    )


def word_body_paragraphs(doc: OpenXmlPackage) -> list[ET.Element]:
    """Every ``w:p`` of the main document body Word shows, in document order.

    Paragraphs inside tables, content controls and text boxes are included,
    each once: they are read from the markup Word shows
    (:func:`word_shown_children`), so a text box's paragraphs are not also
    read from its ``mc:Fallback`` copy.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    tag = qname(WORDPROCESSINGML_NS, "p")
    return [element for element in word_effective_elements(body, {"p"}) if element.tag == tag]


def word_body_flow_paragraphs(doc: OpenXmlPackage) -> list[ET.Element]:
    """The paragraphs of the body's text, in order, table cells included.

    They are read as Word shows them (:func:`word_body_paragraphs`), so a
    text box's ``mc:Fallback`` copy is not read, and a text box's own
    paragraphs are left out: they are a drawing's text, anchored in a
    paragraph of the body rather than following it.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    boxed = {
        paragraph
        for content in (body.iter() if body is not None else ())
        if content.tag in _WORD_TEXT_BOX_CONTENT_TAGS
        for paragraph in content.iter(qname(WORDPROCESSINGML_NS, "p"))
    }
    return [paragraph for paragraph in word_body_paragraphs(doc) if paragraph not in boxed]


def word_story_paragraphs(doc: OpenXmlPackage, paragraph: ET.Element) -> list[ET.Element]:
    """The body paragraphs (:func:`word_body_paragraphs`) of the story one of them belongs to, in order.

    The body's text runs on from paragraph to paragraph, table cells
    included. A text box anchored in a paragraph holds a story of its own:
    its paragraphs do not follow the paragraph anchoring it, nor does the
    body's next paragraph follow them. So a paragraph of the body's flow
    gets the body's paragraphs without any text box's, and a paragraph of a
    text box gets that text box's own.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    parents = {child: parent for parent in body.iter() for child in parent} if body is not None else {}

    def story(item: ET.Element) -> ET.Element | None:
        ancestor = parents.get(item)
        while ancestor is not None and ancestor.tag not in _WORD_TEXT_BOX_CONTENT_TAGS:
            ancestor = parents.get(ancestor)
        return ancestor

    own = story(paragraph)
    return [item for item in word_body_paragraphs(doc) if story(item) is own]


def word_nonblank_paragraphs(doc: OpenXmlPackage) -> list[ET.Element]:
    """Body paragraphs that have visible text."""
    return [
        paragraph
        for paragraph in word_body_paragraphs(doc)
        if norm_key(word_paragraph_text(paragraph, doc))
    ]


def word_paragraphs_containing(doc: OpenXmlPackage, text: object) -> list[ET.Element]:
    """Body paragraphs whose visible text contains ``text``, ignoring whitespace and case.

    The entries of a generated listing, such as a table of contents
    (:func:`word_listing_entry_text`), repeat the text they list and are
    not where that text is, so text is not looked for in them.
    """
    wanted = norm_key(text)
    if not wanted:
        return []
    return [
        paragraph
        for paragraph, segments in _word_paragraph_search_segments(doc)
        if any(wanted in norm_key(segment) for segment in segments)
    ]


def _word_paragraph_search_segments(doc: OpenXmlPackage) -> list[tuple[ET.Element, list[str]]]:
    """Each body paragraph with the stretches of its visible text :func:`word_paragraphs_containing` searches.

    The stretches are the paragraph's text split at the generated listing
    text it shows, which is left out (:func:`word_unlisted_text_segments`).
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    listed = word_listing_entry_text(body, doc)
    return [
        (paragraph, word_unlisted_text_segments(paragraph, listed, doc))
        for paragraph in word_body_paragraphs(doc)
    ]


def word_paragraph_search_texts(doc: OpenXmlPackage) -> list[str]:
    """The texts :func:`word_paragraphs_containing` looks for text in, one per stretch of a paragraph.

    What a selector finding a paragraph by its text compares with its
    seed's (:func:`~..rules_common.phrase_places_outgrow_seed`).
    """
    return [segment for _paragraph, segments in _word_paragraph_search_segments(doc) for segment in segments]


def word_paragraph_by_text(
    doc: OpenXmlPackage,
    text: object,
    occurrence: int = 1,
) -> ET.Element | None:
    """The ``occurrence``-th (one-based) paragraph whose text contains ``text``.

    The paragraphs are those :func:`word_paragraphs_containing` finds, in
    document order. Where the document shows the text in more places than
    the seed did (:func:`~..rules_common.phrase_places_outgrow_seed`), none
    is selected: a copy the submission adds -- the phrase in white 1 pt
    type before the original, or in a text box -- would otherwise be the
    one found, and formatting it as the task asks would answer for the
    paragraph the task is about while that paragraph is unchanged. A seed
    paragraph that no longer says the text, a letter of it swapped for a
    look-alike or a 1 pt letter slipped into it, still counts the place it
    showed it in, so disabling the original does not leave the copy alone.
    """
    if occurrence < 1:
        return None
    if word_paragraph_text_outgrows_seed(doc, text):
        return None
    matches = word_paragraphs_containing(doc, text)
    return matches[occurrence - 1] if len(matches) >= occurrence else None


def word_paragraph_text_outgrows_seed(doc: OpenXmlPackage, text: object) -> bool:
    """Whether the body shows ``text`` in more places than the seed did, as a paragraph selector reads them.

    The places are the stretches :func:`word_paragraph_search_texts` reads,
    with what each run draws (:func:`word_guarded_places`), compared with
    the seed's by :func:`~..rules_common.phrase_places_outgrow_seed`.
    """
    return phrase_places_outgrow_seed(doc, text, word_guarded_places)


def word_paragraph_named(doc: OpenXmlPackage, text: object) -> ET.Element | None:
    """The body paragraph that ``text`` names, or None when none mentions it.

    A paragraph whose whole text is ``text`` (a heading or caption) is
    preferred over an earlier paragraph that only mentions it, such as an
    introduction or a table-of-contents line; without one, the first
    paragraph containing the text is used. Where the body shows the text in
    more places than the seed did (:func:`word_paragraph_text_outgrows_seed`),
    which paragraph it names is not settled and none is: a 1 pt white
    paragraph saying it, put at the top, would otherwise be the one named.
    """
    wanted = norm_key(text)
    if word_paragraph_text_outgrows_seed(doc, text):
        return None
    candidates = word_paragraphs_containing(doc, text)
    return next(
        (
            paragraph
            for paragraph in candidates
            if norm_key(word_paragraph_text(paragraph, doc)) == wanted
        ),
        candidates[0] if candidates else None,
    )


def word_paragraph_by_index(doc: OpenXmlPackage, index: int) -> ET.Element | None:
    """The ``index``-th non-blank paragraph; a negative index counts from the end.

    The index names the paragraph the seed has there. A paragraph the
    submission puts in front of it -- a 1 pt white line holding only the
    field the task asks for -- would take its index, and answer for the
    paragraph the task is about while that paragraph is unchanged; so where
    the index no longer settles which paragraph is meant
    (:func:`word_paragraph_index_outgrows_seed`) none is selected.
    """
    paragraphs = word_nonblank_paragraphs(doc)
    if not _word_index_in(paragraphs, index) or word_paragraph_index_outgrows_seed(doc, index):
        return None
    return paragraphs[index - 1] if index > 0 else paragraphs[index]


def _word_index_in(items: Sequence[object], index: int) -> bool:
    """Whether a one-based index, negative counting from the end, names one of ``items``."""
    return index != 0 and abs(index) <= len(items)


def word_paragraph_drawn_text(
    paragraph: ET.Element,
    doc: OpenXmlPackage,
    drawn: Callable[[ET.Element, ET.Element | None], bool],
) -> str:
    """The text one paragraph draws: its visible text (:func:`word_paragraph_text`) without the runs ``drawn``
    (:func:`word_run_drawn_test`) finds no reader sees, as a seed guard tells an object by what it draws
    (:class:`~..rules_common.SeenObject`)."""
    return "".join(
        text
        for text, shown in word_unlisted_text_places(paragraph, set(), doc, drawn, whole=True)[0]
        if shown
    )


def word_paragraph_index_outgrows_seed(doc: OpenXmlPackage, index: int) -> bool:
    """Whether more paragraphs stand for the seed's paragraph at one non-blank index than that paragraph alone.

    The paragraph at the index counts, and so does every paragraph that can
    be the seed's paragraph there kept, drawing what it drew
    (:func:`word_paragraph_drawn_text`, :func:`~..rules_common.objects_outgrow_seed`):
    the seed's paragraph pushed past the index by one put before it, and
    that one, are two. An index past the seed's last non-blank paragraph
    names one the task adds, and is read as it stands.
    """

    def seen(package: OpenXmlPackage) -> list[SeenObject]:
        paragraphs = word_nonblank_paragraphs(package)
        chosen = (paragraphs[index - 1] if index > 0 else paragraphs[index]) if _word_index_in(paragraphs, index) else None
        drawn = word_run_drawn_test(package)
        return [
            SeenObject(int(paragraph is chosen), "paragraph", text=word_paragraph_drawn_text(paragraph, package, drawn))
            for paragraph in paragraphs
        ]

    return objects_outgrow_seed(doc, seen, closest=False)


def word_select_paragraph(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> ET.Element | None:
    """The paragraph a rule names.

    ``paragraph_index`` selects among non-blank paragraphs; otherwise ``text``
    and ``occurrence`` select the n-th paragraph containing the text. A rule
    naming neither selects none.
    """
    if "paragraph_index" in params:
        return word_paragraph_by_index(doc, params["paragraph_index"])
    return word_paragraph_by_text(doc, params.get("text", ""), params.get("occurrence", 1))


def word_select_paragraphs(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The selected paragraph, or every body paragraph when the rule names none."""
    if "paragraph_index" in params or "text" in params:
        paragraph = word_select_paragraph(doc, params)
        return [] if paragraph is None else [paragraph]
    return word_body_paragraphs(doc)


def word_style_body_paragraphs(
    doc: OpenXmlPackage,
    style_name: object = None,
    seed: OpenXmlPackage | None = None,
) -> list[ET.Element] | None:
    """The body paragraphs with visible text that Word shows in one paragraph style.

    These are the paragraphs of the body's own flow, content controls
    looked through; a table cell or a text box holds its own text, which a
    task about "the body text" does not mean. ``style_name`` is a style's
    id, name or alias, and without it the style is the document's default
    paragraph style. A paragraph whose ``w:pStyle`` names no style the
    document defines is shown in the default style, and so is one naming
    none. None when the named style is not in the document, which is a
    selector that cannot be resolved rather than a style with no text. An
    alias the document lost is read through ``seed`` (:func:`word_style_matching`).
    """
    default = word_default_style(doc, "paragraph")
    if style_name is None or not str(style_name).strip():
        wanted = default
    else:
        wanted = word_style_matching(doc, "paragraph", str(style_name), seed)
        if wanted is None:
            return None
    matches: list[ET.Element] = []
    for section in word_sections(doc):
        for paragraph in section["paragraphs"]:
            if not norm_key(word_paragraph_text(paragraph)):
                continue
            if word_paragraph_style(doc, paragraph) is wanted:
                matches.append(paragraph)
    return matches


def word_paragraph_text_pattern(paragraph: ET.Element, doc: OpenXmlPackage | None = None) -> re.Pattern[str]:
    """A pattern the :func:`norm_key` of a paragraph's visible text matches, each field result a wildcard.

    A field's cached result is whatever the file last computed, and Word or
    LibreOffice replace it when they update the field (LibreOffice
    recomputes a DATE on every save), so the same paragraph shows other
    text there afterwards. The results are those
    :func:`word_field_result_elements` finds.
    """
    results = {id(element) for _instruction, elements in word_field_result_elements(paragraph) for element in elements}
    parts: list[str] = []
    for element, text in word_shown_text_pieces(paragraph, doc, nested_paragraphs=False):
        if id(element) in results:
            if not parts or parts[-1] != ".*?":
                parts.append(".*?")
        else:
            parts.append(re.escape(norm_key(text)))
    return re.compile("".join(parts), re.DOTALL)


def word_style_paragraphs_to_check(
    doc: OpenXmlPackage,
    style_name: object,
    seed: OpenXmlPackage | None,
) -> list[ET.Element] | None:
    """The paragraphs a style-wide formatting rule reads: the seed's, found again by their text.

    A task asking that "the body text" be formatted means the paragraphs the seed shows in that
    style, whatever style the submission gives them: moving a paragraph into another style that
    looks the same leaves it unformatted but out of the style's set. So each paragraph of the
    style in ``seed`` is found again, in order, by its text among the submission's body
    paragraphs, and the submission's own paragraphs of the style are added to them. A field
    result in a seed paragraph matches whatever the submission shows there
    (:func:`word_paragraph_text_pattern`), since updating the field changes it. None when a
    seed paragraph's text is no longer there, or the style cannot be resolved. Without a seed,
    the submission's paragraphs of the style are read (:func:`word_style_body_paragraphs`).
    """
    current = word_style_body_paragraphs(doc, style_name, seed)
    if seed is None:
        return current
    seeded = word_style_body_paragraphs(seed, style_name)
    if seeded is None:
        return None
    body = [
        paragraph
        for section in word_sections(doc)
        for paragraph in section["paragraphs"]
        if norm_key(word_paragraph_text(paragraph))
    ]
    found: list[ET.Element] = []
    position = 0
    for paragraph in seeded:
        pattern = word_paragraph_text_pattern(paragraph)
        index = next(
            (i for i in range(position, len(body)) if pattern.fullmatch(norm_key(word_paragraph_text(body[i])))),
            None,
        )
        if index is None:
            return None
        found.append(body[index])
        position = index + 1
    return found + [paragraph for paragraph in current or [] if all(paragraph is not seen for seen in found)]


def word_style_paragraphs_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The body has paragraphs with text in the style the rule names, its default paragraph style when it names none."""
    return bool(word_style_body_paragraphs(doc, rule.params.get("style_name")))


# ---------------------------------------------------------------------------
# Paragraph property resolution: direct formatting, numbering level, style
# chain, document defaults
# ---------------------------------------------------------------------------


def word_paragraph_style_id(paragraph: ET.Element | None) -> str:
    """The style id a paragraph references directly, or the empty string."""
    properties = first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS) if paragraph is not None else None
    return ns_attr(first_child(properties, "pStyle", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")


def word_paragraph_style(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> ET.Element | None:
    """The paragraph style applied to a paragraph: its ``w:pStyle`` or the default one.

    ``w:pStyle`` is resolved by style id alone (:func:`word_style_by_id`), and
    one naming no style the document defines is shown in the default
    paragraph style, as Word shows it.
    """
    style_id = word_paragraph_style_id(paragraph)
    if style_id:
        style = word_style_by_id(doc, "paragraph", style_id)
        if style is not None:
            return style
    return word_default_style(doc, "paragraph")


def word_style_chain(
    doc: OpenXmlPackage,
    style: ET.Element | None,
) -> list[ET.Element]:
    """A style followed by every style it is based on, nearest first."""
    chain: list[ET.Element] = []
    seen: set[str] = set()
    while style is not None:
        style_id = ns_attr(style, WORDPROCESSINGML_NS, "styleId", "")
        if style_id in seen:
            break
        seen.add(style_id)
        chain.append(style)
        based_on = ns_attr(first_child(style, "basedOn", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")
        style = (
            word_style_by_id(doc, ns_attr(style, WORDPROCESSINGML_NS, "type", ""), based_on)
            if based_on
            else None
        )
    return chain


def word_document_default_ppr(doc: OpenXmlPackage) -> ET.Element | None:
    """The paragraph properties in ``w:docDefaults``."""
    defaults = first_child(doc.xml("word/styles.xml"), "docDefaults", ns=WORDPROCESSINGML_NS)
    return first_child(first_child(defaults, "pPrDefault", ns=WORDPROCESSINGML_NS), "pPr", ns=WORDPROCESSINGML_NS)


def word_style_property_sources(
    doc: OpenXmlPackage,
    style: ET.Element | None,
) -> list[ET.Element]:
    """Paragraph-property elements a style resolves through, most specific first."""
    sources = [
        properties
        for item in word_style_chain(doc, style)
        if (properties := first_child(item, "pPr", ns=WORDPROCESSINGML_NS)) is not None
    ]
    defaults = word_document_default_ppr(doc)
    if defaults is not None:
        sources.append(defaults)
    return sources


def word_paragraph_numbering_level(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> ET.Element | None:
    """The numbering level a paragraph uses, from its own ``w:numPr`` or its style's.

    ``w:numId`` and ``w:ilvl`` resolve separately, each from the nearest
    source stating it, so a paragraph that states only its level keeps the
    list its style numbers it in. ``w:numId`` 0 removes the numbering.
    """
    if paragraph is None:
        return None
    direct = first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS)
    style = word_paragraph_style(doc, paragraph)
    candidates = ([direct] if direct is not None else []) + word_style_property_sources(doc, style)
    num_id: str | None = None
    ilvl: str | None = None
    for properties in candidates:
        num_pr = first_child(properties, "numPr", ns=WORDPROCESSINGML_NS)
        num_id_element = first_child(num_pr, "numId", ns=WORDPROCESSINGML_NS)
        ilvl_element = first_child(num_pr, "ilvl", ns=WORDPROCESSINGML_NS)
        if num_id is None and num_id_element is not None:
            num_id = ns_attr(num_id_element, WORDPROCESSINGML_NS, "val", "")
        if ilvl is None and ilvl_element is not None:
            ilvl = ns_attr(ilvl_element, WORDPROCESSINGML_NS, "val", "")
    if num_id in (None, "", "0"):
        return None
    return word_numbering_level_by_num_id(
        doc,
        num_id,
        ilvl or "",
        style_id=ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""),
    )


def word_paragraph_property_sources(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> list[ET.Element]:
    """Paragraph-property elements a paragraph resolves through, most specific first.

    Order: the paragraph's own ``w:pPr``, its style and the styles that one
    is based on, the table style of the cell it sits in
    (:func:`word_table_style_properties`), then the document defaults. The
    ``w:pPr`` of its numbering level sits right under the paragraph's own
    when the paragraph's own ``w:numPr`` names the list, and right under the
    style chain when the list comes from the style: Word and LibreOffice
    then show the style's indents over the level's.
    """
    if paragraph is None:
        return []
    sources: list[ET.Element] = []
    direct = first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS)
    if direct is not None:
        sources.append(direct)
    level = word_paragraph_numbering_level(doc, paragraph)
    level_properties = first_child(level, "pPr", ns=WORDPROCESSINGML_NS) if level is not None else None
    direct_list = first_child(
        first_child(direct, "numPr", ns=WORDPROCESSINGML_NS), "numId", ns=WORDPROCESSINGML_NS
    ) is not None
    if level_properties is not None and direct_list:
        sources.append(level_properties)
    sources.extend(
        properties
        for item in word_style_chain(doc, word_paragraph_style(doc, paragraph))
        if (properties := first_child(item, "pPr", ns=WORDPROCESSINGML_NS)) is not None
    )
    if level_properties is not None and not direct_list:
        sources.append(level_properties)
    sources.extend(word_table_style_properties(doc, paragraph, "pPr"))
    defaults = word_document_default_ppr(doc)
    if defaults is not None:
        sources.append(defaults)
    return sources


def effective_tab_stops(doc: OpenXmlPackage, paragraph: ET.Element) -> list[ET.Element]:
    """The tab stops a paragraph has once every source's ``w:tabs`` is merged.

    Word does not let the nearest ``w:tabs`` replace the others: each source,
    from the document defaults through the style chain to the paragraph,
    adds its stops by position, and a ``clear`` stop removes the one an
    earlier source set at that position.
    """
    stops: dict[str, ET.Element] = {}
    for properties in reversed(word_paragraph_property_sources(doc, paragraph)):
        tabs = first_child(properties, "tabs", ns=WORDPROCESSINGML_NS)
        for tab in child_elements(tabs, "tab", ns=WORDPROCESSINGML_NS):
            position = ns_attr(tab, WORDPROCESSINGML_NS, "pos", "")
            if ns_attr(tab, WORDPROCESSINGML_NS, "val", "left") == "clear":
                stops.pop(position, None)
            else:
                stops[position] = tab
    return list(stops.values())


def word_resolved_element(
    sources: Sequence[ET.Element],
    name: str,
) -> ET.Element | None:
    """The most specific ``w:pPr`` child with the given name."""
    for properties in sources:
        element = first_child(properties, name, ns=WORDPROCESSINGML_NS)
        if element is not None:
            return element
    return None


def word_resolved_attributes(
    sources: Sequence[ET.Element],
    name: str,
    attributes: Sequence[str],
) -> dict[str, str]:
    """Attributes of the most specific ``w:pPr`` child that states any of them.

    Attributes that describe one property in two units (``w:before`` and
    ``w:beforeLines``, ``w:firstLine`` and ``w:hanging``) travel together: the
    source that states one of them decides the property, so a paragraph that
    overrides its style's ``w:beforeLines`` with a plain ``w:before`` is read
    from its own value only.
    """
    for properties in sources:
        element = first_child(properties, name, ns=WORDPROCESSINGML_NS)
        if element is None:
            continue
        found = {
            attribute: value
            for attribute in attributes
            if (value := ns_attr(element, WORDPROCESSINGML_NS, attribute)) is not None
        }
        if found:
            return found
    return {}


WORD_PARAGRAPH_TOGGLES_ON_BY_DEFAULT = frozenset({"snapToGrid", "autoSpaceDE", "autoSpaceDN", "widowControl"})
"""On/off paragraph properties Word and LibreOffice show on when no source states them.

Word writes ``<w:snapToGrid w:val="0"/>`` for an unticked box and nothing
for a ticked one, so an absent element means on for these. Widow control
is on in both applications for a paragraph whose markup never mentions it."""


def word_resolved_toggle(sources: Sequence[ET.Element], name: str) -> bool:
    """Whether an on/off paragraph property such as ``w:keepNext`` is in effect.

    A property no source states takes its schema default, which is off
    except for :data:`WORD_PARAGRAPH_TOGGLES_ON_BY_DEFAULT`.
    """
    element = word_resolved_element(sources, name)
    if element is None:
        return name in WORD_PARAGRAPH_TOGGLES_ON_BY_DEFAULT
    value = ns_attr(element, WORDPROCESSINGML_NS, "val")
    return True if value is None else word_on_off_value(value)


# ---------------------------------------------------------------------------
# Table styles: what the style of the table a paragraph sits in gives it
# ---------------------------------------------------------------------------


class WordCellPosition(NamedTuple):
    """Where one paragraph's cell sits in its innermost table, zero-based."""

    table: ET.Element
    row: int
    column: int
    rows: int
    columns: int


_CELL_POSITIONS: weakref.WeakKeyDictionary[ET.Element, dict[ET.Element, tuple[WordCellPosition, ...]]] = (
    weakref.WeakKeyDictionary()
)
"""Per parsed part root, the positions of the cells every paragraph inside a table sits in, outermost first."""


def _word_wrapped_children(parent: ET.Element, name: str) -> list[ET.Element]:
    """Children named ``name``, looking through content controls and custom XML."""
    found: list[ET.Element] = []
    for child in parent:
        local = local_name(child.tag)
        if local == name:
            found.append(child)
        elif local in {"sdt", "customXml"}:
            content = first_child(child, "sdtContent") if local == "sdt" else child
            if content is not None:
                found.extend(_word_wrapped_children(content, name))
    return found


def word_table_rows(table: ET.Element | None) -> list[ET.Element]:
    """The rows of one table as Word shows them, in order.

    A content control (``w:sdt``) or custom XML element wrapped around rows,
    as a repeating-section control is, holds rows of the table and is
    looked through; a row whose deletion is tracked (``w:trPr/w:del``) is
    no longer shown and is left out.
    """
    if table is None:
        return []
    return [row for row in _word_wrapped_children(table, "tr") if not word_row_deleted(row)]


def word_table_header_row_count(table: ET.Element | None) -> int:
    """How many rows at the top of a table repeat as its header (``w:trPr/w:tblHeader``).

    Only an unbroken run of such rows from the first one is a header; a row
    marked further down is not repeated.
    """
    count = 0
    for row in word_table_rows(table):
        if not word_property_on(
            first_child(first_child(row, "trPr", ns=WORDPROCESSINGML_NS), "tblHeader", ns=WORDPROCESSINGML_NS)
        ):
            break
        count += 1
    return count


def word_row_cells(row: ET.Element | None) -> list[ET.Element]:
    """The cells of one table row, looking through content controls and custom XML around them."""
    return [] if row is None else _word_wrapped_children(row, "tc")


_WORD_TEXT_BOX_CONTENT_TAGS = frozenset({qname(WORDPROCESSINGML_NS, "txbxContent"), qname(VML_NS, "textbox")})
"""The elements holding a text box's own story, a separate one from the paragraph anchoring it."""


def _word_cell_story_paragraphs(element: ET.Element) -> Iterator[ET.Element]:
    """The paragraphs below an element that are its own text, text boxes' stories left out."""
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    for child in element:
        if child.tag in _WORD_TEXT_BOX_CONTENT_TAGS:
            continue
        if child.tag == paragraph_tag:
            yield child
        yield from _word_cell_story_paragraphs(child)


def _word_cell_positions(root: ET.Element) -> dict[ET.Element, tuple[WordCellPosition, ...]]:
    """The positions of the cells every table paragraph below one part root sits in.

    Tables are visited outermost first, so a paragraph of a nested table
    lists the outer cell before the nested table's. A text box anchored in a
    cell holds a story of its own: its paragraphs are not in the cell, and
    the table style reaches them in neither Word nor LibreOffice, while a
    table inside the text box gives its own paragraphs its own cells.
    """
    cached = _CELL_POSITIONS.get(root)
    if cached is not None:
        return cached
    positions: dict[ET.Element, tuple[WordCellPosition, ...]] = {}
    table_tag = qname(WORDPROCESSINGML_NS, "tbl")
    for table in root.iter(table_tag):
        rows = word_table_rows(table)
        for row_index, row in enumerate(rows):
            cells = word_row_cells(row)
            for column_index, cell in enumerate(cells):
                position = WordCellPosition(table, row_index, column_index, len(rows), len(cells))
                for paragraph in _word_cell_story_paragraphs(cell):
                    positions[paragraph] = (*positions.get(paragraph, ()), position)
    _CELL_POSITIONS[root] = positions
    return positions


def word_paragraph_cell_positions(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> tuple[WordCellPosition, ...]:
    """Every table cell a paragraph of the body, a header or a footer sits in, outermost first."""
    if paragraph is None:
        return ()
    for path in ["word/document.xml", *doc.word_headers_footers()]:
        root = doc.xml(path)
        if root is None:
            continue
        positions = _word_cell_positions(root).get(paragraph)
        if positions:
            return positions
    return ()


def word_paragraph_cell_position(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
) -> WordCellPosition | None:
    """The innermost table cell a paragraph of the body, a header or a footer sits in."""
    positions = word_paragraph_cell_positions(doc, paragraph)
    return positions[-1] if positions else None


_TABLE_LOOK_BITS = {
    "firstRow": 0x0020,
    "lastRow": 0x0040,
    "firstColumn": 0x0080,
    "lastColumn": 0x0100,
    "noHBand": 0x0200,
    "noVBand": 0x0400,
}
"""The ``w:tblLook`` switches and the bit each has in the legacy hex ``w:val``."""

_DEFAULT_TABLE_LOOK = 0x04A0
"""The look Word gives a new table, and the one a table stating none shows."""


def word_table_look(table: ET.Element) -> dict[str, bool]:
    """Which conditional formats of its style a table shows.

    The named attributes Word 2010 writes decide a switch they state;
    otherwise the bit of the older hex ``w:val`` does. Without a ``w:val``
    -- a table with no ``w:tblLook`` at all included -- Word and LibreOffice
    show the look a new table gets, ``04A0``: header row, first column and
    banded rows on, total row, last column and banded columns off. A named
    attribute is read as Word and LibreOffice both read an on/off value
    (:func:`~..ooxml.word_on_off_value`); one spelled so that the two read
    it differently raises :class:`~..ooxml.UnreadableValue`.
    """
    look = first_child(first_child(table, "tblPr", ns=WORDPROCESSINGML_NS), "tblLook", ns=WORDPROCESSINGML_NS)
    raw = ns_attr(look, WORDPROCESSINGML_NS, "val")
    if raw is None:
        bits = _DEFAULT_TABLE_LOOK
    else:
        bits = int(raw, 16) if re.fullmatch(r"[0-9A-Fa-f]{1,4}", raw.strip()) else 0
    result: dict[str, bool] = {}
    for name, bit in _TABLE_LOOK_BITS.items():
        value = ns_attr(look, WORDPROCESSINGML_NS, name)
        stated = word_on_off_value(value) if value is not None else None
        result[name] = stated if stated is not None else bool(bits & bit)
    return result


def _band_size(table: ET.Element, chain: Sequence[ET.Element], name: str) -> int:
    """A table's row or column band size, from the table or its style; default 1."""
    for owner in (table, *chain):
        element = first_child(first_child(owner, "tblPr", ns=WORDPROCESSINGML_NS), name, ns=WORDPROCESSINGML_NS)
        value = word_decimal_number_value(ns_attr(element, WORDPROCESSINGML_NS, "val"))
        if value is not None and value > 0:
            return value
    return 1


LIBREOFFICE_CONDITIONAL_RANKS = {
    "nwCell": 0,
    "neCell": 0,
    "swCell": 0,
    "seCell": 0,
    "firstRow": 1,
    "lastRow": 1,
    "firstCol": 2,
    "lastCol": 2,
    "band1Vert": 3,
    "band2Vert": 3,
    "band1Horz": 4,
    "band2Horz": 4,
}
"""How LibreOffice ranks a table style's conditional formats where several
apply to one cell, most specific first: a corner cell's own, the header and
total rows over the first and last columns, and column bands over row bands.
ECMA-376, and Word with it, rank the columns over the rows and row bands over
column bands (:func:`word_table_conditional_types`). The ranking holds for
every property a format gives -- borders, shading, paragraph and run
properties alike."""

WORD_TABLE_STYLE_READERS = ("word", "libreoffice")
"""The applications whose reading of a table style's conditional formats a
rule has to hold under (:func:`word_holds_as_shown`)."""


def word_table_conditional_types(
    position: WordCellPosition,
    chain: Sequence[ET.Element] = (),
    reader: str = "word",
) -> list[str]:
    """The ``w:tblStylePr`` types that apply to one cell, most specific first.

    ECMA-376 applies a table style's conditional formats in the order whole
    table, column bands, row bands, first and last row, first and last
    column, then the four corner cells, each overriding the ones before;
    this list is that order reversed. A corner applies where both its row
    and its column switch are on, and bands skip the header and total rows
    and columns and count from the first body row or column.

    The header row is the first row and every row repeating as a header
    with it (:func:`word_table_header_row_count`): Word and LibreOffice give
    each of them the first-row format. Row bands still count from the
    second row, as LibreOffice lays them out.

    ``reader`` "libreoffice" lists the types as LibreOffice applies them
    instead: ranked by :data:`LIBREOFFICE_CONDITIONAL_RANKS`, every band one
    row or column wide whatever ``w:tblStyleRowBandSize`` and
    ``w:tblStyleColBandSize`` say, and without ``wholeTable``, a format
    LibreOffice does not apply at all.
    """
    libreoffice = reader == "libreoffice"
    look = word_table_look(position.table)
    first_row = look["firstRow"] and position.row < max(1, word_table_header_row_count(position.table))
    last_row = look["lastRow"] and position.row == position.rows - 1
    first_column = look["firstColumn"] and position.column == 0
    last_column = look["lastColumn"] and position.column == position.columns - 1
    types: list[str] = []
    for applies, name in (
        (last_row and last_column, "seCell"),
        (last_row and first_column, "swCell"),
        (first_row and last_column, "neCell"),
        (first_row and first_column, "nwCell"),
        (last_column, "lastCol"),
        (first_column, "firstCol"),
        (last_row, "lastRow"),
        (first_row, "firstRow"),
    ):
        if applies:
            types.append(name)
    if not look["noHBand"] and not (first_row or last_row):
        size = 1 if libreoffice else _band_size(position.table, chain, "tblStyleRowBandSize")
        index = position.row - (1 if look["firstRow"] else 0)
        types.append("band1Horz" if (index // size) % 2 == 0 else "band2Horz")
    if not look["noVBand"] and not (first_column or last_column):
        size = 1 if libreoffice else _band_size(position.table, chain, "tblStyleColBandSize")
        index = position.column - (1 if look["firstColumn"] else 0)
        types.append("band1Vert" if (index // size) % 2 == 0 else "band2Vert")
    if libreoffice:
        return sorted(types, key=LIBREOFFICE_CONDITIONAL_RANKS.__getitem__)
    types.append("wholeTable")
    return types


_TABLE_STYLE_READER: ContextVar[str] = ContextVar("word_table_style_reader", default="word")
"""Whose reading of table styles' conditional formats the paragraph and run
properties of table text are resolved under (:func:`word_holds_as_shown`)."""


def _word_has_conditional_table_text(doc: OpenXmlPackage) -> bool:
    """Whether a document's styles have a conditional table format and its body, a header or a footer a table."""
    styles = doc.xml("word/styles.xml")
    if styles is None or next(styles.iter(qname(WORDPROCESSINGML_NS, "tblStylePr")), None) is None:
        return False
    table_tag = qname(WORDPROCESSINGML_NS, "tbl")
    return any(
        root is not None and next(root.iter(table_tag), None) is not None
        for root in (doc.xml(path) for path in ("word/document.xml", *doc.word_headers_footers()))
    )


def word_holds_as_shown(doc: OpenXmlPackage, check: Callable[[], bool]) -> bool:
    """Whether a check holds both as Word and as LibreOffice show a document's table text.

    The two rank a table style's conditional formats differently
    (:func:`word_table_conditional_types`), so text in a cell where the
    formats they pick differ -- the corner of a header row and a first
    column, a row band crossing a column band -- shows the paragraph and run
    properties the style gives there differently. The check is run under
    each reading (:func:`word_table_style_properties`) and passes only when
    both pass: a property the two show differently then fails the assertion
    and its negation alike. A document whose styles have no conditional
    formats, or that has no table, reads the same either way and is checked
    once.
    """
    if not check():
        return False
    if not _word_has_conditional_table_text(doc):
        return True
    token = _TABLE_STYLE_READER.set("libreoffice")
    try:
        return check()
    finally:
        _TABLE_STYLE_READER.reset(token)


def word_table_style(doc: OpenXmlPackage, table: ET.Element | None) -> ET.Element | None:
    """The table style a table uses: its ``w:tblStyle``, or the default table style."""
    if table is None:
        return None
    style_id = ns_attr(
        first_child(first_child(table, "tblPr", ns=WORDPROCESSINGML_NS), "tblStyle", ns=WORDPROCESSINGML_NS),
        WORDPROCESSINGML_NS,
        "val",
        "",
    )
    if style_id and (style := word_style_by_id(doc, "table", style_id)) is not None:
        return style
    return word_default_style(doc, "table")


def word_table_style_properties(
    doc: OpenXmlPackage,
    paragraph: ET.Element | None,
    name: str,
) -> list[ET.Element]:
    """The ``w:rPr`` or ``w:pPr`` elements a table style gives one paragraph's cell.

    ``name`` is ``rPr`` or ``pPr``. The conditional formats that apply to the
    cell come first, most specific first, then the style's own properties;
    each is looked up through the style and the table styles it is based
    on, nearest first. A paragraph outside any table gets nothing.

    Which formats apply, and in what order, is Word's reading unless
    :func:`word_holds_as_shown` is checking LibreOffice's.
    """
    position = word_paragraph_cell_position(doc, paragraph)
    if position is None:
        return []
    chain = word_style_chain(doc, word_table_style(doc, position.table))
    if not chain:
        return []
    sources: list[ET.Element] = []
    for kind in word_table_conditional_types(position, chain, _TABLE_STYLE_READER.get()):
        for style in chain:
            for conditional in child_elements(style, "tblStylePr", ns=WORDPROCESSINGML_NS):
                if ns_attr(conditional, WORDPROCESSINGML_NS, "type", "") != kind:
                    continue
                properties = first_child(conditional, name, ns=WORDPROCESSINGML_NS)
                if properties is not None:
                    sources.append(properties)
    for style in chain:
        properties = first_child(style, name, ns=WORDPROCESSINGML_NS)
        if properties is not None:
            sources.append(properties)
    return sources


# ---------------------------------------------------------------------------
# Sections and pages
# ---------------------------------------------------------------------------


def word_paragraph_section_properties(paragraph: ET.Element) -> ET.Element | None:
    """The ``w:sectPr`` a paragraph carries, which ends a section after it."""
    return first_child(first_child(paragraph, "pPr", ns=WORDPROCESSINGML_NS), "sectPr", ns=WORDPROCESSINGML_NS)


def word_paragraph_sections(doc: OpenXmlPackage) -> list[list[ET.Element]]:
    """Body paragraphs grouped by section; a paragraph carrying ``w:sectPr`` ends its section.

    A text box's paragraphs sit inside the paragraph anchoring the box and
    are drawn on that paragraph's page, so they belong to its section, even
    when the anchor is the paragraph that ends it; a ``w:sectPr`` inside a
    text box ends no section.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    parents = {child: parent for parent in body.iter() for child in parent} if body is not None else {}
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    section_of: dict[ET.Element, int] = {}
    sections: list[list[ET.Element]] = [[]]
    for paragraph in word_body_paragraphs(doc):
        anchor = parents.get(paragraph)
        while anchor is not None and anchor.tag != paragraph_tag:
            anchor = parents.get(anchor)
        if anchor is not None and anchor in section_of:
            section_of[paragraph] = section_of[anchor]
            sections[section_of[anchor]].append(paragraph)
            continue
        section_of[paragraph] = len(sections) - 1
        sections[-1].append(paragraph)
        if word_paragraph_section_properties(paragraph) is not None:
            sections.append([])
    if not sections[-1] and len(sections) > 1:
        sections.pop()
    return sections


def word_section_index(doc: OpenXmlPackage, paragraph: ET.Element) -> int | None:
    """The one-based section a paragraph belongs to."""
    for index, section in enumerate(word_paragraph_sections(doc), start=1):
        if any(item is paragraph for item in section):
            return index
    return None


def word_paragraph_breaks(paragraph: ET.Element, kind: str) -> list[ET.Element]:
    """``w:br`` elements of the requested ``page`` or ``column`` type a paragraph shows.

    The markup Word shows is read (:func:`word_effective_elements`), so a
    break whose deletion is tracked breaks nothing. A break in a text box
    anchored in the paragraph is the text box's, and breaks no page of the
    body: Word and LibreOffice lay a text box's story out in the box.
    """
    nested = {
        element
        for child in paragraph.iter(qname(WORDPROCESSINGML_NS, "p"))
        if child is not paragraph
        for element in child.iter(qname(WORDPROCESSINGML_NS, "br"))
    }
    return [
        element
        for element in word_effective_elements(paragraph, {"br"})
        if element.tag == qname(WORDPROCESSINGML_NS, "br")
        and element not in nested
        and ns_attr(element, WORDPROCESSINGML_NS, "type", "textWrapping") == kind
    ]


def word_paragraph_carries_break(paragraph: ET.Element, kind: str) -> bool:
    """Whether a paragraph carries a ``page``, ``column`` or ``section`` break."""
    if kind == "section":
        return word_paragraph_section_properties(paragraph) is not None
    if kind in ("page", "column"):
        return bool(word_paragraph_breaks(paragraph, kind))
    raise ValueError(f"unsupported break kind: {kind!r}")


def word_paragraph_page_break_sides(paragraph: ET.Element) -> tuple[bool, bool]:
    """Whether a paragraph's own page breaks lead its content, trail it, or both.

    The paragraph's runs are read in order. Visible content is non-empty
    ``w:t`` text or a drawing, picture or object. A ``w:br w:type="page"``
    seen before any of it leads, putting the paragraph on the new page --
    the form LibreOffice saves ``w:pageBreakBefore`` in -- and one seen after
    some of it trails, starting the next content on a new page. A break in
    a text box the paragraph anchors is the text box's, and is not read.
    """
    shown = False
    leading = trailing = False
    visible_objects = {qname(WORDPROCESSINGML_NS, name) for name in ("drawing", "pict", "object")}

    def own(node: ET.Element) -> Iterator[ET.Element]:
        yield node
        if node.tag not in visible_objects:
            for child in node:
                yield from own(child)

    for run in word_paragraph_runs(paragraph):
        for element in own(run):
            if element.tag == qname(WORDPROCESSINGML_NS, "t") and element.text:
                shown = True
            elif element.tag in visible_objects:
                shown = True
            elif (
                element.tag == qname(WORDPROCESSINGML_NS, "br")
                and ns_attr(element, WORDPROCESSINGML_NS, "type", "textWrapping") == "page"
            ):
                if shown:
                    trailing = True
                else:
                    leading = True
    return leading, trailing


def word_section_starts_new_page(section: WordSection) -> bool:
    """Whether a section begins on a new page rather than after what came before it.

    A section's own ``w:sectPr`` -- the one stored in the paragraph that ends
    it, or the body's for the last -- says how *that* section starts:
    ``nextPage`` (the default), ``evenPage`` or ``oddPage`` begin a page,
    ``continuous`` and ``nextColumn`` do not.
    """
    kind = ns_attr(
        first_child(section["sectPr"], "type", ns=WORDPROCESSINGML_NS) if section["sectPr"] is not None else None,
        WORDPROCESSINGML_NS,
        "val",
        "nextPage",
    )
    return kind not in ("continuous", "nextColumn")


def word_section_page_break_after(doc: OpenXmlPackage) -> list[ET.Element]:
    """The paragraphs ending a section that is followed by one starting on a new page."""
    sections = word_sections(doc)
    return [
        section["paragraphs"][-1]
        for section, following in zip(sections, sections[1:])
        if section["sectPr"] is not None and section["paragraphs"] and word_section_starts_new_page(following)
    ]


def word_paragraph_starts_new_page_after(
    paragraph: ET.Element,
    section_breaks: Sequence[ET.Element] = (),
) -> bool:
    """Whether the content after this paragraph begins on a new page.

    True for a page break after some of its content, and for a paragraph
    ending a section when the next section starts on a new page
    (``section_breaks``, from :func:`word_section_page_break_after`). A page
    break before all of its content moves the paragraph itself to the new
    page instead.
    """
    if word_paragraph_page_break_sides(paragraph)[1]:
        return True
    return any(ending is paragraph for ending in section_breaks)


def word_table_opening_paragraph(
    paragraph: ET.Element,
    cell: ET.Element,
    parents: Mapping[ET.Element, ET.Element],
) -> bool:
    """Whether a paragraph is the first one of the first cell of the first row
    of a table that is not nested in another."""

    def nearest(element: ET.Element, name: str) -> ET.Element | None:
        ancestor = parents.get(element)
        while ancestor is not None and ancestor.tag != qname(WORDPROCESSINGML_NS, name):
            ancestor = parents.get(ancestor)
        return ancestor

    row = nearest(cell, "tr")
    table = nearest(row, "tbl") if row is not None else None
    return (
        table is not None
        and nearest(table, "tc") is None
        and next(table.iter(qname(WORDPROCESSINGML_NS, "tr")), None) is row
        and next(row.iter(qname(WORDPROCESSINGML_NS, "tc")), None) is cell
        and next(cell.iter(qname(WORDPROCESSINGML_NS, "p")), None) is paragraph
    )


def word_break_coincidence_test(doc: OpenXmlPackage) -> Callable[[ET.Element | None, ET.Element], bool]:
    """A test of whether one page or column break of a document's body starts no page beyond the break before it.

    The test takes the previous break and the break, each a ``w:br`` or a
    paragraph whose "page break before" is the break, in document order; a
    previous break of None is no break. Two breaks that fall at the same
    place start one page between them, not two, and LibreOffice merges them
    when it saves: a paragraph's "page break before" at the top of a page a
    trailing page or column break of the paragraph just before it already
    started adds no page; nor does one on the paragraph that opens a table
    (:func:`word_table_opening_paragraph`) when the paragraph just before
    that table ends with such a break, which is how LibreOffice saves a page
    break before a table; and a second explicit break with no text or
    drawing between it and the first in the same paragraph adds none either.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if body is None:
        return lambda previous, brk: False
    order = word_shown_descendants(body)
    position = {id(element): index for index, element in enumerate(order)}
    parents = {child: parent for parent in body.iter() for child in parent}
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    block_tags = {paragraph_tag, qname(WORDPROCESSINGML_NS, "tbl"), qname(WORDPROCESSINGML_NS, "sdt")}
    content_positions = sorted(
        position[id(element)]
        for element in order
        if (element.tag in WORD_TEXT_ELEMENTS and (element.text or "").strip())
        or local_name(element.tag) in ("drawing", "pict")
    )

    def content_between(low: int, high: int) -> bool:
        index = bisect.bisect_right(content_positions, low)
        return index < len(content_positions) and content_positions[index] < high

    def paragraph_of(element: ET.Element) -> ET.Element | None:
        node: ET.Element | None = element
        while node is not None and node.tag != paragraph_tag:
            node = parents.get(node)
        return node

    def ends_with_break(paragraph: ET.Element, brk: ET.Element) -> bool:
        last = max((position[id(node)] for node in paragraph.iter() if id(node) in position), default=position[id(brk)])
        return not content_between(position[id(brk)], last + 1)

    def is_prev_block_sibling(previous: ET.Element | None, block: ET.Element) -> bool:
        parent = parents.get(block)
        if previous is None or parent is None or parents.get(previous) is not parent:
            return False
        blocks = [child for child in parent if child.tag in block_tags]
        if block not in blocks:
            return False
        index = blocks.index(block)
        return index > 0 and blocks[index - 1] is previous

    def opened_table(paragraph: ET.Element) -> ET.Element | None:
        cell = parents.get(paragraph)
        while cell is not None and cell.tag != qname(WORDPROCESSINGML_NS, "tc"):
            cell = parents.get(cell)
        if cell is None or not word_table_opening_paragraph(paragraph, cell, parents):
            return None
        table = parents.get(cell)
        while table is not None and table.tag != qname(WORDPROCESSINGML_NS, "tbl"):
            table = parents.get(table)
        return table

    def coincides(previous: ET.Element | None, brk: ET.Element) -> bool:
        if previous is None or previous.tag == paragraph_tag or id(previous) not in position:
            return False
        if brk.tag == paragraph_tag:
            carrier = paragraph_of(previous)
            table = opened_table(brk)
            block = table if table is not None else brk
            return carrier is not None and is_prev_block_sibling(carrier, block) and ends_with_break(carrier, previous)
        return (
            id(brk) in position
            and paragraph_of(previous) is paragraph_of(brk)
            and not content_between(position[id(previous)], position[id(brk)])
        )

    return coincides


def word_coincident_break_count(doc: OpenXmlPackage, shown: list[ET.Element]) -> int:
    """How many distinct page boundaries a document's shown breaks make.

    Breaks that fall at the same place (:func:`word_break_coincidence_test`)
    count once. A line break (``w:br`` of textWrapping, ``w:cr``) is a line
    of its own and always counts. The counts were checked against
    LibreOffice's rendered page counts. ``shown`` is the breaks Word and
    LibreOffice both show, in document order.
    """
    coincides = word_break_coincidence_test(doc)
    count = 0
    previous: ET.Element | None = None
    for brk in shown:
        if brk.tag == qname(WORDPROCESSINGML_NS, "cr") or (
            brk.tag != qname(WORDPROCESSINGML_NS, "p")
            and ns_attr(brk, WORDPROCESSINGML_NS, "type", "textWrapping") == "textWrapping"
        ):
            count += 1
            previous = None
            continue
        if not coincides(previous, brk):
            count += 1
        previous = brk
    return count


def word_paragraph_pages(doc: OpenXmlPackage) -> list[list[ET.Element]]:
    """Body paragraphs grouped by the pages the document itself breaks.

    Pages are taken from explicit page breaks, ``w:pageBreakBefore``
    (resolved through the paragraph's styles) and non-continuous section
    breaks; a page break opening a paragraph starts a new page with that
    paragraph. A "page break before" that falls where a page break of the
    paragraph just before it already starts a page -- the form LibreOffice
    saves a page break before a table in -- starts no second one
    (:func:`word_break_coincidence_test`). Text that merely overflows a page
    is not counted: that is layout, which the package does not decide.

    ``w:lastRenderedPageBreak`` is not read. It is a cache of where Word last
    laid pages out, left in place by edits made after that layout and
    dropped or kept at will by other writers, and adding one moves no text:
    LibreOffice ignores it, so a stale marker would fail a correct break and
    an inserted one would pass a page change nobody sees.
    """
    paragraphs = word_body_paragraphs(doc)
    flow = set(word_body_flow_paragraphs(doc))
    pages: list[list[ET.Element]] = [[]]
    section_breaks = word_section_page_break_after(doc)
    coincides = word_break_coincidence_test(doc)
    previous: ET.Element | None = None
    for paragraph in paragraphs:
        if paragraph not in flow:
            pages[-1].append(paragraph)
            continue
        before = word_resolved_toggle(
            word_paragraph_property_sources(doc, paragraph), "pageBreakBefore"
        ) and not coincides(previous, paragraph)
        if pages[-1] and (before or word_paragraph_page_break_sides(paragraph)[0]):
            pages.append([])
        pages[-1].append(paragraph)
        if before:
            previous = paragraph
        if breaks := word_paragraph_breaks(paragraph, "page"):
            previous = breaks[-1]
        if word_paragraph_starts_new_page_after(paragraph, section_breaks):
            pages.append([])
    return [page for page in pages if page]


def word_page_index(doc: OpenXmlPackage, paragraph: ET.Element) -> int | None:
    """The one-based page a paragraph is on."""
    for index, page in enumerate(word_paragraph_pages(doc), start=1):
        if any(item is paragraph for item in page):
            return index
    return None


# ---------------------------------------------------------------------------
# Field instructions
#
# A field is a name followed by arguments and switches: ``TOC \o "1-3" \h``.
# Rules that ask about one switch previously smashed the instruction into a
# quote-stripped, space-stripped string and looked for a substring, which
# cannot tell ``\o "1-3"`` from ``\o "1-30"`` and breaks when the switches are
# written in another order. Parsing once, here, is what lets a rule ask for
# the switch it means.
# ---------------------------------------------------------------------------

def word_field_tokens(instruction: object) -> list[str]:
    """One field instruction split into its tokens, quoting removed.

    ``&quot;`` is written by some generators where Word writes ``"``, and the
    two mean the same thing, so it is folded in before the split. A quoted
    token runs to the next unescaped ``"``, and inside it ``\\x`` stands
    for ``x``, which is how LibreOffice writes ``\\@"dd\\ MMMM\\ yyyy"``.
    A backslash and the character after it are a switch token of their own
    even when an argument is glued to them, as in ``\\o"1-3"`` or
    ``\\#0.00``; the argument is the next token. Any other token runs to
    whitespace or a quote. A formula field's name ``=`` is a token of its
    own even when its expression follows unspaced, as Word and LibreOffice
    write ``=2+3``.
    """
    text = str(instruction or "").replace("&quot;", '"')
    tokens: list[str] = []
    index = 0
    while index < len(text):
        char = text[index]
        if char.isspace():
            index += 1
            continue
        if char == "=" and not tokens:
            tokens.append(char)
            index += 1
            continue
        if char == '"':
            piece: list[str] = []
            index += 1
            while index < len(text) and text[index] != '"':
                if text[index] == "\\" and index + 1 < len(text):
                    piece.append(text[index + 1])
                    index += 2
                else:
                    piece.append(text[index])
                    index += 1
            tokens.append("".join(piece))
            index += 1
            continue
        if char == "\\" and index + 1 < len(text) and not text[index + 1].isspace():
            tokens.append(text[index : index + 2])
            index += 2
            continue
        end = index
        while end < len(text) and not text[end].isspace() and text[end] != '"':
            end += 1
        tokens.append(text[index:end])
        index = end
    return tokens


def word_field_name(instruction: object) -> str:
    """The field a instruction invokes, upper-cased, or "" when it names none."""
    tokens = word_field_tokens(instruction)
    return tokens[0].upper() if tokens and not tokens[0].startswith("\\") else ""


def word_field_switches(instruction: object) -> list[tuple[str, str]]:
    """Every switch of one instruction, as (switch, argument) pairs.

    A switch is a backslash and one character; its argument is the next token
    unless that token is itself a switch, in which case the switch carries
    none and the argument reads "". The switch is lower-cased so ``\\O`` and
    ``\\o`` are one switch, but its argument is left as written because
    ``\\t "标题 1,1"`` names a style by its exact spelling.
    """
    tokens = word_field_tokens(instruction)
    pairs: list[tuple[str, str]] = []
    index = 1 if tokens and not tokens[0].startswith("\\") else 0
    while index < len(tokens):
        token = tokens[index]
        if not token.startswith("\\") or len(token) < 2:
            index += 1
            continue
        switch = token[1].lower()
        argument = token[2:]
        index += 1
        if not argument and index < len(tokens) and not tokens[index].startswith("\\"):
            argument = tokens[index]
            index += 1
        pairs.append((switch, argument))
    return pairs


def word_field_arguments(instruction: object) -> list[str]:
    """The arguments a field instruction gives before its first switch."""
    arguments: list[str] = []
    for token in word_field_tokens(instruction)[1:]:
        if token.startswith("\\"):
            break
        arguments.append(token)
    return arguments


def word_field_instruction_matches(instruction: object, expected: object) -> bool:
    """Whether a field instruction is the field ``expected`` spells.

    ``expected`` is a field code such as ``PAGE`` or ``TOC \\o "1-3" \\h``.
    Its field name has to be the instruction's, whole: ``PAGE`` is not
    ``NUMPAGES``, ``PAGEREF`` or ``SECTIONPAGES``, each of which shows a
    different number. The arguments it states have to open the
    instruction's, and every switch it states has to be among the
    instruction's with the same argument; the instruction may carry more.
    Case and whitespace are ignored.
    """
    name = word_field_name(expected)
    if not name or word_field_name(instruction) != name:
        return False
    wanted_arguments = [norm_key(argument) for argument in word_field_arguments(expected)]
    actual_arguments = [norm_key(argument) for argument in word_field_arguments(instruction)]
    if actual_arguments[: len(wanted_arguments)] != wanted_arguments:
        return False
    carried = {(switch, norm_key(argument)) for switch, argument in word_field_switches(instruction)}
    return all(
        (switch, norm_key(argument)) in carried for switch, argument in word_field_switches(expected)
    )


def word_field_switch_argument(instruction: object, switch: str) -> str | None:
    """What one switch of an instruction is given, or None when it is absent.

    A switch that is there but carries nothing reads as "", which is how a
    flag such as ``\\h`` is told from a switch the field never stated.
    """
    arguments = word_field_switch_arguments(instruction, switch)
    return arguments[0] if arguments else None


def word_field_switch_arguments(instruction: object, switch: str) -> list[str]:
    """What each occurrence of one switch of an instruction is given, in order.

    A general switch may be stated more than once: Word writes
    ``PAGE \\* Arabic \\* MERGEFORMAT``, one ``\\*`` for the number format
    and one keeping the formatting, and every occurrence applies. An
    occurrence carrying nothing reads as "".
    """
    wanted = str(switch or "").lstrip("\\").lower()[:1]
    if not wanted:
        return []
    return [argument for found, argument in word_field_switches(instruction) if found == wanted]


def word_field_instructions_named(
    doc: OpenXmlPackage,
    name: str,
    root: ET.Element | None = None,
) -> list[str]:
    """Every instruction in the document, or below ``root``, invoking a field.

    Header, footer and footnote parts are searched as well when no root is
    given, because a STYLEREF pulling the chapter title lives in the header
    rather than in the body. They are found through the document's
    relationships, so a part nothing refers to is not searched.
    """
    wanted = str(name or "").strip().upper()
    if not wanted:
        return []
    if root is not None:
        codes = word_element_field_code_list(root, doc)
    else:
        codes = list(word_element_field_code_list(doc.xml("word/document.xml"), doc))
        for kind in ("header", "footer", "footnotes", "endnotes"):
            for path in doc.related_part_paths("word/document.xml", kind):
                codes.extend(word_element_field_code_list(doc.xml(path), doc))
    return [code for code in codes if word_field_name(code) == wanted]


def word_level_range(value: object) -> tuple[int, int] | None:
    """One ``"1-3"`` level range as its two ends, or None when it is not one."""
    text = str(value or "").strip()
    match = re.fullmatch(r"(\d{1,2})\s*-\s*(\d{1,2})", text)
    if match is None:
        return None
    first, last = int(match.group(1)), int(match.group(2))
    return (first, last) if 1 <= first <= last <= 9 else None
