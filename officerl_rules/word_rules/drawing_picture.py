#!/usr/bin/env python3
"""Structural Word drawing, picture, SmartArt, and embedded-object rules.

Property rules select drawings with the core selector (:func:`scoped_drawings`)
and assert one property of them; a property rule passes when one selected
drawing satisfies its assertion, or ``minimum_count`` of them for the three
rules whose tasks speak about every picture (alignment, keep-with-next,
locks). A negated assertion -- one an untouched or deleted drawing also
satisfies, such as no crop or no reflection -- has to hold of every
selected drawing instead (:func:`negation_verdict`). The two existence rules, ``word_drawing_count`` and
``word_picture_source``, use :func:`located_drawings`, which also searches
headers, sections, pages, and captions.
Names and media are matched only against a drawing's own XML and
relationships, so a global media name never makes an unrelated drawing pass,
and a name is matched whole (:func:`answers_to_name`). A name one object in a
drawing's group or canvas carries selects that object alone
(:func:`selected_objects`): the rules that read shapes, text, size or media
judge it without its siblings.
"""
from __future__ import annotations

import copy
import re
import xml.etree.ElementTree as ET
from collections.abc import Callable, Mapping, Sequence
from typing import NamedTuple, TypeVar

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    compare_number,
    child_elements,
    descendants,
    DRAWINGML_NS,
    dml_percentage_value,
    THOUSANDTHS_PER_PERCENT,
    dml_positive_coordinate_value,
    EMU_PER_CENTIMETER,
    EMU_PER_POINT,
    first_child,
    first_descendant,
    image_digest,
    local_name,
    ns_attr,
    numbers_close,
    OFFICE_NS,
    OpenXmlPackage,
    qname,
    REL_NS,
    relationship_uri,
    text_of_xml,
    unqualified_attr,
    VML_NS,
    WORDPROCESSING_DRAWING_NS,
    WORDPROCESSINGML_NS,
    xsd_boolean_value,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    WHOLE_PERCENT_TOLERANCE,
    seed_file_bytes,
    stated_choice,
    CENTIMETER_TOLERANCE,
    compare_color,
    compare_text,
    drawing_color_rgb,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    norm_key,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    SeenObject,
    object_resembles,
    objects_outgrow_seed,
    seed_in_scope,
)
from .document_misc import written_by_libreoffice
from .header_footer import vml_color_rgb
from .word_dom import (
    WORD_VML_NAMED_SHAPES,
    word_effective_parent,
    word_paragraph_named,
    word_body_paragraphs,
    word_css_length_cm,
    word_drawing_geometries,
    word_drawing_kinds,
    word_drawing_media_paths,
    word_drawing_part_path,
    word_drawing_picture_elements,
    word_drawing_name_values,
    word_effective_elements,
    word_element_display_text,
    word_find_source_file,
    word_paragraph_by_text,
    word_paragraph_justification,
    word_paragraph_keep_next,
    word_paragraph_pages,
    word_paragraph_runs,
    word_paragraph_style,
    word_paragraph_text,
    word_prst_geom_alias,
    word_run_drawn_test,
    word_section_part_paths,
    word_sections,
    word_document_theme,
    word_field_instructions_named,
    word_shown_children,
    word_shown_text_pieces,
    word_style_matching_in,
)

T = TypeVar("T")

POSITION_ALIGNMENTS = ("left", "center", "right")
POSITION_REFERENCES = (
    "margin",
    "page",
    "column",
    "character",
    "leftMargin",
    "rightMargin",
    "insideMargin",
    "outsideMargin",
    "paragraph",
    "line",
    "topMargin",
    "bottomMargin",
)
SIZE_REFERENCES = (
    "margin",
    "page",
    "leftMargin",
    "rightMargin",
    "insideMargin",
    "outsideMargin",
    "topMargin",
    "bottomMargin",
)
LOCK_ATTRIBUTES = (
    "noGrp",
    "noSelect",
    "noRot",
    "noChangeAspect",
    "noMove",
    "noResize",
    "noEditPoints",
    "noAdjustHandles",
    "noChangeArrowheads",
    "noChangeShapeType",
    "noCrop",
    "noTextEdit",
)
ARTISTIC_EFFECTS = (
    "blur",
    "cement",
    "chalkSketch",
    "crisscrossEtching",
    "cutout",
    "filmGrain",
    "glass",
    "grayscale",
    "glowDiffused",
    "glowEdges",
    "lightScreen",
    "lineDrawing",
    "marker",
    "mosaicBubbles",
    "paintStrokes",
    "paintBrush",
    "pastelsSmooth",
    "pencilGrayscale",
    "pencilSketch",
    "photocopy",
    "plasticWrap",
    "texturizer",
    "watercolorSponge",
    "brightnessContrast",
    "colorTemperature",
    "saturation",
    "sharpenSoften",
)
TEXT_WARP_PRESETS = (
    "textNoShape",
    "textPlain",
    "textStop",
    "textTriangle",
    "textTriangleInverted",
    "textChevron",
    "textChevronInverted",
    "textRingInside",
    "textRingOutside",
    "textArchUp",
    "textArchDown",
    "textCircle",
    "textButton",
    "textArchUpPour",
    "textArchDownPour",
    "textCirclePour",
    "textButtonPour",
    "textCurveUp",
    "textCurveDown",
    "textCanUp",
    "textCanDown",
    "textWave1",
    "textWave2",
    "textDoubleWave1",
    "textWave4",
    "textInflate",
    "textDeflate",
    "textInflateBottom",
    "textDeflateBottom",
    "textInflateTop",
    "textDeflateTop",
    "textDeflateInflate",
    "textDeflateInflateDeflate",
    "textFadeRight",
    "textFadeLeft",
    "textFadeUp",
    "textFadeDown",
    "textSlantUp",
    "textSlantDown",
    "textCascadeUp",
    "textCascadeDown",
)


# ---------------------------------------------------------------------------
# Drawing selectors
# ---------------------------------------------------------------------------


def resolve_index(index: int, count: int) -> int | None:
    """A one-based index, counting from the end when negative; None if out of range."""
    if index < 0:
        index += count + 1
    return index if 1 <= index <= count else None


def paragraph_roots(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The first body paragraph containing ``text``, or the whole body without it."""
    if "text" in params:
        paragraph = word_paragraph_by_text(doc, params["text"], 1)
        return [paragraph] if paragraph is not None else []
    body = first_child(doc.word_document(), "body")
    return [body] if body is not None else []


def drawing_own_text(doc: OpenXmlPackage, drawing: ET.Element) -> str:
    """The text a drawing shows itself -- its text box's or shape's -- without
    the text of the drawings nested in it, which is theirs."""
    nested = {
        id(element)
        for inner in drawings_under([drawing])
        for element, _text in word_shown_text_pieces(inner, doc)
    }
    return "".join(
        text for element, text in word_shown_text_pieces(drawing, doc) if id(element) not in nested
    )


def text_drawings(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The body drawings ``text`` names, in document order; every body drawing without it.

    ``text`` names the drawings of the first body paragraph containing it
    (:func:`paragraph_roots`), such as a picture anchored in the paragraph
    it illustrates, and a drawing whose own text contains it
    (:func:`drawing_own_text`), such as a callout named by the label it
    shows. A text box's text is in paragraphs of its own, which never hold
    the text box, so the paragraph alone could not name it. Text is
    compared as a key, whitespace dropped and case folded.
    """
    body = first_child(doc.word_document(), "body")
    drawings = drawings_under([body]) if body is not None else []
    if "text" not in params:
        return drawings
    wanted = norm_key(params["text"])
    anchored = {id(drawing) for drawing in drawings_under(paragraph_roots(doc, params))}
    return [
        drawing
        for drawing in drawings
        if id(drawing) in anchored or (wanted and wanted in norm_key(drawing_own_text(doc, drawing)))
    ]


def section_roots(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """Top-level blocks of the body section ``section_index``."""
    sections = word_sections(doc)
    index = resolve_index(int(params["section_index"]), len(sections))
    return list(sections[index - 1]["blocks"]) if index else []


def header_parts(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[tuple[str, ET.Element]]:
    """Effective header parts of ``header_reference_type``, each with its path.

    With ``section_index`` only that section's header is searched; otherwise
    the effective header of every section is.
    """
    section_index = 0
    if "section_index" in params:
        resolved = resolve_index(int(params["section_index"]), len(word_sections(doc)))
        if resolved is None:
            return []
        section_index = resolved
    paths = word_section_part_paths(
        doc,
        section_index,
        "header",
        str(params["header_reference_type"]),
    )
    return [(path, root) for path in paths if (root := doc.xml(path)) is not None]


def header_roots(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The roots of the effective header parts of ``header_reference_type`` (:func:`header_parts`)."""
    return [root for _path, root in header_parts(doc, params)]


def page_roots(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
) -> list[ET.Element]:
    """Paragraphs of the inferred page ``page_index``."""
    pages = word_paragraph_pages(doc)
    index = int(params["page_index"])
    return list(pages[index - 1]) if 1 <= index <= len(pages) else []


def drawings_under(roots: list[ET.Element]) -> list[ET.Element]:
    """Drawing and pict elements under the roots, from active compatibility choices only.

    Only run content is drawn: ``w:p`` does not allow a ``w:drawing`` or
    ``w:pict`` as a child, so one placed outside a run is not shown, and
    LibreOffice shows the paragraph's fallback text instead.

    Roots may nest -- a page lists a text box's paragraphs as well as the
    paragraph holding the text box -- so each drawing is taken once.
    """
    drawings: list[ET.Element] = []
    seen: set[int] = set()
    for root in roots:
        parents = {child: parent for parent in root.iter() for child in parent}
        for drawing in word_effective_elements(root, {"drawing", "pict"}):
            run = word_effective_parent(drawing, parents)
            if (
                drawing.tag in {qname(WORDPROCESSINGML_NS, "drawing"), qname(WORDPROCESSINGML_NS, "pict")}
                and run is not None
                and run.tag == qname(WORDPROCESSINGML_NS, "r")
                and id(drawing) not in seen
            ):
                seen.add(id(drawing))
                drawings.append(drawing)
    return drawings


def filter_drawings(
    doc: OpenXmlPackage,
    drawings: list[ET.Element],
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """Keep the drawings matching ``drawing_type``, ``geometry`` and ``picture_name``.

    A drawing matches ``picture_name`` when it, or an object in its group or
    canvas, answers to the name (:func:`named_objects`); ``include_alt_text``
    false leaves the alternative texts out of the names.
    """
    if "drawing_type" in params:
        kind = str(params["drawing_type"])
        drawings = [drawing for drawing in drawings if kind in word_drawing_kinds(drawing)]
    if "geometry" in params:
        wanted = norm_key(params["geometry"])
        drawings = [
            drawing for drawing in drawings if wanted in word_drawing_geometries(drawing)
        ]
    if "picture_name" in params:
        drawings = [
            drawing
            for drawing in drawings
            if named_objects(doc, drawing, params["picture_name"], include_alt_text=include_alt_text)
        ]
    return drawings


def select_index(
    drawings: list[ET.Element],
    params: Mapping[str, object],
) -> list[ET.Element]:
    """The ``drawing_index``-th drawing, or every drawing when no index is given."""
    if "drawing_index" not in params:
        return drawings
    index = int(params["drawing_index"])
    return drawings[index - 1:index] if 1 <= index <= len(drawings) else []


def scoped_candidates(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """The drawings the core selector picks from before ``drawing_index``.

    ``text`` limits the search to the drawings it names
    (:func:`text_drawings`); ``drawing_type``, ``geometry`` and
    ``picture_name`` filter the drawings (:func:`filter_drawings`).
    """
    return filter_drawings(doc, text_drawings(doc, params), params, include_alt_text=include_alt_text)


def scoped_drawings(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """Drawings selected by the core selector every property rule shares.

    They are :func:`scoped_candidates`', of which ``drawing_index``
    finally picks one, in document order. Where they stand for more objects
    than in the seed (:func:`drawing_selection_outgrows_seed`), none is
    selected.
    """
    if drawing_selection_outgrows_seed(doc, params, scoped_candidates, body_region, include_alt_text=include_alt_text):
        return []
    return select_index(scoped_candidates(doc, params, include_alt_text=include_alt_text), params)


WORD_BODY_PART = "word/document.xml"
"""The part holding the document body."""


def body_region(doc: OpenXmlPackage, params: Mapping[str, object]) -> list[tuple[str, ET.Element]]:
    """Every body drawing (:func:`drawings_under`), with the part it sits in."""
    body = first_child(doc.word_document(), "body")
    return [(WORD_BODY_PART, drawing) for drawing in drawings_under([body])] if body is not None else []


def located_region(doc: OpenXmlPackage, params: Mapping[str, object]) -> list[tuple[str, ET.Element]]:
    """Every drawing of the part :func:`located_drawings` searches, with that part: the
    effective headers ``header_reference_type`` names, else the body."""
    if "header_reference_type" in params:
        return [(path, drawing) for path, root in header_parts(doc, params) for drawing in drawings_under([root])]
    return body_region(doc, params)


def seen_kind(element: ET.Element) -> str:
    """What one drawing, or object in its group, is for telling it kept: a chart, a picture, else a shape.

    The kinds are coarse because an edit keeps them: a shape given text, or
    a text box given a fill, is the shape it was. A picture inside a text
    box's content is that picture's (:func:`text_box_cleared`).
    """
    names = {local_name(item.tag) for item in text_box_cleared(element).iter()}
    if "chart" in names:
        return "chart"
    return "picture" if names & {"pic", "imagedata"} else "shape"


def drawing_media_digest(doc: OpenXmlPackage, part: str, element: ET.Element) -> str | None:
    """A digest of the images one drawing, or object in its group, draws itself; None when it draws none.

    Each image a blip or VML image data in the markup Word shows draws
    through ``part``'s relationships is read by what it draws
    (:func:`~..ooxml.image_digest`), or, linked from outside the package, by
    its address, so a copy of a picture is known whatever its media part is
    called, and a picture whose file was saved again -- bytes appended, a
    PNG compressed otherwise -- is the picture it was. A blip kept in an
    extension list (``a:extLst``) is drawn by nothing. A picture inside a
    text box's content is that picture's (:func:`text_box_cleared`).
    """
    relationships = doc.rels(part)
    own = text_box_cleared(element)
    parents = {child: parent for parent in own.iter() for child in parent}
    images: set[str] = set()
    for image in word_effective_elements(own, {"blip", "imagedata"}):
        if in_extension_list(image, parents):
            continue
        rel_id = ns_attr(image, REL_NS, "embed", "") or ns_attr(image, REL_NS, "link", "") or ns_attr(image, REL_NS, "id", "")
        relation = relationships.get(rel_id) if rel_id else None
        if not relation:
            continue
        path = str(relation.get("path") or "")
        if path and doc.has(path) and relation.get("mode", "").lower() != "external":
            images.add(image_digest(doc.read_bytes(path)))
        else:
            images.add("link:" + str(relation.get("target") or ""))
    return "+".join(sorted(images)) if images else None


def in_extension_list(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether an element sits in an extension list (``extLst``), which Word draws nothing of unless it knows the extension."""
    ancestor = parents.get(element)
    while ancestor is not None and local_name(ancestor.tag) != "extLst":
        ancestor = parents.get(ancestor)
    return ancestor is not None


RunDrawnTest = Callable[[ET.Element, ET.Element | None], bool]
"""A test of whether a run, in its paragraph, draws letters a reader sees (:func:`word_run_drawn_test`)."""


def drawing_drawn_text(doc: OpenXmlPackage, element: ET.Element, drawn: RunDrawnTest | None = None) -> str:
    """The words one drawing, or object in its group, draws: its own text box's text a reader sees.

    A drawing draws words in its text box's content (``w:txbxContent``), or
    in a shape's text body (``wps:txBody``, which LibreOffice draws, or
    ``a:txBody``); a text kept anywhere
    else in its markup -- an extension list, a name, an alternative text --
    is drawn by nothing. Of a text box's content a run nobody sees, hidden
    or 1 pt or white on the white page (:func:`word_run_drawn_test`), is
    left out, and so is the text of a drawing nested in the text box, which
    is that drawing's. ``drawn`` is ``doc``'s run test, built when not given.
    """
    parents = {child: parent for parent in element.iter() for child in parent}
    nested = {
        id(piece)
        for inner in drawings_under([element])
        for piece, _text in word_shown_text_pieces(inner, doc)
    }
    if drawn is None:
        drawn = word_run_drawn_test(doc)
    words: list[str] = []
    for piece, text in word_shown_text_pieces(element, doc):
        if id(piece) in nested:
            continue
        run = paragraph = None
        boxed = extension = False
        ancestor = parents.get(piece)
        while ancestor is not None:
            if ancestor.tag == qname(WORDPROCESSINGML_NS, "r") and run is None:
                run = ancestor
            elif ancestor.tag == qname(WORDPROCESSINGML_NS, "p") and paragraph is None:
                paragraph = ancestor
            elif ancestor.tag == qname(WORDPROCESSINGML_NS, "txbxContent") or local_name(ancestor.tag) == "txBody":
                boxed = True
            elif local_name(ancestor.tag) == "extLst":
                extension = True
            ancestor = parents.get(ancestor)
        if boxed and not extension and (run is None or drawn(run, paragraph)):
            words.append(text)
    return "".join(words)


def seen_object(
    doc: OpenXmlPackage,
    part: str,
    element: ET.Element,
    level: int,
    drawing: ET.Element | None = None,
    *,
    placed: bool = False,
    drawn: RunDrawnTest | None = None,
) -> SeenObject:
    """What one drawing in ``part``, or one object in the group or canvas of ``drawing``, shows.

    It is what tells a seed object kept (:func:`~..rules_common.objects_outgrow_seed`):
    its kind (:func:`seen_kind`), the images it draws
    (:func:`drawing_media_digest`) and the words it draws itself
    (:func:`drawing_drawn_text`; an object in a group, its own). A drawing
    in the flow of text has no fixed place on the page, so the rectangle
    compared is the one it is drawn at, put at the origin; and since
    pictures and text boxes of one size are common, it is given only to an
    object showing neither an image nor text, unless ``placed`` asks for it:
    a picture added at the size of another would otherwise be taken for it.
    ``drawn`` is ``doc``'s run test (:func:`drawing_drawn_text`).
    """
    member = drawing is not None and element is not drawing
    text = drawing_drawn_text(doc, element, drawn)
    if member:
        width, height = member_size_cm(WordDrawingObject(drawing, element))
    else:
        width, height = drawing_size_cm(element)
    media = drawing_media_digest(doc, part, element)
    place = None
    if (placed or not (media or norm_key(text))) and width is not None and height is not None:
        place = (0, 0, round(width * EMU_PER_CENTIMETER), round(height * EMU_PER_CENTIMETER))
    return SeenObject(level, seen_kind(element), place, text, media)


def drawing_selection_outgrows_seed(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    candidates: Callable[..., list[ET.Element]],
    region: Callable[[OpenXmlPackage, Mapping[str, object]], list[tuple[str, ET.Element]]],
    *,
    include_alt_text: bool = True,
) -> bool:
    """Whether the drawings a rule picks from stand for more objects than they did in its seed.

    ``candidates`` gives the drawings the selector picks from before
    ``drawing_index``, and ``region`` every drawing of the part it looks in.
    A property rule passes when one selected drawing shows the property, so
    a drawing the submission adds where the selector looks -- a copy of the
    picture under its name, a 1 EMU rectangle in the paragraph ``text``
    names, a transparent picture beside a caption -- answers for the drawing
    the task is about, and giving it the asked property earns the reward
    while the document shows that drawing unchanged. Renaming the original,
    which nobody sees, would leave the copy the only drawing answering.
    So where the seed had drawings answering and the submission holds more
    objects answering, or standing for a seed object that answered (its
    image, its text, or, showing neither, its size: :func:`seen_object`),
    which one the task means is not settled
    (:func:`~..rules_common.objects_outgrow_seed`). Where ``picture_name``
    names an object in a group or canvas, that object answers, and the
    other objects of each drawing are looked at too.

    With ``drawing_index`` the drawings up to the index answer: one the
    submission adds before the seed's drawing there, or a copy of a seed
    drawing among them, pushes the seed's drawing past the index while it
    still stands for one, which only a drawing deleted before it could
    undo. An index the seed has no drawing at names a drawing the task
    adds, and nothing is compared.
    """
    seed = seed_in_scope(doc)
    if seed is None:
        return False
    index = int(params["drawing_index"]) if "drawing_index" in params else None
    if index is not None and not 1 <= index <= len(candidates(seed, params, include_alt_text=include_alt_text)):
        return False

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        chosen = candidates(package, params, include_alt_text=include_alt_text)
        picked = {id(drawing) for drawing in (chosen[:index] if index is not None else chosen)}
        drawn = word_run_drawn_test(package)
        seen: list[SeenObject] = []
        for part, drawing in region(package, params):
            if "picture_name" not in params:
                seen.append(seen_object(package, part, drawing, int(id(drawing) in picked), drawn=drawn))
                continue
            named = (
                {id(element) for element in named_objects(package, drawing, params["picture_name"], include_alt_text=include_alt_text)}
                if id(drawing) in picked
                else set()
            )
            seen.extend(
                seen_object(package, part, element, int(id(element) in named), drawing, drawn=drawn)
                for element in [drawing, *drawing_members(drawing)]
            )
        return seen

    return objects_outgrow_seed(doc, objects, closest=False)


def located_candidates(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """The drawings :func:`located_drawings` picks from before ``drawing_index``.

    ``header_reference_type`` searches effective headers, ``section_index``
    one body section, and ``page_index`` one inferred page instead of the
    drawings ``text`` names or the whole body; ``caption_text`` keeps the
    drawings a body paragraph holding the text labels as their caption
    (:func:`captioned_drawings`). The core filters apply as in
    :func:`scoped_candidates`.
    """
    if "header_reference_type" in params:
        drawings = drawings_under(header_roots(doc, params))
    elif "section_index" in params:
        drawings = drawings_under(section_roots(doc, params))
    elif "page_index" in params:
        drawings = drawings_under(page_roots(doc, params))
    else:
        drawings = text_drawings(doc, params)
    drawings = filter_drawings(doc, drawings, params, include_alt_text=include_alt_text)
    if "caption_text" in params:
        drawings = captioned_drawings(doc, drawings, params["caption_text"])
    return drawings


def located_drawings(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """Drawings selected by the existence rules, which also search headers, sections, pages, and captions.

    They are :func:`located_candidates`', of which ``drawing_index`` picks
    one as in :func:`scoped_drawings`. Nothing is compared with the seed
    here: counting the drawings is what ``word_drawing_count`` asserts, so
    a drawing added in scope is one more; ``word_picture_source`` guards its
    selection itself.
    """
    return select_index(located_candidates(doc, params, include_alt_text=include_alt_text), params)


class WordDrawingObject(NamedTuple):
    """One object a property rule judges: a selected drawing, or an object in
    its group or canvas that ``picture_name`` names (:func:`named_objects`)."""

    drawing: ET.Element
    element: ET.Element

    @property
    def member(self) -> bool:
        """Whether the object is one inside the drawing's group or canvas, not the drawing."""
        return self.element is not self.drawing


def selected_objects(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    select: Callable[..., list[ET.Element]] = scoped_drawings,
    *,
    include_alt_text: bool = True,
) -> list[WordDrawingObject]:
    """The objects of the drawings ``select`` chooses that a property rule judges.

    Each drawing is judged whole, unless ``picture_name`` names objects in
    its group or canvas rather than the drawing itself: then only those are
    (:func:`named_objects`). A task naming one shape of a group asks about
    that shape, so its fill, outline, arrowheads, text, size and image are
    its own, and a sibling's do not answer for it.
    """
    objects: list[WordDrawingObject] = []
    for drawing in select(doc, params, include_alt_text=include_alt_text):
        named = (
            named_objects(doc, drawing, params["picture_name"], include_alt_text=include_alt_text)
            if "picture_name" in params
            else [drawing]
        )
        objects.extend(WordDrawingObject(drawing, element) for element in named)
    return objects


def placed_drawings(doc: OpenXmlPackage, params: Mapping[str, object]) -> list[ET.Element]:
    """The selected drawings ``picture_name`` names themselves, not through an object in their group.

    An object in a group is placed where the group's anchor puts the group,
    at its own place inside it: the group's alignment or offset is not the
    object's, and it has none of its own, so the position and alignment
    rules judge only drawings named themselves. A group's wrapping and the
    paragraph holding it are its objects' too, so the other placement rules
    judge the group (:func:`scoped_drawings`).
    """
    return [item.drawing for item in selected_objects(doc, params) if not item.member]


def selected_drawings_satisfy(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    predicate: Callable[[ET.Element], bool],
    select: Callable[[OpenXmlPackage, Mapping[str, object]], list[ET.Element]] = scoped_drawings,
    minimum: int = 1,
) -> bool:
    """Whether at least ``minimum`` drawings chosen by ``select`` satisfy ``predicate``."""
    matching = sum(1 for drawing in select(doc, params) if predicate(drawing))
    return matching >= max(1, minimum)


def minimum_count(params: Mapping[str, object]) -> int:
    """The ``minimum_count`` a rule was given, defaulting to one drawing."""
    return int(params.get("minimum_count", 1))


def holding_paragraph_indexes(paragraphs: list[ET.Element], drawing: ET.Element) -> list[int]:
    """Indexes into ``paragraphs`` (:func:`~.word_dom.word_body_paragraphs`) of
    the paragraphs holding the drawing, outermost first.

    A drawing inside a text box is held by the text box's paragraph and by
    each paragraph holding that text box; the body lists a text box's
    paragraphs right after the paragraph holding it, so the last index is
    the paragraph the drawing sits in.
    """
    return [
        index
        for index, paragraph in enumerate(paragraphs)
        if any(item is drawing for item in paragraph.iter())
    ]


def paragraph_stories(doc: OpenXmlPackage, paragraphs: list[ET.Element]) -> list[list[ET.Element]]:
    """``paragraphs`` (:func:`~.word_dom.word_body_paragraphs`) grouped by story, each in order.

    A story is the body or the content of one text box: the paragraph after
    one holding a text box is the next one of the body, not the text box's
    first.
    """
    parents = {child: parent for parent in doc.word_document().iter() for child in parent}
    stories: dict[int, list[ET.Element]] = {}
    for paragraph in paragraphs:
        holder = parents.get(paragraph)
        while holder is not None and local_name(holder.tag) != "txbxContent":
            holder = parents.get(holder)
        stories.setdefault(id(holder), []).append(paragraph)
    return list(stories.values())


def drawing_paragraph(doc: OpenXmlPackage, drawing: ET.Element) -> ET.Element | None:
    """The paragraph of the owning part the drawing sits in.

    It is the innermost one: a drawing inside a text box is laid out by the
    text box's paragraph, not by the paragraph holding the text box.
    """
    root = doc.xml(word_drawing_part_path(doc, drawing))
    if root is None:
        return None
    parents = {child: parent for parent in root.iter() for child in parent}
    paragraph = parents.get(drawing)
    while paragraph is not None and paragraph.tag != qname(WORDPROCESSINGML_NS, "p"):
        paragraph = parents.get(paragraph)
    return paragraph


PICTURE_CAPTION_WINDOW = 2
"""How many paragraphs of a caption's story before or after it its picture may sit."""


def captioned_picture(
    doc: OpenXmlPackage,
    paragraphs: list[ET.Element],
    index: int,
    shows: Callable[[ET.Element], bool] | None = None,
) -> ET.Element | None:
    """The picture paragraph the caption at ``paragraphs[index]`` labels, or None.

    It is the caption's own paragraph when that shows a picture. Otherwise
    it is the picture paragraph within :data:`PICTURE_CAPTION_WINDOW`
    paragraphs of it, with no other caption (:func:`paragraph_is_caption`)
    between; a picture paragraph set in the Caption style is a picture, not
    a caption standing between. With a picture on both sides, the side is
    the one the document puts its pictures: each caption with a picture on
    just one side within the window votes for that side, and so does each
    paragraph that looks like this caption (:func:`caption_alike`) -- a
    document numbering its figures in plain bold lines above them has no
    caption Word would call one -- and the majority wins. Where the votes
    do not decide, the nearer picture is the one, and where both are as
    near, which figure the caption labels is not settled and none is.
    ``shows`` tells a picture paragraph, by default one showing a picture of
    its own (:func:`paragraph_shows_picture`).
    """
    shows = shows or paragraph_shows_picture
    if shows(paragraphs[index]):
        return paragraphs[index]
    captions = {
        i
        for i, paragraph in enumerate(paragraphs)
        if paragraph_is_caption(doc, paragraph) and not shows(paragraph)
    } | {index}
    pattern = caption_pattern(word_paragraph_text(paragraphs[index], doc))
    voters = captions | {
        i
        for i, paragraph in enumerate(paragraphs)
        if pattern is not None and caption_alike(word_paragraph_text(paragraph, doc), pattern) and not shows(paragraph)
    }

    def nearest(at: int, step: int) -> tuple[int, ET.Element] | None:
        for distance in range(1, PICTURE_CAPTION_WINDOW + 1):
            position = at + step * distance
            if not 0 <= position < len(paragraphs) or position in captions:
                return None
            if shows(paragraphs[position]):
                return distance, paragraphs[position]
        return None

    above = below = 0
    for at in voters:
        before, after = nearest(at, -1) is not None, nearest(at, 1) is not None
        above += after and not before
        below += before and not after
    before, after = nearest(index, -1), nearest(index, 1)
    if before is None or after is None:
        found = before or after
        return found[1] if found is not None else None
    if above != below:
        return after[1] if above > below else before[1]
    if before[0] != after[0]:
        return min(before, after, key=lambda found: found[0])[1]
    return None


CAPTION_PATTERN = re.compile(r"\s*([^\W\d_][^\d]{0,24}?)\s*\d+(\D?)")
"""How a numbered caption begins: a label of a few words, its number, and what follows the number."""


def caption_pattern(text: str) -> tuple[str, str] | None:
    """The label and the character after the number a numbered caption begins with, or None.

    "Figure 2. Sampling detail" gives ``("figure", ".")`` and "图 3 销量"
    ``("图", "")``; the label is compared as a key and a space after the
    number reads as none.
    """
    match = CAPTION_PATTERN.match(text)
    if match is None:
        return None
    return norm_key(match.group(1)), norm_key(match.group(2))


def caption_alike(text: str, pattern: tuple[str, str]) -> bool:
    """Whether a paragraph's text begins as a caption of ``pattern`` (:func:`caption_pattern`) does:
    the same label, numbered, followed by the same mark -- "Figure 1." beside "Figure 2.",
    not the sentence "Figure 1 shows the site"."""
    return caption_pattern(text) == pattern


def paragraph_is_caption(doc: OpenXmlPackage, paragraph: ET.Element) -> bool:
    """Whether a paragraph is a caption: in the Caption style or numbered by a SEQ field.

    The Caption style is the paragraph style ``Caption`` names by its id,
    name or alias (:func:`~.word_dom.word_style_matching_in`).
    """
    caption = word_style_matching_in(doc, "paragraph", "Caption")
    return (caption is not None and word_paragraph_style(doc, paragraph) is caption) or bool(
        word_field_instructions_named(doc, "SEQ", paragraph)
    )


def paragraph_shows_picture(paragraph: ET.Element) -> bool:
    """Whether one of a paragraph's own runs holds a picture (:func:`word_drawing_kinds`).

    A text box, a shape or a chart is no picture, and a picture inside a
    text box anchored here sits in the text box's own paragraph.
    """
    return any(
        local_name(item.tag) in {"drawing", "pict"} and "picture" in word_drawing_kinds(item)
        for run in word_paragraph_runs(paragraph)
        for item in word_shown_children(run)
    )


def paragraph_drawings(paragraph: ET.Element) -> list[ET.Element]:
    """The drawings a paragraph's own runs hold, a text box anchored there among them."""
    return [
        item
        for run in word_paragraph_runs(paragraph)
        for item in word_shown_children(run)
        if local_name(item.tag) in {"drawing", "pict"}
    ]


def captioned_drawings(doc: OpenXmlPackage, drawings: list[ET.Element], caption: object) -> list[ET.Element]:
    """The drawings among ``drawings`` that a paragraph holding ``caption`` labels.

    A caption holding a drawing other than a text box in its own runs labels
    that drawing: LibreOffice inserts a caption into one frame paragraph
    with the picture. Otherwise it labels the figure its story puts beside
    it, read as :func:`captioned_picture` reads it: the nearest paragraph
    holding a drawing (:func:`paragraph_drawings`) on the side the document
    puts its pictures, with no other caption between, so in a
    picture, its caption, a second picture and its caption, the first
    caption labels only the first picture. Stories are read apart
    (:func:`paragraph_stories`): a picture in a text box is captioned inside
    the text box, or in the body beside the paragraph holding the text box,
    and a drawing is labelled when a paragraph holding it is the figure
    (:func:`holding_paragraph_indexes`). The paragraph holding a text box is
    no caption of what the text box shows.
    """
    wanted = norm_key(caption)
    if not wanted:
        return []
    paragraphs = word_body_paragraphs(doc)
    own: list[ET.Element] = []
    figures: list[ET.Element] = []
    for story in paragraph_stories(doc, paragraphs):
        for index, paragraph in enumerate(story):
            if wanted not in norm_key(word_paragraph_text(paragraph, doc)):
                continue
            held = [item for item in paragraph_drawings(paragraph) if "textbox" not in word_drawing_kinds(item)]
            if held:
                own.extend(held)
                continue
            figure = captioned_picture(
                doc,
                story,
                index,
                lambda other, caption=paragraph: other is not caption and bool(paragraph_drawings(other)),
            )
            if figure is not None:
                figures.append(figure)
    return [
        drawing
        for drawing in drawings
        if any(drawing is item for item in own)
        or any(paragraphs[index] is figure for index in holding_paragraph_indexes(paragraphs, drawing) for figure in figures)
    ]


def figure_outgrows_seed(doc: OpenXmlPackage, figure: Callable[[OpenXmlPackage], ET.Element | None]) -> bool:
    """Whether the pictures of the paragraph a caption labels stand for more objects than in the seed.

    ``figure`` gives, for one package, the picture paragraph the rule's
    caption labels (:func:`captioned_picture`). A transparent picture the
    submission puts in the caption's paragraph, or in a paragraph of its
    own between the figure and the caption, becomes the figure, and giving
    its paragraph the asked style earns the reward while the picture the
    document shows is unchanged. So the pictures that paragraph shows
    answer, the body's other drawings are looked at too, and where more of
    them answer or stand for a seed picture that answered than in the seed
    (:func:`drawing_selection_outgrows_seed` reads them the same way), which
    figure is meant is not settled.
    """

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        paragraph = figure(package)
        shown = (
            {id(item) for item in paragraph_drawings(paragraph) if "picture" in word_drawing_kinds(item)}
            if paragraph is not None
            else set()
        )
        drawn = word_run_drawn_test(package)
        return [
            seen_object(package, part, drawing, int(id(drawing) in shown), drawn=drawn)
            for part, drawing in body_region(package, {})
        ]

    return objects_outgrow_seed(doc, objects, closest=False)


# ---------------------------------------------------------------------------
# Drawing properties
# ---------------------------------------------------------------------------


def vml_style(drawing: ET.Element) -> str:
    """Inline CSS of the first VML shape in a drawing, or an empty string."""
    for element in drawing.iter():
        if element.tag.startswith(f"{{{VML_NS}}}"):
            style = unqualified_attr(element, "style", "")
            if style:
                return style
    return ""


def css_value(style: str, name: str) -> str:
    """One lowercase CSS property value from an inline style, or an empty string."""
    match = re.search(
        rf"(?:^|;)\s*{re.escape(name)}\s*:\s*([^;]+)",
        style,
        flags=re.IGNORECASE,
    )
    return match.group(1).strip().lower() if match else ""


def css_points(value: object) -> float | None:
    """A VML length such as ``1.5pt`` or ``0.1cm`` in points."""
    match = re.fullmatch(
        r"\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+))\s*(pt|cm|in|mm)?\s*",
        str(value or ""),
    )
    if not match:
        return None
    number = float(match.group(1))
    unit = match.group(2) or "pt"
    return number * {"pt": 1.0, "cm": 72.0 / 2.54, "in": 72.0, "mm": 72.0 / 25.4}[unit]


def drawing_is_floating(drawing: ET.Element) -> bool:
    """Whether the drawing floats (``wp:anchor`` or an absolutely positioned VML shape)."""
    if first_descendant(drawing, "anchor") is not None:
        return True
    if first_descendant(drawing, "inline") is not None:
        return False
    return css_value(vml_style(drawing), "position") == "absolute"


def drawing_size_cm(drawing: ET.Element) -> tuple[float | None, float | None]:
    """Displayed width and height in centimeters from ``wp:extent`` or the VML CSS size."""
    extent = first_descendant(drawing, "extent")
    if extent is not None:
        width = dml_positive_coordinate_value(unqualified_attr(extent, "cx", ""))
        height = dml_positive_coordinate_value(unqualified_attr(extent, "cy", ""))
        return (
            width / EMU_PER_CENTIMETER if width is not None else None,
            height / EMU_PER_CENTIMETER if height is not None else None,
        )
    style = vml_style(drawing)
    return css_size_cm(style, "width"), css_size_cm(style, "height")


def css_size_cm(style: str, name: str) -> float | None:
    """A VML style width or height in centimeters; a negative one is no size."""
    value = word_css_length_cm(style, name)
    return value if value is not None and value >= 0 else None


def object_size_cm(item: WordDrawingObject) -> tuple[float | None, float | None]:
    """The width and height one object is drawn at, in centimeters.

    A drawing's is :func:`drawing_size_cm`'s; an object in its group or
    canvas is drawn at a size of its own (:func:`member_size_cm`), not the
    group's.
    """
    return member_size_cm(item) if item.member else drawing_size_cm(item.drawing)


def dml_transform(element: ET.Element) -> ET.Element | None:
    """The ``a:xfrm`` one DrawingML object places itself with: in its
    ``spPr`` or ``grpSpPr``, or, for a graphic frame, its own child."""
    for child in element:
        name = local_name(child.tag)
        if name in {"spPr", "grpSpPr"}:
            return first_child(child, "xfrm", ns=DRAWINGML_NS)
        if name == "xfrm":
            return child
    return None


def member_size_cm(item: WordDrawingObject) -> tuple[float | None, float | None]:
    """The width and height an object in a group or canvas is drawn at, in centimeters.

    A DrawingML object states its extent (``a:xfrm/a:ext``) in the child
    coordinates of the group holding it, and each group it sits in maps its
    child extent (``a:chExt``) onto its own (``a:ext``); a group stating no
    transform keeps its children's coordinates, and a canvas places its
    objects at the size they state. A VML object's ``width`` and ``height``
    are in its ``v:group``'s ``coordsize`` units (1000 by 1000 when unstated),
    which the group's own width and height span -- a CSS length for the
    outermost group. None for a size that cannot be read.
    """
    parents = {child: parent for parent in item.drawing.iter() for child in parent}
    element = item.element
    if element.tag.startswith(f"{{{VML_NS}}}"):
        style = unqualified_attr(element, "style", "")
        size = [vml_coordinate(css_value(style, name)) for name in ("width", "height")]
        group = word_effective_parent(element, parents)
        while group is not None and group.tag == qname(VML_NS, "group"):
            outer = word_effective_parent(group, parents)
            box_style = unqualified_attr(group, "style", "")
            if outer is not None and outer.tag == qname(VML_NS, "group"):
                box = [vml_coordinate(css_value(box_style, name)) for name in ("width", "height")]
            else:
                box = [css_size_cm(box_style, name) for name in ("width", "height")]
            coordinates = (unqualified_attr(group, "coordsize", "") or "1000,1000").split(",")
            span = [vml_coordinate(value) for value in (coordinates + ["1000"])[:2]]
            size = [
                value * extent / units if value is not None and extent is not None and units else None
                for value, extent, units in zip(size, box, span)
            ]
            group = outer
        return size[0], size[1]
    extent = first_child(dml_transform(element), "ext", ns=DRAWINGML_NS)
    emus: list[float | None] = [
        dml_positive_coordinate_value(unqualified_attr(extent, axis, "")) for axis in ("cx", "cy")
    ]
    group = word_effective_parent(element, parents)
    while group is not None and group is not item.drawing:
        transform = dml_transform(group) if local_name(group.tag) in {"wgp", "grpSp"} else None
        outer = first_child(transform, "ext", ns=DRAWINGML_NS)
        inner = first_child(transform, "chExt", ns=DRAWINGML_NS)
        if outer is not None or inner is not None:
            for index, axis in enumerate(("cx", "cy")):
                own = dml_positive_coordinate_value(unqualified_attr(outer, axis, ""))
                child = dml_positive_coordinate_value(unqualified_attr(inner, axis, ""))
                value = emus[index]
                emus[index] = value * own / child if value is not None and own is not None and child else None
        group = word_effective_parent(group, parents)
    width, height = (value / EMU_PER_CENTIMETER if value is not None else None for value in emus)
    return width, height


def vml_coordinate(value: str) -> float | None:
    """A unitless VML number, such as a size in its group's coordinates; None otherwise."""
    match = re.fullmatch(r"\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+))\s*", value or "")
    return float(match.group(1)) if match else None


_DRAWINGML_WRAPS = {
    "wrapsquare": "square",
    "wraptight": "tight",
    "wrapthrough": "through",
    "wraptopandbottom": "top_and_bottom",
}
_WRAP_TEXT_SIDES = frozenset({"bothSides", "left", "right", "largest"})
"""The sides ``wrapText`` lets text flow around a square, tight or through wrap."""
_VML_WRAPS = {
    "square": "square",
    "tight": "tight",
    "through": "through",
    "topandbottom": "top_and_bottom",
}


def drawing_wrap_style(drawing: ET.Element) -> str:
    """Word's wrapping style of one drawing, or an empty string when it has none.

    A DrawingML anchor names its wrap element; ``wrapNone`` is behind or in
    front of text depending on ``behindDoc``. A square, tight or through wrap
    has to name the sides text flows around (``wrapText``): LibreOffice draws
    one without a valid ``wrapText`` as top and bottom, so its style cannot
    be read. A VML shape is inline unless absolutely positioned, then its
    ``w10:wrap`` type or z-index decides.
    """
    anchor = first_descendant(drawing, "anchor")
    if anchor is not None:
        for child in anchor:
            key = norm_key(local_name(child.tag))
            if key in _DRAWINGML_WRAPS:
                if key != "wraptopandbottom" and unqualified_attr(child, "wrapText", "") not in _WRAP_TEXT_SIDES:
                    return ""
                return _DRAWINGML_WRAPS[key]
            if key == "wrapnone":
                behind = xsd_boolean_value(unqualified_attr(anchor, "behindDoc", "0"))
                return "behind_text" if behind else "in_front_of_text"
        return ""
    if first_descendant(drawing, "inline") is not None:
        return "inline"
    style = vml_style(drawing)
    if not style:
        return ""
    if css_value(style, "position") != "absolute":
        return "inline"
    wrap = first_descendant(drawing, "wrap")
    kind = norm_key(unqualified_attr(wrap, "type", "")) if wrap is not None else "none"
    if kind in _VML_WRAPS:
        return _VML_WRAPS[kind]
    return "behind_text" if css_value(style, "z-index").startswith("-") else "in_front_of_text"


def position_element(drawing: ET.Element, axis: str) -> ET.Element | None:
    return first_descendant(drawing, "positionH" if axis == "horizontal" else "positionV")


def drawing_position_alignment(drawing: ET.Element, axis: str) -> str:
    """Anchor alignment on one axis (``wp:align`` or ``mso-position-*``), normalized."""
    position = position_element(drawing, axis)
    if position is not None:
        return norm_key(text_of_xml(first_child(position, "align")))
    direction = "horizontal" if axis == "horizontal" else "vertical"
    return css_value(vml_style(drawing), f"mso-position-{direction}")


def drawing_position_reference(drawing: ET.Element, axis: str) -> str:
    """What the anchor position on one axis is relative to, normalized."""
    position = position_element(drawing, axis)
    if position is not None:
        return norm_key(unqualified_attr(position, "relativeFrom", ""))
    direction = "horizontal" if axis == "horizontal" else "vertical"
    value = css_value(vml_style(drawing), f"mso-position-{direction}-relative")
    return {
        "text": "column" if axis == "horizontal" else "paragraph",
        "char": "character",
    }.get(value, value)


def drawing_offset_cm(drawing: ET.Element, axis: str) -> float | None:
    """The anchor offset on one axis in centimeters (``posOffset`` or a VML margin)."""
    position = position_element(drawing, axis)
    if position is not None:
        value = xsd_int_value(text_of_xml(first_child(position, "posOffset")))
        return value / EMU_PER_CENTIMETER if value is not None else None
    return word_css_length_cm(
        vml_style(drawing),
        "margin-left" if axis == "horizontal" else "margin-top",
    )


def drawing_horizontal_alignment(doc: OpenXmlPackage, drawing: ET.Element) -> str:
    """Effective horizontal alignment: anchor alignment when floating, else the paragraph's."""
    if drawing_is_floating(drawing):
        return drawing_position_alignment(drawing, "horizontal")
    paragraph = drawing_paragraph(doc, drawing)
    return word_paragraph_justification(doc, paragraph) if paragraph is not None else ""


def drawing_fill_colors(doc: OpenXmlPackage, item: WordDrawingObject) -> list[tuple[str, bool]]:
    """The colours the shapes of one object (:func:`object_shapes`) fill with, ignoring outline colours.

    Each colour is a hex value and whether a luminance step derived it
    (:func:`solid_paint_colors`). A DrawingML shape fills with what its
    ``spPr`` states, else with what its style's ``fillRef`` points at
    (:func:`dml_fill_paint`); a VML shape with its ``v:fill`` colour, else
    its ``fillcolor`` (:func:`vml_color_rgb`). A shape that paints no fill
    (:func:`shape_layer_shown`) -- ``a:noFill``, VML ``filled="f"``, an open
    path -- shows no fill colour, whatever colour it keeps; nor does a fill
    of more than one colour, such as a two-colour gradient.
    """
    drawing = item.drawing
    theme = word_document_theme(doc)
    parents = {child: parent for parent in drawing.iter() for child in parent}
    colors: list[tuple[str, bool]] = []
    for shape in object_shapes(item):
        if not shape_layer_shown(doc, drawing, shape, "fill"):
            continue
        if shape.vml:
            child = first_child(shape.element, "fill", ns=VML_NS)
            fill = unqualified_attr(child, "color", "") or unqualified_attr(shape.element, "fillcolor", "")
            if fill:
                colors.append((vml_color_rgb(fill), False))
            continue
        paint, reference = dml_fill_paint(shape, theme, parents)
        colors.extend(solid_paint_colors(paint, theme, reference))
    return colors


def drawing_lines(doc: OpenXmlPackage, item: WordDrawingObject) -> list[tuple[float | None, list[tuple[str, bool]]]]:
    """``(width in points, colours)`` of each shape outline one object (:func:`object_shapes`) paints.

    A DrawingML outline is the shape's ``spPr/a:ln``, whose unstated fill
    and width are its style's ``lnRef`` theme line's; the colour is read
    as :func:`solid_paint_colors` reads it. A VML outline is a stroke's
    ``strokecolor`` and ``strokeweight``, else its ``v:stroke`` child's
    ``color`` and ``weight`` (:func:`vml_color_rgb`). A shape that paints no outline
    (:func:`shape_layer_shown`) -- ``a:ln`` with ``a:noFill``, VML
    ``stroked="f"`` -- has none, whatever width or colour it keeps.
    """
    drawing = item.drawing
    theme = word_document_theme(doc)
    lines: list[tuple[float | None, list[tuple[str, bool]]]] = []
    for shape in object_shapes(item):
        if not shape_layer_shown(doc, drawing, shape, "outline"):
            continue
        if shape.vml:
            stroke = first_child(shape.element, "stroke", ns=VML_NS)
            color = unqualified_attr(shape.element, "strokecolor", "") or unqualified_attr(stroke, "color", "")
            weight = unqualified_attr(shape.element, "strokeweight", "") or unqualified_attr(stroke, "weight", "")
            if color or weight:
                lines.append((css_points(weight), [(vml_color_rgb(color), False)] if color else []))
            continue
        line = first_child(shape.properties, "ln", ns=DRAWINGML_NS)
        index, reference = style_reference(shape.element, "lnRef")
        entry = theme_format_entry(theme, "lnStyleLst", index) if index else None
        if line is None and not index:
            continue
        fill = first_fill(line, WORD_DML_LINE_FILLS)
        if fill is not None:
            colors = solid_paint_colors(fill, theme)
        elif index:
            colors = solid_paint_colors(
                first_fill(entry, WORD_DML_LINE_FILLS) if entry is not None else reference, theme, reference
            )
        else:
            colors = []
        width = xsd_int_value(unqualified_attr(line, "w", "")) if line is not None else None
        if width is None and entry is not None:
            width = xsd_int_value(unqualified_attr(entry, "w", ""))
        lines.append((width / EMU_PER_POINT if width is not None else None, colors))
    return lines


# ---------------------------------------------------------------------------
# Drawing rules
# ---------------------------------------------------------------------------


def location_scope_present(doc: OpenXmlPackage, params: Mapping[str, object]) -> bool:
    """Whether a count rule's structural location scope still exists.

    ``section_index`` and ``page_index`` name a body section or an inferred
    page to look in. Removing a drawing never removes a section or a page
    (pages are taken from explicit breaks, not layout), so a scope that no
    longer resolves means the section or page itself was deleted.
    ``header_reference_type`` names a header, and removing a drawing from a
    header leaves the header there with the rest of its content; a section
    that shows no header of that type at all (:func:`header_roots`) -- its
    header unlinked or switched off, its text gone with it -- has lost the
    header, not emptied it. Asserting "no drawing there" must not be
    satisfied by deleting the there: the missing container is a missing
    container, not an emptied one. Without those, ``text`` names the
    paragraph to look in (:func:`paragraph_roots`), and the paragraph has to
    be found: deleting it with its picture does not empty it, and where the
    paragraph cannot be told from a copy the submission added, which one to
    look in is not settled. Only a paragraph that was the text of a drawing
    the rule counts may go, with that drawing (:func:`text_drawing_removed`).
    """
    if "section_index" in params and resolve_index(int(params["section_index"]), len(word_sections(doc))) is None:
        return False
    if "page_index" in params and not 1 <= int(params["page_index"]) <= len(word_paragraph_pages(doc)):
        return False
    if "header_reference_type" in params and not header_roots(doc, params):
        return False
    located = any(name in params for name in ("header_reference_type", "section_index", "page_index"))
    if "text" in params and not located and not paragraph_roots(doc, params):
        return text_drawing_removed(doc, params)
    return True


def text_drawing_removed(doc: OpenXmlPackage, params: Mapping[str, object]) -> bool:
    """Whether the paragraph ``text`` named in the seed was the text of a drawing the rule counts, now deleted.

    ``text`` names a callout by the label it shows (:func:`text_drawings`),
    and the label is in the callout's own paragraph: deleting the callout,
    which "no callout saying it" asks, deletes the paragraph too. So where
    the seed's first paragraph holding the text sits inside a drawing the
    rule's selector picks there (:func:`located_candidates`), that paragraph
    may be gone -- with the drawing: fewer drawings stand for it than in
    the seed, read by its image, its text or its size (:func:`seen_object`),
    so a callout kept with its label reworded until the selector no longer
    finds it is still there. A paragraph of the body's own flow, or of a
    drawing the rule does not count, is the place the rule looks in, and
    without the seed the paragraph cannot be told to have been a drawing's.
    """
    seed = seed_in_scope(doc)
    paragraph = word_paragraph_by_text(seed, params["text"], 1) if seed is not None else None
    if paragraph is None:
        return False
    picked = [drawing for drawing in located_candidates(seed, params) if any(item is paragraph for item in drawing.iter())]
    if not picked:
        return False
    seed_drawn = word_run_drawn_test(seed)
    picks = [seen_object(seed, WORD_BODY_PART, drawing, 1, placed=True, drawn=seed_drawn) for drawing in picked]

    def standing(package: OpenXmlPackage) -> int:
        drawn = word_run_drawn_test(package)
        return sum(
            1
            for part, drawing in body_region(package, params)
            if any(object_resembles(pick, seen_object(package, part, drawing, 0, placed=True, drawn=drawn)) for pick in picks)
        )

    return standing(doc) < standing(seed)


def check_word_drawing_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The number of selected objects (:func:`selected_objects`) compares to ``expected_count``.

    Each selected drawing counts once, or, where ``picture_name`` names
    objects in its group or canvas, each of those does. When the comparison
    is one a count of zero meets -- asserting the scope holds no such
    drawing -- the structural location scope has to still be there
    (:func:`location_scope_present`): deleting the section, page or header
    a drawing was in, while the drawing stays or goes with it, does not
    satisfy "no drawing there".
    """
    comparison = Compare(rule.params.get("comparison", Compare.EQUALS))
    expected = int(rule.params["expected_count"])
    if compare_number(0, expected, comparison, 0) and not location_scope_present(doc, rule.params):
        return False
    return compare_number(
        len(selected_objects(doc, rule.params, located_drawings)),
        expected,
        comparison,
        0,
    )


def check_word_picture_source(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """A selected picture embeds the image file ``source_file``.

    The picture's own media must be byte-identical to the file the task ships,
    or to what its seed holds as that file (:func:`seed_file_bytes`) when it
    ships none. An object in a group that ``picture_name`` names shows its
    own media only (:func:`selected_objects`). A copy the submission adds
    under the picture's name, or one standing for the picture a caption
    labels, selects none (:func:`drawing_selection_outgrows_seed`); in a
    header the header's drawings are compared, not the body's.
    """
    params = {**rule.params, "drawing_type": "picture"}
    if drawing_selection_outgrows_seed(doc, params, located_candidates, located_region):
        return False
    wanted = str(params["source_file"])
    source = word_find_source_file(doc, context, wanted)
    sources = (source.read_bytes(),) if source is not None and source.is_file() else seed_file_bytes(context, wanted)
    if not sources:
        return False
    return any(
        doc.read_bytes(path) in sources
        for item in selected_objects(doc, params, located_drawings)
        for path in drawing_media_paths(doc, item.element)
    )


def drawing_media_paths(doc: OpenXmlPackage, drawing: ET.Element) -> list[str]:
    """The media a drawing's pictures show (:func:`word_drawing_media_paths`), SVG images included.

    A picture inserted from an SVG file keeps a PNG rendering as its
    ``a:blip`` and the SVG itself as the ``asvg:svgBlip`` in the blip's
    extension list; Word draws the SVG, and either one is the inserted image.
    """
    paths = word_drawing_media_paths(doc, drawing)
    part = word_drawing_part_path(doc, drawing)
    relationships = doc.rels(part) if part else {}
    for image in descendants(drawing, "svgBlip"):
        rel = relationships.get(ns_attr(image, REL_NS, "embed", "") or ns_attr(image, REL_NS, "link", ""))
        path = rel.get("path", "") if rel else ""
        if path:
            paths.append(path)
    return paths


CROP_EDGES = {"left": "l", "top": "t", "right": "r", "bottom": "b"}
"""The four edges a picture is cropped from, as ``a:srcRect`` stores them;
VML's ``v:imagedata`` names them ``cropleft``, ``croptop`` and so on."""


def vml_fraction_percent(value: str) -> float | None:
    """A VML fraction as a percentage: ``13107f`` (in 65536ths), ``0.2`` or ``20%``."""
    match = re.fullmatch(r"\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+))\s*(f|%)?\s*", value)
    if not match:
        return None
    number = float(match.group(1))
    unit = match.group(2)
    if unit == "f":
        return number / 65536.0 * 100.0
    return number if unit == "%" else number * 100.0


def picture_blip_fill(picture: WordPicture) -> ET.Element | None:
    """The ``pic:blipFill`` a DrawingML picture paints its image with."""
    return first_child(picture.element, "blipFill")


def picture_crop_percent(picture: WordPicture, edge: str) -> float | None:
    """How much of the original image one picture crops away at ``edge``, in percent.

    DrawingML stores it on the picture's own ``a:srcRect`` in thousandths
    of a percent, VML as the ``crop<edge>`` fraction of ``v:imagedata``. An
    edge neither states is uncropped; None when the value cannot be read.
    """
    if picture.element.tag == qname(VML_NS, "imagedata"):
        return vml_fraction_percent(unqualified_attr(picture.element, f"crop{edge}", "0"))
    rectangle = first_child(picture_blip_fill(picture), "srcRect", ns=DRAWINGML_NS)
    raw = dml_percentage_value(unqualified_attr(rectangle, CROP_EDGES[edge], "0"))
    return float(raw) / THOUSANDTHS_PER_PERCENT if raw is not None else None


def check_word_picture_crop(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected picture is cropped in from one edge, as a percentage.

    The crop is the share of the *original* image removed from that edge
    (:func:`picture_crop_percent`), so a picture cropped 25% from the left
    carries ``l="25000"``. A picture with no crop is uncropped, which is
    what asking for 0 means. The pictures are :func:`selected_pictures`';
    an assertion an uncropped picture satisfies is a negation and follows
    :func:`negation_verdict`.
    """
    edge = stated_choice(rule.params.get("edge"), tuple(CROP_EDGES))
    expected = rule.number("expected_percent")
    if not edge or expected is None:
        return False
    comparison = Compare(rule.params.get("crop_comparison", Compare.EQUALS))

    def satisfies(actual: float) -> bool:
        return compare_number(actual, expected, comparison, WHOLE_PERCENT_TOLERANCE)

    def holds(picture: WordPicture) -> bool:
        actual = picture_crop_percent(picture, edge)
        return actual is not None and satisfies(actual)

    pictures = selected_pictures(doc, rule.params)
    if satisfies(0.0):
        return negation_verdict(rule.params, pictures, holds)
    return any(holds(picture) for picture in pictures)


def check_word_drawing_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected object has the stated width and/or height in centimeters.

    The size is the one the object is drawn at (:func:`object_size_cm`): an
    object in a group that ``picture_name`` names is judged by its own size,
    not the group's.
    """
    params = rule.params
    comparison = Compare(params.get("comparison", Compare.EQUALS))
    expected = [
        (index, float(params[name]))
        for index, name in ((0, "expected_width"), (1, "expected_height"))
        if name in params
    ]
    if not expected:
        return False

    def matches(item: WordDrawingObject) -> bool:
        size = object_size_cm(item)
        return all(
            size[index] is not None
            and compare_number(
                size[index],
                value,
                comparison,
                CENTIMETER_TOLERANCE,
            )
            for index, value in expected
        )

    return any(matches(item) for item in selected_objects(doc, params))


def check_word_drawing_wrap(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected drawing uses the stated wrapping style; ``floating`` is any style but inline.

    ``inline`` is where a drawing starts out, so asking for it is a negation
    and follows :func:`negation_verdict` over the selected drawings whose
    wrapping style can be read; an anchored drawing whose wrap cannot be read
    still floats, so it is judged not inline.
    """
    wanted = str(rule.params["wrap"])
    if wanted == "inline":
        styles = [
            style
            for drawing in scoped_drawings(doc, rule.params)
            if (style := drawing_wrap_style(drawing) or ("floating" if drawing_is_floating(drawing) else ""))
        ]
        return negation_verdict(rule.params, styles, lambda style: style == "inline")

    def matches(drawing: ET.Element) -> bool:
        style = drawing_wrap_style(drawing)
        if wanted == "floating":
            return bool(style) and style != "inline"
        return style == wanted

    return selected_drawings_satisfy(doc, rule.params, matches)


def check_word_drawing_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A floating drawing's anchor position on ``axis`` has the stated alignment, reference, or offset.

    An object in a group has no anchor of its own (:func:`placed_drawings`).
    """
    params = rule.params
    axis = str(params["axis"])

    def matches(drawing: ET.Element) -> bool:
        if not drawing_is_floating(drawing):
            return False
        if "alignment" in params and drawing_position_alignment(drawing, axis) != norm_key(
            params["alignment"]
        ):
            return False
        if "relative_from" in params:
            accepted = {norm_key(value) for value in params["relative_from"]}
            if drawing_position_reference(drawing, axis) not in accepted:
                return False
        if "offset" in params:
            offset = drawing_offset_cm(drawing, axis)
            if offset is None or not compare_number(
                offset,
                float(params["offset"]),
                Compare(params.get("comparison", Compare.EQUALS)),
                CENTIMETER_TOLERANCE,
            ):
                return False
        return True

    return selected_drawings_satisfy(doc, params, matches, placed_drawings)


def check_word_drawing_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Selected drawings sit at the stated horizontal alignment.

    A floating drawing is aligned by its anchor; an inline drawing by the
    justification of its paragraph. An object in a group is aligned by
    neither: it sits inside the group the alignment places
    (:func:`placed_drawings`).
    """
    wanted = norm_key(rule.params["alignment"])
    return selected_drawings_satisfy(
        doc,
        rule.params,
        lambda drawing: drawing_horizontal_alignment(doc, drawing) == wanted,
        placed_drawings,
        minimum=minimum_count(rule.params),
    )


def check_word_drawing_keep_next(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The paragraph holding a selected drawing keeps with the next paragraph, or does not.

    Not keeping with the next paragraph is a negation and follows
    :func:`negation_verdict` over the selected drawings that sit in a
    paragraph.
    """
    expected = bool(rule.params["keep_next"])
    if not expected:
        paragraphs = [
            paragraph
            for drawing in scoped_drawings(doc, rule.params)
            if (paragraph := drawing_paragraph(doc, drawing)) is not None
        ]
        return negation_verdict(
            rule.params,
            paragraphs,
            lambda paragraph: not word_paragraph_keep_next(doc, paragraph),
            minimum_count(rule.params),
        )

    def matches(drawing: ET.Element) -> bool:
        paragraph = drawing_paragraph(doc, drawing)
        return paragraph is not None and word_paragraph_keep_next(doc, paragraph)

    return selected_drawings_satisfy(doc, rule.params, matches, minimum=minimum_count(rule.params))


def check_word_drawing_order(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected drawing shows after, or at or before, the ``anchor_text`` paragraph.

    A drawing in a later paragraph is after it and one in an earlier
    paragraph before it, the paragraph being the one the drawing sits in
    (:func:`holding_paragraph_indexes`), inside a text box for a picture in
    one. One in the anchor paragraph itself, or in a text box the anchor
    paragraph holds, is after it when it follows the anchor text there
    (:func:`drawing_follows_text`), and at it otherwise. A floating drawing
    anchored in the anchor paragraph (:func:`floats_in_paragraph`) is
    neither: it is drawn where its position puts it, not where its run sits
    among the paragraph's text, and LibreOffice saves that run at the start
    of the paragraph, so its order to the text is not one the file keeps.
    """
    params = rule.params
    paragraphs = word_body_paragraphs(doc)
    anchor = word_paragraph_named(doc, params["anchor_text"])
    if anchor is None:
        return False
    anchor_index = next(index for index, item in enumerate(paragraphs) if item is anchor)
    after = params.get("relative_position", "after") == "after"

    def matches(drawing: ET.Element) -> bool:
        holding = holding_paragraph_indexes(paragraphs, drawing)
        if not holding:
            return False
        if anchor_index in holding:
            if floats_in_paragraph(anchor, drawing):
                return False
            return drawing_follows_text(doc, anchor, drawing, params["anchor_text"]) == after
        index = holding[-1]
        return index > anchor_index if after else index < anchor_index

    return selected_drawings_satisfy(doc, params, matches)


def floats_in_paragraph(paragraph: ET.Element, drawing: ET.Element) -> bool:
    """Whether a drawing in ``paragraph``, or a drawing holding it there, floats (:func:`drawing_is_floating`)."""
    return any(
        drawing_is_floating(holder)
        for holder in paragraph.iter()
        if holder.tag in {qname(WORDPROCESSINGML_NS, "drawing"), qname(WORDPROCESSINGML_NS, "pict")}
        and any(item is drawing for item in holder.iter())
    )


def drawing_follows_text(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    drawing: ET.Element,
    text: object,
) -> bool:
    """Whether a drawing in ``paragraph`` shows after all of ``text``: the
    paragraph's shown text before the drawing's run holds it."""
    order = {element: index for index, element in enumerate(paragraph.iter())}
    position = order.get(drawing, -1)
    before = "".join(
        piece
        for element, piece in word_shown_text_pieces(paragraph, doc, nested_paragraphs=False)
        if order.get(element, position) < position
    )
    return bool(norm_key(text)) and norm_key(text) in norm_key(before)


def color_matches(color: tuple[str, bool], expected: object) -> bool:
    """Whether one resolved colour (:func:`paint_colors`) is ``expected``; a
    colour a luminance step derived is compared with the tinted tolerance."""
    actual, derived = color
    return compare_color(
        actual,
        str(expected or ""),
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE if derived else 0,
    )


def check_word_drawing_fill_line(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected object has the stated fill color and/or outline color and width.

    The colours are the ones painted (:func:`drawing_fill_colors`,
    :func:`drawing_lines`): a theme colour is resolved through the
    document's theme with its luminance steps, so ``accent2`` darkened by
    ``lumMod`` is the darker colour it shows. An object in a group that
    ``picture_name`` names is judged by its own shapes (:func:`selected_objects`).
    """
    params = rule.params

    def line_matches(width: float | None, colors: list[tuple[str, bool]]) -> bool:
        if "line_color" in params and not any(
            color_matches(value, params["line_color"]) for value in colors
        ):
            return False
        if "line_width_points" in params and (
            width is None
            or not numbers_close(
                width,
                float(params["line_width_points"]),
                POINT_TOLERANCE,
            )
        ):
            return False
        return True

    def matches(item: WordDrawingObject) -> bool:
        if "fill_color" in params and not any(
            color_matches(value, params["fill_color"])
            for value in drawing_fill_colors(doc, item)
        ):
            return False
        if "line_color" in params or "line_width_points" in params:
            return any(line_matches(width, colors) for width, colors in drawing_lines(doc, item))
        return True

    return any(matches(item) for item in selected_objects(doc, params))


def check_word_drawing_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected object's visible text contains or equals ``expected_text``.

    The text is the words the object draws (:func:`drawing_drawn_text`): a
    run hidden through its style, or 1 pt, and text kept outside the text
    box's content show nothing. An object in a group that ``picture_name``
    names shows its own text, not its siblings' (:func:`selected_objects`).
    """
    params = rule.params
    comparison = Compare(params.get("comparison", Compare.CONTAINS))
    return any(
        compare_text(drawing_drawn_text(doc, item.element), params["expected_text"], comparison)
        for item in selected_objects(doc, params)
    )


# ---------------------------------------------------------------------------
# Shape fill, outline, effects and arrowheads
#
# A DrawingML shape paints what its ``spPr`` states and, for what it leaves
# unstated, what its ``wps:style`` references in the theme's format scheme;
# a picture has no style, so an unstated fill or outline is none. A VML
# shape paints unless its ``filled`` / ``stroked`` switch, or the same switch
# on the ``v:shapetype`` it is an instance of, turns the layer off.
# ---------------------------------------------------------------------------


class WordDrawnShape(NamedTuple):
    """One shape a drawing paints: DrawingML (``properties`` is its ``spPr``) or VML."""

    element: ET.Element
    properties: ET.Element | None
    vml: bool


WORD_DML_SHAPE_TAGS = frozenset({"wsp", "sp", "cxnSp", "pic"})
"""DrawingML elements that paint from their own shape properties."""

WORD_VML_SHAPE_TAGS = frozenset({"shape", "rect", "roundrect", "oval", "line", "polyline", "arc", "curve"})
"""VML elements that paint a fill and a stroke."""

WORD_DML_FILLS = frozenset({"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"})
"""The fill choices of DrawingML shape properties."""

WORD_DML_LINE_FILLS = frozenset({"noFill", "solidFill", "gradFill", "pattFill"})
"""The fill choices of a DrawingML outline."""


def drawn_shapes(drawing: ET.Element) -> list[WordDrawnShape]:
    """The shapes one drawing paints, from the markup Word shows.

    A shape inside a text box's content belongs to that text, not to the
    drawing, and is left out.
    """
    shapes: list[WordDrawnShape] = []
    parents = {child: parent for parent in drawing.iter() for child in parent}
    names = set(WORD_DML_SHAPE_TAGS) | set(WORD_VML_SHAPE_TAGS)
    for element in word_effective_elements(drawing, names):
        ancestor = parents.get(element)
        while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
            ancestor = parents.get(ancestor)
        if ancestor is not None:
            continue
        if element.tag.startswith(f"{{{VML_NS}}}"):
            if local_name(element.tag) in WORD_VML_SHAPE_TAGS:
                shapes.append(WordDrawnShape(element, None, True))
            continue
        if local_name(element.tag) in WORD_DML_SHAPE_TAGS:
            properties = first_child(element, "spPr")
            if properties is not None:
                shapes.append(WordDrawnShape(element, properties, False))
    return shapes


def object_shapes(item: WordDrawingObject) -> list[WordDrawnShape]:
    """The shapes one object paints: every shape of a drawing (:func:`drawn_shapes`),
    or, for an object in its group or canvas, that object's own and those of a
    group it is."""
    shapes = drawn_shapes(item.drawing)
    if not item.member:
        return shapes
    inside = {id(element) for element in item.element.iter()}
    return [shape for shape in shapes if id(shape.element) in inside]


def theme_format_entry(theme: ET.Element | None, list_name: str, index: int) -> ET.Element | None:
    """One entry of the theme's format scheme a style reference's ``idx`` points at.

    ``idx`` counts from 1; a fill reference of 1001 and up points into the
    background fills instead.
    """
    if list_name == "fillStyleLst" and index > 1000:
        list_name, index = "bgFillStyleLst", index - 1000
    scheme = first_child(first_child(theme, "themeElements", ns=DRAWINGML_NS), "fmtScheme", ns=DRAWINGML_NS)
    entries = child_elements(first_child(scheme, list_name, ns=DRAWINGML_NS))
    return entries[index - 1] if 1 <= index <= len(entries) else None


def style_reference(shape: ET.Element, name: str) -> tuple[int, ET.Element | None]:
    """The ``idx`` of one reference of a shape's style (``fillRef``, ``lnRef``, ``effectRef``), 0 when none."""
    reference = first_child(first_child(shape, "style"), name, ns=DRAWINGML_NS)
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", ""))
    return (index or 0), reference


def color_transparent(paint: ET.Element | None) -> bool:
    """Whether a solid paint's colour is wholly transparent (``a:alpha`` 0)."""
    for color in child_elements(paint):
        alpha = first_child(color, "alpha", ns=DRAWINGML_NS)
        if alpha is not None:
            value = dml_percentage_value(unqualified_attr(alpha, "val", ""))
            return value is not None and value == 0
    return False


def paint_shown(paint: ET.Element | None, reference: ET.Element | None = None) -> bool:
    """Whether one DrawingML fill choice paints anything.

    ``noFill`` paints nothing and neither does a solid colour that is wholly
    transparent -- the theme's placeholder colour included, which the style
    reference supplies.
    """
    if paint is None:
        return False
    kind = local_name(paint.tag)
    if kind == "noFill":
        return False
    if kind == "solidFill":
        if color_transparent(paint):
            return False
        placeholder = first_child(paint, "schemeClr", ns=DRAWINGML_NS)
        if placeholder is not None and unqualified_attr(placeholder, "val", "") == "phClr":
            return not color_transparent(reference)
    return True


def first_fill(properties: ET.Element | None, kinds: frozenset[str]) -> ET.Element | None:
    """The fill choice one DrawingML element states, of the kinds given."""
    return next(
        (
            child
            for child in child_elements(properties)
            if child.tag.startswith(f"{{{DRAWINGML_NS}}}") and local_name(child.tag) in kinds
        ),
        None,
    )


def dml_fill_shown(
    shape: WordDrawnShape,
    theme: ET.Element | None,
    parents: Mapping[ET.Element, ET.Element],
) -> bool:
    """Whether a DrawingML shape paints a fill.

    ``grpFill`` takes the fill of the group the shape is in. Without a fill
    of its own the style's ``fillRef`` decides: 0 is no fill, otherwise the
    theme fill it points at, which in a document without a theme part is a
    fill of Word's built-in theme.
    """
    fill = first_fill(shape.properties, WORD_DML_FILLS)
    if fill is not None and local_name(fill.tag) == "grpFill":
        group = parents.get(shape.element)
        while group is not None and local_name(group.tag) not in {"grpSp", "wgp"}:
            group = parents.get(group)
        group_fill = first_fill(first_child(group, "grpSpPr"), WORD_DML_FILLS)
        return group_fill is not None and local_name(group_fill.tag) != "grpFill" and paint_shown(group_fill)
    if fill is not None:
        return paint_shown(fill)
    index, reference = style_reference(shape.element, "fillRef")
    if index == 0:
        return False
    entry = theme_format_entry(theme, "fillStyleLst", index)
    return entry is None or paint_shown(entry, reference)


DML_COLOR_ELEMENTS = frozenset({"srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"})
"""The DrawingML colour choices :func:`drawing_color_rgb` resolves."""


def paint_colors(
    paint: ET.Element | None,
    theme: ET.Element | None,
    reference: ET.Element | None = None,
) -> list[tuple[str, bool]]:
    """The colours one DrawingML fill choice paints, as ``(hex, derived)`` pairs.

    Each colour is resolved by :func:`drawing_color_rgb`: a scheme colour
    through ``theme``, with its luminance steps applied, ``derived`` telling
    that a step changed it. A theme entry's placeholder colour (``phClr``)
    is the colour of the style ``reference`` pointing at the entry.
    ``noFill`` paints no colour.
    """
    if paint is None or local_name(paint.tag) == "noFill":
        return []
    colors: list[tuple[str, bool]] = []
    for color in paint.iter():
        if not color.tag.startswith(f"{{{DRAWINGML_NS}}}") or local_name(color.tag) not in DML_COLOR_ELEMENTS:
            continue
        if local_name(color.tag) == "schemeClr" and unqualified_attr(color, "val", "") == "phClr":
            if reference is not None and reference is not paint:
                colors.extend(paint_colors(reference, theme))
            continue
        colors.append(drawing_color_rgb(color, theme))
    return colors


SINGLE_COLOR_PAINTS = frozenset({"solidFill", "gradFill", "pattFill", "fillRef", "lnRef"})
"""The paints that can show one colour all over: a solid fill, a gradient or
pattern of one colour, and a style reference standing for a theme fill."""


def solid_paint_colors(
    paint: ET.Element | None,
    theme: ET.Element | None,
    reference: ET.Element | None = None,
) -> list[tuple[str, bool]]:
    """The one colour a DrawingML paint shows all over, as :func:`paint_colors` reads it, or none.

    A solid fill shows its colour. A gradient whose stops, or a pattern
    whose foreground and background, are all one colour shows that colour;
    one of two colours or more is neither of them, and a picture fill is no
    colour.
    """
    if paint is None or local_name(paint.tag) not in SINGLE_COLOR_PAINTS:
        return []
    colors = paint_colors(paint, theme, reference)
    if len({value.upper() for value, _derived in colors}) != 1:
        return []
    return colors[:1]


def dml_fill_paint(
    shape: WordDrawnShape,
    theme: ET.Element | None,
    parents: Mapping[ET.Element, ET.Element],
) -> tuple[ET.Element | None, ET.Element | None]:
    """The fill choice a DrawingML shape paints with, and the style reference it came through.

    It is the fill ``spPr`` states, the group's for ``grpFill``, else the
    theme fill the style's ``fillRef`` points at -- the reference itself
    when the document has no theme part -- and none for a ``fillRef`` of 0.
    """
    fill = first_fill(shape.properties, WORD_DML_FILLS)
    if fill is not None and local_name(fill.tag) == "grpFill":
        group = parents.get(shape.element)
        while group is not None and local_name(group.tag) not in {"grpSp", "wgp"}:
            group = parents.get(group)
        group_fill = first_fill(first_child(group, "grpSpPr"), WORD_DML_FILLS)
        return (group_fill if group_fill is not None and local_name(group_fill.tag) != "grpFill" else None), None
    if fill is not None:
        return fill, None
    index, reference = style_reference(shape.element, "fillRef")
    if index == 0:
        return None, None
    entry = theme_format_entry(theme, "fillStyleLst", index)
    return (entry if entry is not None else reference), reference


def dml_line_shown(shape: WordDrawnShape, theme: ET.Element | None) -> bool:
    """Whether a DrawingML shape paints an outline.

    The outline's own fill decides when ``a:ln`` states one; otherwise the
    style's ``lnRef`` does: 0 is no outline, otherwise the theme line it
    points at.
    """
    fill = first_fill(first_child(shape.properties, "ln", ns=DRAWINGML_NS), WORD_DML_LINE_FILLS)
    if fill is not None:
        return paint_shown(fill)
    index, reference = style_reference(shape.element, "lnRef")
    if index == 0:
        return False
    entry = theme_format_entry(theme, "lnStyleLst", index)
    theme_fill = first_fill(entry, WORD_DML_LINE_FILLS)
    return entry is None or theme_fill is None or paint_shown(theme_fill, reference)


def vml_switch_on(value: object, default: bool = True) -> bool:
    """A VML ``ST_TrueFalse`` switch (``t``, ``f``, ``true``, ``false``), ``default`` when unstated."""
    text = str(value or "").strip().lower()
    if text in {"t", "true", "1", "on"}:
        return True
    if text in {"f", "false", "0", "off"}:
        return False
    return default


def vml_opacity(value: object) -> float | None:
    """A VML opacity as a fraction -- a decimal (``.5``), a percentage (``50%``) or the 16.16 fixed
    form (``32768f``) -- or None when it is none of these."""
    text = str(value or "").strip().lower()
    try:
        if text.endswith("f"):
            return float(text[:-1]) / 65536.0
        if text.endswith("%"):
            return float(text[:-1]) / 100.0
        return float(text)
    except ValueError:
        return None


def vml_shape_type(root: ET.Element | None, shape: ET.Element) -> ET.Element | None:
    """The ``v:shapetype`` a VML shape is an instance of, found by its ``type`` reference."""
    wanted = unqualified_attr(shape, "type", "").lstrip("#")
    if not wanted or root is None:
        return None
    return next(
        (
            element
            for element in root.iter(qname(VML_NS, "shapetype"))
            if unqualified_attr(element, "id", "") == wanted
        ),
        None,
    )


def vml_layer_shown(root: ET.Element | None, shape: ET.Element, layer: str) -> bool:
    """Whether a VML shape paints its fill (``layer`` fill) or its stroke (outline).

    The shape's ``filled`` / ``stroked`` switch, else its shapetype's, else
    on; a ``v:fill`` / ``v:stroke`` child turned off, or wholly transparent,
    paints nothing. An open path (:func:`shape_is_open_path`) has no fill.
    """
    fill = layer == "fill"
    if fill and shape_is_open_path(WordDrawnShape(shape, None, True), root):
        return False
    attribute, child_name = ("filled", "fill") if fill else ("stroked", "stroke")
    stated = unqualified_attr(shape, attribute)
    if stated is None:
        stated = unqualified_attr(vml_shape_type(root, shape), attribute)
    if not vml_switch_on(stated):
        return False
    child = first_child(shape, child_name, ns=VML_NS)
    if child is not None:
        if not vml_switch_on(unqualified_attr(child, "on")):
            return False
        opacity = vml_opacity(unqualified_attr(child, "opacity"))
        if opacity is not None and opacity <= 0:
            return False
    return True


WORD_OPEN_PRESETS = frozenset(
    {
        "line", "lineInv", "straightConnector1",
        "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5",
        "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5",
        "arc", "leftBracket", "rightBracket", "leftBrace", "rightBrace",
    }
)
"""DrawingML preset geometries drawn as an open path: lines, connectors, arcs, brackets and braces."""

WORD_VML_OPEN_TAGS = frozenset({"line", "polyline", "arc", "curve"})
"""VML elements drawn as an open path."""

VML_TWO_LETTER_PATH_COMMANDS = frozenset(
    {"nf", "ns", "ae", "al", "at", "ar", "wa", "wr", "qx", "qy", "qb",
     "ha", "hb", "hc", "hd", "he", "hf", "hg", "hh", "hi"}
)
"""The two-letter commands of a VML path, read before the one-letter ones."""


def vml_path_closes(path: str) -> bool:
    """Whether a VML path closes a subpath: it has an ``x`` (close) command."""
    for word in re.findall(r"[a-z]+", path.lower()):
        index = 0
        while index < len(word):
            if word[index:index + 2] in VML_TWO_LETTER_PATH_COMMANDS:
                index += 2
                continue
            if word[index] == "x":
                return True
            index += 1
    return False


def shape_is_open_path(shape: WordDrawnShape, root: ET.Element | None = None) -> bool:
    """Whether one shape is drawn as an open path -- a line, connector, arc or bracket.

    Only an open path shows arrowheads, and it never shows a fill. A
    DrawingML shape is one when it is a connector (``cxnSp``, or a
    ``wps:wsp`` with ``wps:cNvCnPr``), when its preset geometry is one of
    :data:`WORD_OPEN_PRESETS`, or when its custom geometry closes none of
    its paths. A VML ``v:line``, ``v:polyline``, ``v:arc`` or ``v:curve``
    is one, and so is a ``v:shape`` whose ``path`` -- its own, else its
    shapetype's (found under ``root``) -- closes nothing, or whose shapetype
    is one-dimensional (``o:oned``). A picture is not.
    """
    element = shape.element
    name = local_name(element.tag)
    if shape.vml:
        if name in WORD_VML_OPEN_TAGS:
            return True
        if name != "shape":
            return False
        shapetype = vml_shape_type(root, element)
        if any(vml_switch_on(ns_attr(item, OFFICE_NS, "oned"), False) for item in (element, shapetype)):
            return True
        path = unqualified_attr(element, "path") or unqualified_attr(shapetype, "path") or ""
        return bool(path.strip()) and not vml_path_closes(path)
    if name == "pic":
        return False
    if name == "cxnSp" or first_child(element, "cNvCnPr") is not None:
        return True
    preset = first_child(shape.properties, "prstGeom", ns=DRAWINGML_NS)
    if preset is not None:
        return unqualified_attr(preset, "prst", "") in WORD_OPEN_PRESETS
    custom = first_child(shape.properties, "custGeom", ns=DRAWINGML_NS)
    paths = descendants(first_child(custom, "pathLst", ns=DRAWINGML_NS), "path")
    return bool(paths) and not any(descendants(path, "close") for path in paths)


def drawing_part_root(doc: OpenXmlPackage, drawing: ET.Element) -> ET.Element | None:
    """The root of the part holding one drawing, where its VML shapetypes are found."""
    return doc.xml(word_drawing_part_path(doc, drawing))


def shape_layer_shown(
    doc: OpenXmlPackage,
    drawing: ET.Element,
    shape: WordDrawnShape,
    layer: str,
) -> bool:
    """Whether one shape of a drawing paints its fill or its outline.

    An open path never shows a fill, whatever its properties state.
    """
    if shape.vml:
        return vml_layer_shown(drawing_part_root(doc, drawing), shape.element, layer)
    theme = word_document_theme(doc)
    if layer == "fill":
        if shape_is_open_path(shape):
            return False
        parents = {child: parent for parent in drawing.iter() for child in parent}
        return dml_fill_shown(shape, theme, parents)
    return dml_line_shown(shape, theme)


WORD_SHAPE_LAYERS = ("fill", "outline")
"""The two layers of a shape a task can ask to be shown or removed."""

WORD_NAMED_SELECTORS = ("picture_name", "text")
"""Selectors that name the drawing a negation is about, rather than count to it."""


def shape_rule_verdict(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    shapes_of: Callable[[WordDrawingObject], list[WordDrawnShape]],
    shows: Callable[[ET.Element, WordDrawnShape], bool],
    expected: bool,
) -> bool:
    """Whether the selected objects show a shape property, or all show none.

    Only the selected objects (:func:`selected_objects`) that have a shape
    the property applies to (``shapes_of``) are judged, so a shape named in
    a group is judged without its siblings. The positive asks that one of
    them shows it on one of those shapes; the negation, that none shows it
    (:func:`negation_verdict`).
    """
    judged = [(item, shapes) for item in selected_objects(doc, params) if (shapes := shapes_of(item))]
    shown = [any(shows(item.drawing, shape) for shape in shapes) for item, shapes in judged]
    return any(shown) if expected else negation_verdict(params, shown, lambda item: not item)


def negation_verdict(
    params: Mapping[str, object],
    judged: Sequence[T],
    holds: Callable[[T], bool],
    minimum: int = 1,
) -> bool:
    """Whether a negated assertion holds of the objects a rule judges.

    A negation asks for what an untouched object, or none at all, also
    shows: no crop, no reflection, not kept with the next paragraph. It
    asks that at least ``minimum`` objects are judged and that every one
    holds, so an unrelated drawing added beside the target changes nothing
    and deleting the target does not pass. It cannot pick its drawing by
    ``drawing_index`` alone: deleting an earlier drawing moves another one
    onto that index, so it has to name the drawing (``picture_name`` or
    ``text``) and fails otherwise.
    """
    if "drawing_index" in params and not any(key in params for key in WORD_NAMED_SELECTORS):
        return False
    return len(judged) >= max(1, minimum) and all(holds(item) for item in judged)


def open_path_shapes(doc: OpenXmlPackage, item: WordDrawingObject) -> list[WordDrawnShape]:
    """The shapes of an object drawn as an open path, the only ones with arrowheads."""
    root = drawing_part_root(doc, item.drawing)
    return [shape for shape in object_shapes(item) if shape_is_open_path(shape, root)]


def layer_shapes(doc: OpenXmlPackage, layer: str) -> Callable[[WordDrawingObject], list[WordDrawnShape]]:
    """The shapes of an object that can show ``layer``: closed ones for a fill, any for an outline."""
    if layer != "fill":
        return object_shapes
    return lambda item: [
        shape for shape in object_shapes(item)
        if not shape_is_open_path(shape, drawing_part_root(doc, item.drawing) if shape.vml else None)
    ]


def drawing_has_shape(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The core drawing selector finds an object painted from shape properties: a DrawingML
    shape or picture, or a VML shape. For the fill layer the shape has to be closed."""
    shapes_of = layer_shapes(doc, str(rule.params.get("layer", "")))
    return any(shapes_of(item) for item in selected_objects(doc, rule.params))


def drawing_has_open_path(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The core drawing selector finds an object with a line, connector or other open path."""
    return any(open_path_shapes(doc, item) for item in selected_objects(doc, rule.params))


def check_word_drawing_fill_line_presence(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected drawing shows a fill or an outline, or shows none (无填充 / 无轮廓).

    ``layer`` is ``fill`` or ``outline``. A drawing shows the layer when one
    of its shapes paints it (:func:`shape_layer_shown`): ``a:noFill`` in
    ``spPr`` or in its ``a:ln``, a wholly transparent colour, a style
    reference of 0, and VML ``filled="f"`` / ``stroked="f"`` all paint
    nothing, while a theme style a shape leaves in place paints. A fill is
    asked of closed shapes only: a line or connector never shows one, so
    a drawing that is only open paths answers neither way. The negation
    (``expected_present`` false) follows :func:`shape_rule_verdict`. A
    drawing with no shape properties at all (a chart) answers neither.
    """
    layer = stated_choice(rule.params.get("layer"), WORD_SHAPE_LAYERS)
    expected = rule.params.get("expected_present", True)
    if not layer or type(expected) is not bool:
        return False
    return shape_rule_verdict(
        doc,
        rule.params,
        layer_shapes(doc, layer),
        lambda drawing, shape: shape_layer_shown(doc, drawing, shape, layer),
        expected,
    )


WORD_ARROW_TYPES = ("triangle", "stealth", "diamond", "oval", "arrow")
"""The arrowheads ``a:headEnd`` / ``a:tailEnd@type`` draw."""

WORD_VML_ARROWS = {"block": "triangle", "classic": "stealth", "open": "arrow", "oval": "oval", "diamond": "diamond"}
"""VML ``startarrow`` / ``endarrow`` values and the DrawingML arrowhead each draws."""

WORD_LINE_ENDS = {"start": ("headEnd", "startarrow"), "end": ("tailEnd", "endarrow")}
"""The two ends of a line: DrawingML's ``headEnd`` is where the line starts."""


def shape_arrowhead(doc: OpenXmlPackage, drawing: ET.Element, shape: WordDrawnShape, end: str) -> str:
    """The arrowhead one shape shows at one end of its outline, or "" for none.

    Only an open path (:func:`shape_is_open_path`) shows arrowheads; a
    closed shape ignores the ends its outline states. An arrowhead is part
    of the outline, so a shape that paints no outline shows none. A
    DrawingML outline states its ends in ``a:ln``, or leaves them to the
    theme line its style points at; a VML stroke states them as
    ``startarrow`` / ``endarrow`` on ``v:stroke``.
    """
    if not shape_is_open_path(shape, drawing_part_root(doc, drawing) if shape.vml else None):
        return ""
    if not shape_layer_shown(doc, drawing, shape, "outline"):
        return ""
    dml_name, vml_name = WORD_LINE_ENDS[end]
    if shape.vml:
        stroke = first_child(shape.element, "stroke", ns=VML_NS)
        return WORD_VML_ARROWS.get(unqualified_attr(stroke, vml_name, "").strip().lower(), "")
    element = first_child(first_child(shape.properties, "ln", ns=DRAWINGML_NS), dml_name, ns=DRAWINGML_NS)
    if element is None:
        index, _reference = style_reference(shape.element, "lnRef")
        entry = theme_format_entry(word_document_theme(doc), "lnStyleLst", index) if index else None
        element = first_child(entry, dml_name, ns=DRAWINGML_NS)
    kind = unqualified_attr(element, "type", "none")
    return kind if kind in WORD_ARROW_TYPES else ""


def check_word_drawing_arrow(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected line or connector has an arrowhead at one end, or none there.

    ``line_end`` is ``start`` or ``end`` of the line; ``arrow_type`` is the
    arrowhead (``triangle``, ``stealth``, ``diamond``, ``oval``, ``arrow``),
    or ``any`` (the default). Only the open paths of the selected drawings
    are judged (:func:`shape_is_open_path`), and the arrowhead is the one
    the path shows (:func:`shape_arrowhead`), with VML's block, classic and
    open read as triangle, stealth and arrow. The negation
    (``expected_present`` false) follows :func:`shape_rule_verdict`.
    """
    end = stated_choice(rule.params.get("line_end"), tuple(WORD_LINE_ENDS))
    wanted = stated_choice(rule.params.get("arrow_type"), ("any", *WORD_ARROW_TYPES), "any")
    expected = rule.params.get("expected_present", True)
    if not end or not wanted or type(expected) is not bool:
        return False

    def shows(drawing: ET.Element, shape: WordDrawnShape) -> bool:
        kind = shape_arrowhead(doc, drawing, shape, end)
        return bool(kind) and (wanted == "any" or kind == wanted)

    return shape_rule_verdict(
        doc,
        rule.params,
        lambda item: open_path_shapes(doc, item),
        shows,
        expected,
    )


# ---------------------------------------------------------------------------
# Grouping, stacking order and alternative text
# ---------------------------------------------------------------------------


WORD_GROUP_TAGS = frozenset({"wgp", "grpSp"})
"""DrawingML group containers: a Word group, and a group nested inside one."""

WORD_VML_NAMED_TAGS = WORD_VML_NAMED_SHAPES | {"group"}
"""VML elements that carry an object's name in their ``id``: every VML shape
(:data:`WORD_VML_NAMED_SHAPES`) and a group of them."""


def named_drawing_objects(doc: OpenXmlPackage, name: object) -> list[ET.Element]:
    """Every object in the body, top-level or inside a group, that carries the name.

    A DrawingML object is named by its ``wp:docPr`` or ``cNvPr`` ``name``
    (or ``title``), a VML one by its ``id`` (or ``alt``/``title``); names
    are compared whole, ignoring whitespace and case, so ``Rectangle 1`` is
    not ``Rectangle 10``. The markup Word shows is read.
    """
    wanted = norm_key(name)
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if not wanted or body is None:
        return []
    found: list[ET.Element] = []
    for element in word_effective_elements(body, {"docPr", "cNvPr", *WORD_VML_NAMED_TAGS}):
        vml = element.tag.startswith(f"{{{VML_NS}}}")
        if not vml and local_name(element.tag) not in {"docPr", "cNvPr"}:
            continue
        attributes = ("id", "alt", "title") if vml else ("name", "title")
        if any(norm_key(unqualified_attr(element, attribute, "")) == wanted for attribute in attributes):
            found.append(element)
    return found


def group_ancestors(doc: OpenXmlPackage, element: ET.Element) -> set[int]:
    """The groups (``wpg:wgp``, ``wpg:grpSp``, ``v:group``) one object sits inside."""
    root = doc.word_document()
    parents = {child: parent for parent in root.iter() for child in parent} if root is not None else {}
    groups: set[int] = set()
    ancestor = parents.get(element)
    while ancestor is not None:
        if ancestor.tag == qname(VML_NS, "group") or (
            not ancestor.tag.startswith(f"{{{VML_NS}}}") and local_name(ancestor.tag) in WORD_GROUP_TAGS
        ):
            groups.add(id(ancestor))
        ancestor = parents.get(ancestor)
    return groups


def drawing_names_list(rule: RuleDefinition) -> list[str]:
    """The drawing names a grouping rule lists, or [] when it lists fewer than two usable names."""
    names = rule.params.get("drawing_names")
    if not isinstance(names, list) or not all(isinstance(name, str) and norm_key(name) for name in names):
        return []
    return list(names) if len({norm_key(name) for name in names}) >= 2 else []


def named_drawings_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The body has an object carrying each name the rule lists in drawing_names."""
    names = drawing_names_list(rule)
    return bool(names) and all(named_drawing_objects(doc, name) for name in names)


def check_word_drawing_group(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The named drawings are combined into one group (组合), or are no longer.

    ``drawing_names`` lists two or more objects by name
    (:func:`named_drawing_objects`); they are grouped when one group --
    a Word ``wpg:wgp``, a group nested in it, or a VML ``v:group`` -- holds
    every one of them. A drawing canvas is not a group. With
    ``expected_present`` false every named object has to be there still,
    in no common group; a name the body does not carry fails both ways.
    A name more than one object carries answers only when they agree: a
    grouped copy of each shape put behind the ungrouped originals, or an
    ungrouped copy beside the group, leaves which objects the names mean
    unsettled, and the rule fails both ways.
    """
    names = drawing_names_list(rule)
    expected = rule.params.get("expected_present", True)
    if not names or type(expected) is not bool:
        return False
    every: set[int] | None = None
    some: set[int] | None = None
    for name in names:
        objects = named_drawing_objects(doc, name)
        if not objects:
            return False
        holding = [group_ancestors(doc, element) for element in objects]
        all_hold = set.intersection(*holding)
        any_holds = set().union(*holding)
        every = all_hold if every is None else every & all_hold
        some = any_holds if some is None else some & any_holds
    if every:
        return expected
    return not some and not expected


class WordDrawingLayer(NamedTuple):
    """Where one floating drawing sits in the stacking order."""

    in_front_of_text: bool
    height: int
    vml: bool


def top_level_drawing(doc: OpenXmlPackage, name: object) -> ET.Element | None:
    """The one body drawing whose own name is ``name``, compared whole; None unless exactly one."""
    wanted = norm_key(name)
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if not wanted or body is None:
        return None
    matches = []
    for drawing in drawings_under([body]):
        properties = first_descendant(drawing, "docPr")
        attributes = ("name", "title")
        if properties is None:
            properties = next(
                (
                    element
                    for element in drawing.iter()
                    if element.tag.startswith(f"{{{VML_NS}}}") and local_name(element.tag) in WORD_VML_NAMED_TAGS
                ),
                None,
            )
            attributes = ("id", "alt", "title")
        if any(norm_key(unqualified_attr(properties, attribute, "")) == wanted for attribute in attributes):
            matches.append(drawing)
    return matches[0] if len(matches) == 1 else None


def drawing_layer(drawing: ET.Element | None) -> WordDrawingLayer | None:
    """The stacking position of one floating drawing, or None for an inline one.

    A DrawingML anchor is behind the text under ``behindDoc`` and otherwise
    in front of it, and ``relativeHeight`` orders drawings within a layer,
    the higher in front. A VML shape floats when absolutely positioned and
    is ordered by its ``z-index``, a negative one being behind the text.
    """
    if drawing is None:
        return None
    anchor = first_child(drawing, "anchor", ns=WORDPROCESSING_DRAWING_NS)
    if anchor is not None:
        height = xsd_unsigned_int_value(unqualified_attr(anchor, "relativeHeight", ""))
        behind = unqualified_attr(anchor, "behindDoc", "0")
        if height is None or behind.strip() not in {"0", "1", "true", "false"}:
            return None
        return WordDrawingLayer(not xsd_boolean_value(behind), height, False)
    if drawing.tag != qname(WORDPROCESSINGML_NS, "pict"):
        return None
    style = vml_style(drawing)
    if css_value(style, "position") != "absolute":
        return None
    z_index = xsd_int_value(css_value(style, "z-index") or "0")
    if z_index is None:
        return None
    return WordDrawingLayer(z_index >= 0, z_index, True)


def floating_pair(doc: OpenXmlPackage, rule: RuleDefinition) -> tuple[WordDrawingLayer, WordDrawingLayer] | None:
    """The stacking positions of the rule's front_name and back_name drawings, when both float."""
    front = drawing_layer(top_level_drawing(doc, rule.params.get("front_name")))
    back = drawing_layer(top_level_drawing(doc, rule.params.get("back_name")))
    same = norm_key(rule.params.get("front_name")) == norm_key(rule.params.get("back_name"))
    if front is None or back is None or same:
        return None
    return front, back


def floating_drawings_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The body has the two floating drawings the rule names in front_name and back_name."""
    return floating_pair(doc, rule) is not None


def check_word_drawing_stacking(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """One floating drawing is in front of another (置于顶层 / 上移一层), or behind it.

    ``front_name`` and ``back_name`` each name one floating body drawing by
    its own name. Anything in front of the text is in front of anything
    behind it; within one layer the higher ``relativeHeight`` (VML
    ``z-index``) is in front (:func:`drawing_layer`). With
    ``expected_present`` false ``front_name`` has to be behind
    ``back_name``. Two drawings at one height, or a DrawingML and a VML
    drawing in one layer, have no order the file states, and answer
    neither way; so does an inline drawing, which is part of the text.
    """
    expected = rule.params.get("expected_present", True)
    pair = floating_pair(doc, rule) if type(expected) is bool else None
    if pair is None:
        return False
    front, back = pair
    if front.in_front_of_text != back.in_front_of_text:
        return front.in_front_of_text == expected
    if front.vml != back.vml or front.height == back.height:
        return False
    return (front.height > back.height) == expected


WORD_DECORATIVE_NS = "http://schemas.microsoft.com/office/drawing/2017/decorative"
"""The namespace of ``adec:decorative``, Word's "Mark as decorative" flag."""


class WordPicture(NamedTuple):
    """One picture a drawing shows, and the element that carries its alternative text."""

    drawing: ET.Element
    element: ET.Element
    properties: ET.Element | None
    grouped: bool


def drawing_pictures(drawing: ET.Element) -> list[WordPicture]:
    """The pictures one drawing shows (:func:`word_drawing_picture_elements`).

    A ``pic:pic`` that is the drawing's own graphic keeps its alternative
    text on the drawing's ``wp:docPr``; one inside a group (or canvas)
    keeps it on its own ``pic:cNvPr``, which is where Word and LibreOffice
    write it. A VML picture keeps it on the shape holding its
    ``v:imagedata``.
    """
    parents = {child: parent for parent in drawing.iter() for child in parent}
    container = next(
        (child for child in drawing if child.tag.startswith(f"{{{WORDPROCESSING_DRAWING_NS}}}")),
        None,
    )
    doc_properties = first_child(container, "docPr", ns=WORDPROCESSING_DRAWING_NS)
    pictures: list[WordPicture] = []
    for element in word_drawing_picture_elements(drawing):
        parent = word_effective_parent(element, parents)
        if element.tag == qname(VML_NS, "imagedata"):
            pictures.append(WordPicture(drawing, element, parent, False))
            continue
        if parent is not None and local_name(parent.tag) == "graphicData":
            pictures.append(WordPicture(drawing, element, doc_properties, False))
            continue
        own = first_child(first_child(element, "nvPicPr"), "cNvPr")
        pictures.append(WordPicture(drawing, element, own, True))
    return pictures


def picture_alt_text(picture: WordPicture) -> str:
    """The alternative text one picture carries, "" for none.

    DrawingML stores it as ``descr`` on the element :func:`drawing_pictures`
    names; older Word versions filled in only the title, which screen
    readers read in its place. A picture marked decorative has no
    alternative text, whatever the file keeps. A VML picture stores it as
    the shape's ``alt``, else its ``title``.
    """
    properties = picture.properties
    if properties is None:
        return ""
    if properties.tag.startswith(f"{{{VML_NS}}}"):
        return unqualified_attr(properties, "alt", "") or unqualified_attr(properties, "title", "")
    for flag in properties.iter(qname(WORD_DECORATIVE_NS, "decorative")):
        if vml_switch_on(unqualified_attr(flag, "val"), False):
            return ""
    return unqualified_attr(properties, "descr", "") or unqualified_attr(properties, "title", "")


def picture_alt_text_readings(doc: OpenXmlPackage, picture: WordPicture) -> list[str]:
    """The texts one picture's alternative text (:func:`picture_alt_text`) may be read as.

    LibreOffice keeps a picture's title and description apart but saves
    both in ``descr``, the title on the first line and the description
    after it, and leaves out ``title``. So in a file LibreOffice saved
    (:func:`~.document_misc.written_by_libreoffice`) a ``descr`` of several
    lines also reads as the description after its first line.
    """
    text = picture_alt_text(picture)
    readings = [text]
    if (
        picture.properties is not None
        and not picture.properties.tag.startswith(f"{{{VML_NS}}}")
        and "\n" in text
        and written_by_libreoffice(doc)
    ):
        readings.append(text.split("\n", 1)[1])
    return readings


def image_targets(doc: OpenXmlPackage, part: str, element: ET.Element) -> list[str]:
    """The targets of the image relationships one element's blips and VML image data draw through.

    Only the target names the picture -- as written and as resolved in the
    package. The relationship's type URL is the same for every picture, so
    matching it would select them all.
    """
    targets: list[str] = []
    relationships = doc.rels(part) if part else {}
    for image in descendants(element, "blip") + descendants(element, "imagedata"):
        rel_id = ns_attr(image, REL_NS, "embed", "") or ns_attr(image, REL_NS, "link", "") or ns_attr(image, REL_NS, "id", "")
        relation = relationships.get(rel_id) if rel_id else None
        if relation:
            for key in ("target", "path"):
                target = str(relation.get(key) or "")
                targets.extend((target, target.rsplit("/", 1)[-1]))
    return [target for target in targets if target]


WORD_MEMBER_CONTAINERS = frozenset({"wgp", "grpSp", "wpc"})
"""DrawingML containers whose objects are objects of the drawing in their own
right: a Word group, a group nested in one, and a drawing canvas."""

WORD_DML_MEMBER_TAGS = frozenset({"wsp", "pic", "grpSp", "wgp", "graphicFrame", "cxnSp", "sp"})
"""DrawingML objects a group or canvas holds, each named by its own ``cNvPr``."""


def in_text_box(element: ET.Element, parents: Mapping[ET.Element, ET.Element]) -> bool:
    """Whether an element sits in a text box's content, which belongs to the drawings nested there."""
    ancestor = parents.get(element)
    while ancestor is not None and local_name(ancestor.tag) != "txbxContent":
        ancestor = parents.get(ancestor)
    return ancestor is not None


def drawing_members(drawing: ET.Element) -> list[ET.Element]:
    """The objects a group or canvas in one drawing holds, those of nested groups included.

    A member is a DrawingML object (:data:`WORD_DML_MEMBER_TAGS`) whose
    container is a group or canvas (:data:`WORD_MEMBER_CONTAINERS`), or a VML
    shape or group inside a ``v:group``. Only the markup Word shows is read,
    and an object in a text box's content is a drawing of its own, not a
    member.
    """
    parents = {child: parent for parent in drawing.iter() for child in parent}
    members: list[ET.Element] = []
    for element in word_effective_elements(drawing, WORD_DML_MEMBER_TAGS | WORD_VML_NAMED_TAGS):
        container = word_effective_parent(element, parents)
        if container is None or in_text_box(element, parents):
            continue
        if element.tag.startswith(f"{{{VML_NS}}}"):
            held = local_name(element.tag) in WORD_VML_NAMED_TAGS and container.tag == qname(VML_NS, "group")
        else:
            held = (
                local_name(element.tag) in WORD_DML_MEMBER_TAGS
                and not container.tag.startswith(f"{{{VML_NS}}}")
                and local_name(container.tag) in WORD_MEMBER_CONTAINERS
            )
        if held:
            members.append(element)
    return members


def text_box_cleared(element: ET.Element) -> ET.Element:
    """The element, or a copy of it with its text boxes' content emptied when it has any.

    A picture inside a text box's content is a drawing of its own, so its
    names and image are not the text box's.
    """
    if not descendants(element, "txbxContent"):
        return element
    own = copy.deepcopy(element)
    for content in descendants(own, "txbxContent"):
        content.clear()
    return own


def name_readings(doc: OpenXmlPackage, names: list[str]) -> list[str]:
    """The names an object's labels may be read as.

    LibreOffice keeps a title apart from the description but saves both in
    ``descr``, the title on the first line, and leaves out ``title``. So in
    a file it saved (:func:`~.document_misc.written_by_libreoffice`) a label
    of several lines also reads as its first line and as what follows it.
    """
    split = [name.split("\n", 1) for name in names if "\n" in name]
    if not split or not written_by_libreoffice(doc):
        return names
    return names + [part for pair in split for part in pair]


def drawing_names(doc: OpenXmlPackage, drawing: ET.Element, *, include_alt_text: bool = True) -> list[str]:
    """The names ``picture_name`` is matched against for the drawing itself.

    They are its names and alternative texts
    (:func:`~.word_dom.word_drawing_name_values`), a VML group's ``id``,
    ``alt`` and ``title`` among them, and the targets of its image
    relationships (:func:`image_targets`), read as :func:`name_readings`
    reads them. The objects its group or canvas holds have names of their
    own (:func:`member_names`), and so does a picture inside a text box's
    content (:func:`text_box_cleared`); neither is the drawing's.
    ``include_alt_text`` false drops the alternative-text labels, for a rule
    that selects a picture to assert its alternative text.
    """
    own = text_box_cleared(drawing)
    if drawing_members(own):
        if own is drawing:
            own = copy.deepcopy(drawing)
        parents = {child: parent for parent in own.iter() for child in parent}
        for member in drawing_members(own):
            holder = parents.get(member)
            if holder is not None:
                holder.remove(member)
    labels = ("id", "alt", "title") if include_alt_text else ("id",)
    names = word_drawing_name_values(own, include_alt_text=include_alt_text) + [
        value
        for group in own.iter(qname(VML_NS, "group"))
        for label in labels
        if (value := unqualified_attr(group, label, ""))
    ]
    names += image_targets(doc, word_drawing_part_path(doc, drawing), own)
    return name_readings(doc, names)


def member_names(
    doc: OpenXmlPackage,
    drawing: ET.Element,
    member: ET.Element,
    *,
    include_alt_text: bool = True,
) -> list[str]:
    """The names one object in a drawing's group or canvas (:func:`drawing_members`) answers to.

    A DrawingML object is named by its own ``cNvPr`` -- directly under it, or
    in its non-visual properties (``pic:nvPicPr``) -- by ``name`` and the
    alternative texts ``title`` and ``descr``; a VML shape by its ``id`` and
    the alternative texts ``alt`` and ``title``. A picture, or a VML shape
    showing one, is also named by its own image (:func:`image_targets`).
    ``include_alt_text`` false drops the alternative texts.
    """
    vml = member.tag.startswith(f"{{{VML_NS}}}")
    if vml:
        properties: ET.Element | None = member
        labels = ("id", "alt", "title") if include_alt_text else ("id",)
    else:
        holders = [member] + [
            child for child in member if local_name(child.tag).startswith("nv") and local_name(child.tag).endswith("Pr")
        ]
        properties = next(
            (found for holder in holders if (found := first_child(holder, "cNvPr")) is not None), None
        )
        labels = ("name", "title", "descr") if include_alt_text else ("name",)
    names = [value for label in labels if (value := unqualified_attr(properties, label, ""))]
    if local_name(member.tag) == "pic" or (vml and local_name(member.tag) != "group"):
        names += image_targets(doc, word_drawing_part_path(doc, drawing), text_box_cleared(member))
    return name_readings(doc, names)


def answers_to_name(names: list[str], name: object) -> bool:
    """Whether one of an object's names is ``name``, compared whole ignoring whitespace and case.

    A name is not matched as part of a longer one: Word and python-docx
    number the objects they name, so ``Picture 1`` is not ``Picture 10``,
    and a task naming an object that was deleted must not find another one
    whose name contains it. Each name is matched on its own, so the end of
    one and the start of the next do not make a name the object does not
    have.
    """
    return any(compare_text(value, name, Compare.EQUALS) for value in names)


def named_objects(
    doc: OpenXmlPackage,
    drawing: ET.Element,
    name: object,
    *,
    include_alt_text: bool = True,
) -> list[ET.Element]:
    """The objects of one drawing that answer to ``name`` (:func:`answers_to_name`).

    The drawing itself does when its own names (:func:`drawing_names`) include
    the name; otherwise each object its group or canvas holds that does
    (:func:`member_names`), without the others. A task naming one shape of a
    group asks about that shape: reading the whole group would let a
    sibling's fill, arrowhead or text answer for it, or a sibling's keep a
    removed one present.
    """
    if answers_to_name(drawing_names(doc, drawing, include_alt_text=include_alt_text), name):
        return [drawing]
    return [
        member
        for member in drawing_members(drawing)
        if answers_to_name(member_names(doc, drawing, member, include_alt_text=include_alt_text), name)
    ]


def picture_named(picture: WordPicture, item: WordDrawingObject) -> bool:
    """Whether a selected object (:func:`selected_objects`) is, or shows, one picture.

    A picture in a group or canvas is selected only by its own names, so
    only when the object is that picture; any other picture when the object
    is its drawing, or the VML shape showing it.
    """
    if picture.grouped:
        return picture.element is item.element
    return any(element is picture.element for element in item.element.iter())


def selected_pictures(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    *,
    include_alt_text: bool = True,
) -> list[WordPicture]:
    """The pictures of the drawings the core selector, limited to pictures, finds.

    With ``picture_name`` only the pictures the named objects are or show
    (:func:`picture_named`) are kept. The name is matched, and
    ``drawing_index`` then counts, among the drawings answering to it, with
    alternative texts left out of the names when ``include_alt_text`` is
    false.
    """
    named = "picture_name" in params
    return [
        picture
        for item in selected_objects(doc, {**params, "drawing_type": "picture"}, include_alt_text=include_alt_text)
        for picture in drawing_pictures(item.drawing)
        if not named or picture_named(picture, item)
    ]


def picture_selected(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The alternative-text rule's selector -- the core drawing selector limited to pictures,
    names read without alternative texts -- finds a picture."""
    return bool(selected_pictures(doc, rule.params, include_alt_text=False))


def check_word_picture_alt_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A selected picture's alternative text (可选文字) is, or contains, ``expected_text``.

    The pictures are :func:`selected_pictures`' and the text is
    :func:`picture_alt_text_readings`'. A text box holding a picture and a shape
    with a picture fill are not pictures. ``text_comparison`` is ``equals``
    (the default) or ``contains``; whitespace and case are ignored.

    ``picture_name`` names the picture by its name, id or image file, not by
    its alternative text: the text written on it is the assertion, so
    matching the selector against it too would let the asserted text, written
    on the wrong picture, both select that picture and pass. The name is
    matched before ``drawing_index`` counts, as for every other rule, so the
    index counts among the drawings of that name; the rule's target selects
    the same way (:func:`picture_selected`).
    """
    expected = str(rule.params.get("expected_text") or "")
    comparison = stated_choice(rule.params.get("text_comparison"), ("equals", "contains"), "equals")
    if not norm_key(expected) or not comparison:
        return False
    return any(
        compare_text(text, expected, Compare(comparison))
        for picture in selected_pictures(doc, rule.params, include_alt_text=False)
        for text in picture_alt_text_readings(doc, picture)
    )


# ---------------------------------------------------------------------------
# SmartArt and embedded objects
# ---------------------------------------------------------------------------


class SmartArtShape(NamedTuple):
    """One shape a SmartArt shows: its text and the geometries it is drawn with."""

    text: str
    geometries: list[str]


def smartart_geometry_matches(
    shape: SmartArtShape,
    expected: object,
    comparison: Compare,
) -> bool:
    """Compare preset geometry or connector tail type on one SmartArt shape.

    A connector is drawn with more than one geometry, its line's preset and
    its tail's arrow type, so the shape is drawn as a geometry when any of
    them is and is drawn as something else only when none of them is. An
    arrow asked for is answered by either arrowhead.
    """
    wanted = word_prst_geom_alias(str(expected))

    def drawn_as(actual: str, kind: Compare) -> bool:
        return compare_text(actual, wanted, kind) or (
            norm_key(wanted) in {"arrow", "stealth", "notchedrightarrow"}
            and norm_key(actual) in {"arrow", "stealth"}
        )

    if comparison == Compare.NOT_EQUALS:
        readable = [actual for actual in shape.geometries if norm_key(actual)]
        return bool(readable) and not any(drawn_as(actual, Compare.EQUALS) for actual in readable)
    return any(drawn_as(actual, comparison) for actual in shape.geometries)


def vml_object_has_preview(doc: OpenXmlPackage, element: ET.Element) -> bool:
    """Whether a ``w:object`` shows its OLE object through a preview picture.

    Word draws an embedded object as the VML shape its ``o:OLEObject`` names
    by ``ShapeID`` (the object's shape when it names none), painted with
    that shape's ``v:imagedata``; LibreOffice reads it the same way. A shape
    with no picture, such as a text box, is not an OLE object anyone sees:
    it opens as a plain text box.
    """
    relationships = doc.rels("word/document.xml")
    shapes = list(element.iter(qname(VML_NS, "shape")))
    for ole in element.iter(qname(OFFICE_NS, "OLEObject")):
        named = unqualified_attr(ole, "ShapeID", "")
        for shape in shapes:
            if named and unqualified_attr(shape, "id", "") != named:
                continue
            if vml_shape_shows_image(doc, relationships, shape):
                return True
    return False


def vml_shape_shows_image(
    doc: OpenXmlPackage,
    relationships: Mapping[str, Mapping[str, str]],
    shape: ET.Element,
) -> bool:
    """Whether a VML shape is painted with an image the package holds or links."""
    for image in child_elements(shape, "imagedata", ns=VML_NS):
        relationship = relationships.get(ns_attr(image, REL_NS, "id", ""))
        if (
            relationship is not None
            and relationship["type"] == relationship_uri("image")
            and (relationship["mode"].lower() == "external" or doc.has(relationship["path"]))
        ):
            return True
    return False


def embedded_objects(doc: OpenXmlPackage) -> list[ET.Element]:
    """Return structural VML and DrawingML OLE object containers.

    A container counts only when it holds an object (:func:`resolved_ole_elements`),
    and a VML ``w:object`` only when it shows that object through a preview
    picture (:func:`vml_object_has_preview`).
    """
    document = doc.word_document()
    parents = {
        child: parent
        for parent in document.iter()
        for child in parent
    }
    result: list[ET.Element] = []
    for element in word_effective_elements(document, {"object", "drawing"}):
        if not resolved_ole_elements(doc, element):
            continue
        if local_name(element.tag) == "drawing":
            ancestor = parents.get(element)
            inside_object = False
            while ancestor is not None:
                if local_name(ancestor.tag) == "object":
                    inside_object = True
                    break
                ancestor = parents.get(ancestor)
            if inside_object:
                continue
        elif local_name(element.tag) == "object" and not vml_object_has_preview(doc, element):
            continue
        result.append(element)
    return result


def ole_descendants(element: ET.Element) -> list[ET.Element]:
    """Return VML or DrawingML OLE reference elements."""
    return [
        candidate
        for candidate in element.iter()
        if norm_key(local_name(candidate.tag)) in {"oleobject", "oleobj"}
    ]


WORD_OLE_RELATIONSHIPS = frozenset({relationship_uri("oleObject"), relationship_uri("package")})
"""The relationships an OLE object reaches the file it holds by: a binary
OLE object, or an Office document embedded whole."""


def ole_reference_resolves(doc: OpenXmlPackage, ole: ET.Element) -> bool:
    """Whether one OLE reference element reaches the object it stands for.

    An embedded object (``Type`` ``Embed``, the default) is the package part
    its ``r:id`` relationship names, which has to be there; a linked one
    (``Type`` ``Link``) is the external file its relationship points to.
    Without it there is no object to open: LibreOffice reads the container
    as the plain picture of its preview, and saves it so.
    """
    relation = doc.rels("word/document.xml").get(ns_attr(ole, REL_NS, "id", ""))
    if relation is None or relation["type"] not in WORD_OLE_RELATIONSHIPS:
        return False
    external = relation["mode"].lower() == "external"
    if norm_key(unqualified_attr(ole, "Type", "Embed")) == "link":
        return external
    return not external and doc.has(relation["path"])


def resolved_ole_elements(doc: OpenXmlPackage, element: ET.Element) -> list[ET.Element]:
    """The OLE reference elements of one container that reach their object (:func:`ole_reference_resolves`)."""
    return [ole for ole in ole_descendants(element) if ole_reference_resolves(doc, ole)]


def embedded_object_size(element: ET.Element) -> tuple[float | None, float | None]:
    """Return embedded-object width and height in centimeters."""
    shape = first_descendant(element, "shape")
    style = unqualified_attr(shape, "style", "")
    width = css_size_cm(style, "width")
    height = css_size_cm(style, "height")
    if width is not None and height is not None:
        return width, height
    return drawing_size_cm(element)


def embedded_object_paragraph(
    doc: OpenXmlPackage,
    element: ET.Element,
) -> ET.Element | None:
    """Return the body paragraph containing one OLE object."""
    for paragraph in word_body_paragraphs(doc):
        if any(candidate is element for candidate in paragraph.iter()):
            return paragraph
    return None


def ole_attribute_values(doc: OpenXmlPackage, element: ET.Element, attribute: str) -> list[str]:
    """Return one named attribute from this object's OLE elements that reach their object (:func:`resolved_ole_elements`)."""
    wanted = norm_key(attribute)
    return [
        str(value)
        for ole in resolved_ole_elements(doc, element)
        for name, value in ole.attrib.items()
        if norm_key(local_name(name)) == wanted
    ]


def check_word_embedded_object(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check OLE declared attributes, scope, or dimensions.

    ``relationship_target`` does not select: the name of the package part
    that holds the embedded file is shown nowhere, and LibreOffice renames it
    to ``oleObjectN`` when it saves, so it cannot tell one object from
    another.
    """
    params = rule.params
    candidates = embedded_objects(doc)
    paragraphs = word_body_paragraphs(doc)
    if "text" in params:
        paragraph = word_paragraph_by_text(
            doc,
            params["text"],
            int(params.get("occurrence", 1)),
        )
        if paragraph is None:
            return False
        candidates = [
            candidate
            for candidate in candidates
            if embedded_object_paragraph(doc, candidate) is paragraph
        ]
    if "after_text" in params:
        anchor = word_paragraph_by_text(
            doc,
            params["after_text"],
            int(params.get("occurrence", 1)),
        )
        if anchor is None:
            return False
        start = next(index for index, item in enumerate(paragraphs) if item is anchor)
        allowed = {id(paragraph) for paragraph in paragraphs[start:]}
        candidates = [
            candidate
            for candidate in candidates
            if id(embedded_object_paragraph(doc, candidate)) in allowed
        ]
    if "object_index" in params:
        index = int(params["object_index"])
        candidates = candidates[index - 1:index] if 1 <= index <= len(candidates) else []
    for parameter, attribute in (
        ("program_id", "ProgID"),
        ("draw_aspect", "DrawAspect"),
        ("object_type", "Type"),
    ):
        if parameter not in params:
            continue
        candidates = [
            candidate
            for candidate in candidates
            if any(
                compare_text(value, params[parameter], Compare.CONTAINS)
                for value in ole_attribute_values(doc, candidate, attribute)
            )
        ]
    if "visible_text" in params:
        candidates = [
            candidate
            for candidate in candidates
            if compare_text(
                word_element_display_text(embedded_object_paragraph(doc, candidate)),
                params["visible_text"],
                Compare.CONTAINS,
            )
        ]
    if "expected_width" in params or "expected_height" in params:
        for candidate in candidates:
            width, height = embedded_object_size(candidate)
            if "expected_width" in params and (
                width is None
                or not numbers_close(
                    width,
                    float(params["expected_width"]),
                    CENTIMETER_TOLERANCE,
                )
            ):
                continue
            if "expected_height" in params and (
                height is None
                or not numbers_close(
                    height,
                    float(params["expected_height"]),
                    CENTIMETER_TOLERANCE,
                )
            ):
                continue
            return True
        return False
    return bool(candidates)


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_drawing_count", check_word_drawing_count),
    RuleSpec(
        "word_picture_source",
        check_word_picture_source,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("word_drawing_size", check_word_drawing_size),
    RuleSpec("word_picture_crop", check_word_picture_crop),
    RuleSpec("word_drawing_wrap", check_word_drawing_wrap),
    RuleSpec("word_drawing_position", check_word_drawing_position),
    RuleSpec("word_drawing_alignment", check_word_drawing_alignment),
    RuleSpec("word_drawing_keep_next", check_word_drawing_keep_next),
    RuleSpec("word_drawing_order", check_word_drawing_order),
    RuleSpec("word_drawing_fill_line", check_word_drawing_fill_line),
    RuleSpec(
        "word_drawing_fill_line_presence",
        check_word_drawing_fill_line_presence,
        target=drawing_has_shape,
    ),
    RuleSpec("word_drawing_arrow", check_word_drawing_arrow, target=drawing_has_open_path),
    RuleSpec("word_drawing_group", check_word_drawing_group, target=named_drawings_present),
    RuleSpec("word_drawing_stacking", check_word_drawing_stacking, target=floating_drawings_present),
    RuleSpec("word_picture_alt_text", check_word_picture_alt_text, target=picture_selected),
    RuleSpec("word_drawing_text", check_word_drawing_text),
    RuleSpec("word_embedded_object", check_word_embedded_object),
]
