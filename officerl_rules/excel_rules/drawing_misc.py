#!/usr/bin/env python3
"""Excel drawing, hyperlink, note, and package-property rules.

A drawing object is one shape, picture, group, connector or graphic frame a
worksheet's drawing anchors to its cells. A rule about one object names it by
``shape_name``, the name the Selection Pane shows (``cNvPr@name``), and a
rule naming none asks about every object on the sheet. An object marked
hidden is not drawn, so it answers no rule here.
"""

from __future__ import annotations

import hashlib
import io
import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Iterator
from dataclasses import dataclass
from urllib.parse import unquote

try:
    from PIL import Image as PillowImage
except ImportError:  # Without Pillow a picture is compared by its bytes alone.
    PillowImage = None

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    DRAWINGML_NS,
    EMU_PER_POINT,
    EXCEL_MAX_COLUMN,
    EXCEL_MAX_ROW,
    OpenXmlPackage,
    REL_NS,
    TWIPS_PER_POINT,
    child_elements,
    compare_number,
    descendants,
    dml_coordinate_value,
    dml_positive_coordinate_value,
    dml_text_font_size_value,
    finite_float_text,
    first_child,
    first_descendant,
    image_digest,
    local_name,
    mce_taken_branch,
    ns_attr,
    text_of_xml,
    unqualified_attr,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    RuleAdapter,
    RuleContext,
    RuleSpec,
    SeenObject,
    check_office_student_file_exists,
    compare_color,
    drawing_color_rgb,
    norm_key,
    object_resemblance,
    objects_outgrow_seed,
    seed_file_bytes,
    seed_in_scope,
    urls_match,
)
from .cell import link_opens_this_workbook, merged_areas
from .excel_dom import (
    CHART_REFERENCE_TAGS,
    DEFAULT_ROW_HEIGHT_POINTS,
    comparison_if_allowed,
    excel_address_from_coordinates,
    excel_cell_coordinates,
    excel_ref_key,
    excel_cell_kept,
    excel_direct_relationship_paths,
    excel_expand_refs,
    excel_formula_calls,
    excel_reference_sheet,
    excel_references_match,
    excel_selected_sheet_names,
    excel_selected_sheet_path,
    excel_sheet_drawing_paths,
    excel_sqref_contains,
    text_matches,
    text_value,
)


ANCHOR_KINDS = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")
DRAWING_OBJECTS = ("sp", "grpSp", "graphicFrame", "cxnSp", "pic", "contentPart")
PAINTED_OBJECTS = ("sp", "cxnSp")
"""The objects that carry a fill, an outline and text of their own."""

EMU_PER_PIXEL = 9525
MAXIMUM_DIGIT_WIDTH = 7
"""Pixels the widest digit of the workbook's default font takes at 100% zoom,
which is what a column width in characters is measured in. Seven is the
width for Calibri 11, the default Excel and openpyxl write."""

LIBREOFFICE_DIGIT_TWIPS_PER_POINT = {
    "calibri": 10.125,
    "carlito": 10.125,
    "arial": 11.108,
    "liberation sans": 11.108,
    "cambria": 11.063,
    "caladea": 11.063,
    "times new roman": 9.965,
    "liberation serif": 9.965,
    "dejavu sans": 12.715,
}
"""How wide LibreOffice measures the widest digit of a workbook's default font,
in twips per point of its size, by the font's name. LibreOffice draws Calibri,
Cambria, Arial and Times New Roman in the metric-compatible fonts it ships
(Carlito, Caladea, Liberation Sans, Liberation Serif)."""

LIBREOFFICE_FALLBACK_DIGIT_TWIPS_PER_POINT = 11.41
"""The same for a font LibreOffice has no copy of, which it draws in its
fallback sans-serif, Noto Sans."""

LIBREOFFICE_UNSTYLED_DIGIT_TWIPS = 2 / 25.4 * 72 * TWIPS_PER_POINT
"""LibreOffice's digit width for a workbook stating no font at all: 2 mm."""

LIBREOFFICE_COLUMN_PADDING_TWIPS = 75
"""The five pixels LibreOffice adds to ``baseColWidth`` digits for a sheet's default column width."""

LIBREOFFICE_UNFORMATTED_DEFAULT_DIGITS = 8.5
"""How many digits wide LibreOffice draws a default column on a worksheet with no ``sheetFormatPr``."""

LIBREOFFICE_STANDARD_ROW_TWIPS = 256
"""The height LibreOffice draws a row stating none at on a worksheet stating no default height."""


def drawing_parts(doc: OpenXmlPackage, sheet: str) -> list[str]:
    """The drawing part the selected worksheet shows (:func:`~.excel_dom.excel_sheet_drawing_paths`)."""
    sheet_path = excel_selected_sheet_path(doc, sheet)
    return (
        excel_sheet_drawing_paths(doc, sheet_path)
        if sheet_path is not None
        else []
    )


# ---------------------------------------------------------------------------
# Drawing objects and where they sit
# ---------------------------------------------------------------------------

def drawing_anchors(root: ET.Element | None) -> Iterator[ET.Element]:
    """The anchors one drawing part places, in document order.

    Excel wraps an anchor whose content an older reader cannot draw (a
    chartEx chart, a slicer) in ``mc:AlternateContent``; the branch Excel
    takes (:func:`~.ooxml.mce_taken_branch`) places the anchors shown.
    """
    for child in child_elements(root):
        name = local_name(child.tag)
        if name in ANCHOR_KINDS:
            yield child
        elif name == "AlternateContent":
            yield from (
                anchor
                for anchor in child_elements(mce_taken_branch(child, "excel"))
                if local_name(anchor.tag) in ANCHOR_KINDS
            )


def anchored_object(anchor: ET.Element) -> ET.Element | None:
    """The object one anchor places.

    Excel wraps an object an older reader cannot draw (a chartEx chart) in
    ``mc:AlternateContent`` inside its anchor; as for a wrapped anchor
    (:func:`drawing_anchors`), the object in the branch Excel takes is the
    one shown, and the other branch's is not.
    """
    for child in child_elements(anchor):
        name = local_name(child.tag)
        if name in DRAWING_OBJECTS:
            return child
        if name == "AlternateContent":
            offered = next(
                (
                    item
                    for item in child_elements(mce_taken_branch(child, "excel"))
                    if local_name(item.tag) in DRAWING_OBJECTS
                ),
                None,
            )
            if offered is not None:
                return offered
    return None


def object_hidden(item: ET.Element | None) -> bool:
    """Whether a drawing object is marked hidden, which keeps it from being drawn."""
    return unqualified_attr(
        first_descendant(item, "cNvPr"), "hidden", ""
    ).strip().lower() in ("1", "true")


def object_named(item: ET.Element, name: str) -> bool:
    """Whether a drawing object is the one a rule names; naming none names any."""
    return not name or text_matches(
        unqualified_attr(first_descendant(item, "cNvPr"), "name", ""), name, exactly=True
    )


Box = tuple[float, float, float, float]
"""A rectangle as its left, top, right and bottom edges."""


@dataclass(frozen=True)
class PlacedObject:
    """One object of a worksheet's drawing: where on the sheet it is drawn, and what it shows.

    ``anchor`` places it, or places the group it is a member of, and
    ``portion`` is the part of the anchor's rectangle it is drawn in, as
    fractions (left, top, right, bottom) of the rectangle's width and height,
    or None for the whole of it. ``seen`` is the object as the seed guard
    compares it (:func:`drawing_seen_object`); ``shown`` is whether it is
    drawn at all, neither marked hidden nor drawing nothing
    (:func:`object_draws`); ``members`` are, for a group, its members that
    draw something, each placed the same way.
    """

    anchor: ET.Element
    portion: Box | None
    seen: SeenObject
    shown: bool
    members: tuple[PlacedObject, ...] = ()


@dataclass(frozen=True)
class DrawingPart:
    """The drawing part an object is read in, with the theme its colours come from."""

    doc: OpenXmlPackage
    path: str
    theme: ET.Element | None


def selected_drawing_objects(doc: OpenXmlPackage, rule: RuleDefinition) -> list[PlacedObject]:
    """The shown objects a rule speaks about, each read where it is drawn.

    A copy the submission adds of the object the rule names -- under its
    name, a pixel wide, far off the sheet -- would answer in its place, and
    so would any object the submission adds on the sheet to a rule naming
    none. Where the seed's worksheet held an object the rule speaks about and
    more objects stand for it in the submission than did in the seed
    (:func:`~..rules_common.objects_outgrow_seed`, over
    :func:`seen_objects`), which one the task means is not settled and none
    answers; a seed object renamed, moved or hidden still stands for itself.

    Swapping the seed's object for another keeps the count -- the chart
    deleted and a picture, or a rectangle, anchored at the asked cell -- and
    so does putting it in a group with an invisible shape reaching that cell.
    So where the seed's worksheet held objects the rule speaks about, only an
    object that can be one of them kept answers: one resembling, more closely
    than any other seed object, a seed object that answered
    (:func:`~..rules_common.object_resemblance`). A group the seed did not
    have is no such object; its members that are answer instead, each where
    it is drawn, and the rest of the group does not.
    """
    if objects_outgrow_seed(doc, lambda package: seen_objects(package, rule)):
        return []
    seed = seed_in_scope(doc)
    seed_objects = seen_objects(seed, rule) if seed is not None else []
    floor = max((seen.level for seen in seed_objects), default=0)
    shown = [placed for placed in sheet_objects(doc, rule) if placed.shown and placed.seen.level > 0]
    if floor <= 0:
        return shown
    return [answer for placed in shown for answer in seed_successors(placed, seed_objects, floor)]


def seed_successors(placed: PlacedObject, seed_objects: list[SeenObject], floor: int) -> list[PlacedObject]:
    """``placed`` when it stands for a seed object answering at ``floor``, else those of its members that do."""
    scored = [
        (score, seed_object)
        for seed_object in seed_objects
        if (score := object_resemblance(seed_object, placed.seen)) is not None
    ]
    top = max((score for score, _seed_object in scored), default=None)
    if any(seed_object.level >= floor for score, seed_object in scored if score == top):
        return [placed]
    return [answer for member in placed.members for answer in seed_successors(member, seed_objects, floor)]


def seen_objects(doc: OpenXmlPackage, rule: RuleDefinition) -> list[SeenObject]:
    """Every object the rule's worksheet anchors, hidden ones too, as the seed guard compares them (:func:`sheet_objects`)."""
    return [placed.seen for placed in sheet_objects(doc, rule)]


def sheet_objects(doc: OpenXmlPackage, rule: RuleDefinition) -> list[PlacedObject]:
    """Every object the rule's worksheet anchors, hidden ones too, in document order (:class:`PlacedObject`).

    An object answers the rule (``seen.level`` 1) when it is the one
    ``shape_name`` names, or any when it names none, and is placed on
    Excel's grid. A group is drawn where its members that draw something are:
    each member's own transform, in the group's child coordinates
    (``chOff``/``chExt``), is the part of the group's anchor it fills. A
    group none of whose members draws anything is not shown, and one stating
    no transform of its own is read by its anchor, its members unplaced.
    """
    sheet = text_value(rule, "sheet")
    sheet_path = excel_selected_sheet_path(doc, sheet)
    if sheet_path is None:
        return []
    name = text_value(rule, "shape_name")
    grid = SheetGrid(doc.xml(sheet_path))
    theme = doc.excel_theme_root()
    found: list[PlacedObject] = []
    for path in drawing_parts(doc, sheet):
        drawing = DrawingPart(doc, path, theme)
        for anchor in drawing_anchors(doc.xml(path)):
            item = anchored_object(anchor)
            if item is not None:
                level = 1 if object_named(item, name) else 0
                found.append(placed_object(drawing, anchor, item, anchor_rectangle(grid, anchor), level))
    return found


def placed_object(
    drawing: DrawingPart,
    anchor: ET.Element,
    item: ET.Element,
    rectangle: tuple[int, int, int, int] | None,
    level: int,
) -> PlacedObject:
    """One anchored object as :class:`PlacedObject` reads it; ``rectangle`` is where its anchor is drawn on Excel's grid."""
    if local_name(item.tag) != "grpSp":
        shown = not object_hidden(item) and object_draws(drawing, item, group_filled=False)
        return PlacedObject(anchor, None, drawing_seen_object(drawing, item, level, rectangle), shown)
    frame = group_frame(item)
    if frame is None:
        # Its members cannot be placed in it, so the group is read by its anchor alone.
        shown = not object_hidden(item) and object_draws(drawing, item, group_filled=False)
        return PlacedObject(anchor, None, drawing_seen_object(drawing, item, level, rectangle), shown)
    pieces = group_pieces(drawing, item, group_filled=paint_drawn(first_child(item, "grpSpPr"), None, False))
    if not pieces:
        return PlacedObject(anchor, None, drawing_seen_object(drawing, item, level, rectangle), False)
    children = frame[1]

    def placed_piece(piece: GroupPiece) -> PlacedObject:
        portion = box_fractions(piece.box, children)
        return PlacedObject(
            anchor,
            portion,
            drawing_seen_object(drawing, piece.item, level, portion_rectangle(rectangle, portion)),
            True,
            tuple(placed_piece(member) for member in piece.members),
        )

    drawn = box_fractions(box_union([piece.box for piece in pieces]), children)
    whole = all(
        abs(edge - full) * extent <= EMU_PER_PIXEL
        for edge, full, extent in zip(
            drawn,
            (0, 0, 1, 1),
            (children[2] - children[0], children[3] - children[1]) * 2,
        )
    )
    portion = None if whole else drawn
    return PlacedObject(
        anchor,
        portion,
        drawing_seen_object(drawing, item, level, portion_rectangle(rectangle, portion)),
        not object_hidden(item),
        tuple(placed_piece(piece) for piece in pieces),
    )


def drawing_seen_object(
    drawing: DrawingPart,
    item: ET.Element,
    level: int,
    place: tuple[int, int, int, int] | None,
) -> SeenObject:
    """One object as the seed guard compares it (:class:`~..rules_common.SeenObject`).

    It is of the kind its element (and a graphic frame's content) makes it,
    drawn at ``place``, saying what :func:`object_text` reads. A picture
    draws the pixels of the image it embeds (:func:`~..ooxml.image_digest`).
    A shape or connector saying nothing draws only its outline, so its
    geometry (:func:`outline_key`) is the image it draws: an arrow moved
    elsewhere is still that arrow.
    """
    kind = element = local_name(item.tag)
    if element == "graphicFrame":
        kind += " " + unqualified_attr(first_descendant(item, "graphicData"), "uri", "")
    text = object_text(drawing, item)
    media = None
    if element == "pic":
        image = picture_image_path(drawing.doc, drawing.path, item)
        media = image_digest(drawing.doc.read_bytes(image)) if image else None
    elif element in PAINTED_OBJECTS and not text:
        media = outline_key(item)
    return SeenObject(level, kind, place=place, text=text, media=media)


def object_text(drawing: DrawingPart, item: ET.Element) -> str:
    """What one drawing object draws in words.

    A shape says the runs of its text body that are drawn
    (:func:`drawn_runs`), a group what its shown members say, and a chart the
    text of its titles and labels and the cells its series draw from
    (:data:`CELL_REFERENCE_FORMULA`). Markup no application draws -- an
    extension list, an ``mc:AlternateContent`` branch Excel passes over --
    says nothing, and neither do a name or alt text, nor the placeholder
    formula (``label 0``) LibreOffice writes for a series holding its own data.
    """
    kind = local_name(item.tag)
    if kind == "grpSp":
        return " ".join(
            text for member in shown_members(item) if (text := object_text(drawing, member))
        )
    if kind in PAINTED_OBJECTS:
        filled = kind == "sp" and paint_drawn(
            first_child(item, "spPr"), first_child(first_child(item, "style"), "fillRef"), False
        )
        return " ".join(drawn_runs(drawing, item, filled=filled))
    parts: list[str] = []
    relationships = drawing.doc.rels(drawing.path)
    for element in drawn_elements(item):
        if element.tag not in CHART_REFERENCE_TAGS:
            continue
        target = relationships.get(ns_attr(element, REL_NS, "id", ""))
        path = target.get("path", "") if target and target.get("mode", "").lower() != "external" else ""
        chart = drawing.doc.xml(path) if path and drawing.doc.has(path) else None
        parts.extend(
            node.text or ""
            for node in drawn_elements(chart)
            if local_name(node.tag) == "t"
            or (local_name(node.tag) == "f" and CELL_REFERENCE_FORMULA.search(node.text or ""))
        )
    return " ".join(part for part in parts if part)


CELL_REFERENCE_FORMULA = re.compile(r"!|\$?[A-Za-z]{1,3}\$?[0-9]+")
"""A series formula that refers to cells: one naming a sheet, or a cell address."""


def drawn_elements(element: ET.Element | None) -> Iterator[ET.Element]:
    """``element`` and every element below it that an application draws from, in document order.

    An extension list holds what an application that does not know it skips,
    and an ``mc:AlternateContent`` branch Excel does not take
    (:func:`~..ooxml.mce_taken_branch`) is not drawn; both are left out.
    """
    if element is None or local_name(element.tag) == "extLst":
        return
    yield element
    for child in element:
        if local_name(child.tag) == "AlternateContent":
            for item in child_elements(mce_taken_branch(child, "excel")):
                yield from drawn_elements(item)
        else:
            yield from drawn_elements(child)


SMALLEST_DRAWN_TEXT_SIZE = 200
"""The size, in hundredths of a point, below which a run of text is too small to be read."""

WHITE_CHANNEL_FLOOR = 0xF0
"""The value each channel of a colour reaches for text in it to be lost on the white sheet."""


def drawn_runs(drawing: DrawingPart, item: ET.Element, *, filled: bool) -> list[str]:
    """The text of each run of a shape's text body that is drawn.

    A run is not drawn when it holds nothing but spaces, is under 2 pt
    (:data:`SMALLEST_DRAWN_TEXT_SIZE`), is painted with no fill or a fully
    transparent one, or, on a shape drawing no fill (``filled`` false), is
    white or nearly so (:data:`WHITE_CHANNEL_FLOOR`) on the white sheet. A
    run stating no colour takes the one the shape's style gives its text.
    """
    style_color = first_color(first_child(first_child(item, "style"), "fontRef"))
    found: list[str] = []
    for run in drawn_elements(first_child(item, "txBody")):
        if local_name(run.tag) not in ("r", "fld"):
            continue
        text = text_of_xml(first_child(run, "t", ns=DRAWINGML_NS))
        properties = first_child(run, "rPr", ns=DRAWINGML_NS)
        size = dml_text_font_size_value(unqualified_attr(properties, "sz", None))
        paint = next((child for child in child_elements(properties) if local_name(child.tag) in PAINT_ELEMENTS), None)
        if not text.strip() or (size is not None and size < SMALLEST_DRAWN_TEXT_SIZE):
            continue
        if paint is not None and not paint_drawn(properties, None, True):
            continue
        color = first_color(paint) if paint is not None else style_color
        if not filled and color is not None and near_white(drawing_color_rgb(color, drawing.theme)[0]):
            continue
        found.append(text)
    return found


def near_white(rgb: str) -> bool:
    """Whether a hex colour is white or nearly so (:data:`WHITE_CHANNEL_FLOOR`)."""
    channels = rgb.strip().lstrip("#")[-6:]
    try:
        return len(channels) == 6 and all(
            int(channels[index:index + 2], 16) >= WHITE_CHANNEL_FLOOR for index in (0, 2, 4)
        )
    except ValueError:
        return False


def outline_key(item: ET.Element) -> str | None:
    """The geometry a shape or connector is drawn in: its preset's name, or its custom paths, or None."""
    properties = first_child(item, "spPr")
    preset = first_child(properties, "prstGeom")
    if preset is not None:
        return "outline:" + unqualified_attr(preset, "prst", "")
    custom = first_child(properties, "custGeom")
    if custom is None:
        return None
    paths = "|".join(f"{local_name(node.tag)}{sorted(node.attrib.items())}" for node in custom.iter())
    return "outline:" + hashlib.sha1(paths.encode()).hexdigest()


PAINT_ELEMENTS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
"""The elements stating how a shape, a line or text is painted."""


def object_draws(drawing: DrawingPart, item: ET.Element, *, group_filled: bool) -> bool:
    """Whether a drawing object draws anything at all.

    A picture draws when its blip names an image, embedded or linked (one
    whose part is missing draws Excel's placeholder), and a group when a
    shown member of it draws. A shape draws its fill, its
    outline or its text (:func:`drawn_runs`), a connector its line or text:
    a fill or a line is drawn when the shape states one that paints
    (:func:`paint_drawn`), or states none and its style refers to one. With
    neither stated nor referred to, Excel and LibreOffice draw nothing there.
    ``group_filled`` is whether the group holding the object paints a fill,
    which a member filled from its group (``grpFill``) takes. Charts and other
    graphic frames always draw.
    """
    kind = local_name(item.tag)
    if kind == "pic":
        blip = first_child(first_child(item, "blipFill"), "blip", ns=DRAWINGML_NS)
        return bool(ns_attr(blip, REL_NS, "embed", "") or ns_attr(blip, REL_NS, "link", ""))
    if kind == "grpSp":
        filled = paint_drawn(first_child(item, "grpSpPr"), None, group_filled)
        return any(object_draws(drawing, member, group_filled=filled) for member in shown_members(item))
    if kind not in PAINTED_OBJECTS:
        return True
    properties = first_child(item, "spPr")
    style = first_child(item, "style")
    filled = kind == "sp" and paint_drawn(properties, first_child(style, "fillRef"), group_filled)
    outlined = paint_drawn(first_child(properties, "ln"), first_child(style, "lnRef"), group_filled)
    return filled or outlined or bool(drawn_runs(drawing, item, filled=filled))


def paint_drawn(holder: ET.Element | None, reference: ET.Element | None, group_filled: bool) -> bool:
    """Whether the paint an element states -- a shape's fill, a line, a run's fill -- is drawn.

    No fill, or a solid colour that is fully transparent, draws nothing; a
    fill taken from the group draws as the group's does (``group_filled``).
    An element stating no paint takes its style's (``reference``, a
    ``fillRef`` or ``lnRef``), which draws nothing at index 0.
    """
    for child in child_elements(holder):
        name = local_name(child.tag)
        if name == "noFill":
            return False
        if name == "solidFill":
            return color_opaque(first_color(child))
        if name == "grpFill":
            return group_filled
        if name in PAINT_ELEMENTS:
            return True
    if reference is None or not xsd_unsigned_int_value(unqualified_attr(reference, "idx", "")):
        return False
    return color_opaque(first_color(reference))


def color_opaque(color: ET.Element | None) -> bool:
    """Whether a DrawingML colour paints at all: not one made fully transparent by ``a:alpha``."""
    alpha = first_child(color, "alpha", ns=DRAWINGML_NS)
    return alpha is None or xsd_int_value(unqualified_attr(alpha, "val", "")) != 0


def shown_members(group: ET.Element) -> list[ET.Element]:
    """The members of a group that are drawn: neither marked hidden nor in an ``mc:AlternateContent`` branch Excel passes over."""
    members: list[ET.Element] = []
    for child in child_elements(group):
        if local_name(child.tag) == "AlternateContent":
            members.extend(child_elements(mce_taken_branch(child, "excel")))
        else:
            members.append(child)
    return [
        member
        for member in members
        if local_name(member.tag) in DRAWING_OBJECTS and not object_hidden(member)
    ]


@dataclass(frozen=True)
class GroupPiece:
    """One member of a group that draws something, with the box it is drawn in, in the coordinates of the outermost group's children."""

    item: ET.Element
    box: Box
    members: tuple[GroupPiece, ...] = ()


def group_pieces(drawing: DrawingPart, group: ET.Element, *, group_filled: bool) -> list[GroupPiece]:
    """The members of a group that draw something, each in the box its own transform states, in the group's child coordinates.

    A member group is drawn where its own members are, its child
    coordinates (``chOff``/``chExt``) laid onto its own box (``off``/``ext``).
    A member whose transform states no box is not placed, and so not drawn.
    """
    pieces: list[GroupPiece] = []
    for member in shown_members(group):
        if local_name(member.tag) == "grpSp":
            frame = group_frame(member)
            filled = paint_drawn(first_child(member, "grpSpPr"), None, group_filled)
            inner = group_pieces(drawing, member, group_filled=filled) if frame is not None else []
            if frame is None or not inner:
                continue
            mapped = [map_piece(piece, frame) for piece in inner]
            pieces.append(GroupPiece(member, box_union([piece.box for piece in mapped]), tuple(mapped)))
        elif object_draws(drawing, member, group_filled=group_filled):
            box = transform_box(object_transform(member))
            if box is not None:
                pieces.append(GroupPiece(member, box))
    return pieces


def map_piece(piece: GroupPiece, frame: tuple[Box, Box]) -> GroupPiece:
    """A piece in a group's child coordinates moved into the coordinates the group's own box is in."""
    own, children = frame

    def mapped(box: Box) -> Box:
        fractions = box_fractions(box, children)
        width, height = own[2] - own[0], own[3] - own[1]
        return (
            own[0] + fractions[0] * width,
            own[1] + fractions[1] * height,
            own[0] + fractions[2] * width,
            own[1] + fractions[3] * height,
        )

    return GroupPiece(piece.item, mapped(piece.box), tuple(map_piece(member, frame) for member in piece.members))


def object_transform(item: ET.Element | None) -> ET.Element | None:
    """The transform stating where an object is drawn: a graphic frame's ``xdr:xfrm``, a group's ``grpSpPr/a:xfrm``, another's ``spPr/a:xfrm``."""
    kind = local_name(item.tag) if item is not None else ""
    if kind == "graphicFrame":
        return first_child(item, "xfrm")
    if kind == "grpSp":
        return first_child(first_child(item, "grpSpPr"), "xfrm")
    if kind in ("pic", "sp", "cxnSp"):
        return first_child(first_child(item, "spPr"), "xfrm")
    return None


def transform_box(transform: ET.Element | None, offset: str = "off", extent: str = "ext") -> Box | None:
    """The box a transform's ``off`` and ``ext`` (or ``chOff`` and ``chExt``) state, or None."""
    position = first_child(transform, offset)
    size = first_child(transform, extent)
    x = dml_coordinate_value(unqualified_attr(position, "x", ""))
    y = dml_coordinate_value(unqualified_attr(position, "y", ""))
    width = dml_positive_coordinate_value(unqualified_attr(size, "cx", ""))
    height = dml_positive_coordinate_value(unqualified_attr(size, "cy", ""))
    if x is None or y is None or width is None or height is None:
        return None
    return x, y, x + width, y + height


def group_frame(group: ET.Element) -> tuple[Box, Box] | None:
    """A group's own box and the box of its child coordinates, or None when the group states no box.

    A group stating no child coordinates places its members in its own box's
    coordinates; one whose child box has no width or height places none.
    """
    transform = object_transform(group)
    own = transform_box(transform)
    children = transform_box(transform, "chOff", "chExt") or own
    if own is None or children is None or children[2] <= children[0] or children[3] <= children[1]:
        return None
    return own, children


def box_union(boxes: list[Box]) -> Box:
    """The smallest box holding every box of ``boxes``."""
    return (
        min(box[0] for box in boxes),
        min(box[1] for box in boxes),
        max(box[2] for box in boxes),
        max(box[3] for box in boxes),
    )


def box_fractions(box: Box, frame: Box) -> Box:
    """Where ``box`` lies in ``frame``, as fractions of the frame's width and height."""
    width, height = frame[2] - frame[0], frame[3] - frame[1]
    return (
        (box[0] - frame[0]) / width,
        (box[1] - frame[1]) / height,
        (box[2] - frame[0]) / width,
        (box[3] - frame[1]) / height,
    )


def portion_rectangle(
    rectangle: tuple[int, int, int, int] | None,
    portion: Box | None,
) -> tuple[int, int, int, int] | None:
    """The part ``portion`` of an (x, y, width, height) rectangle, or the whole of it for None."""
    if rectangle is None or portion is None:
        return rectangle
    x, y, width, height = rectangle
    left, top = x + width * portion[0], y + height * portion[1]
    return round(left), round(top), round(width * (portion[2] - portion[0])), round(height * (portion[3] - portion[1]))


def anchor_rectangle(
    grid: SheetGrid,
    anchor: ET.Element,
    *,
    sized: bool = False,
) -> tuple[int, int, int, int] | None:
    """Where an anchor draws its object on ``grid``, as (x, y, width, height) EMUs from the sheet's corner, or None.

    With ``sized`` a two-cell anchor whose object states the size it is drawn
    at (:func:`stated_size`) is that size from its ``from`` marker, as
    LibreOffice draws it.
    """
    name = local_name(anchor.tag)
    size = stated_size(anchor) if sized else None
    if name == "absoluteAnchor":
        position = first_child(anchor, "pos")
        x = dml_coordinate_value(unqualified_attr(position, "x", ""))
        y = dml_coordinate_value(unqualified_attr(position, "y", ""))
        if x is None or y is None:
            return None
    else:
        start = marker_cell(first_child(anchor, "from"))
        if start is None:
            return None
        x = line_position(grid.columns, grid.default_column, start[0], start[2])
        y = line_position(grid.rows, grid.default_row, start[1], start[3])
    if size is not None:
        return x, y, size[0], size[1]
    if name == "twoCellAnchor":
        end = marker_cell(first_child(anchor, "to"))
        if end is None:
            return None
        right = line_position(grid.columns, grid.default_column, end[0], end[2])
        bottom = line_position(grid.rows, grid.default_row, end[1], end[3])
        return x, y, max(right - x, 0), max(bottom - y, 0)
    extent = first_child(anchor, "ext")
    width = dml_positive_coordinate_value(unqualified_attr(extent, "cx", ""))
    height = dml_positive_coordinate_value(unqualified_attr(extent, "cy", ""))
    return None if width is None or height is None else (x, y, width, height)


def line_position(sizes: dict[int, int], default: int, index: int, offset: int) -> int:
    """How far a point ``offset`` EMUs into column or row ``index`` lies from the sheet's edge, the offset kept inside it."""
    leading = index * default + sum(size - default for line, size in sizes.items() if line < index)
    return leading + min(max(offset, 0), sizes.get(index, default))


class SheetGrid:
    """The width of each column and the height of each row of one worksheet, in EMUs, as one application draws them.

    A column width is stored in characters of the default font's widest
    digit, padding included. Excel turns it into whole pixels of a digit
    :data:`MAXIMUM_DIGIT_WIDTH` wide, and a sheet stating no default width
    uses Excel's own, the base width and its padding rounded up to a
    multiple of eight pixels. Given ``digit_twips``, the digit width
    LibreOffice measures (:func:`libreoffice_digit_twips`), the grid is
    LibreOffice's instead: a width is that many digits, rounded to whole
    twips, so the same column is drawn some pixels wider or narrower; a
    sheet stating no default width uses ``baseColWidth`` digits and
    :data:`LIBREOFFICE_COLUMN_PADDING_TWIPS`, and one with no
    ``sheetFormatPr`` at all :data:`LIBREOFFICE_UNFORMATTED_DEFAULT_DIGITS`.
    Row heights are points; on a sheet stating no default row height Excel
    draws the rows that state none at
    :data:`~.excel_dom.DEFAULT_ROW_HEIGHT_POINTS` and LibreOffice at
    :data:`LIBREOFFICE_STANDARD_ROW_TWIPS`. Excel draws a row at the height
    it states. LibreOffice, given the workbook's ``formats``
    (:func:`cell_formats`), fits each row not marked ``customHeight`` to its
    content as it opens the file, whatever height it states: a row whose
    fonts fit the default height (:data:`LIBREOFFICE_LINE_TWIPS_PER_POINT`,
    :data:`LIBREOFFICE_ROW_FIT_SLACK_TWIPS`) and that wraps no text is drawn at that height, and a taller one at the height
    it states, which is the one an application fitted it to when it saved it;
    one stating none is drawn at a height that cannot be told
    (:meth:`rows_settled`). So is every row up to the last one the sheet
    lists, where the default font itself does not fit the default height.

    A hidden column or row takes no room. A sheet defaulting its rows to no
    height (``zeroHeight``) hides only the rows it does not list; a listed
    row stating no height of its own is drawn at the default row height.
    """

    def __init__(
        self,
        root: ET.Element | None,
        digit_twips: float | None = None,
        formats: CellFormats | None = None,
    ) -> None:
        properties = first_child(root, "sheetFormatPr")

        def width_size(characters: float) -> int:
            if digit_twips is None:
                return column_pixels(characters) * EMU_PER_PIXEL
            return twips_emu(round_half_up(characters * digit_twips))

        default_width = finite_float_text(unqualified_attr(properties, "defaultColWidth", None))
        base = xsd_unsigned_int_value(unqualified_attr(properties, "baseColWidth", "8"))
        base = 8 if base is None else base
        if default_width is not None:
            self.default_column = width_size(default_width)
        elif digit_twips is None:
            pixels = math.ceil((base * MAXIMUM_DIGIT_WIDTH + 5) / 8) * 8
            self.default_column = pixels * EMU_PER_PIXEL
        elif properties is None:
            self.default_column = width_size(LIBREOFFICE_UNFORMATTED_DEFAULT_DIGITS)
        else:
            twips = round_half_up(base * digit_twips + LIBREOFFICE_COLUMN_PADDING_TWIPS)
            self.default_column = twips_emu(twips)
        self.columns: dict[int, int] = {}
        for column in descendants(first_child(root, "cols"), "col"):
            first = xsd_unsigned_int_value(unqualified_attr(column, "min", ""))
            last = xsd_unsigned_int_value(unqualified_attr(column, "max", ""))
            if first is None or last is None or first < 1:
                continue
            width = finite_float_text(unqualified_attr(column, "width", None))
            size = (
                0
                if flag_on(column, "hidden")
                else width_size(width)
                if width is not None
                else self.default_column
            )
            for index in range(first - 1, min(last, EXCEL_MAX_COLUMN)):
                self.columns[index] = size
        height = finite_float_text(unqualified_attr(properties, "defaultRowHeight", None))
        if height is not None:
            shown_row = round(height * EMU_PER_POINT)
        elif digit_twips is None:
            shown_row = round(DEFAULT_ROW_HEIGHT_POINTS * EMU_PER_POINT)
        else:
            shown_row = twips_emu(LIBREOFFICE_STANDARD_ROW_TWIPS)
        self.default_row = 0 if flag_on(properties, "zeroHeight") else shown_row
        fitted_size = (
            shown_row / EMU_PER_POINT * TWIPS_PER_POINT + LIBREOFFICE_ROW_FIT_SLACK_TWIPS
        ) / LIBREOFFICE_LINE_TWIPS_PER_POINT
        self.rows: dict[int, int] = {}
        self.unsettled_rows: set[int] = set()
        self.unfit_through = -1
        for row in descendants(first_child(root, "sheetData"), "row"):
            number = xsd_unsigned_int_value(unqualified_attr(row, "r", ""))
            if number is None or number < 1:
                continue
            stated = finite_float_text(unqualified_attr(row, "ht", None))
            if flag_on(row, "hidden"):
                self.rows[number - 1] = 0
            elif formats is not None and digit_twips is not None and not flag_on(row, "customHeight"):
                largest, wraps = formats.row_content(row)
                if not wraps and largest <= fitted_size:
                    self.rows[number - 1] = shown_row
                elif stated is not None:
                    self.rows[number - 1] = round(stated * EMU_PER_POINT)
                else:
                    self.rows[number - 1] = shown_row
                    self.unsettled_rows.add(number - 1)
            elif stated is not None:
                self.rows[number - 1] = round(stated * EMU_PER_POINT)
            else:
                self.rows[number - 1] = shown_row
        if formats is not None and digit_twips is not None and formats.default_size > fitted_size:
            self.unfit_through = max(self.rows, default=-1)

    def rows_settled(self, first: int, last: int) -> bool:
        """Whether the application's height of every row from ``first`` to ``last``, zero-based, is known.

        LibreOffice fits a row stating no height of its own to content
        taller than the default height at a height that cannot be told here
        (:class:`SheetGrid`); a size laid out over such a row ends where it
        cannot be told either.
        """
        return not any(
            index in self.unsettled_rows or (index <= self.unfit_through and index not in self.rows)
            for index in range(first, last + 1)
        )

    def column_cells(self, start: int, distance: int, kind: str, *, stated: bool) -> set[int]:
        """The zero-based columns a corner ``distance`` EMUs right of column ``start``'s edge counts as in."""
        return corner_cells(
            self.columns, self.default_column, EXCEL_MAX_COLUMN, start, distance, kind, stated=stated
        )

    def row_cells(self, start: int, distance: int, kind: str, *, stated: bool) -> set[int]:
        """The zero-based rows a corner ``distance`` EMUs below row ``start``'s edge counts as in."""
        return corner_cells(
            self.rows, self.default_row, EXCEL_MAX_ROW, start, distance, kind, stated=stated
        )


def column_pixels(width: float) -> int:
    """The whole pixels a column of ``width`` characters, padding included, is drawn in."""
    return int(((256 * width + int(128 / MAXIMUM_DIGIT_WIDTH)) / 256) * MAXIMUM_DIGIT_WIDTH)


def twips_emu(twips: int) -> int:
    """A length in whole twips, in EMUs."""
    return twips * round(EMU_PER_POINT / TWIPS_PER_POINT)


def round_half_up(value: float) -> int:
    """``value`` rounded to a whole number, halves up, as LibreOffice rounds lengths."""
    return math.floor(value + 0.5)


def libreoffice_digit_twips(doc: OpenXmlPackage) -> float:
    """The width LibreOffice measures the widest digit of a workbook's default font at, in twips.

    The default font is the one of the Normal cell style (``builtinId`` 0),
    or the first font when the workbook names no Normal style; a font
    stating no name is Arial and one stating no size 11 pt to LibreOffice.
    The width is the size times :data:`LIBREOFFICE_DIGIT_TWIPS_PER_POINT`
    (or :data:`LIBREOFFICE_FALLBACK_DIGIT_TWIPS_PER_POINT`), rounded to whole
    twips, and :data:`LIBREOFFICE_UNSTYLED_DIGIT_TWIPS` in a workbook
    stating no font.
    """
    font = default_font(doc)
    if font is None:
        return LIBREOFFICE_UNSTYLED_DIGIT_TWIPS
    name = unqualified_attr(first_child(font, "name"), "val", "") or "Arial"
    per_point = LIBREOFFICE_DIGIT_TWIPS_PER_POINT.get(
        name.strip().casefold(), LIBREOFFICE_FALLBACK_DIGIT_TWIPS_PER_POINT
    )
    return round_half_up(font_size(font) * per_point)


def default_font(doc: OpenXmlPackage) -> ET.Element | None:
    """The workbook's default font: the Normal cell style's (``builtinId`` 0), else the first one; None when it states none."""
    styles = doc.xml("xl/styles.xml")
    fonts = child_elements(first_child(styles, "fonts"), "font")
    style_formats = child_elements(first_child(styles, "cellStyleXfs"), "xf")
    font_id: int | None = 0
    for style in child_elements(first_child(styles, "cellStyles"), "cellStyle"):
        if unqualified_attr(style, "builtinId", "") == "0":
            index = xsd_unsigned_int_value(unqualified_attr(style, "xfId", ""))
            if index is not None and index < len(style_formats):
                font_id = xsd_unsigned_int_value(unqualified_attr(style_formats[index], "fontId", "0"))
            break
    return None if font_id is None or font_id >= len(fonts) else fonts[font_id]


def sheet_grids(doc: OpenXmlPackage, sheet_path: str) -> tuple[SheetGrid, SheetGrid]:
    """One worksheet's grid as Excel draws it and as LibreOffice draws it (:class:`SheetGrid`)."""
    root = doc.xml(sheet_path)
    return SheetGrid(root), SheetGrid(root, libreoffice_digit_twips(doc), cell_formats(doc))


LIBREOFFICE_LINE_TWIPS_PER_POINT = 25
"""How tall LibreOffice fits a line of text, in twips per point of its font size: 1.25 times the size."""

LIBREOFFICE_ROW_FIT_SLACK_TWIPS = 10
"""How much taller than the default row height a row's tallest line may be with LibreOffice still
drawing the row at the default height when it fits it to its content.

So an 11 pt font fits the 15 pt rows of Excel's Calibri, the 14.25 pt ones of its 等线 and the 13.5 pt
ones of its 宋体, and a 10 pt font the 12.75 pt rows of its Arial; a 12 pt or a 16 pt font in a 15 pt
row, or an 11 pt one on a sheet stating no default row height, makes LibreOffice fit the row taller."""


@dataclass(frozen=True)
class CellFormats:
    """What a workbook's cell formats tell about the height LibreOffice fits a row to.

    ``sizes`` is the size, in points, of the font of each cell format
    (``cellXfs``), ``wraps`` whether it wraps text, and ``default_size`` the
    size of the workbook's default font.
    """

    sizes: tuple[float, ...]
    wraps: tuple[bool, ...]
    default_size: float

    def row_content(self, row: ET.Element) -> tuple[float, bool]:
        """The largest font one row's cells are formatted in, empty cells and the row's own format included,
        and whether a cell holding a value wraps its text."""
        largest = self.default_size
        wraps = False
        indices = [(cell, self.format_index(cell)) for cell in child_elements(row, "c")]
        if flag_on(row, "customFormat"):
            indices.append((None, self.format_index(row)))
        for cell, index in indices:
            if index < len(self.sizes):
                largest = max(largest, self.sizes[index])
                wraps = wraps or (
                    cell is not None
                    and self.wraps[index]
                    and (first_child(cell, "v") is not None or first_child(cell, "is") is not None)
                )
        return largest, wraps

    @staticmethod
    def format_index(element: ET.Element) -> int:
        """The cell format a cell or a row states (``s``), 0 when it states none."""
        index = xsd_unsigned_int_value(unqualified_attr(element, "s", "0"))
        return 0 if index is None else index


def cell_formats(doc: OpenXmlPackage) -> CellFormats:
    """The workbook's cell formats as :class:`CellFormats` reads them; a font stating no size is 11 pt."""
    styles = doc.xml("xl/styles.xml")
    fonts = [font_size(font) for font in child_elements(first_child(styles, "fonts"), "font")]
    default = default_font(doc)
    default_size = font_size(default) if default is not None else 11.0
    sizes: list[float] = []
    wraps: list[bool] = []
    for style in child_elements(first_child(styles, "cellXfs"), "xf"):
        font_id = xsd_unsigned_int_value(unqualified_attr(style, "fontId", "0"))
        sizes.append(fonts[font_id] if font_id is not None and font_id < len(fonts) else default_size)
        wraps.append(flag_on(first_child(style, "alignment"), "wrapText"))
    return CellFormats(tuple(sizes), tuple(wraps), default_size)


def font_size(font: ET.Element) -> float:
    """The size one font states, in points, or 11 when it states none."""
    size = finite_float_text(unqualified_attr(first_child(font, "sz"), "val", None))
    return 11.0 if size is None or size <= 0 else size


def flag_on(element: ET.Element | None, name: str) -> bool:
    """Whether a SpreadsheetML boolean attribute is stated and true."""
    return unqualified_attr(element, name, "").strip().lower() in ("1", "true")


def corner_cells(
    sizes: dict[int, int],
    default: int,
    limit: int,
    start: int,
    distance: int,
    kind: str,
    *,
    stated: bool,
) -> set[int]:
    """The cells along one axis that one corner of an object counts as in.

    The corner lies ``distance`` past the leading edge of cell ``start``.
    A marker's offset (``stated``) is a position inside its own cell, and
    one reaching the cell's far edge puts the corner on that edge, which is
    how LibreOffice reads it. LibreOffice measures offsets against its own
    column widths, which differ from Excel's, and writes a corner on a
    gridline as the cell before it with an offset that can run past the
    edge Excel draws. A size laid out from a corner instead carries on into
    the cells after it.

    A corner within a pixel of a gridline is on it, since the screen draws
    no difference and LibreOffice keeps positions in hundredths of a
    millimetre. A ``from`` corner on a gridline starts in the cell after it,
    as a marker with no offset does. A ``to`` corner on one ends the object
    where two cells meet, and answers for both: the marker names the cell
    after, which is how Excel writes a corner snapped to the grid, and the
    object covers the cell before up to its far edge. A hidden cell takes no
    room, so a gridline borders the nearest cells that are shown.
    """
    index = start
    remaining = max(distance, 0)
    size = sizes.get(index, default)
    if stated:
        remaining = min(remaining, size)
    else:
        while index < limit - 1 and remaining >= size:
            remaining -= size
            index += 1
            size = sizes.get(index, default)
    if size - remaining < EMU_PER_PIXEL:
        after = index + 1
        while after < limit - 1 and sizes.get(after, default) == 0:
            after += 1
        after = min(after, limit - 1)
        return {after} if kind == "from" else {index, after}
    if kind == "to" and remaining < EMU_PER_PIXEL and index > 0:
        before = index - 1
        while before > 0 and sizes.get(before, default) == 0:
            before -= 1
        return {before, index}
    return {index}


def marker_cell(marker: ET.Element | None) -> tuple[int, int, int, int] | None:
    """A ``from`` or ``to`` marker as its zero-based column and row and its EMU offsets."""
    if marker is None:
        return None
    column = xsd_unsigned_int_value(text_of_xml(first_child(marker, "col")))
    row = xsd_unsigned_int_value(text_of_xml(first_child(marker, "row")))
    if column is None or row is None:
        return None
    column_offset = dml_coordinate_value(text_of_xml(first_child(marker, "colOff")) or "0")
    row_offset = dml_coordinate_value(text_of_xml(first_child(marker, "rowOff")) or "0")
    return column, row, column_offset or 0, row_offset or 0


def anchor_cells(
    grid: SheetGrid,
    anchor: ET.Element,
    kind: str,
    *,
    sized: bool = False,
) -> set[tuple[int, int]]:
    """The zero-based cells one corner of an anchored object counts as in.

    ``kind`` is ``from`` for the top-left corner and ``to`` for the
    bottom-right. A two-cell anchor states both, each as a cell and an
    offset into it. A one-cell anchor states its top-left cell and its
    size, which is what openpyxl writes for every chart and picture, and an
    absolute anchor states a position and a size from the sheet's corner;
    for those the corner is found by laying the size out over the sheet's
    column widths and row heights. With ``sized`` a two-cell anchor whose
    object states the size it is drawn at (:func:`stated_size`) ends where
    that size laid out from its ``from`` marker reaches, as LibreOffice draws
    it. :func:`corner_cells` says which cells a corner on a gridline counts
    as in. A size laid out over a row whose height cannot be told
    (:meth:`SheetGrid.rows_settled`) reaches no cell.
    """
    size = stated_size(anchor) if sized and kind == "to" else None
    stated = marker_cell(first_child(anchor, kind)) if size is None else None
    if stated is not None:
        column, row, column_offset, row_offset = stated
        columns = grid.column_cells(column, column_offset, kind, stated=True)
        rows = grid.row_cells(row, row_offset, kind, stated=True)
        return {(each_column, each_row) for each_column in columns for each_row in rows}
    name = local_name(anchor.tag)
    if name == "oneCellAnchor" or (name == "twoCellAnchor" and size is not None):
        start = marker_cell(first_child(anchor, "from"))
    elif name == "absoluteAnchor":
        position = first_child(anchor, "pos")
        x = dml_coordinate_value(unqualified_attr(position, "x", ""))
        y = dml_coordinate_value(unqualified_attr(position, "y", ""))
        start = None if x is None or y is None or x < 0 or y < 0 else (0, 0, x, y)
    else:
        return set()
    if start is None:
        return set()
    column, row, column_offset, row_offset = start
    width = height = 0
    if kind == "to":
        if size is None:
            extent = first_child(anchor, "ext")
            stated_width = dml_positive_coordinate_value(unqualified_attr(extent, "cx", ""))
            stated_height = dml_positive_coordinate_value(unqualified_attr(extent, "cy", ""))
            if stated_width is None or stated_height is None:
                return set()
            size = (stated_width, stated_height)
        width, height = size
    if name != "absoluteAnchor":
        # The start marker's own offset lies inside its cell, like any marker's.
        column_offset = min(max(column_offset, 0), grid.columns.get(column, grid.default_column))
        row_offset = min(max(row_offset, 0), grid.rows.get(row, grid.default_row))
    columns = grid.column_cells(column, column_offset + width, kind, stated=False)
    rows = grid.row_cells(row, row_offset + height, kind, stated=False)
    if not grid.rows_settled(row, max(rows)):
        return set()
    return {(each_column, each_row) for each_column in columns for each_row in rows}


def portion_cells(
    grid: SheetGrid,
    anchor: ET.Element,
    portion: Box,
    kind: str,
    *,
    sized: bool = False,
) -> set[tuple[int, int]]:
    """The zero-based cells one corner of an object drawn in ``portion`` of its anchor's rectangle counts as in.

    The rectangle is where the anchor draws on ``grid`` (:func:`anchor_rectangle`,
    ``sized`` as there), and the corner is laid out from the sheet's corner
    over its column widths and row heights (:func:`corner_cells`). An
    anchor drawn over a row whose height cannot be told
    (:meth:`SheetGrid.rows_settled`) places the corner in no cell.
    """
    rectangle = anchor_rectangle(grid, anchor, sized=sized)
    if rectangle is None:
        return set()
    x, y, width, height = rectangle
    across, down = (portion[0], portion[1]) if kind == "from" else (portion[2], portion[3])
    columns = grid.column_cells(0, round(x + width * across), kind, stated=False)
    rows = grid.row_cells(0, round(y + height * down), kind, stated=False)
    first = min(grid.row_cells(0, y, "from", stated=False))
    last = max(grid.row_cells(0, y + height, "to", stated=False))
    if not grid.rows_settled(first, last):
        return set()
    return {(each_column, each_row) for each_column in columns for each_row in rows}


def object_cells(grid: SheetGrid, placed: PlacedObject, kind: str, *, sized: bool = False) -> set[tuple[int, int]]:
    """The zero-based cells one corner of a placed object counts as in (:func:`anchor_cells`, :func:`portion_cells`)."""
    if placed.portion is None:
        return anchor_cells(grid, placed.anchor, kind, sized=sized)
    return portion_cells(grid, placed.anchor, placed.portion, kind, sized=sized)


SIZED_ANCHOR_EDITS = ("oneCell", "absolute")
"""The ``editAs`` values of a two-cell anchor whose object LibreOffice draws at
the size the object states rather than to the ``to`` marker."""


def stated_size(anchor: ET.Element) -> tuple[int, int] | None:
    """The size LibreOffice draws a two-cell anchor's object at, in EMUs, or None when it draws the markers.

    A two-cell anchor marked ``editAs`` oneCell or absolute -- the form
    LibreOffice writes for every object it saves -- is drawn by LibreOffice
    at the size its object states, from the ``from`` marker: a graphic
    frame's ``xdr:xfrm``, a picture's, shape's or connector's ``a:xfrm`` of
    its ``spPr``, a group's of its ``grpSpPr``. Excel draws every two-cell
    anchor to its ``to`` marker. An object stating no size, which is how
    ``openpyxl`` writes a chart's frame, is drawn to the markers by both.
    """
    if local_name(anchor.tag) != "twoCellAnchor" or (
        unqualified_attr(anchor, "editAs", "") not in SIZED_ANCHOR_EDITS
    ):
        return None
    extent = first_child(object_transform(anchored_object(anchor)), "ext")
    width = dml_positive_coordinate_value(unqualified_attr(extent, "cx", ""))
    height = dml_positive_coordinate_value(unqualified_attr(extent, "cy", ""))
    return (width, height) if width and height else None


def selected_corner_cells(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    kind: str,
) -> list[tuple[set[tuple[int, int]], set[tuple[int, int]]]]:
    """The cells one corner of each object a rule speaks about counts as in, zero-based, as Excel and as LibreOffice draw it.

    LibreOffice lays the columns out wider or narrower than Excel
    (:func:`sheet_grids`), so an object placed by a size -- a one-cell or an
    absolute anchor, or a two-cell anchor whose object LibreOffice draws at
    the size it states (:func:`stated_size`) -- can reach other cells in
    each, and a two-cell anchor's offset can put a corner on a gridline in
    one and not the other. A rule reads the corner where both put it. An
    object is read where it is drawn (:func:`selected_drawing_objects`): a group
    where its members that draw something are.
    """
    sheet_path = excel_selected_sheet_path(doc, text_value(rule, "sheet"))
    if sheet_path is None:
        return []
    excel, libreoffice = sheet_grids(doc, sheet_path)
    return [
        (object_cells(excel, placed, kind), object_cells(libreoffice, placed, kind, sized=True))
        for placed in selected_drawing_objects(doc, rule)
    ]


def check_excel_drawing_position(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    anchor_kind: str,
) -> bool:
    """Check the exact one-based cell one corner of a drawing object sits in.

    The corner is in the cell when Excel and LibreOffice both put it there
    (:func:`selected_corner_cells`); an object they draw with the corner in
    different cells has none.
    """
    expected_col, expected_row = excel_cell_coordinates(
        text_value(rule, "expected_cell")
    )
    if expected_col <= 0 or expected_row <= 0:
        return False
    return any(
        (expected_col - 1, expected_row - 1) in excel & libreoffice
        for excel, libreoffice in selected_corner_cells(doc, rule, anchor_kind)
    )


def check_excel_drawing_start_row(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the one-based row where a worksheet drawing starts.

    The row is one Excel and LibreOffice both start the object in
    (:func:`selected_corner_cells`), whatever column each starts it in.
    """
    expected = rule.params.get("expected_row")
    if not isinstance(expected, int) or isinstance(expected, bool):
        return False
    compare_kind = comparison_if_allowed(
        rule,
        "row_comparison",
        (
            Compare.EQUALS,
            Compare.NOT_EQUALS,
            Compare.LESS_THAN,
            Compare.LESS_OR_EQUAL,
            Compare.GREATER_THAN,
            Compare.GREATER_OR_EQUAL,
        ),
    )
    if compare_kind is None:
        return False
    return any(
        compare_number(row + 1, expected, compare_kind, 0)
        for excel, libreoffice in selected_corner_cells(doc, rule, "from")
        for row in {row for _col, row in excel} & {row for _col, row in libreoffice}
    )


def check_excel_hyperlink(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check one worksheet hyperlink and its own target.

    A cell links either through the sheet's ``hyperlinks`` list or by
    computing a ``HYPERLINK()`` formula, which Excel and LibreOffice follow
    the same way when the cell is clicked. A relationship target starting
    with ``#``, which is how openpyxl writes a link to a cell of this
    workbook, opens that place rather than an outside address.

    With ``address`` stated, every cell of it has to open the target, through
    a ``hyperlink`` whose range reaches it or a formula of its own; a cell
    inside a merged range is clicked as the range's top-left cell, so a link
    there covers the whole range.

    ``expected_present`` false asks for Remove Hyperlink (see
    :func:`hyperlinks_removed`), which takes the link away and leaves the
    cell's text: given the seed, the file the submission started from, every
    cell a link the rule names covered there has to hold what it held (see
    :func:`excel_cell_kept`), so wiping the cells does not pass.
    """
    sheet_path = excel_selected_sheet_path(doc, text_value(rule, "sheet"))
    expected_target = text_value(rule, "expected_target")
    expected_address = text_value(rule, "address")
    expected = rule.boolean("expected_present", default=True)
    if sheet_path is None or expected is None:
        return False
    if not expected:
        return hyperlinks_removed(doc, rule, sheet_path) and link_cells_kept(doc, rule, context)
    if not expected_target:
        return False
    relationships = doc.rels(sheet_path)
    references = [
        unqualified_attr(hyperlink, "ref", "")
        for hyperlink in descendants(doc.xml(sheet_path), "hyperlink")
        if hyperlink_goes_to(doc, hyperlink, relationships, expected_target)
    ]
    sheet_name = next(iter(excel_selected_sheet_names(doc, text_value(rule, "sheet"))), "")

    def formula_links(address: str) -> bool:
        target = formula_hyperlink_target(doc, sheet_name, address)
        return bool(target) and link_target_matches(doc, target, expected_target)

    if not expected_address:
        return bool(references) or any(
            formula_links(address) for address in doc.excel_cell_index(sheet_name)
        )
    cells = excel_expand_refs(expected_address)
    merges = merged_areas(doc, sheet_name)
    return bool(cells) and all(
        any(excel_sqref_contains(reference, clicked) for reference in references)
        or formula_links(clicked)
        for clicked in (merge_anchor(merges, address) for address in cells)
    )


def merge_anchor(merges: list[tuple[int, int, int, int]], address: str) -> str:
    """The cell a click on ``address`` lands on: the top-left of a merged range holding it, else itself."""
    column, row = excel_cell_coordinates(address)
    return next(
        (
            excel_address_from_coordinates(first_column, first_row)
            for first_column, first_row, last_column, last_row in merges
            if first_column <= column <= last_column and first_row <= row <= last_row
        ),
        address,
    )


def hyperlink_goes_to(
    doc: OpenXmlPackage,
    hyperlink: ET.Element,
    relationships: dict[str, dict[str, str]],
    expected_target: str,
) -> bool:
    """Whether one worksheet ``hyperlink`` goes to the target a task names.

    A link with a relationship opens the relationship's target, with its
    ``location`` as the place inside it; one without opens ``location`` in
    this workbook. A relationship opening this workbook's own file, which is
    how LibreOffice saves a link to a place in it, goes to its
    percent-encoded ``location`` in this workbook
    (:func:`~.cell.link_opens_this_workbook`).
    """
    relationship = relationships.get(ns_attr(hyperlink, REL_NS, "id", ""))
    location = unqualified_attr(hyperlink, "location", "")
    if relationship:
        target = relationship.get("target", "")
        if location and link_opens_this_workbook(doc, target):
            return location_matches(doc, unquote(location), expected_target)
        return link_target_matches(doc, target, expected_target) or bool(
            location and link_target_matches(doc, f"{target}#{location}", expected_target)
        )
    return bool(location) and location_matches(doc, location, expected_target)


def hyperlinks_removed(doc: OpenXmlPackage, rule: RuleDefinition, sheet_path: str) -> bool:
    """Whether the hyperlinks a rule names are gone from a worksheet: Remove Hyperlink.

    ``address`` names the cells that may carry none, any cell of it counting,
    and the whole worksheet when it is omitted; ``expected_target`` narrows
    that to the links going there, so one link can be removed and others
    kept (see :func:`named_links`). An address that reads as no cells answers
    nothing.
    """
    links = named_links(doc, rule, sheet_path)
    return links is not None and not links


def named_links(doc: OpenXmlPackage, rule: RuleDefinition, sheet_path: str) -> list[str] | None:
    """The cells of a worksheet carrying a link the rule names, as references, or None.

    A worksheet ``hyperlink`` whose range reaches one of the ``address``
    cells makes that range clickable, and is listed by its ``ref``; so does a
    ``HYPERLINK`` call anywhere in a cell's formula, since the cell then shows
    the link whenever that call gives the result. With ``expected_target``
    only the links going there are listed. None when ``address`` reads as no
    cells.
    """
    stated = text_value(rule, "address")
    cells = excel_expand_refs(stated) if stated else []
    if stated and (
        not cells or any(min(excel_cell_coordinates(address)) <= 0 for address in cells)
    ):
        return None
    target = text_value(rule, "expected_target")
    relationships = doc.rels(sheet_path)
    links: list[str] = []
    for hyperlink in descendants(doc.xml(sheet_path), "hyperlink"):
        reference = unqualified_attr(hyperlink, "ref", "")
        if cells and not any(excel_sqref_contains(reference, address) for address in cells):
            continue
        if not target or hyperlink_goes_to(doc, hyperlink, relationships, target):
            links.append(reference)
    sheet_name = next(iter(excel_selected_sheet_names(doc, text_value(rule, "sheet"))), "")
    for address in cells or list(doc.excel_cell_index(sheet_name)):
        if target:
            if link_target_matches(doc, formula_hyperlink_target(doc, sheet_name, address), target):
                links.append(address)
        elif any(
            call.name == "HYPERLINK"
            for call in excel_formula_calls(doc.excel_formula_text(sheet_name, address))
        ):
            links.append(address)
    return links


def link_cells_kept(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None) -> bool:
    """Whether every cell a link the rule names covered in the seed still holds its seed value.

    Without the seed, or when the seed lacks the worksheet, there is nothing
    to hold the cells against and nothing is asked of them.
    """
    seed = context.seed_document() if context is not None else None
    seed_path = excel_selected_sheet_path(seed, text_value(rule, "sheet")) if seed is not None else None
    if seed is None or seed_path is None:
        return True
    seed_name = next(iter(excel_selected_sheet_names(seed, text_value(rule, "sheet"))), "")
    sheet_name = next(iter(excel_selected_sheet_names(doc, text_value(rule, "sheet"))), "")
    return all(
        excel_cell_kept(seed, doc, sheet_name, address, seed_name)
        for reference in named_links(seed, rule, seed_path) or []
        for address in excel_expand_refs(reference)
    )


def formula_hyperlink_target(doc: OpenXmlPackage, sheet: str, address: str) -> str:
    """Where a cell computing ``HYPERLINK()`` links to, or "" when it computes none.

    The link is the formula's own result only when ``HYPERLINK`` is its
    outermost call. Its first argument is read when it is a text literal or
    a single cell holding the address; anything else would need the formula
    evaluated.
    """
    formula = doc.excel_formula_text(sheet, address).lstrip("=")
    calls = excel_formula_calls(formula)
    call = calls[0] if calls else None
    if (
        call is None
        or call.name != "HYPERLINK"
        or not call.arguments
        or formula[: call.start].strip()
        or formula[call.end :].strip()
    ):
        return ""
    argument = call.arguments[0]
    literal = re.fullmatch(r'"((?:[^"]|"")*)"', argument)
    if literal is not None:
        return literal.group(1).replace('""', '"')
    if re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+", argument):
        return doc.excel_cell_raw_text(sheet, argument.replace("$", "").upper())
    return ""


def link_target_matches(doc: OpenXmlPackage, target: str, expected: str) -> bool:
    """Whether a link target is the one a task names.

    A target starting with ``#`` is a place in this workbook; any other is
    an address opened outside it.
    """
    if target.startswith("#"):
        return location_matches(doc, target[1:], expected)
    return urls_match(target, expected)


def location_matches(doc: OpenXmlPackage, location: str, expected: str) -> bool:
    """Whether a place in this workbook is the one a task names.

    A task naming a cell or a range asks for that exact reference; one
    naming only a sheet asks for a link to that sheet, whichever cell it
    opens at, and one naming a defined name asks for that name. A sheet
    followed by a bare ``!`` names that worksheet alone, and so does the
    name of one of the workbook's sheets spelled like a cell (``Q1``,
    ``FY24``), which is read as the sheet before it is read as a cell.
    """
    wanted = expected.strip().lstrip("#")
    stated = location.strip().lstrip("#")
    sheet_only = wanted.endswith("!") or norm_key(wanted.strip("'")) in {
        norm_key(name) for name in doc.excel_sheet_names()
    }
    wanted = wanted.removesuffix("!")
    if not wanted or not stated:
        return False
    if not sheet_only and (
        "!" in wanted or re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?", wanted)
    ):
        return excel_references_match(stated, wanted)
    sheet = excel_reference_sheet(stated)
    return norm_key(sheet or stated) == norm_key(wanted.strip("'"))


def visible_elements(root: ET.Element | None) -> Iterator[ET.Element]:
    """Every element of a drawing part in document order, hidden objects left out.

    An object marked hidden takes everything inside it along, so a shape in
    a hidden group is not drawn either.
    """
    stack = [root] if root is not None else []
    while stack:
        element = stack.pop()
        if local_name(element.tag) in DRAWING_OBJECTS and object_hidden(element):
            continue
        yield element
        stack.extend(reversed(list(element)))


def selected_shapes(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element]:
    """The visible shapes and connectors a rule speaks about.

    ``shape_name`` names a shape, or a group, which then stands for every
    shape inside it.
    """
    name = text_value(rule, "shape_name")
    found: list[ET.Element] = []
    for path in drawing_parts(doc, text_value(rule, "sheet")):
        for anchor in drawing_anchors(doc.xml(path)):
            item = anchored_object(anchor)
            if item is None or object_hidden(item):
                continue
            whole = object_named(item, name)
            found.extend(
                element
                for element in visible_elements(item)
                if local_name(element.tag) in PAINTED_OBJECTS
                and (whole or object_named(element, name))
            )
    return found


def stated_paint(holder: ET.Element | None) -> tuple[bool, ET.Element | None]:
    """Whether an element states a fill, and the colour it paints when that fill is solid."""
    for child in child_elements(holder):
        name = local_name(child.tag)
        if name in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            return True, first_color(child) if name == "solidFill" else None
    return False, None


def first_color(holder: ET.Element | None) -> ET.Element | None:
    """The colour element a fill or a style reference states."""
    return next(
        (
            child
            for child in child_elements(holder)
            if local_name(child.tag) in ("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr")
        ),
        None,
    )


def check_excel_note(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check a worksheet note's text and optional VML presentation.

    ``address`` names the cell the note has to be on: a note on another cell
    is not the one the task asks for. The note says what its ``text`` child
    holds, read as a cell's rich text is; the rest of a ``comment`` is
    bookkeeping, such as the anchor numbers LibreOffice writes into its
    ``mc:AlternateContent``.

    Whether the note is shown (:func:`note_shown`) is read from both places
    an application looks.
    """
    sheet_path = excel_selected_sheet_path(doc, text_value(rule, "sheet"))
    expected_text = text_value(rule, "expected_text")
    wanted_address = norm_key(excel_ref_key(text_value(rule, "address")))
    if sheet_path is None or not expected_text:
        return False
    comment_paths = excel_direct_relationship_paths(doc, sheet_path, "comments")
    matching_refs = {
        norm_key(unqualified_attr(comment, "ref", ""))
        for path in comment_paths
        for comment in descendants(doc.xml(path), "comment")
        if text_matches(doc._excel_string_item_text(first_child(comment, "text")), expected_text)
        and (not wanted_address or norm_key(excel_ref_key(unqualified_attr(comment, "ref", ""))) == wanted_address)
    }
    if not matching_refs:
        return False
    expected_color = text_value(rule, "expected_color")
    expected_visible = rule.params.get("expected_visible")
    if not expected_color and expected_visible is None:
        return True
    vml_paths = excel_sheet_drawing_paths(doc, sheet_path, "legacyDrawing")
    for path in vml_paths:
        root = doc.xml(path)
        for shape in descendants(root, "shape"):
            client_data = first_descendant(shape, "ClientData")
            row = xsd_unsigned_int_value(
                text_of_xml(first_child(client_data, "Row"))
            )
            column = xsd_unsigned_int_value(
                text_of_xml(first_child(client_data, "Column"))
            )
            if row is None or column is None or norm_key(
                excel_address_from_coordinates(column + 1, row + 1)
            ) not in matching_refs:
                continue
            fill = unqualified_attr(shape, "fillcolor", "") or unqualified_attr(
                first_descendant(shape, "fill"), "color", ""
            )
            if expected_color and not compare_color(fill, expected_color):
                continue
            if type(expected_visible) is bool and note_shown(shape, client_data) is not expected_visible:
                continue
            return True
    return False


def note_shown(shape: ET.Element, client_data: ET.Element | None) -> bool | None:
    """Whether a note's box is shown on the sheet, or None when Excel and LibreOffice disagree.

    Excel shows the box when its ``x:ClientData`` holds ``x:Visible``, and
    LibreOffice when the shape's style does not set ``visibility:hidden``;
    Excel and LibreOffice write both, a shown note with ``x:Visible`` and a
    hidden one with ``visibility:hidden``, as ``openpyxl`` writes every note.
    A note stating one and not the other is shown by one application alone.
    """
    declarations = {
        name.strip().lower(): value.strip().lower()
        for name, _colon, value in (
            part.partition(":") for part in unqualified_attr(shape, "style", "").split(";")
        )
    }
    excel = first_child(client_data, "Visible") is not None
    libreoffice = declarations.get("visibility") != "hidden"
    return excel if excel == libreoffice else None


# ---------------------------------------------------------------------------
# Pictures
# ---------------------------------------------------------------------------

def group_pictures(group: ET.Element) -> Iterator[ET.Element]:
    """The pictures one group draws, through the groups inside it.

    A member marked hidden is not drawn, and neither is anything inside a
    hidden group.
    """
    for member in child_elements(group):
        kind = local_name(member.tag)
        if kind not in ("pic", "grpSp") or object_hidden_itself(member):
            continue
        if kind == "pic":
            yield member
        else:
            yield from group_pictures(member)


def object_hidden_itself(item: ET.Element) -> bool:
    """Whether a drawing object's own non-visual properties mark it hidden.

    :func:`object_hidden` reads the first ``cNvPr`` below an object, which for
    a group is its own; a picture inside it has its own as well, and this
    reads only that one.
    """
    properties = next(
        (
            element
            for holder in child_elements(item)
            if local_name(holder.tag) in ("nvPicPr", "nvGrpSpPr")
            for element in child_elements(holder, "cNvPr")
        ),
        None,
    )
    return unqualified_attr(properties, "hidden", "").strip().lower() in ("1", "true")


def picture_image_path(doc: OpenXmlPackage, drawing_path: str, picture: ET.Element) -> str | None:
    """The package part one picture draws, "" for a linked image, None for none.

    A picture draws the image its ``a:blip`` embeds, which has to be a part
    of this package, or the file it links to outside it.
    """
    blip = first_child(first_child(picture, "blipFill"), "blip", ns=DRAWINGML_NS)
    relationships = doc.rels(drawing_path)
    embedded = relationships.get(ns_attr(blip, REL_NS, "embed", ""))
    if embedded and embedded.get("mode", "").lower() != "external" and doc.has(embedded["path"]):
        return embedded["path"]
    linked = relationships.get(ns_attr(blip, REL_NS, "link", ""))
    return "" if linked else None


def sheet_pictures(doc: OpenXmlPackage, sheet: str) -> list[tuple[ET.Element, str]]:
    """Every picture one worksheet's drawings show, with the part each draws.

    A picture is an ``xdr:pic`` an anchor places, directly or inside a group,
    that draws an image (see :func:`picture_image_path`); a hidden one is not
    shown.
    """
    found: list[tuple[ET.Element, str]] = []
    for path in drawing_parts(doc, sheet):
        for anchor in drawing_anchors(doc.xml(path)):
            item = anchored_object(anchor)
            if item is None or object_hidden_itself(item):
                continue
            kind = local_name(item.tag)
            pictures = [item] if kind == "pic" else list(group_pictures(item)) if kind == "grpSp" else []
            for picture in pictures:
                image = picture_image_path(doc, path, picture)
                if image is not None:
                    found.append((picture, image))
    return found


def picture_is_file(doc: OpenXmlPackage, sources: tuple[bytes, ...], image: str) -> bool:
    """Whether one picture shows the image file a task names.

    ``sources`` are the contents that file can have: the file the task ships,
    or what its seed holds as that file. The picture has to draw one of them
    (see :func:`same_image`); the name of the part inside the package is not
    compared, since Excel and LibreOffice rename it to ``imageN`` when they
    save, and neither are the picture's own labels, which any picture can be
    given.
    """
    return bool(image) and any(same_image(doc.read_bytes(image), source) for source in sources)


def same_image(stored: bytes, source: bytes) -> bool:
    """Whether an image stored in the package draws the image file a task ships.

    The same bytes do. A writer may also re-encode the file as it embeds it --
    openpyxl stores a BMP as a PNG -- so when the bytes differ and Pillow is
    importable, two images decoding to the same size and the same pixels are
    the same image too. Without Pillow only the bytes are compared.
    """
    if stored == source:
        return True
    if PillowImage is None:
        return False
    try:
        with PillowImage.open(io.BytesIO(stored)) as one, PillowImage.open(io.BytesIO(source)) as other:
            return one.size == other.size and one.convert("RGBA").tobytes() == other.convert("RGBA").tobytes()
    except (OSError, ValueError, PillowImage.DecompressionBombError):
        return False


def check_excel_sheet_picture(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the pictures a worksheet shows, optionally one image file and how many times.

    ``source_file`` names the image file the picture shows (see
    :func:`picture_is_file`) and ``expected_count`` how many pictures, of that
    file when one is named, the worksheet shows; a count of 0 asks for them
    to be gone. Stating neither asks for at least one picture. A named file
    with no contents to compare -- the task ships none and the seed holds
    none -- cannot be told on any picture, so the rule fails whatever the
    count, a count of 0 included.
    """
    sheet = text_value(rule, "sheet")
    wanted = text_value(rule, "source_file")
    count = rule.integer("expected_count", minimum=0)
    if excel_selected_sheet_path(doc, sheet) is None:
        return False
    if "expected_count" in rule.params and count is None:
        return False
    pictures = sheet_pictures(doc, sheet)
    if wanted:
        found = context.find_question_file(wanted) if context is not None else None
        sources = (found.read_bytes(),) if found is not None and found.is_file() else seed_file_bytes(context, wanted)
        sources = tuple(source for source in sources if source)
        if not sources:
            return False
        pictures =[(picture, image) for picture, image in pictures if picture_is_file(doc, sources, image)]
    return len(pictures) == count if count is not None else bool(pictures)


# ---------------------------------------------------------------------------
# Document properties
# ---------------------------------------------------------------------------

EXCEL_DC_NS = "http://purl.org/dc/elements/1.1/"
EXCEL_CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
EXCEL_CORE_PROPERTIES_RELATIONSHIP = (
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
)
EXCEL_CORE_PROPERTIES = {
    "title": (EXCEL_DC_NS, "title"),
    "author": (EXCEL_DC_NS, "creator"),
    "subject": (EXCEL_DC_NS, "subject"),
    "keywords": (EXCEL_CP_NS, "keywords"),
}
"""The fields File > Info > Properties shows, and the element of the core
properties part each is stored in. ``author`` is ``dc:creator``."""

EXCEL_KEYWORD_SEPARATORS = re.compile(r"[;,；，、\s]+")
"""What separates keywords (Excel's "Tags") in the one string they are stored as.

Excel joins them with semicolons and LibreOffice, which keeps them as a list,
with spaces, so both are separators; a keyword of several words is then
compared word by word on both sides."""


def core_properties_root(doc: OpenXmlPackage) -> ET.Element | None:
    """The core properties part the package relates to, which is the one Excel reads.

    A package with no relationships of its own at all leaves nothing to
    follow, and its ``docProps/core.xml`` is read instead.
    """
    root_relationships = doc.xml("_rels/.rels")
    if root_relationships is None:
        return doc.xml("docProps/core.xml")
    for relationship in child_elements(root_relationships, "Relationship"):
        if relationship.attrib.get("Type", "") != EXCEL_CORE_PROPERTIES_RELATIONSHIP:
            continue
        target = relationship.attrib.get("Target", "").lstrip("/")
        if target and doc.has(target):
            return doc.xml(target)
    return None


def check_excel_document_property(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check one document property File > Info shows: the title, author, subject or keywords.

    The text is compared with whitespace removed and case folded. Keywords
    are one string Excel separates with semicolons and LibreOffice with
    spaces, so they are compared as a set (see
    :data:`EXCEL_KEYWORD_SEPARATORS`): the same keywords in another order, or
    separated by commas or spaces, are the same tags.
    """
    stated = EXCEL_CORE_PROPERTIES.get(text_value(rule, "property"))
    expected = text_value(rule, "expected_text")
    root = core_properties_root(doc)
    if stated is None or not norm_key(expected) or root is None:
        return False
    namespace, name = stated
    actual = text_of_xml(first_child(root, name, ns=namespace))
    if name == "keywords":
        return keyword_set(actual) == keyword_set(expected)
    return text_matches(actual, expected, exactly=True)


def keyword_set(value: str) -> set[str]:
    """The keywords one string lists, each as it is compared."""
    return {key for part in EXCEL_KEYWORD_SEPARATORS.split(value) if (key := norm_key(part))}


RULE_SPECS: list[RuleSpec] = [
    RuleSpec(
        "excel_drawing_start",
        check_excel_drawing_position,
        bound_arguments=("from",),
    ),
    RuleSpec(
        "excel_drawing_end",
        check_excel_drawing_position,
        bound_arguments=("to",),
    ),
    RuleSpec("excel_drawing_start_row", check_excel_drawing_start_row),
    RuleSpec("excel_hyperlink", check_excel_hyperlink, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("excel_note", check_excel_note),
    RuleSpec("excel_document_property", check_excel_document_property),
    RuleSpec(
        "excel_sheet_picture",
        check_excel_sheet_picture,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "office_student_file_exists",
        check_office_student_file_exists,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
]
