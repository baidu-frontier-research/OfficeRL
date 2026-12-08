#!/usr/bin/env python3
"""PresentationML picture, media, and animation rules.

Every rule addresses a slide by its one-based position in presentation order
and states the unit it measures in, converting from what the file stores:

* ``a:off``/``a:ext`` are EMUs (360000 to the centimetre).
* ``a:xfrm@rot`` is sixty-thousandths of a degree, clockwise.
* ``a:alphaModFix@amt`` is the remaining opacity in thousandths of one
  percent, so a picture at 35% transparency carries ``amt="65000"``.
* ``p:cTn@dur`` and ``p:cond@delay`` are milliseconds.
* ``p:tmPct@val`` is thousandths of one percent of an effect's running time.

A picture is a ``p:pic`` the part places directly on its own shape tree, or a
text-free ``p:sp`` whose own fill stretches an image over it: LibreOffice
writes a picture cropped to a preset shape that way, and it shows the same
image in the same outline. A picture nested in a group belongs to that group,
and a sound or a movie - which PowerPoint also stores as a ``p:pic`` - is a
media object rather than a picture. Picture selection is the same for every
picture rule:
``picture_index`` names one by position, ``source_file`` names the one that is
a given image file, and a rule with neither reads every picture on the slide.

The package renames embedded media to ``imageN``/``mediaN``, so an image file
is identified by its bytes: those of the file the task ships, or of what the
seed holds as that file. A picture's name or alternative text, and the name a
link to a file outside the package spells, are one attribute edit away from
any picture, while the bytes are what the audience sees.

An animation is read through the shape a behaviour targets: a ``p:spTgt``
under a ``p:cBhvr`` names the shape, the enclosing ``p:cTn`` carries the
preset, the node type, and the start delay, the behaviours under that effect
node run for the effect's duration, and the ``p:animEffect`` around the target
carries the transition filter. A ``p:spTgt`` in a start condition names the
shape a click on which triggers the effect, which does not animate it, and a
``mediacall`` effect plays, pauses or stops the sound or movie it targets,
which does not animate that object either.

Only a timing tree built the way the schema defines it plays: PowerPoint
refuses a slide whose timing puts a node where the schema has no place for
it, and LibreOffice drops that timing, so every timing rule reads such a
slide as having none. Within a well-formed tree a behaviour plays only as a
member of a time node's child list, and a time node that holds no such
behaviour animates nothing, so the preset, delay, repeat, or iteration it
states is not an animation of the slide.

A playback rule - how a sound or a movie starts, loops, plays across slides,
how loud it plays, whether it fills the screen or hides its icon - names no
one media object, so it speaks about every sound, or every movie, the slide
times: a second one set the asked way beside the one left unchanged does not
meet it.
"""
from __future__ import annotations

import dataclasses
import itertools
import re
import weakref
import xml.etree.ElementTree as ET
from collections.abc import Callable
from pathlib import Path, PurePath
from urllib.parse import unquote, urlsplit

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    compare_number,
    POWERPOINT_2010_NS,
    descendants,
    dml_percentage_value,
    dml_positive_percentage_value,
    DRAWINGML_NS,
    EMU_PER_CENTIMETER,
    first_child,
    first_descendant,
    image_digest,
    local_name,
    MARKUP_COMPATIBILITY_NS,
    ns_attr,
    numbers_close,
    OpenXmlPackage,
    presentation_time_value,
    PRESENTATIONML_NS,
    qname,
    REL_NS,
    relationship_uri,
    text_of_xml,
    THOUSANDTHS_PER_PERCENT,
    transitional_relationship_type,
    unqualified_attr,
    xsd_int_value,
    xsd_unsigned_int_value,
)
from ..rules_common import (
    CENTIMETER_TOLERANCE,
    DEGREE_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    THOUSANDTH_PERCENT_TOLERANCE,
    WHOLE_PERCENT_TOLERANCE,
    drawn_key,
    norm_key,
    stated_choice,
)
from .ppt_dom import (
    compare_layout_name,
    ppt_color_values,
    ppt_colors_answer,
    ppt_slide_master_path,
    ppt_blip_transparency_percent,
    ppt_image_pixel_size,
    ppt_layout_path,
    ppt_matching_slide_position,
    ppt_media_kind,
    ppt_nearest_ancestor,
    ppt_parent_index,
    ppt_part_shape_tree,
    ppt_placeholder,
    ppt_part_content_type,
    ppt_part_shows_master_shapes,
    ppt_related_part_path,
    ppt_rule_count_matches,
    ppt_shapes_answering,
    ppt_shape_answer_level,
    ppt_label_level,
    ppt_shape_labels,
    ppt_shape_tree,
    ppt_show_pr,
    ppt_slide_index,
    ppt_slide_indices,
    ppt_slide_color_map,
    ppt_slide_size,
    ppt_slide_timing,
    ppt_seed_guarded_slides,
    ppt_seed_slide_at,
    ppt_source_contents,
    ppt_taken_branch,
    ppt_drawn_rectangle,
    ppt_group_child_rectangle,
    ppt_object_transform,
    ppt_shown_by_powerpoint,
    ppt_shown_objects,
    ppt_transform,
    OBJECT_TAGS,
    SHAPE_KINDS,
)
from .shape_misc import ppt_camera_turned, ppt_drawn_turn, ppt_effect_shows

OFFSET_TOLERANCE_EMU = 3600
"""A hundredth of a centimetre: two objects the author aligned agree this
closely once the centimetres they were placed at are stored as EMUs."""

EDGES = ("left", "top", "right", "bottom")
HORIZONTAL_REGIONS = ("left", "right")
VERTICAL_REGIONS = ("top", "bottom")
AUDIO_STARTS = ("on_click", "automatic")
ANIMATION_STARTS = {
    "clickEffect": "on_click",
    "withEffect": "with_previous",
    "afterEffect": "after_previous",
}
PRESET_CLASSES = {
    "entr": "entrance",
    "exit": "exit",
    "emph": "emphasis",
    "path": "path",
    "verb": "verb",
    "mediacall": "media_call",
}
ITERATE_UNITS = {"wd": "word", "lt": "letter"}
"""``p:iterate@type`` values that deliver text piece by piece. ``el``, also what an omitted
type means, is PowerPoint's "All at once": every piece animates together and the interval is
ignored ([MS-PPT] 2.8.73), so it delivers nothing piece by piece."""
PICTURE_EFFECTS = {
    "shadow": ("outerShdw", "innerShdw", "prstShdw"),
    "reflection": ("reflection",),
    "glow": ("glow",),
    "soft_edge": ("softEdge",),
    "blur": ("blur",),
}
"""``a:effectLst`` children, by the effect a task names. ``bevel`` and
``rotation_3d`` live outside the effect list, in ``a:sp3d`` and ``a:scene3d``."""


# ---------------------------------------------------------------------------
# Parameters and comparison
# ---------------------------------------------------------------------------


def slide_index(rule: RuleDefinition) -> int | None:
    """The one-based slide a rule addresses, or None when it addresses none."""
    return ppt_slide_index(rule.params.get("slide"))


def addressed_slide(doc: OpenXmlPackage, rule: RuleDefinition) -> int | None:
    """The one-based slide a rule addresses when the deck holds it, else None.

    :func:`slide_index` only rejects an index below one, so a count rule that
    read it alone would read a slide past the end of the deck as drawing or
    animating nothing and let "slide 9 has 0 animations" pass on a three-slide
    deck. A slide the deck does not have is a reading a count cannot complete,
    not a slide that counts zero, so it fails the rule and its negation alike.
    """
    slide = slide_index(rule)
    if slide is None or doc.ppt_slide_path(slide) is None:
        return None
    return slide


def seed_slides_now(doc: OpenXmlPackage, context: RuleContext | None, slide: object) -> list[int]:
    """The submission slides a negation guarded by the seed reads at ``slide``; none when it reads none.

    A rule asking a slide to show nothing of a kind -- no animation, no
    transition, no picture -- is otherwise met by deleting the slide, since
    the next one moves into its position and reads as untouched, or by
    putting another slide in front of it. So such a rule reads the
    submission's slide at that position, as the assertion does, and the
    seed's slide at that position wherever it now sits
    (:func:`ppt_seed_guarded_slides`), and has to hold on each: either may be
    the slide the task meant. The seed's slide there deleted or another put
    in its place reads nothing, and so does a deck without the seed.
    """
    index = ppt_slide_index(slide)
    if index is None:
        return []
    return ppt_seed_guarded_slides(doc, context, index, lambda package: ppt_slide_indices(package, index))


def seed_deck_kept(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    dropped_ok: Callable[[OpenXmlPackage, int], bool] | None = None,
) -> bool:
    """Whether every slide of the seed is still in the submission, wherever it now sits, or
    showed nothing the rule forbids (:func:`ppt_seed_guarded_slides`).

    A rule asking the whole deck to show nothing of a kind is otherwise met by
    deleting the slides that show it. ``dropped_ok`` says, for the seed and
    one of its slides, that the slide showed nothing of that kind, so the
    task deleting it took nothing away. Without the seed the answer is no.
    """
    return bool(ppt_seed_guarded_slides(doc, context, None, ppt_slide_indices, dropped_ok=dropped_ok))


def rule_at_slide(rule: RuleDefinition, slide: int) -> RuleDefinition:
    """The rule addressing ``slide`` in place of the slide it names."""
    return dataclasses.replace(rule, params={**rule.params, "slide": slide})


def counted_slides(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None) -> list[int]:
    """The slides a count rule reads, each of which has to meet it; none when there is none to read.

    It is the slide the rule addresses (:func:`addressed_slide`). A count a
    slide with nothing to count meets -- none, or at least none -- is met by
    deleting the slide too, so it reads the slides the seed settles
    (:func:`seed_slides_now`).
    """
    if ppt_rule_count_matches(0, rule):
        return seed_slides_now(doc, context, rule.params.get("slide"))
    slide = addressed_slide(doc, rule)
    return [] if slide is None else [slide]


def drawn_look(doc: OpenXmlPackage, slide: int, shape: ET.Element) -> tuple[str, set[bytes | str] | str]:
    """What one slide object looks like, to tell it from others: a picture by the image it draws
    (:func:`picture_images`), any other object by its kind -- a shape, a connector, a group, a frame
    holding one kind of graphic -- and the words it says (:func:`drawn_key`)."""
    if is_shape_kind(shape, "picture"):
        return "picture", picture_images(doc, slide, shape)
    graphic = unqualified_attr(first_descendant(shape, "graphicData"), "uri", "")
    return f"{shape.tag} {graphic}", drawn_key(text_of_xml(shape))


def looks_alike(one: tuple[str, set[bytes | str] | str], other: tuple[str, set[bytes | str] | str]) -> bool:
    """Whether two objects look alike (:func:`drawn_look`): two pictures drawing one image
    (:func:`same_image`), or two objects of one kind saying the same."""
    (kind, drawn), (other_kind, other_drawn) = one, other
    if kind != other_kind:
        return False
    if isinstance(drawn, set) and isinstance(other_drawn, set):
        return same_image(drawn, other_drawn)
    return drawn == other_drawn


def counted_objects_kept(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    slide: int,
    counted: Callable[[OpenXmlPackage, int], list[ET.Element]],
) -> bool:
    """Whether every object a count found on the seed's slide now at ``slide`` is still on it.

    A count a slide with nothing to count meets -- "Step 1 is not animated",
    no text built by paragraph, no chart animated -- is met by deleting what
    it counts as well as by taking its animation off, and the deleted object
    is no longer there to be counted. So each object ``counted`` finds on the
    seed's slide now at ``slide`` (:func:`ppt_seed_slide_at`) has to be drawn
    there still, animated or not: the submission's slide draws at least as
    many objects that look like it (:func:`drawn_look`) as the seed's slide
    did. A slide the task added holds no object of the seed. Without
    the seed nothing is read.
    """
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return False
    origin = ppt_seed_slide_at(seed, doc, slide)
    if origin is None:
        return True
    seed_looks = [drawn_look(seed, origin, shape) for shape in slide_shapes_by_id(seed, origin).values()]
    looks = [drawn_look(doc, slide, shape) for shape in slide_shapes_by_id(doc, slide).values()]
    for shape in counted(seed, origin):
        look = drawn_look(seed, origin, shape)
        if sum(looks_alike(look, other) for other in looks) < sum(looks_alike(look, other) for other in seed_looks):
            return False
    return True


def slide_count_matches(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
    slide: int,
    counted: Callable[[OpenXmlPackage, int], list[ET.Element]],
) -> bool:
    """Whether what ``counted`` finds on one slide meets a count rule, a count a slide with nothing
    to count meets needing what the seed's slide counted to be there still (:func:`counted_objects_kept`)."""
    if ppt_rule_count_matches(0, rule) and not counted_objects_kept(doc, context, slide, counted):
        return False
    return ppt_rule_count_matches(len(counted(doc, slide)), rule)


def measure_matches(
    actual: float,
    expected: float,
    comparison: object,
    tolerance: float,
) -> bool:
    """Compare a measurement against what a task asked for."""
    return compare_number(actual, expected, comparison, tolerance)


# ---------------------------------------------------------------------------
# Picture selection
# ---------------------------------------------------------------------------


def picture_fill(picture: ET.Element | None) -> ET.Element | None:
    """The image fill a picture draws: ``p:blipFill``, or a shape's ``a:blipFill``."""
    fill = first_child(picture, "blipFill", ns=PRESENTATIONML_NS)
    if fill is not None:
        return fill
    return first_child(first_child(picture, "spPr", ns=PRESENTATIONML_NS), "blipFill", ns=DRAWINGML_NS)


def is_picture_filled_shape(shape: ET.Element) -> bool:
    """Whether a ``p:sp`` shows as a picture: a stretched image fill and no text.

    A tiled fill is a texture rather than a picture, and a shape carrying
    text is a text box, whatever fills it.
    """
    if shape.tag != qname(PRESENTATIONML_NS, "sp"):
        return False
    fill = picture_fill(shape)
    blip = first_child(fill, "blip", ns=DRAWINGML_NS)
    if blip is None or not (ns_attr(blip, REL_NS, "embed", "") or ns_attr(blip, REL_NS, "link", "")):
        return False
    if first_child(fill, "stretch", ns=DRAWINGML_NS) is None:
        return False
    return not text_of_xml(first_child(shape, "txBody", ns=PRESENTATIONML_NS)).strip()


PLACING_ELEMENTS = ("grpSp", "AlternateContent", "Choice", "Fallback")
"""What may stand between a shape tree and an object it places: groups, and the
``mc:AlternateContent`` branch PowerPoint takes. A ``p:pic`` inside a graphic
frame is the preview image of an OLE object, not a picture of the slide."""


def part_objects(doc: OpenXmlPackage, part_path: str) -> list[ET.Element]:
    """The objects a slide, layout or master part draws, groups' members included, in tree order.

    Only the objects PowerPoint shows are read (:func:`ppt_shown_objects`),
    and only those a shape tree places, directly or inside groups.
    """
    objects, parents = ppt_shown_objects(doc, part_path)
    tree = ppt_part_shape_tree(doc, part_path)

    def placed(element: ET.Element) -> bool:
        node = parents.get(element)
        while node is not None and node is not tree:
            if local_name(node.tag) not in PLACING_ELEMENTS:
                return False
            node = parents.get(node)
        return node is tree

    return [element for element in objects if placed(element)]


def part_pictures(doc: OpenXmlPackage, part_path: str) -> list[ET.Element]:
    """The pictures a slide, layout or master part draws, groups' members included, in tree order."""
    picture_tag = qname(PRESENTATIONML_NS, "pic")
    return [
        element
        for element in part_objects(doc, part_path)
        if (element.tag == picture_tag and not ppt_media_kind(element)) or is_picture_filled_shape(element)
    ]


def pictures_on_slide(doc: OpenXmlPackage, slide: int | None) -> list[ET.Element]:
    """Every picture one slide draws (:func:`part_pictures`)."""
    path = doc.ppt_slide_path(slide) if slide is not None else None
    return part_pictures(doc, path) if path else []


def slide_pictures(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element]:
    """Every picture the addressed slide draws."""
    return pictures_on_slide(doc, slide_index(rule))


SVG_BLIP_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
"""The ``asvg`` namespace of the ``asvg:svgBlip`` through which PowerPoint shows an SVG
picture; the ``a:blip`` beside it names the PNG it falls back to."""


def blip_identifiers(blip: ET.Element | None) -> list[str]:
    """The relationships one ``a:blip`` draws an image through, nearest first.

    They are its own ``r:embed`` or ``r:link`` and, for an SVG picture, the
    ``asvg:svgBlip`` its extension list holds, which is the image PowerPoint
    shows.
    """
    holders = [blip] if blip is not None else []
    for extension in child_elements(first_child(blip, "extLst", ns=DRAWINGML_NS), "ext", ns=DRAWINGML_NS):
        holders.extend(child_elements(extension, "svgBlip", ns=SVG_BLIP_NS))
    return [
        identifier
        for holder in holders
        if (identifier := ns_attr(holder, REL_NS, "embed", "") or ns_attr(holder, REL_NS, "link", ""))
    ]


def relationship_sources(
    doc: OpenXmlPackage,
    part_path: str,
    identifiers: list[str],
) -> tuple[list[str], list[str]]:
    """The package parts and the external files some relationships of one part reach.

    A picture or a sound inserted with "Link to File" names a file outside
    the package through an ``External`` relationship.
    """
    relationships = doc.rels(part_path)
    paths: list[str] = []
    external: list[str] = []
    for identifier in identifiers:
        relationship = relationships.get(identifier, {})
        if relationship.get("mode", "") == "External":
            if relationship.get("target") and relationship["target"] not in external:
                external.append(relationship["target"])
            continue
        target = relationship.get("path", "")
        if target and doc.has(target) and target not in paths:
            paths.append(target)
    return paths, external


def part_picture_sources(
    doc: OpenXmlPackage,
    part_path: str,
    picture: ET.Element,
) -> tuple[list[str], list[str]]:
    """The image parts and the linked files one picture on a part fills itself with."""
    identifiers = [
        identifier
        for blip in descendants(picture, "blip")
        if blip.tag == qname(DRAWINGML_NS, "blip")
        for identifier in blip_identifiers(blip)
    ]
    return relationship_sources(doc, part_path, identifiers)


def picture_image_paths(
    doc: OpenXmlPackage,
    slide: int,
    picture: ET.Element,
) -> list[str]:
    """The image parts one picture on a slide fills itself with."""
    return part_picture_sources(doc, doc.ppt_slide_path(slide) or "", picture)[0]


def linked_file_path(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    target: str,
) -> Path | None:
    """The file on this machine an external relationship's target names, if it names one.

    A ``file:`` URL names its path, and a target with no scheme a path that,
    when relative, starts from the folder the document is in; a target of any
    other scheme is no file to read.
    """
    parts = urlsplit(target.replace("\\", "/"))
    if parts.scheme.lower() == "file":
        location = unquote(parts.path)
    elif len(parts.scheme) > 1:
        return None
    else:
        location = unquote(target.replace("\\", "/"))
    if not location:
        return None
    path = Path(location)
    if path.is_absolute():
        return path
    result_path = getattr(context, "result_path", None)
    base = Path(result_path).parent if result_path else Path(doc.filename).parent if doc.filename else None
    return None if base is None else base / path


def links_contents(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    targets: list[str],
    sources: tuple[bytes, ...],
) -> bool:
    """Whether an external target is a file holding one of the wanted contents.

    A linked file is shown or played from outside the package, so it is the
    wanted one only when it can be read here and its bytes are the file's;
    the name a link spells is no more the file than a label is.
    """
    sizes = {len(source) for source in sources}
    for target in targets:
        path = linked_file_path(doc, context, target)
        try:
            if path is not None and path.is_file() and path.stat().st_size in sizes and path.read_bytes() in sources:
                return True
        except OSError:
            continue
    return False


def embeds_file(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    wanted: str,
    paths: list[str],
    external: list[str] | None = None,
) -> bool:
    """Whether a picture or media object shows or plays the wanted file.

    ``paths`` are the parts the object draws on and ``external`` the files
    outside the package it links to. Either is the wanted file when its bytes
    are (:func:`ppt_source_contents`, :func:`links_contents`); the object's
    own name or alternative text, or the name its link spells, does not make
    it the file.
    """
    if not wanted:
        return False
    sources = ppt_source_contents(doc, context, wanted)
    if not sources:
        return False
    return any(doc.read_bytes(path) in sources for path in paths) or links_contents(
        doc, context, external or [], sources
    )


def picture_is_image(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    slide: int,
    picture: ET.Element,
    wanted: str,
) -> bool:
    """Whether one picture is the wanted image file."""
    paths, external = part_picture_sources(doc, doc.ppt_slide_path(slide) or "", picture)
    return embeds_file(doc, context, wanted, paths, external)


def selected_pictures(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> list[ET.Element]:
    """The pictures a rule asserts about.

    ``picture_index`` selects one by position among the slide's pictures and
    ``source_file`` the one that is a given image; a rule that names neither
    asserts about every picture on the slide.
    """
    pictures = slide_pictures(doc, rule)
    slide = slide_index(rule)
    if slide is None:
        return []
    wanted = str(rule.params.get("source_file") or "")
    if wanted:
        pictures = [
            picture
            for picture in pictures
            if picture_is_image(doc, context, slide, picture, wanted)
        ]
    index = rule.params.get("picture_index")
    if index is None:
        return pictures
    position = index if isinstance(index, int) and not isinstance(index, bool) else xsd_int_value(str(index))
    if position is None or not 1 <= position <= len(pictures):
        return []
    return [pictures[position - 1]]


LINKED_IMAGE_LIMIT = 64 * 1024 * 1024
"""The largest file a linked picture is read from, in bytes: no picture a slide shows is larger, and
a link naming something else -- a disk image, a log -- is not read whole to find that out."""


def linked_image_bytes(doc: OpenXmlPackage, target: str) -> bytes | None:
    """The bytes of the file a picture's link names (:func:`linked_file_path`), or None when it
    names none this machine can read."""
    path = linked_file_path(doc, None, target)
    try:
        if path is not None and path.is_file() and path.stat().st_size <= LINKED_IMAGE_LIMIT:
            return path.read_bytes()
    except OSError:
        pass
    return None


def picture_images(doc: OpenXmlPackage, slide: int, picture: ET.Element) -> set[bytes | str]:
    """What one picture on a slide draws: the bytes of each image part it fills itself with, and
    each file outside the package it links to, as the target its link names and, when that file
    can be read here, as its bytes.

    LibreOffice embeds a picture inserted with "Link to File" when it saves,
    so the picture a seed links to comes back as an image part holding the
    linked file's bytes; only those bytes say it is the same picture.
    """
    paths, external = part_picture_sources(doc, doc.ppt_slide_path(slide) or "", picture)
    images: set[bytes | str] = {doc.read_bytes(path) for path in paths} | set(external)
    images.update(data for target in external if (data := linked_image_bytes(doc, target)) is not None)
    return images


def same_pixels(one: bytes, other: bytes) -> bool:
    """Whether two raster images show the same pixels, however each is encoded.

    LibreOffice saves a BMP picture as a PNG of the same pixels, so the bytes
    no longer say it is the same image. Two images stating the same pixel
    size (:func:`ppt_image_pixel_size`) are decoded and compared
    (:func:`~..ooxml.image_digest`, which keeps the pixels of the images read
    last, so the pictures of one slide are each decoded once however many
    they are compared with); two JPEGs are not, since one encoded again
    never keeps every pixel.
    """
    size = ppt_image_pixel_size(one)
    if size is None or size != ppt_image_pixel_size(other) or one[:2] == other[:2] == b"\xff\xd8":
        return False
    digest = image_digest(one)
    return digest.startswith("pixels:") and digest == image_digest(other)


def same_image(one: set[bytes | str], other: set[bytes | str]) -> bool:
    """Whether two pictures draw one image (:func:`picture_images`): the same bytes or the same linked
    file, or the same pixels encoded otherwise (:func:`same_pixels`)."""
    if one & other or one == other:
        return True
    return any(
        same_pixels(first, second)
        for first in one
        if isinstance(first, bytes)
        for second in other
        if isinstance(second, bytes)
    )


EXHAUSTIVE_PAIRING_LIMIT = 6
"""The most copies of one image on a slide whose every pairing is weighed (:func:`nearest_pairing`);
more are paired one at a time, each taking the nearest copy left."""


def nearest_pairing(
    seed_places: list[tuple[int, int, int, int] | None], places: list[tuple[int, int, int, int] | None]
) -> list[int]:
    """Which of ``places`` each of ``seed_places`` is, as positions into ``places``: the pairing that
    moves the copies of one image least, the edges of each rectangle measured apart.

    A copy whose rectangle cannot be read is as near to every place as to
    any. Pairings that move the copies equally keep their order, the first
    such pairing being the one that keeps every copy in its place in order.
    """

    def moved(first: tuple[int, int, int, int] | None, second: tuple[int, int, int, int] | None) -> int:
        if first is None or second is None:
            return 0
        x, y, width, height = first
        other_x, other_y, other_width, other_height = second
        return (
            abs(x - other_x)
            + abs(y - other_y)
            + abs(x + width - other_x - other_width)
            + abs(y + height - other_y - other_height)
        )

    if len(seed_places) <= EXHAUSTIVE_PAIRING_LIMIT:
        return list(
            min(
                itertools.permutations(range(len(places))),
                key=lambda pairing: sum(moved(seed_places[i], places[j]) for i, j in enumerate(pairing)),
            )
        )
    left = list(range(len(places)))
    pairing = []
    for place in seed_places:
        nearest = min(left, key=lambda j: moved(place, places[j]))
        left.remove(nearest)
        pairing.append(nearest)
    return pairing


def picture_successors(
    seed: OpenXmlPackage, origin: int, doc: OpenXmlPackage, slide: int
) -> dict[int, ET.Element]:
    """The picture on the submission's ``slide`` each picture on the seed's ``origin`` became,
    keyed by the ``id`` of the seed's picture.

    A picture is known by the image it draws (:func:`same_image`), wherever
    it has been moved, cropped or turned to. Copies of one image are told
    apart by where they are drawn, which is all that tells them apart on the
    slide: the seed's copies are paired with the submission's so that they
    moved least (:func:`nearest_pairing`), so sending one copy behind
    another, which only changes their order, leaves each the copy it was.
    Where the submission draws that image more or less often than the seed
    did -- a copy put behind the picture, or one of two copies deleted --
    which picture is the seed's is not settled, and none is.
    """
    seed_pictures = pictures_on_slide(seed, origin)
    pictures = pictures_on_slide(doc, slide)
    seed_images = [picture_images(seed, origin, picture) for picture in seed_pictures]
    images = [picture_images(doc, slide, picture) for picture in pictures]
    pairings: dict[tuple[tuple[int, ...], tuple[int, ...]], list[int]] = {}
    successors: dict[int, ET.Element] = {}
    for position, picture in enumerate(seed_pictures):
        before = tuple(other for other, drawn in enumerate(seed_images) if same_image(seed_images[position], drawn))
        after = tuple(other for other, drawn in enumerate(images) if same_image(seed_images[position], drawn))
        if len(before) != len(after):
            continue
        if (before, after) not in pairings:
            pairings[before, after] = nearest_pairing(
                [picture_transform(seed, origin, seed_pictures[other]) for other in before],
                [picture_transform(doc, slide, pictures[other]) for other in after],
            )
        successors[id(picture)] = pictures[after[pairings[before, after][before.index(position)]]]
    return successors


def kept_pictures_rules(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None
) -> list[RuleDefinition]:
    """The rule at each slide it reads when every picture it selects on the seed's slide there is
    still one it selects on the submission's; none when one of them does not keep its pictures.

    A rule asking for what an untouched picture shows -- no adjustment, no
    transparency, no crop, no turn -- is otherwise met by deleting the
    picture: ``picture_index`` then selects the next one, and a rule naming
    no picture reads the ones left, neither of which ever had the property.
    So the rule reads the slides the seed settles (:func:`seed_slides_now`),
    each of which has to meet it, and each picture it selects on the seed's
    slide now at one of them (:func:`ppt_seed_slide_at`) has to be among
    those it selects on the submission's: the picture it became
    (:func:`picture_successors`), however it has been moved. A seed slide on
    which the rule selects no picture has none to keep and is not read; a
    slide the task added holds no picture of the seed and is read as it is.
    Without the seed nothing is read.
    """
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return []
    rules = []
    for slide in seed_slides_now(doc, context, rule.params.get("slide")):
        at_slide = rule_at_slide(rule, slide)
        selected = selected_pictures(doc, at_slide, context)
        origin = ppt_seed_slide_at(seed, doc, slide)
        if origin is None:
            if not selected:
                return []
            rules.append(at_slide)
            continue
        before = selected_pictures(seed, rule_at_slide(rule, origin), context)
        successors = picture_successors(seed, origin, doc, slide)
        if not before or not all(
            any(successors.get(id(picture)) is chosen for chosen in selected) for picture in before
        ):
            return []
        rules.append(at_slide)
    return rules


def picture_transform(
    doc: OpenXmlPackage, slide: int | None, picture: ET.Element
) -> tuple[int, int, int, int] | None:
    """The rectangle a picture is drawn in on a slide, in EMUs (:func:`ppt_drawn_rectangle`).

    A picture placed in a placeholder -- what python-pptx's
    ``insert_picture`` and PowerPoint's picture placeholder write -- states an
    empty ``p:spPr`` and is drawn where its layout or master places that
    placeholder, and a picture inside a group is moved and scaled with it.
    """
    if slide is None:
        return ppt_transform(picture)
    return ppt_drawn_rectangle(doc, slide, picture, ppt_parent_index(ppt_shape_tree(doc, slide)))


def picture_extent_cm(
    doc: OpenXmlPackage, slide: int | None, picture: ET.Element, dimension: str
) -> float | None:
    """One picture's displayed width or height in centimetres."""
    transform = picture_transform(doc, slide, picture)
    if transform is None:
        return None
    _x, _y, width, height = transform
    return (width if dimension == "width" else height) / EMU_PER_CENTIMETER


def picture_edge_cm(
    doc: OpenXmlPackage,
    slide: int | None,
    picture: ET.Element,
    edge: str,
) -> float | None:
    """One picture's distance in centimetres from a slide edge to its own."""
    transform = picture_transform(doc, slide, picture)
    if transform is None or edge not in EDGES:
        return None
    x, y, width, height = transform
    if edge == "left":
        return x / EMU_PER_CENTIMETER
    if edge == "top":
        return y / EMU_PER_CENTIMETER
    size = ppt_slide_size(doc)
    if size is None:
        return None
    slide_width, slide_height = size
    if edge == "right":
        return (slide_width - (x + width)) / EMU_PER_CENTIMETER
    return (slide_height - (y + height)) / EMU_PER_CENTIMETER


# ---------------------------------------------------------------------------
# Pictures on a slide
# ---------------------------------------------------------------------------


def check_ppt_slide_picture_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the pictures one slide, or the whole presentation, shows.

    A slide the deck does not have fails the count whatever it asks
    (:func:`addressed_slide`), and so does a deck with no slides at all:
    deleting a slide is not removing its pictures. For the same reason a
    count a slide without pictures meets reads the slides the seed settles
    (:func:`counted_slides`), and over the whole presentation needs every
    slide of the seed that showed a picture to still be there
    (:func:`seed_deck_kept`).
    """
    if rule.params.get("slide") is not None:
        slides = counted_slides(doc, rule, context)
        return bool(slides) and all(
            ppt_rule_count_matches(len(pictures_on_slide(doc, slide)), rule) for slide in slides
        )
    paths = doc.ppt_slide_paths()
    if not paths or (
        ppt_rule_count_matches(0, rule)
        and not seed_deck_kept(doc, context, lambda seed, index: not pictures_on_slide(seed, index))
    ):
        return False
    total = sum(len(part_pictures(doc, path)) for path in paths)
    return ppt_rule_count_matches(total, rule)


def check_ppt_pictures_per_slide(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require every picture-bearing slide to show the same number of pictures.

    The slides read are those showing a picture now and those that showed one
    in the seed, each followed to wherever it now sits
    (:func:`ppt_matching_slide_position`): taking every picture off a slide
    that has too few, or deleting the slide, would otherwise drop it from the
    reading, and deleting pictures is easier than adding them. A seed slide
    that showed pictures and is no longer in the deck, or that now shows none,
    fails the rule. Without the seed nothing is read.
    """
    expected = rule.params.get("expected_count")
    seed = context.seed_document() if context is not None else None
    if seed is None or not isinstance(expected, int) or isinstance(expected, bool):
        return False
    counts = {
        position: len(part_pictures(doc, path))
        for position, path in enumerate(doc.ppt_slide_paths(), start=1)
    }
    read = {position for position, count in counts.items() if count}
    for origin, path in enumerate(seed.ppt_slide_paths(), start=1):
        if not part_pictures(seed, path):
            continue
        position = ppt_matching_slide_position(seed, doc, origin)
        if position is None:
            return False
        read.add(position)
    return bool(read) and all(counts.get(position) == expected for position in read)


def check_ppt_slide_uses_image(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require a picture on the addressed slide to be the wanted image file."""
    slide = slide_index(rule)
    wanted = str(rule.params.get("source_file") or "")
    if slide is None or not wanted:
        return False
    return any(
        picture_is_image(doc, context, slide, picture, wanted)
        for picture in slide_pictures(doc, rule)
    )


def check_ppt_text_slide_uses_image(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require the slide holding the wanted text to use the wanted image."""
    text = norm_key(rule.params.get("text"))
    wanted = str(rule.params.get("source_file") or "")
    if not text or not wanted:
        return False
    for slide, path in enumerate(doc.ppt_slide_paths(), start=1):
        if text not in norm_key(text_of_xml(ppt_part_shape_tree(doc, path))):
            continue
        if any(
            picture_is_image(doc, context, slide, picture, wanted)
            for picture in part_pictures(doc, path)
        ):
            return True
    return False


def check_ppt_picture_alt_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require a picture on the slide to carry the wanted alternative text."""
    wanted = norm_key(rule.params.get("expected_text"))
    return bool(wanted) and any(
        wanted in norm_key(ppt_shape_labels(picture)[1])
        for picture in slide_pictures(doc, rule)
    )


def sourced_pictures(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
    key: str = "source_files",
) -> list[ET.Element] | None:
    """The pictures naming a list of image files, in the stated order."""
    slide = slide_index(rule)
    wanted = rule.params.get(key)
    if slide is None or not isinstance(wanted, list) or len(wanted) < 2:
        return None
    return pictures_of_files(doc, context, slide, [str(name) for name in wanted])


def pictures_of_files(
    doc: OpenXmlPackage,
    context: RuleContext | None,
    slide: int,
    names: list[str],
) -> list[ET.Element] | None:
    """One distinct picture on a slide for each named image file, in the order named.

    Each name takes a picture that is that file (:func:`picture_is_image`)
    and no two names take the same one, so two names whose files hold the
    same image need two pictures of it. Among pictures with the same bytes a
    name prefers the one labelled with the file's name or stem, which is how
    the seed tells its copies apart and what a picture carried over from it
    keeps. None when the slide has too few pictures to go round.
    """
    pictures = pictures_on_slide(doc, slide)
    candidates = []
    for name in names:
        keys = {norm_key(PurePath(name).name), norm_key(PurePath(name).stem)} - {""}
        matching = [picture for picture in pictures if picture_is_image(doc, context, slide, picture, name)]
        labelled = [
            picture
            for picture in matching
            if any(norm_key(label) in keys for label in ppt_shape_labels(picture))
        ]
        candidates.append(labelled + [picture for picture in matching if picture not in labelled])
    holder: dict[int, int] = {}  # the name each taken picture, by its position, is held for

    def assign(name: int, seen: set[int]) -> bool:
        # A name takes a free picture, or one whose holder can move to another.
        for picture in candidates[name]:
            position = pictures.index(picture)
            if position in seen:
                continue
            seen.add(position)
            if position not in holder or assign(holder[position], seen):
                holder[position] = name
                return True
        return False

    if not all(assign(name, set()) for name in range(len(names))):
        return None
    chosen = {name: position for position, name in holder.items()}
    return [pictures[chosen[name]] for name in range(len(names))]


def check_ppt_pictures_share_offset(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require the named pictures to line up on one edge."""
    pictures = sourced_pictures(doc, rule, context)
    edge = str(rule.params.get("edge", "top"))
    if pictures is None or edge not in ("top", "left"):
        return False
    offsets = []
    for picture in pictures:
        transform = picture_transform(doc, slide_index(rule), picture)
        if transform is None:
            return False
        offsets.append(transform[1] if edge == "top" else transform[0])
    return all(abs(offset - offsets[0]) <= OFFSET_TOLERANCE_EMU for offset in offsets[1:])


def check_ppt_pictures_equal_gaps(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require equal horizontal gaps between the named pictures, in order."""
    pictures = sourced_pictures(doc, rule, context)
    if pictures is None:
        return False
    transforms = [picture_transform(doc, slide_index(rule), picture) for picture in pictures]
    if any(transform is None for transform in transforms):
        return False
    return gaps_are_equal(transforms)


def gaps_are_equal(transforms: list[tuple[int, int, int, int]]) -> bool:
    """Whether pictures, left to right in the order given, stand equally far apart.

    The gap has to be one the audience sees: pictures that touch or overlap
    are piled together, not spaced, however equal their zero gaps are.
    """
    gaps = [
        right[0] - (left[0] + left[2])
        for left, right in zip(transforms, transforms[1:])
    ]
    return (
        bool(gaps)
        and gaps[0] > OFFSET_TOLERANCE_EMU
        and all(abs(gap - gaps[0]) <= OFFSET_TOLERANCE_EMU for gap in gaps[1:])
    )


def check_ppt_slide_pictures_equal_gaps(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Require every direct picture on one slide to have equal horizontal gaps."""
    slide = slide_index(rule)
    if slide is None:
        return False
    pictures = pictures_on_slide(doc, slide)
    if len(pictures) < 3:
        return False
    transforms = [picture_transform(doc, slide, picture) for picture in pictures]
    if any(transform is None for transform in transforms):
        return False
    return gaps_are_equal(sorted(transforms, key=lambda transform: transform[0]))


def check_ppt_pictures_symmetric(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require two pictures to stand equally far from opposite slide edges."""
    slide = slide_index(rule)
    left_name = str(rule.params.get("left_source") or "")
    right_name = str(rule.params.get("right_source") or "")
    if slide is None or not left_name or not right_name:
        return False
    pictures = pictures_of_files(doc, context, slide, [left_name, right_name])
    if pictures is None:
        return False
    distances = [
        picture_edge_cm(doc, slide, picture, edge) for picture, edge in zip(pictures, ("left", "right"))
    ]
    if distances[0] is None or distances[1] is None:
        return False
    return numbers_close(distances[0], distances[1], CENTIMETER_TOLERANCE)


# ---------------------------------------------------------------------------
# Picture size, position, shape, and format
# ---------------------------------------------------------------------------


def picture_extent_matches(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
    dimension: str,
) -> bool:
    """Compare one dimension of the selected pictures against ``expected_cm``."""
    expected = rule.params.get("expected_cm")
    comparison = rule.params.get("comparison", "equals")
    if not isinstance(expected, (int, float)) or isinstance(expected, bool):
        return False
    return any(
        (actual := picture_extent_cm(doc, slide_index(rule), picture, dimension)) is not None
        and measure_matches(actual, float(expected), comparison, CENTIMETER_TOLERANCE)
        for picture in selected_pictures(doc, rule, context)
    )


def check_ppt_picture_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the displayed width of the selected picture in centimetres."""
    return picture_extent_matches(doc, rule, context, "width")


def check_ppt_picture_height(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the displayed height of the selected picture in centimetres."""
    return picture_extent_matches(doc, rule, context, "height")


def check_ppt_picture_offset(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how far the selected picture stands from one slide edge."""
    expected = rule.params.get("expected_cm")
    edge = str(rule.params.get("edge", "top"))
    comparison = rule.params.get("comparison", "equals")
    if not isinstance(expected, (int, float)) or isinstance(expected, bool) or edge not in EDGES:
        return False
    return any(
        (actual := picture_edge_cm(doc, slide_index(rule), picture, edge)) is not None
        and measure_matches(actual, float(expected), comparison, CENTIMETER_TOLERANCE)
        for picture in selected_pictures(doc, rule, context)
    )


CROP_SIDES = {"left": "l", "top": "t", "right": "r", "bottom": "b"}
"""The side of a picture a crop trims, as ``a:srcRect`` names its attribute."""
SCALE_DIMENSIONS = ("width", "height", "both")
PICTURE_ASPECT_TOLERANCE = 0.01
"""How far, relative to the image's own proportions, a picture may be stretched
and still keep them: a resize LibreOffice or PowerPoint makes with the ratio
locked lands within a fraction of this once stored as whole EMUs."""
SCALE_TOLERANCE = 0.01
"""The window for a scale factor: one percentage point of the original size."""


def picture_crop_percent(picture: ET.Element, side: str) -> float:
    """How much of the image one side of a picture trims away, in percent.

    ``a:srcRect`` states each side as a DrawingML percentage: thousandths of
    a percent in a Transitional file, ``"15%"`` in a Strict one.
    """
    source_rect = first_child(picture_fill(picture), "srcRect", ns=DRAWINGML_NS)
    raw = dml_percentage_value(unqualified_attr(source_rect, CROP_SIDES[side], None))
    return 0.0 if raw is None else float(raw) / THOUSANDTHS_PER_PERCENT


def check_ppt_picture_crop(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how much of its image one side of the selected picture crops away.

    Asking for a crop, one selected picture cropping that way meets it. A
    crop an uncropped picture meets, such as none, is met by deleting the
    picture too, so it is read off the seed's pictures, still there
    (:func:`kept_pictures_rules`), and every selected picture has to meet it:
    otherwise an uncropped picture added beside the cropped one, or one of
    two cropped pictures uncropped, would meet "no crop" while a picture the
    task meant is still cropped.
    """
    side = str(rule.params.get("side") or "")
    expected = rule.number("expected_percent")
    comparison = rule.params.get("comparison", "equals")
    if side not in CROP_SIDES or expected is None:
        return False
    untouched = measure_matches(0.0, expected, comparison, WHOLE_PERCENT_TOLERANCE)

    def met(rule: RuleDefinition) -> bool:
        answers = [
            measure_matches(picture_crop_percent(picture, side), expected, comparison, WHOLE_PERCENT_TOLERANCE)
            for picture in selected_pictures(doc, rule)
        ]
        return bool(answers) and (all(answers) if untouched else any(answers))

    rules = kept_pictures_rules(doc, rule, context) if untouched else [rule]
    return bool(rules) and all(met(rule) for rule in rules)


def check_ppt_picture_aspect_preserved(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that the selected picture shows its image in the image's own proportions.

    What is compared is the part of the image left after cropping, against the
    rectangle the picture is drawn in.
    """
    slide = slide_index(rule)
    if slide is None:
        return False
    for picture in selected_pictures(doc, rule, context):
        transform = picture_transform(doc, slide, picture)
        paths = picture_image_paths(doc, slide, picture)
        pixels = ppt_image_pixel_size(doc.read_bytes(paths[0])) if paths else None
        # A rectangle with no height has no proportions to compare.
        if transform is None or not transform[3] or not pixels or not all(pixels):
            continue
        cropped_width = picture_crop_percent(picture, "left") + picture_crop_percent(picture, "right")
        cropped_height = picture_crop_percent(picture, "top") + picture_crop_percent(picture, "bottom")
        shown_width = pixels[0] * (1 - cropped_width / 100)
        shown_height = pixels[1] * (1 - cropped_height / 100)
        if shown_width <= 0 or shown_height <= 0:
            continue
        drawn = transform[2] / transform[3]
        if abs(drawn / (shown_width / shown_height) - 1) <= PICTURE_ASPECT_TOLERANCE:
            return True
    return False


def check_ppt_picture_scaled(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the selected picture's size as a fraction of its size in the seed.

    The picture is the one at ``picture_index`` on the same slide in both
    files, so a resize is judged against the picture that was resized.
    """
    seed = context.seed_document() if context is not None else None
    dimension = str(rule.params.get("dimension") or "both")
    expected = rule.number("expected_factor")
    comparison = rule.params.get("comparison", "equals")
    if seed is None or dimension not in SCALE_DIMENSIONS or expected is None or expected <= 0:
        return False
    before = selected_pictures(seed, rule)
    after = selected_pictures(doc, rule)
    if len(before) != 1 or len(after) != 1:
        return False
    slide = slide_index(rule)
    old, new = picture_transform(seed, slide, before[0]), picture_transform(doc, slide, after[0])
    if old is None or new is None:
        return False
    sizes = {"width": (old[2], new[2]), "height": (old[3], new[3])}
    wanted = ("width", "height") if dimension == "both" else (dimension,)
    # A seed picture with no extent along a dimension has no scale to take a factor of.
    return all(
        sizes[name][0] > 0
        and measure_matches(sizes[name][1] / sizes[name][0], expected, comparison, SCALE_TOLERANCE)
        for name in wanted
    )


PRESET_GEOMETRY_TOKEN = re.compile(r"[a-zA-Z][A-Za-z0-9]*")


def picture_geometry_token(picture: ET.Element) -> str:
    """The ``a:prstGeom@prst`` token one picture is cropped to."""
    properties = first_child(picture, "spPr", ns=PRESENTATIONML_NS)
    geometry = first_child(properties, "prstGeom", ns=DRAWINGML_NS)
    return unqualified_attr(geometry, "prst", "") or ""


def check_ppt_picture_geometry(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the preset shape the selected picture is cropped to.

    ``a:prstGeom@prst`` holds a plain ``ST_ShapeType`` token, so a rule states
    the token itself and every preset the format defines is reachable. A rule
    that states no token requires only that the picture has a preset shape.
    """
    wanted = str(rule.params.get("expected_geometry") or "").strip()
    if wanted and PRESET_GEOMETRY_TOKEN.fullmatch(wanted) is None:
        return False
    return any(
        (token := picture_geometry_token(picture))
        and (not wanted or token == wanted)
        for picture in selected_pictures(doc, rule, context)
    )


def check_ppt_picture_rotation(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the clockwise rotation of the selected picture, in degrees.

    A picture stating no ``a:xfrm@rot`` is upright, 0 degrees, and a turn is
    compared around the circle, so -30 degrees is 330. The turn is the one
    the picture is drawn with (:func:`ppt_drawn_turn`): a picture in a
    placeholder stating no transform is turned as its layout's is, and one
    inside a group is turned with the group.

    The two mirrorings are part of the drawn turn, not discarded from it: a
    picture flipped both horizontally and vertically is drawn as one turned a
    half turn, so a 180 degree rotation and a both-way flip - visually the
    same - agree. A single flip (horizontal or vertical, not both) is a
    reflection no rotation reproduces, so a picture left a mirror image of
    itself matches no asked rotation.

    Asking for a turn, one selected picture drawn with it meets it. Upright,
    the turn an unturned picture has, is met by deleting the picture too, so
    it is read off the seed's pictures, still there
    (:func:`kept_pictures_rules`), and every selected picture has to be
    upright: otherwise an upright picture added beside the turned one, or
    one of two turned pictures straightened, would meet it while a picture
    the task meant is still turned.
    """
    expected = rule.params.get("expected_degrees")
    if not isinstance(expected, (int, float)) or isinstance(expected, bool):
        return False

    def at_expected(degrees: float) -> bool:
        distance = abs(degrees - float(expected)) % 360
        return min(distance, 360 - distance) <= DEGREE_TOLERANCE

    untouched = at_expected(0)

    def met(rule: RuleDefinition) -> bool:
        slide = slide_index(rule)
        if slide is None:
            return False
        parents = ppt_parent_index(ppt_shape_tree(doc, slide))

        def turned(picture: ET.Element) -> bool:
            turn = ppt_drawn_turn(doc, slide, picture, parents)
            if turn is None:
                return False
            degrees, flip_h, flip_v = turn
            if flip_h != flip_v:
                return False
            if flip_h and flip_v:
                degrees += 180
            return at_expected(degrees)

        answers = [turned(picture) for picture in selected_pictures(doc, rule, context)]
        return bool(answers) and (all(answers) if untouched else any(answers))

    rules = kept_pictures_rules(doc, rule, context) if untouched else [rule]
    return bool(rules) and all(met(rule) for rule in rules)


def picture_effects(picture: ET.Element) -> set[str]:
    """The kinds of effect one picture is drawn with.

    Each effect has to show (:func:`ppt_effect_shows`): a shadow lying
    exactly under the picture, a glow of radius 0 or one in a fully
    transparent colour draws nothing. A 3-D rotation is a camera that turns
    the picture (:func:`ppt_camera_turned`), not the front-facing camera
    PowerPoint and LibreOffice write beside every bevel.
    """
    properties = first_child(picture, "spPr", ns=PRESENTATIONML_NS)
    if properties is None:
        return set()
    scene_3d = first_child(properties, "scene3d", ns=DRAWINGML_NS)
    turned = ppt_camera_turned(scene_3d)
    present = {"rotation_3d"} if turned else set()
    effects = first_child(properties, "effectLst", ns=DRAWINGML_NS)
    for effect in effects if effects is not None else ():
        if not ppt_effect_shows(effect, turned):
            continue
        present.update(
            kind for kind, elements in PICTURE_EFFECTS.items() if local_name(effect.tag) in elements
        )
    shape_3d = first_child(properties, "sp3d", ns=DRAWINGML_NS)
    if any(
        local_name(child.tag) in ("bevelT", "bevelB") and ppt_effect_shows(child, turned)
        for child in (shape_3d if shape_3d is not None else ())
    ):
        present.add("bevel")
    return present


def check_ppt_picture_effect(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the picture effect the selected picture carries.

    A rule that names no ``effect_kind`` requires only that the picture
    carries some effect.
    """
    wanted = str(rule.params.get("effect_kind") or "").strip()
    if wanted and wanted not in set(PICTURE_EFFECTS) | {"bevel", "rotation_3d"}:
        return False
    return any(
        (present := picture_effects(picture))
        and (not wanted or wanted in present)
        for picture in selected_pictures(doc, rule, context)
    )


def check_ppt_picture_outline_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check the outline colour of the selected picture.

    The colour is the one the outline's solid fill renders as, so a theme
    swatch is resolved through the slide's colour map and theme, and a task
    naming a theme slot is answered by the hex that slot renders as.
    """
    expected = str(rule.params.get("expected_color") or "")
    slide = slide_index(rule)
    if not expected or slide is None:
        return False
    master_path = ppt_slide_master_path(doc, slide)
    color_map = ppt_slide_color_map(doc, slide)
    for picture in selected_pictures(doc, rule, context):
        properties = first_child(picture, "spPr", ns=PRESENTATIONML_NS)
        outline = first_child(properties, "ln", ns=DRAWINGML_NS)
        fill = first_child(outline, "solidFill", ns=DRAWINGML_NS)
        values = ppt_color_values(fill, doc=doc, master_path=master_path, color_map=color_map)
        if ppt_colors_answer(values, expected, doc, master_path, color_map=color_map):
            return True
    return False


def picture_blip(picture: ET.Element) -> ET.Element | None:
    """The ``a:blip`` a picture draws its image from, where its colour adjustments are stated."""
    return first_child(picture_fill(picture), "blip", ns=DRAWINGML_NS)


def blip_transparency_percent(blip: ET.Element | None) -> float | None:
    """How transparent an image fill is drawn, in percent, or None when there is no image.

    A blip stating no ``a:alphaModFix`` is drawn opaque, 0 percent, and so is
    one whose ``a:alphaModFix`` leaves ``amt`` to its schema default of
    100% opacity: LibreOffice writes no ``a:alphaModFix`` for an opaque
    picture, so a picture set back to 0% transparency states none.
    """
    if blip is None:
        return None
    alpha = first_child(blip, "alphaModFix", ns=DRAWINGML_NS)
    if alpha is None or unqualified_attr(alpha, "amt", None) is None:
        return 0.0
    return ppt_blip_transparency_percent(blip)


def picture_transparency_percent(picture: ET.Element) -> float | None:
    """How transparent a picture is drawn, in percent (:func:`blip_transparency_percent`)."""
    return blip_transparency_percent(picture_blip(picture))


def check_ppt_picture_transparency(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how transparent the selected picture is drawn, in percent.

    PowerPoint's Picture Transparency and LibreOffice's image transparency
    both write the opacity left as ``a:blip/a:alphaModFix@amt``, so 35%
    transparent is ``amt="65000"``; a picture stating none is opaque.

    A rule naming one picture, by picture_index or source_file, asks about
    that picture. A rule naming neither asks about every picture on the
    slide, and each has to match: otherwise an opaque picture added beside a
    transparent one would meet "0%" while the picture the task meant is
    unchanged. "0%" is met by deleting the picture too, so it is read off
    the seed's pictures, still there (:func:`kept_pictures_rules`).
    """
    expected = rule.number("expected_percent")
    if expected is None or not 0 <= expected <= 100:
        return False

    def matches(picture: ET.Element) -> bool:
        actual = picture_transparency_percent(picture)
        return actual is not None and numbers_close(actual, expected, WHOLE_PERCENT_TOLERANCE)

    def met(rule: RuleDefinition) -> bool:
        pictures = selected_pictures(doc, rule)
        if rule.params.get("picture_index") is None and not rule.params.get("source_file"):
            return bool(pictures) and all(matches(picture) for picture in pictures)
        return any(matches(picture) for picture in pictures)

    untouched = numbers_close(0.0, expected, WHOLE_PERCENT_TOLERANCE)
    rules = kept_pictures_rules(doc, rule, context) if untouched else [rule]
    return bool(rules) and all(met(rule) for rule in rules)


def slide_has_selected_picture(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide places the picture picture_index selects, or any picture
    when it selects none: the picture whose format the rule sets."""
    return bool(selected_pictures(doc, rule))


PPT_IMAGE_PROPERTIES_URI = "{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"
"""The ``a:ext@uri`` under which PowerPoint 2010 and later states a picture's artistic
effects, colour saturation, corrections and background removal."""
PPT_IMAGE_EFFECTS_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
"""The ``a14`` namespace those effects are written in."""
PPT_PICTURE_ADJUSTMENTS = ("grayscale", "recolor", "brightness", "contrast", "background_removal")
"""What the Picture Format tab's Color, Corrections and Remove Background do to a picture."""


def picture_image_effects(blip: ET.Element | None) -> list[ET.Element]:
    """The ``a14:imgEffect`` children a picture's image properties extension states."""
    extensions = first_child(blip, "extLst", ns=DRAWINGML_NS)
    effects = []
    for extension in child_elements(extensions, "ext", ns=DRAWINGML_NS):
        if unqualified_attr(extension, "uri", "").upper() != PPT_IMAGE_PROPERTIES_URI:
            continue
        for properties in child_elements(extension, "imgProps", ns=PPT_IMAGE_EFFECTS_NS):
            for layer in child_elements(properties, "imgLayer", ns=PPT_IMAGE_EFFECTS_NS):
                for effect in child_elements(layer, "imgEffect", ns=PPT_IMAGE_EFFECTS_NS):
                    effects.extend(child_elements(effect))
    return effects


def picture_correction_percent(blip: ET.Element | None, name: str) -> float | None:
    """How far a picture's brightness or contrast is moved, in percent, 0 when unchanged.

    PowerPoint 2010 and later write the correction as
    ``a14:brightnessContrast``; the first edition's ``a:lum``, which
    LibreOffice writes, says the same in the same thousandths of a percent.
    The first that states the value decides.
    """
    holders = [
        effect
        for effect in picture_image_effects(blip)
        if effect.tag == f"{{{PPT_IMAGE_EFFECTS_NS}}}brightnessContrast"
    ] + child_elements(blip, "lum", ns=DRAWINGML_NS)
    stated = next(
        (value for holder in holders if (value := unqualified_attr(holder, name, None)) is not None),
        "0",
    )
    raw = dml_percentage_value(stated)
    if raw is None or not -100000 <= raw <= 100000:
        return None
    return float(raw) / THOUSANDTHS_PER_PERCENT


def picture_adjusted(blip: ET.Element | None, adjustment: str) -> bool:
    """Whether a picture is drawn greyscale, recoloured, or with its background removed.

    Greyscale is ``a:grayscl`` or a colour saturation of 0; recolouring is an
    ``a:duotone`` of two colours, which every tinted Recolor preset writes,
    an ``a:clrRepl``, or the ``a:biLevel`` the Recolor gallery's Black and
    White presets write; a removed background is ``a14:backgroundRemoval``.
    """
    effects = picture_image_effects(blip)
    if adjustment == "grayscale":
        return first_child(blip, "grayscl", ns=DRAWINGML_NS) is not None or any(
            effect.tag == f"{{{PPT_IMAGE_EFFECTS_NS}}}saturation"
            and dml_percentage_value(unqualified_attr(effect, "sat", "100000")) == 0
            for effect in effects
        )
    if adjustment == "recolor":
        duotone = first_child(blip, "duotone", ns=DRAWINGML_NS)
        return (duotone is not None and len(child_elements(duotone)) == 2) or any(
            first_child(blip, name, ns=DRAWINGML_NS) is not None for name in ("clrRepl", "biLevel")
        )
    return any(effect.tag == f"{{{PPT_IMAGE_EFFECTS_NS}}}backgroundRemoval" for effect in effects)


def check_ppt_picture_adjustment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check a colour adjustment of the selected picture.

    ``grayscale``, ``recolor`` and ``background_removal`` are on or off
    (:func:`picture_adjusted`). ``brightness`` and ``contrast`` are how far
    the correction moves the picture, in percent (:func:`picture_correction_percent`);
    without ``expected_percent`` they ask only whether it moves it at all.
    What an unadjusted picture shows -- no adjustment, or a correction of
    0% -- has to hold for every selected picture, and is met by deleting the
    picture too, so it is read off the seed's pictures, still there
    (:func:`kept_pictures_rules`); asking that a picture is adjusted, for one
    of them. Otherwise an unadjusted picture added beside the brightened one
    would meet "0%" while the picture the task meant is unchanged.
    """
    adjustment = stated_choice(rule.params.get("adjustment"), PPT_PICTURE_ADJUSTMENTS)
    expected = rule.boolean("expected_present", default=True)
    percent = rule.number("expected_percent")
    if not adjustment or expected is None:
        return False
    if "expected_percent" in rule.params and (
        percent is None or adjustment not in ("brightness", "contrast") or not expected
    ):
        return False
    untouched = not expected or (percent is not None and numbers_close(percent, 0.0, WHOLE_PERCENT_TOLERANCE))

    def answers(picture: ET.Element) -> bool:
        blip = picture_blip(picture)
        if blip is None:
            return False
        if adjustment in ("brightness", "contrast"):
            actual = picture_correction_percent(blip, "bright" if adjustment == "brightness" else "contrast")
            if actual is None:
                return False
            if percent is not None:
                return numbers_close(actual, percent, WHOLE_PERCENT_TOLERANCE)
            return (abs(actual) > WHOLE_PERCENT_TOLERANCE) is expected
        return picture_adjusted(blip, adjustment) is expected

    def met(rule: RuleDefinition) -> bool:
        pictures = selected_pictures(doc, rule)
        if not pictures:
            return False
        if untouched:
            return all(answers(picture) for picture in pictures)
        return any(answers(picture) for picture in pictures)

    rules = kept_pictures_rules(doc, rule, context) if untouched else [rule]
    return bool(rules) and all(met(rule) for rule in rules)


# ---------------------------------------------------------------------------
# Slide, layout, and master backgrounds
# ---------------------------------------------------------------------------


def part_background(doc: OpenXmlPackage, part_path: str) -> ET.Element | None:
    """The ``p:bg`` one part sets as its own background."""
    root = doc.xml(part_path) if part_path else None
    common_slide_data = first_child(root, "cSld", ns=PRESENTATIONML_NS)
    return first_child(common_slide_data, "bg", ns=PRESENTATIONML_NS)


def part_background_blip(doc: OpenXmlPackage, part_path: str) -> tuple[ET.Element | None, str]:
    """The picture fill one part sets as its own background, and the part its image is related from.

    ``p:bgPr`` states the fill on the part itself. ``p:bgRef`` -- what the
    Background Styles gallery writes -- selects one of the theme's fill
    styles instead, from 1001 up among its background fills and from 1
    among its fills, 0 and 1000 naming none; a picture there is related from
    the theme part, which LibreOffice and PowerPoint both draw.
    """
    background = part_background(doc, part_path)
    properties = first_child(background, "bgPr", ns=PRESENTATIONML_NS)
    if properties is not None:
        fill = first_child(properties, "blipFill", ns=DRAWINGML_NS)
        return first_child(fill, "blip", ns=DRAWINGML_NS), part_path
    reference = first_child(background, "bgRef", ns=PRESENTATIONML_NS)
    index = xsd_unsigned_int_value(unqualified_attr(reference, "idx", None))
    if reference is None or index is None or index in (0, 1000):
        return None, ""
    theme_path = ppt_related_part_path(doc, background_master_path(doc, part_path), "theme")
    styles = first_descendant(
        doc.xml(theme_path) if theme_path else None, "bgFillStyleLst" if index > 1000 else "fillStyleLst"
    )
    entries = child_elements(styles)
    position = index - 1001 if index > 1000 else index - 1
    fill = entries[position] if 0 <= position < len(entries) else None
    if fill is None or fill.tag != qname(DRAWINGML_NS, "blipFill"):
        return None, ""
    return first_child(fill, "blip", ns=DRAWINGML_NS), theme_path


def background_master_path(doc: OpenXmlPackage, part_path: str) -> str:
    """The slide master whose theme one slide, layout or master part uses."""
    root = doc.xml(part_path) if part_path else None
    kind = local_name(root.tag) if root is not None else ""
    if kind == "sldMaster":
        return part_path
    if kind == "sld":
        part_path = ppt_related_part_path(doc, part_path, "slideLayout")
    return ppt_related_part_path(doc, part_path, "slideMaster")


def slide_background_parts(doc: OpenXmlPackage, slide: int) -> list[str]:
    """The parts a slide's background can come from, nearest first.

    A slide without its own ``p:bg`` shows the background of the layout it
    applies, and a layout without one shows the master's.
    """
    slide_path = doc.ppt_slide_path(slide) or ""
    if not slide_path:
        return []
    layout_path = ppt_related_part_path(doc, slide_path, "slideLayout")
    master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    return [path for path in (slide_path, layout_path, master_path) if path]


def effective_background_part(doc: OpenXmlPackage, slide: int) -> str:
    """The part whose background a slide shows: the nearest that states one.

    A part stating any ``p:bg`` covers the parts behind it, so a slide with a
    solid background of its own does not show its layout's picture.
    """
    return next(
        (
            part_path
            for part_path in slide_background_parts(doc, slide)
            if part_background(doc, part_path) is not None
        ),
        "",
    )


def effective_background_image(
    doc: OpenXmlPackage,
    slide: int,
) -> tuple[list[str], list[str]] | None:
    """The image parts and the linked files the background picture a slide shows is drawn from.

    They are read as a picture's are (:func:`blip_identifiers`), an SVG's
    ``asvg:svgBlip`` included. None when the background is no picture, or
    one whose image cannot be reached.
    """
    blip, owner = part_background_blip(doc, effective_background_part(doc, slide))
    if blip is None:
        return None
    paths, external = relationship_sources(doc, owner, blip_identifiers(blip))
    return (paths, external) if paths or external else None


def check_ppt_slide_background_image(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require the background a slide shows to be a picture.

    With ``source_file`` the background picture must be that image file,
    compared by its bytes (:func:`ppt_source_contents`).
    """
    slide = slide_index(rule)
    selected = None if slide is None else effective_background_image(doc, slide)
    if selected is None:
        return False
    wanted = str(rule.params.get("source_file") or "")
    if not wanted:
        return True
    return embeds_file(doc, context, wanted, *selected)


def check_ppt_slides_share_background_image(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Require two slides to show one and the same background picture.

    The picture is compared by its bytes, since two media parts can hold the
    same image and the audience sees the same picture either way; a linked
    picture is compared by the file it links to.
    """
    first = rule.params.get("first_slide")
    second = rule.params.get("second_slide")
    selections = []
    for raw in (first, second):
        index = raw if isinstance(raw, int) and not isinstance(raw, bool) else xsd_int_value(str(raw))
        if index is None or index < 1:
            return False
        selection = effective_background_image(doc, index)
        if selection is None:
            return False
        paths, external = selection
        selections.append({doc.read_bytes(path) for path in paths[:1]} | set(external[:1]))
    return bool(selections[0] & selections[1])


def check_ppt_slide_background_transparency(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how transparent the background picture of a slide is (:func:`blip_transparency_percent`)."""
    slide = slide_index(rule)
    if slide is None:
        return False
    blip, _owner = part_background_blip(doc, effective_background_part(doc, slide))
    return transparency_matches(blip_transparency_percent(blip), rule)


def transparency_matches(actual: float | None, rule: RuleDefinition) -> bool:
    """Compare a transparency percentage against ``expected_percent``.

    Without ``expected_percent`` the picture has to be drawn transparent at
    all: an ``a:alphaModFix`` leaving full opacity looks the same as none.
    """
    if actual is None:
        return False
    expected = rule.params.get("expected_percent")
    if expected is None:
        return actual > THOUSANDTH_PERCENT_TOLERANCE
    if not isinstance(expected, (int, float)) or isinstance(expected, bool):
        return False
    return numbers_close(actual, float(expected), THOUSANDTH_PERCENT_TOLERANCE)


def presentation_layout_paths(doc: OpenXmlPackage) -> list[str]:
    """The layout parts the presentation's slide masters own, in the order they list them.

    The presentation lists its masters in ``p:sldMasterIdLst`` and each
    master relates the layouts it owns. A layout part no listed master
    relates is left over in the package: PowerPoint and LibreOffice offer it
    nowhere, and no slide is laid out on it.
    """
    root = doc.xml("ppt/presentation.xml")
    relationships = doc.rels("ppt/presentation.xml")
    layout_type = relationship_uri("slideLayout")
    paths: list[str] = []
    masters = child_elements(
        first_child(root, "sldMasterIdLst", ns=PRESENTATIONML_NS), "sldMasterId", ns=PRESENTATIONML_NS
    )
    for entry in masters:
        master_path = relationships.get(ns_attr(entry, REL_NS, "id", ""), {}).get("path", "")
        if not master_path or not doc.has(master_path):
            continue
        for relationship in doc.rels(master_path).values():
            path = relationship.get("path", "")
            if relationship.get("type") == layout_type and doc.has(path) and path not in paths:
                paths.append(path)
    return paths


def named_layout_paths(doc: OpenXmlPackage, rule: RuleDefinition) -> list[str]:
    """The layout parts a rule addresses: through a slide, or by name among the layouts
    the presentation's masters own (:func:`presentation_layout_paths`)."""
    slide = slide_index(rule)
    if slide is not None:
        path = ppt_layout_path(doc, slide)
        return [path] if path else []
    wanted = str(rule.params.get("layout_name") or "")
    if not norm_key(wanted):
        return []
    paths = []
    for path in presentation_layout_paths(doc):
        root = doc.xml(path)
        common_slide_data = first_child(root, "cSld", ns=PRESENTATIONML_NS)
        if compare_layout_name(
            unqualified_attr(common_slide_data, "name", ""),
            wanted,
            layout_type=unqualified_attr(root, "type", ""),
        ):
            paths.append(path)
    return paths


def check_ppt_layout_picture_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require the addressed layout to place a picture of its own.

    A logo repeated on every slide belongs on the layout rather than on the
    slides, so the picture is looked for in the layout's own shape tree.
    """
    return any(
        part_pictures(doc, path)
        for path in named_layout_paths(doc, rule)
    )


def check_ppt_layout_picture_transparency(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how transparent a picture on the addressed layout is (:func:`blip_transparency_percent`)."""
    return any(
        transparency_matches(picture_transparency_percent(picture), rule)
        for path in named_layout_paths(doc, rule)
        for picture in part_pictures(doc, path)
    )


def part_drawn_rectangle(
    doc: OpenXmlPackage, part_path: str, shape: ET.Element
) -> tuple[int, int, int, int] | None:
    """The rectangle an object of a layout or master is drawn in, in EMUs: its own,
    mapped through every group it is inside (:func:`ppt_group_child_rectangle`)."""
    parents = ppt_parent_index(ppt_part_shape_tree(doc, part_path))
    rectangle = ppt_object_transform(shape)
    ancestor = parents.get(shape)
    while rectangle is not None and ancestor is not None:
        if local_name(ancestor.tag) == "grpSp":
            rectangle = ppt_group_child_rectangle(rectangle, ancestor)
        ancestor = parents.get(ancestor)
    return rectangle


def check_ppt_layout_picture_position(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require the picture behind a slide to sit in a named half of the slide.

    The picture is the layout's own, or the master's when the layout places
    none, because a slide shows both -- unless it hides them: a slide hiding
    background graphics (``showMasterSp="0"``) draws neither, and a layout
    hiding them draws none of the master's, so the slide has no picture
    behind it to place. Its centre decides which half it is in, so a picture
    wider than the slide's half is where the audience sees it.
    """
    slide = slide_index(rule)
    horizontal = str(rule.params.get("horizontal") or "")
    vertical = str(rule.params.get("vertical") or "")
    if slide is None or (not horizontal and not vertical):
        return False
    if horizontal and horizontal not in HORIZONTAL_REGIONS:
        return False
    if vertical and vertical not in VERTICAL_REGIONS:
        return False
    slide_path = doc.ppt_slide_path(slide) or ""
    if not slide_path or not ppt_part_shows_master_shapes(doc, slide_path):
        return False
    layout_path = ppt_layout_path(doc, slide)
    part_path = layout_path
    if not part_pictures(doc, layout_path):
        if not ppt_part_shows_master_shapes(doc, layout_path):
            return False
        part_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    pictures = part_pictures(doc, part_path)
    size = ppt_slide_size(doc)
    if not pictures or size is None:
        return False
    transform = part_drawn_rectangle(doc, part_path, pictures[0])
    if transform is None:
        return False
    x, y, width, height = transform
    slide_width, slide_height = size
    if horizontal == "left" and not x + width / 2 < slide_width / 2:
        return False
    if horizontal == "right" and not x + width / 2 > slide_width / 2:
        return False
    if vertical == "top" and not y + height / 2 < slide_height / 2:
        return False
    if vertical == "bottom" and not y + height / 2 > slide_height / 2:
        return False
    return True


def slide_master_path(doc: OpenXmlPackage, slide: int) -> str:
    """The master of a slide's layout."""
    return ppt_related_part_path(doc, ppt_layout_path(doc, slide), "slideMaster")


def master_places_picture(doc: OpenXmlPackage, slide: int) -> bool:
    """Whether the master of a slide's layout places a picture of its own, groups included."""
    return bool(part_pictures(doc, slide_master_path(doc, slide)))


def part_picture_images(doc: OpenXmlPackage, part_path: str, pictures: list[ET.Element]) -> set[bytes]:
    """The bytes of the image each of some pictures of one part shows."""
    images = set()
    for picture in pictures:
        paths, _external = part_picture_sources(doc, part_path, picture)
        images.update(doc.read_bytes(path) for path in paths[:1])
    return images


def slide_shown_pictures(doc: OpenXmlPackage, slide: int) -> list[tuple[str, ET.Element]]:
    """Every picture a slide shows, with the part placing it.

    That is the slide's own pictures, its layout's unless the slide hides
    background graphics (``showMasterSp="0"``), and its master's unless the
    slide or the layout hides them. A placeholder on a layout or a master is
    a slot the slide fills, not a picture it shows.
    """
    slide_path = doc.ppt_slide_path(slide) or ""
    layout_path = ppt_layout_path(doc, slide)
    shown = [(slide_path, picture) for picture in part_pictures(doc, slide_path)]
    if not ppt_part_shows_master_shapes(doc, slide_path):
        return shown
    behind = [layout_path]
    if ppt_part_shows_master_shapes(doc, layout_path):
        behind.append(slide_master_path(doc, slide))
    for path in behind:
        shown.extend(
            (path, picture) for picture in part_pictures(doc, path) if not ppt_placeholder(picture)[0]
        )
    return shown


def master_picture_slides(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    seed: OpenXmlPackage | None = None,
) -> list[tuple[int, bool]]:
    """Each addressed slide whose master places a picture, and whether the slide shows it.

    The master's picture, the logo, is its image: the images the master's
    pictures show, or, when the master places none any more but the seed's
    master at that slide did, the seed's. A slide shows the logo when a
    picture it shows (:func:`slide_shown_pictures`) is that image, so a logo
    moved onto the layout or grouped on the master is still shown, and one
    hidden with the master's graphics or deleted is not. When no image can
    be read, any picture the slide shows from its layout or master stands in
    for the logo. A slide whose master, and whose seed master, place no
    picture is not listed.
    """
    found = []
    for slide in ppt_slide_indices(doc, rule.params.get("slide")):
        master_path = slide_master_path(doc, slide)
        pictures = part_pictures(doc, master_path)
        logo = part_picture_images(doc, master_path, pictures)
        if not pictures:
            if seed is None or slide > seed.ppt_slide_count() or not master_places_picture(seed, slide):
                continue
            seed_master = slide_master_path(seed, slide)
            logo = part_picture_images(seed, seed_master, part_pictures(seed, seed_master))
        shown = slide_shown_pictures(doc, slide)
        if logo:
            visible = any(
                images & logo for path, picture in shown if (images := part_picture_images(doc, path, [picture]))
            )
        else:
            visible = any(path != doc.ppt_slide_path(slide) for path, _picture in shown)
        found.append((slide, visible))
    return found


def check_ppt_master_picture_shown(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check that a picture on the slide master, a logo, is shown on the slides, or hidden.

    Every addressed slide has to have a master placing a picture of its own
    (:func:`master_picture_slides`), and every one has to show it or, with
    ``expected_shown`` false, hide it. A slide whose master places no
    picture answers neither, unless the seed's master placed one there:
    deleting the logo from the master hides it as surely as hiding the
    master's graphics does, while moving it onto the layout or into a group
    leaves it shown.
    """
    expected = rule.boolean("expected_shown", default=True)
    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    seed = context.seed_document() if context is not None else None
    found = master_picture_slides(doc, rule, seed)
    if expected is None or not slides or len(found) != len(slides):
        return False
    return all(shown is expected for _slide, shown in found)


def master_picture_to_hide(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether, for a rule asking the master's picture hidden, the addressed slides' masters
    place a picture to hide; a rule asking it shown may add the picture itself."""
    if rule.params.get("expected_shown", True) is not False:
        return True
    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    return bool(slides) and len(master_picture_slides(doc, rule)) == len(slides)


# ---------------------------------------------------------------------------
# Sound and movie objects
# ---------------------------------------------------------------------------


def media_file_element(media: ET.Element) -> ET.Element | None:
    """The ``a:audioFile`` or ``a:videoFile`` a media object plays."""
    non_visual = first_child(media, "nvPicPr", ns=PRESENTATIONML_NS)
    properties = first_child(non_visual, "nvPr", ns=PRESENTATIONML_NS)
    return next(
        (
            element
            for name in ("audioFile", "videoFile")
            if (element := first_child(properties, name, ns=DRAWINGML_NS)) is not None
        ),
        None,
    )


MEDIA_RELATIONSHIP_TYPES = (
    relationship_uri("audio"),
    relationship_uri("video"),
    "http://schemas.microsoft.com/office/2007/relationships/media",
)
"""The relationship types that name a sound or a movie: ``a:audioFile`` and
``a:videoFile`` link through the first two, ``p14:media`` embeds through the third."""
MEDIA_CONTENT_TYPES = ("audio", "video")
"""The top-level media types of a part that plays: PowerPoint and LibreOffice
declare every sound and movie they store as ``audio/*`` or ``video/*``, an
unrecognised one as ``audio/unknown`` or ``video/unknown``."""
RASTER_SIGNATURES = (b"\x89PNG\r\n\x1a\n", b"GIF8", b"BM", b"\xff\xd8\xff")
"""How a PNG, GIF, BMP and JPEG image begins; no sound or movie format begins so."""


def part_is_raster_image(doc: OpenXmlPackage, path: str) -> bool:
    """Whether a package part's bytes begin as a raster image, read from their first bytes only."""
    name = doc.canonical_name(path)
    if name is None:
        return False
    with doc.zip.open(name) as stream:
        return stream.read(8).startswith(RASTER_SIGNATURES)


def media_link_resolves(doc: OpenXmlPackage, slide_path: str, media: ET.Element) -> bool:
    """Whether a media object's ``r:link`` reaches a sound or a movie that can be played.

    ``CT_AudioFile`` and ``CT_VideoFile`` define the file only through the
    required ``r:link``: an ``r:embed`` there is no schema attribute, and the
    object holding one is a picture to LibreOffice and a repair to PowerPoint.
    The link reaches either an external file or a part in the package, and
    what it reaches has to be media: a part the package declares as audio or
    video, or, for a file outside it, a link of a media relationship type. A
    link naming the poster image, or any other part, plays nothing, so the
    picture holding it is no sound or movie the audience hears or watches.
    A part the package declares no type for is judged by the relationship,
    and a part whose bytes are a raster image is a picture whatever type it
    is given: LibreOffice saves the image such a link names as
    ``audio/unknown``, and it still plays nothing.
    """
    identifier = ns_attr(media_file_element(media), REL_NS, "link", "")
    relationship = doc.rels(slide_path).get(identifier) if identifier else None
    if relationship is None:
        return False
    kind = transitional_relationship_type(relationship.get("type", ""))
    if relationship.get("mode", "") == "External":
        return kind in MEDIA_RELATIONSHIP_TYPES
    path = relationship.get("path", "")
    if not doc.has(path) or part_is_raster_image(doc, path):
        return False
    declared = ppt_part_content_type(doc, path)
    if declared:
        return declared.split("/", 1)[0].strip().lower() in MEDIA_CONTENT_TYPES
    return kind in MEDIA_RELATIONSHIP_TYPES


def media_objects(doc: OpenXmlPackage, slide: int | None, kind: str) -> list[ET.Element]:
    """The sound or movie objects one slide draws, groups' members included.

    ``kind`` is ``audio``, ``video``, or "" for both. An object is a sound or
    a movie by what it plays, the part its link reaches, before the element
    holding the link (:func:`ppt_media_kind`): python-pptx inserts a sound as
    a movie linking an ``audio/*`` part, which plays as a sound.
    """
    slide_path = doc.ppt_slide_path(slide) if slide is not None else None
    if not slide_path:
        return []
    picture_tag = qname(PRESENTATIONML_NS, "pic")
    kinds = (kind,) if kind else PPT_MEDIA_KINDS
    return [
        media
        for media in part_objects(doc, slide_path)
        if media.tag == picture_tag
        and ppt_media_kind(media, doc=doc, part_path=slide_path) in kinds
        and media_link_resolves(doc, slide_path, media)
    ]


def slide_media_objects(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    kind: str = "audio",
) -> list[ET.Element]:
    """The sound or movie objects the addressed slide holds."""
    return media_objects(doc, slide_index(rule), kind)


def check_ppt_slide_uses_audio(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require the addressed slide to hold a sound.

    With ``source_file`` the sound must be that file, recognised by its bytes
    (:func:`embeds_file`).
    """
    slide = slide_index(rule)
    if slide is None:
        return False
    objects = slide_media_objects(doc, rule)
    wanted = str(rule.params.get("source_file") or "")
    if not wanted:
        return bool(objects)
    return any(
        embeds_file(doc, context, wanted, *media_object_sources(doc, slide, media))
        for media in objects
    )


def media_object_sources(
    doc: OpenXmlPackage,
    slide: int,
    media: ET.Element,
) -> tuple[list[str], list[str]]:
    """The media parts one sound or movie object plays, and the files outside the package it links to.

    They are what its ``r:link`` names -- a part, or with "Link to File" an
    external file -- and the copy the ``p14:media`` extension embeds, which
    PowerPoint writes beside the link.
    """
    non_visual = first_child(media, "nvPicPr", ns=PRESENTATIONML_NS)
    properties = first_child(non_visual, "nvPr", ns=PRESENTATIONML_NS)
    identifiers = [ns_attr(media_file_element(media), REL_NS, "link", "")]
    extensions = first_child(properties, "extLst", ns=PRESENTATIONML_NS)
    for extension in child_elements(extensions, "ext", ns=PRESENTATIONML_NS):
        embedded = first_child(extension, "media", ns=POWERPOINT_2010_NS)
        identifiers.append(ns_attr(embedded, REL_NS, "embed", ""))
    return relationship_sources(
        doc, doc.ppt_slide_path(slide) or "", [identifier for identifier in identifiers if identifier]
    )


def check_ppt_slide_uses_video(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require the addressed slide to hold a movie.

    A sound and a movie are both stored as a picture standing in for the
    media, but the four audio rules read only the sound ones, so a deck asked
    for a video is answered by none of them. Selection works the way it does
    for a sound: with ``source_file`` the movie must be that file, recognised
    by its bytes (:func:`embeds_file`).
    """
    slide = slide_index(rule)
    if slide is None:
        return False
    objects = slide_media_objects(doc, rule, "video")
    wanted = str(rule.params.get("source_file") or "")
    if not wanted:
        return bool(objects)
    return any(
        embeds_file(doc, context, wanted, *media_object_sources(doc, slide, media))
        for media in objects
    )


def slide_media_nodes(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    kind: str,
) -> list[ET.Element]:
    """The ``p:audio`` and ``p:video`` time nodes that play the addressed slide's sounds, or its movies.

    ``kind`` is ``audio`` or ``video``. A media node plays when it is a member
    of a time node list and its ``p:cMediaNode`` targets one of the slide's
    media objects. What the object plays says whether it is timed as a sound
    or as a movie: the part its link reaches, when the package declares that
    ``audio/*`` or ``video/*`` (:func:`media_content_kind`) -- python-pptx
    times the sound it inserts under a ``p:video`` node -- and otherwise the
    node, not the file element. The sound an effect plays as it runs is a
    ``p:audio`` node too, but it targets a sound part rather than a shape,
    so it is not a sound object's node.
    """
    slide = slide_index(rule)
    timing = slide_timing(doc, slide)
    if slide is None or timing is None:
        return []
    slide_path = doc.ppt_slide_path(slide) or ""
    declared = {
        shape_identifier(media): media_content_kind(doc, slide_path, media)
        for media in media_objects(doc, slide, "")
    }
    declared.pop("", None)
    node_tags = {qname(PRESENTATIONML_NS, name) for name in PPT_MEDIA_KINDS}
    parents = ppt_parent_index(timing)
    nodes = []
    for element in timing.iter():
        holder = parents.get(element)
        if element.tag not in node_tags or holder is None or local_name(holder.tag) not in TIME_NODE_LISTS:
            continue
        media = first_child(element, "cMediaNode", ns=PRESENTATIONML_NS)
        if first_child(media, "cTn", ns=PRESENTATIONML_NS) is None:
            continue
        target = target_shape_id(first_child(media, "tgtEl", ns=PRESENTATIONML_NS))
        if target in declared and (declared[target] or local_name(element.tag)) == kind:
            nodes.append(element)
    return nodes


def media_content_kind(doc: OpenXmlPackage, slide_path: str, media: ET.Element) -> str:
    """``audio`` or ``video`` as the package declares the part a media object's link reaches,
    or "" when the link leaves the package or the part is declared neither (:func:`ppt_part_content_type`)."""
    identifier = ns_attr(media_file_element(media), REL_NS, "link", "")
    relationship = doc.rels(slide_path).get(identifier) if identifier else None
    if relationship is None or relationship.get("mode", "") == "External":
        return ""
    declared = ppt_part_content_type(doc, relationship.get("path", "")).split("/", 1)[0].strip().lower()
    return declared if declared in MEDIA_CONTENT_TYPES else ""


def media_node_data(element: ET.Element) -> ET.Element | None:
    """The ``p:cMediaNode`` of one ``p:audio`` or ``p:video`` time node."""
    return first_child(element, "cMediaNode", ns=PRESENTATIONML_NS)


def video_time_nodes(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element]:
    """The media time nodes that play the addressed slide's movies."""
    return slide_media_nodes(doc, rule, "video")


SEQUENCE_NODE_TYPES = ("mainSeq", "interactiveSeq")


def waits_for_click(common: ET.Element | None) -> bool:
    """Whether one ``p:cTn`` begins only on a click.

    It does when every begin condition it states waits for one: an
    indefinite delay with no event, an ``onClick`` event, or a trigger shape.
    A numeric delay, or an ``onBegin``, ``onEnd`` or ``onNext`` event,
    begins it without one, and so does stating no begin condition, which
    begins it with its parent. PowerPoint's form for a click group that
    starts with the slide, an indefinite delay beside an ``onBegin``, does
    not wait.
    """
    conditions = child_elements(
        first_child(common, "stCondLst", ns=PRESENTATIONML_NS), "cond", ns=PRESENTATIONML_NS
    )
    if not conditions:
        return False
    for condition in conditions:
        event = str(unqualified_attr(condition, "evt", "")).strip()
        delay = str(unqualified_attr(condition, "delay", "")).strip().lower()
        triggered = first_child(condition, "tgtEl", ns=PRESENTATIONML_NS) is not None
        if not (triggered or event == "onClick" or (not event and delay == "indefinite")):
            return False
    return True


def effect_start(node: ET.Element | None, parents: dict[ET.Element, ET.Element]) -> str:
    """Whether one timed node waits for a click, as ``on_click`` or ``automatic``.

    Every node of an interactive sequence waits for the click on its trigger.
    Any other node begins when its own ``p:cTn`` and every enclosing one up to
    the main sequence have begun, so it waits for a click when any of them
    does (:func:`waits_for_click`) and starts by itself when none does. The
    ``clickEffect`` label the animation pane records is not read: a click
    group that begins with the slide plays its effect without a click
    whatever the label says.
    """
    if node is None:
        return ""
    waits = False
    current: ET.Element | None = node
    while current is not None:
        if local_name(current.tag) == "cTn":
            kind = unqualified_attr(current, "nodeType", "")
            if kind == "interactiveSeq":
                return "on_click"
            if kind in ("mainSeq", "tmRoot"):
                break
            waits = waits or waits_for_click(current)
        current = parents.get(current)
    return "on_click" if waits else "automatic"


def media_play_starts(timing: ET.Element | None, shape_id: str) -> list[str]:
    """How the effects that start one media object playing are started.

    PowerPoint starts a sound or a movie with a ``mediacall`` effect whose
    ``p:cmd`` calls a verb of the play family on the object -- ``play`` to run
    it from where it paused, ``playFrom(t)`` to run it from a point -- and the
    start the author chose is that effect's; the media node itself always
    waits indefinitely. The verb is read as the command up to its first
    parenthesis, so ``play`` and ``playFrom(0.0)`` are both a start and
    ``pause`` or ``stop`` are not.
    """
    if timing is None or not shape_id:
        return []
    parents = ppt_parent_index(timing)
    starts = []
    for target in behavior_targets(timing):
        behavior = parents.get(target)
        command = parents.get(behavior)
        if local_name(command.tag) != "cmd" or target_shape_id(target) != shape_id:
            continue
        verb = str(unqualified_attr(command, "cmd", "")).split("(")[0].strip().lower()
        if verb not in {"play", "playfrom"}:
            continue
        start = effect_start(ppt_nearest_ancestor(command, parents, "cTn"), parents)
        if start:
            starts.append(start)
    return starts


def media_starts(doc: OpenXmlPackage, rule: RuleDefinition, kind: str) -> list[list[str]]:
    """How each of the addressed slide's sounds or movies starts playing, one list per object.

    The effects that play the object decide, and an object two effects play
    starts each way they start. A media node no effect plays starts as its
    own time node does (:func:`effect_start`): it waits for a click when its
    ``p:cTn``, or a group it sits in, waits for one, so a zero delay inside a
    click group still waits for that click.

    A sound or movie no media node times is read by the file it plays
    (:func:`media_objects`). LibreOffice writes no media node for the media
    it inserts and drops PowerPoint's bare one, which only waits for a click,
    when it saves; such an object starts as the effects that play it do, and
    with none it plays when it is clicked.
    """
    timing = slide_timing(doc, slide_index(rule))
    parents = ppt_parent_index(timing) if timing is not None else {}
    starts = []
    timed: set[str] = set()
    for media_kind in PPT_MEDIA_KINDS:
        for element in slide_media_nodes(doc, rule, media_kind):
            node = media_node_data(element)
            shape_id = target_shape_id(first_child(node, "tgtEl", ns=PRESENTATIONML_NS))
            timed.add(shape_id)
            if media_kind != kind:
                continue
            played = media_play_starts(timing, shape_id)
            own = effect_start(first_child(node, "cTn", ns=PRESENTATIONML_NS), parents)
            starts.append(played or ([own] if own else []))
    for media in slide_media_objects(doc, rule, kind):
        shape_id = shape_identifier(media)
        if shape_id and shape_id not in timed:
            starts.append(media_play_starts(timing, shape_id) or ["on_click"])
    return starts


def every_media_starts(doc: OpenXmlPackage, rule: RuleDefinition, kind: str) -> bool:
    """Whether every sound or movie of the addressed slide starts the way ``start`` asks."""
    wanted = str(rule.params.get("start") or "")
    starts = media_starts(doc, rule, kind)
    return wanted in AUDIO_STARTS and bool(starts) and all(wanted in own for own in starts)


def check_ppt_slide_video_start(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's movie waits for a click before it plays.

    A movie is timed the way a sound is, under its own ``p:video`` node
    rather than the ``p:audio`` one the four audio rules read.
    """
    return every_media_starts(doc, rule, "video")


def media_time_nodes(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element]:
    """The media time nodes that play the addressed slide's sounds."""
    return slide_media_nodes(doc, rule, "audio")


def slide_has_timed_movie(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide has a movie a well-formed ``p:video`` node plays: what the
    movie playback rules set a property of."""
    return bool(video_time_nodes(doc, rule))


def slide_has_timed_sound(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide has a sound a well-formed ``p:audio`` node plays: what the
    sound playback rules set a property of."""
    return bool(media_time_nodes(doc, rule))


def check_ppt_slide_audio_start(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether a slide's sound waits for a click before it plays.

    The start is read the way a movie's is, off the effect that plays the
    sound, off the sound's own media node when no effect plays it, and as a
    click when neither times it (:func:`media_starts`).
    """
    return every_media_starts(doc, rule, "audio")


ONE_PLAY = 1000
"""``repeatCount`` is in thousandths of a play, so a count of ``1000`` plays once."""


PPT_MEDIA_KINDS = ("audio", "video")


# ---------------------------------------------------------------------------
# Timing structure
# ---------------------------------------------------------------------------


TIME_NODE_LISTS = ("tnLst", "childTnLst", "subTnLst")
"""The ``CT_TimeNodeList`` elements: the only places a time node plays from."""

CONTAINER_TIME_NODES = {
    "par": (),
    "excl": (),
    "seq": ("prevCondLst", "nextCondLst"),
}
"""The time nodes that group others, with what may follow their one ``p:cTn``."""

BEHAVIOR_TIME_NODES = {
    "anim": ("tavLst",),
    "animClr": ("by", "from", "to"),
    "animEffect": ("progress",),
    "animMotion": ("by", "from", "to", "rCtr"),
    "animRot": (),
    "animScale": ("by", "from", "to"),
    "cmd": (),
    "set": ("to",),
}
"""The behaviours, with what may follow their ``p:cBhvr``, in schema order."""

MEDIA_TIME_NODES = ("audio", "video")

COMMON_TIME_NODE_CHILDREN = ("stCondLst", "endCondLst", "endSync", "iterate", "childTnLst", "subTnLst")
"""What a ``p:cTn`` may hold, in schema order."""

TIME_TARGETS = ("sldTgt", "sndTgt", "spTgt", "inkTgt")
SHAPE_TARGET_PARTS = ("bg", "subSp", "oleChartEl", "txEl", "graphicEl")
CONDITION_TRIGGERS = ("tgtEl", "tn", "rtn")

NODE_TYPES = (
    "clickEffect", "withEffect", "afterEffect", "mainSeq", "interactiveSeq",
    "clickPar", "withGroup", "afterGroup", "tmRoot",
)
"""``ST_TLTimeNodeType``."""


def presentation_children(element: ET.Element | None) -> list[ET.Element]:
    """The PresentationML children of one element.

    Markup of another namespace is an extension the schema lets a consumer
    skip, so it neither breaks the tree nor plays in it.
    """
    prefix = f"{{{PRESENTATIONML_NS}}}"
    return [child for child in (element if element is not None else ()) if child.tag.startswith(prefix)]


def in_schema_order(names: list[str], allowed: tuple[str, ...]) -> bool:
    """Whether child names are each allowed, once, and in the order given."""
    positions = [allowed.index(name) if name in allowed else -1 for name in names]
    return all(position >= 0 for position in positions) and all(
        earlier < later for earlier, later in zip(positions, positions[1:])
    )


def time_target_is_well_formed(target: ET.Element | None) -> bool:
    """Whether a ``p:tgtEl`` names exactly one target the schema defines."""
    children = presentation_children(target)
    if len(children) != 1 or local_name(children[0].tag) not in TIME_TARGETS:
        return False
    shape_target = children[0]
    if local_name(shape_target.tag) != "spTgt":
        return True
    if not unqualified_attr(shape_target, "spid", ""):
        return False
    parts = presentation_children(shape_target)
    if len(parts) > 1 or any(local_name(part.tag) not in SHAPE_TARGET_PARTS for part in parts):
        return False
    if parts and local_name(parts[0].tag) == "graphicEl":
        piece_tags = (qname(DRAWINGML_NS, "dgm"), qname(DRAWINGML_NS, "chart"))
        pieces = [child for child in parts[0] if child.tag in piece_tags]
        return len(pieces) == 1 and len(parts[0]) == 1
    return True


def condition_list_is_well_formed(conditions: ET.Element) -> bool:
    """Whether a condition list holds only conditions, each naming at most one trigger."""
    for condition in presentation_children(conditions):
        if local_name(condition.tag) != "cond":
            return False
        if not condition_is_well_formed(condition):
            return False
    return True


def condition_is_well_formed(condition: ET.Element) -> bool:
    """Whether one ``CT_TLTimeCondition`` holds at most one trigger it defines."""
    triggers = presentation_children(condition)
    if len(triggers) > 1 or any(local_name(trigger.tag) not in CONDITION_TRIGGERS for trigger in triggers):
        return False
    return not triggers or local_name(triggers[0].tag) != "tgtEl" or time_target_is_well_formed(triggers[0])


def common_time_node_is_well_formed(common: ET.Element | None) -> bool:
    """Whether one ``p:cTn`` holds what the schema lets it hold, with valid tokens."""
    if common is None or local_name(common.tag) != "cTn":
        return False
    preset_class = unqualified_attr(common, "presetClass", None)
    if preset_class is not None and preset_class not in PRESET_CLASSES:
        return False
    node_type = unqualified_attr(common, "nodeType", None)
    if node_type is not None and node_type not in NODE_TYPES:
        return False
    children = presentation_children(common)
    if not in_schema_order([local_name(child.tag) for child in children], COMMON_TIME_NODE_CHILDREN):
        return False
    for child in children:
        name = local_name(child.tag)
        if name in ("stCondLst", "endCondLst") and not condition_list_is_well_formed(child):
            return False
        if name == "endSync" and not condition_is_well_formed(child):
            return False
        if name == "iterate":
            shares = presentation_children(child)
            if len(shares) != 1 or local_name(shares[0].tag) not in ("tmAbs", "tmPct"):
                return False
        if name in ("childTnLst", "subTnLst") and not time_node_list_is_well_formed(child):
            return False
    return True


def time_node_is_well_formed(node: ET.Element) -> bool:
    """Whether one member of a time node list is a time node built as the schema defines."""
    name = local_name(node.tag)
    children = presentation_children(node)
    names = [local_name(child.tag) for child in children]
    if name in CONTAINER_TIME_NODES:
        return (
            names[:1] == ["cTn"]
            and in_schema_order(names[1:], CONTAINER_TIME_NODES[name])
            and all(condition_list_is_well_formed(child) for child in children[1:])
            and common_time_node_is_well_formed(children[0])
        )
    if name in BEHAVIOR_TIME_NODES:
        if names[:1] != ["cBhvr"] or not in_schema_order(names[1:], BEHAVIOR_TIME_NODES[name]):
            return False
        behavior = presentation_children(children[0])
        parts = [local_name(child.tag) for child in behavior]
        if parts[:2] != ["cTn", "tgtEl"] or not in_schema_order(parts[2:], ("attrNameLst",)):
            return False
        if any(
            local_name(attribute.tag) != "attrName"
            for part in behavior[2:]
            for attribute in presentation_children(part)
        ):
            return False
        return common_time_node_is_well_formed(behavior[0]) and time_target_is_well_formed(behavior[1])
    if name in MEDIA_TIME_NODES:
        if names != ["cMediaNode"]:
            return False
        media = presentation_children(children[0])
        return (
            [local_name(child.tag) for child in media] == ["cTn", "tgtEl"]
            and common_time_node_is_well_formed(media[0])
            and time_target_is_well_formed(media[1])
        )
    return False


def time_node_list_is_well_formed(nodes: ET.Element) -> bool:
    """Whether every member of one time node list is a well-formed time node."""
    return all(time_node_is_well_formed(node) for node in presentation_children(nodes))


def timing_is_well_formed(timing: ET.Element) -> bool:
    """Whether a slide's timing tree is built the way the schema defines it."""
    nodes = first_child(timing, "tnLst", ns=PRESENTATIONML_NS)
    return nodes is None or time_node_list_is_well_formed(nodes)


PLAYED_TIMINGS: weakref.WeakKeyDictionary[ET.Element, ET.Element] = weakref.WeakKeyDictionary()
"""The timing tree PowerPoint plays (:func:`played_timing`) for each stated
``p:timing`` that holds ``mc:AlternateContent``, built once per parsed part so
every rule walks the same elements."""


def played_timing(timing: ET.Element) -> ET.Element:
    """A copy of a timing tree with every ``mc:AlternateContent`` replaced by the branch PowerPoint takes.

    PowerPoint writes an effect that needs a PowerPoint 2010 attribute (the
    Bounce entrance's ``p14:presetBounceEnd``) as ``mc:AlternateContent``
    inside the time node list: an ``mc:Choice`` requiring ``p14`` and an
    ``mc:Fallback`` copy without it. It plays one of them
    (:func:`ppt_taken_branch`), so the members of that branch stand in the
    list in the alternate's place, where the schema checks them like any
    other member, and the branch passed over plays nothing.
    """
    alternate_tag = qname(MARKUP_COMPATIBILITY_NS, "AlternateContent")

    def resolved(element: ET.Element) -> ET.Element:
        copy = ET.Element(element.tag, dict(element.attrib))
        copy.text, copy.tail = element.text, element.tail
        for child in element:
            if child.tag != alternate_tag:
                copy.append(resolved(child))
                continue
            branch = ppt_taken_branch(child)
            for member in branch if branch is not None else ():
                copy.append(resolved(member))
        return copy

    return resolved(timing)


def stated_slide_timing(doc: OpenXmlPackage, slide: object) -> ET.Element | None:
    """The ``p:timing`` one slide states, directly or in the ``mc:AlternateContent`` branch
    PowerPoint takes (:func:`ppt_slide_timing`), read as PowerPoint plays it
    (:func:`played_timing`)."""
    timing = ppt_slide_timing(doc, slide)
    if timing is None or timing.find(f".//{{{MARKUP_COMPATIBILITY_NS}}}AlternateContent") is None:
        return timing
    if timing not in PLAYED_TIMINGS:
        PLAYED_TIMINGS[timing] = played_timing(timing)
    return PLAYED_TIMINGS[timing]


def slide_timing(doc: OpenXmlPackage, slide: object) -> ET.Element | None:
    """One slide's animation timing (:func:`stated_slide_timing`), or None when it has none that plays.

    A timing tree that puts a node where the schema has no place for it is
    refused by PowerPoint and dropped by LibreOffice, so it times nothing.
    """
    timing = stated_slide_timing(doc, slide)
    return timing if timing is not None and timing_is_well_formed(timing) else None


# ---------------------------------------------------------------------------
# Animation traversal
# ---------------------------------------------------------------------------


def shape_identifier(shape: ET.Element | None) -> str:
    """The ``p:cNvPr@id`` a shape is targeted by."""
    return str(unqualified_attr(first_descendant(shape, "cNvPr"), "id", "") or "")


def slide_shown_shapes(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """Every object one slide draws, groups' members included, in tree order (:func:`ppt_shown_objects`).

    A shape in an ``mc:AlternateContent`` branch PowerPoint passes over is
    not on the slide, though it carries the same identifier as the one drawn.
    An object lying wholly beyond the slide's edges is not drawn either,
    unless a motion path the slide's timing plays on it, or on a group
    holding it, brings it onto the slide (:func:`moved_onto_slide`): a car
    driven in from off the slide along a custom path is on the slide in the
    show.
    """
    index = ppt_slide_index(slide)
    path = doc.ppt_slide_path(index) if index is not None else None
    if index is None or not path:
        return []
    shown, parents = ppt_shown_objects(doc, path)
    tree = ppt_part_shape_tree(doc, path)
    drawable = [
        element
        for element in (tree.iter() if tree is not None else ())
        if local_name(element.tag) in OBJECT_TAGS
        and element.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
        and ppt_shown_by_powerpoint(element, parents)
    ]
    kept = {id(element) for element in shown}
    if len(kept) == len(drawable):
        return shown
    moved = {id(element) for element in moved_onto_slide(doc, index, drawable, parents)}

    def brought_on(element: ET.Element) -> bool:
        node: ET.Element | None = element
        while node is not None:
            if id(node) in moved:
                return True
            node = parents.get(node)
        return False

    return [element for element in drawable if id(element) in kept or brought_on(element)]


def moved_onto_slide(
    doc: OpenXmlPackage, slide: int, objects: list[ET.Element], parents: dict[ET.Element, ET.Element]
) -> list[ET.Element]:
    """The objects among ``objects`` that a motion path the slide's timing plays takes onto the slide.

    A ``p:animMotion@path`` moves its object by fractions of the slide's width
    and height from where it is drawn (:func:`motion_path_runs`), so the
    object is on the slide when its rectangle, carried along the path,
    overlaps the slide at some point of the way: a banner driven from beyond
    one edge to beyond the other crosses the slide though neither end of its
    path is on it. Each straight step is followed (a curve in the steps
    :func:`motion_path_points` takes it in), but not the jump a move makes.
    """
    size = ppt_slide_size(doc)
    timing = slide_timing(doc, slide)
    if size is None or timing is None:
        return []
    width, height = size
    by_id: dict[str, ET.Element] = {}
    for element in objects:
        by_id.setdefault(shape_identifier(element), element)
    timing_parents = ppt_parent_index(timing)
    moved = []
    for target in behavior_targets(timing):
        behaviour = timing_parents.get(timing_parents.get(target))
        shape = by_id.get(target_shape_id(target))
        if behaviour is None or behaviour.tag != qname(PRESENTATIONML_NS, "animMotion") or shape is None:
            continue
        runs = motion_path_runs(str(unqualified_attr(behaviour, "path", "")))
        rectangle = ppt_drawn_rectangle(doc, slide, shape, parents)
        if not runs or rectangle is None:
            continue
        x, y, cx, cy = rectangle
        corners = [[(x + dx * width, y + dy * height) for dx, dy in run] for run in runs]
        if any(
            segment_meets_box(start, end, (-cx, -cy), (width, height))
            for run in corners
            for start, end in zip(run, run[1:] or run, strict=False)
        ):
            moved.append(shape)
    return moved


def segment_meets_box(
    start: tuple[float, float], end: tuple[float, float], low: tuple[float, float], high: tuple[float, float]
) -> bool:
    """Whether the straight way from ``start`` to ``end`` passes through the open box between ``low``
    and ``high``, touching its edge not counting."""
    enter, leave = 0.0, 1.0
    for first, last, bottom, top in zip(start, end, low, high, strict=True):
        step = last - first
        if not step:
            if not bottom < first < top:
                return False
            continue
        one, other = (bottom - first) / step, (top - first) / step
        enter, leave = max(enter, min(one, other)), min(leave, max(one, other))
    return enter < leave


def slide_top_level_shapes(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """The objects one slide draws (:func:`slide_shown_shapes`) that it places on its own shape tree, in tree order.

    An object PowerPoint writes inside ``mc:AlternateContent`` - an equation
    text box, whose ``mc:Choice`` holds the live equation - is placed by the
    shape tree through the branch PowerPoint takes; a member of a group
    belongs to its group.
    """
    index = ppt_slide_index(slide)
    path = doc.ppt_slide_path(index) if index is not None else None
    if not path:
        return []
    objects = slide_shown_shapes(doc, index)
    tree = ppt_part_shape_tree(doc, path)
    parents = ppt_parent_index(tree)
    branch_tags = {qname(MARKUP_COMPATIBILITY_NS, name) for name in ("AlternateContent", "Choice", "Fallback")}

    def top_level(element: ET.Element) -> bool:
        node = parents.get(element)
        while node is not None and node is not tree and node.tag in branch_tags:
            node = parents.get(node)
        return node is tree

    return [element for element in objects if top_level(element)]


def is_shape_kind(shape: ET.Element, kind: str) -> bool:
    """Whether a slide object is of the kind a task names (:data:`SHAPE_KINDS`).

    A picture is what every picture rule reads as one: a ``p:pic`` that is no
    sound or movie, or a ``p:sp`` showing as a picture
    (:func:`is_picture_filled_shape`), which is how LibreOffice writes a
    picture cropped to a shape; such a ``p:sp`` is then no plain shape. A
    sound or a movie, though PowerPoint stores it as a ``p:pic``, is neither.
    """
    tag = local_name(shape.tag)
    if kind == "picture":
        return (tag == "pic" and not ppt_media_kind(shape)) or is_picture_filled_shape(shape)
    if kind == "shape":
        return tag == "sp" and not is_picture_filled_shape(shape)
    return tag == SHAPE_KINDS.get(kind)


def slide_shapes_by_id(doc: OpenXmlPackage, slide: object) -> dict[str, ET.Element]:
    """Every shape one slide draws (:func:`slide_shown_shapes`), by the identifier a target names it by."""
    shapes: dict[str, ET.Element] = {}
    for shape in slide_shown_shapes(doc, slide):
        if local_name(shape.tag) in SHAPE_KINDS.values():
            identifier = shape_identifier(shape)
            if identifier and identifier not in shapes:
                shapes[identifier] = shape
    return shapes


def animated_shape_id(doc: OpenXmlPackage, rule: RuleDefinition) -> str:
    """The identifier of the shape an animation rule addresses.

    The shape is one the slide places on its own shape tree
    (:func:`slide_top_level_shapes`). ``shape_text`` names the shape whose
    text is or contains it, ``shape_name`` the shape whose name or
    alternative text is it or carries it as whole words, a placeholder only
    by the name PowerPoint gives its kind ("Title 1"), never by labels of
    its own, which LibreOffice renames and drops when it saves
    (:func:`ppt_shape_answer_level`), and ``shape_kind`` the first shape of
    that kind (:func:`is_shape_kind`). Text and names are compared with
    whitespace removed and case folded, and a number in them is never cut
    short (:func:`ppt_key_said`): "Title 1" is not "Title 10". A shape that
    is exactly what the rule names wins over one that only contains it, and
    among equals the first does.
    """
    kind = str(rule.params.get("shape_kind") or "")
    if kind and kind not in SHAPE_KINDS:
        return ""
    text = norm_key(rule.params.get("shape_text"))
    name = str(rule.params.get("shape_name") or "")
    if not kind and not text and not norm_key(name):
        return ""
    best, found = 0, ""
    for shape in slide_top_level_shapes(doc, slide_index(rule)):
        if kind and not is_shape_kind(shape, kind):
            continue
        levels = [
            *([ppt_label_level(text, norm_key(text_of_xml(shape)))] if text else []),
            *([ppt_shape_answer_level(shape, name, named_only=True)] if norm_key(name) else []),
        ]
        if not all(levels):
            continue
        score = sum(levels) + 1
        if score > best:
            best, found = score, shape_identifier(shape)
    return found


def behavior_targets(timing: ET.Element | None) -> list[ET.Element]:
    """The ``p:tgtEl`` of every behaviour that plays in a timing tree, in document order.

    A behaviour's target is the object it changes. A behaviour plays only as
    a member of a time node list, with its ``p:cBhvr`` holding a time node and
    the target. The same element also names the shape a trigger condition
    waits for a click on, and the sound or movie a media node plays, and
    neither of those animates its shape.
    """
    if timing is None:
        return []
    parents = ppt_parent_index(timing)
    targets = []
    for name in BEHAVIOR_TIME_NODES:
        for behavior in timing.iter(qname(PRESENTATIONML_NS, name)):
            holder = parents.get(behavior)
            if holder is None or local_name(holder.tag) not in TIME_NODE_LISTS:
                continue
            common = first_child(behavior, "cBhvr", ns=PRESENTATIONML_NS)
            target = first_child(common, "tgtEl", ns=PRESENTATIONML_NS)
            if target is not None and first_child(common, "cTn", ns=PRESENTATIONML_NS) is not None:
                targets.append(target)
    order = {element: position for position, element in enumerate(timing.iter())}
    return sorted(targets, key=order.__getitem__)


def target_shape_id(target: ET.Element | None) -> str:
    """The shape one ``p:tgtEl`` names, or "" when it names none."""
    return str(unqualified_attr(first_child(target, "spTgt", ns=PRESENTATIONML_NS), "spid", ""))


def controls_media(target: ET.Element, parents: dict[ET.Element, ET.Element]) -> bool:
    """Whether a behaviour belongs to a ``mediacall`` effect: the nearest time node stating a class says so.

    Such an effect plays, pauses or stops the sound or movie it targets, and
    changes nothing about how the object looks. Where no time node states a
    class, a ``p:cmd`` that runs no OLE verb is that playback all the same:
    PowerPoint and LibreOffice play the media a ``playFrom`` command names
    whatever the animation pane's label says, and LibreOffice saves such a
    command without one.
    """
    node = behavior_owner(target, parents)
    while node is not None:
        preset_class = unqualified_attr(node, "presetClass", None)
        if preset_class is not None:
            return preset_class == "mediacall"
        node = ppt_nearest_ancestor(node, parents, "cTn")
    behavior = parents.get(parents.get(target))
    return (
        behavior is not None
        and behavior.tag == qname(PRESENTATIONML_NS, "cmd")
        and unqualified_attr(behavior, "type", "") != "verb"
    )


def animation_targets(timing: ET.Element | None) -> list[ET.Element]:
    """The behaviour targets that animate what they name, in document order.

    A ``mediacall`` effect (:func:`controls_media`) is media playback, not an
    animation of the object it plays, so its behaviours are left out.
    """
    parents = ppt_parent_index(timing)
    return [target for target in behavior_targets(timing) if not controls_media(target, parents)]


def shape_target_elements(timing: ET.Element | None, shape_id: str) -> list[ET.Element]:
    """The behaviour targets animating one shape."""
    if not shape_id:
        return []
    return [target for target in animation_targets(timing) if target_shape_id(target) == shape_id]


def slide_animated_targets(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """The behaviour targets on one slide that animate a shape the slide holds."""
    shapes = slide_shapes_by_id(doc, slide)
    return [
        target
        for target in animation_targets(slide_timing(doc, slide))
        if target_shape_id(target) in shapes
    ]


def behavior_owner(target: ET.Element, parents: dict[ET.Element, ET.Element]) -> ET.Element | None:
    """The ``p:cTn`` whose child list holds the behaviour one target belongs to."""
    return ppt_nearest_ancestor(target, parents, "cTn")


def is_click_group(
    node: ET.Element | None,
    parents: dict[ET.Element, ET.Element],
    sequences: tuple[str, ...] = SEQUENCE_NODE_TYPES,
) -> bool:
    """Whether a time node is a click group: the node of a ``p:par`` a sequence lists directly."""
    group = parents.get(node) if node is not None else None
    tn_list = parents.get(group) if group is not None else None
    sequence = parents.get(tn_list) if tn_list is not None else None
    return (
        group is not None
        and local_name(group.tag) == "par"
        and tn_list is not None
        and local_name(tn_list.tag) == "childTnLst"
        and unqualified_attr(sequence, "nodeType", "") in sequences
    )


def is_sequence_level(node: ET.Element | None, parents: dict[ET.Element, ET.Element]) -> bool:
    """Whether a time node is a sequence, the timing root, or a sequence's click group.

    A main or interactive sequence starts each click group it lists on the
    advance or on its trigger, so a delay or an end an author sets on an
    effect is the effect node's below the group, not the group's.
    """
    if node is None:
        return True
    if unqualified_attr(node, "nodeType", "") in SEQUENCE_NODE_TYPES + ("tmRoot",):
        return True
    return is_click_group(node, parents)


def effect_chain(target: ET.Element, parents: dict[ET.Element, ET.Element]) -> list[ET.Element]:
    """The time nodes one behaviour plays under, nearest first, below its click group."""
    chain = []
    node = behavior_owner(target, parents)
    while node is not None and not is_sequence_level(node, parents):
        chain.append(node)
        node = ppt_nearest_ancestor(node, parents, "cTn")
    return chain


def shape_animations(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[tuple[ET.Element | None, ET.Element | None, ET.Element | None]]:
    """The animations of the addressed shape, as behaviour, node, and effect.

    For each ``p:spTgt`` naming the shape this returns the ``p:cBhvr`` holding
    it, the enclosing ``p:cTn`` that carries the preset and the start
    condition, and the ``p:animEffect`` around it when the animation is one.
    """
    timing = slide_timing(doc, slide_index(rule))
    shape_id = animated_shape_id(doc, rule)
    targets = shape_target_elements(timing, shape_id)
    if not targets:
        return []
    parents = ppt_parent_index(timing)
    found = []
    for target in targets:
        behavior = parents.get(target)
        node = behavior_owner(target, parents)
        holder = parents.get(behavior)
        effect = holder if holder is not None and local_name(holder.tag) == "animEffect" else None
        found.append((behavior, node, effect))
    return found


def node_delay_milliseconds(node: ET.Element | None) -> list[int]:
    """The start delays one time node waits, in milliseconds."""
    conditions = first_child(node, "stCondLst", ns=PRESENTATIONML_NS)
    delays = []
    for condition in child_elements(conditions, "cond", ns=PRESENTATIONML_NS):
        delay = presentation_time_value(unqualified_attr(condition, "delay", None))
        if delay is not None:
            delays.append(delay)
    return delays


def effect_node(node: ET.Element | None, parents: dict[ET.Element, ET.Element]) -> ET.Element | None:
    """The time node of the effect one time node belongs to: the nearest carrying a preset."""
    current = node
    while current is not None:
        if local_name(current.tag) == "cTn" and unqualified_attr(current, "presetID", None) is not None:
            return current
        current = parents.get(current)
    return node


def effect_delay_nodes(target: ET.Element, parents: dict[ET.Element, ET.Element]) -> list[ET.Element]:
    """The time nodes whose start delay is the wait of the effect one behaviour belongs to.

    They are the node holding the behaviour and the effect node carrying its
    preset, below the click group whose start is the sequence's.
    """
    chain = effect_chain(target, parents)
    if not chain:
        return []
    nodes = [chain[0]]
    preset = effect_node(chain[0], parents)
    if preset is not None and preset is not chain[0] and preset in chain:
        nodes.append(preset)
    return nodes


def effect_duration_milliseconds(node: ET.Element | None) -> int | None:
    """How long one effect runs, in milliseconds, from its start to the end of its last behaviour.

    What moves on screen is the behaviours: the effect's own time node only
    groups them, so a duration written there changes nothing the audience
    sees, and an effect made of several behaviours runs until the last of
    them ends. A behaviour without the target the schema requires animates
    nothing.

    A behaviour runs its ``dur`` once per repeat it states and, with
    ``autoRev``, forward and back again: the Pulse emphasis is a scale of
    250 ms played forward and reversed, which both applications show as an
    effect of half a second, and they keep that shape when its duration is
    changed. A behaviour repeating without end has no running time.
    """
    ends = []
    for behavior in descendants(node, "cBhvr"):
        if first_child(behavior, "tgtEl", ns=PRESENTATIONML_NS) is None:
            continue
        common = first_child(behavior, "cTn", ns=PRESENTATIONML_NS)
        duration = presentation_time_value(unqualified_attr(common, "dur", None))
        repeat = unqualified_attr(common, "repeatCount", None)
        plays = presentation_time_value(repeat) if repeat is not None else ONE_PLAY
        if duration is None or plays is None:
            continue
        if str(unqualified_attr(common, "autoRev", "")).strip() in ("1", "true"):
            duration *= 2
        ends.append(max(node_delay_milliseconds(common), default=0) + round(duration * plays / ONE_PLAY))
    return max(ends, default=None)


def slide_effect_nodes(doc: OpenXmlPackage, slide: object) -> list[ET.Element]:
    """The effects that animate a shape on one slide, once each.

    An effect is found from what it animates: each behaviour animating a shape
    on the slide belongs to the nearest time node carrying a preset, or, in a
    tree written without the animation pane's preset attributes, to the time
    node holding it, which plays it just the same.
    """
    timing = slide_timing(doc, slide)
    parents = ppt_parent_index(timing)
    effects: list[ET.Element] = []
    for target in slide_animated_targets(doc, slide):
        effect = effect_node(behavior_owner(target, parents), parents)
        if effect is not None and all(effect is not seen for seen in effects):
            effects.append(effect)
    return effects


# ---------------------------------------------------------------------------
# What an effect plays
# ---------------------------------------------------------------------------


VISIBILITY_ATTRIBUTE = "style.visibility"

ATTRIBUTE_FAMILIES = {
    "ppt_x": "position",
    "ppt_y": "position",
    "ppt_w": "size",
    "ppt_h": "size",
    "r": "rotation",
    "style.rotation": "rotation",
    "xshear": "shear",
    "yshear": "shear",
    "style.color": "color",
    "fillcolor": "color",
    "fill.color": "color",
    "stroke.color": "color",
    "style.opacity": "opacity",
    "style.fontsize": "font_size",
    "style.fontfamily": "font_face",
    "style.fontweight": "font_style",
    "style.fontstyle": "font_style",
    "style.textdecorationunderline": "font_style",
    VISIBILITY_ATTRIBUTE: "blink",
}
"""What changing one animated attribute shows, by its lower-cased name. LibreOffice
writes a rotation as ``r`` where PowerPoint writes ``style.rotation``, and an
animated visibility, unlike a visibility set once, is a blink."""

SWITCH_ATTRIBUTES = ("fill.type", "fill.on", "stroke.on")
"""Attributes a colour effect sets only to turn a fill or a line on for its colour to show."""

BEHAVIOR_FAMILIES = {
    "animScale": "size",
    "animRot": "rotation",
    "animMotion": "motion",
    "animClr": "color",
}
"""What a behaviour shows when its element alone says it."""

PASSIVE_FILTERS = ("image",)
"""``p:animEffect`` filters that show nothing of their own: PowerPoint writes the
Transparency emphasis as a ``style.opacity`` set and repeats it as an ``image``
filter for its browser rendering (``rctx="IE"``)."""

ANIMATION_FILTERS = (
    "barn(inHorizontal)", "barn(inVertical)", "barn(outHorizontal)", "barn(outVertical)",
    "blinds(horizontal)", "blinds(vertical)", "box(in)", "box(out)",
    "checkerboard(across)", "checkerboard(down)", "circle(in)", "circle(out)",
    "diamond(in)", "diamond(out)", "dissolve", "fade", "plus(in)", "plus(out)",
    "randombar(horizontal)", "randombar(vertical)",
    "slide(fromBottom)", "slide(fromLeft)", "slide(fromRight)", "slide(fromTop)",
    "strips(downLeft)", "strips(downRight)", "strips(upLeft)", "strips(upRight)", "wedge",
    "wheel(1)", "wheel(2)", "wheel(3)", "wheel(4)", "wheel(8)",
    "wipe(down)", "wipe(left)", "wipe(right)", "wipe(up)",
)
"""The ``p:animEffect@filter`` values PowerPoint writes and LibreOffice plays, each
exactly as spelled here: the filter is a whole string, compared with its letter
case and with nothing around it. Both play any other spelling -- a family with no
direction (``wipe``, ``circle``), a direction it does not have (``wheel(5)``,
``wipe(diagonal)``), another case (``Wipe(Down)``), or a family neither knows
(``fly(fromRight)``, ``zoom(in)``) -- as a dissolve, and LibreOffice saves it as one."""


def played_filter(filter_value: str) -> str:
    """The filter a ``p:animEffect@filter`` value plays as: itself when it is one both applications
    play (:data:`ANIMATION_FILTERS`, :data:`PASSIVE_FILTERS`), else ``dissolve``; "" for none stated."""
    if not filter_value or filter_value in ANIMATION_FILTERS or filter_value in PASSIVE_FILTERS:
        return filter_value
    return "dissolve"

ENTRANCE_EXIT_LOOKS: dict[int, tuple[str, ...]] = {
    1: ("",), 2: ("position",), 3: ("blinds",), 4: ("box",), 5: ("checkerboard",), 6: ("circle",),
    7: ("position",), 8: ("diamond",), 9: ("dissolve",), 10: ("fade",), 11: ("", "blink"),
    12: ("slide",), 13: ("plus",), 14: ("randombar",), 15: ("position size",), 16: ("barn",),
    17: ("position size", "size"), 18: ("strips",), 19: ("size",), 20: ("wedge",), 21: ("wheel",),
    22: ("wipe",), 23: ("position size", "size"), 25: ("fade position rotation size",),
    26: ("position size wipe",), 27: ("color",), 28: ("position",),
    29: ("fade position", "position wipe"), 30: ("fade position rotation",),
    31: ("fade rotation size",), 34: ("position shear", "position shear size"),
    35: ("fade rotation size",), 37: ("fade position",), 38: ("position rotation",),
    39: ("position size",), 40: ("fade position",), 41: ("fade position size",),
    42: ("fade position",), 43: ("fade position",), 45: ("fade size",), 47: ("fade position",),
    48: ("fade position rotation",), 49: ("fade rotation size",), 50: ("fade size",),
    51: ("fade position size",), 52: ("fade motion size",), 53: ("fade size", "fade position size"),
    54: ("fade position size",), 55: ("fade size",), 56: ("position rotation size",),
    58: ("fade position size",),
}
"""What each entrance, and the exit of the same ``presetID``, plays, as the looks
(:func:`effect_look`) of its directions: an exit runs its entrance backwards.
PowerPoint's Zoom (53) grows the shape from its own centre, which is LibreOffice's
Fade In and Zoom, or, with "Slide Center", also moves it in from the middle of
the slide (``ppt_x``/``ppt_y``)."""

EMPHASIS_LOOKS: dict[int, tuple[str, ...]] = {
    1: ("color",), 2: ("font_face",), 3: ("color",), 4: ("font_size",), 5: ("font_style",),
    6: ("size",), 7: ("color",), 8: ("rotation",), 9: ("opacity",), 10: ("font_style",),
    14: ("color size",), 15: ("font_style",), 16: ("color",), 18: ("font_style",), 19: ("color",),
    20: ("color",), 21: ("color",), 22: ("color",), 23: ("color",), 24: ("color",), 25: ("color",),
    26: ("fade size",), 27: ("color",), 28: ("color font_size",), 30: ("color",),
    31: ("color font_style",), 32: ("color rotation", "rotation"), 33: ("color size",),
    34: ("motion rotation",), 35: ("blink",), 36: ("position rotation size",),
}
"""What each emphasis plays, as its look (:func:`effect_look`). PowerPoint's
Teeter (32) only rocks the shape, five ``p:animRot`` behaviours, where
LibreOffice's also recolours it."""

PRESET_LOOKS: dict[str, dict[int, tuple[str, ...]]] = {
    "entr": ENTRANCE_EXIT_LOOKS,
    "exit": ENTRANCE_EXIT_LOOKS,
    "emph": EMPHASIS_LOOKS,
}
"""What each preset plays, by ``presetClass`` and ``presetID``. These are the
presets of LibreOffice's library, which writes each under the PowerPoint
identifier of the preset it stands for and, for most, with the behaviours
PowerPoint writes for it; where PowerPoint plays a preset otherwise, its look
is listed beside LibreOffice's. A motion path's preset is the path it draws,
which no look tells apart (:func:`effect_motion_path`), and a media or verb
command shows nothing, so neither is listed."""


def played_behaviours(node: ET.Element | None, parents: dict[ET.Element, ET.Element]) -> list[ET.Element]:
    """The behaviours that play under one time node, in document order: those a time node list holds."""
    if node is None:
        return []
    return [
        element
        for element in node.iter()
        if element.tag.startswith(f"{{{PRESENTATIONML_NS}}}")
        and local_name(element.tag) in BEHAVIOR_TIME_NODES
        and (holder := parents.get(element)) is not None
        and local_name(holder.tag) in TIME_NODE_LISTS
    ]


def behaviour_attributes(behavior: ET.Element) -> list[str]:
    """The attributes one behaviour animates, lower-cased, as its ``p:attrNameLst`` names them."""
    common = first_child(behavior, "cBhvr", ns=PRESENTATIONML_NS)
    names = first_child(common, "attrNameLst", ns=PRESENTATIONML_NS)
    return [
        (name.text or "").strip().lower()
        for name in child_elements(names, "attrName", ns=PRESENTATIONML_NS)
    ]


def visibility_set(behavior: ET.Element) -> str:
    """What visibility a ``p:set`` of ``style.visibility`` leaves its shape at, or ""."""
    if local_name(behavior.tag) != "set" or VISIBILITY_ATTRIBUTE not in behaviour_attributes(behavior):
        return ""
    value = first_child(first_child(behavior, "to", ns=PRESENTATIONML_NS), "strVal", ns=PRESENTATIONML_NS)
    return str(unqualified_attr(value, "val", "")).strip().lower()


def effect_class(behaviours: list[ET.Element]) -> str:
    """The class of effect some behaviours play, as a ``presetClass`` value, or "" for none.

    A shape an effect makes visible is entering and one it hides is leaving:
    every entrance sets its shape visible and every exit sets it hidden. An
    effect made only of motion paths moves its shape along a path, and one
    made only of commands plays, pauses or stops media or runs an object's
    verb. Anything else changes a shape that stays on the slide: an emphasis.
    """
    if not behaviours:
        return ""
    names = [local_name(behavior.tag) for behavior in behaviours]
    if all(name == "cmd" for name in names):
        verbs = {str(unqualified_attr(behavior, "type", "")) for behavior in behaviours}
        return "verb" if verbs == {"verb"} else "mediacall"
    shown = {visibility_set(behavior) for behavior in behaviours}
    if "hidden" in shown:
        return "exit"
    if "visible" in shown:
        return "entr"
    if all(name == "animMotion" for name in names):
        return "path"
    return "emph"


def effect_look(behaviours: list[ET.Element]) -> str:
    """What some behaviours show, whichever direction they take, as sorted space-separated tokens.

    Each ``p:animEffect`` shows the family of the filter it plays as
    (:func:`played_filter`): ``wipe`` for ``wipe(down)``, and ``dissolve``
    for a spelling neither application knows. Each other
    behaviour shows what the attribute it animates shows
    (:data:`ATTRIBUTE_FAMILIES`) or what its element says it does
    (:data:`BEHAVIOR_FAMILIES`). A visibility set, which only says whether the
    shape enters or leaves (:func:`effect_class`), a command, and a set that
    only switches a fill or a line on show nothing of their own.
    """
    tokens: set[str] = set()
    for behavior in behaviours:
        name = local_name(behavior.tag)
        if name == "animEffect":
            played = played_filter(str(unqualified_attr(behavior, "filter", "")))
            if played and played not in PASSIVE_FILTERS:
                tokens.add(played.split("(")[0])
            continue
        if name == "cmd" or visibility_set(behavior):
            continue
        if name in BEHAVIOR_FAMILIES:
            tokens.add(BEHAVIOR_FAMILIES[name])
            continue
        for attribute in behaviour_attributes(behavior):
            if attribute not in SWITCH_ATTRIBUTES:
                tokens.add(ATTRIBUTE_FAMILIES.get(attribute, attribute))
    return " ".join(sorted(tokens))


def effect_identity(node: ET.Element, parents: dict[ET.Element, ET.Element]) -> tuple[str, object]:
    """Which effect one effect node plays, as its class and its preset.

    The behaviours decide (:func:`effect_class`, :func:`effect_look`). The
    ``presetID`` the node states names the preset when its ``presetClass``
    is the class the behaviours play and the preset plays what they show
    (:data:`PRESET_LOOKS`). A preset outside that library is taken at its
    word once its class agrees, but only for a look no preset of the library
    shows: what a library preset plays is that preset under any number, so
    three Fade entrances labelled with three unknown numbers are one effect.
    Presets that look alike, such as Fly In and the slower Crawl In, stay
    apart only by such an agreeing label. An effect without one -- written
    without preset attributes, labelled ``0`` (Custom), or labelled with a
    preset its behaviours do not play -- is the first preset of its class
    that shows what it shows, else that look itself, so a Fly In label on an
    effect that only sets its shape visible is Appear. A motion path, which
    the library does not list, is taken at its label; one without a label --
    a Custom path -- is the path it draws (:func:`effect_motion_path`), so two
    custom paths are two effects unless they draw one path. Labels on one
    drawn path are told apart by :func:`distinct_effect_count`.
    """
    behaviours = played_behaviours(node, parents)
    played_class = effect_class(behaviours)
    look = effect_look(behaviours)
    label_class = unqualified_attr(node, "presetClass", None)
    label = xsd_int_value(unqualified_attr(node, "presetID", None))
    library = PRESET_LOOKS.get(played_class, {})
    alike = [preset for preset, looks in library.items() if look in looks]
    if label and label_class == played_class:
        looks = library.get(label)
        if look in (looks or ()) or (looks is None and not alike):
            return played_class, label
    if played_class == "path" and (drawn := effect_motion_path(node, parents)) is not None:
        return played_class, drawn
    return played_class, (min(alike) if alike else look)


MOTION_PATH_TOKENS = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z]")
"""The numbers and command letters of a ``p:animMotion@path``."""

MOTION_PATH_ARGUMENTS = {"m": 2, "l": 2, "c": 6}
"""How many numbers each drawing command of a motion path takes: a point to move
or draw a line to, or a cubic curve's two control points and its end."""

CURVE_STEPS = 8
"""The straight steps a cubic curve of a motion path is followed in."""

MOTION_PATH_SAMPLES = 32
"""The evenly spaced points along a motion path at which two paths are compared."""

MOTION_PATH_TOLERANCE = 0.05
"""How far apart, as a share of a path's extent, two paths may run and still be one
path: what a resave's rounding moves, far below what tells two presets apart."""

DrawnPath = tuple[tuple[float, float], ...]
"""A motion path as :func:`motion_path_shape` compares it."""


def motion_path_points(path: str) -> list[tuple[float, float]] | None:
    """The points one ``p:animMotion@path`` moves its shape through, or None when it cannot be read.

    The path is written as PowerPoint and LibreOffice write it: ``M`` moves to
    a point, ``L`` draws a line to one, ``C`` a cubic curve, followed here in
    short straight steps, ``Z`` closes the figure back to where it began and
    ``E`` ends the path. A lower-case command is relative to the point
    reached, and numbers that follow a command without one of their own repeat
    it, a move repeating as a line.
    """
    runs = motion_path_runs(path)
    return None if runs is None else [point for run in runs for point in run]


def motion_path_runs(path: str) -> list[list[tuple[float, float]]] | None:
    """The points of one ``p:animMotion@path`` (:func:`motion_path_points`) in the runs the shape travels
    without a jump, each begun by a move, or None when the path cannot be read."""
    tokens = MOTION_PATH_TOKENS.findall(path)
    runs: list[list[tuple[float, float]]] = []
    current = start = (0.0, 0.0)
    command = ""
    index = 0
    while index < len(tokens):
        token = tokens[index]
        if token.isalpha():
            index += 1
            command = token
            if command.lower() == "e":
                break
            if command.lower() == "z":
                current = start
                if not runs:
                    runs.append([])
                runs[-1].append(current)
            elif command.lower() not in MOTION_PATH_ARGUMENTS:
                return None
            continue
        count = MOTION_PATH_ARGUMENTS.get(command.lower(), 0)
        values = tokens[index:index + count]
        if not count or len(values) < count or any(value.isalpha() for value in values):
            return None
        index += count
        numbers = [float(value) for value in values]
        if command.islower():
            numbers = [number + current[position % 2] for position, number in enumerate(numbers)]
        if command.lower() == "m" or not runs:
            runs.append([])
        points = runs[-1]
        if command.lower() == "c":
            (x0, y0), (x1, y1), (x2, y2), (x3, y3) = current, *zip(numbers[::2], numbers[1::2], strict=True)
            for step in range(1, CURVE_STEPS + 1):
                t = step / CURVE_STEPS
                a, b, c, d = (1 - t) ** 3, 3 * (1 - t) ** 2 * t, 3 * (1 - t) * t**2, t**3
                points.append((a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3))
        else:
            points.append((numbers[0], numbers[1]))
        current = points[-1]
        if command.lower() == "m":
            start = current
            command = "L" if command == "M" else "l"
    return runs or None


def motion_path_shape(points: list[tuple[float, float]]) -> DrawnPath:
    """Where a path takes its shape at evenly spaced distances along it, from its start, scaled to its extent.

    A path is the same path wherever it starts and however large it is
    drawn: a preset applied to a larger shape, or one dragged longer, still
    moves the shape the same way.
    """
    x0, y0 = points[0]
    xs = [x for x, _y in points]
    ys = [y for _x, y in points]
    extent = max(max(xs) - min(xs), max(ys) - min(ys))
    if extent <= 0:
        return ((0.0, 0.0),) * MOTION_PATH_SAMPLES
    scaled = [((x - x0) / extent, (y - y0) / extent) for x, y in points]
    lengths = [0.0]
    for (ax, ay), (bx, by) in zip(scaled, scaled[1:], strict=False):
        lengths.append(lengths[-1] + ((bx - ax) ** 2 + (by - ay) ** 2) ** 0.5)
    samples = []
    segment = 0
    for step in range(MOTION_PATH_SAMPLES):
        distance = lengths[-1] * step / (MOTION_PATH_SAMPLES - 1)
        while segment < len(scaled) - 2 and lengths[segment + 1] < distance:
            segment += 1
        span = lengths[segment + 1] - lengths[segment]
        share = (distance - lengths[segment]) / span if span else 0.0
        (ax, ay), (bx, by) = scaled[segment], scaled[segment + 1]
        samples.append((ax + (bx - ax) * share, ay + (by - ay) * share))
    return tuple(samples)


def effect_motion_path(node: ET.Element, parents: dict[ET.Element, ET.Element]) -> DrawnPath | None:
    """The path one motion-path effect draws (:func:`motion_path_shape`), its motions in turn,
    or None when a motion of it cannot be read."""
    points: list[tuple[float, float]] = []
    for behaviour in played_behaviours(node, parents):
        if local_name(behaviour.tag) != "animMotion":
            continue
        drawn = motion_path_points(str(unqualified_attr(behaviour, "path", "")))
        if drawn is None:
            return None
        points.extend(drawn)
    return motion_path_shape(points) if points else None


def same_motion_path(first: DrawnPath, second: DrawnPath) -> bool:
    """Whether two drawn paths (:func:`motion_path_shape`) run together all along."""
    return all(
        abs(ax - bx) <= MOTION_PATH_TOLERANCE and abs(ay - by) <= MOTION_PATH_TOLERANCE
        for (ax, ay), (bx, by) in zip(first, second, strict=True)
    )


def distinct_effect_count(
    effects: list[tuple[tuple[str, object], DrawnPath | None]],
) -> int:
    """How many distinct effects some effects are, each given as its identity and, for a
    motion path, the path it draws.

    Effects of one identity (:func:`effect_identity`) are one effect. A
    motion path's preset is the path it draws, so motion paths drawing the
    same path (:func:`same_motion_path`) are one effect too, whatever numbers
    they carry and whether they carry one, while one preset dragged into
    another direction stays the preset its label names.
    """
    groups: list[tuple[set[tuple[str, object]], list[DrawnPath]]] = []
    for identity, drawn in effects:
        identities, paths = {identity}, [drawn] if drawn is not None else []
        kept = []
        for group in groups:
            if identity in group[0] or (
                drawn is not None and any(same_motion_path(drawn, other) for other in group[1])
            ):
                identities |= group[0]
                paths += group[1]
            else:
                kept.append(group)
        groups = kept + [(identities, paths)]
    return len(groups)


def expected_milliseconds(rule: RuleDefinition) -> int | None:
    """The millisecond value a timing rule states."""
    return rule.integer("expected_milliseconds", minimum=0)


# ---------------------------------------------------------------------------
# Animation
# ---------------------------------------------------------------------------


AUTOMATIC_STARTS = frozenset({"with_previous", "after_previous"})
"""The starts of an effect that begins by itself with nothing playing before it: the
first effect of a slide set to begin with the slide plays the same either way."""


def time_node_members(common: ET.Element | None) -> list[ET.Element]:
    """The ``p:cTn`` of each container time node one ``p:cTn``'s child list holds, in order."""
    members = []
    for member in child_elements(first_child(common, "childTnLst", ns=PRESENTATIONML_NS)):
        node = first_child(member, "cTn", ns=PRESENTATIONML_NS)
        if local_name(member.tag) in CONTAINER_TIME_NODES and node is not None:
            members.append(node)
    return members


def node_begin_milliseconds(common: ET.Element) -> int | None:
    """When one time node begins after its parent, in milliseconds, or None when no delay says.

    A node stating no begin condition begins with its parent.
    """
    conditions = child_elements(
        first_child(common, "stCondLst", ns=PRESENTATIONML_NS), "cond", ns=PRESENTATIONML_NS
    )
    if not conditions:
        return 0
    return min(node_delay_milliseconds(common), default=None)


def group_end_milliseconds(group: ET.Element) -> int | None:
    """When the effects of one group have all ended, counted from the start of its click
    group, or None when a running time cannot be read."""
    begin = node_begin_milliseconds(group)
    members = time_node_members(group) or [group]
    ends = []
    for member in members:
        own = 0 if member is group else node_begin_milliseconds(member)
        duration = effect_duration_milliseconds(member)
        if begin is None or own is None or duration is None:
            return None
        ends.append(begin + own + duration)
    return max(ends)


def structural_starts(owner: ET.Element, parents: dict[ET.Element, ET.Element]) -> set[str]:
    """When the effect one behaviour plays in begins, read from where the timing places it.

    Both applications play a main sequence the same way: each click group it
    lists waits for the advance unless it begins with the slide, the groups
    inside a click group begin at their delays from its start, and the
    effects inside a group begin with it. So the first effect of a click
    group's first group is on click, or, in a click group that begins by
    itself, begins with nothing before it (:data:`AUTOMATIC_STARTS`); a
    later effect of that group plays with it; and an effect of a later group
    plays with the group before it when it begins as that one does or while it
    still runs, and after it once it has ended. An effect of an interactive
    sequence waits for the click on its trigger. Outside a sequence an effect
    begins with the slide unless a node it sits in waits for a click.
    """
    path: list[ET.Element] = []
    sequence = ""
    node: ET.Element | None = owner
    while node is not None:
        kind = str(unqualified_attr(node, "nodeType", ""))
        if kind in SEQUENCE_NODE_TYPES + ("tmRoot",):
            sequence = kind
            break
        path.append(node)
        node = ppt_nearest_ancestor(node, parents, "cTn")
    if sequence == "interactiveSeq":
        return {"on_click"}
    if sequence != "mainSeq" or not path:
        return {"on_click"} if any(waits_for_click(node) for node in path) else set(AUTOMATIC_STARTS)
    click_group = path[-1]
    if any(waits_for_click(node) for node in path[:-1]):
        return {"on_click"}
    if len(path) == 1:
        return {"on_click"} if waits_for_click(click_group) else set(AUTOMATIC_STARTS)
    group = path[-2]
    effect = path[-3] if len(path) > 2 else group
    members = time_node_members(group)
    if not (effect is group or not members or members[0] is effect):
        # A later effect of a group plays with the group's first effect, in a
        # click group of its own or in one that begins at a delay alike.
        return {"with_previous"}
    groups = time_node_members(click_group)
    index = next((position for position, member in enumerate(groups) if member is group), 0)
    if index == 0:
        return {"on_click"} if waits_for_click(click_group) else set(AUTOMATIC_STARTS)
    previous = groups[index - 1]
    begin = node_begin_milliseconds(group) or 0
    previous_begin = node_begin_milliseconds(previous)
    previous_end = group_end_milliseconds(previous)
    together = previous_begin is not None and begin <= previous_begin
    after = (previous_end is not None and begin >= previous_end) or (previous_end is None and not together)
    starts = {"after_previous"} if after else set()
    if together or not after:
        starts.add("with_previous")
    return starts


def animation_starts(owner: ET.Element, parents: dict[ET.Element, ET.Element]) -> set[str]:
    """When the effect one behaviour plays in begins (:func:`structural_starts`).

    Where the timing leaves two starts that play alike -- the first effect
    of a slide beginning with it, or an effect following one that takes no
    time -- the ``nodeType`` the animation pane recorded names the one the
    author chose, when it is one of them; it never overrides the timing.
    """
    starts = structural_starts(owner, parents)
    if len(starts) > 1:
        node: ET.Element | None = owner
        while node is not None and unqualified_attr(node, "nodeType", None) not in ANIMATION_STARTS:
            node = ppt_nearest_ancestor(node, parents, "cTn")
        label = ANIMATION_STARTS.get(str(unqualified_attr(node, "nodeType", "")))
        if label in starts:
            return {label}
    return starts


def check_ppt_shape_animation_start(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check when the animation of the addressed shape begins.

    The start is where the timing places the effect (:func:`animation_starts`),
    which is what both applications play: an effect labelled ``withEffect``
    in a click group of its own still waits for that click.
    """
    wanted = str(rule.params.get("start") or "")
    if wanted not in set(ANIMATION_STARTS.values()):
        return False
    timing = slide_timing(doc, slide_index(rule))
    parents = ppt_parent_index(timing)
    return any(
        node is not None and wanted in animation_starts(node, parents)
        for _behavior, node, _effect in shape_animations(doc, rule)
    )


def check_ppt_shape_animation_effect(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the transition filter animating the addressed shape.

    ``p:animEffect@filter`` holds the effect name such as ``fade`` or
    ``wipe(down)`` and ``@transition`` whether it brings the shape ``in`` or
    takes it ``out``; a transition left unstated is ``in``, the schema
    default. The filter is the one the effect plays as
    (:func:`played_filter`), so a spelling neither application knows is a
    dissolve. A task may spell a filter in another letter case or spacing,
    and one naming no filter either application plays asks for nothing the
    slide can show.
    """
    stated = rule.params.get("filter")
    wanted_filter = next(
        (name for name in (*ANIMATION_FILTERS, *PASSIVE_FILTERS) if norm_key(name) == norm_key(stated)), ""
    )
    if norm_key(stated) and not wanted_filter:
        return False
    wanted_direction = str(rule.params.get("direction") or "")
    if wanted_direction and wanted_direction not in ("in", "out", "none"):
        return False
    for _behavior, _node, effect in shape_animations(doc, rule):
        if effect is None:
            continue
        if wanted_filter and wanted_filter != played_filter(str(unqualified_attr(effect, "filter", ""))):
            continue
        if wanted_direction and wanted_direction != str(
            unqualified_attr(effect, "transition", "in")
        ).lower():
            continue
        if wanted_filter or wanted_direction:
            return True
    return False


def check_ppt_shape_animation_duration(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how long an effect animating the addressed shape runs."""
    expected = expected_milliseconds(rule)
    if expected is None:
        return False
    parents = ppt_parent_index(slide_timing(doc, slide_index(rule)))
    return any(
        effect_duration_milliseconds(effect_node(node, parents)) == expected
        for _behavior, node, _effect in shape_animations(doc, rule)
    )


def check_ppt_shape_animation_delay(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check how long the animation of the addressed shape waits before it runs.

    The wait is the effect's own start delay. A sequence starts its click
    group on the advance, so a delay written on the click group itself is
    not one PowerPoint's animation pane or LibreOffice plays.
    """
    expected = expected_milliseconds(rule)
    if expected is None:
        return False
    timing = slide_timing(doc, slide_index(rule))
    parents = ppt_parent_index(timing)
    return any(
        expected in node_delay_milliseconds(node)
        for target in shape_target_elements(timing, animated_shape_id(doc, rule))
        for node in effect_delay_nodes(target, parents)
    )


def check_ppt_shape_is_animated(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require the addressed shape to be the target of an animation."""
    return bool(shape_animations(doc, rule))


def animation_target_shapes(doc: OpenXmlPackage, slide: int) -> list[ET.Element]:
    """The slide's shapes an animation targets, in animation order."""
    by_id = slide_shapes_by_id(doc, slide)
    ordered = []
    seen = set()
    for target in slide_animated_targets(doc, slide):
        identifier = target_shape_id(target)
        if identifier in seen:
            continue
        seen.add(identifier)
        ordered.append(by_id[identifier])
    return ordered


def answering_shape_ids(doc: OpenXmlPackage, slide: object, descriptor: str) -> set[str]:
    """The identifiers of the slide's shapes a name a task uses means (:func:`ppt_shapes_answering`)."""
    return {
        shape_identifier(shape)
        for shape in ppt_shapes_answering(list(slide_shapes_by_id(doc, slide).values()), descriptor)
    }


def check_ppt_animation_order(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require the slide's animations to reach the named shapes in order.

    The named shapes have to appear in the animation order given, though other
    animated shapes may come between them.
    """
    slide = slide_index(rule)
    wanted = rule.params.get("expected_targets")
    if slide is None or not isinstance(wanted, list) or not wanted:
        return False
    remaining = [answering_shape_ids(doc, slide, str(descriptor)) for descriptor in wanted]
    for shape in animation_target_shapes(doc, slide):
        if remaining and shape_identifier(shape) in remaining[0]:
            remaining.pop(0)
    return not remaining


def check_ppt_slide_animated_shape_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the shapes on one slide that an animation targets.

    ``shape_kind`` (:func:`is_shape_kind`) and ``shape_text`` narrow the
    count to the shapes a task speaks about. The text is compared the way
    :func:`animated_shape_id` compares it, never cutting a number short:
    "Item 1" says nothing about "Item 10". A count an unanimated slide meets
    reads the slides the seed settles (:func:`counted_slides`), and only
    while the shapes the seed's slide counted are still on them
    (:func:`counted_objects_kept`): deleting the shape a task names is not
    leaving it unanimated.
    """
    slides = counted_slides(doc, rule, context)
    if not slides:
        return False
    kind = str(rule.params.get("shape_kind") or "")
    if kind and kind not in SHAPE_KINDS:
        return False
    text = norm_key(rule.params.get("shape_text"))

    def counted(package: OpenXmlPackage, index: int) -> list[ET.Element]:
        return [
            shape
            for shape in animation_target_shapes(package, index)
            if (not kind or is_shape_kind(shape, kind))
            and (not text or ppt_label_level(text, norm_key(text_of_xml(shape))))
        ]

    return all(slide_count_matches(doc, rule, context, slide, counted) for slide in slides)


def check_ppt_slide_animation_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the animation effects one slide plays (:func:`slide_effect_nodes`).

    An effect counts once, however many behaviours it runs, and only when it
    animates a shape on the slide; one written without preset attributes
    plays all the same and counts. A count an unanimated slide meets reads
    the slides the seed settles (:func:`counted_slides`).
    """
    slides = counted_slides(doc, rule, context)
    return bool(slides) and all(
        ppt_rule_count_matches(len(slide_effect_nodes(doc, slide)), rule) for slide in slides
    )


def check_ppt_distinct_animation_preset_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the distinct animation effects the presentation uses.

    An effect is its preset within its class, as its behaviours play it
    (:func:`effect_identity`): ``presetID`` numbers the presets of one class,
    so the Fade entrance and the Fade exit share an identifier and are still
    two effects, and a label the behaviours contradict names nothing. A
    ``mediacall`` node plays, pauses or stops a sound or a movie and is no
    effect of its own (:func:`animation_targets`), and a preset that animates
    no shape on its slide is no effect at all. Motion paths drawing one path
    are one effect, labelled or custom (:func:`distinct_effect_count`).

    A deck with no slides is a reading the count cannot complete, so it fails
    the rule and its negation alike: deleting every slide is not leaving the
    deck unanimated. Nor is deleting the slides that animate something, so a
    count an unanimated deck meets needs every slide of the seed that played
    an effect to still be there (:func:`seed_deck_kept`).
    """
    slide_count = doc.ppt_slide_count()
    if not slide_count:
        return False
    if ppt_rule_count_matches(0, rule) and not seed_deck_kept(
        doc, context, lambda seed, index: not slide_effect_nodes(seed, index)
    ):
        return False
    effects: list[tuple[tuple[str, object], DrawnPath | None]] = []
    for slide in range(1, slide_count + 1):
        parents = ppt_parent_index(slide_timing(doc, slide))
        for node in slide_effect_nodes(doc, slide):
            identity = effect_identity(node, parents)
            effects.append((identity, effect_motion_path(node, parents) if identity[0] == "path" else None))
    return ppt_rule_count_matches(distinct_effect_count(effects), rule)


# ---------------------------------------------------------------------------
# Slide timing, builds, and the slide show
# ---------------------------------------------------------------------------


def check_ppt_slide_timing_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require the addressed slide to carry animation timing of its own.

    The timing has to play something: a behaviour animating a shape on the
    slide, a media node playing one of its sounds or movies, or an effect
    whose command starts one playing (:func:`media_play_starts`).
    LibreOffice saves its Media: Start effect as that command alone, with no
    media node, and the sound or movie still plays as the slide is shown.
    """
    slide = slide_index(rule)
    timing = slide_timing(doc, slide)
    return bool(
        slide_animated_targets(doc, slide)
        or slide_media_nodes(doc, rule, "audio")
        or slide_media_nodes(doc, rule, "video")
        or any(media_play_starts(timing, shape_identifier(media)) for media in media_objects(doc, slide, ""))
    )


def check_ppt_slide_animation_delay(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require an animation on the slide to wait the stated milliseconds.

    The wait is the start delay of an effect that animates a shape on the
    slide, read where :func:`check_ppt_shape_animation_delay` reads it.
    """
    expected = expected_milliseconds(rule)
    if expected is None:
        return False
    slide = slide_index(rule)
    parents = ppt_parent_index(slide_timing(doc, slide))
    return any(
        expected in node_delay_milliseconds(node)
        for target in slide_animated_targets(doc, slide)
        for node in effect_delay_nodes(target, parents)
    )


def check_ppt_slide_animation_duration(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Require an effect on the slide to run the stated milliseconds.

    An effect is found from what it animates: each behaviour animating a
    shape on the slide (:func:`slide_animated_targets`) belongs to the
    nearest time node carrying a preset, or, in a tree written without the
    animation pane's preset attributes, to the time node holding it. A time
    node animating nothing, or a shape the slide does not hold, plays
    nothing, whatever it states.
    """
    expected = expected_milliseconds(rule)
    timing = slide_timing(doc, slide_index(rule))
    if expected is None or timing is None:
        return False
    parents = ppt_parent_index(timing)
    effects: list[ET.Element] = []
    for target in slide_animated_targets(doc, slide_index(rule)):
        effect = effect_node(behavior_owner(target, parents), parents)
        if effect is not None and all(effect is not seen for seen in effects):
            effects.append(effect)
    return any(effect_duration_milliseconds(effect) == expected for effect in effects)


def check_ppt_slide_animation_text_iterate(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how an animation on the slide delivers text piece by piece.

    ``iterate_by`` is the unit PowerPoint advances in, by word or by letter.
    An ``el`` iterate, or one stating no type, animates everything at once,
    and so does an interval of zero between the pieces; an interval that
    cannot be read is not shown to be anything else. ``expected_percent`` is
    the share of the effect's running time each piece starts after the one
    before (:func:`iterate_share_matches`). The
    iteration is an effect node's, below its click group, over a behaviour
    animating a shape on the slide that carries text.
    """
    wanted_unit = str(rule.params.get("iterate_by") or "")
    if wanted_unit and wanted_unit not in set(ITERATE_UNITS.values()):
        return False
    expected = rule.number("expected_percent")
    if "expected_percent" in rule.params and (expected is None or expected <= 0):
        return False
    slide = slide_index(rule)
    shapes = slide_shapes_by_id(doc, slide)
    parents = ppt_parent_index(slide_timing(doc, slide))
    nodes: list[ET.Element] = []
    for target in slide_animated_targets(doc, slide):
        if not text_of_xml(shapes[target_shape_id(target)]).strip():
            continue
        for node in effect_chain(target, parents):
            if all(node is not seen for seen in nodes):
                nodes.append(node)
    for node in nodes:
        iterate = first_child(node, "iterate", ns=PRESENTATIONML_NS)
        if iterate is None:
            continue
        unit = ITERATE_UNITS.get(unqualified_attr(iterate, "type", "el"))
        if unit is None or (wanted_unit and unit != wanted_unit):
            continue
        share = iterate_share_percent(iterate, node)
        if share is not None and share != 0 and (expected is None or iterate_share_matches(iterate, node, expected)):
            return True
    return False


HALF_MILLISECOND = 0.5
"""Half the unit ``p:tmAbs`` states a delay in, placing the equality boundary between adjacent values."""


def iterate_share_matches(iterate: ET.Element, node: ET.Element, expected: float) -> bool:
    """Whether an iteration delays each piece by the expected share of the effect's running time.

    A ``p:tmPct`` states the share in thousandths of a percent. A
    ``p:tmAbs`` states the delay in whole milliseconds, which is the form
    LibreOffice writes every interval in, so the share it gives is met when
    the delay is the expected share of the effect's duration to the nearest
    millisecond.
    """
    share = iterate_share_percent(iterate, node)
    if share is None:
        return False
    if first_child(iterate, "tmPct", ns=PRESENTATIONML_NS) is not None:
        return numbers_close(share, expected, THOUSANDTH_PERCENT_TOLERANCE)
    duration = effect_duration_milliseconds(node) or 0
    return numbers_close(share * duration / 100, expected * duration / 100, HALF_MILLISECOND)


def iterate_share_percent(iterate: ET.Element, node: ET.Element) -> float | None:
    """The share of one effect's running time an iteration delays each piece by, in percent."""
    share = first_child(iterate, "tmPct", ns=PRESENTATIONML_NS)
    if share is not None:
        value = dml_positive_percentage_value(unqualified_attr(share, "val", None))
        return None if value is None else float(value) / THOUSANDTHS_PER_PERCENT
    absolute = presentation_time_value(
        unqualified_attr(first_child(iterate, "tmAbs", ns=PRESENTATIONML_NS), "val", None)
    )
    duration = effect_duration_milliseconds(node)
    if absolute is None or not duration:
        return None
    return absolute / duration * 100


def check_ppt_slide_paragraph_build_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the text shapes on one slide that animate paragraph by paragraph.

    A shape builds by paragraph when its paragraphs enter one after another:
    separate effects target different paragraph ranges of it
    (``p:spTgt/p:txEl/p:pRg``) and begin at different moments
    (:func:`effect_begin_moment`). One effect over the range of every
    paragraph brings them in at once, one over a single paragraph brings in
    that paragraph alone, and effects over each paragraph that all begin
    together -- PowerPoint's By Paragraph with every paragraph set to With
    Previous -- bring them in at once as well; none is a build by
    paragraph. The build list's
    ``p:bldP`` only records how the animation pane groups a shape, plays
    nothing on its own, and is not kept by every producer, so it is not what
    is counted. A target naming a shape the slide does not hold builds
    nothing. A count an unanimated slide meets reads the slides the seed
    settles (:func:`counted_slides`), and only while the text shapes the
    seed's slide built by paragraph are still on them
    (:func:`counted_objects_kept`): deleting the text is not bringing it in
    at once.
    """
    slides = counted_slides(doc, rule, context)
    return bool(slides) and all(
        slide_count_matches(doc, rule, context, slide, paragraph_built_shapes) for slide in slides
    )


def paragraph_built_shapes(doc: OpenXmlPackage, slide: int) -> list[ET.Element]:
    """The text shapes one slide builds paragraph by paragraph (:func:`check_ppt_slide_paragraph_build_count`)."""
    parents = ppt_parent_index(slide_timing(doc, slide))
    ranges: dict[str, list[tuple[tuple[int, int | None], tuple[str, str]]]] = {}
    for target in slide_animated_targets(doc, slide):
        paragraphs = first_descendant(
            first_child(first_child(target, "spTgt", ns=PRESENTATIONML_NS), "txEl", ns=PRESENTATIONML_NS),
            "pRg",
        )
        if paragraphs is None:
            continue
        span = (str(unqualified_attr(paragraphs, "st", "")), str(unqualified_attr(paragraphs, "end", "")))
        ranges.setdefault(target_shape_id(target), []).append((effect_begin_moment(target, parents), span))
    by_id = slide_shapes_by_id(doc, slide)
    return [
        by_id[identifier]
        for identifier, entries in ranges.items()
        if identifier in by_id
        and any(
            moment != other_moment and span != other_span
            for moment, span in entries
            for other_moment, other_span in entries
        )
    ]


def effect_begin_moment(target: ET.Element, parents: dict[ET.Element, ET.Element]) -> tuple[int, int | None]:
    """When the effect one behaviour plays in begins: the click group it waits for and how long
    after that group begins the effect begins, in milliseconds.

    The effects of one click group begin at their delays from its start, the
    delays of the time nodes between them and it added up
    (:func:`effect_chain`), so two effects of one group, or of groups
    beginning alike, begin together. An effect outside a click group, one a
    node of which waits for a click of its own, and one whose delay cannot
    be read each begin at a moment of their own: their effect node and no
    delay.
    """
    chain = effect_chain(target, parents)
    own = (id(chain[0] if chain else target), None)
    anchor = ppt_nearest_ancestor(chain[-1], parents, "cTn") if chain else None
    if anchor is None or not is_click_group(anchor, parents):
        return own
    offset = 0
    for node in chain:
        begin = None if waits_for_click(node) else node_begin_milliseconds(node)
        if begin is None:
            return own
        offset += begin
    return id(anchor), offset


GRAPHIC_URIS = (
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://schemas.openxmlformats.org/drawingml/2006/diagram",
)
"""The ``a:graphicData@uri`` of a chart and of a SmartArt diagram."""

GRAPHIC_BUILD_DEFAULTS = {"bldDgm": "whole", "bldOleChart": "allAtOnce"}
"""What the PresentationML build entries build by when ``bld`` is left out;
``a:bldDgm`` and ``a:bldChart`` inside ``p:bldSub`` default to ``allAtOnce``,
and a ``p:bldGraphic`` that states ``p:bldAsOne`` builds all at once too."""

WHOLE_BUILDS = ("allAtOnce", "whole")
"""The builds that animate a graphic as one object rather than piece by piece."""

CHART_STEP_BUILDS = {
    "series": "series",
    "category": "category",
    "ptInSeries": "seriesEl",
    "ptInCategory": "categoryEl",
}
"""The chart build each ``a:chart@bldStep`` of an animated piece belongs to.
``gridLegend`` and ``allPts`` are the background and whole-plot steps every
piece-by-piece chart build shares."""

CHART_BACKGROUND_STEP = "gridLegend"
"""The ``a:chart@bldStep`` of the chart's background -- its gridlines, axes and
legend -- which a piece-by-piece build animates first when PowerPoint's "Start
animation by drawing the chart background" is on, and reports as a build step."""

GRAPHIC_BUILD_TYPES = ("allAtOnce", "one", "lvlOne", "lvlAtOnce", *CHART_STEP_BUILDS.values(), CHART_BACKGROUND_STEP)
"""The builds a task can name: ``allAtOnce`` for a graphic built as one object,
a diagram's piece-by-piece builds (``ST_AnimationDgmOnlyBuildType``), a chart's
(``ST_AnimationChartOnlyBuildType``), and its background step."""


def graphic_build_type(graphic: ET.Element) -> str:
    """How one build-list entry builds its diagram or chart."""
    name = local_name(graphic.tag)
    if name in GRAPHIC_BUILD_DEFAULTS:
        return unqualified_attr(graphic, "bld", GRAPHIC_BUILD_DEFAULTS[name]) or GRAPHIC_BUILD_DEFAULTS[name]
    sub = first_child(graphic, "bldSub", ns=PRESENTATIONML_NS)
    build = next(
        (first_child(sub, kind) for kind in ("bldDgm", "bldChart") if first_child(sub, kind) is not None),
        None,
    )
    if build is not None:
        return unqualified_attr(build, "bld", "allAtOnce") or "allAtOnce"
    return "allAtOnce"


def build_list_entries(timing: ET.Element | None) -> dict[str, ET.Element]:
    """The build-list entries of the graphics on a slide, by shape identifier.

    A ``p:bldGraphic`` has to state either ``p:bldAsOne`` or ``p:bldSub``.
    """
    entries: dict[str, ET.Element] = {}
    build_list = first_child(timing, "bldLst", ns=PRESENTATIONML_NS)
    for entry in presentation_children(build_list):
        name = local_name(entry.tag)
        if name == "bldGraphic" and not any(
            local_name(child.tag) in ("bldAsOne", "bldSub") for child in presentation_children(entry)
        ):
            continue
        if name in ("bldGraphic", "bldDgm", "bldOleChart"):
            entries.setdefault(str(unqualified_attr(entry, "spid", "")), entry)
    return entries


def graphic_builds(doc: OpenXmlPackage, rule: RuleDefinition) -> list[str]:
    """How the addressed slide builds each chart and diagram it animates.

    A graphic counts when a behaviour animates the frame holding it. It
    builds as one object unless a behaviour animates one of its pieces
    (``p:graphicEl``); a chart piece states the chart build it belongs to,
    and a diagram's piece-by-piece build is the one the build list records.
    The build list is only the animation pane's record, which LibreOffice
    does not write, so it never makes a graphic count and never turns a
    graphic animated as one object into a piece-by-piece build. A graphic
    animated as one object builds ``allAtOnce``, which is what a diagram's
    ``whole`` build is too, and so does a diagram whose pieces are animated
    together, which the build list records as ``allAtOnce`` or leaves at
    that default.
    """
    return [build for build, _pieces in animated_graphics(doc, rule)]


def animated_graphic_pieces(doc: OpenXmlPackage, slide: object) -> dict[str, list[ET.Element]]:
    """The charts and diagrams one slide animates, by the identifier of the frame holding each, with
    the pieces of each that behaviours animate."""
    timing = slide_timing(doc, slide)
    frames = {
        identifier
        for identifier, shape in slide_shapes_by_id(doc, slide).items()
        if local_name(shape.tag) == "graphicFrame"
        and unqualified_attr(first_descendant(shape, "graphicData"), "uri", "") in GRAPHIC_URIS
    }
    pieces: dict[str, list[ET.Element]] = {}
    for target in behavior_targets(timing):
        identifier = target_shape_id(target)
        if identifier not in frames:
            continue
        element = first_child(first_child(target, "spTgt", ns=PRESENTATIONML_NS), "graphicEl", ns=PRESENTATIONML_NS)
        found = pieces.setdefault(identifier, [])
        found.extend(element if element is not None else ())
    return pieces


def animated_graphic_frames(doc: OpenXmlPackage, slide: int) -> list[ET.Element]:
    """The frames of the charts and diagrams one slide animates (:func:`animated_graphic_pieces`)."""
    by_id = slide_shapes_by_id(doc, slide)
    return [by_id[identifier] for identifier in animated_graphic_pieces(doc, slide)]


def animated_graphics(doc: OpenXmlPackage, rule: RuleDefinition) -> list[tuple[str, list[ET.Element]]]:
    """Each chart and diagram the addressed slide animates: its build (:func:`graphic_builds`)
    and the pieces of it that behaviours animate."""
    slide = slide_index(rule)
    entries = build_list_entries(slide_timing(doc, slide))
    builds = []
    for identifier, animated in animated_graphic_pieces(doc, slide).items():
        recorded = graphic_build_type(entries[identifier]) if identifier in entries else ""
        if not animated:
            builds.append(("allAtOnce", animated))
            continue
        stepped = next(
            (
                CHART_STEP_BUILDS[step]
                for piece in animated
                if piece.tag == qname(DRAWINGML_NS, "chart")
                and (step := unqualified_attr(piece, "bldStep", "")) in CHART_STEP_BUILDS
            ),
            "",
        )
        builds.append((stepped or ("allAtOnce" if recorded in WHOLE_BUILDS else recorded), animated))
    return builds


def check_ppt_slide_graphic_build(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check how the addressed slide animates a diagram or a chart.

    The builds are those of :func:`graphic_builds`, and ``gridLegend`` is
    one too when an effect animates a chart's background as a step of its
    own (:data:`CHART_BACKGROUND_STEP`). Either answer needs the slide to
    animate a chart or a diagram: a slide animating none has no build to
    use or to leave out. A ``build_type`` that names no build
    (:data:`GRAPHIC_BUILD_TYPES`) cannot be read, so it fails both ways
    rather than being a build every slide leaves out. Leaving a build out
    reads the slides the seed settles (:func:`seed_slides_now`), each of
    which has to leave it out: the slide moved into a deleted one's position
    never used it.
    """
    wanted = str(rule.params.get("build_type") or "")
    expected = rule.params.get("expected_present", True)
    if wanted not in GRAPHIC_BUILD_TYPES or not isinstance(expected, bool):
        return False

    def met(rule: RuleDefinition) -> bool:
        graphics = animated_graphics(doc, rule)
        if not graphics:
            return False
        builds = {build for build, _pieces in graphics}
        if any(
            piece.tag == qname(DRAWINGML_NS, "chart")
            and unqualified_attr(piece, "bldStep", "") == CHART_BACKGROUND_STEP
            for _build, pieces in graphics
            for piece in pieces
        ):
            builds.add(CHART_BACKGROUND_STEP)
        return (wanted in builds) == expected

    if expected:
        return met(rule)
    slides = seed_slides_now(doc, context, rule.params.get("slide"))
    return bool(slides) and all(met(rule_at_slide(rule, slide)) for slide in slides)


def slide_animates_graphic(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether the addressed slide animates a chart or a diagram: the object whose build
    the graphic build rule sets."""
    return bool(animated_graphics(doc, rule))


def check_ppt_slide_graphic_build_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Count the diagrams and charts the addressed slide animates.

    A count a slide animating none meets reads the slides the seed settles
    (:func:`counted_slides`), and only while the charts and diagrams the
    seed's slide animated are still on them (:func:`counted_objects_kept`):
    deleting the chart is not leaving it unanimated.
    """
    slides = counted_slides(doc, rule, context)
    return bool(slides) and all(
        slide_count_matches(doc, rule, context, slide, animated_graphic_frames) for slide in slides
    )


def check_ppt_show_use_timings(doc: OpenXmlPackage) -> bool:
    """Require the slide show to advance on the timings the author recorded.

    The show settings live in the presentation properties part, and
    ``useTimings`` is on unless it is cleared, so a deck that states no show
    settings at all advances on its timings.
    """
    properties = ppt_show_pr(doc)
    value = str(unqualified_attr(properties, "useTimings", "")).lower()
    return value not in ("0", "false")


RULE_SPECS: list[RuleSpec] = [
    # pictures on a slide
    RuleSpec("ppt_slide_picture_count", check_ppt_slide_picture_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_pictures_per_slide", check_ppt_pictures_per_slide, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_uses_image", check_ppt_slide_uses_image, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_text_slide_uses_image", check_ppt_text_slide_uses_image, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_alt_text", check_ppt_picture_alt_text),
    RuleSpec("ppt_pictures_share_offset", check_ppt_pictures_share_offset, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_pictures_equal_gaps", check_ppt_pictures_equal_gaps, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_pictures_equal_gaps", check_ppt_slide_pictures_equal_gaps),
    RuleSpec("ppt_pictures_symmetric", check_ppt_pictures_symmetric, adapter=RuleAdapter.RULE_CONTEXT),
    # picture size, position, shape, and format
    RuleSpec("ppt_picture_width", check_ppt_picture_width, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_height", check_ppt_picture_height, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_offset", check_ppt_picture_offset, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_geometry", check_ppt_picture_geometry, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_rotation", check_ppt_picture_rotation, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_effect", check_ppt_picture_effect, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_outline_color", check_ppt_picture_outline_color, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_picture_crop", check_ppt_picture_crop, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "ppt_picture_aspect_preserved",
        check_ppt_picture_aspect_preserved,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_picture_scaled", check_ppt_picture_scaled, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "ppt_picture_transparency",
        check_ppt_picture_transparency,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=slide_has_selected_picture,
    ),
    RuleSpec(
        "ppt_picture_adjustment",
        check_ppt_picture_adjustment,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=slide_has_selected_picture,
    ),
    # slide, layout, and master backgrounds
    RuleSpec("ppt_slide_background_image", check_ppt_slide_background_image, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slides_share_background_image", check_ppt_slides_share_background_image),
    RuleSpec("ppt_slide_background_transparency", check_ppt_slide_background_transparency),
    RuleSpec("ppt_layout_picture_present", check_ppt_layout_picture_present),
    RuleSpec("ppt_layout_picture_transparency", check_ppt_layout_picture_transparency),
    RuleSpec("ppt_layout_picture_position", check_ppt_layout_picture_position),
    RuleSpec(
        "ppt_master_picture_shown",
        check_ppt_master_picture_shown,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=master_picture_to_hide,
    ),
    # sound objects
    RuleSpec("ppt_slide_uses_audio", check_ppt_slide_uses_audio, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_uses_video", check_ppt_slide_uses_video, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_video_start", check_ppt_slide_video_start, target=slide_has_timed_movie),
    RuleSpec("ppt_slide_audio_start", check_ppt_slide_audio_start, target=slide_has_timed_sound),
    # animation
    RuleSpec("ppt_shape_animation_start", check_ppt_shape_animation_start),
    RuleSpec("ppt_shape_animation_effect", check_ppt_shape_animation_effect),
    RuleSpec("ppt_shape_animation_duration", check_ppt_shape_animation_duration),
    RuleSpec("ppt_shape_animation_delay", check_ppt_shape_animation_delay),
    RuleSpec("ppt_shape_is_animated", check_ppt_shape_is_animated),
    RuleSpec("ppt_animation_order", check_ppt_animation_order),
    RuleSpec("ppt_slide_animated_shape_count", check_ppt_slide_animated_shape_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_animation_count", check_ppt_slide_animation_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "ppt_distinct_animation_preset_count",
        check_ppt_distinct_animation_preset_count,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    # slide timing, builds, and the slide show
    RuleSpec("ppt_slide_timing_present", check_ppt_slide_timing_present),
    RuleSpec("ppt_slide_animation_delay", check_ppt_slide_animation_delay),
    RuleSpec("ppt_slide_animation_duration", check_ppt_slide_animation_duration),
    RuleSpec("ppt_slide_animation_text_iterate", check_ppt_slide_animation_text_iterate),
    RuleSpec(
        "ppt_slide_paragraph_build_count",
        check_ppt_slide_paragraph_build_count,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_slide_graphic_build",
        check_ppt_slide_graphic_build,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=slide_animates_graphic,
    ),
    RuleSpec("ppt_slide_graphic_build_count", check_ppt_slide_graphic_build_count, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_show_use_timings", check_ppt_show_use_timings, adapter=RuleAdapter.DOCUMENT),
]
