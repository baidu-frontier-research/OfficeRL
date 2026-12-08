#!/usr/bin/env python3
"""Structural SmartArt, slide-layout, master, and theme rules.

Each rule follows the relationship that owns the property it checks. SmartArt
data, layout, quick-style, and color-style parts are not an interchangeable XML
corpus, and a theme property is not proved by the same token appearing on an
unrelated slide object.
"""
from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Callable

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    DRAWINGML_NS,
    OpenXmlPackage,
    REL_NS,
    child_elements,
    compare_number,
    descendants,
    dml_positive_fixed_percentage_value,
    dml_text_font_size_value,
    first_child,
    first_descendant,
    local_name,
    ns_attr,
    relationship_uri,
    text_of_xml,
    unqualified_attr,
    xsd_int_value,
)
from ..rules_common import (
    stated_choice,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    THOUSANDTH_PERCENT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    compare_count,
    compare_font,
    norm_key,
    phrase_places_outgrow_seed,
    seed_in_scope,
)
from .ppt_dom import (
    COLOR_CHANGING_MODIFIERS,
    MASTER_PLACEHOLDERS,
    PPT_LAYOUT_TYPES,
    compare_layout_name,
    placeholder_kind_level,
    ppt_background_graphics,
    ppt_color_values,
    ppt_colors_answer,
    ppt_fill_colors,
    ppt_fill_opacities,
    ppt_alignment_value,
    ppt_font_value,
    ppt_label_level,
    ppt_layout_path,
    ppt_related_part_path,
    ppt_expected_rgb,
    ppt_mapped_scheme_slot,
    ppt_master_theme_root,
    ppt_paint_color_values,
    ppt_part_color_map,
    ppt_part_shape_tree,
    ppt_placeholder,
    ppt_part_shows_master_shapes,
    ppt_placeholder_shape,
    ppt_rendered_rgb,
    ppt_resolved_typeface,
    ppt_rgb_close,
    ppt_shape_own_labels,
    ppt_shape_tree,
    ppt_shown_objects,
    ppt_in_taken_branch,
    ppt_parent_index,
    ppt_slide_color_map,
    ppt_slide_indices,
    ppt_slide_master_path,
    ppt_seed_guarded_slides,
    ppt_text_shapes,
)
from .text_slide import guarded_slide_indices


TEXT_COMPARISONS = {Compare.EQUALS, Compare.NOT_EQUALS, Compare.CONTAINS}


# ---------------------------------------------------------------------------
# SmartArt diagrams
# ---------------------------------------------------------------------------


def _comparison(value: object, allowed: set[Compare]) -> Compare | None:
    try:
        comparison = Compare(str(value))
    except ValueError:
        return None
    return comparison if comparison in allowed else None


def _text_matches(actual: object, expected: object, comparison: object) -> bool:
    relation = _comparison(comparison, TEXT_COMPARISONS)
    actual_key = norm_key(actual)
    expected_key = norm_key(expected)
    if relation is None or not actual_key or not expected_key:
        return False
    if relation == Compare.EQUALS:
        return actual_key == expected_key
    if relation == Compare.NOT_EQUALS:
        return actual_key != expected_key
    return expected_key in actual_key


def _any_text_matches(
    actual_values: list[str], expected: object, comparison: object
) -> bool:
    relation = _comparison(comparison, TEXT_COMPARISONS)
    if relation is None or not actual_values:
        return False
    if relation == Compare.NOT_EQUALS:
        return all(_text_matches(value, expected, relation) for value in actual_values)
    return any(_text_matches(value, expected, relation) for value in actual_values)


def _diagram_paths(doc: OpenXmlPackage, slide: int, kind: str) -> list[str]:
    """Return the diagram parts one slide names for one relationship role.

    A diagram is on the slide through a graphic frame the slide draws
    (:func:`ppt_shown_objects`): one hidden in the Selection Pane, or inside
    a hidden group, is not shown.
    """
    attributes = {"data": "dm", "layout": "lo", "quick": "qs", "colors": "cs"}
    attribute = attributes.get(kind)
    slide_path = doc.ppt_slide_path(slide)
    if attribute is None or not slide_path:
        return []
    frames = [
        element for element in ppt_shown_objects(doc, slide_path)[0] if local_name(element.tag) == "graphicFrame"
    ]
    rels = doc.rels(slide_path)
    paths: list[str] = []
    for element in (element for frame in frames for element in frame.iter()):
        rid = ns_attr(element, REL_NS, attribute, "")
        path = rels.get(rid, {}).get("path", "") if rid else ""
        if path and doc.has(path) and path not in paths:
            paths.append(path)
    return paths


OFFICE_DEFINITION_PREFIX = "urn:microsoft.com/office/officeart/"
"""The ``uniqueId`` prefix of the SmartArt definitions Office ships."""

QUICK_STYLE_NAMES = {
    "simple1": ("Simple Fill", "简单填充"),
    "simple2": ("White Outline", "白色轮廓"),
    "simple3": ("Subtle Effect", "细微效果"),
    "simple4": ("Moderate Effect", "中等效果"),
    "simple5": ("Intense Effect", "强烈效果"),
    "3d1": ("Polished", "优雅"),
    "3d2": ("Inset", "嵌入"),
    "3d3": ("Cartoon", "卡通"),
    "3d4": ("Powder", "粉末"),
    "3d5": ("Brick Scene", "砖块场景"),
    "3d6": ("Flat Scene", "平面场景"),
    "3d7": ("Metallic Scene", "金属场景"),
    "3d8": ("Sunset Scene", "日落场景"),
    "3d9": ("Bird's Eye Scene", "鸟瞰场景"),
}
"""The SmartArt Styles gallery names of Office's quick styles, by ``uniqueId`` tail."""

COLOR_STYLE_NAMES = {
    "accent0_1": ("Dark 1 Outline",),
    "accent0_2": ("Dark 2 Outline",),
    "accent0_3": ("Dark 2 Fill",),
    "colorful1": ("Colorful - Accent Colors", "彩色 - 个性色"),
    **{
        f"colorful{first}": (
            f"Colorful Range - Accent Colors {first} to {first + 1}",
            f"彩色范围 - 个性色 {first} 至 {first + 1}",
        )
        for first in range(2, 6)
    },
    **{
        f"accent{accent}_{variant}": (f"{english} - Accent {accent}", f"{chinese} - 个性色 {accent}")
        for accent in range(1, 7)
        for variant, (english, chinese) in enumerate(
            (
                ("Colored Outline", "彩色轮廓"),
                ("Colored Fill", "彩色填充"),
                ("Gradient Range", "渐变范围"),
                ("Gradient Loop", "渐变循环"),
                ("Transparent Gradient Range", "透明渐变范围"),
            ),
            start=1,
        )
    },
}
"""The Change Colors gallery names of Office's colour styles, by ``uniqueId`` tail."""

LAYOUT_NAMES = {
    "default": ("Basic Block List", "基本列表"),
    "process1": ("Basic Process", "基本流程"),
    "cycle2": ("Basic Cycle", "基本循环"),
    "hierarchy1": ("Hierarchy", "层次结构"),
    "orgChart1": ("Organization Chart", "组织结构图"),
    "radial1": ("Basic Radial", "基本射线图"),
    "venn1": ("Basic Venn", "基本维恩图"),
    "pyramid1": ("Basic Pyramid", "基本棱锥图"),
    "vList2": ("Vertical Bullet List", "垂直项目符号列表"),
    "matrix3": ("Basic Matrix", "基本矩阵"),
    "hProcess11": ("Basic Timeline", "基本日程表"),
    "balance1": ("Balance", "平衡"),
    "funnel1": ("Funnel", "漏斗图"),
    "gear1": ("Gear", "齿轮"),
    "vList5": ("Vertical Block List", "垂直框列表"),
    "hList1": ("Horizontal Bullet List", "水平项目符号列表"),
    "hProcess10": ("Picture Accent Process", "图片重点流程"),
    "hierarchy2": ("Horizontal Hierarchy", "水平层次结构"),
    "process2": ("Vertical Process", "垂直流程"),
    "chevron1": ("Basic Chevron Process", "基本 V 形流程"),
}
"""The gallery names of common Office SmartArt layouts, by ``uniqueId`` tail."""

QUICK_STYLE_CATEGORIES = {
    **{f"simple{number}": ("simple",) for number in range(1, 6)},
    **{f"3d{number}": ("3D",) for number in range(1, 10)},
}
"""The ``dgm:cat`` types Office's quick styles are filed under, by ``uniqueId`` tail."""

COLOR_STYLE_CATEGORIES = {
    tail: (
        "mainScheme"
        if tail.startswith("accent0_")
        else "colorful"
        if tail.startswith("colorful")
        else tail.split("_", 1)[0],
    )
    for tail in COLOR_STYLE_NAMES
}
"""The ``dgm:cat`` types Office's colour styles are filed under, by ``uniqueId``
tail: the primary theme colours, the colourful ranges, or one accent."""

LAYOUT_CATEGORIES = {
    "default": ("list",),
    "process1": ("process", "convert"),
    "cycle2": ("cycle", "convert"),
    "hierarchy1": ("hierarchy",),
    "orgChart1": ("hierarchy", "convert"),
    "radial1": ("cycle", "relationship"),
    "venn1": ("relationship",),
    "pyramid1": ("pyramid",),
    "vList2": ("list", "convert"),
    "matrix3": ("matrix",),
    "hProcess11": ("process",),
    "balance1": ("relationship",),
    "funnel1": ("relationship",),
    "gear1": ("process", "relationship"),
    "vList5": ("list", "convert"),
    "hList1": ("list", "convert"),
    "hProcess10": ("process", "picture", "pictureconvert"),
    "hierarchy2": ("hierarchy",),
    "process2": ("process", "convert"),
    "chevron1": ("process",),
}
"""The ``dgm:cat`` types the Office layouts of :data:`LAYOUT_NAMES` are filed
under -- the SmartArt gallery groups that list them -- by ``uniqueId`` tail."""

LAYOUT_ARRANGEMENTS = {
    "default": "snake",
    "process1": "lin",
    "cycle2": "cycle",
    "hierarchy1": "hierRoot",
    "orgChart1": "hierRoot",
    "radial1": "cycle",
    "venn1": "cycle",
    "pyramid1": "pyra",
    "vList2": "lin",
    "hProcess11": "lin",
    "vList5": "lin",
    "hList1": "lin",
    "hProcess10": "lin",
    "hierarchy2": "hierRoot",
    "process2": "lin",
    "chevron1": "lin",
}
"""The ``dgm:alg`` that arranges the shapes of each Office layout of :data:`LAYOUT_NAMES` whose
arrangement the scorer knows, by ``uniqueId`` tail: in a row or column (``lin``), wrapped into rows
(``snake``), round a circle (``cycle``), as a tree (``hierRoot``) or stacked into a pyramid (``pyra``)."""

CATEGORY_ARRANGEMENTS = {
    "cycle": ("cycle",),
    "hierarchy": ("hierRoot",),
    "pyramid": ("pyra",),
    "process": ("lin", "snake"),
}
"""The ``dgm:alg`` a layout filed under each of these categories arranges its shapes with: a cycle
is drawn round a circle, a hierarchy as a tree, a pyramid stacked, and a process in a row, a column
or rows."""

ARRANGEMENT_ALGORITHMS = frozenset(("cycle", "lin", "snake", "hierRoot", "pyra"))
"""The ``dgm:alg`` types that decide how a layout's shapes are arranged (:data:`LAYOUT_ARRANGEMENTS`)."""

DRAWN_CATEGORIES = {"cycle": "cycle", "hierRoot": "hierarchy", "pyra": "pyramid"}
"""The category a layout drawing its shapes with each of these algorithms is, whatever it files itself
under: one arranging them round a circle draws a cycle."""

DEFINITION_TABLES = {
    "layoutDef": ("layout", LAYOUT_NAMES, LAYOUT_CATEGORIES),
    "styleDef": ("quickstyle", QUICK_STYLE_NAMES, QUICK_STYLE_CATEGORIES),
    "colorsDef": ("colors", COLOR_STYLE_NAMES, COLOR_STYLE_CATEGORIES),
}
"""For each kind of SmartArt definition part, the ``uniqueId`` segment Office
files it under (``urn:microsoft.com/office/officeart/2005/8/<segment>/<tail>``),
and the gallery names and categories of the Office definitions the scorer
knows, by tail."""


def _definition_values(root: ET.Element | None, definition_name: str) -> list[str]:
    """The names one SmartArt definition part answers to.

    Office identifies a definition by its ``uniqueId``, and the gallery name
    a user picks it by belongs to that identifier: Office writes its own
    definitions with an empty ``dgm:title``. So a definition Office ships and
    the scorer knows (:data:`DEFINITION_TABLES`) answers to its identifier,
    the identifier's last segment (without the ``#N`` Office appends to a
    copy), its gallery names and the categories Office files it under. Those
    come from the identifier, not from what the part writes beside it: any
    part can claim an Office-looking identifier or a ``dgm:cat``, and neither
    changes how the diagram is drawn. A category spelled as a gallery name
    does not answer to it: the Hierarchy layout's ``hierarchy`` category is
    not the Hierarchy layout.

    An identifier in Office's namespace that is none of those claims a
    definition Office does not ship, or one the scorer cannot name, and
    answers to nothing. A definition of the author's own, outside Office's
    namespace, answers to its identifier, its last segment, the categories
    it files itself under and its ``dgm:title``, the name the author gave
    it -- but neither a category nor a title spelled as a gallery name.

    A layout is drawn by what it states, not by what it is called
    (:func:`_layout_names_drawn`): a cycle's definition relabelled with Basic
    Process's identifier, or filed under ``process``, still arranges its
    shapes round a circle, and answers to neither.
    """
    definition = (
        root
        if root is not None and local_name(root.tag) == definition_name
        else first_descendant(root, definition_name)
    )
    if definition is None:
        return []
    segment, names, categories = DEFINITION_TABLES.get(definition_name, ("", {}, {}))
    gallery = {norm_key(name) for aliases in names.values() for name in aliases}
    unique_id = unqualified_attr(definition, "uniqueId", "")
    tail = unique_id.rsplit("/", 1)[-1].split("#", 1)[0]
    if unique_id.startswith(OFFICE_DEFINITION_PREFIX):
        identifier = unique_id.split("#", 1)[0]
        if tail not in names or identifier != f"{OFFICE_DEFINITION_PREFIX}2005/8/{segment}/{tail}":
            return []
        filed = categories.get(tail, ())
        values = list(dict.fromkeys((unique_id, tail, *names[tail], *(
            category for category in filed if norm_key(category) not in gallery
        ))))
        return _layout_names_drawn(definition, values, tail) if definition_name == "layoutDef" else values
    values = [unique_id, tail] if unique_id else []
    values.extend(
        value
        for category in descendants(definition, "cat")
        if (value := unqualified_attr(category, "type", ""))
        and norm_key(value) not in gallery
    )
    values.extend(
        value
        for element in child_elements(definition, "title")
        if (value := unqualified_attr(element, "val", ""))
        and norm_key(value) not in gallery
    )
    values = list(dict.fromkeys(values))
    return _layout_names_drawn(definition, values) if definition_name == "layoutDef" else values


def _layout_names_drawn(definition: ET.Element, values: list[str], office_tail: str | None = None) -> list[str]:
    """The names of a layout definition (:func:`_definition_values`) that agree with how it draws its shapes.

    How a layout arranges its shapes is the ``dgm:alg`` its layout nodes
    state (:data:`ARRANGEMENT_ALGORITHMS`), whatever it calls itself. An
    Office definition whose identifier names a layout arranged otherwise
    (:data:`LAYOUT_ARRANGEMENTS`) is another layout relabelled, and answers
    to nothing (``office_tail`` is that identifier's last segment). Of an
    author's own definition, a name that is an Office
    layout's identifier tail or a category (:data:`CATEGORY_ARRANGEMENTS`)
    answers only when the layout draws that way, and a layout drawing a
    cycle, a hierarchy or a pyramid is that category (:data:`DRAWN_CATEGORIES`)
    whatever it is filed under -- unless a gallery name is spelled so -- so
    dropping its ``dgm:cat`` does not make a cycle something else.
    """
    drawn = {
        kind
        for algorithm in descendants(definition, "alg")
        if (kind := unqualified_attr(algorithm, "type", "")) in ARRANGEMENT_ALGORITHMS
    }

    def agrees(value: str) -> bool:
        tail = value.rsplit("/", 1)[-1].split("#", 1)[0]
        needs = [(LAYOUT_ARRANGEMENTS[tail],)] if tail in LAYOUT_ARRANGEMENTS else []
        needs.extend(
            CATEGORY_ARRANGEMENTS[name] for name in {norm_key(value), norm_key(tail)} if name in CATEGORY_ARRANGEMENTS
        )
        return all(drawn.intersection(need) for need in needs)

    if office_tail is not None:
        arrangement = LAYOUT_ARRANGEMENTS.get(office_tail)
        return values if arrangement is None or arrangement in drawn else []
    gallery = {norm_key(name) for aliases in LAYOUT_NAMES.values() for name in aliases}
    kept = [value for value in values if agrees(value)]
    kept.extend(
        category
        for algorithm, category in DRAWN_CATEGORIES.items()
        if algorithm in drawn and norm_key(category) not in gallery
    )
    return list(dict.fromkeys(kept))


def _smartart_points(root: ET.Element | None) -> list[ET.Element]:
    return child_elements(first_child(root, "ptLst"), "pt")


def _diagram_models(doc: OpenXmlPackage, slide: int) -> list[ET.Element | None]:
    """The data model of each SmartArt graphic one slide draws, None for one PowerPoint and
    LibreOffice show differently.

    PowerPoint lays a graphic out from its data model, and LibreOffice draws
    the shapes Office cached in its drawing part (:meth:`~..ooxml.OpenXmlPackage._ppt_diagram_texts`):
    a node added to, or taken from, the data model alone, the drawing left as
    it was, is shown by one and not the other, so what the graphic's nodes
    are is not settled. A graphic is read as the frames the slide draws name
    it (:func:`_diagram_paths`).
    """
    slide_path = doc.ppt_slide_path(slide)
    if not slide_path:
        return []
    models: list[ET.Element | None] = []
    for frame in ppt_shown_objects(doc, slide_path)[0]:
        if local_name(frame.tag) != "graphicFrame":
            continue
        for graphic_data in frame.iter(f"{{{DRAWINGML_NS}}}graphicData"):
            relationship = doc.rels(slide_path).get(
                ns_attr(first_child(graphic_data, "relIds"), REL_NS, "dm", ""), {}
            )
            path = relationship.get("path", "")
            root = doc.xml(path) if path and doc.has(path) else None
            if root is None:
                continue
            readings = [
                sorted(filter(None, map(norm_key, doc._ppt_diagram_texts(slide_path, graphic_data, reader))))
                for reader in ("powerpoint", "libreoffice")
            ]
            models.append(root if readings[0] == readings[1] else None)
    return models


def _point_texts(doc: OpenXmlPackage, slide: object) -> Callable[[OpenXmlPackage], list[str]]:
    """The texts of the nodes of every SmartArt graphic on the slides a rule addresses, in a package,
    for :func:`~..rules_common.phrase_places_outgrow_seed`: the seed's are those of its slides now
    at the addressed positions (:func:`~.text_slide.guarded_slide_indices`)."""

    def texts(package: OpenXmlPackage) -> list[str]:
        return [
            text_of_xml(first_child(point, "t"))
            for index in guarded_slide_indices(package, doc, slide)
            for model in _diagram_models(package, index)
            for point in _smartart_points(model)
            if _point_type(point) in SEMANTIC_POINT_TYPES
        ]

    return texts


SEMANTIC_POINT_TYPES = ("node", "asst")
"""The point types that are nodes the user sees and types into. ``doc`` is the
diagram itself, and ``pres``, ``parTrans`` and ``sibTrans`` are the shapes and
connectors the layout generates for them."""


SMARTART_NODE_TYPES = {"node": "node", "assistant": "asst"}
"""The node types a SmartArt shape can be given, as ``dgm:pt@type`` spells each."""

SMARTART_POINT_TYPES = frozenset(("node", "asst", "doc", "pres", "partrans", "sibtrans"))
"""Every ``dgm:pt@type`` the schema allows (``ST_PtType``), folded."""


def _point_type(point: ET.Element) -> str:
    """A point's ``dgm:pt@type``, folded, with the schema default ``node``."""
    return norm_key(unqualified_attr(point, "type", "node") or "node")


def _matching_points(root: ET.Element | None, point_text: object) -> list[ET.Element]:
    """The points of a data model a text names (:func:`ppt_label_level`).

    A point that says exactly the text is the one meant, so when any does,
    only those answer: "Act" is the node "Act", not "Practice" beside it.
    Otherwise every point whose text says it answers, a number not cut short.
    """
    wanted = norm_key(point_text)
    if not wanted:
        return []
    scored = [(point, ppt_label_level(wanted, norm_key(text_of_xml(point)))) for point in _smartart_points(root)]
    best = max((level for _point, level in scored), default=0)
    return [point for point, level in scored if best and level == best]


def check_ppt_smartart_exists(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check whether the selected slide owns at least one diagram data part.

    Asking for no diagram needs the seed, since deleting the slide moves
    another into its position, which otherwise reads as a slide that never
    held one, and putting a slide in front of it does the same
    (:func:`ppt_seed_guarded_slides`): the submission's slide at that
    position and the seed's slide there wherever it now sits, a copy of it
    included, are read, and none of them may hold one. Over the whole deck
    every slide of the seed has to still be in it, unless the slide deleted
    held no diagram.
    """
    expected = rule.params.get("expected_present", True)
    if not isinstance(expected, bool):
        return False
    slide = rule.params.get("slide")
    slides = ppt_slide_indices(doc, slide)
    if slides and not expected:
        slides = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: not _diagram_paths(seed, index, "data"),
        )
    if not slides:
        return False
    found = any(
        _diagram_paths(doc, slide, "data")
        for slide in slides
    )
    return found is expected


def _check_definition_name(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    kind: str,
    definition_name: str,
) -> bool:
    values = [
        value
        for slide in ppt_slide_indices(doc, rule.params.get("slide"))
        for path in _diagram_paths(doc, slide, kind)
        for value in _definition_values(doc.xml(path), definition_name)
    ]
    return _any_text_matches(
        values,
        rule.params.get("expected_name"),
        rule.params.get("comparison", Compare.EQUALS),
    )


def check_ppt_smartart_layout_name(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the ID or category of a slide's diagram layout definition."""
    return _check_definition_name(doc, rule, "layout", "layoutDef")


def _addressed_models(doc: OpenXmlPackage, rule: RuleDefinition) -> list[ET.Element] | None:
    """The data model of each SmartArt graphic on the slides a rule addresses; None when one of
    them is shown differently by PowerPoint and LibreOffice (:func:`_diagram_models`), since what
    its nodes are is not settled and the rule answers neither way."""
    models = [
        model
        for slide in ppt_slide_indices(doc, rule.params.get("slide"))
        for model in _diagram_models(doc, slide)
    ]
    return None if any(model is None for model in models) else [model for model in models if model is not None]


def _points_outgrow_seed(doc: OpenXmlPackage, rule: RuleDefinition, text: object) -> bool:
    """Whether the SmartArt graphics on the slides a rule addresses hold a node text in more nodes
    than the seed's did (:func:`~..rules_common.phrase_places_outgrow_seed`): a node added saying
    the text of the one a task is about -- as an assistant, joined where asked -- would answer in
    its place."""
    return phrase_places_outgrow_seed(doc, text, _point_texts(doc, rule.params.get("slide")))


def check_ppt_smartart_node_type(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check whether the SmartArt node carrying the selected text is an ordinary node or an assistant.

    A graphic whose nodes PowerPoint and LibreOffice show differently, or a
    text more nodes say than in the seed, settles no node (:func:`_addressed_models`,
    :func:`_points_outgrow_seed`).
    """
    expected = SMARTART_NODE_TYPES.get(str(rule.params.get("expected_type") or ""))
    models = _addressed_models(doc, rule)
    if not expected or models is None or _points_outgrow_seed(doc, rule, rule.params.get("point_text")):
        return False
    return any(
        _point_type(point) == expected
        for model in models
        for point in _matching_points(model, rule.params.get("point_text"))
    )


def check_ppt_smartart_point_connection(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Check that two named nodes are endpoints of one SmartArt connection.

    Only a parent-of connection (``dgm:cxn@type`` ``parOf``, the schema
    default) joins two nodes in the diagram; the others tie a node to the
    shapes the layout draws for it. A graphic whose nodes PowerPoint and
    LibreOffice show differently, or a text more nodes say than in the seed,
    settles no connection (:func:`_addressed_models`, :func:`_points_outgrow_seed`).
    """
    models = _addressed_models(doc, rule)
    texts = (rule.params.get("first_point_text"), rule.params.get("second_point_text"))
    if models is None or any(_points_outgrow_seed(doc, rule, text) for text in texts):
        return False
    for root in models:
        first_ids, second_ids = (
            {unqualified_attr(point, "modelId", "") for point in _matching_points(root, text)} - {""}
            for text in texts
        )
        for connection in child_elements(first_child(root, "cxnLst"), "cxn"):
            if (unqualified_attr(connection, "type", "") or "parOf") != "parOf":
                continue
            source = unqualified_attr(connection, "srcId", "")
            destination = unqualified_attr(connection, "destId", "")
            if (source in first_ids and destination in second_ids) or (
                source in second_ids and destination in first_ids
            ):
                return True
    return False


def check_ppt_smartart_point_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Count semantic nodes, optionally restricted to one point type.

    Without ``point_type`` the count is of the nodes and assistants the
    diagram shows, not of the presentation points and transitions the
    layout generates for them. ``point_type`` names a point type as the
    schema spells it (:data:`SMARTART_POINT_TYPES`), or ``assistant`` for
    ``asst``; any other names no type, and counting the points of no type
    would meet a count of none, so the rule fails. A graphic whose nodes
    PowerPoint and LibreOffice show differently has no one count
    (:func:`_addressed_models`).
    """
    stated = norm_key(rule.params.get("point_type"))
    wanted = SMARTART_NODE_TYPES.get(stated, stated)
    models = _addressed_models(doc, rule)
    if models is None or (wanted and wanted not in SMARTART_POINT_TYPES):
        return False
    counts = [
        sum(
            _point_type(point) == wanted if wanted else _point_type(point) in SEMANTIC_POINT_TYPES
            for point in _smartart_points(model)
        )
        for model in models
    ]
    return any(
        compare_count(
            count,
            rule.params.get("expected_count"),
            rule.params.get("count_comparison", Compare.EQUALS),
        )
        for count in counts
    )


BUILT_IN_LAYOUT_TYPES = frozenset(PPT_LAYOUT_TYPES.values())

LOCALISED_LAYOUT_NAMES = {
    "titleSlide": (
        "Titelfolie", "Diapositive de titre", "Diapositiva de título",
        "タイトル スライド", "標題投影片",
    ),
    "titleAndContent": (
        "Titel und Inhalt", "Titre et contenu", "Título y objetos",
        "タイトルとコンテンツ", "標題及內容",
    ),
    "sectionHeader": (
        "Abschnittsüberschrift", "En-tête de section", "Encabezado de sección",
        "セクション見出し", "章節標題",
    ),
    "twoContent": (
        "Zwei Inhalte", "Deux contenus", "Dos objetos", "2 つのコンテンツ", "兩項物件",
    ),
    "comparison": ("Vergleich", "Comparaison", "Comparación", "比較"),
    "titleonly": ("Nur Titel", "Titre seul", "Solo el título", "タイトルのみ", "只有標題"),
    "blank": ("Leer", "Vide", "En blanco", "白紙"),
    "contentwithcaption": (
        "Inhalt mit Überschrift", "Contenu avec légende", "Contenido con título",
        "タイトル付きのコンテンツ", "含標題的內容",
    ),
    "picturewithcaption": (
        "Bild mit Überschrift", "Image avec légende", "Imagen con título",
        "タイトル付きの図", "含標題的圖片",
    ),
}
"""The names PowerPoint gives each built-in layout in other interface
languages, beyond the English and Chinese names :func:`compare_layout_name`
knows, so a deck made in a German or Japanese PowerPoint shows its Title and
Content layout under a name that is still that layout's."""


# ---------------------------------------------------------------------------
# Masters and layouts
# ---------------------------------------------------------------------------


def _layout_is(
    doc: OpenXmlPackage,
    layout_path: str,
    expected: object,
    *,
    name_required: bool = False,
    seed: OpenXmlPackage | None = None,
) -> bool:
    """Whether one layout part is the layout a task names.

    A built-in layout is what its ``p:sldLayout@type`` makes it: the type
    decides which placeholders the layout lays out, and renaming ``cSld@name``
    changes none of them. So when the task names a built-in layout and the
    part's type is a built-in one (:func:`_layout_type`), the type has to be
    that layout's; any other layout -- a custom one included -- is matched by
    its name.

    ``name_required`` is for a rule about the layouts a master offers, which
    the Layout gallery lists by name: there a built-in layout also has to be
    shown under the name the task gives, or one of that layout's other names.

    ``seed`` is the file the submission started from, which tells what a
    layout LibreOffice saved as ``blank`` was (:func:`_layout_type`).
    """
    wanted = str(expected or "")
    root = doc.xml(layout_path) if layout_path else None
    if root is None or not wanted:
        return False
    layout_type = _layout_type(doc, layout_path, seed)
    named = next(
        (layout for layout in PPT_LAYOUT_TYPES if compare_layout_name(layout, wanted)),
        "",
    )
    if named and layout_type in BUILT_IN_LAYOUT_TYPES:
        if layout_type != PPT_LAYOUT_TYPES[named]:
            return False
        if not name_required:
            return True
    name = unqualified_attr(first_child(root, "cSld"), "name", "")
    if named and layout_type == PPT_LAYOUT_TYPES[named] and any(
        compare_layout_name(name, localised) for localised in LOCALISED_LAYOUT_NAMES[named]
    ):
        return True
    return compare_layout_name(
        name,
        wanted,
        layout_type="" if name_required else layout_type,
    )


LAYOUT_FURNITURE_PLACEHOLDERS = frozenset(("dt", "ftr", "sldNum", "hdr"))
"""The placeholders every layout, the Blank one included, may lay out."""


def _stated_layout_type(doc: OpenXmlPackage, layout_path: str) -> str:
    """A layout's ``p:sldLayout@type``, or "" when the type says nothing about it.

    A layout stating no type is ``cust``, the schema's default: PowerPoint
    writes a layout the user inserts or builds that way, and it is no
    built-in whatever placeholders it lays out. A layout typed ``blank`` that
    lays out a placeholder other than the date, footer, slide number or
    header is not the Blank layout: LibreOffice types every layout it has no
    type for that way -- Section Header, Comparison, the two caption layouts
    and every custom layout -- so its stated type tells nothing.
    """
    root = doc.xml(layout_path) if layout_path else None
    if root is None:
        return ""
    layout_type = unqualified_attr(root, "type", "") or "cust"
    if layout_type == "blank" and any(
        (kind := ppt_placeholder(shape)[0]) and kind not in LAYOUT_FURNITURE_PLACEHOLDERS
        for shape in descendants(ppt_part_shape_tree(doc, layout_path), "sp")
    ):
        return ""
    return layout_type


def _layout_type(doc: OpenXmlPackage, layout_path: str, seed: OpenXmlPackage | None) -> str:
    """The layout type a layout part is, or "" when nothing tells it (:func:`_stated_layout_type`).

    A layout LibreOffice saved as ``blank`` keeps its ``cSld`` name, so it is
    the type the seed's layouts of that name state, when they state one and
    agree (the seed's Blank layout lays out no content, so it is not one of
    them). Its placeholders do not tell it: a custom layout of a title and a
    content placeholder lays out what Title and Content does, and a Section
    Header the same. Without the seed, such a layout is told by its name.
    """
    layout_type = _stated_layout_type(doc, layout_path)
    key = _layout_name_key(doc, layout_path)
    if layout_type or seed is None or not key:
        return layout_type
    seed_types = {
        _stated_layout_type(seed, path)
        for path in _presentation_layout_paths(seed)
        if _layout_name_key(seed, path) == key
    }
    seed_type = next(iter(seed_types)) if len(seed_types) == 1 else ""
    return "" if seed_type == "blank" else seed_type


def _context_seed(context: RuleContext | None) -> OpenXmlPackage | None:
    """The file the submission started from, when the scorer was given it."""
    return context.seed_document() if context is not None else None


def _presentation_master_paths(doc: OpenXmlPackage) -> list[str]:
    """The slide masters the presentation lists in ``p:sldMasterIdLst``.

    A master part the list does not name is left over in the package and
    reaches no slide.
    """
    root = doc.xml("ppt/presentation.xml")
    relationships = doc.rels("ppt/presentation.xml")
    paths: list[str] = []
    for entry in child_elements(first_child(root, "sldMasterIdLst"), "sldMasterId"):
        path = relationships.get(ns_attr(entry, REL_NS, "id", ""), {}).get("path", "")
        if path and doc.has(path) and path not in paths:
            paths.append(path)
    return paths


def _presentation_layout_paths(doc: OpenXmlPackage) -> list[str]:
    """The slide layouts owned by the masters the presentation lists."""
    return list(
        dict.fromkeys(
            path
            for master_path in _presentation_master_paths(doc)
            for path in _master_layout_paths(doc, master_path)
        )
    )


def check_ppt_slide_layout_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Count the slide layouts the presentation's masters own."""
    return compare_count(
        len(_presentation_layout_paths(doc)),
        rule.params.get("expected_count"),
        rule.params.get("count_comparison", Compare.EQUALS),
    )


def _master_path(doc: OpenXmlPackage, master_index: object) -> str:
    """The master one-based ``master_index`` counts to in the presentation's master list.

    Masters are numbered in the order ``p:sldMasterIdLst`` lists them, the
    order the Slide Master view shows them in (:func:`_presentation_master_paths`),
    not by the number in a part's file name: LibreOffice names a master it
    adds after the layouts it imported, so the second master of a deck it
    saved can be ``slideMaster12.xml``.
    """
    if (
        not isinstance(master_index, int)
        or isinstance(master_index, bool)
        or master_index < 1
    ):
        return ""
    masters = _presentation_master_paths(doc)
    return masters[master_index - 1] if master_index <= len(masters) else ""


def _used_layout_paths(doc: OpenXmlPackage, master_path: str) -> list[str]:
    """The layouts of one master that the presentation's slides are laid out on, in slide order.

    LibreOffice imports each layout as a master page of its own, and its
    Slide Master view edits the master page of the slides on screen: a
    change made there is saved onto the layout those slides use, and the
    master's other layouts keep what they had.
    """
    owned = set(_master_layout_paths(doc, master_path))
    return list(
        dict.fromkeys(
            path
            for slide in ppt_slide_indices(doc)
            if (path := ppt_layout_path(doc, slide)) in owned
        )
    )


def _theme_path(doc: OpenXmlPackage, master_path: str) -> str:
    return ppt_related_part_path(doc, master_path, "theme")


def _master_layout_paths(doc: OpenXmlPackage, master_path: str) -> list[str]:
    wanted = relationship_uri("slideLayout")
    return (
        [
            path
            for rel in doc.rels(master_path).values()
            if rel.get("type") == wanted
            and doc.has(path := rel.get("path", ""))
        ]
        if master_path
        else []
    )


def check_ppt_master_count(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Count the slide masters the presentation lists.

    PowerPoint shows every master the presentation lists, but LibreOffice
    takes masters that share one theme part for one master and saves them
    as one. In such a presentation the two applications disagree on the
    count, so no count holds.
    """
    masters = _presentation_master_paths(doc)
    themes = [_theme_path(doc, path) for path in masters]
    if len(set(themes)) != len(themes):
        return False
    return compare_count(
        len(masters),
        rule.params.get("expected_count"),
        rule.params.get("count_comparison", Compare.EQUALS),
    )


def check_ppt_master_has_layout(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check whether one numbered master owns a named layout (:func:`_layout_is`)."""
    expected_present = rule.params.get("expected_present", True)
    if not isinstance(expected_present, bool):
        return False
    master_path = _master_path(doc, rule.params.get("master_index"))
    if not master_path:
        return False
    seed = _context_seed(context)
    found = any(
        _layout_is(doc, path, rule.params.get("expected_layout"), name_required=True, seed=seed)
        for path in _master_layout_paths(doc, master_path)
    )
    return found is expected_present


def check_ppt_slide_master_layout_count(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Count layouts owned by the master linked from one slide."""
    return any(
        compare_count(
            len(_master_layout_paths(doc, ppt_slide_master_path(doc, slide))),
            rule.params.get("expected_count"),
            rule.params.get("count_comparison", Compare.EQUALS),
        )
        for slide in ppt_slide_indices(doc, rule.params.get("slide"))
    )


def check_ppt_slide_master_has_layout(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check a layout name among those owned by the selected slide's master (:func:`_layout_is`)."""
    expected = rule.params.get("expected_layout")
    seed = _context_seed(context)
    return any(
        _layout_is(doc, path, expected, name_required=True, seed=seed)
        for slide in ppt_slide_indices(doc, rule.params.get("slide"))
        for path in _master_layout_paths(doc, ppt_slide_master_path(doc, slide))
    )


# ---------------------------------------------------------------------------
# Backgrounds
# ---------------------------------------------------------------------------


def _background_properties(root: ET.Element | None) -> ET.Element | None:
    return first_child(first_child(first_child(root, "cSld"), "bg"), "bgPr")


BACKGROUND_FILL_KINDS = {
    "solidFill": "solid",
    "gradFill": "gradient",
    "blipFill": "picture",
    "pattFill": "pattern",
    "noFill": "none",
}


def _part_master_path(doc: OpenXmlPackage, part_path: str) -> str:
    """The slide master whose colour map and theme one slide, layout or master uses."""
    root = doc.xml(part_path) if part_path else None
    kind = local_name(root.tag) if root is not None else ""
    if kind == "sldMaster":
        return part_path
    if kind == "sld":
        part_path = ppt_related_part_path(doc, part_path, "slideLayout")
    return ppt_related_part_path(doc, part_path, "slideMaster")


def _background_fill(
    doc: OpenXmlPackage, part_path: str
) -> tuple[ET.Element | None, ET.Element | None]:
    """The fill one part's own background paints, and the colour ``phClr`` stands for in it.

    ``p:bgPr`` states the fill; one whose every colour is wholly transparent
    (``a:alpha`` 0) paints nothing, which is how LibreOffice saves it.
    ``p:bgRef`` - what the Background Styles
    gallery writes - points into the theme's fill styles instead, from 1001
    up into the background fills, and its own colour fills the ``phClr`` the
    style leaves open; an index of 0 or 1000 is no background.
    """
    root = doc.xml(part_path) if part_path else None
    background = first_child(first_child(root, "cSld"), "bg")
    properties = first_child(background, "bgPr")
    if properties is not None:
        fill = next((child for child in properties if local_name(child.tag) in BACKGROUND_FILL_KINDS), None)
        opacities = ppt_fill_opacities(fill)
        if opacities and not any(opacities):
            return ET.Element("noFill"), None
        return fill, None
    reference = first_child(background, "bgRef")
    index = xsd_int_value(unqualified_attr(reference, "idx", None))
    if reference is None or index is None or index < 0:
        return None, None
    placeholder = next(iter(reference), None)
    if index in (0, 1000):
        return ET.Element("noFill"), placeholder
    styles = first_descendant(
        ppt_master_theme_root(doc, _part_master_path(doc, part_path)),
        "bgFillStyleLst" if index > 1000 else "fillStyleLst",
    )
    entries = list(styles) if styles is not None else []
    position = index - 1001 if index > 1000 else index - 1
    return (entries[position] if 0 <= position < len(entries) else None), placeholder


def _background_fill_kind(doc: OpenXmlPackage, part_path: str) -> str:
    """The kind of fill one part's own background paints, or "" when it states none."""
    fill, _placeholder = _background_fill(doc, part_path)
    return BACKGROUND_FILL_KINDS.get(local_name(fill.tag), "") if fill is not None else ""


def check_ppt_slide_background_present(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check whether one slide states a background of its own.

    A background of its own is ``p:bgPr`` or a ``p:bgRef`` into the theme's
    background styles; either covers the layout's background. With several
    slides addressed, one of them having one answers true, and false needs
    none of them to have one.

    Asking for no background needs the seed, since deleting a backgrounded
    slide moves another into its position, which otherwise reads as a slide
    that never carried one, and putting a slide in front of it does the same
    (:func:`ppt_seed_guarded_slides`): the submission's slide at that
    position and the seed's slide there wherever it now sits, a copy of it
    included, are read, and none of them may have one. Over the whole deck
    every slide of the seed has to still be in it, unless the slide deleted
    had no background of its own.
    """
    expected = rule.params.get("expected_present", True)
    if not isinstance(expected, bool):
        return False
    slide = rule.params.get("slide")
    slides = ppt_slide_indices(doc, slide)
    if slides and not expected:
        slides = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: not _own_background(seed, index),
        )
    if not slides:
        return False
    return any(_own_background(doc, index) for index in slides) is expected


def _own_background(doc: OpenXmlPackage, slide: int) -> bool:
    """Whether one slide states a background of its own: a ``p:bgPr`` or a ``p:bgRef``."""
    background = first_child(first_child(doc.xml(doc.ppt_slide_path(slide)), "cSld"), "bg")
    return any(first_child(background, name) is not None for name in ("bgPr", "bgRef"))


def _opacity_percent(fill: ET.Element) -> float:
    alpha = first_descendant(fill, "alpha")
    value = dml_positive_fixed_percentage_value(unqualified_attr(alpha, "val", None))
    return 100.0 if value is None else float(value) / 1000.0


def _fill_color_values(
    doc: OpenXmlPackage,
    master_path: str,
    fill: ET.Element | None,
    placeholder: ET.Element | None,
    color_map: ET.Element | None = None,
) -> list[str]:
    """The colours one solid fill paints, as hex and as the scheme slot it names.

    A ``phClr`` in a theme style is the reference's own colour, so it answers
    as that colour does. ``color_map`` is the colour map of the slide the
    fill is drawn on (:func:`ppt_part_color_map`).
    """
    color = next(iter(fill), None) if fill is not None else None
    if color is None:
        return []
    if unqualified_attr(color, "val", "") == "phClr":
        rendered = ppt_rendered_rgb(doc, master_path, color, placeholder, color_map=color_map)
        values = [] if rendered is None else ["".join(f"{channel:02X}" for channel in rendered)]
        if placeholder is not None and not any(
            local_name(modifier.tag) in COLOR_CHANGING_MODIFIERS for modifier in color
        ):
            values.extend(
                ppt_color_values(placeholder, doc=doc, master_path=master_path, color_map=color_map)
            )
        return values
    return ppt_color_values(fill, doc=doc, master_path=master_path, color_map=color_map)


def check_ppt_slide_background_solid_fill(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Check the solid fill of one slide's own background.

    The colour is the one the fill renders as, through the slide's colour
    map and theme, so a hex matches a theme swatch that paints it; a scheme
    slot name matches the slot stated without lightening or darkening, and
    the hex that slot renders as. Without ``slide`` every slide has to show
    the fill, as a task about the deck's background means.
    """
    expected_color = rule.params.get("expected_color")
    expected_opacity = rule.params.get("expected_opacity_percent")
    if not expected_color and expected_opacity is None:
        return False

    def filled(slide: int) -> bool:
        slide_path = doc.ppt_slide_path(slide) or ""
        fill, placeholder = _background_fill(doc, slide_path)
        if fill is None or local_name(fill.tag) != "solidFill":
            return False
        master_path = _part_master_path(doc, slide_path)
        color_map = ppt_part_color_map(doc, slide_path, master_path, layout_path=ppt_layout_path(doc, slide))
        colors = _fill_color_values(doc, master_path, fill, placeholder, color_map)
        color_ok = not expected_color or ppt_colors_answer(
            colors, expected_color, doc, master_path, color_map=color_map
        )
        opacity_ok = expected_opacity is None or (
            isinstance(expected_opacity, (int, float))
            and not isinstance(expected_opacity, bool)
            and compare_number(
                _opacity_percent(fill),
                float(expected_opacity),
                Compare.EQUALS,
                THOUSANDTH_PERCENT_TOLERANCE,
            )
        )
        return color_ok and opacity_ok

    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    return bool(slides) and all(filled(slide) for slide in slides)


BACKGROUND_LUMINANCE_PARAMETERS = (
    ("expected_lum_mod_percent", "lumMod", 100.0),
    ("expected_lum_off_percent", "lumOff", 0.0),
)
"""The luminance modifiers a rule can name, each with the percentage that changes nothing."""


def _background_scheme_color(
    doc: OpenXmlPackage, slide_path: str
) -> tuple[str, list[ET.Element]] | None:
    """The scheme slot one slide's own solid background paints with, and every modifier applied to it.

    ``p:bgPr`` states the fill; a ``p:bgRef`` selects a theme background
    style (:func:`_background_fill`) whose ``phClr`` is the reference's own
    colour, so the slot is the reference's and the modifiers are the
    reference's followed by the style's. None is a background that is not a
    solid fill of a scheme colour.
    """
    fill, placeholder = _background_fill(doc, slide_path)
    color = next(iter(fill), None) if fill is not None and local_name(fill.tag) == "solidFill" else None
    if color is None or local_name(color.tag) != "schemeClr":
        return None
    modifiers = list(color)
    if unqualified_attr(color, "val", "") == "phClr":
        if placeholder is None or local_name(placeholder.tag) != "schemeClr":
            return None
        modifiers = [*placeholder, *modifiers]
        color = placeholder
    slot = unqualified_attr(color, "val", "")
    return (slot, modifiers) if slot else None


def _background_plain_black(doc: OpenXmlPackage, slide_path: str) -> bool:
    """Whether one slide's own solid background is an unmodified ``a:srgbClr val="000000"``.

    LibreOffice saves any theme colour that renders as pure black -- ``dk1``
    and ``tx1`` in the usual theme, any slot a theme makes black -- as that
    literal, dropping the slot, so it is the form a black theme background
    takes once LibreOffice has saved it.
    """
    fill, placeholder = _background_fill(doc, slide_path)
    color = next(iter(fill), None) if fill is not None and local_name(fill.tag) == "solidFill" else None
    if color is not None and local_name(color.tag) == "schemeClr" and unqualified_attr(color, "val", "") == "phClr":
        color = placeholder
    return (
        color is not None
        and local_name(color.tag) == "srgbClr"
        and unqualified_attr(color, "val", "").upper() == "000000"
        and not len(color)
    )


def check_ppt_slide_background_scheme_color(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Check a slide background's scheme color and luminance modifiers.

    The background is the slide's own solid fill, stated in ``p:bgPr`` or
    selected by ``p:bgRef`` (:func:`_background_scheme_color`). The stated
    slot and the expected one are compared as the theme slots they paint
    with (:func:`~.ppt_dom.ppt_mapped_scheme_slot`), through the slide's own
    colour-map override when it states one and its master's map otherwise,
    so ``tx1`` and ``dk1`` answer for each other under the usual map. A
    luminance modifier the rule does not name, and one the colour does not
    state, is 100% for ``a:lumMod`` and 0% for ``a:lumOff``, the values that
    change nothing; so ``accent1`` darkened to half is not ``accent1``. Any
    other modifier that changes the colour -- a tint, a shade, a saturation
    change -- makes it a colour no slot and luminance pair names, and fails.

    LibreOffice cannot keep a theme colour that renders as pure black, and
    saves it as plain black (:func:`_background_plain_black`); so plain
    black answers an unmodified slot that paints black on that slide, the
    only form such a background has in a file LibreOffice saved.

    Without ``slide`` every slide has to name the colour, as a task about the
    deck's background means.
    """
    expected = rule.params.get("expected_scheme_color")
    if not norm_key(expected):
        return False
    wanted: dict[str, float] = {}
    for parameter, tag, identity in BACKGROUND_LUMINANCE_PARAMETERS:
        value = rule.params.get(parameter, identity)
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            return False
        wanted[tag] = float(value)

    def named(slide: int) -> bool:
        slide_path = doc.ppt_slide_path(slide) or ""
        stated = _background_scheme_color(doc, slide_path)
        if stated is None:
            return (
                _background_plain_black(doc, slide_path)
                and all(wanted[tag] == identity for _parameter, tag, identity in BACKGROUND_LUMINANCE_PARAMETERS)
                and ppt_expected_rgb(expected, doc, slide) == (0, 0, 0)
            )
        slot, modifiers = stated
        color_map = ppt_part_color_map(
            doc, slide_path, _part_master_path(doc, slide_path), layout_path=ppt_layout_path(doc, slide)
        )
        if ppt_mapped_scheme_slot(slot, color_map) != ppt_mapped_scheme_slot(expected, color_map):
            return False
        changing = [
            modifier for modifier in modifiers if local_name(modifier.tag) in COLOR_CHANGING_MODIFIERS
        ]
        if any(local_name(modifier.tag) not in wanted for modifier in changing):
            return False
        return all(_luminance_agrees(changing, tag, value) for tag, value in wanted.items())

    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    return bool(slides) and all(named(slide) for slide in slides)


def _luminance_agrees(modifiers: list[ET.Element], tag: str, expected: float) -> bool:
    """Whether a colour's one ``tag`` modifier, 100% or 0% when it states none, is ``expected`` percent."""
    stated = [modifier for modifier in modifiers if local_name(modifier.tag) == tag]
    if len(stated) > 1:
        return False
    if stated:
        raw = xsd_int_value(unqualified_attr(stated[0], "val", None))
        actual = None if raw is None else raw / 1000.0
    else:
        actual = next(identity for _parameter, name, identity in BACKGROUND_LUMINANCE_PARAMETERS if name == tag)
    return actual is not None and compare_number(actual, expected, Compare.EQUALS, THOUSANDTH_PERCENT_TOLERANCE)


def _effective_background(
    doc: OpenXmlPackage, slide: int
) -> tuple[ET.Element | None, str]:
    """The ``p:bg`` a slide is drawn over, and the master its colours resolve through.

    A slide that states no background shows its layout's, and a layout that
    states none shows its master's.
    """
    slide_path = doc.ppt_slide_path(slide) or ""
    layout_path = ppt_layout_path(doc, slide)
    master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    for path in (slide_path, layout_path, master_path):
        background = first_child(first_child(doc.xml(path) if path else None, "cSld"), "bg")
        if background is not None:
            return background, master_path
    return None, master_path


WHITE_PAPER = (255, 255, 255)
"""What PowerPoint and LibreOffice show beneath a slide background: white, through a see-through
fill and where the background paints nothing."""


def _background_rgb(doc: OpenXmlPackage, slide: int) -> tuple[int, int, int] | None:
    """The one colour a slide's background renders as, or None when it is not one colour.

    ``p:bgRef`` points into the theme's fill styles -- from 1001 up into the
    background fills -- and colours the ``phClr`` a style leaves open. A
    solid fill partly or wholly transparent (``a:alpha``) shows blended with
    the white beneath it, and a background painting nothing shows white
    (:data:`WHITE_PAPER`).
    """
    background, master_path = _effective_background(doc, slide)
    color_map = ppt_slide_color_map(doc, slide)
    properties = first_child(background, "bgPr")
    if properties is not None:
        fill = first_child(properties, "solidFill")
        if fill is None:
            return WHITE_PAPER if first_child(properties, "noFill") is not None else None
        shown = ppt_rendered_rgb(doc, master_path, next(iter(fill), None), color_map=color_map)
        opacities = ppt_fill_opacities(fill)
        if shown is None or not opacities:
            return None
        opacity = opacities[0] / 100
        red, green, blue = (
            round(opacity * channel + (1 - opacity) * paper) for channel, paper in zip(shown, WHITE_PAPER)
        )
        return red, green, blue
    reference = first_child(background, "bgRef")
    index = xsd_int_value(unqualified_attr(reference, "idx", None))
    if reference is None or index is None or index < 1:
        return None
    styles = first_descendant(
        ppt_master_theme_root(doc, master_path),
        "bgFillStyleLst" if index >= 1001 else "fillStyleLst",
    )
    entries = [child for child in styles] if styles is not None else []
    position = index - 1001 if index >= 1001 else index - 1
    fill = entries[position] if 0 <= position < len(entries) else None
    if fill is None or local_name(fill.tag) != "solidFill":
        return None
    return ppt_rendered_rgb(
        doc, master_path, next(iter(fill), None), next(iter(reference), None), color_map=color_map
    )


def check_ppt_slide_background_color(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Check the colour a slide's background renders as, wherever it is set.

    A theme slot the task names (``accent1``, "Text 1") is the colour it
    paints on each slide, through that slide's master theme and colour map
    (:func:`ppt_expected_rgb`). ``tolerance`` defaults to the per-channel
    window every other PPT colour rule allows, so a theme swatch a resave
    rounds a shade differently still answers.
    """
    color = rule.params.get("expected_color")
    tolerance = (
        rule.number("tolerance")
        if "tolerance" in rule.params
        else float(TINTED_COLOR_CHANNEL_TOLERANCE)
    )
    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    if tolerance is None or tolerance < 0 or not slides:
        return False
    return all(
        (expected := ppt_expected_rgb(color, doc, slide)) is not None
        and ppt_rgb_close(_background_rgb(doc, slide), expected, tolerance)
        for slide in slides
    )


def check_ppt_master_background_fill(
    doc: OpenXmlPackage, rule: RuleDefinition
) -> bool:
    """Check the direct fill kind of one numbered slide-master background.

    A master that is not in the package states no fill, and an unstated
    ``fill_kind`` reads as no fill too, so without both guards the rule
    answers "no fill" to a question about a master nobody named.

    LibreOffice saves a master's background onto each of its layouts and
    states none on the master, so a master stating no background answers
    with the fill its layouts state, when they all state the same kind. Its
    Slide Master view changes only the layouts the slides use
    (:func:`_used_layout_paths`), so those are the layouts read; a master no
    slide uses answers with all of them. A layout that states no background
    shows the master's, which is none, and a layout that already stated its
    own in the seed keeps it whatever the master is given
    (:func:`_seed_layouts_with_background`), so it says nothing about the
    master; with only such layouts the master's background cannot be told.
    A master and layouts stating no background paint none.
    """
    expected = str(rule.params.get("fill_kind") or "")
    master_index = rule.params.get("master_index")
    master_path = _master_path(doc, master_index)
    if not expected or not master_path:
        return False
    kind = _background_fill_kind(doc, master_path)
    if not kind:
        seed = seed_in_scope(doc)
        overriding = _seed_layouts_with_background(seed, master_index) if seed is not None else set()
        layouts = [
            path for path in _used_layout_paths(doc, master_path) if _layout_name_key(doc, path) not in overriding
        ] or [path for path in _master_layout_paths(doc, master_path) if _layout_name_key(doc, path) not in overriding]
        kinds = {_background_fill_kind(doc, path) or "none" for path in layouts}
        if not _master_layout_paths(doc, master_path):
            kinds = {"none"}
        kind = kinds.pop() if len(kinds) == 1 else ""
    return bool(kind) and kind == expected


def _seed_layouts_with_background(seed: OpenXmlPackage, master_index: object) -> set[str]:
    """The name keys of the seed master's layouts that state a background of their own."""
    master_path = _master_path(seed, master_index)
    return {
        _layout_name_key(seed, path)
        for path in _master_layout_paths(seed, master_path)
        if _background_fill_kind(seed, path)
    }


def _layout_background_fill_kind(doc: OpenXmlPackage, layout_path: str) -> str:
    """The kind of fill a layout's background shows.

    A layout that states no background shows its master's, and a master
    stating none either leaves the background unpainted, which is no fill.
    """
    for path in (layout_path, _part_master_path(doc, layout_path)):
        kind = _background_fill_kind(doc, path)
        if kind:
            return kind
    return "none" if layout_path else ""


def check_ppt_slide_layout_background_fill(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the fill kind the background of the layout applied to one slide shows.

    The fill is the layout's own, or the one it shows from its master
    (:func:`_layout_background_fill_kind`); ``expected_layout`` names the
    layout as :func:`_layout_is` matches it.
    """
    expected_layout = rule.params.get("expected_layout")
    fill_kind = str(rule.params.get("fill_kind") or "")
    seed = _context_seed(context)
    return bool(fill_kind) and any(
        (
            not expected_layout
            or _layout_is(doc, ppt_layout_path(doc, slide), expected_layout, seed=seed)
        )
        and _layout_background_fill_kind(doc, ppt_layout_path(doc, slide)) == fill_kind
        for slide in ppt_slide_indices(doc, rule.params.get("slide"))
    )


def check_ppt_slide_uses_layout(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check that one slide is laid out by a layout the deck's masters already offered.

    Applying a layout (Home > Layout) points the slide at one of the layouts its
    master owns, so the slide's layout has to be the one the task names
    (:func:`_layout_is`) and be, by its name, a layout of the seed that was that
    layout there too. Retyping or renaming the layout the slide already had
    changes no placeholder the slide shows, so every layout name the seed's
    masters offered has to be offered still, and a layout the seed's layout of
    that name was not does not answer. Without the seed the rule fails.
    """
    seed = _context_seed(context)
    slide = rule.integer("slide", minimum=1)
    expected = rule.params.get("expected_layout")
    if seed is None or slide is None or not expected or slide > doc.ppt_slide_count():
        return False
    seed_layouts = _presentation_layout_paths(seed)
    offered = {_layout_name_key(doc, path) for path in _presentation_layout_paths(doc)}
    if not {_layout_name_key(seed, path) for path in seed_layouts} <= offered:
        return False
    path = ppt_layout_path(doc, slide)
    if not path or not _layout_is(doc, path, expected, seed=seed):
        return False
    key = _layout_name_key(doc, path)
    return bool(key) and any(
        _layout_name_key(seed, seed_path) == key and _layout_is(seed, seed_path, expected, seed=seed)
        for seed_path in seed_layouts
    )


# ---------------------------------------------------------------------------
# Layout shape text
# ---------------------------------------------------------------------------


def _layout_shape_named(shape: ET.Element, wanted: str) -> bool:
    """Whether a shape on a layout carries a folded name a task gives it.

    A name answers as part of a longer one without cutting a number short
    (:func:`ppt_label_level`). LibreOffice renames every placeholder of a
    layout it keeps as one "PlaceHolder N" when it saves, so such a
    placeholder answers only to the name PowerPoint gives a placeholder of
    its kind (:func:`placeholder_kind_level`), never to the name it records
    (:func:`ppt_shape_own_labels`): "Title 1" is the layout's title
    placeholder whatever it is called now, and "Agenda" is no placeholder
    the seed happened to call that. A placeholder LibreOffice saves as an
    ordinary object -- a picture or table placeholder, one given another
    shape -- keeps its name and answers to it.
    """
    actual = norm_key(ppt_shape_own_labels(shape)[0])
    return bool(actual and ppt_label_level(wanted, actual)) or bool(placeholder_kind_level(shape, wanted))


def check_ppt_layout_shape_text(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check text in one named shape (:func:`_layout_shape_named`) on one named layout
    owned by a slide's master (the layout as :func:`_layout_is` matches it).

    A shape hidden in the Selection Pane, or inside a hidden group, is not
    drawn (:func:`ppt_shown_objects`), so its text is on no layout.
    """
    layout_name = str(rule.params.get("layout_name") or "")
    shape_name = norm_key(rule.params.get("shape_name"))
    expected = norm_key(rule.params.get("expected_text"))
    if not layout_name or not shape_name or not expected:
        return False
    seed = _context_seed(context)
    for slide in ppt_slide_indices(doc, rule.params.get("slide")):
        for path in _master_layout_paths(doc, ppt_slide_master_path(doc, slide)):
            if not _layout_is(doc, path, layout_name, seed=seed):
                continue
            for shape in ppt_shown_objects(doc, path)[0]:
                if local_name(shape.tag) == "sp" and _layout_shape_named(shape, shape_name) and expected in norm_key(text_of_xml(shape)):
                    return True
    return False


MASTER_TEXT_STYLE_NAMES = {"title": "titleStyle", "body": "bodyStyle", "other": "otherStyle"}
"""The ``p:txStyles`` child each text style area a rule names is written in."""

PPT_MASTER_PLACEHOLDER_AREAS = {"title": "title", "body": "body"}
"""The master placeholder whose own list style a title or body text style level sits under."""


# ---------------------------------------------------------------------------
# Master text styles
# ---------------------------------------------------------------------------


def _master_level_chains(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> list[list[ET.Element]] | None:
    """The paragraph properties one level of a master's text style is drawn with, nearest first.

    The master's title or body placeholder may state the level in its own
    list style, which covers ``p:txStyles`` for every slide inheriting from
    it; the level of ``p:titleStyle``, ``p:bodyStyle`` or ``p:otherStyle``
    comes next. That is one chain. LibreOffice writes neither on the master
    and states the level on each layout's placeholder instead, the master's
    own value on the layouts that inherited it and the layout's override on
    the others. The built-in layouts legitimately set the same level
    differently -- a Section Header's title is larger, a caption layout's
    smaller, its text unbulleted -- so a master stating the level nowhere
    answers with the chain of each layout that lays out the primary,
    full-size title or body placeholder, ignoring the half- and quarter-size
    placeholders, any layout not stating the level, any layout whose
    namesake in the seed laid out no such placeholder
    (:func:`_seed_layouts_without`), and any layout whose namesake in the
    seed already overrode the level (:func:`_seed_overriding_layouts`). Of
    those, the layouts the slides use are read when there are any: they are
    the master pages LibreOffice's Slide Master view edits
    (:func:`_used_layout_paths`). The rule holds only when it holds on
    every layout read. A level stated nowhere is one empty chain, the
    application's defaults. None is a master, area or level (one to five, the
    levels the master view shows) the rule cannot address.
    """
    area = str(rule.params.get("text_style_area") or "")
    master_index = rule.params.get("master_index")
    master_path = _master_path(doc, master_index)
    level = rule.params.get("paragraph_level", 1)
    if (
        area not in MASTER_TEXT_STYLE_NAMES
        or not master_path
        or not isinstance(level, int)
        or isinstance(level, bool)
        or level not in range(1, 6)
    ):
        return None
    name = f"lvl{level}pPr"
    kind = PPT_MASTER_PLACEHOLDER_AREAS.get(area, "")

    def placeholder_level(path: str, *, full_size_only: bool = False) -> ET.Element | None:
        shape = ppt_placeholder_shape(doc, path, kind, "") if kind else None
        if shape is None:
            return None
        if full_size_only and unqualified_attr(first_descendant(shape, "ph"), "sz", "full") != "full":
            return None
        return first_child(first_child(first_child(shape, "txBody"), "lstStyle"), name)

    text_styles = first_child(doc.xml(master_path), "txStyles")
    chain = [
        holder
        for holder in (
            placeholder_level(master_path),
            first_child(first_child(text_styles, MASTER_TEXT_STYLE_NAMES[area]), name),
        )
        if holder is not None
    ]
    if not kind or chain:
        return [chain]
    seed = context.seed_document() if context is not None else None
    overriding, added = (
        (_seed_overriding_layouts(seed, master_index, kind, name), _seed_layouts_without(seed, master_index, kind))
        if seed is not None
        else (set(), set())
    )
    layouts = [
        (path, holder)
        for path in _master_layout_paths(doc, master_path)
        if _layout_name_key(doc, path) not in added
        and (holder := placeholder_level(path, full_size_only=True)) is not None
    ]
    inheriting = [(path, holder) for path, holder in layouts if _layout_name_key(doc, path) not in overriding]
    read = inheriting or layouts
    used = _used_layout_paths(doc, master_path)
    return [[holder] for _, holder in [entry for entry in read if entry[0] in used] or read] or [chain]


def _layout_name_key(doc: OpenXmlPackage, layout_path: str) -> str:
    """A layout's ``cSld`` name, as a key a resave keeps."""
    return norm_key(unqualified_attr(first_child(doc.xml(layout_path), "cSld"), "name", ""))


def _seed_overriding_layouts(seed: OpenXmlPackage, master_index: object, kind: str, level: str) -> set[str]:
    """The name keys of the seed master's layouts whose own title or body placeholder states a level.

    Such a layout overrides the master's text style for that level, and keeps
    its override when the master is restyled, so what it states says nothing
    about the master. A placeholder stating an empty level overrides nothing.
    A placeholder hidden in Slide Master view still passes its levels down, so
    it is read like any other (:func:`_layout_placeholders`).
    """
    master_path = _master_path(seed, master_index)
    return {
        _layout_name_key(seed, path)
        for path in _master_layout_paths(seed, master_path)
        if any(
            MASTER_PLACEHOLDERS.get(ppt_placeholder(shape)[0]) == kind
            and (stated := first_child(first_child(first_child(shape, "txBody"), "lstStyle"), level)) is not None
            and (stated.attrib or len(stated))
            for shape in _layout_placeholders(seed, path)
        )
    }


def _seed_layouts_without(seed: OpenXmlPackage, master_index: object, kind: str) -> set[str]:
    """The name keys of the seed master's layouts that lay out no title or body placeholder of a kind.

    LibreOffice gives every layout it saves a title and a body placeholder.
    On a layout that had none, the one it adds is formatted partly by
    LibreOffice itself -- it leaves out the master's bullets -- so what it
    states says nothing about the master's text style.
    """
    master_path = _master_path(seed, master_index)
    return {
        _layout_name_key(seed, path)
        for path in _master_layout_paths(seed, master_path)
        if not any(MASTER_PLACEHOLDERS.get(ppt_placeholder(shape)[0]) == kind for shape in _layout_placeholders(seed, path))
    }


def _layout_placeholders(doc: OpenXmlPackage, layout_path: str) -> list[ET.Element]:
    """The shapes a layout places in the ``mc:AlternateContent`` branch PowerPoint takes,
    hidden ones included: a hidden placeholder lends its formatting all the same."""
    tree = ppt_part_shape_tree(doc, layout_path)
    if tree is None:
        return []
    parents = ppt_parent_index(tree)
    return [
        element
        for element in tree.iter()
        if local_name(element.tag) == "sp" and ppt_in_taken_branch(element, parents)
    ]


def _run_defaults(chain: list[ET.Element]) -> list[ET.Element]:
    """The run defaults (``a:defRPr``) the levels of a chain state, nearest first."""
    return [holder for level in chain if (holder := first_child(level, "defRPr")) is not None]


def _holds_on_every_chain(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
    holds: Callable[[list[ET.Element]], bool],
) -> bool:
    """Whether a master text style level exists and ``holds`` on every chain it is drawn with."""
    chains = _master_level_chains(doc, rule, context)
    return bool(chains) and all(holds(chain) for chain in chains)


def check_ppt_master_text_style_level_font(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the font one level of a slide-master text style is set in.

    The face is the nearest the level's chain states for the script
    (:func:`_master_level_chains`). A theme font reference such as
    ``+mj-lt`` is the font the master's theme names for it, which is what
    the Customize Fonts dialog changes.
    """
    script = rule.params.get("font_script")
    master_path = _master_path(doc, rule.params.get("master_index"))

    def holds(chain: list[ET.Element]) -> bool:
        stated = next(
            (
                (face, holder)
                for holder in _run_defaults(chain)
                if (face := ppt_font_value(holder, script))
            ),
            None,
        )
        if stated is None:
            return False
        face, holder = stated
        actual = ppt_resolved_typeface(
            doc,
            master_path,
            face,
            languages=(unqualified_attr(holder, "lang", None), unqualified_attr(holder, "altLang", None)),
        )
        return bool(actual) and compare_font(actual, rule.params.get("expected_font"))

    return _holds_on_every_chain(doc, rule, context, holds)


def check_ppt_master_text_style_level_font_size(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the font size one level of a slide-master text style is set at (:func:`_master_level_chains`)."""
    expected = rule.params.get("expected_size_points")
    if not isinstance(expected, (int, float)) or isinstance(expected, bool):
        return False

    def holds(chain: list[ET.Element]) -> bool:
        raw = dml_text_font_size_value(
            next(
                (value for holder in _run_defaults(chain) if (value := unqualified_attr(holder, "sz", None))),
                None,
            )
        )
        return raw is not None and compare_number(
            raw / 100.0, float(expected), Compare.EQUALS, POINT_TOLERANCE
        )

    return _holds_on_every_chain(doc, rule, context, holds)


def check_ppt_master_text_style_level_alignment(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the paragraph alignment of one slide-master text-style level (:func:`_master_level_chains`)."""
    expected = ppt_alignment_value(str(rule.params.get("expected_alignment") or ""))
    if not expected:
        return False

    def holds(chain: list[ET.Element]) -> bool:
        actual = next((value for level in chain if (value := unqualified_attr(level, "algn", ""))), "")
        return bool(actual) and ppt_alignment_value(actual) == expected

    return _holds_on_every_chain(doc, rule, context, holds)


BULLET_KINDS = ("any", "character", "picture", "numbered")
"""The bullets a master text style declares, by the word a task names."""

BULLET_CHOICES = ("buNone", "buAutoNum", "buChar", "buBlip")
"""The ways a paragraph level states its bullet, ``a:buNone`` stating none."""


def check_ppt_master_text_style_level_bullet(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the bullet one slide-master text-style level is drawn with.

    The bullet is the one the nearest level of its chain stating one states
    (:func:`_master_level_chains`), ``a:buNone`` being none; a level nothing
    gives a bullet has none.
    """
    expected_present = rule.params.get("expected_present", True)
    expected_kind = stated_choice(
        rule.params.get("bullet_kind"), BULLET_KINDS, "any"
    )
    if not isinstance(expected_present, bool) or not expected_kind:
        return False
    bullets = {
        "character": "buChar",
        "picture": "buBlip",
        "numbered": "buAutoNum",
    }

    def holds(chain: list[ET.Element]) -> bool:
        stated = next(
            (
                local_name(child.tag)
                for level in chain
                for child in child_elements(level)
                if local_name(child.tag) in BULLET_CHOICES
            ),
            "buNone",
        )
        present = stated != "buNone"
        if present is not expected_present:
            return False
        return not expected_present or expected_kind == "any" or bullets.get(expected_kind) == stated

    return _holds_on_every_chain(doc, rule, context, holds)


PPT_TEXT_FILL_CHOICES = frozenset(("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"))


def check_ppt_master_text_style_level_format(
    doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None
) -> bool:
    """Check the colour and the weight of one level of a slide master's title or body text.

    What the level renders with is the nearest run default of its chain
    stating it (:func:`_master_level_chains`); a theme colour is resolved
    through the master's own colour map and theme. A level no holder states
    bold is not bold. A level no holder gives a colour takes the
    application's text colour, which this does not assume, so it matches no
    colour.
    """
    color = str(rule.params.get("expected_color") or "")
    bold = rule.boolean("expected_bold", default=None)
    if ("expected_bold" in rule.params and bold is None) or (not color and bold is None):
        return False
    if str(rule.params.get("text_style_area") or "") not in PPT_MASTER_PLACEHOLDER_AREAS:
        return False
    return _holds_on_every_chain(
        doc, rule, context, lambda chain: _level_format_holds(doc, rule, _run_defaults(chain), color, bold)
    )


def _level_format_holds(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holders: list[ET.Element],
    color: str,
    bold: bool | None,
) -> bool:
    """Whether the run defaults of one chain set a level's text in a colour and weight."""
    if bold is not None:
        stated = next(
            (value for holder in holders if (value := unqualified_attr(holder, "b", None)) is not None),
            "0",
        )
        if (stated.strip().lower() in ("1", "true")) is not bold:
            return False
    if color:
        fill = next(
            (
                child
                for holder in holders
                for child in child_elements(holder)
                if local_name(child.tag) in PPT_TEXT_FILL_CHOICES
            ),
            None,
        )
        master_path = _master_path(doc, rule.params.get("master_index"))
        if fill is None or local_name(fill.tag) != "solidFill" or not any(
            ppt_colors_answer(ppt_paint_color_values(doc, master_path, value), color, doc, master_path)
            for value in ppt_fill_colors(fill)
        ):
            return False
    return True


PPT_SLIDE_BACKGROUND_KINDS = ("solid", "gradient", "pattern", "picture")


# ---------------------------------------------------------------------------
# Slide background fill and graphics
# ---------------------------------------------------------------------------


def _shown_background_part(doc: OpenXmlPackage, slide: int) -> str:
    """The part whose background a slide shows: the slide's own when it states one, else
    its layout's, else its master's; "" when none of them states one."""
    slide_path = doc.ppt_slide_path(slide) or ""
    layout_path = ppt_layout_path(doc, slide)
    master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
    for path in (slide_path, layout_path, master_path):
        background = first_child(first_child(doc.xml(path) if path else None, "cSld"), "bg")
        if any(first_child(background, name) is not None for name in ("bgPr", "bgRef")):
            return path
    return ""


def check_ppt_slide_background_fill(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check the kind of fill a slide's background is, and the colours it paints with.

    The background is the one the slide shows: its own when it states one,
    else its layout's, else its master's (:func:`_shown_background_part`), as
    PowerPoint draws it and as ``ppt_slide_background_color`` resolves it.
    That part's ``p:bgPr`` fill, or the theme background style its
    ``p:bgRef`` names, coloured by the reference (:func:`_background_fill`),
    is read. ``expected_colors`` are colours the fill has to paint with, each
    the colour of a solid fill, a stop of a gradient or a colour of a
    pattern, compared as they render through the slide master's theme.
    Without ``slide`` every slide has to have such a background.
    """
    kind = stated_choice(rule.params.get("fill_kind"), PPT_SLIDE_BACKGROUND_KINDS)
    colors = rule.params.get("expected_colors")
    if colors is not None and (
        not isinstance(colors, list) or not colors or not all(norm_key(value) for value in colors)
    ):
        return False
    slides = ppt_slide_indices(doc, rule.params.get("slide"))
    if not kind or not slides or (colors and kind == "picture"):
        return False

    def matches(slide: int) -> bool:
        part_path = _shown_background_part(doc, slide)
        fill, placeholder = _background_fill(doc, part_path)
        if fill is None or BACKGROUND_FILL_KINDS.get(local_name(fill.tag)) != kind:
            return False
        master_path = _part_master_path(doc, part_path)
        color_map = ppt_slide_color_map(doc, slide)
        painted = [
            ppt_paint_color_values(doc, master_path, color, placeholder, color_map=color_map)
            for color in ppt_fill_colors(fill)
        ]
        return all(
            any(
                ppt_colors_answer(values, wanted, doc, master_path, color_map=color_map)
                for values in painted
            )
            for wanted in colors or []
        )

    return all(matches(slide) for slide in slides)


def check_ppt_slide_background_graphics_hidden(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether a slide hides its background graphics, or shows them.

    "Hide background graphics" is ``p:sld@showMasterSp="0"``: the slide
    then draws none of the objects its layout and master place, though it
    keeps their background fill and its own placeholders.

    Asking for the graphics to be shown also needs the seed, since deleting
    the slide moves one that shows them into its place, and putting such a
    slide in front of it does the same (:func:`ppt_seed_guarded_slides`):
    the submission's slide at that position and the seed's slide there
    wherever it now sits, a copy of it included, are read, and every one of
    them has to show them. Over the whole deck every slide of the seed has
    to still be in it, unless the slide deleted showed them.
    """
    expected = rule.boolean("expected_hidden", default=True)
    slide = rule.params.get("slide")
    slides = ppt_slide_indices(doc, slide)
    if expected is None or not slides:
        return False
    if not expected:
        slides = ppt_seed_guarded_slides(
            doc,
            context,
            slide,
            lambda package: ppt_slide_indices(package, slide),
            dropped_ok=lambda seed, index: ppt_part_shows_master_shapes(seed, seed.ppt_slide_path(index) or ""),
        )
        if not slides:
            return False
    return all(
        (not ppt_part_shows_master_shapes(doc, doc.ppt_slide_path(slide) or "")) is expected
        for slide in slides
    )


def slide_has_background_graphics(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Whether every addressed slide's layout or master draws objects that are not
    placeholders, which the slide shows unless it hides them: the graphics the rule hides."""
    slides = ppt_slide_indices(doc, rule.params.get("slide"))

    def has_graphics(slide: int) -> bool:
        layout_path = ppt_layout_path(doc, slide)
        master_path = ppt_related_part_path(doc, layout_path, "slideMaster")
        return bool(ppt_background_graphics(doc, layout_path)) or (
            ppt_part_shows_master_shapes(doc, layout_path) and bool(ppt_background_graphics(doc, master_path))
        )

    return bool(slides) and all(has_graphics(slide) for slide in slides)


HEADER_FOOTER_FIELDS = {
    "date_time": "dt",
    "slide_number": "sldNum",
    "footer": "ftr",
}
"""The slide checkboxes of the header-and-footer dialog, as the placeholder
each one gives a slide."""

HEADER_FOOTER_FIELD_TYPES = {"dt": "datetime", "sldNum": "slidenum"}
"""The start of the ``a:fld@type`` that prints each field a placeholder can show."""


# ---------------------------------------------------------------------------
# Headers and footers
# ---------------------------------------------------------------------------


def _placeholder_shows_field(shape: ET.Element, kind: str) -> bool:
    """Whether a slide's date, footer or slide-number placeholder prints anything.

    A placeholder with no ``p:txBody`` of its own shows its layout's text, the
    field itself. One stating a text body shows only what it holds: the
    field (an ``a:fld`` of the date or slide-number type) or some text. A body
    of empty paragraphs prints nothing, though the placeholder is there.
    """
    body = first_child(shape, "txBody")
    if body is None:
        return True
    prefix = HEADER_FOOTER_FIELD_TYPES.get(kind)
    if prefix and any(
        unqualified_attr(field, "type", "").lower().startswith(prefix) for field in descendants(body, "fld")
    ):
        return True
    return bool(text_of_xml(body).strip())


def check_ppt_header_footer_option(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one checkbox of the header-and-footer dialog.

    The dialog shows a field on a slide by giving the slide that placeholder,
    and PowerPoint and LibreOffice print the field on the slides carrying it
    and on no other, whatever the layout and master hold. ``p:hf`` on a
    master or layout only remembers the dialog's last choice for slides added
    later: it changes nothing on screen, and LibreOffice drops it on every
    save, so it is not read.

    The parts asked about are the masters or the layouts the slides use. A
    part shows the field when every slide applying it carries the
    placeholder, hides it when none does, and every part has to agree: a
    field the slides of one layout lack is still shown on the slides of the
    others, so neither answer holds for the deck.
    """
    kind = HEADER_FOOTER_FIELDS.get(str(rule.params.get("field") or ""))
    expected = rule.boolean("expected_shown", default=True)
    part = str(rule.params.get("part") or "master")
    if kind is None or expected is None or part not in ("master", "layout"):
        return False
    slides = [
        slide
        for slide in range(1, doc.ppt_slide_count() + 1)
        if (ppt_slide_master_path(doc, slide) if part == "master" else ppt_layout_path(doc, slide))
    ]
    if not slides:
        return False
    return all(
        any(
            ppt_placeholder(shape)[0] == kind and _placeholder_shows_field(shape, kind)
            for shape in ppt_text_shapes(ppt_shape_tree(doc, slide))
        )
        == expected
        for slide in slides
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("ppt_smartart_exists", check_ppt_smartart_exists, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_smartart_layout_name", check_ppt_smartart_layout_name),
    RuleSpec("ppt_smartart_node_type", check_ppt_smartart_node_type),
    RuleSpec("ppt_smartart_point_connection", check_ppt_smartart_point_connection),
    RuleSpec("ppt_smartart_point_count", check_ppt_smartart_point_count),
    RuleSpec("ppt_slide_layout_count", check_ppt_slide_layout_count),
    RuleSpec("ppt_master_count", check_ppt_master_count),
    RuleSpec("ppt_header_footer_option", check_ppt_header_footer_option),
    RuleSpec("ppt_master_has_layout", check_ppt_master_has_layout, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_master_layout_count", check_ppt_slide_master_layout_count),
    RuleSpec(
        "ppt_slide_master_has_layout",
        check_ppt_slide_master_has_layout,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_background_present", check_ppt_slide_background_present, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_slide_background_solid_fill", check_ppt_slide_background_solid_fill),
    RuleSpec("ppt_slide_background_scheme_color", check_ppt_slide_background_scheme_color),
    RuleSpec("ppt_slide_background_color", check_ppt_slide_background_color),
    RuleSpec("ppt_master_background_fill", check_ppt_master_background_fill),
    RuleSpec(
        "ppt_slide_layout_background_fill",
        check_ppt_slide_layout_background_fill,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_uses_layout", check_ppt_slide_uses_layout, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_layout_shape_text", check_ppt_layout_shape_text, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "ppt_master_text_style_level_font",
        check_ppt_master_text_style_level_font,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_master_text_style_level_font_size",
        check_ppt_master_text_style_level_font_size,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_master_text_style_level_alignment",
        check_ppt_master_text_style_level_alignment,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_master_text_style_level_bullet",
        check_ppt_master_text_style_level_bullet,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_master_text_style_level_format",
        check_ppt_master_text_style_level_format,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_background_fill", check_ppt_slide_background_fill),
    RuleSpec(
        "ppt_slide_background_graphics_hidden",
        check_ppt_slide_background_graphics_hidden,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=slide_has_background_graphics,
    ),
]
