#!/usr/bin/env python3
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Callable, Sequence

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    numbers_close,
    DRAWINGML_NS,
    OpenXmlPackage,
    VML_NS,
    WORDPROCESSINGML_NS,
    compare_number,
    descendants,
    first_child,
    local_name,
    ns_attr,
    qname,
    text_of_xml,
    unqualified_attr,
    word_decimal_number_value,
    WORD_2010_NS,
)
from ..rules_common import (
    RuleAdapter,
    RuleContext,
    stated_choice,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    WORD_HIGHLIGHT_COLORS,
    RuleSpec,
    SeenObject,
    compare_color,
    compare_font,
    compare_text,
    norm_key,
    objects_outgrow_seed,
    phrase_places_outgrow_seed,
)
from .drawing_picture import (
    WORD_BODY_PART,
    WordDrawnShape,
    answers_to_name,
    captioned_picture,
    figure_outgrows_seed,
    name_readings,
    drawing_part_root,
    drawings_under,
    drawn_shapes,
    paint_colors,
    seen_object,
    vml_layer_shown,
    vml_shape_type,
)
from .paragraph import border_width_matches
from .table import cell_shadings, table_grid
from .word_dom import (
    WORD_TABLE_STYLE_READERS,
    word_agreed_color,
    word_automatic_text_color,
    word_element_shown_color,
    word_paragraph_cell_positions,
    word_run_shown_color,
    word_run_stated_color,
    word_shading_over,
    word_shading_matches,
    word_shading_shown_colors,
    word_alignment_key,
    style_lookup_keys,
    word_border_drawn,
    word_border_style_key,
    word_doc_default_run_size,
    word_document_theme,
    word_drawing_shape_matches,
    word_element_text_run_groups,
    word_guarded_places,
    word_page_color,
    word_textbox_text_outgrows_seed,
    word_effective_elements,
    word_element_display_text,
    word_font_slot,
    WORD_DEFAULT_FONTS,
    WORD_DEFAULT_RUN_POINTS,
    word_font_value,
    word_numbering_level_by_num_id,
    word_numbering_level_text_matches,
    word_outline_level_value,
    word_paragraph_border,
    word_paragraph_by_text,
    word_paragraph_numbering_level,
    word_paragraph_property_sources,
    word_paragraph_runs,
    word_paragraph_style,
    word_paragraph_text,
    word_resolved_element,
    word_drawing_name_values,
    word_expected_color,
    word_run_display_text,
    word_run_font,
    word_run_property_sources,
    word_run_size,
    word_run_size_from_rpr,
    word_run_text_effect_matches,
    word_run_toggle,
    word_run_hidden_test,
    word_run_font_slots,
    word_text_font_slots,
    word_font_rule_slot,
    word_run_asked_font_slots,
    word_run_uses_font_slot,
    word_section_drawings,
    word_body_flow_paragraphs,
    word_shown_alignment,
    word_style_keep_next,
    word_style_by_id,
    word_style_matching,
    word_style_property_sources,
    word_style_run_property_sources,
    word_style_run_size,
    word_style_toggle,
    word_style_paragraphs_to_check,
    word_style_paragraphs_present,
    word_schema_values,
    word_textboxes_found_again,
    word_theme_color_rgb,
)


# ---------------------------------------------------------------------------
# Shared text and style selection
# ---------------------------------------------------------------------------


def text_run_group(
    doc: OpenXmlPackage,
    text: object,
    occurrence: int = 1,
) -> list[tuple[ET.Element, ET.Element]]:
    """Return one visible occurrence of text and every run that carries it.

    Occurrences are counted in document order, a text box's in the
    paragraph anchoring it. Where the submission shows the text in more
    places than its seed did -- a copy added before the original, in 1 pt
    white type or in a text box -- which occurrence the task means is not
    settled, and nothing is selected. The places are the body's stretches
    of text with what each run draws (:func:`~.word_dom.word_guarded_places`),
    compared with the seed's by :func:`~..rules_common.phrase_places_outgrow_seed`,
    so an original made to stop saying the text -- a letter swapped for a
    look-alike, a 1 pt or white letter slipped into it -- still counts
    beside its copy.
    """
    if occurrence < 1:
        return []
    if phrase_places_outgrow_seed(doc, text, word_guarded_places):
        return []
    groups = word_element_text_run_groups(doc.word_document(), text, doc)
    return groups[occurrence - 1] if len(groups) >= occurrence else []


def visible_paragraph_runs(doc: OpenXmlPackage, paragraph: ET.Element | None) -> list[ET.Element]:
    """Return the runs showing text that belong directly to a paragraph.

    A run hidden with ``w:vanish``, directly or through its styles
    (:func:`word_run_hidden_test`), shows nothing and is not among them.
    """
    hidden = word_run_hidden_test(doc)
    return [
        run
        for run in word_paragraph_runs(paragraph)
        if norm_key(word_run_display_text(run)) and not hidden(run, paragraph)
    ]


def style_keys(doc: OpenXmlPackage, style: ET.Element | None) -> set[str]:
    """Return the normalized identifiers by which a style can be named."""
    if style is None:
        return set()
    keys = style_lookup_keys(ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""))
    keys.update(
        style_lookup_keys(ns_attr(first_child(style, "name"), WORDPROCESSINGML_NS, "val", ""))
    )
    keys.update(style_alias_keys(ns_attr(first_child(style, "aliases"), WORDPROCESSINGML_NS, "val", "")))
    name = doc.word_style_name_for_id(ns_attr(style, WORDPROCESSINGML_NS, "styleId", ""))
    keys.update(style_lookup_keys(name))
    return keys


def style_alias_keys(value: object) -> set[str]:
    """Return the lookup keys of comma- or semicolon-separated style aliases."""
    return {
        key
        for alias in re.split(r"[,，;；]+", str(value))
        for key in style_lookup_keys(alias)
    }


def style_matches(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    expected: object,
) -> bool:
    """Return whether a style has the expected id, name, or alias."""
    return bool(style_keys(doc, style) & style_lookup_keys(str(expected)))


def style_reference_matches(
    doc: OpenXmlPackage,
    value: object,
    expected: object,
) -> bool:
    """Compare a style reference through its id and resolved style names."""
    if norm_key(expected) == "none":
        return not value
    actual = style_lookup_keys(str(value))
    actual.update(style_keys(doc, word_style_by_id(doc, "", str(value))))
    return bool(actual & style_lookup_keys(str(expected)))


def document_default_run_properties(doc: OpenXmlPackage) -> ET.Element | None:
    """Return document-default run properties."""
    styles = doc.xml("word/styles.xml")
    defaults = first_child(styles, "docDefaults")
    return first_child(first_child(defaults, "rPrDefault"), "rPr")


def style_run_sources(
    doc: OpenXmlPackage,
    style: ET.Element | None,
) -> list[ET.Element]:
    """Return effective style run-property sources including docDefaults."""
    sources = word_style_run_property_sources(doc, style)
    defaults = document_default_run_properties(doc)
    if defaults is not None:
        sources.append(defaults)
    return sources


def style_paragraph_property(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    name: str,
) -> ET.Element | None:
    """Return the nearest effective paragraph-style property named ``name``."""
    return next(
        (
            element
            for properties in word_style_property_sources(doc, style)
            if (element := first_child(properties, name)) is not None
        ),
        None,
    )


def style_numbering_level(
    doc: OpenXmlPackage,
    style: ET.Element | None,
) -> ET.Element | None:
    """Return the numbering level a style numbers its paragraphs with.

    ``w:numId`` and ``w:ilvl`` resolve separately through the style chain,
    each from the nearest style stating it, as a paragraph's do
    (:func:`word_paragraph_numbering_level`): a style that states only its
    level keeps the list the style it is based on numbers in. ``w:numId`` 0
    removes the numbering, and a level nothing states is the one bound to
    the style (:func:`word_numbering_level_by_num_id`).
    """
    num_id: str | None = None
    ilvl: str | None = None
    for properties in word_style_property_sources(doc, style):
        number_properties = first_child(properties, "numPr", ns=WORDPROCESSINGML_NS)
        num_id_element = first_child(number_properties, "numId", ns=WORDPROCESSINGML_NS)
        ilvl_element = first_child(number_properties, "ilvl", ns=WORDPROCESSINGML_NS)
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


# ---------------------------------------------------------------------------
# Visible text and paragraph formatting
# ---------------------------------------------------------------------------


def check_word_text_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run carrying one text occurrence has the requested effective font.

    The slot is ``font_kind``, else the one :func:`word_font_rule_slot` picks
    for the text, and each run is asked in the slots
    :func:`word_run_asked_font_slots` names for it: an East Asian font set
    on Latin text shows nothing. An occurrence with no run asked fails.
    """
    selected = text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1))
    kind = word_font_rule_slot(doc, selected, rule.params.get("font_kind"), rule.params["text"])
    group = [
        (run, paragraph, slots)
        for run, paragraph in selected
        if (slots := word_run_asked_font_slots(doc, run, kind, paragraph, rule.params["text"]))
    ]
    if not group:
        return False
    comparison = Compare(rule.params.get("font_comparison", Compare.EQUALS))
    return all(
        compare_font(
            word_run_font(doc, run, slot, paragraph),
            rule.params["expected_font"],
            comparison,
        )
        for run, paragraph, slots in group
        for slot in slots
    )


def check_word_text_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run carrying one text occurrence has the requested effective size."""
    group = text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1))
    if not group:
        return False
    comparison = Compare(rule.params.get("size_comparison", Compare.EQUALS))
    return all(
        (size := word_run_size(doc, run, paragraph)) >= 0
        and compare_number(
            size,
            rule.params["expected_size"],
            comparison,
            POINT_TOLERANCE,
        )
        for run, paragraph in group
    )


def automatic_text_color(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
    reader: str = "word",
) -> str | None:
    """The colour one run's automatic text shows as ``reader`` paints it, or None when that cannot be told.

    Automatic text is black on a light background and white on a dark one
    (:func:`word_automatic_text_color`). The background is painted up from
    the page (:func:`~.word_dom.word_page_color`): the cells the paragraph sits in from the
    outermost in, the paragraph's shading, then the run's, each over the one
    before (:func:`word_shading_over`), and in Word a highlight over all of
    them. LibreOffice draws automatic text by the shading under a highlight,
    so highlighted text can show differently in the two. A background of
    two colours, as a stripe pattern shows, decides the colour only where
    both decide it alike, and a cell whose background cannot be told
    (:func:`~.table.cell_shadings`) leaves the text's colour untold too.
    """
    backdrop = [word_page_color(doc, reader)]
    for position in word_paragraph_cell_positions(doc, paragraph):
        grid = table_grid(position.table)
        if position.row >= len(grid) or position.column >= len(grid[position.row]):
            return None
        shadings = cell_shadings(doc, position.table, grid, grid[position.row][position.column])
        if shadings is None:
            return None
        shading = dict(shadings).get(reader)
        backdrop = [color for below in backdrop for color in word_shading_over(doc, shading, below, reader)]
    sources = word_run_property_sources(doc, run, paragraph)
    for shading in (
        word_resolved_element(word_paragraph_property_sources(doc, paragraph), "shd"),
        nearest_run_property(sources, "shd"),
    ):
        backdrop = [color for below in backdrop for color in word_shading_over(doc, shading, below, reader)]
    highlight = nearest_run_property(sources, "highlight")
    if reader == "word" and highlight is not None:
        painted = WORD_HIGHLIGHT_COLORS.get(ns_attr(highlight, WORDPROCESSINGML_NS, "val", "").strip(), "")
        backdrop = [painted] if painted else backdrop
    shown = {word_automatic_text_color(color) for color in backdrop}
    return shown.pop() if len(shown) == 1 else None


def run_text_color(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element) -> str | None:
    """The colour one run's text shows in Word and in LibreOffice, or None where it cannot be told.

    Each application's reading of the run's colour (:func:`word_run_stated_color`)
    is taken -- Word paints a theme colour stated beside ``w:val`` and
    LibreOffice the ``w:val`` -- and an automatic one is resolved against
    the background the text is shown on (:func:`automatic_text_color`). The
    text shows one colour only where the two agree.
    """
    shown: list[str] = []
    for reader in WORD_TABLE_STYLE_READERS:
        color = word_run_stated_color(doc, run, paragraph, reader)
        if norm_key(color) in {"", "auto"}:
            color = automatic_text_color(doc, run, paragraph, reader)
            if color is None:
                return None
        shown.append(color)
    return word_agreed_color(shown)


def text_group_color_matches(
    doc: OpenXmlPackage,
    group: Sequence[tuple[ET.Element, ET.Element]],
    expected: str,
    comparison: Compare,
) -> bool:
    """Return whether every run in a selected text group shows the requested color (:func:`run_text_color`).

    A colour that cannot be told fails both comparisons. A theme colour is
    derived through its tint or shade, which Word and LibreOffice round
    their own ways, hence the channel tolerance.
    """
    return bool(group) and all(
        (shown := run_text_color(doc, run, paragraph)) is not None
        and compare_color(
            shown,
            word_expected_color(doc, expected),
            comparison,
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )
        for run, paragraph in group
    )


def check_word_text_color(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check effective text color at one visible-text occurrence."""
    comparison = Compare(rule.params.get("color_comparison", Compare.EQUALS))
    return text_group_color_matches(
        doc,
        text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1)),
        rule.params["expected_color"],
        comparison,
    )


RUN_FORMAT_TOGGLES = {
    "bold": "b",
    "italic": "i",
    "strikethrough": "strike",
    "double_strikethrough": "dstrike",
    "all_caps": "caps",
    "small_caps": "smallCaps",
}
"""The formats stored as an OOXML toggle, and the element each is written as.

Underline is not among them: it names a line rather than switching one on, so
it resolves to the nearest source stating it instead of inverting the way a
toggle set in a style does.
"""


def underline_state(element: ET.Element | None) -> bool | None:
    """Whether one ``w:u`` underlines text, or None when it states no ``ST_Underline`` value.

    ``none`` is no underline and every other value of the enumeration, as
    the schema spells it (:func:`word_schema_values`), one; a ``w:u`` with
    no ``w:val`` or one outside the enumeration (``true``) is no line
    LibreOffice draws, and it saves such text without one, so its state
    cannot be told. No element is no underline.
    """
    if element is None:
        return False
    value = ns_attr(element, WORDPROCESSINGML_NS, "val")
    if value not in word_schema_values("ST_Underline"):
        return None
    return value != "none"


def effective_run_flag(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
    property_name: str,
) -> bool | None:
    """Return one effective text-format flag, None when it cannot be told (:func:`underline_state`)."""
    element_name = RUN_FORMAT_TOGGLES.get(property_name)
    if element_name is not None:
        return word_run_toggle(doc, run, element_name, paragraph)
    if property_name != "underline":
        return False
    for properties in word_run_property_sources(doc, run, paragraph):
        element = first_child(properties, "u")
        if element is not None:
            return underline_state(element)
    return False


def check_word_text_format(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run carrying one text occurrence has the requested format state.

    A format the rule does not know how to read fails both the assertion and
    its negation: no run carrying it would be found either way, and reporting
    "not struck through" for a format nobody read is worse than failing.
    """
    wanted = rule.params["format"]
    if wanted not in RUN_FORMAT_TOGGLES and wanted != "underline":
        return False
    group = text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1))
    expected = rule.params.get("expected_state", True)
    return bool(group) and all(
        effective_run_flag(doc, run, paragraph, wanted) == expected
        for run, paragraph in group
    )


TEXT_EFFECTS = ("any", "glow", "shadow", "reflection", "outline", "fill", "three_d")
"""The DrawingML text effects a task names."""


def check_word_text_effect(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run carrying one text occurrence has the requested effect state."""
    if not stated_choice(rule.params.get("effect"), TEXT_EFFECTS):
        return False
    group = text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1))
    expected = rule.params.get("expected_present", True)
    return bool(group) and all(
        word_run_text_effect_matches(
            doc,
            run,
            paragraph,
            rule.params["effect"],
        )
        == expected
        for run, paragraph in group
    )


def nearest_run_property(
    sources: Sequence[ET.Element],
    name: str,
) -> ET.Element | None:
    """The run property ``name`` from the most specific source stating it."""
    return next(
        (
            item
            for properties in sources
            if (item := first_child(properties, name, ns=WORDPROCESSINGML_NS)) is not None
        ),
        None,
    )


def run_background_colors(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
) -> list[str] | None:
    """The colours showing behind one run's text, or None when that is undecidable.

    The backgrounds stack: a highlight covers the run's shading, which
    covers the paragraph's, so the topmost layer that paints anything is
    what shows (a pattern shading shows its two colours). ``w:highlight``
    takes only the ``ST_HighlightColor`` names, ``none`` among them for no
    highlight; any other value, such as a hex, is not a highlight Office
    paints, and the run then answers neither a colour nor its negation. Nor
    does a shading Word and LibreOffice paint in different colours
    (:func:`word_shading_shown_colors`).
    """
    sources = word_run_property_sources(doc, run, paragraph)
    highlight = nearest_run_property(sources, "highlight")
    if highlight is not None:
        value = ns_attr(highlight, WORDPROCESSINGML_NS, "val", "").strip()
        if value not in WORD_HIGHLIGHT_COLORS:
            return None
        if WORD_HIGHLIGHT_COLORS[value]:
            return [WORD_HIGHLIGHT_COLORS[value]]
    painted = word_shading_shown_colors(doc, nearest_run_property(sources, "shd"))
    if painted != []:
        return painted
    return word_shading_shown_colors(
        doc,
        word_resolved_element(word_paragraph_property_sources(doc, paragraph), "shd"),
    )


def highlight_color_value(value: object) -> str:
    """An expected colour, with a highlight name such as ``darkYellow`` read as its RGB."""
    text = str(value or "").strip()
    named = {name.casefold(): rgb for name, rgb in WORD_HIGHLIGHT_COLORS.items() if rgb}
    return named.get(text.casefold(), text)


def check_word_text_background_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every run carrying the selected text shows the requested background.

    The background is the highlight, the character shading or the paragraph
    shading, whichever is on top (see :func:`run_background_colors`).
    ``not_equals`` asks that none of the colours shown is the expected one.
    """
    group = text_run_group(doc, rule.params["text"], rule.params.get("occurrence", 1))
    comparison = Compare(rule.params.get("color_comparison", Compare.EQUALS))
    expected = word_expected_color(doc, highlight_color_value(rule.params["expected_color"]))
    if not group or not expected or comparison not in (Compare.EQUALS, Compare.NOT_EQUALS):
        return False
    for run, paragraph in group:
        colors = run_background_colors(doc, run, paragraph)
        if colors is None:
            return False
        verdicts = [
            compare_color(value, expected, comparison, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
            for value in colors
        ]
        if not (all(verdicts) if comparison == Compare.NOT_EQUALS else any(verdicts)):
            return False
    return True


def selected_paragraph(
    doc: OpenXmlPackage,
    params: dict[str, object],
) -> ET.Element | None:
    """Select one body paragraph by visible text and occurrence."""
    return word_paragraph_by_text(
        doc,
        params["text"],
        int(params.get("occurrence", 1)),
    )


def check_word_paragraph_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check paragraph style at one visible-text occurrence."""
    paragraph = selected_paragraph(doc, rule.params)
    return paragraph is not None and style_matches(
        doc,
        word_paragraph_style(doc, paragraph),
        rule.params["expected_style"],
    )


def check_word_paragraph_style_relation(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the base or next style of the style applied to a paragraph
    (:func:`style_relation_matches`)."""
    paragraph = selected_paragraph(doc, rule.params)
    if paragraph is None:
        return False
    return style_relation_matches(
        doc,
        word_paragraph_style(doc, paragraph),
        rule.params["relation"],
        rule.params["expected_style"],
    )


def check_word_paragraph_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every visible run in one paragraph has the requested effective font.

    The slot is ``font_kind``, else the one :func:`word_font_rule_slot` picks
    for the paragraph's text; a paragraph with no run asked fails.
    """
    paragraph = selected_paragraph(doc, rule.params)
    shown = visible_paragraph_runs(doc, paragraph)
    kind = word_font_rule_slot(doc, ((run, paragraph) for run in shown), rule.params.get("font_kind"))
    runs = [
        (run, slots)
        for run in shown
        if (slots := word_run_asked_font_slots(doc, run, kind, paragraph))
    ]
    return bool(runs) and all(
        compare_font(
            word_run_font(doc, run, slot, paragraph),
            rule.params["expected_font"],
        )
        for run, slots in runs
        for slot in slots
    )


def check_word_paragraph_font_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every visible run in one paragraph has the requested effective size."""
    paragraph = selected_paragraph(doc, rule.params)
    runs = visible_paragraph_runs(doc, paragraph)
    comparison = Compare(rule.params.get("size_comparison", Compare.EQUALS))
    return bool(runs) and all(
        (size := word_run_size(doc, run, paragraph)) >= 0
        and compare_number(
            size,
            rule.params["expected_size"],
            comparison,
            POINT_TOLERANCE,
        )
        for run in runs
    )


def check_word_style_paragraphs_font(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Every body paragraph of one style shows the stated font and size (批量设置字体字号).

    The paragraphs are the ones :func:`word_style_paragraphs_to_check` finds:
    those of the body's own flow that have text and are shown in the style
    ``style_name`` (the default paragraph style when it is omitted) in the
    seed, found again by their text, and any the submission gives the style.
    Every visible run of each is read through its own property sources, so
    the task is met whether the style was changed or each paragraph was
    formatted directly, and a run left in another font fails it.
    ``east_asia_font`` is the East Asian font slot, theme fonts resolved and
    names compared through their aliases (宋体 is SimSun), asked only of the
    runs that show East Asian characters, of which there must be one;
    ``font_size`` is in points. At least one of the two has to be stated.
    """
    params = rule.params
    if "east_asia_font" not in params and "font_size" not in params:
        return False
    seed = context.seed_document() if context is not None else None
    paragraphs = word_style_paragraphs_to_check(doc, params.get("style_name"), seed)
    if not paragraphs:
        return False
    east_asian_runs = 0
    for paragraph in paragraphs:
        runs = visible_paragraph_runs(doc, paragraph)
        if not runs:
            return False
        for run in runs:
            if "east_asia_font" in params and word_run_uses_font_slot(doc, run, "eastAsia", paragraph):
                east_asian_runs += 1
                if not compare_font(word_run_font(doc, run, "eastAsia", paragraph), params["east_asia_font"]):
                    return False
            if "font_size" in params and not (
                (size := word_run_size(doc, run, paragraph)) >= 0
                and numbers_close(size, params["font_size"], POINT_TOLERANCE)
            ):
                return False
    return "east_asia_font" not in params or east_asian_runs > 0


def check_word_paragraph_bold(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every visible run in one paragraph has the requested effective bold state."""
    paragraph = selected_paragraph(doc, rule.params)
    runs = visible_paragraph_runs(doc, paragraph)
    expected = rule.params.get("expected_bold", True)
    return bool(runs) and all(
        word_run_toggle(doc, run, "b", paragraph) == expected for run in runs
    )


def check_word_paragraph_numbering_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check numbering-level text used by one paragraph.

    ``expected_level_text`` is the level's ``w:lvlText`` when it carries a
    ``%N`` placeholder and the label shown otherwise; see
    :func:`word_numbering_level_text_matches`.
    """
    paragraph = selected_paragraph(doc, rule.params)
    return word_numbering_level_text_matches(
        word_paragraph_numbering_level(doc, paragraph),
        rule.params["expected_level_text"],
    )


# ---------------------------------------------------------------------------
# Named style definitions
# ---------------------------------------------------------------------------


STYLE_TYPES = ("paragraph", "character", "table", "numbering")
"""The kinds of style a task names, as ``w:style@w:type`` spells them.

An empty string selects any kind, which is how a task that names a style
without saying what kind it is reaches it.
"""


def check_word_style_presence(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check whether a named style exists."""
    if rule.params.get("style_type", "") and not stated_choice(
        rule.params.get("style_type"), STYLE_TYPES
    ):
        return False
    present = (
        word_style_matching(
            doc,
            rule.params.get("style_type", ""),
            rule.params["style_name"],
            context.seed_document() if context is not None else None,
        )
        is not None
    )
    return present == rule.params.get("expected_present", True)


def check_word_style_next_style(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Which style a new paragraph after this one is given.

    A heading normally hands the next paragraph back to the body style; a
    style stating no successor keeps itself, which is what asking for the
    style's own name means. The successor is matched by id, name or the
    built-in names Word and LibreOffice show for it (Normal and 正文,
    Heading 1 and 标题 1), as :func:`style_reference_matches` reads a
    style reference.
    """
    style = word_style_matching(
        doc,
        stated_choice(rule.params.get("style_type", "paragraph"), STYLE_TYPES, "paragraph"),
        str(rule.params.get("style_name") or ""),
        context.seed_document() if context is not None else None,
    )
    expected = str(rule.params.get("expected_next_style") or "")
    if style is None or not expected:
        return False
    return style_reference_matches(doc, style_successor_id(style), expected)


def style_successor_id(style: ET.Element | None) -> str:
    """The id of the style a new paragraph after one in ``style`` is given.

    It is the style's ``w:next``; a style stating none hands the next
    paragraph its own style (ECMA-376 §17.7.4.10), so its successor is
    itself.
    """
    successor = ns_attr(first_child(style, "next"), WORDPROCESSINGML_NS, "val", "")
    return successor or ns_attr(style, WORDPROCESSINGML_NS, "styleId", "")


def style_relation_matches(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    relation: str,
    expected: object,
) -> bool:
    """Whether a style's base style or next style is the expected one.

    ``based_on`` reads the style's ``w:basedOn``, and ``none`` asks that it
    states none. ``next`` reads :func:`style_successor_id`, which is never
    empty for a style, so ``none`` never answers it.
    """
    name = {"based_on": "basedOn", "next": "next"}[relation]
    if name == "basedOn":
        value = ns_attr(first_child(style, name), WORDPROCESSINGML_NS, "val", "")
        return style_reference_matches(doc, value, expected)
    value = style_successor_id(style)
    return bool(value) and norm_key(expected) != "none" and style_reference_matches(doc, value, expected)


def check_word_style_relation(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check a named style's base-style or next-style reference
    (:func:`style_relation_matches`)."""
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    return style_relation_matches(doc, style, rule.params["relation"], rule.params["expected_style"])


def check_word_style_text(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check text presence among body paragraphs that use a named style.

    A paragraph's text is what it shows (:func:`word_paragraph_text`):
    tracked deletions, field instructions, hidden runs and the text of a
    text box anchored in it are not its text.
    """
    selected_style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if selected_style is None:
        return False
    found = any(
        norm_key(rule.params["text"])
        in norm_key(word_paragraph_text(paragraph, doc))
        for paragraph in word_body_flow_paragraphs(doc)
        if word_paragraph_style(doc, paragraph) is selected_style
    )
    return found == rule.params.get("expected_present", True)


def check_word_style_font(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check the effective font family of a named style, theme fonts resolved.

    A slot neither the style chain nor the document defaults name shows
    the application's default font (:data:`~.word_dom.WORD_DEFAULT_FONTS`),
    as text formatted with the style does.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    kind = word_font_slot(rule.params.get("font_kind", "east_asia"))
    actual = next(
        (
            font
            for properties in style_run_sources(doc, style)
            if (font := word_font_value(first_child(properties, "rFonts"), kind, doc))
        ),
        WORD_DEFAULT_FONTS.get(kind, ""),
    )
    return bool(actual) and compare_font(
        actual,
        rule.params["expected_font"],
        Compare(rule.params.get("font_comparison", Compare.EQUALS)),
    )


def check_word_style_font_size(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check the effective font size of a named style.

    A size neither the style chain nor the document defaults state is the
    schema default (:data:`~.word_dom.WORD_DEFAULT_RUN_POINTS`), as text
    formatted with the style shows.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    actual = word_style_run_size(doc, style)
    if actual < 0:
        actual = word_doc_default_run_size(doc)
    if actual < 0:
        actual = WORD_DEFAULT_RUN_POINTS
    return compare_number(
        actual,
        rule.params["expected_size"],
        Compare(rule.params.get("size_comparison", Compare.EQUALS)),
        POINT_TOLERANCE,
    )


def check_word_style_font_color(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check the effective font color of a named style.

    Word paints a theme colour stated beside ``w:val`` and LibreOffice the
    ``w:val`` (see :func:`word_color_attribute_rgb`), so a colour whose
    ``w:val`` is not its theme colour's cache shows no one colour and fails
    both comparisons (:func:`word_element_shown_color`). ``auto``, and a
    style nothing in its chain colours, is read as black, the colour its
    text shows on a light background.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    color = next(
        (
            element
            for properties in style_run_sources(doc, style)
            if (element := first_child(properties, "color")) is not None
        ),
        None,
    )
    shown = word_element_shown_color(doc, color, "val")
    return shown is not None and compare_color(
        shown,
        word_expected_color(doc, rule.params["expected_color"]),
        Compare(rule.params.get("color_comparison", Compare.EQUALS)),
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
    )


def style_format_state(
    doc: OpenXmlPackage,
    style: ET.Element | None,
    format_name: str,
) -> bool | None:
    """Return one effective run-format state from a style chain, None when it cannot be told.

    Bold and italic are toggles, resolved as :func:`word_style_toggle` does:
    the nearest style of the chain stating one decides it, against the
    document default. Underline is read as :func:`underline_state` reads it,
    and superscript off the nearest ``w:vertAlign``, whose value has to be
    one ``ST_VerticalAlignRun`` spells (:func:`word_schema_values`).
    """
    sources = style_run_sources(doc, style)
    if format_name in {"bold", "italic"}:
        return word_style_toggle(doc, style, {"bold": "b", "italic": "i"}[format_name])
    if format_name == "underline":
        element = next(
            (
                item
                for properties in sources
                if (item := first_child(properties, "u")) is not None
            ),
            None,
        )
        return underline_state(element)
    alignment = next(
        (
            item
            for properties in sources
            if (item := first_child(properties, "vertAlign")) is not None
        ),
        None,
    )
    if alignment is None:
        return False
    value = ns_attr(alignment, WORDPROCESSINGML_NS, "val")
    if value not in word_schema_values("ST_VerticalAlignRun"):
        return None
    return value == "superscript"


def check_word_style_format(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check bold, italic, underline, or superscript on a named style."""
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    return style is not None and style_format_state(
        doc,
        style,
        rule.params["format"],
    ) == rule.params.get("expected_state", True)


def check_word_style_keep_next(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check effective keep-with-next on a named paragraph style."""
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    return word_style_keep_next(style, doc) == rule.params.get("expected_present", True)


def check_word_style_alignment(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check the alignment a named style shows its paragraphs in (:func:`word_shown_alignment`)."""
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return False
    return word_shown_alignment(word_style_property_sources(doc, style)) == word_alignment_key(
        rule.params["expected_alignment"]
    )


def check_word_style_outline_level(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """The effective outline level of a named paragraph style is ``expected_level``.

    The level is one-based whether given as a number or a label
    (:func:`word_outline_level_value`), as the outline-level lists show it.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    outline = style_paragraph_property(doc, style, "outlineLvl")
    expected = word_outline_level_value(rule.params["expected_level"])
    actual = word_decimal_number_value(ns_attr(outline, WORDPROCESSINGML_NS, "val", ""))
    return expected >= 0 and actual == expected


def check_word_style_numbering_text(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check numbering-level text inherited by a named style.

    ``expected_level_text`` is read as in
    :func:`word_numbering_level_text_matches`.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    return word_numbering_level_text_matches(
        style_numbering_level(doc, style),
        rule.params["expected_level_text"],
    )


def check_word_style_shading(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None = None) -> bool:
    """Check fill color and/or pattern on a named style's effective shading.

    The colour is one the shading paints (see :func:`word_shading_matches`).
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    return word_shading_matches(doc, style_paragraph_property(doc, style, "shd"), rule.params)


def style_paragraph_border(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> ET.Element | None:
    """Return one effective paragraph-border side on a named style.

    Each side resolves on its own through the style chain and the document
    defaults (:func:`word_paragraph_border`); the result may be a side
    stated ``none`` or ``nil``, which draws nothing.
    """
    style = word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    )
    if style is None:
        return None
    return word_paragraph_border(word_style_property_sources(doc, style), rule.params["side"])


def check_word_style_paragraph_border_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check one effective paragraph-border style on a named style."""
    if word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    ) is None:
        return False
    border = style_paragraph_border(doc, rule, context)
    expected = word_border_style_key(rule.params["expected_style"])
    if expected == "none":
        return not word_border_drawn(border)
    return word_border_drawn(border) and word_border_style_key(
        ns_attr(border, WORDPROCESSINGML_NS, "val", "")
    ) == expected


def check_word_style_paragraph_border_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check whether one effective named-style border side is visible."""
    if word_style_matching(
        doc,
        rule.params["style_type"],
        rule.params["style_name"],
        context.seed_document() if context is not None else None,
    ) is None:
        return False
    present = word_border_drawn(style_paragraph_border(doc, rule, context))
    return present == rule.params.get("expected_present", True)


def check_word_style_paragraph_border_width(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check one effective paragraph-border width on a named style (:func:`border_width_matches`);
    a side that draws nothing has none."""
    return border_width_matches(style_paragraph_border(doc, rule, context), rule.params["expected_points"])


def check_word_style_paragraph_border_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check one effective paragraph-border color on a named style, theme colours resolved.

    An omitted or ``auto`` colour is the automatic border colour, black; a
    side that draws nothing has no colour, and neither has one whose
    ``w:color`` is not the cache of the theme colour beside it, which Word
    and LibreOffice paint differently (:func:`word_element_shown_color`).
    """
    border = style_paragraph_border(doc, rule, context)
    shown = word_element_shown_color(doc, border, "color")
    return word_border_drawn(border) and shown is not None and compare_color(
        shown,
        word_expected_color(doc, rule.params["expected_color"]),
        channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
    )


# ---------------------------------------------------------------------------
# Theme, fields, drawings, and text boxes
# ---------------------------------------------------------------------------


WORD_DRAWING_DASH_STYLES = {
    "solid": "solid",
    "dash": "dash",
    "sysDash": "dash",
    "lgDash": "dash",
    "dot": "dot",
    "sysDot": "dot",
    "dashDot": "dashDot",
    "sysDashDot": "dashDot",
    "lgDashDot": "dashDot",
    "sysDashDotDot": "dashDotDot",
    "lgDashDotDot": "dashDotDot",
}
"""The ``a:prstDash`` presets and the dash pattern each draws.

The presets differ in dash length and spacing but draw one of five
patterns, and an expected style names the pattern: LibreOffice's Dash,
Dot and Dash Dot lines save as ``sysDash``, ``sysDot`` and
``sysDashDot``, its Long Dash as ``dash``, while Word's Dash is ``dash``.
Dash-dot-dot is a pattern of its own, not a dash-dot.
"""

WORD_DRAWING_EXPECTED_DASHES = frozenset({"solid", "dash", "dot", "dashDot"})
"""The patterns ``expected_dash_style`` can name."""

VML_DASH_STYLES = {
    "solid": "solid",
    "dash": "dash",
    "dot": "dot",
    "dashdot": "dashDot",
    "shortdash": "sysDash",
    "shortdot": "sysDot",
    "shortdashdot": "sysDashDot",
    "shortdashdotdot": "sysDashDotDot",
    "longdash": "lgDash",
    "longdashdot": "lgDashDot",
    "longdashdotdot": "lgDashDotDot",
}
"""The named VML ``dashstyle`` values and the DrawingML preset each draws.

VML spells them in lower case; any other spelling (``dashDot``) is not a
named style and draws no such dash.
"""


DRAWINGML_LINE_FILLS = frozenset({"noFill", "solidFill", "gradFill", "pattFill"})
"""The fills an ``a:ln`` can state; all but ``a:noFill`` draw the line."""


def drawingml_line_fill(line: ET.Element | None) -> ET.Element | None:
    """The fill one ``a:ln`` states among its children, if any."""
    return next(
        (
            child
            for child in (line if line is not None else ())
            if child.tag.startswith(f"{{{DRAWINGML_NS}}}") and local_name(child.tag) in DRAWINGML_LINE_FILLS
        ),
        None,
    )


def drawingml_line_dash(line: ET.Element | None) -> str | None:
    """The dash one ``a:ln`` states: a preset's name, ``custom``, or None when it states none."""
    preset = first_child(line, "prstDash", ns=DRAWINGML_NS)
    if preset is not None:
        return unqualified_attr(preset, "val", "solid")
    if first_child(line, "custDash", ns=DRAWINGML_NS) is not None:
        return "custom"
    return None


def word_theme_line(doc: OpenXmlPackage, shape: ET.Element) -> tuple[bool, ET.Element | None]:
    """Whether a shape's style draws a theme line, and that theme line.

    ``a:lnRef@idx`` in the shape's ``wps:style`` counts the theme's line
    styles from one; zero, or a shape with no style, draws none. A document
    with no theme is painted with Office's built-in one, whose lines are
    solid, so the reference draws a line even though there is none to read.
    """
    style = next((child for child in shape if local_name(child.tag) == "style"), None)
    reference = first_child(style, "lnRef", ns=DRAWINGML_NS)
    index = word_decimal_number_value(unqualified_attr(reference, "idx", ""))
    if not index or index < 1:
        return False, None
    theme = word_document_theme(doc)
    if theme is None:
        return True, None
    styles = next(iter(descendants(theme, "lnStyleLst")), None)
    lines = [child for child in (styles if styles is not None else ()) if local_name(child.tag) == "ln"]
    line = lines[index - 1] if index <= len(lines) else None
    fill = drawingml_line_fill(line)
    return fill is not None and local_name(fill.tag) != "noFill", line


def shape_line_dash(doc: OpenXmlPackage, drawing: ET.Element, shape: WordDrawnShape) -> str | None:
    """The dash of the outline one shape of a drawing draws, or None when it draws none.

    A DrawingML shape's outline is drawn by the fill its ``a:ln`` states or,
    when it states none, by the theme line its style references
    (:func:`word_theme_line`); ``a:noFill``, or neither, draws no outline.
    The dash is the ``a:prstDash`` the outline states, else the theme
    line's, else solid; an ``a:custDash`` is ``custom``, none of the
    presets. A VML shape strokes unless it, its shapetype or its
    ``v:stroke`` turns the stroke off (:func:`vml_layer_shown`); the dash
    is the ``dashstyle`` of its own ``v:stroke``, else its shapetype's,
    else solid, and a name outside :data:`VML_DASH_STYLES` is none.
    """
    if shape.vml:
        root = drawing_part_root(doc, drawing)
        if not vml_layer_shown(root, shape.element, "outline"):
            return None
        dash = unqualified_attr(first_child(shape.element, "stroke", ns=VML_NS), "dashstyle") or unqualified_attr(
            first_child(vml_shape_type(root, shape.element), "stroke", ns=VML_NS), "dashstyle"
        )
        return VML_DASH_STYLES.get(dash or "solid")
    outline = first_child(shape.properties, "ln", ns=DRAWINGML_NS)
    theme_drawn, theme_line = word_theme_line(doc, shape.element)
    fill = drawingml_line_fill(outline)
    drawn = local_name(fill.tag) != "noFill" if fill is not None else theme_drawn
    return (drawingml_line_dash(outline) or drawingml_line_dash(theme_line) or "solid") if drawn else None


def shape_geometry_matches(shape: WordDrawnShape, geometry: object) -> bool:
    """Whether one shape is drawn in a preset geometry (:func:`word_drawing_shape_matches`).

    A DrawingML shape's geometry is the ``a:prstGeom`` of its own
    ``spPr``, and a VML shape's is the element it is, with the shape type
    its attributes name, so the shapes of a text box it holds are not read
    as its own.
    """
    own = shape.properties if shape.properties is not None else ET.Element(shape.element.tag, shape.element.attrib)
    return word_drawing_shape_matches(own, geometry)


def check_word_drawing_line_dash(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Check dash style on the drawn outline of a shape in the matching geometry
    (:func:`shape_line_dash`).

    A group draws several shapes, so the geometry and the dash have to be
    one shape's (:func:`drawn_shapes`). The outline matches when its preset
    draws the expected pattern (:data:`WORD_DRAWING_DASH_STYLES`). Any
    shape of the geometry answers, so a shape the submission adds -- half a
    millimetre wide, white, behind the one the task is about -- would answer
    for it; where more drawings answer than did in the seed
    (:func:`line_dash_drawings_outgrow_seed`) the rule answers neither way.
    """
    expected = rule.params["expected_dash_style"]
    geometry = rule.params.get("geometry")
    if expected not in WORD_DRAWING_EXPECTED_DASHES or line_dash_drawings_outgrow_seed(doc, geometry):
        return False
    drawings = word_effective_elements(doc.word_document(), {"drawing", "pict"})
    return any(
        WORD_DRAWING_DASH_STYLES.get(shape_line_dash(doc, drawing, shape) or "") == expected
        for drawing in drawings
        for shape in drawn_shapes(drawing)
        if geometry is None or shape_geometry_matches(shape, geometry)
    )


def line_dash_drawings_outgrow_seed(doc: OpenXmlPackage, geometry: object) -> bool:
    """Whether more body drawings stand for those drawing a shape of ``geometry`` than did in the seed.

    Each drawing with a shape in the geometry (any shape, without one)
    answers, and so does each that can be a seed drawing that answered,
    kept (:func:`~.drawing_picture.seen_object`,
    :func:`~..rules_common.objects_outgrow_seed`): the seed's callout and a
    shape added beside it are two. A seed with no such drawing names one the
    task adds, and nothing is compared.
    """

    def objects(package: OpenXmlPackage) -> list[SeenObject]:
        body = first_child(package.word_document(), "body", ns=WORDPROCESSINGML_NS)
        return [
            seen_object(
                package,
                WORD_BODY_PART,
                drawing,
                int(any(geometry is None or shape_geometry_matches(shape, geometry) for shape in drawn_shapes(drawing))),
            )
            for drawing in drawings_under([body] if body is not None else [])
        ]

    return objects_outgrow_seed(doc, objects, closest=False)


def drawing_text_size(properties: ET.Element) -> float:
    """Return point size from WordprocessingML or DrawingML run properties."""
    size = word_run_size_from_rpr(properties)
    if size >= 0:
        return size
    raw = unqualified_attr(properties, "sz", "")
    try:
        return int(raw) / 100.0
    except ValueError:
        return -1


DrawingTextRun = tuple[ET.Element, ET.Element | None]
"""One run of a drawing's text and the ``w:p`` it is in; None for a DrawingML ``a:r``."""


def drawing_text_occurrences(
    doc: OpenXmlPackage,
    drawing: ET.Element,
    text: object = "",
) -> list[list[DrawingTextRun]]:
    """The runs that show each occurrence of ``text`` in one drawing.

    A WordprocessingML phrase split across runs is one occurrence carried
    by all of them (:func:`word_element_text_run_groups`); a paragraph mark
    shows no text and is none of them. Without ``text`` the drawing's whole
    visible text is one occurrence. A DrawingML run (``a:r``) carries an
    occurrence only by itself.
    """
    wanted = norm_key(text)
    groups: list[list[DrawingTextRun]] = [list(group) for group in word_element_text_run_groups(drawing, text, doc)]
    groups.extend(
        [(run, None)]
        for run in descendants(drawing, "r")
        if run.tag == qname(DRAWINGML_NS, "r")
        and norm_key(text_of_xml(run))
        and (not wanted or wanted in norm_key(text_of_xml(run)))
    )
    if not wanted:
        runs = [run for group in groups for run in group]
        return [runs] if runs else []
    return groups


def drawing_text_holds(
    doc: OpenXmlPackage,
    drawings: Sequence[ET.Element],
    text: object,
    predicate: Callable[[ET.Element, ET.Element | None], bool],
    negated: bool,
) -> bool:
    """Whether the text of the selected drawings satisfies ``predicate`` run by run.

    Every run of one occurrence (:func:`drawing_text_occurrences`) has to
    satisfy it, and one such occurrence in one drawing suffices; a negated
    assertion has to hold for every run of every occurrence in every
    selected drawing. No occurrence satisfies neither.
    """
    occurrences = [group for drawing in drawings for group in drawing_text_occurrences(doc, drawing, text)]
    if not occurrences:
        return False
    holds = (all(predicate(run, paragraph) for run, paragraph in group) for group in occurrences)
    return all(holds) if negated else any(holds)


def drawing_run_size(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element | None) -> float:
    """The point size one drawing run shows in, or -1 when unreadable.

    A WordprocessingML run resolves through its styles and the document
    defaults (:func:`word_run_size`); a DrawingML run reads its own
    ``a:rPr``, in hundredths of a point.
    """
    if paragraph is not None:
        return word_run_size(doc, run, paragraph)
    properties = first_child(run, "rPr", ns=DRAWINGML_NS)
    return -1 if properties is None else drawing_text_size(properties)


def drawing_run_colors(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element | None) -> list[str]:
    """The colour one drawing run paints its text with.

    A ``w14:textFill`` solid colour on the run paints over its ``w:color``;
    otherwise the colour comes from the nearest source stating one, theme
    colours resolved, and is the run's only where Word and LibreOffice
    paint it alike (:func:`word_run_shown_color`). A DrawingML run reads
    the solid fill of its own ``a:rPr``.
    """
    if paragraph is None:
        fill = first_child(first_child(run, "rPr", ns=DRAWINGML_NS), "solidFill", ns=DRAWINGML_NS)
        return [color for color, _derived in paint_colors(fill, word_document_theme(doc)) if color]
    text_fill = first_child(
        first_child(first_child(run, "rPr", ns=WORDPROCESSINGML_NS), "textFill", ns=WORD_2010_NS),
        "solidFill",
        ns=WORD_2010_NS,
    )
    if text_fill is not None:
        for color in text_fill:
            name = local_name(color.tag)
            value = unqualified_attr(color, "val", "") or ns_attr(color, WORD_2010_NS, "val", "")
            if name == "srgbClr" and value:
                return [value]
            if name == "schemeClr" and (derived := word_theme_color_rgb(doc, value)):
                return [derived]
    shown = word_run_shown_color(doc, run, paragraph)
    return [] if shown is None else [shown]


def check_word_drawing_text_fill_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every run showing the text of a matching drawing paints it in ``expected_color``.

    The drawings are those :func:`drawing_text_roots` selects; the runs and
    the reading are :func:`drawing_text_holds` and :func:`drawing_run_colors`.
    A theme colour name asked for is read as the hex the document's theme
    gives it (:func:`word_expected_color`).
    """
    drawings = word_effective_elements(doc.word_document(), {"drawing", "pict"})
    expected = word_expected_color(doc, rule.params["expected_color"])
    return drawing_text_holds(
        doc,
        drawing_text_roots(drawings, rule.params),
        rule.params.get("text", ""),
        lambda run, paragraph: any(
            compare_color(value, expected, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
            for value in drawing_run_colors(doc, run, paragraph)
        ),
        negated=False,
    )


def drawing_text_roots(
    drawings: Sequence[ET.Element],
    params: dict[str, object],
) -> list[ET.Element]:
    """The drawings holding ``text``, or with ``geometry`` their shapes in it that hold it.

    A group draws several shapes, each with its own geometry and text, so
    the geometry and the text a rule asks about have to be one shape's
    (:func:`drawn_shapes`, :func:`shape_geometry_matches`).
    """
    roots: list[ET.Element] = []
    for drawing in drawings:
        candidates = (
            [shape.element for shape in drawn_shapes(drawing) if shape_geometry_matches(shape, params["geometry"])]
            if "geometry" in params
            else [drawing]
        )
        roots.extend(
            root
            for root in candidates
            if "text" not in params
            or compare_text(word_element_display_text(root), params["text"], Compare.CONTAINS)
        )
    return roots


def selected_section_drawings(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> list[ET.Element]:
    """Return the section's drawings, or shapes, the geometry and text filters select
    (:func:`drawing_text_roots`)."""
    return drawing_text_roots(word_section_drawings(doc, rule.params["section_index"]), rule.params)


DRAWINGML_FONT_ELEMENTS = {"ascii": "latin", "hAnsi": "latin", "eastAsia": "ea", "cs": "cs"}
"""The ``a:rPr`` child that names the font of each ``w:rFonts`` slot."""


def drawing_text_fonts_match(
    doc: OpenXmlPackage,
    drawing: ET.Element,
    text: object,
    expected: object,
) -> bool:
    """Whether the text of a drawing shows in the expected font throughout.

    The runs are those carrying ``text``, or every visible run when it is
    empty. Each is read in the slot of every script its characters use
    (:func:`word_run_font_slots`), through its style chain and theme fonts, so
    a run whose Latin text is in another font fails even if its
    complex-script slot names the expected one. A DrawingML run is read off
    its own ``a:rPr``. With ``text``, a run is read only in the slots of
    the phrase's own characters, as Word draws each character in its slot.
    """
    runs = [pair for group in word_element_text_run_groups(drawing, text, doc) for pair in group]
    wanted = norm_key(text)
    drawing_runs = [
        run
        for run in descendants(drawing, "r")
        if run.tag == qname(DRAWINGML_NS, "r")
        and norm_key(text_of_xml(run))
        and (not wanted or wanted in norm_key(text_of_xml(run)))
    ]
    checked = False
    for run, paragraph in runs:
        for slot in word_run_font_slots(doc, run, paragraph, text):
            checked = True
            if not compare_font(word_run_font(doc, run, slot, paragraph), expected):
                return False
    for run in drawing_runs:
        properties = first_child(run, "rPr", ns=DRAWINGML_NS)
        shown = word_text_font_slots(text_of_xml(run))
        for slot in (shown & word_text_font_slots(str(text or ""))) or shown:
            checked = True
            font = first_child(properties, DRAWINGML_FONT_ELEMENTS[slot], ns=DRAWINGML_NS)
            if not compare_font(unqualified_attr(font, "typeface", ""), expected):
                return False
    return checked


def check_word_section_shape_text_font(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the font the text of a matching drawing within one section shows in.

    Every run of the text has to show in the font (see
    :func:`drawing_text_fonts_match`); one drawing doing so suffices.
    """
    return any(
        drawing_text_fonts_match(doc, drawing, rule.params.get("text", ""), rule.params["expected_font"])
        for drawing in selected_section_drawings(doc, rule)
    )


def check_word_section_shape_text_font_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Every run showing the text of a matching drawing within one section has the size asked.

    The drawings are those :func:`selected_section_drawings` selects; the
    runs are read as :func:`drawing_text_holds` and :func:`drawing_run_size`
    read them, so ``not_equals`` holds only when no run of the text in any
    of them has the size.
    """
    comparison = Compare(rule.params.get("size_comparison", Compare.EQUALS))
    return drawing_text_holds(
        doc,
        selected_section_drawings(doc, rule),
        rule.params.get("text", ""),
        lambda run, paragraph: (size := drawing_run_size(doc, run, paragraph)) >= 0
        and compare_number(size, rule.params["expected_size"], comparison, POINT_TOLERANCE),
        negated=comparison == Compare.NOT_EQUALS,
    )


def selected_textboxes(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> list[ET.Element]:
    """The text boxes ``textbox_name`` names, all of them when it is omitted.

    A name is matched whole, whitespace and case ignored, against the box's
    drawing names (:func:`~.word_dom.word_drawing_name_values`) as the
    drawing rules read them (:func:`~.drawing_picture.name_readings`,
    :func:`~.drawing_picture.answers_to_name`): ``Text Box 1`` is not
    ``Text Box 10``, so deleting one box does not let another answer for it.
    LibreOffice does not keep every name, so given the seed each box the name
    matches there is found again in the submission as well
    (:func:`~.word_dom.word_textboxes_found_again`). Without the seed only
    the names are read.
    """
    name = str(rule.params.get("textbox_name", "") or "")

    def named(package: OpenXmlPackage, textbox: ET.Element) -> bool:
        return not norm_key(name) or answers_to_name(name_readings(package, word_drawing_name_values(textbox)), name)

    seed = context.seed_document() if context is not None and name else None
    return word_textboxes_found_again(doc, named, seed)


def textbox_text_run_group(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> list[tuple[ET.Element, ET.Element]]:
    """Return one visible text occurrence among selected text boxes (:func:`selected_textboxes`).

    Where the text boxes show the text in more places than the seed's did
    (:func:`~.word_dom.word_textbox_text_outgrows_seed`) none is selected:
    a box the submission adds with the text formatted as asked -- a tenth
    of a millimetre high, behind a picture, in 1 pt type -- would otherwise
    answer for the box the task is about.
    """
    if word_textbox_text_outgrows_seed(doc, rule.params["text"]):
        return []
    groups = [
        group
        for textbox in selected_textboxes(doc, rule, context)
        for group in word_element_text_run_groups(textbox, rule.params["text"], doc)
    ]
    occurrence = rule.params.get("occurrence", 1)
    return groups[occurrence - 1] if 1 <= occurrence <= len(groups) else []


def check_word_textbox_text_font(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check effective font family on one text-box text occurrence.

    The slot is ``font_kind``, else the one :func:`word_font_rule_slot` picks
    for the text; an occurrence with no run asked fails.
    """
    selected = textbox_text_run_group(doc, rule, context)
    kind = word_font_rule_slot(doc, selected, rule.params.get("font_kind"), rule.params["text"])
    group = [
        (run, paragraph, slots)
        for run, paragraph in selected
        if (slots := word_run_asked_font_slots(doc, run, kind, paragraph, rule.params["text"]))
    ]
    return bool(group) and all(
        compare_font(
            word_run_font(doc, run, slot, paragraph),
            rule.params["expected_font"],
        )
        for run, paragraph, slots in group
        for slot in slots
    )


def check_word_textbox_text_font_size(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check effective font size on one text-box text occurrence."""
    group = textbox_text_run_group(doc, rule, context)
    comparison = Compare(rule.params.get("size_comparison", Compare.EQUALS))
    return bool(group) and all(
        (size := word_run_size(doc, run, paragraph)) >= 0
        and compare_number(
            size,
            rule.params["expected_size"],
            comparison,
            POINT_TOLERANCE,
        )
        for run, paragraph in group
    )


def check_word_textbox_text_format(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Check bold, italic, or underline on one text-box text occurrence."""
    group = textbox_text_run_group(doc, rule, context)
    expected = rule.params.get("expected_state", True)
    return bool(group) and all(
        effective_run_flag(doc, run, paragraph, rule.params["format"]) == expected
        for run, paragraph in group
    )


def caption_picture_paragraph(doc: OpenXmlPackage, rule: RuleDefinition) -> ET.Element | None:
    """The picture paragraph the caption ``caption_text`` names labels, or None.

    Paragraphs are counted in the body's flow (:func:`~.word_dom.word_body_flow_paragraphs`);
    a caption in a text box is placed by the paragraph anchoring it. A
    picture paragraph shows a picture of its own
    (:func:`~.drawing_picture.paragraph_shows_picture`). The caption labels
    the picture in its own paragraph, else the one
    :func:`~.drawing_picture.captioned_picture` finds.
    """
    caption = word_paragraph_by_text(doc, rule.params["caption_text"], rule.params.get("occurrence", 1))
    if caption is None:
        return None
    paragraphs = word_body_flow_paragraphs(doc)
    index = next(
        (i for i, paragraph in enumerate(paragraphs) if any(item is caption for item in paragraph.iter())),
        None,
    )
    return captioned_picture(doc, paragraphs, index) if index is not None else None


def check_word_picture_paragraph_style(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the style on the picture paragraph a selected caption labels.

    Only the paragraph :func:`caption_picture_paragraph` finds is judged, so
    a caption does not borrow the picture of the figure beside it. Where the
    pictures of that paragraph stand for more objects than in the seed -- a
    transparent picture put between the figure and its caption, in a
    paragraph of the asked style -- none is judged
    (:func:`~.drawing_picture.figure_outgrows_seed`).
    """
    if figure_outgrows_seed(doc, lambda package: caption_picture_paragraph(package, rule)):
        return False
    picture = caption_picture_paragraph(doc, rule)
    return picture is not None and style_matches(
        doc,
        word_paragraph_style(doc, picture),
        rule.params["expected_style"],
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_text_font", check_word_text_font),
    RuleSpec("word_text_font_size", check_word_text_font_size),
    RuleSpec("word_text_color", check_word_text_color),
    RuleSpec("word_text_format", check_word_text_format),
    RuleSpec("word_text_effect", check_word_text_effect),
    RuleSpec("word_text_background_color", check_word_text_background_color),
    RuleSpec("word_paragraph_style", check_word_paragraph_style),
    RuleSpec("word_paragraph_style_relation", check_word_paragraph_style_relation),
    RuleSpec("word_paragraph_font", check_word_paragraph_font),
    RuleSpec("word_paragraph_font_size", check_word_paragraph_font_size),
    RuleSpec("word_paragraph_bold", check_word_paragraph_bold),
    RuleSpec(
        "word_style_paragraphs_font",
        check_word_style_paragraphs_font,
        adapter=RuleAdapter.RULE_CONTEXT,
        target=word_style_paragraphs_present,
    ),
    RuleSpec("word_paragraph_numbering_text", check_word_paragraph_numbering_text),
    RuleSpec("word_style_presence", check_word_style_presence, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_next_style", check_word_style_next_style, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_relation", check_word_style_relation, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_text", check_word_style_text, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_font", check_word_style_font, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_font_size", check_word_style_font_size, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_font_color", check_word_style_font_color, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_format", check_word_style_format, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_keep_next", check_word_style_keep_next, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_alignment", check_word_style_alignment, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_outline_level", check_word_style_outline_level, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_numbering_text", check_word_style_numbering_text, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_style_shading", check_word_style_shading, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec(
        "word_style_paragraph_border_style",
        check_word_style_paragraph_border_style,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "word_style_paragraph_border_presence",
        check_word_style_paragraph_border_presence,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "word_style_paragraph_border_width",
        check_word_style_paragraph_border_width,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "word_style_paragraph_border_color",
        check_word_style_paragraph_border_color,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("word_drawing_line_dash", check_word_drawing_line_dash),
    RuleSpec("word_drawing_text_fill_color", check_word_drawing_text_fill_color),
    RuleSpec("word_section_shape_text_font", check_word_section_shape_text_font),
    RuleSpec("word_section_shape_text_font_size", check_word_section_shape_text_font_size),
    RuleSpec("word_textbox_text_font", check_word_textbox_text_font, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_textbox_text_font_size", check_word_textbox_text_font_size, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_textbox_text_format", check_word_textbox_text_format, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_picture_paragraph_style", check_word_picture_paragraph_style),
]
