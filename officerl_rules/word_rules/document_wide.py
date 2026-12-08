#!/usr/bin/env python3
"""Rules about every paragraph of a document's body at once.

"Set the whole document in Times New Roman", "double-space the text", "remove all highlighting",
"put everything in lower case": the edit reaches every paragraph of the body, and the rule reads
each of them the way the one-paragraph rule of the same property does. The body is its flow --
paragraphs and table cells, in order (:func:`~.word_dom.word_body_flow_paragraphs`) -- without
headers, footers, notes or text boxes, which hold stories of their own. A paragraph showing no
text has nothing to format and is skipped; a body showing none answers nothing.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Callable

from ..models import RuleDefinition
from ..ooxml import (
    WORDPROCESSINGML_NS,
    Compare,
    OpenXmlPackage,
    compare_number,
    ns_attr,
    word_decimal_number_value,
)
from ..rules_common import (
    MULTIPLE_TOLERANCE,
    POINT_TOLERANCE,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    compare_font,
)
from .document_misc import run_highlight_color
from .paragraph import (
    compare_measures,
    expected_line_rule_value,
    line_spacing_in_unit,
    paragraph_alignment,
    resolved_line_spacing,
)
from .text_style import RUN_FORMAT_TOGGLES, effective_run_flag, style_matches, visible_paragraph_runs
from .word_dom import (
    word_alignment_key,
    word_body_flow_paragraphs,
    word_font_rule_slot,
    word_paragraph_property_sources,
    word_paragraph_style,
    word_resolved_element,
    word_run_asked_font_slots,
    word_run_display_text,
    word_run_font,
    word_run_size,
    word_run_toggle,
)

SCOPES = ("all", "except_headings")
"""Which body paragraphs a rule reads: every one showing text, or those that are no heading."""

TITLE_STYLES = ("Title", "Subtitle")
"""Styles that make a paragraph a heading although they give it no outline level."""


def is_heading(doc: OpenXmlPackage, paragraph: ET.Element) -> bool:
    """Whether a paragraph is a heading: it has an outline level, from its style or its own
    properties, or is set in the Title or Subtitle style."""
    level = word_resolved_element(word_paragraph_property_sources(doc, paragraph), "outlineLvl")
    value = word_decimal_number_value(ns_attr(level, WORDPROCESSINGML_NS, "val"))
    if value is not None and 0 <= value <= 8:
        return True
    style = word_paragraph_style(doc, paragraph)
    return any(style_matches(doc, style, name) for name in TITLE_STYLES)


def body_paragraphs(doc: OpenXmlPackage, scope: object) -> list[tuple[ET.Element, list[ET.Element]]]:
    """The body paragraphs ``scope`` reads that show text, each with the runs showing it."""
    if scope not in SCOPES:
        return []
    found = []
    for paragraph in word_body_flow_paragraphs(doc):
        runs = visible_paragraph_runs(doc, paragraph)
        if runs and not (scope == "except_headings" and is_heading(doc, paragraph)):
            found.append((paragraph, runs))
    return found


def every_run(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[ET.Element, ET.Element], bool],
) -> bool:
    """Whether some body paragraph shows text and every run showing it holds."""
    paragraphs = body_paragraphs(doc, rule.params.get("scope", "all"))
    return bool(paragraphs) and all(holds(run, paragraph) for paragraph, runs in paragraphs for run in runs)


def check_word_document_font(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run showing body text is drawn in ``expected_font``.

    Each paragraph is asked as :func:`~.text_style.check_word_paragraph_font`
    asks one: the slot is ``font_kind``, else the East Asian one for a
    paragraph showing East Asian characters, else every slot a run draws from.
    """
    paragraphs = body_paragraphs(doc, rule.params.get("scope", "all"))
    asked = []
    for paragraph, runs in paragraphs:
        kind = word_font_rule_slot(doc, ((run, paragraph) for run in runs), rule.params.get("font_kind"))
        asked.extend(
            (run, paragraph, slot)
            for run in runs
            for slot in word_run_asked_font_slots(doc, run, kind, paragraph)
        )
    return bool(asked) and all(
        compare_font(word_run_font(doc, run, slot, paragraph), rule.params.get("expected_font"))
        for run, paragraph, slot in asked
    )


def check_word_document_font_size(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run showing body text is ``expected_size`` points."""
    expected = rule.number("expected_size")
    return expected is not None and every_run(
        doc,
        rule,
        lambda run, paragraph: (size := word_run_size(doc, run, paragraph)) >= 0
        and compare_number(size, expected, Compare.EQUALS, POINT_TOLERANCE),
    )


DOCUMENT_FORMATS = (*RUN_FORMAT_TOGGLES, "underline", "highlight")


def check_word_document_text_format(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every run showing body text has ``format`` on, or off when ``expected_state`` is false.

    ``highlight`` is any highlight the run shows (:func:`~.document_misc.run_highlight_color`),
    so "remove all highlighting" is ``highlight`` off; the other formats are read as
    :func:`~.text_style.check_word_text_format` reads them. A run whose state cannot be told
    holds neither way.
    """
    wanted = rule.params.get("format")
    expected = rule.params.get("expected_state", True)
    if wanted not in DOCUMENT_FORMATS or not isinstance(expected, bool):
        return False

    def holds(run: ET.Element, paragraph: ET.Element) -> bool:
        if wanted == "highlight":
            color = run_highlight_color(doc, run, paragraph)
            return color is not None and (color != "none") == expected
        return effective_run_flag(doc, run, paragraph, wanted) == expected

    return every_run(doc, rule, holds)


def every_paragraph(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    holds: Callable[[list[ET.Element]], bool],
) -> bool:
    """Whether some body paragraph shows text and every one does, read by its property sources."""
    paragraphs = body_paragraphs(doc, rule.params.get("scope", "all"))
    return bool(paragraphs) and all(
        holds(word_paragraph_property_sources(doc, paragraph)) for paragraph, _runs in paragraphs
    )


def check_word_document_alignment(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every body paragraph showing text is aligned ``expected_alignment``, as
    :func:`~.paragraph.check_word_paragraph_alignment` reads one."""
    expected = word_alignment_key(rule.params.get("expected_alignment"))
    return bool(expected) and every_paragraph(doc, rule, lambda sources: paragraph_alignment(sources) == expected)


def check_word_document_line_spacing(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Every body paragraph showing text has the line spacing ``expected`` in ``unit``, as
    :func:`~.paragraph.check_word_paragraph_line_spacing` reads one."""
    unit = rule.params.get("unit")
    expected = rule.number("expected")
    if unit not in ("multiple", "points") or expected is None:
        return False
    line_rule = expected_line_rule_value(rule.params["line_rule"]) if "line_rule" in rule.params else None
    tolerance = MULTIPLE_TOLERANCE if unit == "multiple" else POINT_TOLERANCE

    def holds(sources: list[ET.Element]) -> bool:
        actual = line_spacing_in_unit(sources, unit)
        return (
            actual is not None
            and (line_rule is None or resolved_line_spacing(sources)[0] == line_rule)
            and compare_measures([actual], expected, Compare.EQUALS, tolerance)
        )

    return every_paragraph(doc, rule, holds)


WORD = re.compile(r"[^\W_]+(?:['’][^\W_]+)*")
"""A word for capitalising: letters and digits, joined across an apostrophe (America's is one
word), split by anything else, a hyphen included (Well-Known)."""

CASES = ("upper", "lower", "title")


def shown_case_text(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element) -> str | None:
    """The text a run shows, in the case it is drawn in, or None when that cannot be told.

    All caps (``w:caps``) draws every letter as a capital; small caps draw
    the lower-case letters as small capitals, which are neither case, so a
    run in small caps showing a lower-case letter cannot be told.
    """
    text = word_run_display_text(run)
    caps = word_run_toggle(doc, run, "caps", paragraph)
    small_caps = word_run_toggle(doc, run, "smallCaps", paragraph)
    if caps is None or small_caps is None:
        return None
    if caps:
        return text.upper()
    if small_caps and text != text.upper():
        return None
    return text


def in_case(text: str, case: str) -> bool:
    """Whether a paragraph's text is written in ``case``."""
    if case == "upper":
        return text == text.upper()
    if case == "lower":
        return text == text.lower()
    return all(word[:1] == word[:1].upper() and word[1:] == word[1:].lower() for word in WORD.findall(text))


def paragraph_texts(doc: OpenXmlPackage, scope: object) -> list[str] | None:
    """The text each body paragraph ``scope`` reads shows, as it is drawn; None when one cannot be told."""
    texts = []
    for paragraph, runs in body_paragraphs(doc, scope):
        pieces = [shown_case_text(doc, run, paragraph) for run in runs]
        if any(piece is None for piece in pieces):
            return None
        texts.append("".join(pieces))
    return texts


def check_word_document_text_case(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None = None,
) -> bool:
    """Every body paragraph showing text is drawn in ``expected_case``, its words otherwise the seed's.

    ``upper`` and ``lower`` ask every letter; ``title`` asks every word to
    start with a capital and go on in lower case (:data:`WORD`). Letters
    count as they are drawn, so all caps answers ``upper`` as typed capitals
    do (:func:`shown_case_text`). The paragraphs have to say what the seed's
    said, letter case aside, so rewording the text or dropping a paragraph
    fails, and a seed already in that case is no change. Without the seed
    the rule fails.
    """
    seed = context.seed_document() if context is not None else None
    case = rule.params.get("expected_case")
    scope = rule.params.get("scope", "all")
    if seed is None or case not in CASES:
        return False
    texts, before = paragraph_texts(doc, scope), paragraph_texts(seed, scope)
    if not texts or before is None:
        return False

    def letters(items: list[str]) -> list[str]:
        return [" ".join(text.split()).casefold() for text in items]

    return (
        letters(texts) == letters(before)
        and all(in_case(text, case) for text in texts)
        and not all(in_case(text, case) for text in before)
    )


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_document_font", check_word_document_font),
    RuleSpec("word_document_font_size", check_word_document_font_size),
    RuleSpec("word_document_text_format", check_word_document_text_format),
    RuleSpec("word_document_alignment", check_word_document_alignment),
    RuleSpec("word_document_line_spacing", check_word_document_line_spacing),
    RuleSpec("word_document_text_case", check_word_document_text_case, adapter=RuleAdapter.RULE_CONTEXT),
]
