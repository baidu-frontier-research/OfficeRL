#!/usr/bin/env python3
"""Word document content, metadata, controls, fields, and run formatting.

The rules in this module cover structures that do not belong to one page,
section, paragraph, table, drawing, or header/footer. Document text and
content controls have explicit selectors. Character-format rules share one
visible-text occurrence selector and each assert exactly one OOXML property.

Paragraph layout, note content, and page backgrounds live in their respective
modules. This module therefore contains no aliases for those rules and no
raw-XML catch-all rule.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Collection, Mapping
from typing import NamedTuple

from ..models import RuleDefinition
from ..ooxml import (
    Compare,
    EXTENDED_PROPERTIES_NS,
    OpenXmlPackage,
    REL_NS,
    XML_NS,
    word_signed_twips_measure_value,
    word_twips_measure_value,
    xsd_unsigned_int_value,
    WORDPROCESSINGML_NS,
    child_elements,
    compare_number,
    descendants,
    first_child,
    local_name,
    ns_attr,
    numbers_close,
    qname,
    text_of_xml,
    word_text_scale_value,
)
from ..rules_common import (
    stated_choice,
    POINT_TOLERANCE,
    TINTED_COLOR_CHANNEL_TOLERANCE,
    WORD_HIGHLIGHT_COLORS,
    RuleAdapter,
    RuleContext,
    RuleSpec,
    check_office_student_file_exists,
    canonical_font,
    compare_color,
    compare_font,
    compare_text,
    norm_key,
    phrase_places_outgrow_seed,
    urls_match,
    written_by_libreoffice,
    TextSegments,
)
from .word_dom import (
    effective_tab_stops,
    word_field_result_elements,
    word_field_switch_arguments,
    word_listing_entry_text,
    word_shown_children,
    word_shown_descendants,
    word_shown_text_pieces,
    word_unlisted_text_segments,
    word_field_arguments,
    word_field_instructions_named,
    word_field_switch_argument,
    word_field_tokens,
    word_level_range,
    word_property_on,
    WordRunGroup,
    word_any_run_group_matches,
    word_body_paragraphs,
    WORD_TABLE_STYLE_READERS,
    word_agreed_color,
    word_color_attribute_rgb,
    word_element_shown_color,
    word_expected_color,
    word_run_color,
    word_shading_colors,
    word_shading_pattern,
    word_document_property_values,
    word_element_text_run_groups,
    word_element_text_segments,
    word_field_name,
    word_paragraph_numbering_level,
    word_paragraph_by_text,
    word_paragraphs_containing,
    word_paragraph_property_sources,
    word_paragraph_text,
    word_paragraph_text_outgrows_seed,
    word_resolved_element,
    word_run_property_sources,
    word_run_toggle,
    word_effective_elements,
    word_element_display_text,
    word_paragraph_runs,
    word_run_display_text,
    word_run_font,
    word_character_font_slot,
    word_coincident_break_count as coincident_break_count,
    word_table_opening_paragraph as table_opening_paragraph,
)


# ---------------------------------------------------------------------------
# Document text, links, comments, and breaks
# ---------------------------------------------------------------------------


def document_text_key(doc: OpenXmlPackage) -> str:
    """Normalized body text with paragraph boundaries preserved."""
    return "\0".join(
        norm_key(word_paragraph_text(paragraph, doc))
        for paragraph in word_body_paragraphs(doc)
    )


def check_word_document_text_presence(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Visible body text contains the requested text, or omits it.

    By default whitespace and letter case are ignored. With ``exact`` the
    text is compared character for character with what each paragraph
    shows (:func:`exact_paragraph_text`), which is what a task about
    whitespace itself needs: "no run of two spaces is left", "remove every
    full-width space (U+3000)". A match never crosses a paragraph boundary.
    """
    present = rule.params.get("expected_present", True)
    exact = rule.params.get("exact", False)
    if type(present) is not bool or type(exact) is not bool:
        return False
    if exact:
        text = str(rule.params["text"] or "")
        if not text:
            return False
        found = any(
            text in exact_paragraph_text(doc, paragraph)
            for paragraph in word_body_paragraphs(doc)
        )
        return found == present
    wanted = norm_key(rule.params["text"])
    if not wanted:
        return False
    found = wanted in document_text_key(doc)
    return found == present


WORD_EXACT_TEXT_BREAKS = {
    qname(WORDPROCESSINGML_NS, "tab"): "\t",
    qname(WORDPROCESSINGML_NS, "ptab"): "\t",
    qname(WORDPROCESSINGML_NS, "br"): "\n",
    qname(WORDPROCESSINGML_NS, "cr"): "\n",
    qname(WORDPROCESSINGML_NS, "noBreakHyphen"): "\u2011",
}
"""Run content that shows as a character, and the character it shows."""

WORD_EXACT_TEXT_SKIPPED = frozenset(
    qname(WORDPROCESSINGML_NS, name)
    for name in ("p", "pPr", "rPr", "instrText", "rt")
)
"""What a paragraph's own text leaves out besides the markup Word does not show
(:func:`word_shown_children`): a nested (text-box) paragraph, which is a
paragraph of its own, the paragraph and run properties (whose ``w:tabs`` are
tab stops, not tab characters), field instructions, and a ruby's guide text
(``w:rt``), which is drawn above its base text and is not part of it."""

WORD_XML_WHITESPACE = " \t\r\n"
"""The characters XML counts as whitespace. U+3000 is not among them."""


def exact_paragraph_text(doc: OpenXmlPackage, paragraph: ET.Element) -> str:
    """The text one paragraph shows, character for character.

    A ``w:t`` without ``xml:space="preserve"`` has its leading and trailing
    XML whitespace dropped, as Word drops it, so a lone ``<w:t> </w:t>``
    shows no space; a full-width space is text and always shows. Tabs and
    breaks show as ``\\t`` and ``\\n``. A run hidden with ``w:vanish``,
    directly or through its styles, is not shown, and neither is deleted
    or moved-away text or a field instruction; a field's result is. A ruby
    shows its base text, not the guide above it. A run whose ``w:caps`` is
    on shows its letters upper-cased. Only the markup
    Word shows is read (:func:`word_shown_children`).
    """
    pieces: list[str] = []
    text_tag = qname(WORDPROCESSINGML_NS, "t")
    run_tag = qname(WORDPROCESSINGML_NS, "r")

    def visit(node: ET.Element, into: list[str]) -> None:
        for child in word_shown_children(node):
            if child.tag in WORD_EXACT_TEXT_SKIPPED:
                continue
            if child.tag == run_tag:
                if word_run_toggle(doc, child, "vanish", paragraph):
                    continue
                shown: list[str] = []
                visit(child, shown)
                text = "".join(shown)
                into.append(text.upper() if word_run_toggle(doc, child, "caps", paragraph) else text)
            elif child.tag == text_tag:
                value = child.text or ""
                if child.attrib.get(qname(XML_NS, "space")) != "preserve":
                    value = value.strip(WORD_XML_WHITESPACE)
                into.append(value)
            elif child.tag in WORD_EXACT_TEXT_BREAKS:
                into.append(WORD_EXACT_TEXT_BREAKS[child.tag])
            else:
                visit(child, into)

    visit(paragraph, pieces)
    return "".join(pieces)


def check_word_paragraph_text_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Count body paragraphs containing text and compare the count.

    The paragraphs are those :func:`word_paragraphs_containing` finds, so a
    generated listing's entries, which repeat the headings and terms they
    list, are not counted.
    """
    if not norm_key(rule.params["text"]):
        return False
    return compare_number(
        len(word_paragraphs_containing(doc, rule.params["text"])),
        rule.params["expected_count"],
        Compare(rule.params.get("count_comparison", Compare.EQUALS)),
        tolerance=0.0,
    )


def body_text_segments(doc: OpenXmlPackage) -> list[str]:
    """The body's visible text, paragraph by paragraph, a generated listing's entries left out.

    A table-of-contents line (:func:`word_listing_entry_text`) repeats the
    headings in the order they last had, so it is not read; a paragraph
    holding one gives the stretches around it (:func:`word_unlisted_text_segments`).
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    listed = word_listing_entry_text(body, doc)
    return [
        segment
        for paragraph in word_body_paragraphs(doc)
        for segment in word_unlisted_text_segments(paragraph, listed, doc)
    ]


def text_positions(doc: OpenXmlPackage, text: object) -> list[int]:
    """Where a text sits in the body's visible text (:func:`body_text_segments`), in document order.

    A paragraph whose whole text is ``text``, such as a heading, names it;
    only when no paragraph is that text are its occurrences inside longer
    paragraphs used. Otherwise an introduction mentioning the heading would
    stand in for the heading itself.
    """
    wanted = norm_key(text)
    if not wanted:
        return []
    keys = [norm_key(segment) for segment in body_text_segments(doc)]
    starts: list[int] = []
    offset = 0
    for key in keys:
        starts.append(offset)
        offset += len(key) + 1
    exact = [start for start, key in zip(starts, keys) if key == wanted]
    if exact:
        return exact
    corpus = "\0".join(keys)
    positions: list[int] = []
    position = corpus.find(wanted)
    while position >= 0:
        positions.append(position)
        position = corpus.find(wanted, position + len(wanted))
    return positions


def check_word_document_text_order(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Compare the order of two text values in visible body text.

    A move puts the text in its new place and leaves none of it behind, so
    given the seed the submission may hold neither value in more places
    than the seed did (:func:`~..rules_common.phrase_places_outgrow_seed`
    over :func:`body_text_segments`): pasting a copy of the paragraph into
    the new place while the original stays answers "A now comes before B"
    by its copy, not by the move the task asked, and does not pass; nor
    does the original kept but disabled by a look-alike letter, which still
    counts as a place. Without the seed only the order in the submission
    is read.
    """
    first_text = norm_key(rule.params["first_text"])
    second_text = norm_key(rule.params["second_text"])
    occurrence = rule.params.get("occurrence", 1)
    firsts = text_positions(doc, first_text)
    seconds = text_positions(doc, second_text)
    if occurrence < 1 or occurrence > len(firsts) or not second_text:
        return False
    if any(phrase_places_outgrow_seed(doc, value, body_text_segments) for value in (first_text, second_text)):
        return False
    first = firsts[occurrence - 1]
    if rule.params["relation"] == "before":
        return any(second >= first + len(first_text) for second in seconds)
    return any(second + len(second_text) <= first for second in seconds)


def check_word_paragraph_text_order(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Compare two text values inside one selected paragraph.

    The paragraph is the one ``text`` names (:func:`word_paragraph_by_text`),
    read as the page shows it, runs hidden through their styles left out.
    Each marker of ``relative_texts`` is found by its first place in it, so
    a copy of a marker the submission adds -- in 1 pt white type at the
    paragraph's start, or after the original disabled by a look-alike
    letter -- would answer for the marker while the paragraph reads as it
    did; so where the body shows a marker in more places than the seed did
    (:func:`word_paragraph_text_outgrows_seed`), its place is not settled
    and the rule answers neither way.
    """
    paragraph = word_paragraph_by_text(
        doc,
        rule.params["text"],
        rule.params.get("occurrence", 1),
    )
    if paragraph is None:
        return False
    if any(word_paragraph_text_outgrows_seed(doc, value) for value in rule.params["relative_texts"] if norm_key(value)):
        return False
    corpus = norm_key(word_paragraph_text(paragraph, doc))
    primary = corpus.find(norm_key(rule.params["text"]))
    markers = [norm_key(value) for value in rule.params["relative_texts"]]
    marker_positions = [corpus.find(value) for value in markers if value]
    marker_positions = [position for position in marker_positions if position >= 0]
    if primary < 0 or not marker_positions:
        return False
    if rule.params["relation"] == "before":
        return any(primary < marker for marker in marker_positions)
    return any(primary > marker for marker in marker_positions)


def check_word_text_replacement(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Old text is absent and replacement text occurs the requested number of times.

    Word's Replace All rewrites every story, so the old text must be gone from
    the headers, footers and notes as well as from the body. The replacement
    is counted in the body, the text the task describes. When the replacement
    contains the old text (北京 to 北京市), the old text inside a replacement
    is part of it and is not left over (:func:`text_left_outside`).
    """
    old_text = rule.params["old_text"]
    new_text = rule.params["new_text"]
    if not old_text or not new_text:
        return False
    paragraphs = [
        word_paragraph_text(paragraph, doc) for paragraph in word_body_paragraphs(doc)
    ]
    if any(
        text_left_outside(text, old_text, new_text)
        for text in paragraphs + story_paragraph_texts(doc)
    ):
        return False
    count = sum(text.count(new_text) for text in paragraphs)
    return compare_number(
        count,
        rule.params["expected_count"],
        Compare(rule.params.get("count_comparison", Compare.EQUALS)),
        tolerance=0.0,
    )


def text_left_outside(text: str, old_text: str, new_text: str) -> bool:
    """Whether ``old_text`` occurs in ``text`` other than inside an occurrence of ``new_text``."""

    def starts(value: str) -> list[int]:
        found: list[int] = []
        position = text.find(value)
        while position >= 0:
            found.append(position)
            position = text.find(value, position + 1)
        return found

    spans = [(start, start + len(new_text)) for start in starts(new_text)]
    return any(
        not any(low <= start and start + len(old_text) <= high for low, high in spans)
        for start in starts(old_text)
    )


STORY_PART_KINDS = ("header", "footer", "footnotes", "endnotes")
"""The parts besides the body that hold document text, by relationship kind."""


def story_parts(doc: OpenXmlPackage) -> list[ET.Element]:
    """The header, footer and note parts the main document relates to."""
    return [
        root
        for kind in STORY_PART_KINDS
        for path in doc.related_part_paths("word/document.xml", kind)
        if (root := doc.xml(path)) is not None
    ]


def story_paragraph_texts(doc: OpenXmlPackage) -> list[str]:
    """Visible text of every paragraph in the header, footer and note parts."""
    return [
        word_paragraph_text(paragraph, doc)
        for root in story_parts(doc)
        for paragraph in word_effective_elements(root, {"p"})
        if paragraph.tag == qname(WORDPROCESSINGML_NS, "p")
    ]


class WordLink(NamedTuple):
    """Where one hyperlink goes: an external ``target`` ("" when it has none)
    and a bookmark ``anchor`` in the document ("" when it names none)."""

    target: str
    anchor: str


def body_links(doc: OpenXmlPackage) -> dict[ET.Element, WordLink]:
    """Each ``w:t`` and ``w:tab`` the body shows as part of a hyperlink, and where the link goes.

    A link is a ``w:hyperlink`` that goes somewhere -- a relationship the
    document states (its target is the link's) and/or a bookmark named in
    ``w:anchor`` -- or the result of a HYPERLINK field
    (:func:`word_field_result_elements`), whose target is the field's
    first argument and whose bookmark is its ``\\l`` switch's:
    ``HYPERLINK \\l "第一章"`` jumps inside the document and has no
    external target. A ``w:hyperlink`` going nowhere shows its text as
    plain text.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    if body is None:
        return {}
    pieces = {qname(WORDPROCESSINGML_NS, "t"), qname(WORDPROCESSINGML_NS, "tab")}
    relationships = doc.rels("word/document.xml")
    linked: dict[ET.Element, WordLink] = {}
    for link in word_effective_elements(body, {"hyperlink"}):
        relationship = relationships.get(ns_attr(link, REL_NS, "id", ""))
        anchor = ns_attr(link, WORDPROCESSINGML_NS, "anchor", "")
        if not relationship and not anchor:
            continue
        target = WordLink(str(relationship.get("target") or "") if relationship else "", anchor)
        for element in word_shown_descendants(link):
            if element.tag in pieces:
                linked.setdefault(element, target)
    for instruction, elements in word_field_result_elements(body):
        if word_field_name(instruction) != "HYPERLINK":
            continue
        arguments = word_field_arguments(instruction)
        target = WordLink(arguments[0] if arguments else "", word_field_switch_argument(instruction, "l") or "")
        for element in elements:
            if element.tag in pieces:
                linked.setdefault(element, target)
    return linked


def linked_segments(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    linked: Mapping[ET.Element, WordLink],
    listed: Collection[ET.Element] = (),
) -> list[tuple[list[str], list[WordLink | None]]]:
    """One paragraph's text as the keys of its characters, each with the link it sits in, in stretches.

    The paragraph's text is :func:`word_paragraph_text`'s, compared as a
    key (whitespace dropped, case folded); a character's link is where the
    hyperlink it sits in goes (:func:`body_links`), None when it sits in
    none. Text in ``listed``, a generated listing's entries
    (:func:`word_listing_entry_text`), is left out and ends a stretch.
    """
    segments: list[tuple[list[str], list[WordLink | None]]] = [([], [])]
    for element, text in word_shown_text_pieces(paragraph, doc, nested_paragraphs=False):
        if element in listed:
            if segments[-1][0]:
                segments.append(([], []))
            continue
        keys, targets = segments[-1]
        for character in text:
            for key in norm_key(character):
                keys.append(key)
                targets.append(linked.get(element))
    return segments


def linked_occurrences(
    doc: OpenXmlPackage,
    paragraph: ET.Element,
    wanted: str,
    linked: Mapping[ET.Element, WordLink],
    listed: Collection[ET.Element] = (),
) -> list[list[WordLink | None]]:
    """For each occurrence of the key ``wanted`` in one paragraph's text, the link of each of its characters.

    The text is read in stretches (:func:`linked_segments`), and no
    occurrence runs across the generated listing text in ``listed`` that
    ends one.
    """
    occurrences: list[list[WordLink | None]] = []
    for keys, targets in linked_segments(doc, paragraph, linked, listed):
        corpus = "".join(keys)
        position = corpus.find(wanted) if wanted else -1
        while position >= 0:
            occurrences.append(targets[position:position + len(wanted)])
            position = corpus.find(wanted, position + len(wanted))
    return occurrences


def link_phrase_outgrows_seed(doc: OpenXmlPackage, text: object) -> bool:
    """Whether the body holds ``text`` in more places than the seed did, read as the link rules read it.

    A link rule takes any occurrence of the text that sits in a link, so a
    copy the submission adds -- the phrase again in a 1 pt white linked run
    -- would carry the link while the phrase the document shows stays plain
    text. Where the phrase has more places than in the seed, its original
    disabled by a look-alike letter counted with them
    (:func:`~..rules_common.phrase_places_outgrow_seed`), which occurrence
    the task means is not settled. The places are the stretches
    :func:`linked_segments` reads in the body's paragraphs, a generated
    listing's entries left out: a table of contents updated by the task
    repeats the headings it lists, and is no place of their text.
    """

    def texts(package: OpenXmlPackage) -> list[str]:
        body = first_child(package.word_document(), "body", ns=WORDPROCESSINGML_NS)
        listed = word_listing_entry_text(body, package)
        return [
            "".join(keys)
            for paragraph in word_body_paragraphs(package)
            for keys, _targets in linked_segments(package, paragraph, {}, listed)
        ]

    return phrase_places_outgrow_seed(doc, text, texts)


def check_word_text_hyperlink(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected linked text points to the expected external URI.

    Links are judged by position: an occurrence of ``text`` is linked when
    every character of it sits in one link (:func:`linked_occurrences`), so
    a link elsewhere in the paragraph says nothing about it.
    ``occurrence`` counts the linked occurrences with an external target in
    document order. The target is compared whole with ``expected_uri``
    (:func:`~..rules_common.urls_match`): a longer host or another page of
    the site is another address. A link that also names a bookmark
    (``w:anchor``, or a HYPERLINK field's ``\\l``) goes to that place of the
    target, so ``expected_uri`` may name it with a ``#`` fragment too.

    ``expected_present`` false asks that the link was removed and the text
    kept: the text is still in the body and no character of any occurrence
    of it sits in a hyperlink of any kind. It fails when the text is gone,
    since deleting the text is not removing its link.

    A generated listing's entries (:func:`word_listing_entry_text`), such
    as a table-of-contents line jumping to the heading it lists, repeat
    text found elsewhere and are not occurrences of it in either case.
    Where the body holds the text in more places than the seed did, which
    occurrence is meant is not settled and both fail
    (:func:`link_phrase_outgrows_seed`).
    """
    present = rule.params.get("expected_present", True)
    if type(present) is not bool:
        return False
    wanted = norm_key(rule.params["text"])
    if not wanted or link_phrase_outgrows_seed(doc, rule.params["text"]):
        return False
    linked = body_links(doc)
    listed = word_listing_entry_text(
        first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS), doc
    )
    occurrences = [
        occurrence
        for paragraph in word_body_paragraphs(doc)
        for occurrence in linked_occurrences(doc, paragraph, wanted, linked, listed)
    ]
    if not present:
        return bool(occurrences) and not any(
            link is not None for occurrence in occurrences for link in occurrence
        )
    if not rule.params.get("expected_uri"):
        return False
    targets = [
        occurrence[0]
        for occurrence in occurrences
        if occurrence[0] is not None
        and occurrence[0].target
        and all(link == occurrence[0] for link in occurrence)
    ]
    occurrence = rule.params.get("occurrence", 1)
    if not 1 <= occurrence <= len(targets):
        return False
    link = targets[occurrence - 1]
    addresses = [link.target]
    if link.anchor:
        addresses.append(f"{link.target}#{link.anchor}")
    return any(urls_match(address, rule.params["expected_uri"]) for address in addresses)


WORD_SYMBOL_FONTS = frozenset(
    canonical_font(name)
    for name in ("Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Marlett", "MT Extra")
)
"""Fonts with a symbol encoding: their glyphs sit at codes 0x20-0xFF, which
Word also addresses in the private-use block F020-F0FF, so either code shows
the same glyph in them."""


def symbol_code(value: object) -> int | None:
    """A character code written as hex (``F0FC``, ``U+2605``, ``0x2605``), or None."""
    text = str(value or "").strip()
    text = re.sub(r"(?i)^(?:u\+|0x|&#x)", "", text).rstrip(";")
    if not re.fullmatch(r"[0-9A-Fa-f]{1,6}", text):
        return None
    code = int(text, 16)
    return code if 0 < code <= 0x10FFFF else None


def symbol_codes_match(actual: int, expected: int, font: str) -> bool:
    """Whether two character codes show the same glyph in ``font``.

    In a symbol-encoded font (:data:`WORD_SYMBOL_FONTS`) a code and the same
    code in the F0xx private-use block are one glyph; in any other font a
    code is the Unicode character it names.
    """
    if actual == expected:
        return True
    if canonical_font(font) not in WORD_SYMBOL_FONTS:
        return False

    def low_byte(code: int) -> int | None:
        if 0x20 <= code <= 0xFF:
            return code
        if 0xF020 <= code <= 0xF0FF:
            return code - 0xF000
        return None

    return low_byte(actual) is not None and low_byte(actual) == low_byte(expected)


def run_character_font(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
    character: str,
) -> str:
    """The font a run shows one of its characters in, or "" for whitespace.

    The character is drawn from the slot :func:`word_character_font_slot`
    gives it, which the run's ``w:hint`` moves, and from the complex-script
    slot in a run marked ``w:cs`` or ``w:rtl``, as
    :func:`word_run_font_slots` reads a run.
    """
    if word_run_toggle(doc, run, "cs", paragraph) or word_run_toggle(doc, run, "rtl", paragraph):
        slot = "" if character.isspace() else "cs"
    else:
        hint = next(
            (
                value
                for properties in word_run_property_sources(doc, run, paragraph)
                if (value := ns_attr(first_child(properties, "rFonts", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "hint"))
            ),
            "",
        )
        slot = word_character_font_slot(character, hint == "eastAsia")
    return word_run_font(doc, run, slot, paragraph) if slot else ""


def document_shows_symbol(doc: OpenXmlPackage, font: str, code: int) -> bool:
    """Whether the body shows the character ``code`` in the font ``font``.

    Insert > Symbol writes a ``w:sym`` naming its own font and code; typing
    or pasting the character writes it as text in a run whose font is the
    symbol font. Both show the same glyph, so both count, with the run's
    font resolved through its styles. A run hidden with ``w:vanish`` or
    deleted as a revision shows nothing, and a text box's paragraphs are
    read from the markup-compatibility choice Word takes, not its fallback.
    """
    for paragraph in word_body_paragraphs(doc):
        for run in word_paragraph_runs(paragraph):
            if word_run_toggle(doc, run, "vanish", paragraph):
                continue
            for symbol in child_elements(run, "sym", ns=WORDPROCESSINGML_NS):
                stated_font = ns_attr(symbol, WORDPROCESSINGML_NS, "font", "")
                stated = symbol_code(ns_attr(symbol, WORDPROCESSINGML_NS, "char", ""))
                if (
                    stated is not None
                    and compare_font(stated_font, font)
                    and symbol_codes_match(stated, code, font)
                ):
                    return True
            for character in set(word_run_display_text(run, symbols=False)):
                if symbol_codes_match(ord(character), code, font) and compare_font(
                    run_character_font(doc, run, paragraph, character), font
                ):
                    return True
    return False


def check_word_symbol_present(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The body shows an inserted symbol (插入符号), or no longer shows it.

    ``symbol_font`` is the font the symbol is drawn from (Wingdings,
    Symbol, Segoe UI Symbol ...) and ``char_code`` its character code in
    hex, as Word's Symbol dialog shows it (F0FC, 2605). Either encoding
    counts (:func:`document_shows_symbol`), and in a symbol-encoded font the
    F0xx form and the plain byte are the same glyph.
    """
    present = rule.params.get("expected_present", True)
    code = symbol_code(rule.params.get("char_code"))
    font = str(rule.params.get("symbol_font") or "")
    if type(present) is not bool or code is None or not canonical_font(font):
        return False
    return document_shows_symbol(doc, font, code) == present


def anchored_comments(doc: OpenXmlPackage) -> list[ET.Element]:
    """The comments Word shows: those the document text anchors.

    A comment is shown only when it sits in the comments part the main
    document relates to and a ``w:commentReference`` in the body or the
    notes names its id. A comment nothing refers to, and a comments part
    nothing relates to, show nothing.
    """
    referenced = {
        ns_attr(reference, WORDPROCESSINGML_NS, "id", "")
        for root in [doc.word_document(), *story_parts(doc)]
        for reference in descendants(root, "commentReference")
    }
    referenced.discard("")
    return [
        comment
        for path in doc.related_part_paths("word/document.xml", "comments")
        for comment in child_elements(doc.xml(path), "comment", ns=WORDPROCESSINGML_NS)
        if ns_attr(comment, WORDPROCESSINGML_NS, "id", "") in referenced
    ]


def check_word_comments_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The document shows, or does not show, a comment."""
    present = bool(anchored_comments(doc))
    return present == rule.params.get("expected_present", True)


BOOKMARK_NAME = re.compile(r"\S+")
"""A stored bookmark name LibreOffice and Word keep: any characters but
whitespace. Word's bookmark dialog offers only letters, digits and
underscores, but LibreOffice, where tasks are solved, names bookmarks
freely (``counterpoint-thesis``, ``1.2``) and saves them as written; it
saves a space as ``_``, which is the name Word allows."""
BOOKMARK_NAME_LENGTH = 40
"""The longest bookmark name Word keeps and LibreOffice saves to a .docx."""


def bookmark_name_valid(name: str) -> bool:
    """Whether a stored bookmark name is one LibreOffice and Word keep."""
    return len(name) <= BOOKMARK_NAME_LENGTH and BOOKMARK_NAME.fullmatch(name) is not None


def check_word_bookmark_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The main document carries a bookmark of one name.

    Word brackets a bookmark with a start and an end element and names it
    only on the start, so the name is read there. A stored name neither
    application keeps (:func:`bookmark_name_valid`), such as one with a
    space, is no bookmark; a task name with spaces is the name Word does
    allow, with the spaces written as underscores, which is also how
    LibreOffice saves such a name.
    """
    expected = str(rule.params.get("bookmark_name") or "")
    present = rule.params.get("expected_present", True)
    if not expected or type(present) is not bool:
        return False
    wanted = [expected, re.sub(r"\s+", "_", expected.strip())]
    names = document_bookmark_names(doc)
    return any(compare_text(name, value) for name in names for value in wanted) == present


def document_bookmark_names(doc: OpenXmlPackage) -> list[str]:
    """The names of the bookmarks the main document carries, as their ``w:bookmarkStart`` states them.

    A stored name neither application keeps (:func:`bookmark_name_valid`) is no bookmark.
    """
    return [
        name
        for start in descendants(doc.xml("word/document.xml"), "bookmarkStart")
        if bookmark_name_valid(name := ns_attr(start, WORDPROCESSINGML_NS, "name", ""))
    ]


def check_word_text_hyperlink_anchor(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected linked text jumps to a bookmark inside the document.

    An internal link states the bookmark it jumps to on the hyperlink itself
    (``w:anchor``) or as a HYPERLINK field's ``\\l`` switch rather than
    through a relationship (:func:`body_links`), which is why it is not
    found by ``word_text_hyperlink``: that rule reads external targets. A
    link with an external target as well goes to that place in the other
    file, not inside this one. An occurrence of ``text`` counts when every
    character of it sits in a link to that bookmark; without ``text`` any
    such link in the body does. Where the body holds ``text`` in more places
    than the seed did, which occurrence is meant is not settled
    (:func:`link_phrase_outgrows_seed`). The bookmark has to be there
    (:func:`document_bookmark_names`): a link to a name the document carries
    no bookmark of jumps nowhere. Word's ``_top``, the start of the
    document, needs none.
    """
    wanted = norm_key(rule.params.get("text") or "")
    expected = str(rule.params.get("expected_anchor") or "")
    if not expected or (wanted and link_phrase_outgrows_seed(doc, rule.params["text"])):
        return False
    if norm_key(expected) != "_top" and not any(compare_text(name, expected) for name in document_bookmark_names(doc)):
        return False
    linked = body_links(doc)

    def jumps(link: WordLink | None) -> bool:
        return link is not None and not link.target and compare_text(link.anchor, expected)

    if not wanted:
        return any(jumps(link) for link in linked.values())
    return any(
        all(jumps(link) for link in occurrence)
        for paragraph in word_body_paragraphs(doc)
        for occurrence in linked_occurrences(doc, paragraph, wanted, linked)
    )


def check_word_document_protection(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The document restricts editing to one kind of change.

    ``w:documentProtection`` states both what is still allowed and whether
    the restriction is enforced; a protection stored without enforcement is
    a setting Word ignores, so both are read.
    """
    expected = str(rule.params.get("expected_edit") or "")
    if expected not in DOCUMENT_PROTECTION_EDITS:
        return False
    protection = first_child(doc.xml("word/settings.xml"), "documentProtection")
    if protection is None:
        return False
    if not word_property_on_attribute(protection, "enforcement"):
        return False
    return ns_attr(protection, WORDPROCESSINGML_NS, "edit", "") == expected


def check_word_track_revisions_enabled(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Revision tracking is switched on for the document.

    The switch is a document setting rather than a revision: a document can
    have it on and carry no changes yet, and one can carry changes with it
    switched back off, so this is asked apart from ``word_revision_present``.
    """
    expected = rule.params.get("expected_enabled", True)
    if type(expected) is not bool:
        return False
    settings = doc.xml("word/settings.xml")
    return word_property_on(first_child(settings, "trackRevisions")) == expected


def check_word_comment_text(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A comment on the document says something, was left by someone, on some text.

    A comment carries its own author, unlike a PowerPoint comment, so no
    author list has to be resolved. ``anchor_text`` is text the comment is
    attached to: the document text Word highlights for it, which runs from
    its ``w:commentRangeStart`` to its ``w:commentRangeEnd``
    (:func:`comment_anchors`). The range has to contain the text and be no
    longer than the paragraph, or run of adjacent paragraphs, of the range
    that holds it (:func:`anchor_fits`), so a comment spread over the whole
    document is not a comment on one phrase. A comment inserted at a point,
    with no range, is attached to no text. Where the document holds
    ``anchor_text`` in more places than the seed did -- a copy in 1 pt white
    type, commented on, beside the phrase the task means -- which one the
    comment has to be on is not settled (:func:`anchor_phrase_outgrows_seed`).
    """
    expected_text = str(rule.params.get("expected_text") or "")
    expected_author = str(rule.params.get("expected_author") or "")
    anchor_text = str(rule.params.get("anchor_text") or "")
    if not expected_text and not expected_author and not anchor_text:
        return False
    if anchor_text and anchor_phrase_outgrows_seed(doc, anchor_text):
        return False
    anchors = comment_anchors(doc) if anchor_text else {}
    return any(
        (
            not expected_text
            or compare_text(word_element_display_text(comment, doc), expected_text, Compare.CONTAINS)
        )
        and (
            not expected_author
            or compare_text(
                ns_attr(comment, WORDPROCESSINGML_NS, "author", ""),
                expected_author,
            )
        )
        and (
            not anchor_text
            or anchor_fits(anchors.get(ns_attr(comment, WORDPROCESSINGML_NS, "id", "")), anchor_text)
        )
        for comment in anchored_comments(doc)
    )


def anchor_phrase_outgrows_seed(doc: OpenXmlPackage, text: object) -> bool:
    """Whether the paragraphs comments can be on hold ``text`` in more places than the seed's did.

    The paragraphs are the body's and the header, footer and note parts'
    (:func:`story_paragraph_texts`), read as :func:`word_paragraph_text`
    reads them, compared by :func:`~..rules_common.phrase_places_outgrow_seed`.
    """
    return phrase_places_outgrow_seed(
        doc,
        text,
        lambda package: [word_paragraph_text(paragraph, package) for paragraph in word_body_paragraphs(package)]
        + story_paragraph_texts(package),
    )


class CommentAnchor(NamedTuple):
    """What one comment's range covers: its shown text and the paragraphs it touches, in order."""

    text: str
    paragraphs: list[str]


def anchor_fits(anchor: CommentAnchor | None, anchor_text: str) -> bool:
    """Whether a comment's range is on ``anchor_text``: it contains the text, and
    its text is no longer than the shortest run of adjacent paragraphs it
    touches whose text holds ``anchor_text``, all compared as keys."""
    wanted = norm_key(anchor_text)
    if anchor is None or not wanted or wanted not in norm_key(anchor.text):
        return False
    keys = [norm_key(text) for text in anchor.paragraphs]
    holding = [
        sum(len(key) for key in keys[start:end])
        for start in range(len(keys))
        for end in range(start + 1, len(keys) + 1)
        if wanted in "".join(keys[start:end])
    ]
    return bool(holding) and len(norm_key(anchor.text)) <= min(holding)


def comment_anchors(doc: OpenXmlPackage) -> dict[str, CommentAnchor]:
    """The text each comment's range covers, and the paragraphs it touches, by comment id.

    A range runs, in document order, from a ``w:commentRangeStart`` to the
    ``w:commentRangeEnd`` of the same ``w:id`` and may span paragraphs and
    overlap other ranges. It is read in the body and the notes, where
    comment references are, and holds visible text only: the markup Word
    shows is read (:func:`word_shown_children`), field instructions are not
    ``w:t``, and a run hidden with ``w:vanish`` (directly or through its
    styles) is not shown.
    """
    start_tag = qname(WORDPROCESSINGML_NS, "commentRangeStart")
    end_tag = qname(WORDPROCESSINGML_NS, "commentRangeEnd")
    text_tag = qname(WORDPROCESSINGML_NS, "t")
    tab_tag = qname(WORDPROCESSINGML_NS, "tab")
    paragraph_tag = qname(WORDPROCESSINGML_NS, "p")
    run_tag = qname(WORDPROCESSINGML_NS, "r")
    texts: dict[str, list[str]] = {}
    touched: dict[str, list[ET.Element]] = {}
    for root in [doc.word_document(), *story_parts(doc)]:
        if root is None:
            continue
        parents = {child: parent for parent in root.iter() for child in parent}
        open_ids: list[str] = []
        for element in word_shown_descendants(root):
            if element.tag == start_tag:
                comment_id = ns_attr(element, WORDPROCESSINGML_NS, "id", "")
                texts.setdefault(comment_id, [])
                touched.setdefault(comment_id, [])
                open_ids.append(comment_id)
            elif element.tag == end_tag:
                comment_id = ns_attr(element, WORDPROCESSINGML_NS, "id", "")
                if comment_id in open_ids:
                    open_ids.remove(comment_id)
            elif open_ids and element.tag == paragraph_tag:
                for comment_id in open_ids:
                    texts[comment_id].append("\n")
            elif open_ids and element.tag in (text_tag, tab_tag):
                run = parents.get(element)
                paragraph = parents.get(run) if run is not None else None
                while paragraph is not None and paragraph.tag != paragraph_tag:
                    paragraph = parents.get(paragraph)
                if run is not None and run.tag == run_tag and word_run_toggle(doc, run, "vanish", paragraph):
                    continue
                piece = (element.text or "") if element.tag == text_tag else "\t"
                for comment_id in open_ids:
                    texts[comment_id].append(piece)
                    if paragraph is not None and not any(item is paragraph for item in touched[comment_id]):
                        touched[comment_id].append(paragraph)
    return {
        comment_id: CommentAnchor(
            "".join(pieces), [word_paragraph_text(paragraph, doc) for paragraph in touched[comment_id]]
        )
        for comment_id, pieces in texts.items()
    }


def word_property_on_attribute(element: ET.Element | None, name: str) -> bool:
    """Whether one on/off Word attribute is set."""
    return element is not None and ns_attr(
        element, WORDPROCESSINGML_NS, name, ""
    ).lower() in ("1", "true", "on")


DOCUMENT_PROTECTION_EDITS = (
    "readOnly",
    "comments",
    "trackedChanges",
    "forms",
)
"""What editing a protected document still allows, as ``w:documentProtection@edit``
spells it: nothing, comments only, tracked changes only, or form fields only."""


REVISION_INSERTIONS = ("ins", "moveTo", "cellIns")
REVISION_DELETIONS = ("del", "moveFrom", "cellDel")
REVISION_FORMATTING = (
    "rPrChange",
    "pPrChange",
    "sectPrChange",
    "numberingChange",
    "tblPrChange",
    "tblPrExChange",
    "tblGridChange",
    "trPrChange",
    "tcPrChange",
    "cellMerge",
)

REVISION_ELEMENTS = {
    "insertion": REVISION_INSERTIONS,
    "deletion": REVISION_DELETIONS,
    "formatting": REVISION_FORMATTING,
    "any": REVISION_INSERTIONS + REVISION_DELETIONS + REVISION_FORMATTING,
}
"""The tracked change each revision kind is recorded as.

Word marks an insertion and a deletion by wrapping the text, and a formatting
change by storing the properties the author replaced, so the three kinds are
different elements rather than one element with a kind attribute. A tracked
move is both: its new place is an insertion (``w:moveTo``) and its old place
a deletion (``w:moveFrom``). A table cell inserted or deleted is marked on the
cell (``w:cellIns``, ``w:cellDel``), and cells merged (``w:cellMerge``), like
a changed section, list, grid or table exception, store what they replaced.
"""

REVISION_WRAPPERS = frozenset({"ins", "del", "moveTo", "moveFrom"})
"""The revision elements that wrap the runs they insert, delete or move."""

REVISION_MARKED_PROPERTIES = frozenset({"numPr", "trPr", "tcPr"})
"""The properties an empty insertion or deletion marks the owner of as
inserted or deleted: a list number, a table row, a table cell. A paragraph
mark is marked the same way in the ``w:rPr`` of its ``w:pPr``."""


def tracked_changes(doc: OpenXmlPackage, names: tuple[str, ...]) -> list[ET.Element]:
    """The main document's revision elements of ``names`` that are changes Word lists.

    A formatting change and a cell mark are one wherever they stand. An
    insertion, deletion or move (:data:`REVISION_WRAPPERS`) is one when a
    run in it holds something besides its properties -- text, deleted
    text, a tab, a drawing, math -- since an empty wrapper changes nothing,
    and when it stands, empty, in a paragraph mark's, list number's, row's
    or cell's properties (:data:`REVISION_MARKED_PROPERTIES`): that marks
    the owner inserted or deleted, which is how Word and LibreOffice save
    an added or removed paragraph.
    """
    root = doc.xml("word/document.xml")
    if root is None:
        return []
    wanted = frozenset(names)
    changes: list[ET.Element] = []
    for grandparent in root.iter():
        for parent in grandparent:
            for change in parent:
                name = local_name(change.tag)
                if name not in wanted:
                    continue
                parent_name = local_name(parent.tag)
                if (
                    name not in REVISION_WRAPPERS
                    or parent_name in REVISION_MARKED_PROPERTIES
                    or (parent_name == "rPr" and local_name(grandparent.tag) == "pPr")
                    or any(
                        local_name(child.tag) != "rPr"
                        for run in descendants(change, "r")
                        for child in run
                    )
                ):
                    changes.append(change)
    return changes


def check_word_revision_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The main document carries tracked changes of one kind.

    A revision is not visible text: accepting the changes removes the markup
    while leaving the wording, so a task asking for the revisions to be
    accepted asks for none of these elements rather than for particular text.
    """
    names = REVISION_ELEMENTS.get(str(rule.params.get("revision_kind") or "any"))
    expected = rule.params.get("expected_present", True)
    if names is None or type(expected) is not bool:
        return False
    return bool(tracked_changes(doc, names)) == expected


DOCUMENT_BREAK_KINDS = ("any", "page", "column", "textWrapping")
"""The explicit breaks a task names, as ``w:br@w:type`` spells them."""


def check_word_revision_author(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A tracked change in the main document was left by one person.

    Every revision element records who made it and when, so the author is
    read off the change itself rather than through a list the way a
    PowerPoint comment's is.
    """
    expected = str(rule.params.get("expected_author") or "")
    names = REVISION_ELEMENTS.get(
        stated_choice(rule.params.get("revision_kind"), tuple(REVISION_ELEMENTS), "any")
    )
    if not expected or names is None:
        return False
    return any(
        compare_text(ns_attr(change, WORDPROCESSINGML_NS, "author", ""), expected)
        for change in tracked_changes(doc, names)
    )


def check_word_numbering_multi_level_type(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A list the body numbers is single-level or multi-level.

    What a reader sees is how the body uses the list: a list numbered only
    at its first level shows one level, and one numbered deeper shows
    several. ``w:multiLevelType`` is a hint for Word's user interface that
    LibreOffice never writes and neither application lets limit the levels
    shown, so the type is read from the list's use alone
    (:func:`list_use_type`). A list Word marks ``multilevel``,
    ``hybridMultilevel`` or ``singleLevel`` answers ``multilevel`` when the
    body numbers it below its first level, and ``singleLevel`` when it does
    not.

    ``text`` names the list: the one numbering the first body paragraph whose
    text contains it. A ``text`` that no numbered paragraph contains selects
    nothing, so both types fail, and so does one the body shows in more
    places than the seed did (:func:`~..rules_common.phrase_places_outgrow_seed`):
    a numbered copy put first would name its own list. Without ``text`` any
    list the body numbers answers.
    """
    accepted = LIST_DEPTHS.get(str(rule.params.get("expected_type") or ""))
    if not accepted:
        return False
    uses = numbering_uses(doc)
    if "text" in rule.params:
        if phrase_places_outgrow_seed(doc, rule.params["text"], body_text_segments):
            return False
        owners = {paragraph: definition for definition, used in uses.items() for paragraph, _level in used}
        selected = next(
            (
                owners[paragraph]
                for paragraph in word_paragraphs_containing(doc, rule.params["text"])
                if paragraph in owners
            ),
            None,
        )
        if selected is None:
            return False
        uses = {selected: uses[selected]}
    return any(list_use_type([level for _paragraph, level in used]) in accepted for used in uses.values())


def numbering_uses(doc: OpenXmlPackage) -> dict[ET.Element, list[tuple[ET.Element, ET.Element]]]:
    """Each abstract numbering the body's paragraphs use, with its uses.

    A use is one body paragraph and the numbering level that numbers it,
    through the paragraph's own or its style's ``w:numPr``. A level a list
    instance overrides (``w:lvlOverride``) still belongs to the abstract
    numbering the instance binds.
    """
    numbering = doc.xml("word/numbering.xml")
    if numbering is None:
        return {}
    parents = {child: parent for parent in numbering.iter() for child in parent}
    abstracts = {
        ns_attr(definition, WORDPROCESSINGML_NS, "abstractNumId", ""): definition
        for definition in child_elements(numbering, "abstractNum", ns=WORDPROCESSINGML_NS)
    }
    uses: dict[ET.Element, list[tuple[ET.Element, ET.Element]]] = {}
    for paragraph in word_body_paragraphs(doc):
        level = word_paragraph_numbering_level(doc, paragraph)
        owner = parents.get(level) if level is not None else None
        if owner is not None and owner.tag == qname(WORDPROCESSINGML_NS, "lvlOverride"):
            instance = parents.get(owner)
            owner = abstracts.get(
                ns_attr(
                    first_child(instance, "abstractNumId", ns=WORDPROCESSINGML_NS),
                    WORDPROCESSINGML_NS,
                    "val",
                    "",
                )
            )
        if level is not None and owner is not None:
            uses.setdefault(owner, []).append((paragraph, level))
    return uses


def numbering_use_types(doc: OpenXmlPackage) -> set[str]:
    """The list type of each abstract numbering the body's paragraphs use."""
    return {list_use_type([level for _paragraph, level in used]) for used in numbering_uses(doc).values()}


def list_use_type(levels: list[ET.Element]) -> str:
    """The list type one abstract numbering shows at the levels the body uses.

    A list used at a level below the first is multi-level: ``multilevel``
    when a deeper level's number text carries a parent level's number
    (``%1.%2``), otherwise ``hybridMultilevel``, each level numbered on its
    own. A list used only at its first level is ``singleLevel``. A stated
    ``w:multiLevelType`` is not read: ECMA-376 makes it a hint for the user
    interface that must not limit the levels a list uses, and Word and
    LibreOffice number a paragraph at a deeper level of a list marked
    ``singleLevel`` by that level's definition.
    """
    deeper = [level for level in levels if level_depth(level) >= 1]
    if not deeper:
        return "singleLevel"
    nested = any(
        re.search(rf"%[1-{min(level_depth(level), 9)}](?!\d)", level_text(level))
        for level in deeper
    )
    return "multilevel" if nested else "hybridMultilevel"


def level_depth(level: ET.Element) -> int:
    """The zero-based depth ``w:ilvl`` gives one numbering level."""
    return xsd_unsigned_int_value(ns_attr(level, WORDPROCESSINGML_NS, "ilvl", "")) or 0


def level_text(level: ET.Element) -> str:
    """The number text one numbering level writes, such as ``%1.%2``."""
    return ns_attr(first_child(level, "lvlText", ns=WORDPROCESSINGML_NS), WORDPROCESSINGML_NS, "val", "")


def bound_abstract_numberings(doc: OpenXmlPackage) -> list[ET.Element]:
    """The abstract numbering definitions some ``w:num`` list instance binds.

    An abstract definition no list instance names numbers nothing, so it
    cannot answer for the list a task describes.
    """
    numbering = doc.xml("word/numbering.xml")
    bound = {
        ns_attr(
            first_child(instance, "abstractNumId", ns=WORDPROCESSINGML_NS),
            WORDPROCESSINGML_NS,
            "val",
            "",
        )
        for instance in child_elements(numbering, "num", ns=WORDPROCESSINGML_NS)
    }
    bound.discard("")
    return [
        definition
        for definition in child_elements(numbering, "abstractNum", ns=WORDPROCESSINGML_NS)
        if ns_attr(definition, WORDPROCESSINGML_NS, "abstractNumId", "") in bound
    ]


LIST_DEPTHS = {"singleLevel": {"singleLevel"}, "multilevel": {"multilevel", "hybridMultilevel"}}
"""The list types each depth a task can ask for is written as."""


class DocumentBreaks(NamedTuple):
    """The explicit breaks of one kind in the main document, by who shows them."""

    shown: list[ET.Element]
    """The breaks Word and LibreOffice both show."""
    disputed: list[ET.Element]
    """The breaks one of them shows and the other does not."""


def word_document_breaks(doc: OpenXmlPackage, kind: str) -> DocumentBreaks:
    """Every explicit break of one kind in the main document's markup Word shows.

    A ``w:br`` is the kind its ``w:type`` names (``textWrapping`` when the
    type is unstated). A ``w:cr`` is a carriage return, which Word shows as a
    text-wrapping line break and LibreOffice rewrites as a ``w:br``. A
    paragraph set to start on a new page (``w:pageBreakBefore``) is a page
    break too, which is how Word's "page break before" option and some
    inserted page breaks are written; the option is resolved through the
    paragraph's property sources (:func:`word_paragraph_property_sources`),
    so one set on a paragraph style breaks before every paragraph of that
    style; the document's first paragraph already starts a page, so the
    option breaks nothing there. A break in a tracked deletion no longer
    breaks anything
    (:func:`word_effective_elements`). Where the break sits decides whether
    it is shown (:func:`break_shown`).
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    parents = {child: parent for parent in body.iter() for child in parent} if body is not None else {}
    breaks = DocumentBreaks([], [])
    first_paragraph: ET.Element | None = None
    for element in word_effective_elements(body, {"br", "cr", "p"}):
        if element.tag == qname(WORDPROCESSINGML_NS, "br"):
            element_kind = ns_attr(element, WORDPROCESSINGML_NS, "type", "textWrapping")
        elif element.tag == qname(WORDPROCESSINGML_NS, "cr"):
            element_kind = "textWrapping"
        elif element.tag == qname(WORDPROCESSINGML_NS, "p"):
            if first_paragraph is None:
                # The document's first paragraph already starts a page.
                first_paragraph = element
                continue
            if not word_property_on(
                word_resolved_element(word_paragraph_property_sources(doc, element), "pageBreakBefore")
            ):
                continue
            element_kind = "page"
        else:
            continue
        if kind != "any" and element_kind != kind:
            continue
        shown = break_shown(element, element_kind, parents)
        if shown:
            breaks.shown.append(element)
        elif shown is None:
            breaks.disputed.append(element)
    return breaks


def break_shown(
    element: ET.Element,
    kind: str,
    parents: Mapping[ET.Element, ET.Element],
) -> bool | None:
    """Whether Word and LibreOffice show one break: True when both do, False
    when neither does, None when only one does.

    A text-wrapping break is a line break wherever it sits, and every break
    in the body's own paragraphs is shown. A text box never breaks a page: a
    paragraph in one set to break before a page breaks nothing, while a page
    or column break in one is dropped by Word and carried out to the body by
    LibreOffice. In a table cell a page break is dropped by both, while
    LibreOffice starts a new page at a column break, which Word does not
    document doing. "Page break before" on a paragraph in a table
    moves its whole row to a new page in Word; LibreOffice honours it only on
    the first paragraph of the first cell of a table's first row, where Word
    too starts the table on a new page, so that one paragraph is shown and
    any other in a table is disputed.
    """
    if kind == "textWrapping":
        return True
    paragraph_break = element.tag == qname(WORDPROCESSINGML_NS, "p")
    cell: ET.Element | None = None
    ancestor = parents.get(element)
    while ancestor is not None:
        if ancestor.tag == qname(WORDPROCESSINGML_NS, "txbxContent"):
            return False if paragraph_break else None
        if cell is None and ancestor.tag == qname(WORDPROCESSINGML_NS, "tc"):
            cell = ancestor
        ancestor = parents.get(ancestor)
    if cell is None:
        return True
    if not paragraph_break:
        return False if kind == "page" else None
    return True if table_opening_paragraph(element, cell, parents) else None


def check_word_document_break(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """The main document gained the requested explicit break kind.

    A ``w:br`` of the kind, a ``w:cr`` for a text-wrapping break, or a
    paragraph set, directly or by its style, to break before a page
    (:func:`word_document_breaks`), is the break, counted only where Word and
    LibreOffice both show it. Given the seed, the asked break has to be new:
    the submission must show more of the kind than the seed did, so a break
    the file already carried, or one a resave merely rewrote, scores nothing.
    A page or column break next to one already there -- a "page break before"
    beside a trailing page break, or a second break in the same paragraph --
    starts no new page and LibreOffice merges the two, so coincident breaks
    count once (:func:`coincident_break_count`): adding one beside an existing
    break is not a new break.
    Without the seed only presence is read, which is what a task that supplies
    no original falls back to. ``expected_present`` false asks instead that the
    kind is absent altogether: neither application may show one, so a break
    only one of them shows fails it as it fails the presence.
    """
    kind = stated_choice(rule.params.get("break_kind"), DOCUMENT_BREAK_KINDS, "any")
    if not kind:
        return False
    breaks = word_document_breaks(doc, kind)
    if not rule.params.get("expected_present", True):
        return not breaks.shown and not breaks.disputed
    seed = context.seed_document() if context is not None else None
    if seed is None:
        return bool(breaks.shown)
    return coincident_break_count(doc, breaks.shown) > coincident_break_count(
        seed, word_document_breaks(seed, kind).shown
    )


# ---------------------------------------------------------------------------
# Content controls and document structures
# ---------------------------------------------------------------------------


def control_properties(control: ET.Element) -> ET.Element | None:
    """The ``w:sdtPr`` of one content control."""
    return first_child(control, "sdtPr", ns=WORDPROCESSINGML_NS)


def control_shown_text(doc: OpenXmlPackage, control: ET.Element) -> str:
    """The text one content control shows in the document."""
    return word_element_display_text(first_child(control, "sdtContent", ns=WORDPROCESSINGML_NS), doc)


WORD_COVER_PAGE_GALLERY = "cover pages"
"""The building-block gallery Word's Insert > Cover Page inserts from."""


WORD_BLOCK_ITEMS = frozenset(qname(WORDPROCESSINGML_NS, name) for name in ("p", "tbl", "sdt"))
"""The block items a cover page can be: a paragraph, a table or a block content control."""


def cover_page_control(doc: OpenXmlPackage) -> ET.Element | None:
    """The body's cover page: its first block item, when that is a Cover Pages content control.

    Word inserts a cover page as a block content control whose
    ``w:docPartObj/w:docPartGallery`` is ``Cover Pages``, always at the
    start of the document, and finds the cover page to remove or replace
    by it. A control of that gallery anywhere else -- further down the
    body, or inside a paragraph -- is not the document's cover page.
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    first = next((child for child in child_elements(body) if child.tag in WORD_BLOCK_ITEMS), None)
    if first is None or first.tag != qname(WORDPROCESSINGML_NS, "sdt"):
        return None
    gallery = first_child(
        first_child(control_properties(first), "docPartObj", ns=WORDPROCESSINGML_NS),
        "docPartGallery",
        ns=WORDPROCESSINGML_NS,
    )
    if norm_key(ns_attr(gallery, WORDPROCESSINGML_NS, "val", "")) != norm_key(WORD_COVER_PAGE_GALLERY):
        return None
    return first


def cover_page_shows_something(doc: OpenXmlPackage, control: ET.Element) -> bool:
    """Whether a cover page control still makes a page: it shows text or a drawing,
    or it holds a page break (``w:br w:type="page"``), a section break
    (``w:sectPr``) or a paragraph set to start on a new page
    (``w:pageBreakBefore``), any of which leaves at least a blank page."""
    content = first_child(control, "sdtContent", ns=WORDPROCESSINGML_NS)
    if norm_key(control_shown_text(doc, control)) or word_effective_elements(content, {"drawing", "pict"}):
        return True
    for element in word_effective_elements(content, {"br", "sectPr", "pageBreakBefore"}):
        if element.tag == qname(WORDPROCESSINGML_NS, "br"):
            if ns_attr(element, WORDPROCESSINGML_NS, "type", "") == "page":
                return True
        elif element.tag == qname(WORDPROCESSINGML_NS, "sectPr"):
            return True
        elif element.tag == qname(WORDPROCESSINGML_NS, "pageBreakBefore") and word_property_on(element):
            return True
    return False


def check_word_cover_page(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """The document has a cover page (封面), or no longer has one.

    The cover page is :func:`cover_page_control`'s: a block content control
    of the ``Cover Pages`` gallery that is the body's first block item. It
    counts while it still makes a page (:func:`cover_page_shows_something`),
    so emptying its text but leaving its page break or section break is not
    removing it. LibreOffice keeps the control when it saves.
    """
    present = rule.params.get("expected_present", True)
    if type(present) is not bool:
        return False
    control = cover_page_control(doc)
    found = control is not None and cover_page_shows_something(doc, control)
    return found == present


def check_word_table_of_contents(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The document shows a table of contents, optionally with one entry text in it.

    Entries are the lines of a TOC field's result, the entries Word last
    generated: a TOC field that was inserted but never updated shows none,
    whatever headings the body holds, so it is no table of contents on the
    page and answers no entry. A table of figures is a TOC field too and
    does not count (:func:`contents_instruction`).
    """
    entries = [
        line
        for instruction, result in element_field_results(doc.word_document())
        if contents_instruction(instruction)
        for line in result.split("\n")
        if norm_key(line)
    ]
    expected = norm_key(rule.params.get("expected_text", ""))
    if not expected:
        return bool(entries)
    return any(expected in norm_key(line) for line in entries)


FIELD_RESULT_PIECES = {
    qname(WORDPROCESSINGML_NS, "t"): None,
    qname(WORDPROCESSINGML_NS, "tab"): "\t",
    qname(WORDPROCESSINGML_NS, "p"): "\n",
}
"""The elements a field's result is read from, and the text a tab or a
paragraph boundary stands for in it (a ``w:t`` stands for its own text)."""


def element_field_results(root: ET.Element | None) -> list[tuple[str, str]]:
    """Each field below ``root`` as its instruction and the result text it shows
    (:func:`element_field_result_elements`), paragraphs joined by a newline."""
    return [
        (
            instruction,
            "".join(
                piece if (piece := FIELD_RESULT_PIECES[element.tag]) is not None else element.text or ""
                for element in elements
            ),
        )
        for instruction, elements in word_field_result_elements(root)
    ]


# Reference fields
#
# A table of contents, a caption's number and a cross-reference are all one
# field instruction, and what a task dictates is usually one switch of it
# rather than the whole instruction. word_field_code can only ask whether a
# substring occurs, which cannot tell \\o "1-3" from \\o "1-30" and breaks when
# the switches are written in another order; these read the parsed switch.


def named_field_instructions(doc: OpenXmlPackage, name: str) -> list[str]:
    """Every instruction of one named field in the body, headers, footers and notes.

    Only fields :func:`element_field_results` reads count: a simple field,
    or a complex field whose characters and instruction are run content.
    """
    wanted = str(name or "").strip().upper()
    return [
        instruction
        for root in [doc.word_document(), *story_parts(doc)]
        for instruction, _result in element_field_results(root)
        if wanted and word_field_name(instruction) == wanted
    ]


def contents_instruction(instruction: str) -> bool:
    """Whether a field instruction builds a table of contents.

    Word's table of figures is a TOC field as well: it collects the captions
    of one label (``\\c "图"``, or ``\\a`` for captions without their
    label and number) or the TC entries of one identifier other than the
    contents' own ``C`` (``\\f F``). A bare ``\\f``, the contents'
    "table entry fields" option, collects the ``C`` entries into the contents.
    """
    if word_field_name(instruction) != "TOC":
        return False
    if word_field_switch_argument(instruction, "c") is not None:
        return False
    if word_field_switch_argument(instruction, "a") is not None:
        return False
    identifier = word_field_switch_argument(instruction, "f")
    return identifier is None or norm_key(identifier) in ("", "c")


def toc_instructions(doc: OpenXmlPackage) -> list[str]:
    """Every table-of-contents instruction in the document (:func:`contents_instruction`)."""
    return [
        instruction
        for instruction in named_field_instructions(doc, "TOC")
        if contents_instruction(instruction)
    ]


def check_word_toc_levels(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """Which heading levels a table of contents collects.

    This is the "show levels" spinner, stored as the ``\\o`` switch's range.
    A TOC stating no ``\\o`` at all collects whatever the styles say and
    names no range, so it answers nothing rather than answering 1-9.
    """
    expected = word_level_range(rule.params.get("expected_levels"))
    if expected is None:
        return False
    return any(
        word_level_range(word_field_switch_argument(instruction, "o")) == expected
        for instruction in toc_instructions(doc)
    )


def check_word_toc_from_style(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """That a table of contents is built from a named style, at a named level.

    A contents built from anything other than the built-in headings states
    each style and the level it counts as in the ``\\t`` switch, written as
    one comma-separated list: ``\\t "附录标题,1,图表标题,2"``; Word in a
    locale whose list separator is the semicolon writes ``;`` instead, which
    LibreOffice reads alike (and saves as a comma). Naming
    ``expected_level`` asks for that style to sit at that level; omitting it
    asks only that the style is collected at all. A level that is not a
    whole number from 1 to 9, the levels a contents has, is one the rule
    cannot read, and it fails rather than asking for no level.
    """
    expected_style = norm_key(rule.params.get("expected_style"))
    expected_level = rule.integer("expected_level", minimum=1)
    level_stated = rule.params.get("expected_level") is not None
    if not expected_style or (level_stated and (expected_level is None or expected_level > 9)):
        return False
    for instruction in toc_instructions(doc):
        argument = word_field_switch_argument(instruction, "t")
        if not argument:
            continue
        separator = ";" if ";" in argument and "," not in argument else ","
        parts = [part.strip() for part in argument.split(separator)]
        for index in range(0, len(parts) - 1, 2):
            if norm_key(parts[index]) != expected_style:
                continue
            if expected_level is None:
                return True
            level = xsd_unsigned_int_value(parts[index + 1])
            if level == expected_level:
                return True
    return False


CASED_FORMAT_ARGUMENTS = frozenset({"roman", "alphabetic"})
"""The ``\\*`` number formats whose spelling is the output's case:
``ROMAN`` numbers I, II and ``roman`` i, ii; ``ALPHABETIC`` letters A, B and
``alphabetic`` a, b. LibreOffice reads only these two spellings of each, so
another one (``Roman``) is not compared as either."""


def field_switch_argument_matches(switch: str, actual: str, expected: str) -> bool:
    """Whether one switch argument of an instruction is the one a task states.

    A switch stated with no argument asks only that the switch is there. The
    pictures of ``\\@`` and ``\\#`` are compared as written, since their
    letters are the output (``M`` the month, ``m`` the minute), a date
    picture as the codes and literal text it shows
    (:func:`date_picture_items`). A ``\\*`` format in
    :data:`CASED_FORMAT_ARGUMENTS` is compared with its case; every other
    argument is a keyword, compared with case and whitespace ignored.
    """
    if not expected.strip():
        return True
    if switch == "@":
        return date_picture_items(actual.strip()) == date_picture_items(expected.strip())
    if switch == "#" or (switch == "*" and norm_key(expected) in CASED_FORMAT_ARGUMENTS):
        return actual.strip() == expected.strip()
    return norm_key(actual) == norm_key(expected)


DATE_PICTURE_CODES = frozenset("MdDyYhHmsS")
"""The letters a date-time picture repeats to show one date or time part."""


def date_picture_items(picture: str) -> list[tuple[str, str]]:
    """A date-time picture as the codes and literal text it shows, in order.

    A run of one code letter is one code (``MMMM``), ``AM/PM`` and ``am/pm``
    are codes, text in single quotes and a character after a backslash are
    literal, and so is every other character. Adjacent literal text is
    joined, so quoting a literal that needs no quotes changes nothing.
    """
    items: list[tuple[str, str]] = []
    literal: list[str] = []

    def flush() -> None:
        if literal:
            items.append(("literal", "".join(literal)))
            literal.clear()

    index = 0
    while index < len(picture):
        char = picture[index]
        if char == "'":
            end = picture.find("'", index + 1)
            end = len(picture) if end < 0 else end
            literal.append(picture[index + 1:end])
            index = end + 1
        elif char == "\\" and index + 1 < len(picture):
            literal.append(picture[index + 1])
            index += 2
        elif picture[index:index + 5].upper() == "AM/PM":
            flush()
            items.append(("code", picture[index:index + 5]))
            index += 5
        elif char in DATE_PICTURE_CODES:
            end = index
            while end < len(picture) and picture[end] == char:
                end += 1
            flush()
            items.append(("code", picture[index:end]))
            index = end
        else:
            literal.append(char)
            index += 1
    flush()
    return items


FIELD_TEXT_FORMATS = frozenset({"mergeformat", "charformat", "caps", "firstcap", "lower", "upper"})
"""The ``\\*`` arguments that format a field's result as text rather than
naming the number format it is written in."""


def field_number_formats(instruction: str) -> list[str]:
    """The number formats a field's ``\\*`` switches name, ``ARABIC`` when they name none.

    A ``\\*`` argument other than a text format (:data:`FIELD_TEXT_FORMATS`)
    names the number format. A field naming none -- no ``\\*`` switch, or only
    ``\\* MERGEFORMAT``, which Word's Insert Field writes by default -- shows
    its number in Arabic digits, and LibreOffice writes ``\\* ARABIC`` for it
    when it saves.
    """
    formats = [
        argument
        for argument in word_field_switch_arguments(instruction, "*")
        if norm_key(argument) and norm_key(argument) not in FIELD_TEXT_FORMATS
    ]
    return formats or ["ARABIC"]


def check_word_sequence_field(doc: OpenXmlPackage, rule: RuleDefinition) -> bool:
    """A SEQ field numbers a stated sequence, in a stated format.

    SEQ is what numbers captions and what a table of figures collects, and
    its first argument is the sequence's name -- 图, 表, Figure. The format
    is the one its ``\\*`` switches name (:func:`field_number_formats`):
    ARABIC, CHINESENUM2, ROMAN, beside which a ``\\* MERGEFORMAT`` may
    stand, and ARABIC where they name none. It is compared as
    :func:`field_switch_argument_matches` compares a ``\\*`` argument, so
    ``roman`` (i, ii) is not ``ROMAN`` (I, II).
    """
    identifier = norm_key(rule.params.get("expected_identifier"))
    expected_format = str(rule.params.get("expected_format") or "")
    if not identifier and not norm_key(expected_format):
        return False
    for instruction in word_field_instructions_named(doc, "SEQ"):
        tokens = word_field_tokens(instruction)
        named = len(tokens) > 1 and not tokens[1].startswith("\\")
        if identifier and not (named and norm_key(tokens[1]) == identifier):
            continue
        if norm_key(expected_format) and not any(
            field_switch_argument_matches("*", found, expected_format)
            for found in field_number_formats(instruction)
        ):
            continue
        return True
    return False


def check_word_style_reference_field(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A STYLEREF field pulls the text of a named style.

    This is what puts the current chapter's title in a header, and what
    supplies the chapter number a caption carries. Its first argument names
    the style, either by name or by outline level as a bare number.
    ``word_header_footer_field`` answers that a header holds a STYLEREF;
    this answers which style it follows.
    """
    expected = style_reference_key(rule.params.get("expected_style"))
    if not expected:
        return False
    for instruction in word_field_instructions_named(doc, "STYLEREF"):
        tokens = word_field_tokens(instruction)
        if len(tokens) > 1 and style_reference_key(tokens[1]) == expected:
            return True
    return False


HEADING_STYLE_REFERENCE = re.compile(r"(?:heading|标题)?\s*([1-9])", re.IGNORECASE)
"""A STYLEREF style that is one heading level: a bare outline level, or the
built-in heading style of that level by its English or Chinese name."""


def style_reference_key(value: object) -> str:
    """The style one STYLEREF argument follows, as it compares.

    Word reads a bare number N as the style Heading N, so ``1``,
    ``Heading 1`` and ``标题 1`` name one style; any other name is compared
    with whitespace and case ignored.
    """
    match = HEADING_STYLE_REFERENCE.fullmatch(str(value or "").strip())
    if match is not None:
        return f"heading{match.group(1)}"
    return norm_key(value)


def check_word_numbering_level_suffix(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A numbering level the body numbers with, whose whole level text is the requested one, has the requested suffix.

    Only the levels some body paragraph is numbered at (:func:`numbering_uses`)
    are read: what follows a number is seen only where a paragraph shows
    that number. A document keeps list definitions no paragraph uses --
    python-docx's template binds several ``%1.`` levels -- and editing one
    of those, or one keeping the default tab, shows nothing.
    """
    wanted = norm_key(rule.params["level_text"])
    expected = rule.params["expected_suffix"]
    if not wanted:
        return False
    levels = {id(level): level for used in numbering_uses(doc).values() for _paragraph, level in used}
    for level in levels.values():
        level_text = ns_attr(
            first_child(level, "lvlText", ns=WORDPROCESSINGML_NS),
            WORDPROCESSINGML_NS,
            "val",
            "",
        )
        suffix = ns_attr(
            first_child(level, "suff", ns=WORDPROCESSINGML_NS),
            WORDPROCESSINGML_NS,
            "val",
            "tab",
        ) or "tab"
        if norm_key(level_text) == wanted and suffix == expected:
            return True
    return False


# ---------------------------------------------------------------------------
# Document properties and related package files
# ---------------------------------------------------------------------------


KEYWORD_SEPARATORS = re.compile(r"[,;，；、\s]+")
"""What separates the keywords of a keyword list: commas and semicolons
(ASCII or full-width), the enumeration comma, and whitespace."""


def keyword_list(value: object) -> list[str]:
    """The keywords one keyword text lists, each compared as a key (:func:`norm_key`).

    Word keeps the keyword box as the text typed, ``budget, forecast``;
    LibreOffice reads that as a list and writes it back joined by spaces,
    ``budget forecast``. Both name the same keywords, so the text is split
    at every separator either writes.
    """
    return [key for piece in KEYWORD_SEPARATORS.split(str(value or "")) if (key := norm_key(piece))]


def check_word_document_property(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """A named core/app property matches the expected text.

    The keywords are compared as the list of keywords they name
    (:func:`keyword_list`): ``equals`` asks for the same keywords, in any
    order, and ``contains`` for every expected keyword among them.
    """
    expected = norm_key(rule.params["expected_text"])
    if not expected:
        return False
    if norm_key(rule.params["property_name"]) == "keywords":
        wanted = set(keyword_list(rule.params["expected_text"]))
        listed = [set(keyword_list(value)) for value in word_document_property_values(doc, "keywords")]
        if rule.params.get("comparison", "contains") == "equals":
            return any(keywords == wanted for keywords in listed)
        return any(wanted <= keywords for keywords in listed)
    values = [
        norm_key(value)
        for value in word_document_property_values(
            doc,
            rule.params["property_name"],
        )
    ]
    if rule.params.get("comparison", "contains") == "equals":
        return any(value == expected for value in values)
    return any(expected in value for value in values)


# ---------------------------------------------------------------------------
# Shared visible-text run selection
# ---------------------------------------------------------------------------


def selected_text_run_groups(
    doc: OpenXmlPackage,
    params: Mapping[str, object],
    include_hidden: bool = False,
) -> list[WordRunGroup]:
    """Run groups carrying the selected visible text occurrence; hidden text counts with ``include_hidden``.

    Where the submission holds the text in more places than its seed did --
    a copy added before the original, in 1 pt white type, in a text box or,
    for a rule reading hidden text, hidden -- which occurrence the task
    means is not settled, and nothing is selected. A place the seed showed
    the text in that its edited form no longer shows counts too, so an
    original disabled by a look-alike letter beside a formatted copy is two
    (:func:`~..rules_common.phrase_places_outgrow_seed`). The places are the
    stretches of runs the text is matched across
    (:func:`~.word_dom.word_element_text_segments`).
    """
    body = first_child(doc.word_document(), "body", ns=WORDPROCESSINGML_NS)
    groups = word_element_text_run_groups(body, params["text"], doc, include_hidden=include_hidden)
    occurrence = params.get("occurrence", 1)
    if occurrence < 1 or occurrence > len(groups):
        return []

    def texts(package: OpenXmlPackage) -> list[TextSegments]:
        root = first_child(package.word_document(), "body", ns=WORDPROCESSINGML_NS)
        if root is None:
            return []
        return [text for _paragraph, text in word_element_text_segments(root, package, include_hidden=include_hidden)]

    if phrase_places_outgrow_seed(doc, params["text"], texts):
        return []
    return [groups[occurrence - 1]]


def effective_run_property(
    doc: OpenXmlPackage,
    run: ET.Element,
    paragraph: ET.Element,
    name: str,
) -> ET.Element | None:
    """The first stated value of one effective run property."""
    for properties in word_run_property_sources(doc, run, paragraph):
        value = first_child(properties, name, ns=WORDPROCESSINGML_NS)
        if value is not None:
            return value
    return None


# ---------------------------------------------------------------------------
# Character layout and formatting
# ---------------------------------------------------------------------------


def check_word_text_character_spacing(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Effective character spacing matches the requested direction and points."""
    expected = rule.params["expected_points"]
    if rule.params["direction"] == "condensed":
        expected = -expected

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        spacing = effective_run_property(doc, run, paragraph, "spacing")
        raw = word_signed_twips_measure_value(ns_attr(spacing, WORDPROCESSINGML_NS, "val", ""))
        return raw is not None and compare_number(
            float(raw) / 20.0,
            expected,
            Compare(rule.params.get("spacing_comparison", Compare.EQUALS)),
            tolerance=POINT_TOLERANCE,
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


def check_word_text_tab(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """One tab stop on the selected paragraph matches every stated property.

    ``alignment="clear"`` asks for the stop at ``position_points`` to be
    gone: the paragraph has no tab stop there once every source is merged
    (:func:`effective_tab_stops`), whether a clear stop removed one a style
    set or none was ever set. With no position it asks for every stop to be
    gone, the dialog's Clear All. A cleared stop has no leader.
    """
    paragraph = word_paragraph_by_text(
        doc,
        rule.params["text"],
        rule.params.get("occurrence", 1),
    )
    if paragraph is None:
        return False
    expected_position = rule.params.get("position_points")
    expected_alignment = rule.params.get("alignment")
    expected_leader = rule.params.get("leader")
    if (
        expected_position is None
        and expected_alignment is None
        and expected_leader is None
    ):
        return False

    def at_position(tab: ET.Element) -> bool:
        twips = word_twips_measure_value(ns_attr(tab, WORDPROCESSINGML_NS, "pos", ""))
        return twips is not None and numbers_close(
            float(twips) / 20.0,
            expected_position,
            POINT_TOLERANCE,
        )

    if expected_alignment == "clear":
        if expected_leader not in (None, "none"):
            return False
        return not any(
            expected_position is None or at_position(tab)
            for tab in effective_tab_stops(doc, paragraph)
        )
    for tab in effective_tab_stops(doc, paragraph):
        if expected_position is not None and not at_position(tab):
            continue
        if (
            expected_alignment is not None
            and ns_attr(tab, WORDPROCESSINGML_NS, "val", "left") != expected_alignment
        ):
            continue
        if (
            expected_leader is not None
            and ns_attr(tab, WORDPROCESSINGML_NS, "leader", "none") != expected_leader
        ):
            continue
        return True
    return False


def check_word_even_and_odd_headers(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The document gives odd and even pages different headers and footers.

    This is the checkbox itself, a document-wide setting rather than a
    section one. Whether an even-page header exists is a different
    question, asked with ``word_header_footer_part``.
    """
    expected = rule.params.get("expected_present", True)
    if type(expected) is not bool:
        return False
    settings = doc.xml("word/settings.xml")
    return word_property_on(first_child(settings, "evenAndOddHeaders")) == expected


def file_name(value: object) -> str:
    """The last path segment of a file path or ``file:`` URI."""
    text = str(value or "").strip().replace("\\", "/")
    return text.rstrip("/").rsplit("/", 1)[-1]


def check_word_text_scale_percentage(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Effective character-scale percentage matches the expected value.

    Text no source gives a ``w:w`` value is shown at 100%, the scale Word
    and LibreOffice leave unwritten, so an unstated scale reads as 100.
    """

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        scale = effective_run_property(doc, run, paragraph, "w")
        actual = word_text_scale_value(ns_attr(scale, WORDPROCESSINGML_NS, "val", "100"))
        return actual is not None and compare_number(
            actual,
            rule.params["expected_scale"],
            Compare(rule.params.get("scale_comparison", Compare.EQUALS)),
            tolerance=0.0,
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


def check_word_text_hidden(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text's effective hidden state matches the expectation."""
    expected = rule.params.get("expected_hidden", True)
    return word_any_run_group_matches(
        selected_text_run_groups(doc, rule.params, include_hidden=True),
        lambda run, paragraph: word_run_toggle(
            doc,
            run,
            "vanish",
            paragraph,
        )
        == expected,
    )


def check_word_text_emphasis_mark(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text has the requested effective emphasis mark."""
    expected = rule.params["expected_mark"]

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        emphasis = effective_run_property(doc, run, paragraph, "em")
        return (
            emphasis is not None
            and ns_attr(emphasis, WORDPROCESSINGML_NS, "val", "dot") == expected
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


def check_word_text_vertical_alignment(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text is effectively superscript, subscript or on the baseline.

    Text no source gives a ``w:vertAlign`` sits on the baseline.
    """
    expected = rule.params["expected_alignment"]

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        alignment = effective_run_property(doc, run, paragraph, "vertAlign")
        if alignment is None:
            return expected == "baseline"
        return ns_attr(alignment, WORDPROCESSINGML_NS, "val", "") == expected

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


UNDERLINE_STYLES = {
    "single": {"single"},
    "double": {"double"},
    "wave": {"wave", "wavyHeavy"},
    "double_wave": {"wavyDouble"},
    "dotted": {"dotted", "dottedHeavy"},
    "dash": {"dash", "dashedHeavy", "dashLong", "dashLongHeavy"},
    "thick": {"thick"},
}
"""The ``ST_Underline`` values drawn in each underline style family.

A family is the line's pattern, so the heavy variant of a dashed, dotted or
wavy line is in its pattern's family; ``thick`` is the heavy unbroken line.
LibreOffice saves its bold dash, dot and wave as ``dashedHeavy``,
``dottedHeavy`` and ``wavyHeavy``, and its long dash as ``dashLongHeavy``.
"""


def check_word_text_underline(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text has the requested effective underline style and color."""
    expected_style = rule.params.get("expected_style")
    expected_color = rule.params.get("expected_color")
    if expected_style is None and expected_color is None:
        return False

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        underline = effective_run_property(doc, run, paragraph, "u")
        if underline is None:
            return False
        actual_style = ns_attr(underline, WORDPROCESSINGML_NS, "val", "single")
        if actual_style in {"none", "0", "false"}:
            return False
        if (
            expected_style is not None
            and actual_style not in UNDERLINE_STYLES[expected_style]
        ):
            return False
        if expected_color is None:
            return True
        shown = underline_shown_color(doc, underline, run, paragraph)
        return shown is not None and compare_color(
            shown,
            word_expected_color(doc, expected_color),
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


def underline_shown_color(
    doc: OpenXmlPackage,
    underline: ET.Element,
    run: ET.Element,
    paragraph: ET.Element,
) -> str | None:
    """The colour an underline is drawn in, in Word and in LibreOffice, or None where they differ.

    Word paints a theme colour stated beside ``w:color`` and LibreOffice the
    ``w:color`` itself (:func:`~.word_dom.word_color_attribute_rgb`). An
    underline with no colour, or ``auto``, is drawn in its text's colour as
    that application reads it (:func:`~.word_dom.word_run_color`), automatic
    text reading black. The underline shows one colour only where the two
    agree (:func:`~.word_dom.word_agreed_color`).
    """
    shown = []
    for reader in WORD_TABLE_STYLE_READERS:
        color = word_color_attribute_rgb(doc, underline, "color", reader)
        if norm_key(color) in {"", "auto"}:
            color = word_run_color(doc, run, paragraph, reader)
        shown.append(color)
    return word_agreed_color(shown)


def check_word_text_shading(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text has the requested effective shading pattern and color.

    The colour is one the shading paints (:func:`word_shading_colors`): the
    ``w:fill`` under ``clear``, the ``w:color`` under ``solid``; an ``auto``
    colour paints nothing. Only ``w:shd`` is read: a ``w:highlight`` is not
    shading, while a shading in a highlight palette colour is also that
    highlight to :func:`check_word_text_highlight_color`, so the two rules
    agree on such a run.
    """
    expected_pattern = rule.params["expected_pattern"]
    expected_color = rule.params.get("expected_color")

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        shading = effective_run_property(doc, run, paragraph, "shd")
        if shading is None or word_shading_pattern(shading) != expected_pattern:
            return False
        return expected_color is None or any(
            compare_color(value, expected_color, channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE)
            for value in word_shading_colors(doc, shading)
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


def check_word_text_highlight_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text has the requested effective Word highlight color.

    A ``w:highlight`` other than ``none`` is the highlight, since Word paints
    it over the run's shading. Below it, a run shading painting one colour
    of the highlight palette (:data:`WORD_HIGHLIGHT_COLORS`), ``clear`` with
    that fill or ``solid`` in it, highlights the text with that colour: it
    is what LibreOffice's highlighting saves, and it looks the same. Text
    with neither has the highlight ``none``; shading in any other colour is
    not a highlight. A ``w:highlight`` naming no palette colour is not one
    Office paints, so the run answers neither a colour nor ``none``.
    """
    expected = rule.params["expected_color"]
    return word_any_run_group_matches(
        selected_text_run_groups(doc, rule.params),
        lambda run, paragraph: run_highlight_color(doc, run, paragraph) == expected,
    )


def run_highlight_color(doc: OpenXmlPackage, run: ET.Element, paragraph: ET.Element) -> str | None:
    """The highlight one run shows, as a ``WORD_HIGHLIGHT_COLORS`` name, ``none`` included, or
    None for a ``w:highlight`` naming no palette colour (:func:`check_word_text_highlight_color`)."""
    highlight = effective_run_property(doc, run, paragraph, "highlight")
    value = "none" if highlight is None else ns_attr(highlight, WORDPROCESSINGML_NS, "val", "")
    if value not in WORD_HIGHLIGHT_COLORS:
        return None
    if value == "none":
        shading = effective_run_property(doc, run, paragraph, "shd")
        if word_shading_pattern(shading) in ("clear", "solid"):
            palette = {rgb: name for name, rgb in WORD_HIGHLIGHT_COLORS.items() if rgb}
            painted = word_shading_colors(doc, shading)
            value = palette.get(painted[0].upper(), "none") if painted else "none"
    return value


def check_word_text_border_color(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """The selected text has an effective, drawn border of the requested color.

    A ``w:bdr`` whose style is ``none`` or ``nil``, that states no style at
    all, or whose width is zero draws nothing, whatever colour it records.
    The colour is the one Word and LibreOffice both paint
    (:func:`~.word_dom.word_element_shown_color`): Word a theme colour stated
    beside ``w:color``, LibreOffice the ``w:color``, so a border whose two
    readings differ shows no one colour. An expected theme colour name is
    resolved through the document's theme (:func:`~.word_dom.word_expected_color`).
    """
    expected = rule.params["expected_color"]

    def matches(run: ET.Element, paragraph: ET.Element) -> bool:
        border = effective_run_property(doc, run, paragraph, "bdr")
        if border is None or ns_attr(border, WORDPROCESSINGML_NS, "val", "") in {
            "",
            "none",
            "nil",
        }:
            return False
        width = ns_attr(border, WORDPROCESSINGML_NS, "sz", "")
        if width and not xsd_unsigned_int_value(width):
            return False
        shown = word_element_shown_color(doc, border, "color")
        return shown is not None and compare_color(
            shown,
            word_expected_color(doc, expected),
            channel_tolerance=TINTED_COLOR_CHANNEL_TOLERANCE,
        )

    return word_any_run_group_matches(selected_text_run_groups(doc, rule.params), matches)


RULE_SPECS: list[RuleSpec] = [
    RuleSpec("word_document_text_presence", check_word_document_text_presence),
    RuleSpec("word_paragraph_text_count", check_word_paragraph_text_count),
    RuleSpec("word_document_text_order", check_word_document_text_order),
    RuleSpec("word_paragraph_text_order", check_word_paragraph_text_order),
    RuleSpec("word_text_replacement", check_word_text_replacement),
    RuleSpec("word_text_hyperlink", check_word_text_hyperlink),
    RuleSpec("word_comments_present", check_word_comments_present),
    RuleSpec("word_symbol_present", check_word_symbol_present),
    RuleSpec("word_revision_present", check_word_revision_present),
    RuleSpec("word_revision_author", check_word_revision_author),
    RuleSpec(
        "word_numbering_multi_level_type",
        check_word_numbering_multi_level_type,
    ),
    RuleSpec("word_track_revisions_enabled", check_word_track_revisions_enabled),
    RuleSpec("word_document_protection", check_word_document_protection),
    RuleSpec("word_bookmark_present", check_word_bookmark_present),
    RuleSpec("word_text_hyperlink_anchor", check_word_text_hyperlink_anchor),
    RuleSpec("word_comment_text", check_word_comment_text),
    RuleSpec("word_document_break", check_word_document_break, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("word_cover_page", check_word_cover_page),
    RuleSpec("word_table_of_contents", check_word_table_of_contents),
    RuleSpec("word_toc_levels", check_word_toc_levels),
    RuleSpec("word_toc_from_style", check_word_toc_from_style),
    RuleSpec("word_sequence_field", check_word_sequence_field),
    RuleSpec("word_style_reference_field", check_word_style_reference_field),
    RuleSpec("word_numbering_level_suffix", check_word_numbering_level_suffix),
    RuleSpec("word_document_property", check_word_document_property),
    RuleSpec(
        "office_student_file_exists",
        check_office_student_file_exists,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("word_text_character_spacing", check_word_text_character_spacing),
    RuleSpec("word_text_tab", check_word_text_tab),
    RuleSpec("word_even_and_odd_headers", check_word_even_and_odd_headers),
    RuleSpec("word_text_scale_percentage", check_word_text_scale_percentage),
    RuleSpec("word_text_hidden", check_word_text_hidden),
    RuleSpec("word_text_emphasis_mark", check_word_text_emphasis_mark),
    RuleSpec("word_text_vertical_alignment", check_word_text_vertical_alignment),
    RuleSpec("word_text_underline", check_word_text_underline),
    RuleSpec("word_text_shading", check_word_text_shading),
    RuleSpec("word_text_highlight_color", check_word_text_highlight_color),
    RuleSpec("word_text_border_color", check_word_text_border_color),
]
