#!/usr/bin/env python3
from __future__ import annotations

import colorsys
import functools
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from difflib import SequenceMatcher
from enum import StrEnum
from pathlib import Path, PurePath
from typing import Any, Protocol, Self
from urllib.parse import unquote

from .models import RuleDefinition
from .ooxml import (
    DRAWINGML_NS,
    EXTENDED_PROPERTIES_NS,
    REL_NS,
    child_elements,
    dml_percentage_value,
    local_name,
    Compare,
    OpenXmlPackage,
    compare_number,
    finite_float_text,
    first_child,
    images_alike,
    normalize_text,
    text_of_xml,
    unqualified_attr,
    xsd_int_value,
    xsd_unsigned_int_value,
)

class RuleContext(Protocol):
    """Context capabilities available to registered rule checks."""

    result_path: Path | None

    def find_question_file(self: Self, name: str) -> Path | None: ...

    def seed_document(self: Self) -> OpenXmlPackage | None:
        """The file the submission started from, or None when the scorer was not given it.

        A rule that compares the submission with it -- a word replaced everywhere it
        occurred, a picture shrunk to a fraction of its size -- fails without it, since it
        cannot tell what the submission changed.
        """
        ...


_SEED_IN_VIEW: ContextVar[Callable[[], OpenXmlPackage | None]] = ContextVar(
    "officerl_rules_seed_in_view", default=lambda: None
)


@contextmanager
def seed_in_view(seed_document: Callable[[], OpenXmlPackage | None]) -> Iterator[None]:
    """Make the seed of the submission being scored readable by the selectors of every rule.

    The scorer evaluates each rule inside this, so a selector can compare what it picks in the
    submission with what it would have picked in the seed (:func:`phrase_places_outgrow_seed`,
    :func:`objects_outgrow_seed`) without every check being handed the scoring context.
    """
    token = _SEED_IN_VIEW.set(seed_document)
    try:
        yield
    finally:
        _SEED_IN_VIEW.reset(token)


def seed_in_scope(doc: OpenXmlPackage) -> OpenXmlPackage | None:
    """The seed of the submission being scored, or None without one or when ``doc`` is the seed itself."""
    seed = _SEED_IN_VIEW.get()()
    return None if seed is None or seed is doc else seed


RESEMBLANCE_RATIO = 0.8
"""How much of a text another must keep, in order, for it to be that text edited (:func:`_text_kept`).

An object the submission keeps from its seed keeps most of what it says: a letter swapped, a letter
slipped into a phrase, a word reworded or text appended to it leaves a paragraph well above this,
while half a paragraph split off it, or another paragraph, falls below."""

KEPT_SPAN_FACTOR = 1.5
"""How far, at most, the characters a text keeps of another may spread, as a multiple of the other's
length (:func:`_text_kept`): a word slipped into a sentence keeps it together, while letters of a short
heading that a long paragraph happens to hold, far apart, are not that heading kept."""

KEPT_RUN_LENGTH = 3
"""The fewest characters in a row a text has to keep of another for them to count as kept
(:func:`_text_kept`): a word keeps its letters together, while the single letters two unrelated texts
share here and there are not one kept in the other."""


def _text_kept(seed_text: str, text: str) -> float:
    """How much of ``seed_text``, 0 to 1, ``text`` keeps in order, cheap bounds first.

    The characters :class:`difflib.SequenceMatcher` matches, in runs of at least
    :data:`KEPT_RUN_LENGTH`, count over ``seed_text``'s length, when they lie within
    :data:`KEPT_SPAN_FACTOR` times that length of one another in ``text``; text added around the
    seed text, or a word inside it, takes nothing from what is kept, so padding a text does not make
    it another.
    """
    if not seed_text or not text:
        return 0.0
    if seed_text == text or seed_text in text:
        return 1.0
    if len(text) < RESEMBLANCE_RATIO * len(seed_text):
        return 0.0
    matcher = SequenceMatcher(None, seed_text, text, autojunk=False)
    shortest = min(KEPT_RUN_LENGTH, len(seed_text))
    blocks = [block for block in matcher.get_matching_blocks() if block.size >= shortest]
    if not blocks:
        return 0.0
    span = blocks[-1].b + blocks[-1].size - blocks[0].b
    if span > KEPT_SPAN_FACTOR * len(seed_text) + 4:
        return 0.0
    return sum(block.size for block in blocks) / len(seed_text)


def _phrase_spans(text: str, key: str) -> list[tuple[int, int]]:
    """Where ``key`` occurs in ``text``, overlapping occurrences each counted, as half-open spans."""
    spans, start = [], text.find(key)
    while start >= 0:
        spans.append((start, start + len(key)))
        start = text.find(key, start + 1)
    return spans


LOOK_ALIKE_LETTERS = str.maketrans(
    "аеорсухіјѕһԁԛԝ"
    "АВЕКМНОРСТХУІЈЅ"
    "οανρτυικχ"
    "ΑΒΕΖΗΙΚΜΝΟΡΤΥΧ"
    "օոսահզց"
    "ᴀʙᴄᴅᴇɢʜɪᴊᴋʟᴍɴᴏᴘʀꜱᴛᴜᴠᴡʏᴢ",
    "aeopcyxijshdqw"
    "ABEKMHOPCTXYIJS"
    "oavptuikx"
    "ABEZHIKMNOPTYX"
    "onuwhqg"
    "abcdeghijklmnoprstuvwyz",
)
"""Letters drawn like a Latin one, mapped to it -- Cyrillic, Greek and Armenian look-alikes and the
Latin small capitals: swapped into a phrase, one leaves it looking as it did while no longer saying it."""


def drawn_key(value: object) -> str:
    """Text as it is drawn, for telling whether two texts look alike: :func:`norm_key` with compatibility
    forms folded (NFKC: a full-width or mathematical letter, a ligature) and look-alike letters read as the
    Latin letters they draw (:data:`LOOK_ALIKE_LETTERS`)."""
    key = norm_key(value)
    if key.isascii():
        return key
    return unicodedata.normalize("NFKC", key).casefold().translate(LOOK_ALIKE_LETTERS)


PHRASE_KEPT_RATIO = 0.75
"""How much of a phrase, in order, the text now standing in its place has to keep for the phrase to
be there still, only disabled (:func:`_phrase_places_lost`)."""


def _phrase_places_lost(seed_text: str, text: str, key: str) -> int:
    """How many of the phrase's places in ``seed_text`` ``text``, its edited form with the places it
    shows the phrase in cut out, holds disabled.

    The two texts are aligned (:class:`difflib.SequenceMatcher`) and each place the seed showed the
    phrase is carried to where it now stands. It is disabled when what stands there still keeps most
    of the phrase in order (:data:`PHRASE_KEPT_RATIO`): the phrase is still shown there, only no
    longer said -- a letter changed, a letter slipped in. A phrase the edit took away from its place,
    rewording the text or moving the phrase within it, is not disabled there, whether or not it now
    stands elsewhere.
    """
    opcodes = SequenceMatcher(None, seed_text, text, autojunk=False).get_opcodes()

    def carried(position: int, end: bool) -> int:
        """Where the character at ``position`` now stands; one in text replaced or deleted stands
        where its replacement starts (``end``: ends)."""
        for tag, seed_start, seed_end, start, stop in opcodes:
            if seed_start <= position < seed_end:
                if tag == "equal":
                    return start + position - seed_start + end
                return stop if end else start
        return len(text)

    lost = 0
    for seed_start, seed_end in _phrase_spans(seed_text, key):
        standing = text[carried(seed_start, False):carried(seed_end - 1, True)]
        kept = sum(block.size for block in SequenceMatcher(None, key, standing, autojunk=False).get_matching_blocks())
        if kept >= PHRASE_KEPT_RATIO * len(key):
            lost += 1
    return lost


TextSegments = Sequence[tuple[str, bool]]
"""The text of one place as runs, each with whether it is drawn: a run hidden, 1 pt, or white on the
page's white is not (:func:`phrase_places_outgrow_seed`)."""

_UNDRAWN = ""
"""A character standing, in a place's text, for each character of a run that is not drawn."""


@dataclass(frozen=True)
class _PhrasePlace:
    """One place a selector reads, as :func:`phrase_places_outgrow_seed` compares it: its text as the
    selector reads it, the same with what is not drawn masked, and what it draws (:func:`drawn_key`)."""

    said: str
    masked: str
    drawn: str


def _phrase_place(text: str | TextSegments) -> _PhrasePlace:
    if isinstance(text, str):
        key = norm_key(text)
        return _PhrasePlace(key, key, drawn_key(text))
    said = norm_key("".join(run for run, _drawn in text))
    masked = norm_key("".join(run if drawn else re.sub(r"\S", _UNDRAWN, run) for run, drawn in text))
    return _PhrasePlace(said, masked, drawn_key("".join(run for run, drawn in text if drawn)))


def _phrase_places_held(places: Iterable[_PhrasePlace], key: str, shown: Sequence[str]) -> int:
    """The places showing the phrase, plus those it is disabled in (:func:`phrase_places_outgrow_seed`).

    Each place counts the times its text says the phrase; the times what it draws shows the phrase
    beyond those it says it in a drawn run -- a letter swapped for a look-alike, a 1 pt or hidden
    letter slipped inside it -- and, for a place that is the edited form of a seed place showing the
    phrase (``shown``, by what they draw: one keeping :data:`RESEMBLANCE_RATIO` of it, :func:`_text_kept`,
    once the places it draws the phrase in are cut out), each place of the seed's it no longer draws it
    in but still mostly does (:func:`_phrase_places_lost`)."""
    drawn_phrase = drawn_key(key)
    held = 0
    for place in places:
        drawn_spans = _phrase_spans(place.drawn, drawn_phrase)
        held += len(_phrase_spans(place.said, key)) + len(drawn_spans) - len(_phrase_spans(place.masked, key))
        if place.drawn in shown:
            continue
        rest = "".join(
            place.drawn[start:stop]
            for start, stop in zip((0, *(end for _start, end in drawn_spans)), (*(start for start, _end in drawn_spans), len(place.drawn)))
            if start < stop
        )
        kept, likeliest = max((_text_kept(seed_text, rest), seed_text) for seed_text in shown)
        if kept >= RESEMBLANCE_RATIO:
            held += _phrase_places_lost(likeliest, rest, drawn_phrase)
    return held


def phrase_places_outgrow_seed(
    doc: OpenXmlPackage,
    phrase: object,
    texts_of: Callable[[OpenXmlPackage], Iterable[str | TextSegments]],
) -> bool:
    """Whether the submission holds the phrase in more places than its seed did, counting places it was disabled in.

    A selector finding text by what it says takes the first place showing it, or any. A copy the
    submission adds -- the phrase again in 1 pt white type, in a text box, behind a shape -- then
    answers in place of the text the task is about, and a formatted copy earns the reward while
    what the document shows is unchanged; so where the seed showed the phrase and the submission
    holds it in more places, which one the task means is not settled and the rule answers neither
    way. Counting only the places that still say the phrase is not enough: the original can be
    made to stop saying it while looking the same, or nearly -- a letter swapped for a look-alike,
    a 1 pt or hidden letter slipped inside it, a letter changed -- so that the copy keeps the count.
    So a place also counts each time what it draws shows the phrase where its text does not say it,
    and each place of the seed's its edited form still mostly shows it in (:func:`_phrase_places_held`):
    the disabled original and its copy are two.

    ``texts_of`` gives, for one package, the texts of the places the selector looks in -- paragraphs,
    cells, text frames -- read as it reads them, each a string or, better, its runs with whether each
    is drawn (:data:`TextSegments`), so that a letter nobody sees is not taken for one the place shows.
    It is called with the seed and with ``doc``, so a selector reading one slide can give the seed's
    slide that is now there. Text is compared by :func:`norm_key`, and what places draw by
    :func:`drawn_key`. A place the submission keeps unchanged counts as it did in the seed, so only the
    places that differ are compared. Without a seed, or when ``doc`` is the seed, nothing outgrows it.
    """
    seed = seed_in_scope(doc)
    key = norm_key(phrase)
    if seed is None or not key:
        return False
    seed_places = Counter(_phrase_place(text) for text in texts_of(seed))
    shown = list(dict.fromkeys(place.drawn for place in seed_places if key in place.said))
    if not shown:
        return False
    places = Counter(_phrase_place(text) for text in texts_of(doc))
    return _phrase_places_held((places - seed_places).elements(), key, shown) > _phrase_places_held(
        (seed_places - places).elements(), key, shown
    )


PLACE_OVERLAP_RATIO = 0.6
"""How much of two rectangles must coincide (intersection over union) for one object to be the other moved."""


@dataclass(frozen=True)
class SeenObject:
    """What one object a selector looks at shows, for telling whether it is a seed object kept.

    ``level`` is how closely the object answers the selector, 0 not at all (a label it *is* before
    one it only says); ``kind`` what it is (a picture, a shape, a chart); ``place`` the rectangle it
    is drawn in, None when it has no place of its own; ``text`` what it draws in words, compared by
    :func:`drawn_key` -- not a name, alt text or anything else nobody sees; ``media`` a digest of the
    image it draws (:func:`~.ooxml.image_digest`).
    """

    level: int
    kind: str
    place: tuple[int, int, int, int] | None = None
    text: str = ""
    media: str | None = None


LINE_THICKNESS_FRACTION = 0.02
"""The thickness a straight line, stated with no width or no height, is given for telling where it is
drawn, as a fraction of its length (:func:`_rectangle_overlap`)."""


def _thickened(rectangle: tuple[int, int, int, int]) -> tuple[float, float, float, float]:
    """A rectangle with a side of no length -- a straight line -- given :data:`LINE_THICKNESS_FRACTION`
    of its length across, centred on it."""
    x, y, width, height = rectangle
    thickness = LINE_THICKNESS_FRACTION * max(width, height)
    if width <= 0 < height:
        return x - thickness / 2, y, thickness, height
    if height <= 0 < width:
        return x, y - thickness / 2, width, thickness
    return x, y, width, height


def _rectangle_overlap(one: tuple[int, int, int, int], other: tuple[int, int, int, int]) -> float:
    """Intersection over union of two ``(x, y, width, height)`` rectangles, 0 for one without area;
    a straight line is thickened (:func:`_thickened`), so a line kept where it was is drawn where it was."""
    one, other = _thickened(one), _thickened(other)
    width = min(one[0] + one[2], other[0] + other[2]) - max(one[0], other[0])
    height = min(one[1] + one[3], other[1] + other[3]) - max(one[1], other[1])
    union = one[2] * one[3] + other[2] * other[3]
    if width <= 0 or height <= 0 or union <= 0:
        return 0.0
    shared = width * height
    return shared / (union - shared)


PLACE_TEXT_RATIO = 0.5
"""How alike what two objects say must be for the place they share to tell one is the other kept.

A short label with a letter changed falls below :data:`RESEMBLANCE_RATIO` but stays above this; a
card or a text box a task moved into the place another left says something else."""


def object_resemblance(seed_object: SeenObject, other: SeenObject) -> tuple[bool, float, float] | None:
    """How closely ``other`` can be ``seed_object`` kept, comparable as a tuple, or None when it cannot.

    It has to be of the seed object's kind, and then drawing its image tells most (an image that
    looks alike, :func:`~.ooxml.images_alike`, so a pixel edited does not make it another), saying nearly
    what it said next, and being drawn where it was last. What the two say is compared by the words
    they draw (:attr:`SeenObject.text`, folded by :func:`drawn_key`) as a :class:`difflib.SequenceMatcher`
    ratio, at least :data:`RESEMBLANCE_RATIO` to tell it alone: text nobody sees is not in it, so it
    cannot be padded out of resembling, and a label that keeps another's letters among its own --
    "Australia" for "Austria" -- resembles it less than that label kept. A place tells it only
    together with what the two say: both saying nothing, or saying at least :data:`PLACE_TEXT_RATIO` alike.
    """
    if seed_object.kind != other.kind:
        return None
    media = images_alike(seed_object.media, other.media)
    seed_text, text = drawn_key(seed_object.text), drawn_key(other.text)
    alike = 0.0
    if seed_text and seed_text == text:
        alike = 1.0
    elif seed_text and text:
        matcher = SequenceMatcher(None, seed_text, text, autojunk=False)
        if matcher.real_quick_ratio() >= PLACE_TEXT_RATIO and matcher.quick_ratio() >= PLACE_TEXT_RATIO:
            alike = matcher.ratio()
    said = alike if alike >= RESEMBLANCE_RATIO else 0.0
    placed = 0.0
    if (
        seed_object.place is not None
        and other.place is not None
        and ((not seed_text and not text) or alike >= PLACE_TEXT_RATIO)
    ):
        overlap = _rectangle_overlap(seed_object.place, other.place)
        placed = overlap if overlap >= PLACE_OVERLAP_RATIO else 0.0
    if not (media or said or placed):
        return None
    return media, said, placed


def object_resembles(seed_object: SeenObject, other: SeenObject) -> bool:
    """Whether ``other`` can be ``seed_object`` kept (:func:`object_resemblance`)."""
    return object_resemblance(seed_object, other) is not None


def objects_outgrow_seed(
    doc: OpenXmlPackage,
    objects: Callable[[OpenXmlPackage], Iterable[SeenObject]],
    *,
    closest: bool = True,
) -> bool:
    """Whether more objects stand for the one a selector picks by label or name than did in the seed.

    The object analogue of :func:`phrase_places_outgrow_seed`. A copy the submission adds under
    the seed object's name or label -- behind it, off the slide, 1 pt wide -- would be picked in
    its place; and renaming the original, which nobody sees, would leave the copy the only object
    answering. So each object answering the selector counts, and so does each object that can be
    a seed object that answered, kept (:func:`object_resemblance`): the renamed original and its
    copy are two where the seed had one, and the rule answers neither way. An object stands for
    the seed object it resembles most, so one that resembles a seed object that did not answer at
    least as closely -- a card the task swapped into the answering card's place, saying what it
    said -- is that object moved, not this one kept. With ``closest`` only
    objects answering at least as closely as the seed's best count as answering, for a selector
    taking the closest answer; otherwise any that answers does.

    ``objects`` gives, for one package, every object the selector looks at; it is called with the
    seed and with ``doc``. An object the submission keeps unchanged counts as it did in the seed, so
    only the objects that differ are compared. Without a seed, or when ``doc`` is the seed, nothing
    outgrows it.
    """
    seed = seed_in_scope(doc)
    if seed is None:
        return False
    seed_objects = list(objects(seed))
    best = max((seen.level for seen in seed_objects), default=0)
    if best <= 0:
        return False
    floor = best if closest else 1

    def stands_for_answer(seen: SeenObject) -> bool:
        if seen.level >= floor:
            return True
        scored = [
            (score, seed_object)
            for seed_object in seed_objects
            if (score := object_resemblance(seed_object, seen)) is not None
        ]
        top = max((score for score, _seed_object in scored), default=None)
        return any(seed_object.level >= floor for score, seed_object in scored if score == top)

    def held(found: Iterable[SeenObject]) -> int:
        return sum(1 for seen in found if stands_for_answer(seen))

    kept, found = Counter(seed_objects), Counter(objects(doc))
    return held((found - kept).elements()) > held((kept - found).elements())


class RuleAdapter(StrEnum):
    """How a rule's check function is called.

    A rule states its adapter rather than leaving it to be recovered from the
    check function's signature: this is the value ``taskgen.core``'s reviewed
    contracts record, and an inferred one would silently follow a refactor of
    the function it describes.
    """

    RULE = "rule"
    """``check(doc, rule, *bound_arguments)``."""

    RULE_CONTEXT = "rule_context"
    """``check(doc, rule, context, *bound_arguments)``, for the few rules that
    read task resources outside the submitted package."""

    RULE_RECALCULATED = "rule_recalculated"
    """``check(doc, rule, recalculated_doc, *bound_arguments)``, for a rule that
    reads the submission's own markup but the values of the cells it names
    from LibreOffice's recalculated copy of it (see ``RuleSpec.recalculated``),
    None when the scorer was given none. The submission is the right place for
    markup a LibreOffice save drops, such as the shapes drawn over a chart."""

    DOCUMENT = "document"
    """``check(doc)``, for rules that take no parameters at all."""


@dataclass(frozen=True)
class RuleSpec:
    """One rule name bound to the check function that decides it.

    The spec is the single description of a registered rule: the scorer calls
    :meth:`evaluate`, and ``taskgen.core`` reads the same fields to confirm that
    a reviewed contract still describes the code behind the rule name.
    """

    name: str
    check_func: Callable[..., bool]
    adapter: RuleAdapter = RuleAdapter.RULE
    bound_arguments: tuple[Any, ...] = ()
    #: Whether the check reads what only an application computes -- a formula's cached result, a
    #: PivotTable's output cells. A Python authoring library leaves those unwritten, so the check
    #: is given a copy of the submission LibreOffice has recalculated (see
    #: :mod:`..recalculation`), while every other rule keeps reading the submitted bytes: the same
    #: save rewrites or drops markup those rules read. ``taskgen.core`` reads this too, and resaves
    #: a generated task's files through LibreOffice before proving such a rule on them, so a rule
    #: is proved and rewarded on the same kind of file.
    recalculated: bool = False
    #: For a rule that checks one property of an object the document already has -- a sound's
    #: start, a sparkline's colour -- whether that object is there as the application reads it.
    #: The check is false both when the property is wrong and when the object is missing or
    #: written in a form the application ignores, and only the first is a task: ``taskgen.core``
    #: requires a task's seed to have the object, so that editing the property is what the task
    #: asks. ``check(doc, rule)``; None for a rule whose task may create what it checks.
    target: Callable[[OpenXmlPackage, RuleDefinition], bool] | None = None

    @property
    def reads_recalculated(self: Self) -> bool:
        """Whether the check reads anything from LibreOffice's recalculated copy of the submission."""
        return self.recalculated or self.adapter == RuleAdapter.RULE_RECALCULATED

    def evaluate(
        self: Self,
        doc: OpenXmlPackage,
        rule: RuleDefinition,
        context: RuleContext,
        recalculated_doc: OpenXmlPackage | None = None,
    ) -> bool:
        """Run the check function and read its verdict as pass or fail.

        ``recalculated_doc`` is handed only to a ``rule_recalculated`` check.

        A check answers only that question. Whether the scorer could reach a
        verdict at all is the caller's concern, so a check that raises is left
        to propagate rather than being turned into a failing verdict here.
        """
        if self.adapter == RuleAdapter.DOCUMENT:
            verdict = self.check_func(doc)
        elif self.adapter == RuleAdapter.RULE_CONTEXT:
            verdict = self.check_func(doc, rule, context, *self.bound_arguments)
        elif self.adapter == RuleAdapter.RULE_RECALCULATED:
            verdict = self.check_func(doc, rule, recalculated_doc, *self.bound_arguments)
        elif self.adapter == RuleAdapter.RULE:
            verdict = self.check_func(doc, rule, *self.bound_arguments)
        else:
            raise ValueError(f"unsupported rule adapter: {self.adapter!r}")
        if type(verdict) is not bool:
            raise TypeError(
                f"officerl_rules check {self.name!r} returned "
                f"{type(verdict).__name__}, expected bool"
            )
        return verdict


def stated_choice(value: object, allowed: Sequence[str], default: str = "") -> str:
    """One choice a task stated, or "" when the rule cannot read it.

    A rule that cannot read its own parameter has to fail the assertion *and*
    its negation. Falling through to ``False`` looks like the same thing until
    the task states ``expected_*: false``, and then "the border is not double"
    is reported for a side that does not exist -- a wrong answer wearing the
    shape of a right one. Returning "" here lets the caller reject both.
    """
    text = default if value is None else str(value)
    return text if text in allowed else ""


TEXT_RELATIONS = ("contains_any", "contains_all", "equals", "absent")
"""How a run of text can be asked to stand to the values a task names:
holding one of them, holding all of them, being one of them, or none."""


# How close two measurements count as the same measurement. A tolerance is a
# grading decision rather than a fact about the format, so it is stated once
# for each quantity and not once for each module: the same length asked for in
# two apps is judged the same way.
POINT_TOLERANCE = 0.05
"""Half of a tenth-point task increment, placing the equality boundary at
the midpoint between neighboring one-decimal point values."""
CENTIMETER_TOLERANCE = 0.05
"""Half a millimetre, which is as precisely as a length is asked for."""
CHARACTER_TOLERANCE = 0.01
"""The comparison window for a width or indent expressed in characters."""
WHOLE_PERCENT_TOLERANCE = 0.5
"""The scoring window for percentage assertions intentionally judged at
whole-percent granularity. Higher-resolution properties use a narrower,
property-specific tolerance instead."""
THOUSANDTH_PERCENT_TOLERANCE = 0.0005
"""Half of the 0.001 percentage-point unit used by DrawingML and wp14
percentage values, placing the equality boundary between adjacent encodings."""
DEGREE_TOLERANCE = 0.1
"""A rotation is stored as a whole number of sixty-thousandths of a degree, so
an angle the author set comes back exactly and this only absorbs the division."""
MULTIPLE_TOLERANCE = 0.01
"""Line spacing given as a multiple is stored in two-hundred-fortieths of a
line or in thousandths of a percent, both of which carry two decimals exactly."""
CHART_VALUE_TOLERANCE = 1e-6
"""Chart values retain the decimal the author entered; this only absorbs
floating-point representation when comparing equivalent numeric spellings."""
FRACTION_TOLERANCE = 1e-5
"""The comparison window for a normalized value between zero and one."""
TINTED_COLOR_CHANNEL_TOLERANCE = 2
"""How far apart per channel two renderings of one tinted theme colour are.

Excel's palette computes a tint in whole steps of a 240-step HLS scale, and
LibreOffice computes it in continuous HLS; one step of lightness is just over
one unit of a channel, so after both round the same swatch lands up to two
units apart. Either is what a user sees for the colour the file states, so a
colour :func:`spreadsheet_tint_rgb` derived is compared with this tolerance."""


def norm_key(value: object) -> str:
    """Normalize a value for key-style comparisons."""
    return normalize_text(None if value is None else str(value)).casefold()


def compare_text(
    actual: str | None,
    expected: str | None,
    compare_kind: Compare = Compare.EQUALS,
) -> bool:
    """Compare text with whitespace and format characters removed, letter case and typography folded.

    Typography is folded as :func:`normalize_text` does it: a curly quote is
    the straight one typed for it, an en dash a hyphen, ``½`` ``1/2``.

    Empty text on either side is nothing to compare, so every relation fails
    on it, the negations included: a value that is not there does not pass
    "does not contain" by having been deleted.
    """
    actual_norm = norm_key(actual)
    expected_norm = norm_key(expected)
    if not expected_norm or not actual_norm:
        return False
    if compare_kind == Compare.CONTAINS:
        return expected_norm in actual_norm
    if compare_kind == Compare.NOT_CONTAINS:
        return expected_norm not in actual_norm
    equivalent = actual_norm == expected_norm
    if compare_kind == Compare.EQUALS:
        return equivalent
    if compare_kind == Compare.NOT_EQUALS:
        return not equivalent
    raise ValueError(f"unsupported text comparison: {compare_kind.value}")


COUNT_COMPARISONS = frozenset(
    {
        Compare.EQUALS,
        Compare.NOT_EQUALS,
        Compare.LESS_THAN,
        Compare.LESS_OR_EQUAL,
        Compare.GREATER_THAN,
        Compare.GREATER_OR_EQUAL,
    }
)


def compare_count(
    actual: int,
    expected: object,
    comparison: object = Compare.EQUALS,
) -> bool:
    """Compare a nonnegative count through an explicit numeric relation."""
    if isinstance(expected, bool) or not isinstance(expected, int) or expected < 0:
        return False
    relation = Compare(str(comparison))
    if relation not in COUNT_COMPARISONS:
        raise ValueError(f"unsupported count comparison: {relation.value}")
    return compare_number(
        actual,
        expected,
        relation,
        0,
    )


FONT_ALIASES: dict[str, set[str]] = {
    "simsun": {"simsun", "songti", "宋体"},
    "simhei": {"simhei", "heiti", "黑体"},
    "kaiti": {"kaiti", "楷体", "楷体_gb2312"},
    "fangsong": {"fangsong", "仿宋", "仿宋_gb2312"},
    "microsoftyahei": {"microsoftyahei", "微软雅黑"},
    "nsimsun": {"nsimsun", "新宋体"},
    "lisu": {"lisu", "隶书"},
    "youyuan": {"youyuan", "幼圆"},
    "dengxian": {"dengxian", "等线"},
    "dengxianlight": {"dengxianlight", "等线light"},
    "stxihei": {"stxihei", "华文细黑"},
    "stkaiti": {"stkaiti", "华文楷体"},
    "stsong": {"stsong", "华文宋体"},
    "stfangsong": {"stfangsong", "华文仿宋"},
    "stzhongsong": {"stzhongsong", "华文中宋"},
    "stheiti": {"stheiti", "华文黑体"},
    "stliti": {"stliti", "华文隶书"},
    "stxingkai": {"stxingkai", "华文行楷"},
    "stxinwei": {"stxinwei", "华文新魏"},
    "stcaiyun": {"stcaiyun", "华文彩云"},
    "sthupo": {"sthupo", "华文琥珀"},
    "fzshuti": {"fzshuti", "方正舒体"},
    "fzyaoti": {"fzyaoti", "方正姚体"},
    "arial": {"arial", "liberationsans"},
    "timesnewroman": {"timesnewroman", "liberationserif"},
    "couriernew": {"couriernew", "liberationmono"},
    "calibri": {"calibri", "carlito"},
    "cambria": {"cambria", "caladea"},
}
"""Each font's English and Chinese names, keyed by its English name; Office lists a font under
either, by the language of the system it runs on, and draws the same face for both.

The last entries pair a Microsoft font with the metric-compatible clone LibreOffice ships for it
(Liberation Sans for Arial, Carlito for Calibri, and so on). LibreOffice draws the clone where the
Microsoft font is not installed and writes the Microsoft name back on save, so a run set in either
is laid out alike and one save turns the clone's name into the other: the pair is one face."""


def canonical_font(value: str | None) -> str:
    """Return the canonical key for a font name."""
    text = norm_key(value).replace(" ", "").replace("-", "").replace("_gb2312", "")
    text = text.replace(",", "")
    return text.strip("'\"")


def font_aliases(value: str | None) -> set[str]:
    """Return accepted aliases for a font name, whichever of its names it is."""
    canonical = canonical_font(value)
    aliases = {canonical} if canonical else set()
    aliases.update(FONT_ALIASES.get(font_identity(value), set()))
    return {canonical_font(alias) for alias in aliases if alias}


def font_identity(value: str | None) -> str:
    """One key for a font and every alias of it, so that ``宋体`` and ``SimSun`` are one key."""
    canonical = canonical_font(value)
    return next(
        (
            name
            for name, aliases in FONT_ALIASES.items()
            if canonical in {canonical_font(alias) for alias in aliases}
        ),
        canonical,
    )


def compare_font(
    actual: str | None,
    expected: str | None,
    compare_kind: Compare = Compare.EQUALS,
) -> bool:
    """Compare font names through explicit aliases and equality relations.

    A font name that is empty on either side is one the caller could not
    read, so both relations fail on it rather than ``not_equals`` passing.
    """
    if compare_kind not in {Compare.EQUALS, Compare.NOT_EQUALS}:
        raise ValueError(f"unsupported font comparison: {compare_kind.value}")
    actual_aliases = font_aliases(actual)
    expected_aliases = font_aliases(expected)
    if not (actual_aliases and expected_aliases):
        return False
    matched = bool(actual_aliases & expected_aliases)
    if compare_kind == Compare.NOT_EQUALS:
        return not matched
    return matched


def compare_color(
    actual: str | None,
    expected: str | None,
    compare_kind: Compare = Compare.EQUALS,
    *,
    legal_values: Mapping[str, str] | None = None,
    channel_tolerance: int = 0,
) -> bool:
    """Compare OOXML color values through aliases and equality relations.

    ``legal_values`` is the value set the attribute ``actual`` was read from
    allows, mapped to the colour each value paints, for an attribute whose
    schema type is an enumeration rather than a hex colour (``w:highlight``
    is one). A value outside it is one Office does not paint at all, so it
    fails the comparison and its negation alike instead of being read as the
    hex it happens to spell.

    ``channel_tolerance`` is how far apart, per 0-255 channel, two hex
    colours may be and still count as the same colour. It is for a colour the
    scorer derived rather than read, such as a tinted theme colour, where two
    applications round the same derivation differently.

    A colour on either side that is empty or is neither a hex colour nor a
    colour name (``GG0000``) is one the caller could not read, so both
    relations fail on it. A ``legal_values`` value that paints nothing, such
    as highlight ``none``, is read: it is no colour, and differs from any.
    """
    if compare_kind not in {Compare.EQUALS, Compare.NOT_EQUALS}:
        raise ValueError(f"unsupported color comparison: {compare_kind.value}")
    expected = _comparable_color(expected)
    if not _readable_color(expected):
        return False
    if legal_values is not None:
        stated = str(actual or "").strip()
        if stated not in legal_values:
            return False
        actual = _comparable_color(legal_values[stated])
        if actual and not _readable_color(actual):
            return False
    else:
        actual = _comparable_color(actual)
        if not _readable_color(actual):
            return False
    matched = bool(actual) and (
        actual == expected
        or _channels_close(actual, expected, channel_tolerance)
    )
    if compare_kind == Compare.NOT_EQUALS:
        return not matched
    return matched


def _comparable_color(value: str | None) -> str:
    """One colour spelled as compare_color compares it: aliased, alpha dropped."""
    text = canonical_ooxml_color(value)
    if _HEX_ARGB.fullmatch(text):
        return text[-6:]
    return text


_HEX_RGB = re.compile(r"[0-9A-F]{6}")
_HEX_ARGB = re.compile(r"[0-9A-F]{8}")
_COLOR_NAMES = frozenset(
    {"AUTO", "BG1", "BG2", "TX1", "TX2", "LT1", "LT2", "DK1", "DK2", "HLINK", "FOLHLINK", "PHCLR"}
    | {f"ACCENT{number}" for number in range(1, 7)}
)
"""The colour names compare_color reads besides hex: ``auto`` and the
DrawingML scheme slots, as :func:`canonical_ooxml_color` spells them."""


def _readable_color(value: str) -> bool:
    """Whether one colour, spelled as :func:`_comparable_color` returns it, names a colour."""
    return bool(_HEX_RGB.fullmatch(value)) or value in _COLOR_NAMES


def _channels_close(actual: str, expected: str, tolerance: int) -> bool:
    """Whether two six-digit hex colours agree within ``tolerance`` per channel."""
    if tolerance <= 0 or not (_HEX_RGB.fullmatch(actual) and _HEX_RGB.fullmatch(expected)):
        return False
    return all(
        abs(int(actual[start : start + 2], 16) - int(expected[start : start + 2], 16)) <= tolerance
        for start in (0, 2, 4)
    )


WORD_HIGHLIGHT_COLORS: dict[str, str] = {
    "black": "000000",
    "blue": "0000FF",
    "cyan": "00FFFF",
    "green": "00FF00",
    "magenta": "FF00FF",
    "red": "FF0000",
    "yellow": "FFFF00",
    "white": "FFFFFF",
    "darkBlue": "000080",
    "darkCyan": "008080",
    "darkGreen": "008000",
    "darkMagenta": "800080",
    "darkRed": "800000",
    "darkYellow": "808000",
    "darkGray": "808080",
    "lightGray": "C0C0C0",
    "none": "",
}
"""``ST_HighlightColor``: every value ``w:highlight@w:val`` may take, and the
colour Word paints for it. ``none`` paints nothing. The enumeration is the
whole value space -- a hex written there is not a highlight -- so pass this as
``legal_values`` when comparing one."""


def theme_scheme_rgb(theme: ET.Element | None, slot: str) -> str:
    """The six-digit hex one ``a:clrScheme`` slot of a theme part defines.

    ``slot`` is the scheme's own element name (``dk1``, ``accent1``,
    ``hlink``); mapping an application's theme index or ``clrMap`` alias to
    it is the caller's. A slot stated as a system colour paints the system
    colour LibreOffice paints (:func:`drawing_system_color_rgb`).
    """
    elements = first_child(theme, "themeElements", ns=DRAWINGML_NS)
    scheme = first_child(elements, "clrScheme", ns=DRAWINGML_NS)
    entry = first_child(scheme, slot, ns=DRAWINGML_NS)
    srgb = first_child(entry, "srgbClr", ns=DRAWINGML_NS)
    if srgb is not None:
        value = unqualified_attr(srgb, "val", "").upper()
    else:
        system = first_child(entry, "sysClr", ns=DRAWINGML_NS)
        value = drawing_system_color_rgb(system) if system is not None else ""
    return value if _HEX_RGB.fullmatch(value) else ""


SPREADSHEET_THEME_COLOR_SLOTS = (
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)
"""The ``a:clrScheme`` slot each SpreadsheetML ``@theme`` index names.

The first four are light-dark pairs, the reverse of the order the scheme
itself lists them in (``dk1`` first), so indexing the scheme's children by
position reads ``theme="1"`` -- Excel's default black text -- as white."""


def spreadsheet_theme_slot(index: object) -> str:
    """The clrScheme slot a SpreadsheetML ``@theme`` value names, or ""."""
    number = xsd_unsigned_int_value(None if index is None else str(index))
    if number is None or number >= len(SPREADSHEET_THEME_COLOR_SLOTS):
        return ""
    return SPREADSHEET_THEME_COLOR_SLOTS[number]


SPREADSHEET_INDEXED_COLORS: tuple[str, ...] = (
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
    "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
    "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
    "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
    "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
    "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
)
"""The legacy palette an ``@indexed`` colour indexes when the workbook's
``styles.xml`` states no ``colors/indexedColors`` of its own."""

SPREADSHEET_SYSTEM_INDEXED_COLORS = {64: "000000", 65: "FFFFFF"}
"""Indexes 64 and 65 name the system foreground and background -- window text
and window -- which the default desktop scheme paints black and white."""


def spreadsheet_indexed_rgb(index: object, palette: Sequence[str] = ()) -> str:
    """The six-digit hex a SpreadsheetML ``@indexed`` colour paints, or "".

    ``palette`` is the workbook's own ``indexedColors`` list, in order, when
    it states one; it replaces the legacy palette rather than extending it.
    """
    number = xsd_unsigned_int_value(None if index is None else str(index))
    if number is None:
        return ""
    if number in SPREADSHEET_SYSTEM_INDEXED_COLORS:
        return SPREADSHEET_SYSTEM_INDEXED_COLORS[number]
    colors = [_comparable_color(value) for value in palette] or SPREADSHEET_INDEXED_COLORS
    if number >= len(colors):
        return ""
    return colors[number] if _HEX_RGB.fullmatch(colors[number]) else ""


def scale_luminance(rgb: str, factor: float, offset: float = 0.0) -> str:
    """One hex colour with its HLS lightness scaled by ``factor`` and moved by ``offset``.

    Every tint or shade Office states is this one operation with different
    numbers: DrawingML ``lumMod``/``lumOff``, a SpreadsheetML ``@tint`` and
    WordprocessingML ``themeTint``/``themeShade`` all keep hue and saturation
    and move lightness, which stays within 0..1.
    """
    text = _comparable_color(rgb)
    if not _HEX_RGB.fullmatch(text):
        return ""
    channels = [int(text[start : start + 2], 16) / 255.0 for start in (0, 2, 4)]
    hue, lightness, saturation = colorsys.rgb_to_hls(*channels)
    lightness = min(1.0, max(0.0, lightness * factor + offset))
    scaled = colorsys.hls_to_rgb(hue, lightness, saturation)
    return "".join(f"{round(channel * 255):02X}" for channel in scaled)


DRAWING_SCHEME_COLOR_SLOTS = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
"""The theme slots the text and background aliases paint with in a workbook's
drawings and charts, which map them the way Office's default colour map does."""


DRAWING_PRESET_COLORS: dict[str, str] = {
    "aliceBlue": "F0F8FF", "antiqueWhite": "FAEBD7", "aqua": "00FFFF", "aquamarine": "7FFFD4",
    "azure": "F0FFFF", "beige": "F5F5DC", "bisque": "FFE4C4", "black": "000000",
    "blanchedAlmond": "FFEBCD", "blue": "0000FF", "blueViolet": "8A2BE2", "brown": "A52A2A",
    "burlyWood": "DEB887", "cadetBlue": "5F9EA0", "chartreuse": "7FFF00", "chocolate": "D2691E",
    "coral": "FF7F50", "cornflowerBlue": "6495ED", "cornsilk": "FFF8DC", "crimson": "DC143C",
    "cyan": "00FFFF", "darkBlue": "00008B", "darkCyan": "008B8B", "darkGoldenrod": "B8860B",
    "darkGray": "A9A9A9", "darkGreen": "006400", "darkGrey": "A9A9A9", "darkKhaki": "BDB76B",
    "darkMagenta": "8B008B", "darkOliveGreen": "556B2F", "darkOrange": "FF8C00", "darkOrchid": "9932CC",
    "darkRed": "8B0000", "darkSalmon": "E9967A", "darkSeaGreen": "8FBC8F", "darkSlateBlue": "483D8B",
    "darkSlateGray": "2F4F4F", "darkSlateGrey": "2F4F4F", "darkTurquoise": "00CED1", "darkViolet": "9400D3",
    "deepPink": "FF1493", "deepSkyBlue": "00BFFF", "dimGray": "696969", "dimGrey": "696969",
    "dkBlue": "00008B", "dkCyan": "008B8B", "dkGoldenrod": "B8860B", "dkGray": "A9A9A9",
    "dkGreen": "006400", "dkGrey": "A9A9A9", "dkKhaki": "BDB76B", "dkMagenta": "8B008B",
    "dkOliveGreen": "556B2F", "dkOrange": "FF8C00", "dkOrchid": "9932CC", "dkRed": "8B0000",
    "dkSalmon": "E9967A", "dkSeaGreen": "8FBC8B", "dkSlateBlue": "483D8B", "dkSlateGray": "2F4F4F",
    "dkSlateGrey": "2F4F4F", "dkTurquoise": "00CED1", "dkViolet": "9400D3", "dodgerBlue": "1E90FF",
    "firebrick": "B22222", "floralWhite": "FFFAF0", "forestGreen": "228B22", "fuchsia": "FF00FF",
    "gainsboro": "DCDCDC", "ghostWhite": "F8F8FF", "gold": "FFD700", "goldenrod": "DAA520",
    "gray": "808080", "green": "008000", "greenYellow": "ADFF2F", "grey": "808080",
    "honeydew": "F0FFF0", "hotPink": "FF69B4", "indianRed": "CD5C5C", "indigo": "4B0082",
    "ivory": "FFFFF0", "khaki": "F0E68C", "lavender": "E6E6FA", "lavenderBlush": "FFF0F5",
    "lawnGreen": "7CFC00", "lemonChiffon": "FFFACD", "lightBlue": "ADD8E6", "lightCoral": "F08080",
    "lightCyan": "E0FFFF", "lightGoldenrodYellow": "FAFAD2", "lightGray": "D3D3D3", "lightGreen": "90EE90",
    "lightGrey": "D3D3D3", "lightPink": "FFB6C1", "lightSalmon": "FFA07A", "lightSeaGreen": "20B2AA",
    "lightSkyBlue": "87CEFA", "lightSlateGray": "778899", "lightSlateGrey": "778899",
    "lightSteelBlue": "B0C4DE", "lightYellow": "FFFFE0", "lime": "00FF00", "limeGreen": "32CD32",
    "linen": "FAF0E6", "ltBlue": "ADD8E6", "ltCoral": "F08080", "ltCyan": "E0FFFF",
    "ltGoldenrodYellow": "FAFA78", "ltGray": "D3D3D3", "ltGreen": "90EE90", "ltGrey": "D3D3D3",
    "ltPink": "FFB6C1", "ltSalmon": "FFA07A", "ltSeaGreen": "20B2AA", "ltSkyBlue": "87CEFA",
    "ltSlateGray": "778899", "ltSlateGrey": "778899", "ltSteelBlue": "B0C4DE", "ltYellow": "FFFFE0",
    "magenta": "FF00FF", "maroon": "800000", "medAquamarine": "66CDAA", "medBlue": "0000CD",
    "medOrchid": "BA55D3", "medPurple": "9370DB", "medSeaGreen": "3CB371", "medSlateBlue": "7B68EE",
    "medSpringGreen": "00FA9A", "medTurquoise": "48D1CC", "medVioletRed": "C71585",
    "mediumAquamarine": "66CDAA", "mediumBlue": "0000CD", "mediumOrchid": "BA55D3",
    "mediumPurple": "9370DB", "mediumSeaGreen": "3CB371", "mediumSlateBlue": "7B68EE",
    "mediumSpringGreen": "00FA9A", "mediumTurquoise": "48D1CC", "mediumVioletRed": "C71585",
    "midnightBlue": "191970", "mintCream": "F5FFFA", "mistyRose": "FFE4E1", "moccasin": "FFE4B5",
    "navajoWhite": "FFDEAD", "navy": "000080", "oldLace": "FDF5E6", "olive": "808000",
    "oliveDrab": "6B8E23", "orange": "FFA500", "orangeRed": "FF4500", "orchid": "DA70D6",
    "paleGoldenrod": "EEE8AA", "paleGreen": "98FB98", "paleTurquoise": "AFEEEE", "paleVioletRed": "DB7093",
    "papayaWhip": "FFEFD5", "peachPuff": "FFDAB9", "peru": "CD853F", "pink": "FFC0CB",
    "plum": "DDA0DD", "powderBlue": "B0E0E6", "purple": "800080", "red": "FF0000",
    "rosyBrown": "BC8F8F", "royalBlue": "4169E1", "saddleBrown": "8B4513", "salmon": "FA8072",
    "sandyBrown": "F4A460", "seaGreen": "2E8B57", "seaShell": "FFF5EE", "sienna": "A0522D",
    "silver": "C0C0C0", "skyBlue": "87CEEB", "slateBlue": "6A5ACD", "slateGray": "708090",
    "slateGrey": "708090", "snow": "FFFAFA", "springGreen": "00FF7F", "steelBlue": "4682B4",
    "tan": "D2B48C", "teal": "008080", "thistle": "D8BFD8", "tomato": "FF6347",
    "turquoise": "40E0D0", "violet": "EE82EE", "wheat": "F5DEB3", "white": "FFFFFF",
    "whiteSmoke": "F5F5F5", "yellow": "FFFF00", "yellowGreen": "9ACD32",
}
"""``ST_PresetColorVal``: every name an ``a:prstClr`` may take, and the sRGB it paints.

The names are the CSS/X11 colour names, so ``green`` is ``008000`` and the
pure green is ``lime``, plus the schema's abbreviated ``dk``/``lt``/``med``
forms. Two abbreviated forms paint what ECMA-376 states rather than their
CSS namesakes -- ``dkSeaGreen`` ``8FBC8B`` and ``ltGoldenrodYellow``
``FAFA78`` -- and LibreOffice paints them so. LibreOffice reads only the
abbreviated forms and paints a long ``dark``/``light``/``medium`` name, or a
``*Grey`` spelling it lacks, as its default fill, and its save writes every
preset as the ``a:srgbClr`` it painted, so a LibreOffice-saved file never
carries one. Look a name up with :func:`preset_color_rgb`."""

_PRESET_COLORS_FOLDED = {name.casefold(): rgb for name, rgb in DRAWING_PRESET_COLORS.items()}


def preset_color_rgb(name: object) -> str:
    """The six-digit hex one ``ST_PresetColorVal`` name paints, or "" for a name it lacks.

    The name is matched without regard to case, so a VML or CSS spelling of
    the same colour name (``LightGray``) is read too.
    """
    return _PRESET_COLORS_FOLDED.get(str(name or "").strip().casefold(), "")


DRAWING_COLOR_GAMMA = 2.3
"""The gamma DrawingML's linear-light colour arithmetic decodes and encodes through.

``a:tint`` and ``a:shade`` mix with white or black, ``a:inv`` inverts, and
the ``red``/``green``/``blue`` transforms set, scale and shift one channel,
in linear light rather than in the gamma-encoded sRGB value the file
states, so the value is decoded, changed and encoded again; an
``a:scrgbClr`` states its channels in linear light, and ``a:gamma`` and
``a:invGamma`` apply the curve itself. LibreOffice decodes with this single
power curve rather than the piecewise sRGB one."""

_ALPHA_TRANSFORMS = frozenset({"alpha", "alphaMod", "alphaOff"})
_LIGHTNESS_TRANSFORMS = frozenset({"lumMod", "lumOff", "lum"})
_SATURATION_TRANSFORMS = frozenset({"satMod", "satOff", "sat"})
_MIX_TRANSFORMS = frozenset({"tint", "shade"})
_HUE_TRANSFORMS = frozenset({"hueMod", "hueOff", "hue"})
_CHANNEL_TRANSFORMS = {
    f"{channel}{step}": (index, step)
    for index, channel in enumerate(("red", "green", "blue"))
    for step in ("", "Mod", "Off")
}
"""``a:red``/``a:redMod``/``a:redOff`` and their green and blue namesakes:
the channel each sets, scales or shifts, and which of the three it does."""
_AMOUNTLESS_TRANSFORMS = frozenset({"gamma", "invGamma", "comp", "inv", "gray"})
DRAWING_ANGLE_UNITS_PER_TURN = 21600000
"""A DrawingML angle is stated in sixty-thousandths of a degree."""
GRAY_CHANNEL_WEIGHTS = (22, 72, 6)
"""The percentages of red, green and blue ``a:gray`` sums into one grey, as
LibreOffice weighs them."""

DRAWING_SYSTEM_COLORS: dict[str, str] = {
    "3dDkShadow": "716F64", "3dLight": "F1EFE2", "activeBorder": "D4D0C8", "activeCaption": "0054E3",
    "appWorkspace": "808080", "background": "004E98", "btnFace": "ECE9D8", "btnHighlight": "FFFFFF",
    "btnShadow": "ACA899", "btnText": "000000", "captionText": "FFFFFF", "gradientActiveCaption": "3D95FF",
    "gradientInactiveCaption": "D8E4F8", "grayText": "ACA899", "highlight": "316AC5",
    "highlightText": "FFFFFF", "hotLight": "000080", "inactiveBorder": "D4D0C8",
    "inactiveCaption": "7A96DF", "inactiveCaptionText": "D8E4F8", "infoBk": "FFFFE1", "infoText": "000000",
    "menu": "FFFFFF", "menuBar": "ECE9D8", "menuHighlight": "316AC5", "menuText": "000000",
    "scrollBar": "D4D0C8", "window": "FFFFFF", "windowFrame": "000000", "windowText": "000000",
}
"""``ST_SystemColorVal``: every name an ``a:sysClr`` may take, and the sRGB
LibreOffice paints it with.

A system colour is the one the viewing system's settings give. Office
saves the one it painted on the authoring machine as ``lastClr``, but every
application paints the colour of the system it runs on: LibreOffice paints
these fixed values whatever ``lastClr`` says, and they are the usual Windows
ones for the text and window colours (``windowText`` black, ``window``
white)."""


def drawing_system_color_rgb(color: ET.Element | None) -> str:
    """The six-digit hex one ``a:sysClr`` paints.

    A name :data:`DRAWING_SYSTEM_COLORS` lists paints its colour there, as
    LibreOffice paints it whatever ``lastClr`` says; only a name it does not
    know falls back to the ``lastClr`` the file was saved with.
    """
    known = DRAWING_SYSTEM_COLORS.get(unqualified_attr(color, "val", ""), "")
    if known:
        return known
    last = _comparable_color(unqualified_attr(color, "lastClr", ""))
    return last if _HEX_RGB.fullmatch(last) else ""


def _linear_channels(channels: Iterable[float]) -> list[float]:
    return [min(1.0, max(0.0, channel)) ** DRAWING_COLOR_GAMMA for channel in channels]


def _encoded_channels(channels: Iterable[float]) -> list[float]:
    return [min(1.0, max(0.0, channel)) ** (1 / DRAWING_COLOR_GAMMA) for channel in channels]


def _hex_channels(channels: Iterable[float]) -> str:
    return "".join(f"{round(min(1.0, max(0.0, channel)) * 255):02X}" for channel in channels)


def _amountless_transformed(kind: str, channels: list[float]) -> list[float]:
    """``channels`` under one transform that states no amount: a gamma step, complement, inverse or grey."""
    if kind == "gamma":
        return [channel ** (1 / DRAWING_COLOR_GAMMA) for channel in channels]
    if kind == "invGamma":
        return [channel**DRAWING_COLOR_GAMMA for channel in channels]
    if kind == "inv":
        return _encoded_channels(1 - channel for channel in _linear_channels(channels))
    if kind == "comp":
        hue, lightness, saturation = colorsys.rgb_to_hls(*channels)
        return list(colorsys.hls_to_rgb((hue + 0.5) % 1.0, lightness, saturation))
    # gray: LibreOffice sums whole 0-255 channel values and drops the fraction.
    weighted = sum(weight * channel * 255 for weight, channel in zip(GRAY_CHANNEL_WEIGHTS, channels))
    return [math.floor(weighted / 100 + 1e-6) / 255] * 3


def drawing_color_transformed(rgb: str, color: ET.Element) -> str:
    """The hex ``rgb`` becomes under the transforms ``color`` carries, applied in order, or "".

    ``lumMod``/``lumOff``/``lum`` scale, shift and set HLS lightness, which is
    what the colour picker's "Lighter 40%" and "Darker 25%" write;
    ``satMod``/``satOff``/``sat`` do the same to HLS saturation, which theme
    styles use, and ``hueMod``/``hueOff``/``hue`` to the hue, which Word's
    SmartArt colours write as zero offsets, while ``comp`` turns the hue
    half a turn. ``tint`` and ``shade`` mix with white and black, ``inv``
    inverts, and ``red``/``green``/``blue`` and their ``Mod``/``Off`` forms
    set, scale and shift one channel, all in linear light; ``gamma`` and
    ``invGamma`` encode and decode through :data:`DRAWING_COLOR_GAMMA`, and
    ``gray`` sums the channels by :data:`GRAY_CHANNEL_WEIGHTS`. An alpha sets
    only transparency and is skipped. The arithmetic stays in floats across
    the chain and rounds once, as LibreOffice paints it, except that ``gray``
    drops the fraction of its whole-number sum as LibreOffice does. A transform outside
    the schema's, or one whose amount cannot be read, leaves the colour
    unresolved: "".
    """
    text = _comparable_color(rgb)
    if not _HEX_RGB.fullmatch(text):
        return ""
    channels = [int(text[start : start + 2], 16) / 255.0 for start in (0, 2, 4)]
    for transform in child_elements(color):
        kind = local_name(transform.tag)
        if kind in _ALPHA_TRANSFORMS:
            continue
        if kind in _AMOUNTLESS_TRANSFORMS:
            channels = _amountless_transformed(kind, channels)
            continue
        amount = dml_percentage_value(unqualified_attr(transform, "val", ""))
        if amount is None:
            return ""
        amount = float(amount) / 100000
        if kind in _LIGHTNESS_TRANSFORMS or kind in _SATURATION_TRANSFORMS or kind in _HUE_TRANSFORMS:
            hue, lightness, saturation = colorsys.rgb_to_hls(*channels)
            if kind in _LIGHTNESS_TRANSFORMS:
                lightness = {"lumMod": lightness * amount, "lumOff": lightness + amount, "lum": amount}[kind]
            elif kind in _SATURATION_TRANSFORMS:
                saturation = {"satMod": saturation * amount, "satOff": saturation + amount, "sat": amount}[kind]
            else:
                # hueOff and hue state an angle; read back from the percentage scale.
                turn = amount * 100000 / DRAWING_ANGLE_UNITS_PER_TURN
                hue = {"hueMod": hue * amount, "hueOff": hue + turn, "hue": turn}[kind] % 1.0
            channels = list(
                colorsys.hls_to_rgb(hue, min(1.0, max(0.0, lightness)), min(1.0, max(0.0, saturation)))
            )
        elif kind in _MIX_TRANSFORMS:
            amount = min(1.0, max(0.0, amount))
            linear = _linear_channels(channels)
            if kind == "tint":
                mixed = [1 - (1 - channel) * amount for channel in linear]
            else:
                mixed = [channel * amount for channel in linear]
            channels = _encoded_channels(mixed)
        elif kind in _CHANNEL_TRANSFORMS:
            index, step = _CHANNEL_TRANSFORMS[kind]
            linear = _linear_channels(channels)
            linear[index] = {"": amount, "Mod": linear[index] * amount, "Off": linear[index] + amount}[step]
            channels = _encoded_channels(linear)
        else:
            return ""
    return _hex_channels(channels)


def _scrgb_color_rgb(color: ET.Element) -> str:
    """The hex an ``a:scrgbClr`` paints: its ``r``/``g``/``b`` percentages are linear light."""
    amounts = [dml_percentage_value(unqualified_attr(color, name, "")) for name in ("r", "g", "b")]
    if None in amounts:
        return ""
    return _hex_channels(_encoded_channels(float(amount) / 100000 for amount in amounts))


def _hsl_color_rgb(color: ET.Element) -> str:
    """The hex an ``a:hslClr`` paints: a hue angle, and saturation and lightness percentages."""
    hue = xsd_int_value(unqualified_attr(color, "hue", ""))
    saturation, lightness = (
        dml_percentage_value(unqualified_attr(color, name, "")) for name in ("sat", "lum")
    )
    if hue is None or saturation is None or lightness is None:
        return ""
    return _hex_channels(
        colorsys.hls_to_rgb(
            hue / DRAWING_ANGLE_UNITS_PER_TURN % 1.0,
            min(1.0, max(0.0, float(lightness) / 100000)),
            min(1.0, max(0.0, float(saturation) / 100000)),
        )
    )


def drawing_color_rgb(color: ET.Element, theme: ET.Element | None) -> tuple[str, bool]:
    """The hex colour one DrawingML colour element paints, and whether a step derived it.

    ``theme`` is the theme part a scheme colour is looked up in, a preset
    colour is looked up in :data:`DRAWING_PRESET_COLORS`, and a system
    colour is :func:`drawing_system_color_rgb`'s. An
    ``a:scrgbClr`` or ``a:hslClr`` is converted to sRGB, which is a derived
    colour. The transforms the element carries are applied by
    :func:`drawing_color_transformed`; a colour they change is derived too.
    A derived colour is compared with :data:`TINTED_COLOR_CHANNEL_TOLERANCE`,
    since two applications round the same step differently.

    A colour carrying a transform :func:`drawing_color_transformed` does not
    apply is not resolved and reads as "".
    """
    name = local_name(color.tag)
    value = unqualified_attr(color, "val", "")
    converted = False
    if name == "srgbClr":
        base = value
    elif name == "schemeClr":
        base = theme_scheme_rgb(theme, DRAWING_SCHEME_COLOR_SLOTS.get(value, value))
    elif name == "sysClr":
        base = drawing_system_color_rgb(color)
    elif name == "prstClr":
        base = preset_color_rgb(value)
    elif name == "scrgbClr":
        base, converted = _scrgb_color_rgb(color), True
    elif name == "hslClr":
        base, converted = _hsl_color_rgb(color), True
    else:
        return "", False
    if not base:
        return "", False
    if all(local_name(transform.tag) in _ALPHA_TRANSFORMS for transform in child_elements(color)):
        return base, converted
    painted = drawing_color_transformed(base, color)
    return painted, converted or painted != _comparable_color(base)


def spreadsheet_tint_rgb(rgb: str, tint: float) -> str:
    """One hex colour lightened (``tint`` > 0) or darkened (< 0) by a SpreadsheetML tint.

    A negative tint scales lightness by ``1 + tint``; a positive one moves it
    that fraction of the way to white. Compare the result with
    :data:`TINTED_COLOR_CHANNEL_TOLERANCE`, since Excel rounds the same
    arithmetic on a coarser scale.
    """
    if not math.isfinite(tint) or not -1.0 <= tint <= 1.0:
        return ""
    if tint < 0:
        return scale_luminance(rgb, 1.0 + tint)
    return scale_luminance(rgb, 1.0 - tint, tint)


def spreadsheet_color_rgb(
    color: ET.Element | None,
    theme: ET.Element | None,
    palette: Sequence[str] = (),
) -> str:
    """The six-digit hex one SpreadsheetML ``CT_Color`` paints, or "" when it names none.

    ``theme`` is the workbook's theme part and ``palette`` its
    ``indexedColors``. When one element carries more than one colour source
    they are taken in the order Excel paints them -- ``@theme``, then
    ``@rgb``, then ``@indexed`` -- and ``@tint`` applies to whichever one
    wins. ``@auto`` names no fixed colour, so it reads as "".
    """
    if color is None:
        return ""
    theme_index = unqualified_attr(color, "theme", None)
    rgb = unqualified_attr(color, "rgb", None)
    indexed = unqualified_attr(color, "indexed", None)
    if theme_index is not None:
        base = theme_scheme_rgb(theme, spreadsheet_theme_slot(theme_index))
    elif rgb is not None:
        text = _comparable_color(rgb)
        base = text if _HEX_RGB.fullmatch(text) else ""
    elif indexed is not None:
        base = spreadsheet_indexed_rgb(indexed, palette)
    else:
        return ""
    tint_text = unqualified_attr(color, "tint", None)
    if not base or tint_text is None:
        return base
    tint = finite_float_text(tint_text)
    if tint is None:
        return ""
    return base if tint == 0 else spreadsheet_tint_rgb(base, tint)


FILE_URL = re.compile(r"(?i)^file:(?://(?:localhost)?)?")
"""The ``file:`` scheme and the empty or ``localhost`` authority a file URL names its path after."""
ABSOLUTE_FILE_PATH = re.compile(r"^(?:/|[a-z]:/)", re.IGNORECASE)
"""A path that starts at a root: ``/``, a UNC ``//server`` or a drive letter."""


def file_path_key(value: object) -> str | None:
    """The path a link to a file names, spelled as it is compared, or None for a link to anything else.

    A file is linked by a ``file:`` URL, by a Windows path, or by a path
    relative to the document. Percent-escapes are decoded, separators are
    forward slashes, a leading ``./`` goes, and case is folded, since the
    Windows file system Office runs on does not tell ``Report.docx`` from
    ``report.docx``. A value with another scheme is not a file; a drive
    letter is not a scheme.
    """
    text = unquote(str(value or "").strip()).replace("\\", "/")
    if FILE_URL.match(text):
        text = FILE_URL.sub("", text)
        if re.match(r"(?i)^/[a-z]:/", text):
            text = text[1:]
    elif re.match(r"(?i)^[a-z][a-z0-9+.-]+:", text):
        return None
    text = re.sub(r"^(?:\./)+", "", text)
    return text.casefold() or None


def url_key(value: object) -> str:
    """One hyperlink target spelled as it is compared.

    Percent-escapes are decoded: Office and LibreOffice store a spaced or
    non-ASCII address escaped, and a task names it as a reader sees it. The
    scheme and host are case-insensitive, ``http`` and ``https`` reach the
    same page for a task's purposes, and a trailing slash names the same
    resource. A web address with an empty path before its query or fragment
    names the root path, ``/``, which LibreOffice writes into it on save:
    ``example.com?q=1`` is ``example.com/?q=1``. The path, query and fragment
    are otherwise kept as written. A
    mail link is the recipients it writes to, without ``mailto:`` and the
    query that prefills a subject or body, and case folded; a ``file:`` URL
    is its path (:func:`file_path_key`).

    The key of a web address is spelled like the key of the same text with
    no scheme, which Office and LibreOffice open as a file relative to the
    document when a file stores it: ``www.example.com`` is a file named so,
    not the site. The key alone does not tell the two apart, so compare
    targets with :func:`urls_match`.
    """
    text = unquote(str(value or "").strip())
    if re.match(r"(?i)^mailto:", text):
        return text[len("mailto:"):].split("?", 1)[0].strip().casefold()
    if FILE_URL.match(text):
        return file_path_key(text) or ""
    web = WEB_URL.match(text) is not None or _schemeless_address_scheme(value) is WEB_URL
    text = WEB_URL.sub("", text)
    host, rest = re.match(r"([^/?#]*)(.*)", text, re.DOTALL).groups()
    if web and rest[:1] in ("?", "#"):
        rest = "/" + rest
    return (host.casefold() + rest).rstrip("/")


def urls_match(actual: object, expected: object) -> bool:
    """Whether a stated hyperlink target is the one a task names.

    Both sides are compared whole after :func:`url_key`. A missing target
    never matches, and neither does one that only begins or ends like the
    expected URL, since a site root or a truncated address opens a different
    page. A link to a file is the one exception: a relative path names the
    file at that path from the document's folder, and LibreOffice rewrites a
    relative link as an absolute ``file:`` URL when it saves the document
    elsewhere, so an absolute path ending in the relative one names it too.
    Two relative paths are compared as the file paths they are, so
    ``./a.docx`` and ``a.docx``, or ``docs\\a.docx`` and ``docs/a.docx``,
    name one file.

    ``actual`` is the target the file stores and ``expected`` the one the
    task names, and the two are read differently in one respect. A stored
    target is a web address only when it states ``http`` or ``https``, and a
    mail address only when it states ``mailto:``: one with no scheme is a
    relative file path to Office and LibreOffice, which LibreOffice saves as
    ``../www.example.com``, so it never matches a web or mail address the
    task names, however its text reads. A task may name a web address
    without its scheme (``example.com/my page``) or a mail address without
    ``mailto:``, as a reader does (:func:`_schemeless_address_scheme`), and
    only a target stating that scheme answers it. The other way round, a
    target stating ``http``, ``https`` or ``mailto:`` opens a browser or a
    mail window, never a file, so it does not answer a file the task names:
    ``http://budget.xlsx`` is not ``budget.xlsx``.
    """
    actual_key = url_key(actual)
    expected_key = url_key(expected)
    if not actual_key or not expected_key:
        return False
    stated = unquote(str(expected).strip())
    stored = unquote(str(actual).strip())
    scheme = _schemeless_address_scheme(expected) or next(
        (scheme for scheme in (WEB_URL, MAIL_URL) if scheme.match(stated)), None
    )
    if scheme is not None:
        return actual_key == expected_key and scheme.match(stored) is not None
    if WEB_URL.match(stored) or MAIL_URL.match(stored):
        return False
    if actual_key == expected_key:
        return True
    actual_path = file_path_key(actual)
    expected_path = file_path_key(expected)
    if actual_path is None or expected_path is None:
        return False
    if not any(
        FILE_URL.match(str(value).strip()) or ABSOLUTE_FILE_PATH.match(path)
        for value, path in ((actual, actual_path), (expected, expected_path))
    ):
        return actual_path == expected_path
    return actual_path == expected_path or any(
        not ABSOLUTE_FILE_PATH.match(relative) and whole.endswith("/" + relative)
        for whole, relative in ((actual_path, expected_path), (expected_path, actual_path))
    )


WEB_URL = re.compile(r"(?i)^https?://")
"""The ``http`` or ``https`` scheme that makes a target a web address."""

MAIL_URL = re.compile(r"(?i)^mailto:")
"""The ``mailto:`` scheme that makes a target a mail address."""

LINKED_FILE_EXTENSIONS = frozenset(
    """doc docx docm dot dotx dotm xls xlsx xlsm xlsb xlt xltx xltm csv ppt pptx pptm pps ppsx
    pot potx potm odt ods odp odg rtf txt pdf htm html mht mhtml xml json md png jpg jpeg gif bmp
    tif tiff svg emf wmf ico mp3 mp4 wav wma m4a avi mov wmv mkv zip rar 7z exe msg eml vsd vsdx
    one pub accdb mdb log ini""".split()
)
"""The extensions of the files a document links to, which end a file name
the way a top-level domain ends a host name."""

WEB_TOP_LEVEL_DOMAINS = frozenset(
    """com net org edu gov mil int info biz name pro aero asia cat coop jobs mobi museum post tel
    travel app dev page blog cloud online site store shop tech xyz top club live news today world
    global life link website space art academy agency studio media network solutions services
    company group center email events foundation institute international press social software
    systems team tools wiki work works zone bio eco health law music film games fun guru school
    university""".split()
)
"""The generic top-level domains a site is commonly named under. A two-letter
label is a country's domain; a longer one that is not listed here ends a file
name rather than a host name (``design.psd``, ``talk.key``)."""

_HOST_NAME = re.compile(r"(?i)^(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+([a-z]{2,63})(?::\d+)?$")
_MAIL_ADDRESS = re.compile(r"(?i)^[^\s@/?#:]+@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,63}$")


def _schemeless_address_scheme(value: object) -> re.Pattern[str] | None:
    """The scheme a target written without one implies: :data:`WEB_URL`, :data:`MAIL_URL` or None.

    A task names a site as a reader writes it, ``penguinrandomhouse.com`` or
    ``who.int/news``, and a mailbox as ``someone@example.com``. Text before
    the first ``/``, ``?`` or ``#`` that is a host name names a web address
    when its last label is no file extension (:data:`LINKED_FILE_EXTENSIONS`)
    and it reads as a site: it starts ``www.``, a path, query or fragment
    follows it, or its last label is a country's two letters or a generic
    domain (:data:`WEB_TOP_LEVEL_DOMAINS`). A whole ``local@domain`` is a mail
    address. Anything else with no scheme -- ``report.docx``, ``design.psd``,
    ``docs/a.docx``, ``C:\\a.docx`` -- is a file path, and a value stating a
    scheme implies none.
    """
    text = unquote(str(value or "").strip())
    if re.match(r"(?i)^[a-z][a-z0-9+.-]+:", text):
        return None
    if _MAIL_ADDRESS.fullmatch(text):
        return MAIL_URL
    head = re.match(r"[^/?#\\]*", text).group(0)
    host = _HOST_NAME.fullmatch(head)
    if host is None:
        return None
    label = host.group(1).lower()
    if label in LINKED_FILE_EXTENSIONS:
        return None
    if (
        len(label) == 2
        or label in WEB_TOP_LEVEL_DOMAINS
        or head.lower().startswith("www.")
        or text[len(head) : len(head) + 1] in ("/", "?", "#")
    ):
        return WEB_URL
    return None


COLOR_ALIASES: dict[str, str] = {
    "BLUE": "0000FF",
    "RED": "FF0000",
    "GREEN": "00FF00",
    "YELLOW": "FFFF00",
    "PURPLE": "800080",
    "BLACK": "000000",
    "WHITE": "FFFFFF",
    "GRAY": "808080",
    "GREY": "808080",
    "AUTO": "AUTO",
    **{f"BACKGROUND{number}": f"BG{number}" for number in (1, 2)},
    **{f"TEXT{number}": f"TX{number}" for number in (1, 2)},
    **{f"LIGHT{number}": f"LT{number}" for number in (1, 2)},
    **{f"DARK{number}": f"DK{number}" for number in (1, 2)},
    "HYPERLINK": "HLINK",
    "FOLLOWEDHYPERLINK": "FOLHLINK",
}
"""The colour names :func:`canonical_ooxml_color` spells as hex or as a scheme slot.

The theme colours are named as Word's ``w:themeColor`` and the colour picker
name them (``text2``, ``Background 1``, ``followedHyperlink``) and stand for
the DrawingML slot each paints with; the slot names themselves, ``accent1`` to
``accent6`` among them, are already their own spelling."""


def canonical_ooxml_color(value: str | None) -> str:
    """Normalize common color aliases and hex strings for OOXML comparisons.

    A colour name is read whatever its case and whatever space, underscore or
    hyphen it is written with: ``Text 2``, ``text_2`` and ``TEXT2`` are one
    name, and ``Accent 1`` is ``ACCENT1`` (:data:`COLOR_ALIASES`).
    """
    text = str(value or "").strip().upper().replace("#", "")
    name = re.sub(r"[\s_-]+", "", text)
    if name in COLOR_ALIASES:
        return COLOR_ALIASES[name]
    return name if name in _COLOR_NAMES else text


def check_office_student_file_exists(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext,
) -> bool:
    """Check the exact requested file in the submitted file directory."""
    del doc
    expected = Path(rule.params["expected_filename"].replace("\\", "/")).name
    result_path = context.result_path
    if not expected or result_path is None:
        return False
    directory = Path(result_path).resolve().parent
    wanted = expected.casefold()
    return any(child.is_file() and child.name.casefold() == wanted for child in directory.iterdir())


SOURCE_LABEL_ELEMENTS = ("cNvPr", "docPr")
"""The elements a drawing object records its name and alternative text in:
``cNvPr`` inside a picture, shape or frame of any app, ``docPr`` on a Word
drawing's inline or anchor."""


def seed_file_bytes(context: RuleContext | None, wanted: str) -> tuple[bytes, ...]:
    """The contents the task's seed holds as the file a rule names.

    A generated task ships only the document, so a picture, sound or video it
    asks to be shown or played is one the seed already has: a part named as
    the file, which the generator may leave unrelated for the task to use, or
    the media an object labelled with the file's name or stem draws or plays
    (a transition sound is labelled by its ``p:snd@name``).
    The seed's labels are the generator's own, so they identify the file; the
    submission's labels do not, since writing a name is not inserting a file.
    A rule compares the submission's media with these contents, and finds no
    file when the seed holds none.
    """
    seed = context.seed_document() if context is not None else None
    name = PurePath(str(wanted or "").replace("\\", "/")).name
    if seed is None or not name:
        return ()
    keys = {norm_key(name), norm_key(PurePath(name).stem)} - {""}
    paths = {
        path
        for path in seed.names
        if not path.endswith((".xml", ".rels")) and norm_key(PurePath(path).name) == norm_key(name)
    }
    for part in seed.xml_parts():
        rels = seed.rels(part)
        if not rels:
            continue
        root = seed.xml(part)
        if root is None:
            continue
        parents = {child: parent for parent in root.iter() for child in parent}
        for element in root.iter():
            kind = local_name(element.tag)
            if kind in SOURCE_LABEL_ELEMENTS:
                if not any(norm_key(unqualified_attr(element, label, "")) in keys for label in ("name", "title", "descr")):
                    continue
                holder = parents.get(element)
                labelled = holder if kind == "docPr" else parents.get(holder) if holder is not None else None
            elif kind == "snd" and norm_key(unqualified_attr(element, "name", "")) in keys:
                labelled = element
            else:
                continue
            for node in labelled.iter() if labelled is not None else ():
                for attribute, value in node.attrib.items():
                    rel = rels.get(value) if attribute.startswith(f"{{{REL_NS}}}") else None
                    if rel is not None and rel["mode"].lower() != "external":
                        paths.add(rel["path"])
    return tuple(seed.read_bytes(path) for path in sorted(paths) if seed.has(path))


def _check_func_location(spec: RuleSpec) -> str:
    """Name where a spec's check function is defined, for diagnostics."""
    func = spec.check_func
    return f"{func.__module__}.{func.__qualname__}"


def build_app_rule_registry(
    rule_spec_lists: Iterable[Iterable[RuleSpec]],
) -> dict[str, RuleSpec]:
    """Merge an app's per-module rule specs into one name-based registry.

    Every rule name must be unique across the app's modules: a name registered
    twice is a defect, not something to resolve by precedence. The collision
    names the two check functions behind it, which is where it has to be
    resolved -- registering the same shared helper twice names that helper
    twice, and is the same defect.
    """
    registry: dict[str, RuleSpec] = {}
    for specs in rule_spec_lists:
        for spec in specs:
            registered = registry.get(spec.name)
            if registered is not None:
                raise ValueError(
                    f"Duplicate officerl_rules rule name {spec.name!r}: registered "
                    f"by both {_check_func_location(registered)} and "
                    f"{_check_func_location(spec)}"
                )
            registry[spec.name] = spec
    return registry


# ---------------------------------------------------------------------------
# Number-format codes
#
# Excel cells and the charts of every app state a number format in the same
# code language, so the splitting and keying of a code lives here, where both
# the spreadsheet and the presentation rules reach it.
# ---------------------------------------------------------------------------


def number_format_span(code: str, index: int) -> int:
    """The index just past the token starting at ``index``, or -1 for a plain
    character. Literals, escapes and bracketed parts are taken whole."""
    char = code[index]
    if char == "\\":
        return min(index + 2, len(code))
    if char in "_*":
        return min(index + 2, len(code))
    if char in '"[':
        closing = '"' if char == '"' else "]"
        end = code.find(closing, index + 1)
        return len(code) if end < 0 else end + 1
    return -1


def excel_number_format_sections(code: object) -> list[str]:
    """One format code split into its sections.

    The split ignores a ``;`` inside a literal, an escape or a bracketed
    part, because only a separator at the top level starts a new section.
    """
    text = str(code or "")
    out: list[str] = []
    start = index = 0
    while index < len(text):
        span = number_format_span(text, index)
        if span >= 0:
            index = span
            continue
        if text[index] == ";":
            out.append(text[start:index])
            index += 1
            start = index
            continue
        index += 1
    out.append(text[start:])
    return out


def excel_number_format_skeleton(section: object) -> str:
    """One section with everything printed literally taken out.

    What is left decides how the value is displayed: the digit placeholders,
    the decimal point, the grouping and scaling commas, the percent sign and
    the date and time tokens.
    """
    text = str(section or "")
    out: list[str] = []
    index = 0
    while index < len(text):
        span = number_format_span(text, index)
        if span >= 0:
            index = span
            continue
        out.append(text[index])
        index += 1
    return "".join(out)


LITERAL_AS_ITSELF = frozenset(" $-+/():!^&'~{}<>=")
"""The ASCII characters a format code prints as themselves when unquoted.

Quoting or escaping one of these changes nothing. Every other ASCII
character is, or can be read as, part of the code -- ``0``, ``#``, ``%``,
``E``, the date letters, the comma and the full stop -- so quoting it is
what makes it print rather than act: ``0"%"`` prints a percent sign after
the value, while ``0%`` multiplies the value by a hundred, and ``0\\.00``
prints ``12.35`` for 1234.5 where ``0.00`` prints ``1234.50``. Other
characters, a currency symbol or a CJK unit, are never codes."""


def number_format_key(value: object) -> str:
    """One number-format code with its escaping made uniform.

    Excel writes the same format code more than one way: a literal character
    can be escaped with a backslash or quoted. A literal that would print as
    itself anyway is written bare here -- a space among them, so ``yyyy mm
    dd``, ``yyyy\\ mm\\ dd`` and ``yyyy" "mm" "dd`` share a key, which
    ``yyyymmdd`` does not -- and one that would otherwise act as a code keeps a
    backslash, so two codes share a key exactly when they display a value
    the same way. Excel and LibreOffice read the date and time letters
    ``y m d h s``, the CJK weekday codes ``aaa`` and ``aaaa`` (which
    LibreOffice saves as ``AAA`` and ``AAAA``) and the word ``General`` in
    either case, so these are written in lower case and as ``General``; so
    are the era codes ``g`` and ``e`` in a section with no digit placeholder,
    where ``e`` cannot be an exponent (LibreOffice saves ``GGGE`` as
    ``ggge``). Every other character keeps its case, since an exponent's
    ``E`` or ``e``, a literal and an ``AM/PM`` or ``A/P`` marker print as
    written. A bare marker -- the Chinese ``上午/下午`` too -- makes the hour
    count to twelve, while the same characters quoted or escaped print as
    text and leave it counting to 24: LibreOffice saves
    ``d"日" 上午/下午h:mm`` as ``d"日 上午"/"下午"h:mm``, which shows 13:00
    where the code it came from shows 下午1:00. A literal ASCII letter keys
    escaped, apart from the marker it spells; the Chinese marker, whose
    characters key as themselves when literal, is keyed in brackets,
    ``[上午/下午]``. The ``_`` and ``*`` controls keep the character they reserve
    or repeat, and a bracketed part is kept as written, except that a
    colour, a condition, an elapsed time, a ``DBNum`` numeral style and the
    locale number of a locale part, whose case Excel ignores, are written in
    lower case. A currency part naming a symbol, ``[$¥-804]``, in a section
    showing digits prints that symbol beside the number and nothing else, so
    it is keyed as the symbol written as a literal: ``[$¥-804]#,##0.00`` and
    ``"¥"#,##0.00`` both show ``¥1,234.00``; the symbol keeps its case. In
    a section showing no digits -- a date, a time or a text -- a comma
    cannot group or scale anything and a full stop is no decimal point, so
    each prints as itself and a bare one is keyed as the escaped literal it
    is: LibreOffice saves ``yyyy.mm.dd`` as ``yyyy\\.mm\\.dd``. A locale
    number carrying a numeral shape, which LibreOffice writes in place of a
    ``DBNum`` numeral style where the two show alike (``[DBNum1][$-804]``
    before a date is saved as ``[$-1E000804]``), is keyed as that numeral
    style and locale (:func:`numeral_shape_key`). A section may open with a colour
    and a condition in either order, ``[Blue][>=1000]`` or, as LibreOffice
    saves it, ``[>=1000][BLUE]``, and with a ``DBNum`` style and a locale in
    either order, ``[$-804][DBNum1]`` or ``[DBNum1][$-804]``; they are keyed
    condition, colour, style, locale (:func:`leading_brackets_in_order`), and
    a palette colour is keyed without the space Excel allows before its number
    (``[COLOR 10]``). A locale part naming no symbol in a section showing
    digits and no ``DBNum`` style changes nothing but the decimal point and
    the grouping, and only in LibreOffice; for a locale writing both as the
    default English locale does (:data:`NUMBER_ALIKE_LOCALES`) it changes
    nothing at all and is left out, so ``[$-409]0.0%`` -- what LibreOffice
    writes for a format given a locale -- keys as ``0.0%``. Elsewhere it
    names the months, the weekdays and the era a date shows, and is kept.
    A one-section code shows a negative value with a minus sign before it,
    so a second section that is only the first one with a minus before it
    adds nothing: ``#,##0;-#,##0`` is keyed as ``#,##0``. Nor does a second
    section that is only ``@``, the text section Excel's date formats carry:
    it shows text as it is, as a one-section code does, and leaves every
    number to the first, so ``yyyy-mm-dd;@`` is keyed as ``yyyy-mm-dd``.
    """
    keys = [
        PALETTE_COLOR_SPACE.sub(r"[color\1]", number_format_section_key(section))
        for section in excel_number_format_sections(value)
    ]
    if len(keys) == 2 and keys[1] in (f"-{keys[0]}", "@"):
        keys = keys[:1]
    return ";".join(keys)


PALETTE_COLOR_SPACE = re.compile(r"\[color\s+([0-9]+)\]")
"""A keyed palette colour written with a space before its number."""


CASELESS_BRACKET = re.compile(
    r"\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*[0-9]+|[<>=].*"
    r"|h+|m+|s+|dbnum[0-9]+)\]",
    re.IGNORECASE | re.DOTALL,
)
"""A bracketed colour, condition, elapsed time or numeral style, which Excel
reads without regard to case."""
CURRENCY_BRACKET = re.compile(r"(\[\$[^\]]*-)([0-9a-f]+\])", re.IGNORECASE)
"""A currency or locale part, ``[$USD-409]``: the symbol before the last
hyphen prints as written, the hexadecimal locale number after it is a number."""
CURRENCY_SYMBOL = re.compile(r"\[\$(?P<symbol>[^\]]*?)(?:-[0-9a-f]+)?\]", re.IGNORECASE)
"""A currency part with or without its locale number, ``[$€-407]`` or
``[$USD]``, and the symbol it prints."""
CASELESS_DATE_TIME_LETTERS = frozenset("yYmMdDhHsS")
"""The date and time code letters Excel reads in either case."""
WEEKDAY_CODE = re.compile(r"[aA]{3,}")
"""A CJK weekday code, ``aaa`` or ``aaaa``, which LibreOffice reads and saves
upper-cased."""
CASELESS_ERA_LETTERS = frozenset("gGeE")
"""The era letters, read in either case where no digit placeholder makes
``e`` an exponent."""
AM_PM_MARKERS = re.compile(r"am/pm|a/p|上午/下午", re.IGNORECASE)
"""The 12-hour markers, which print in the case they are written in."""


def section_shows_digits(section: str) -> bool:
    """Whether one format section displays a number's digits, where a comma is a code.

    That is a section with a digit placeholder or ``General`` and no date or
    time code: the ``0`` of ``hh:mm:ss.000`` counts fractions of a second,
    and the full stop of ``dd.mm.yyyy`` separates the fields of a date, so
    neither makes a comma beside them group or scale a number.
    """
    skeleton = excel_number_format_skeleton(section).casefold()
    if CASELESS_DATE_TIME_LETTERS & set(skeleton.replace("general", "")):
        return False
    return any(char in skeleton for char in "0#?") or "general" in skeleton


CONDITION_BRACKET = re.compile(r"\[[<>=][^\]]*\]")
"""A bracketed condition, ``[>=1000]``."""
COLOR_BRACKET = re.compile(
    r"\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*[0-9]+)\]", re.IGNORECASE
)
"""A bracketed colour, named or picked from the palette by number."""
DBNUM_BRACKET = re.compile(r"\[dbnum[0-9]+\]", re.IGNORECASE)
"""A bracketed ``DBNum`` numeral style, ``[DBNum1]``."""
LOCALE_BRACKET = re.compile(r"\[\$-(?P<locale>[0-9a-f]+)\]", re.IGNORECASE)
"""A locale part naming no currency symbol, ``[$-804]``, which prints nothing itself."""
NUMBER_ALIKE_LOCALES = frozenset({0x0409, 0x0809, 0x0804, 0x0404, 0x0C04, 0x1004, 0x0411, 0x0412})
"""The locales -- English (United States, United Kingdom), Chinese (PRC, Taiwan,
Hong Kong, Singapore), Japanese and Korean -- that write a number with a full
stop for its decimal point and a comma between groups of three digits, as
LibreOffice's default English locale does."""


def leading_brackets_in_order(section: str) -> str:
    """One section with the bracketed parts it opens with put in one order.

    A colour, a condition, a ``DBNum`` numeral style and a locale each apply
    to the whole section and print nothing, and Excel reads them in either
    order; LibreOffice saves ``[Blue][>=1000]`` as ``[>=1000][BLUE]``. The
    condition is put first, then the colour, the numeral style and the
    locale, then any other leading part -- a currency symbol or an elapsed
    count, which print -- in the order written, so the spellings meet.
    """
    parts: list[str] = []
    index = 0
    while index < len(section) and section[index] == "[":
        end = section.find("]", index + 1)
        if end < 0:
            break
        parts.append(section[index : end + 1])
        index = end + 1
    order = (CONDITION_BRACKET, COLOR_BRACKET, DBNUM_BRACKET, LOCALE_BRACKET)
    parts.sort(key=lambda part: next((rank for rank, kind in enumerate(order) if kind.fullmatch(part)), len(order)))
    return "".join(parts) + section[index:]


ELAPSED_TIME_BRACKET = re.compile(r"\[(?:h+|m+|s+)\]", re.IGNORECASE)
"""An elapsed count of hours, minutes or seconds, ``[h]``."""


def section_shows_date(section: str) -> bool:
    """Whether one format section shows a date: it has a year, month, day or weekday code.

    An ``m`` right after an hour code or right before a seconds code counts
    minutes (``h:mm``, ``mm:ss``), unless it is a run of three or more, which
    names the month, and so does one beside an elapsed count (``[h]:mm``).
    The CJK weekday codes ``aaa`` and ``aaaa`` name a date's weekday.
    """
    codes = AM_PM_MARKERS.sub("", excel_number_format_skeleton(section).casefold().replace("general", ""))
    if "y" in codes or "d" in codes or WEEKDAY_CODE.search(codes):
        return True
    if ELAPSED_TIME_BRACKET.search(section):
        return False
    letters = re.sub(r"[^a-z]", "", codes)
    return any(
        len(run.group()) >= 3
        or (letters[run.start() - 1 : run.start()] != "h" and letters[run.end() : run.end() + 1] != "s")
        for run in re.finditer(r"m+", letters)
    )


NUMERAL_SHAPE_LOCALE = re.compile(r"\[\$-(?P<shape>[0-9a-f]{1,2})00(?P<locale>[0-9a-f]{4})\]", re.IGNORECASE)
"""A locale part whose number carries a numeral shape in its top byte and the
Gregorian calendar in the next, ``[$-1E000804]``."""
NUMERAL_SHAPE_STYLES = range(0x1B, 0x27)
"""The numeral shapes standing for a ``DBNum`` style, three to a language --
Japanese from 1B, Simplified and Traditional Chinese from 1E and 21, Korean from
24 -- each three ``[DBNum1]``, ``[DBNum2]`` and ``[DBNum3]`` in turn.
LibreOffice reads one of another language's three as the style of its place."""
KOREAN_PRIMARY_LANGUAGE = 0x12


def numeral_shape_key(bracket: str, section: str) -> str | None:
    """A locale part carrying a numeral shape keyed as the ``DBNum`` style it shows, or None.

    LibreOffice writes ``[DBNumN][$-xxxx]`` as the locale number with that
    style's numeral shape (:data:`NUMERAL_SHAPE_STYLES`) where the two show
    a value alike, and nowhere else: in a date, for each of the three styles,
    and in any section for ``[DBNum3]``'s full-width digits outside Korean,
    where it means another thing. A number or a time shown in ``[DBNum1]`` or
    ``[DBNum2]`` is spelled with its units (一千二百三十四) and the numeral shape
    shows the bare digits (一二三四), so there the two are kept apart.
    """
    match = NUMERAL_SHAPE_LOCALE.fullmatch(bracket)
    shape = int(match.group("shape"), 16) if match else 0
    if shape not in NUMERAL_SHAPE_STYLES:
        return None
    style = (shape - NUMERAL_SHAPE_STYLES.start) % 3 + 1
    locale = int(match.group("locale"), 16)
    if not section_shows_date(section) and (style != 3 or locale & 0x3FF == KOREAN_PRIMARY_LANGUAGE):
        return None
    return f"[dbnum{style}][$-{locale:x}]"


def number_format_section_key(section: str) -> str:
    """One section of a format code as :func:`number_format_key` writes it."""
    text = leading_brackets_in_order(section)
    shows_digits = section_shows_digits(section)
    literal_comma = not shows_digits
    plain_digits = shows_digits and not DBNUM_BRACKET.search(section)
    skeleton = excel_number_format_skeleton(section).casefold().replace("general", "")
    caseless_era = not any(char in skeleton for char in "0#?")
    out: list[str] = []
    index = 0
    while index < len(text):
        char = text[index]
        if char == "\\" and index + 1 < len(text):
            out.append(literal_key(text[index + 1]))
            index += 2
        elif char == '"':
            end = text.find('"', index + 1)
            stop = len(text) if end < 0 else end
            out.extend(literal_key(quoted) for quoted in text[index + 1 : stop])
            index = stop + 1
        elif char in "_*" and index + 1 < len(text):
            out.append(text[index : index + 2])
            index += 2
        elif char == "[":
            end = text.find("]", index + 1)
            stop = len(text) if end < 0 else end + 1
            bracket = text[index:stop]
            currency = CURRENCY_BRACKET.fullmatch(bracket)
            symbol = CURRENCY_SYMBOL.fullmatch(bracket)
            if numeral_shape := numeral_shape_key(bracket, section):
                bracket = numeral_shape
            elif CASELESS_BRACKET.fullmatch(bracket):
                bracket = bracket.casefold()
            elif symbol and symbol.group("symbol") and shows_digits:
                bracket = "".join(literal_key(printed) for printed in symbol.group("symbol"))
            elif (
                plain_digits
                and (locale := LOCALE_BRACKET.fullmatch(bracket))
                and int(locale.group("locale"), 16) in NUMBER_ALIKE_LOCALES
            ):
                bracket = ""
            elif currency:
                bracket = currency.group(1) + currency.group(2).casefold()
            out.append(bracket)
            index = stop
        elif char in ",." and literal_comma:
            out.append(literal_key(char))
            index += 1
        elif text[index : index + 7].casefold() == "general":
            out.append("General")
            index += 7
        elif marker := AM_PM_MARKERS.match(text, index):
            out.append(marker.group() if marker.group().isascii() else f"[{marker.group()}]")
            index = marker.end()
        elif weekday := WEEKDAY_CODE.match(text, index):
            out.append(weekday.group().lower())
            index = weekday.end()
        elif char in CASELESS_DATE_TIME_LETTERS or (caseless_era and char in CASELESS_ERA_LETTERS):
            out.append(char.lower())
            index += 1
        else:
            out.append(char)
            index += 1
    return "".join(out)


def literal_key(char: str) -> str:
    """One literal character of a format code as :func:`number_format_key` writes it."""
    if not char.isascii() or char in LITERAL_AS_ITSELF:
        return char
    return "\\" + char


def office_2007_document(doc: OpenXmlPackage) -> bool:
    """Whether a document says it was saved by Office 2007.

    Office 2007 leaves a chart setting out when it has Office's own default,
    and for some settings that default is not the schema's: Office reads an
    unstated ``c:smooth``, data-label field, trendline label switch or tick
    mark as a straight line, a hidden field or label, an outside major tick
    and no minor tick. LibreOffice reads a chart in a workbook, presentation
    or document that way only when the package's ``docProps/app.xml`` names
    a Microsoft application (``Application`` beginning "Microsoft") of
    version 12 (``AppVersion`` beginning "12."), which is what xlsxwriter
    writes, and reads the charts of every other package by the schema's
    defaults. python-docx and python-pptx write version 14. Only in a
    package claiming Office 2007 do the two applications agree on what such
    an unstated setting shows.
    """
    root = doc.xml("docProps/app.xml")

    def value(name: str) -> str:
        return text_of_xml(first_child(root, name, ns=EXTENDED_PROPERTIES_NS)).strip()

    return value("Application").casefold().startswith("microsoft") and value("AppVersion").startswith("12.")


__all__: list[str] = [
    "DRAWING_PRESET_COLORS",
    "FONT_ALIASES",
    "RuleAdapter",
    "RuleContext",
    "RuleSpec",
    "SPREADSHEET_INDEXED_COLORS",
    "SPREADSHEET_THEME_COLOR_SLOTS",
    "TINTED_COLOR_CHANNEL_TOLERANCE",
    "WORD_HIGHLIGHT_COLORS",
    "build_app_rule_registry",
    "canonical_font",
    "canonical_ooxml_color",
    "check_office_student_file_exists",
    "compare_color",
    "compare_count",
    "compare_font",
    "compare_text",
    "font_aliases",
    "norm_key",
    "office_2007_document",
    "preset_color_rgb",
    "scale_luminance",
    "spreadsheet_color_rgb",
    "spreadsheet_indexed_rgb",
    "spreadsheet_theme_slot",
    "spreadsheet_tint_rgb",
    "theme_scheme_rgb",
    "url_key",
    "urls_match",
]


# ---------------------------------------------------------------------------
# The order text is sorted in
#
# Excel, Word and LibreOffice sort text by the collation of a language rather than
# by code point: an accent, the case and the width of a letter only break a
# tie, spaces, punctuation and symbols sort before digits and digits before
# letters, and a Chinese locale sorts Chinese by its pinyin. The rules asking
# whether rows, a pivot field's items or a table's rows are sorted read text through
# :data:`TEXT_COLLATIONS`, so both are judged by the same orders.
# ---------------------------------------------------------------------------

HAN_ORDER_FILES = {
    "pinyin": "han_order_pinyin.txt",
    "radical_stroke": "han_order_radical_stroke.txt",
}
"""Where each order of the Chinese characters is listed, next to this module.

Each file lists the CJK Unified Ideographs and Extension A in the order a
LibreOffice collator sorts them, generated from that collator: ``pinyin`` is
its zh_CN collation, and ``radical_stroke`` the root collation every locale
without an order of its own for Han characters uses. No formula maps a
character to either place -- pinyin follows the reading of each character,
and the GB2312 code order matches it only for the commonest characters -- so
the places are read from the lists."""


@functools.cache
def han_ranks(order: str) -> dict[str, int]:
    """Each Chinese character's place in one of :data:`HAN_ORDER_FILES`."""
    text = Path(__file__).with_name(HAN_ORDER_FILES[order]).read_text(encoding="utf-8")
    listed = (
        character
        for line in text.splitlines()
        if not line.startswith("#")
        for character in line.strip()
    )
    return {character: rank for rank, character in enumerate(listed)}


COLLATION_PUNCTUATION = " _-,;:!?.'\"()[]{}@*/\\&#%"
COLLATION_SYMBOLS = "`^+<=>|~"
COLLATION_CURRENCY = "$"
"""The ASCII characters that are not letters or digits, in the order the
collations sort them: spaces, punctuation, symbols, then currency signs, all
before digits. A character outside ASCII sorts after these within its group,
as its Unicode category places it."""

COLLATION_LATIN_FOLDS = {"ø": "o", "đ": "d", "ð": "d", "ł": "l", "ħ": "h", "æ": "ae", "œ": "oe"}
"""Latin letters with a stroke, and ligatures, that sort as the letters they
are drawn from. Accented letters, ``ĳ`` and ``ﬁ`` decompose to their letters
on their own, and case folding writes ``ß`` as ``ss``."""

COLLATION_LATIN_AFTER = {"ı": "i", "ə": "e", "ŋ": "n", "ŧ": "t", "þ": "z"}
"""Latin letters that sort as letters of their own, each just after the
letter it names."""

(
    _SPACE,
    _PUNCTUATION,
    _SYMBOL,
    _CURRENCY,
    _DIGIT,
    _HAN_BEFORE_LATIN,
    _LATIN,
    _OTHER_SCRIPT,
    _HAN_AFTER_LATIN,
) = range(9)
"""The groups a collation sorts characters into, in order. Chinese characters
come either before Latin letters or after every other script."""


def _character_weights(
    character: str,
    ranks: dict[str, int],
    han_group: int,
) -> list[tuple[int, int]]:
    """Where one decomposed, case-folded character sorts, as (group, place) pairs."""
    if character in ranks:
        return [(han_group, ranks[character])]
    category = unicodedata.category(character)
    if category == "Cc":
        return [(_SPACE, 0)]
    if category[0] in "MC":
        return []
    name = unicodedata.name(character, "")
    if name.startswith(("CJK UNIFIED IDEOGRAPH", "CJK COMPATIBILITY IDEOGRAPH")):
        return [(han_group, len(ranks) + ord(character))]
    if category == "Nd":
        return [(_DIGIT, unicodedata.decimal(character))]
    folded = COLLATION_LATIN_FOLDS.get(character, character)
    if folded != character:
        return [weight for part in folded for weight in _character_weights(part, ranks, han_group)]
    if "a" <= character <= "z":
        return [(_LATIN, 2 * ord(character))]
    if character in COLLATION_LATIN_AFTER:
        return [(_LATIN, 2 * ord(COLLATION_LATIN_AFTER[character]) + 1)]
    for group, listed in (
        (_PUNCTUATION, COLLATION_PUNCTUATION),
        (_SYMBOL, COLLATION_SYMBOLS),
        (_CURRENCY, COLLATION_CURRENCY),
    ):
        if character in listed:
            return [(_SPACE, 0)] if character == " " else [(group, listed.index(character))]
    unlisted = 0x80 + ord(character)
    if category[0] == "Z":
        return [(_SPACE, 0)]
    if category[0] == "P":
        return [(_PUNCTUATION, unlisted)]
    if category == "Sc":
        return [(_CURRENCY, unlisted)]
    if category[0] == "L":
        if "LATIN" in name:
            return [(_LATIN, 2 * ord("z") + 2 + ord(character))]
        return [(_OTHER_SCRIPT, ord(character))]
    return [(_SYMBOL, unlisted)]


@functools.lru_cache(maxsize=65536)
def text_collation_key(text: str, han_order: str, han_first: bool) -> tuple[tuple[int, int], ...]:
    """How one text sorts in one collation, as a key that sorts the same way.

    The text is case-folded and decomposed (NFKD), so a capital, an accented
    or a full-width letter sorts as its plain letter, and the accents and
    marks are dropped. What is left keys the text's letters, digits and
    signs alone, which is the first thing either application compares; the
    accents, case and width it compares only between texts tied on that are
    not kept, since the two do not break such ties alike, so texts differing
    only in them tie and stand in either order. Chinese characters sort by
    their place in ``han_order`` (:data:`HAN_ORDER_FILES`), before Latin
    letters when ``han_first`` is set and after every other script when it
    is not; one neither list holds sorts after the listed ones.
    """
    ranks = han_ranks(han_order)
    han_group = _HAN_BEFORE_LATIN if han_first else _HAN_AFTER_LATIN
    return tuple(
        weight
        for character in unicodedata.normalize("NFKD", text.casefold())
        for weight in _character_weights(character, ranks, han_group)
    )


TEXT_COLLATIONS: tuple[Callable[[str], tuple[tuple[int, int], ...]], ...] = (
    functools.partial(text_collation_key, han_order="pinyin", han_first=True),
    functools.partial(text_collation_key, han_order="pinyin", han_first=False),
    functools.partial(text_collation_key, han_order="radical_stroke", han_first=False),
)
"""The orders Excel and LibreOffice sort text in, as key functions.

They differ only in the Chinese characters. LibreOffice in a Chinese locale
sorts them by pinyin before any Latin letter, Excel in one by pinyin after
every Latin letter, and LibreOffice in any other locale after the other
scripts, by radical and stroke count. Latin text sorts alike in all
three, with accented letters among their plain letters rather than after
``z``."""


SYMBOL_FONT_CODES = (
    (0x20, " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_\0"
     "αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼"),
    (0xA0, "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨"
     "⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪\0〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭"),
)
"""Unicode glyphs drawn by the Symbol font starting at each run offset (NUL = unmapped)."""


def written_by_libreoffice(doc: OpenXmlPackage) -> bool:
    """Return True when ``docProps/app.xml`` records LibreOffice as the saving application."""
    root = doc.xml("docProps/app.xml")
    application = first_child(root, "Application", ns=EXTENDED_PROPERTIES_NS)
    return text_of_xml(application).strip().casefold().startswith("libreoffice")
