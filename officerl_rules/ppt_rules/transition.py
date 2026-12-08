#!/usr/bin/env python3
"""Slide-transition rules over presentation-order slides.

The active transition is the direct ``p:transition`` or the transition in the
``mc:AlternateContent`` branch PowerPoint takes. Markup in a branch it passes
over and the cached slide count in extended properties are never used as
scoring evidence.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Iterable

from ..models import RuleDefinition
from ..ooxml import (
    child_elements,
    MARKUP_COMPATIBILITY_NS,
    OpenXmlPackage,
    POWERPOINT_2010_NS,
    first_child,
    local_name,
    ns_attr,
    PRESENTATIONML_NS,
    REL_NS,
    unqualified_attr,
    xsd_unsigned_int_value,
)
from ..rules_common import RuleAdapter, RuleContext, RuleSpec, compare_count
from .media_animation import seed_deck_kept, seed_slides_now
from .ppt_dom import (
    ppt_show_pr,
    ppt_slide_present,
    ppt_slide_root,
    ppt_source_contents,
    ppt_taken_branch,
)


POWERPOINT_2012_NS = "http://schemas.microsoft.com/office/powerpoint/2012/main"
"""The ``p15`` extension namespace, which holds the ``prstTrans`` presets."""

POWERPOINT_2015_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
"""The ``p159`` extension namespace, which holds the Morph transition."""

ORIENTATIONS = ("horz", "vert")
SIDE_DIRECTIONS = ("l", "u", "r", "d")
CORNER_DIRECTIONS = ("lu", "ru", "ld", "rd")
IN_OUT_DIRECTIONS = ("in", "out")

PRESET_OPTION_VALUES: dict[str, dict[str, tuple[str, ...] | None]] = {
    "blinds": {"dir": ORIENTATIONS},
    "checker": {"dir": ORIENTATIONS},
    "comb": {"dir": ORIENTATIONS},
    "randomBar": {"dir": ORIENTATIONS},
    "cover": {"dir": SIDE_DIRECTIONS + CORNER_DIRECTIONS},
    "pull": {"dir": SIDE_DIRECTIONS + CORNER_DIRECTIONS},
    "push": {"dir": SIDE_DIRECTIONS},
    "wipe": {"dir": SIDE_DIRECTIONS},
    "split": {"orient": ORIENTATIONS, "dir": IN_OUT_DIRECTIONS},
    "strips": {"dir": CORNER_DIRECTIONS},
    "wheel": {"spokes": None},
    "zoom": {"dir": IN_OUT_DIRECTIONS},
}
"""The values each PresentationML preset's options may take: ``ST_Direction``,
``ST_TransitionSideDirectionType``, ``ST_TransitionEightDirectionType``,
``ST_TransitionCornerDirectionType`` and ``ST_TransitionInOutDirectionType``,
and an unsigned count of spokes (``None``). A preset stating any other value
is not one PowerPoint loads, and LibreOffice drops it."""

TRANSITION_PRESETS = {
    PRESENTATIONML_NS: frozenset(
        (
            "blinds", "checker", "circle", "comb", "cover", "cut", "diamond",
            "dissolve", "fade", "newsflash", "plus", "pull", "push", "random",
            "randomBar", "split", "strips", "wedge", "wheel", "wipe", "zoom",
        )
    ),
    POWERPOINT_2010_NS: frozenset(
        (
            "conveyor", "doors", "ferris", "flash", "flip", "flythrough",
            "gallery", "glitter", "honeycomb", "pan", "prism", "reveal",
            "ripple", "shred", "switch", "vortex", "warp", "wheelReverse",
            "window",
        )
    ),
    POWERPOINT_2012_NS: frozenset(("prstTrans",)),
    POWERPOINT_2015_NS: frozenset(("morph",)),
}
"""The transition presets, by the namespace that defines them: the
``CT_SlideTransition`` choice, the ``p14`` and ``p15`` presets PowerPoint
2010 and 2013 added, and ``p159:morph``, the Morph transition of PowerPoint
2019 and 365, which PowerPoint writes in an ``mc:AlternateContent`` choice
requiring ``p159`` beside a fallback transition. An element of another name
runs no transition."""

PATTERN_TRANSITIONS = frozenset(
    (
        "airplane", "crush", "curtains", "drape", "fallOver", "fracture",
        "origami", "pageCurlDouble", "pageCurlSingle", "peelOff", "prestige",
        "wind",
    )
)
"""The transitions ``p15:prstTrans`` runs, by its ``prst``: the Exciting
presets PowerPoint 2013 added -- Curtains, Wind, Prestige, Fracture, Crush,
Peel Off, Page Curl, Airplane, Origami -- which all share that one element.
A ``p15:prstTrans`` stating no ``prst`` runs Fall Over, the schema default."""

DEFAULT_PATTERN_TRANSITION = "fallOver"

SPEED_MILLISECONDS = {"fast": 500, "med": 750, "slow": 1000}
"""How long each of the three legacy ``p:transition@spd`` speeds runs. A
transition stating neither ``p14:dur`` nor ``spd`` runs at the schema default,
``fast``."""

PRESET_OPTION_DEFAULTS = {
    "blinds": {"dir": "horz"},
    "checker": {"dir": "horz"},
    "comb": {"dir": "horz"},
    "randomBar": {"dir": "horz"},
    "cover": {"dir": "l"},
    "pull": {"dir": "l"},
    "push": {"dir": "l"},
    "wipe": {"dir": "l"},
    "split": {"orient": "horz", "dir": "out"},
    "strips": {"dir": "lu"},
    "wheel": {"spokes": "4"},
    "zoom": {"dir": "out"},
}
"""The effect options each PresentationML preset takes, with the value the
schema gives an option the file leaves out. A split states both which way it
is oriented and whether it opens or closes."""

P14_OPTION_DEFAULTS = {
    "vortex": {"dir": "l"},
    "ripple": {"dir": "center"},
    "prism": {"dir": "l"},
    "doors": {"dir": "horz"},
    "window": {"dir": "horz"},
    "pan": {"dir": "l"},
    "glitter": {"dir": "l", "pattern": "diamond"},
    "warp": {"dir": "out"},
    "flythrough": {"dir": "in"},
    "shred": {"pattern": "strip", "dir": "in"},
    "reveal": {"dir": "l"},
    "wheelReverse": {"spokes": "4"},
}
"""The defaults the ``p14`` schema gives the options of the presets PowerPoint
2010 added, directly or through the PresentationML type a preset reuses
(``p:CT_SideDirectionTransition`` for vortex and pan,
``p:CT_OrientationTransition`` for doors and window, ``p:CT_InOutTransition``
for warp, ``p:CT_WheelTransition`` for wheelReverse). Switch, flip, ferris,
gallery and conveyor share ``CT_LeftRightDirectionTransition``, whose ``dir``
the schema gives no default, so one stating none answers no direction."""

OPTION_ATTRIBUTES = ("dir", "orient", "spokes", "pattern")
"""The attributes a preset states its effect options in."""

MOVEMENT_WORDS = {"fromleft": "r", "fromright": "l", "fromtop": "d", "frombottom": "u"}
"""The ribbon's Effect Options for the side a slide comes in from, as the
``dir`` they are written with. ``dir`` is the way the slides move, so
"From Bottom" moves them up and is ``u``, "From Right" is ``l``."""


# ---------------------------------------------------------------------------
# Reading a slide's transition
# ---------------------------------------------------------------------------


def ppt_slide_transition(
    doc: OpenXmlPackage,
    slide: int,
) -> ET.Element | None:
    """Return a slide's direct transition, or the one in the ``mc:AlternateContent`` branch PowerPoint takes.

    The taken branch is the first ``mc:Choice`` whose ``Requires`` namespaces
    PowerPoint understands, and the ``mc:Fallback`` when it understands none
    (:func:`ppt_taken_branch`).
    """
    root = ppt_slide_root(doc, slide)
    transition = first_child(root, "transition")
    if transition is not None:
        return transition
    for alternate in child_elements(root, "AlternateContent", ns=MARKUP_COMPATIBILITY_NS):
        transition = first_child(ppt_taken_branch(alternate), "transition", ns=PRESENTATIONML_NS)
        if transition is not None:
            return transition
    return None


def ppt_transition_preset(transition: ET.Element | None) -> ET.Element | None:
    """Return the transition preset child, excluding sound and extension data.

    The preset has to be one the format defines, with option values its
    schema allows: an invented element or an out-of-range direction runs no
    transition, whatever it is called.
    """
    if transition is None:
        return None
    for child in transition:
        name = local_name(child.tag)
        if name in {"sndAc", "extLst"}:
            continue
        return child if preset_is_defined(child) else None
    return None


def ppt_transition_type(transition: ET.Element | None) -> str | None:
    """The name of the transition a slide runs, or None when it runs none.

    A preset is named by its element, except ``p15:prstTrans``, which is one
    element for many transitions and is named by the one its ``prst``
    selects (:data:`PATTERN_TRANSITIONS`): a Curtains slide and a Wind slide
    run two different transitions.
    """
    preset = ppt_transition_preset(transition)
    if preset is None:
        return None
    if preset.tag == f"{{{POWERPOINT_2012_NS}}}prstTrans":
        return unqualified_attr(preset, "prst", DEFAULT_PATTERN_TRANSITION)
    return local_name(preset.tag)


def preset_is_defined(preset: ET.Element) -> bool:
    """Whether one transition child is a defined preset with valid options."""
    namespace = preset.tag[1:].split("}", 1)[0] if preset.tag.startswith("{") else ""
    name = local_name(preset.tag)
    if name not in TRANSITION_PRESETS.get(namespace, ()):
        return False
    if namespace == POWERPOINT_2012_NS:
        return unqualified_attr(preset, "prst", DEFAULT_PATTERN_TRANSITION) in PATTERN_TRANSITIONS
    if namespace != PRESENTATIONML_NS:
        return True
    for option, allowed in PRESET_OPTION_VALUES.get(name, {}).items():
        value = unqualified_attr(preset, option, None)
        if value is None:
            continue
        if allowed is None:
            if xsd_unsigned_int_value(value) is None:
                return False
        elif value not in allowed:
            return False
    return True


def ppt_transition_milliseconds(transition: ET.Element | None) -> int | None:
    """How long a transition runs, in milliseconds.

    ``p14:dur`` states it exactly; without it the transition runs at its
    ``spd``, whose schema default is ``fast``. An unqualified ``dur`` is not
    part of the schema, and PowerPoint and LibreOffice ignore it.
    """
    if transition is None:
        return None
    stated = ns_attr(transition, POWERPOINT_2010_NS, "dur", None)
    if stated is not None:
        return xsd_unsigned_int_value(stated)
    return SPEED_MILLISECONDS.get(unqualified_attr(transition, "spd", "fast"))


def ppt_transition_options(transition: ET.Element | None) -> set[str]:
    """The effect options a slide's transition preset runs with.

    An option the preset leaves out takes its schema default
    (:data:`PRESET_OPTION_DEFAULTS`, :data:`P14_OPTION_DEFAULTS`), so a push
    stating no direction moves the slides left, which PowerPoint calls
    "From Right".
    """
    preset = ppt_transition_preset(transition)
    if preset is None:
        return set()
    name = local_name(preset.tag)
    defaults = {
        f"{{{PRESENTATIONML_NS}}}{name}": PRESET_OPTION_DEFAULTS.get(name, {}),
        f"{{{POWERPOINT_2010_NS}}}{name}": P14_OPTION_DEFAULTS.get(name, {}),
    }.get(preset.tag, {})
    options = {
        value
        for attribute in OPTION_ATTRIBUTES
        if (value := unqualified_attr(preset, attribute, defaults.get(attribute, "")))
    }
    return options


# ---------------------------------------------------------------------------
# Which slides have a transition
# ---------------------------------------------------------------------------


def check_ppt_transition_slide_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Compare how many physical slides state an active transition preset.

    A deck with no slides is a reading the count cannot complete, so it
    fails the rule and its negation alike: deleting every slide is not
    leaving the slides without transitions. Nor is deleting the slides that
    have one, so a count a deck without transitions meets needs every slide
    of the seed that had one to still be there (:func:`seed_deck_kept`).
    """
    slide_count = doc.ppt_slide_count()
    if not slide_count or not _count_readable(doc, rule, context):
        return False
    actual = sum(
        ppt_transition_type(ppt_slide_transition(doc, index)) is not None
        for index in range(1, slide_count + 1)
    )
    return compare_count(
        actual,
        rule.params["expected_count"],
        rule.params["comparison"],
    )


def _count_readable(doc: OpenXmlPackage, rule: RuleDefinition, context: RuleContext | None) -> bool:
    """Whether a deck-wide transition count can be read: a count a deck without
    transitions meets needs every slide of the seed that had one (:func:`seed_deck_kept`);
    deleting a slide that had none takes no transition away."""
    return not compare_count(0, rule.params["expected_count"], rule.params["comparison"]) or seed_deck_kept(
        doc, context, lambda seed, index: ppt_transition_type(ppt_slide_transition(seed, index)) is None
    )


def _distinct_transition_types(
    doc: OpenXmlPackage,
    indices: Iterable[int],
) -> set[str]:
    """Return active transition preset names across the selected slides."""
    return {
        transition_type
        for index in indices
        if (
            transition_type := ppt_transition_type(
                ppt_slide_transition(doc, index)
            )
        )
        is not None
    }


def check_ppt_distinct_transition_type_count(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Compare the presentation-wide distinct active transition type count.

    Like :func:`check_ppt_transition_slide_count`, a deck with no slides
    fails whatever count it is asked for, and a count a deck without
    transitions meets needs every slide of the seed that had one to still be
    there.
    """
    slide_count = doc.ppt_slide_count()
    if not slide_count or not _count_readable(doc, rule, context):
        return False
    types = _distinct_transition_types(doc, range(1, slide_count + 1))
    return compare_count(
        len(types),
        rule.params["expected_count"],
        rule.params["comparison"],
    )


def check_ppt_slide_transition_type(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check one slide's active transition preset name."""
    actual = ppt_transition_type(
        ppt_slide_transition(doc, rule.params["slide"])
    )
    expected = rule.params["expected_type"]
    return bool(expected) and actual == expected


def check_ppt_slide_transition_present(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether one slide states an active transition preset.

    Asking for none reads the slides the seed settles
    (:func:`seed_slides_now`), each of which has to have none: deleting the
    slide moves the next one into its position, which may never have had
    one, and a slide put in front of it takes its position.
    """
    slide = rule.params["slide"]
    if not ppt_slide_present(doc, slide):
        return False
    if rule.params["expected_present"]:
        return ppt_transition_type(ppt_slide_transition(doc, slide)) is not None
    slides = seed_slides_now(doc, context, slide)
    return bool(slides) and all(ppt_transition_type(ppt_slide_transition(doc, index)) is None for index in slides)


def check_ppt_all_slides_transition_type(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require every physical slide to use the expected transition preset.

    "Every slide" is otherwise met by deleting the slides that use another,
    so every slide of the seed has to still be in the deck, wherever it now
    sits, unless it already used the expected preset, when deleting it took
    away nothing the rule asks for (:func:`seed_deck_kept`).
    """
    expected = rule.params["expected_type"]
    slide_count = doc.ppt_slide_count()
    if not expected or not slide_count:
        return False
    if not seed_deck_kept(
        doc, context, lambda seed, index: ppt_transition_type(ppt_slide_transition(seed, index)) == expected
    ):
        return False
    return all(
        ppt_transition_type(ppt_slide_transition(doc, index)) == expected for index in range(1, slide_count + 1)
    )


# ---------------------------------------------------------------------------
# How slides advance, direction, and duration
# ---------------------------------------------------------------------------


def check_ppt_slideshow_manual_advance(doc: OpenXmlPackage) -> bool:
    """Require the presentation show settings to disable recorded timings."""
    show_pr = ppt_show_pr(doc)
    return show_pr is not None and unqualified_attr(
        show_pr,
        "useTimings",
        "",
    ).lower() in {"0", "false"}


def slide_advance_milliseconds(doc: OpenXmlPackage, slide: int) -> int | None:
    """How long one slide waits before it advances on its own, in milliseconds: its
    ``p:transition@advTm``, or None when it does not advance on its own."""
    transition = ppt_slide_transition(doc, slide)
    return None if transition is None else xsd_unsigned_int_value(unqualified_attr(transition, "advTm", ""))


def check_ppt_advance_time(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Require every selected slide to advance itself after a millisecond minimum.

    With ``slide`` omitted the rule reads every physical slide, and each one
    has to carry a ``p:transition@advTm`` of at least ``minimum_milliseconds``.
    A slide that does not advance on its own -- one with no transition, or a
    transition with no ``advTm`` -- is not a slide that advances after the
    minimum, so a deck that times only some of its slides does not pass "every
    slide advances after N". Nor does one that deletes the slides it did not
    time: every slide of the seed has to still be in the deck, wherever it now
    sits, unless it already advanced after the minimum (:func:`seed_deck_kept`).
    """
    slide = rule.params.get("slide")
    if slide is not None and (type(slide) is not int or slide < 1):
        return False
    minimum = rule.params["minimum_milliseconds"]
    if type(minimum) is not int or minimum < 0:
        return False

    def advances(package: OpenXmlPackage, index: int) -> bool:
        value = slide_advance_milliseconds(package, index)
        return value is not None and value >= minimum

    if slide is not None:
        return advances(doc, slide)
    slide_count = doc.ppt_slide_count()
    if not slide_count or not seed_deck_kept(doc, context, advances):
        return False
    return all(advances(doc, index) for index in range(1, slide_count + 1))


def check_ppt_transition_direction(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check the effect option a slide's transition runs with.

    The option lives on the preset itself rather than on the transition:
    a wipe states which way it wipes, a split whether it is oriented
    ``horz`` or ``vert``, a wheel how many spokes it turns, so the attribute
    is read off whichever preset the slide uses, with the schema default for
    one it leaves out. A task may name the side the slide comes in from as
    the ribbon does (:data:`MOVEMENT_WORDS`).
    """
    slide = rule.params.get("slide")
    expected = str(rule.params.get("expected_direction") or "").strip()
    expected = MOVEMENT_WORDS.get(re.sub(r"[^a-z]", "", expected.casefold()), expected)
    if type(slide) is not int or slide < 1 or not expected:
        return False
    return expected in ppt_transition_options(ppt_slide_transition(doc, slide))


def check_ppt_transition_duration(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
) -> bool:
    """Check how long a slide's transition runs, in milliseconds.

    This is the duration PowerPoint's transition tab shows, which a file
    states as ``p14:dur`` or, written by an older producer, as the running
    time of its ``spd``. It is not ``advTm``, which is how long the slide
    waits before advancing.
    """
    slide = rule.params.get("slide")
    expected = rule.params.get("expected_milliseconds")
    if type(slide) is not int or slide < 1 or doc.ppt_slide_path(slide) is None:
        return False
    if type(expected) is not int or expected < 0:
        return False
    transition = ppt_slide_transition(doc, slide)
    if ppt_transition_type(transition) is None:
        return False
    actual = ppt_transition_milliseconds(transition)
    return actual is not None and actual == expected


# ---------------------------------------------------------------------------
# Transition sound
# ---------------------------------------------------------------------------


def is_wave_audio(data: bytes) -> bool:
    """Whether a media part is a WAV file: a RIFF container of ``WAVE`` form.

    ``p:snd`` is ``CT_EmbeddedWAVAudioFile``, and a transition sound in any
    other format is not played by PowerPoint or kept by LibreOffice.
    """
    return len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WAVE"


def check_ppt_transition_sound(
    doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext | None,
) -> bool:
    """Check whether a slide's transition plays a sound as it runs.

    The sound sits beside the preset rather than inside it, which is why
    finding the preset skips it. It plays only when the media part the
    transition points at is in the package and is a WAV file, the only sound
    ``p:snd`` embeds. Named, the sound is recognised by its bytes: a resave
    renames ``applause.wav`` to ``media/audio1.wav`` and relabels the
    ``p:snd@name`` to match, so the embedded WAV equalling the file the task
    ships, or the one its seed holds (:func:`ppt_source_contents`), is what
    identifies the sound, whatever the part or the name is now called. A
    ``p:snd@name`` alone is a label anyone can write, not the sound.

    A slide the deck does not have is a reading the rule cannot complete, so
    it fails both the rule and its negation: silence from a slide that is not
    there is not the author having turned the sound off. Nor is silence from
    the slide moved into a deleted one's position, so the negation reads the
    slides the seed settles (:func:`seed_slides_now`), each of which has to
    be silent.
    """
    slide = rule.params.get("slide")
    expected_present = rule.boolean("expected_present", default=True)
    wanted = str(rule.params.get("source_file") or "")
    if type(slide) is not int or slide < 1 or expected_present is None or doc.ppt_slide_path(slide) is None:
        return False
    if not expected_present:
        slides = seed_slides_now(doc, context, slide)
        return bool(slides) and not any(transition_sound_part(doc, index) for index in slides)
    target = transition_sound_part(doc, slide)
    if not target:
        return False
    if not wanted:
        return True
    return doc.read_bytes(target) in ppt_source_contents(doc, context, wanted)


def transition_sound_part(doc: OpenXmlPackage, slide: int) -> str:
    """The WAV part one slide's transition plays as it runs, or "" when it plays none
    (:func:`check_ppt_transition_sound`)."""
    slide_path = doc.ppt_slide_path(slide)
    if slide_path is None:
        return ""
    transition = ppt_slide_transition(doc, slide)
    sound = first_child(first_child(first_child(transition, "sndAc"), "stSnd"), "snd")
    identifier = ns_attr(sound, REL_NS, "embed", "") or ns_attr(sound, REL_NS, "link", "")
    target = doc.rels(slide_path).get(identifier, {}).get("path", "") if identifier else ""
    return target if target and doc.has(target) and is_wave_audio(doc.read_bytes(target)) else ""


RULE_SPECS: list[RuleSpec] = [
    RuleSpec(
        "ppt_transition_slide_count",
        check_ppt_transition_slide_count,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_distinct_transition_type_count",
        check_ppt_distinct_transition_type_count,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_slide_transition_type", check_ppt_slide_transition_type),
    RuleSpec(
        "ppt_slide_transition_present",
        check_ppt_slide_transition_present,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec(
        "ppt_slideshow_manual_advance",
        check_ppt_slideshow_manual_advance,
        adapter=RuleAdapter.DOCUMENT,
    ),
    RuleSpec(
        "ppt_all_slides_transition_type",
        check_ppt_all_slides_transition_type,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
    RuleSpec("ppt_advance_time", check_ppt_advance_time, adapter=RuleAdapter.RULE_CONTEXT),
    RuleSpec("ppt_transition_direction", check_ppt_transition_direction),
    RuleSpec("ppt_transition_duration", check_ppt_transition_duration),
    RuleSpec(
        "ppt_transition_sound",
        check_ppt_transition_sound,
        adapter=RuleAdapter.RULE_CONTEXT,
    ),
]
