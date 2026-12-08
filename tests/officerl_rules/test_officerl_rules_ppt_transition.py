from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from jsonschema import Draft202012Validator

from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.ppt_rules import transition


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}" xmlns:mc="{MC}" xmlns:p14="{P14}"'
WAVE = b"RIFF\x24\x00\x00\x00WAVEfmt \x10\x00\x00\x00"
"""The head of a WAV file: a RIFF container of ``WAVE`` form."""


def relationships(*entries: str) -> str:
    return f'<Relationships xmlns="{PKG_R}">{"".join(entries)}</Relationships>'


def slide(body: str, text: str = "") -> str:
    """A slide carrying ``body`` after its shape tree, which holds one text box saying ``text`` when given."""
    box = (
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="720000"/></a:xfrm></p:spPr>'
        f"<p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"
        if text
        else ""
    )
    return (
        f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
        f"{box}</p:spTree></p:cSld>{body}</p:sld>"
    )


class ShippedSource:
    """A scoring context whose task ships source files, keyed by basename, and starts from ``seed``."""

    def __init__(self, files: dict[str, Path], seed: OpenXmlPackage | None = None) -> None:
        self._files = {name.lower(): path for name, path in files.items()}
        self._seed = seed

    def find_question_file(self, name: str) -> Path | None:
        return self._files.get(Path(name).name.lower())

    def seed_document(self) -> OpenXmlPackage | None:
        return self._seed


class TransitionCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        path = Path(self._temporary.name) / "transitions.pptx"
        choice = (
            '<mc:AlternateContent><mc:Choice Requires="p14">'
            '<p:transition spd="fast" advTm="5000"><p:sndAc/><p:fade/></p:transition>'
            '</mc:Choice><mc:Fallback><p:transition spd="slow"><p:wipe/></p:transition>'
            "</mc:Fallback></mc:AlternateContent>"
        )
        direct = '<p:transition spd="slow" advTm="3000"><p:push/></p:transition>'
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst>'
                '<p:sldId id="256" r:id="rIdSeven"/>'
                '<p:sldId id="257" r:id="rIdTwo"/>'
                "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    f'<Relationship Id="rIdSeven" Type="{R}/slide" Target="slides/slide7.xml"/>',
                    f'<Relationship Id="rIdTwo" Type="{R}/slide" Target="slides/slide2.xml"/>',
                    f'<Relationship Id="rIdProps" Type="{R}/presProps" Target="presProps.xml"/>',
                ),
            )
            archive.writestr("ppt/slides/slide7.xml", slide(choice))
            archive.writestr("ppt/slides/slide2.xml", slide(direct))
            archive.writestr(
                "ppt/presProps.xml",
                f'<p:presentationPr {NS}><p:showPr useTimings="false"/></p:presentationPr>',
            )
            archive.writestr(
                "docProps/app.xml",
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/'
                '2006/extended-properties"><Slides>99</Slides></Properties>',
            )
        self.doc = OpenXmlPackage(path)

    def check(self, name: str, seed: OpenXmlPackage | None = None, **params: object) -> bool:
        spec = next(spec for spec in transition.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(self.doc, rule, ShippedSource({}, seed) if seed is not None else None)


class TransitionStructureTests(TransitionCase):
    def test_relationship_order_and_active_choice_decide_the_transition(self) -> None:
        self.assertEqual(self.doc.ppt_slide_path(1), "ppt/slides/slide7.xml")
        self.assertTrue(self.check("ppt_slide_transition_type", slide=1, expected_type="fade"))
        self.assertFalse(self.check("ppt_slide_transition_type", slide=1, expected_type="FADE"))
        self.assertFalse(self.check("ppt_slide_transition_type", slide=1, expected_type="wipe"))
        self.assertTrue(self.check("ppt_slide_transition_type", slide=2, expected_type="push"))
        self.assertTrue(self.check("ppt_slide_transition_present", slide=1, expected_present=True))

    def test_counts_use_physical_slides_not_the_cached_app_property(self) -> None:
        self.assertTrue(
            self.check(
                "ppt_transition_slide_count",
                expected_count=2,
                comparison="equals",
            )
        )
        self.assertTrue(
            self.check(
                "ppt_distinct_transition_type_count",
                expected_count=2,
                comparison="equals",
            )
        )

    def test_advance_time_has_one_explicit_unit(self) -> None:
        self.assertTrue(self.check("ppt_advance_time", slide=1, minimum_milliseconds=5000))
        self.assertFalse(self.check("ppt_advance_time", slide=1, minimum_milliseconds=5001))
        self.assertTrue(self.check("ppt_advance_time", seed=self.doc, minimum_milliseconds=3000))
        # Every slide is read against the seed's slides, so without the seed it is not read.
        self.assertFalse(self.check("ppt_advance_time", minimum_milliseconds=3000))
        self.assertTrue(self.check("ppt_slideshow_manual_advance"))


class ShowSettingsPartTests(unittest.TestCase):
    """Slide show settings are read from the presentation properties part only."""

    def deck(self, *, presentation_extra: str, rels_extra: str, parts: dict[str, str]) -> OpenXmlPackage:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "show.pptx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rIdOne"/>'
                f"</p:sldIdLst>{presentation_extra}</p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    f'<Relationship Id="rIdOne" Type="{R}/slide" Target="slides/slide1.xml"/>',
                    rels_extra,
                ),
            )
            archive.writestr("ppt/slides/slide1.xml", slide(""))
            for name, body in parts.items():
                archive.writestr(name, body)
        doc = OpenXmlPackage(path)
        self.addCleanup(doc.close)
        return doc

    def check(self, doc: OpenXmlPackage, name: str) -> bool:
        spec = next(spec for spec in transition.RULE_SPECS if spec.name == name)
        return spec.evaluate(doc, RuleDefinition(name, {}, id="test", error_message="test"), None)

    def test_a_show_setting_inside_presentation_xml_is_not_read(self) -> None:
        doc = self.deck(
            presentation_extra='<p:showPr useTimings="0"/>',
            rels_extra=f'<Relationship Id="rIdProps" Type="{R}/presProps" Target="presProps.xml"/>',
            parts={"ppt/presProps.xml": f"<p:presentationPr {NS}/>"},
        )
        self.assertFalse(self.check(doc, "ppt_slideshow_manual_advance"))

    def test_the_properties_part_is_found_through_its_relationship(self) -> None:
        doc = self.deck(
            presentation_extra="",
            rels_extra=f'<Relationship Id="rIdProps" Type="{R}/presProps" Target="props/show.xml"/>',
            parts={
                "ppt/props/show.xml": (
                    f'<p:presentationPr {NS}><p:showPr useTimings="0"/></p:presentationPr>'
                ),
                "ppt/presProps.xml": (
                    f'<p:presentationPr {NS}><p:showPr useTimings="1"/></p:presentationPr>'
                ),
            },
        )
        self.assertTrue(self.check(doc, "ppt_slideshow_manual_advance"))


class TransitionContractAndMigrationTests(unittest.TestCase):
    def test_transition_contract_matches_the_live_rules(self) -> None:
        root = Path(__file__).resolve().parents[2]
        fragment = json.loads(
            (root / "taskgen/core/rule_contracts/contracts/ppt/transition.json").read_text()
        )
        schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        self.assertEqual(list(Draft202012Validator(schema).iter_errors(fragment)), [])
        self.assertEqual(
            {contract["name"] for contract in fragment["contracts"]},
            {spec.name for spec in transition.RULE_SPECS},
        )
        for contract in fragment["contracts"]:
            self.assertLessEqual(len(contract["params_schema"]["properties"]), 4)

    def test_an_advance_time_is_asked_in_whole_seconds(self) -> None:
        # LibreOffice saves an advance time in whole seconds, so 1.2 s is stored as 1 s.
        root = Path(__file__).resolve().parents[2]
        fragment = json.loads(
            (root / "taskgen/core/rule_contracts/contracts/ppt/transition.json").read_text()
        )
        contract = next(item for item in fragment["contracts"] if item["name"] == "ppt_advance_time")
        validator = Draft202012Validator(contract["params_schema"])
        self.assertFalse(validator.is_valid({"minimum_milliseconds": 1200}))
        self.assertTrue(validator.is_valid({"minimum_milliseconds": 2000}))

class TransitionDurationAndSoundTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def deck(self, *bodies: str, media: bytes = WAVE, texts: tuple[str, ...] = ()) -> OpenXmlPackage:
        """A presentation whose slides carry the stated transition markup and one sound part, and
        say ``texts`` in a text box each, when given."""
        self._count += 1
        path = self.root / f"deck{self._count}.pptx"
        ids = "".join(
            f'<p:sldId id="{256 + index}" r:id="rId{index + 1}"/>'
            for index in range(len(bodies))
        )
        entries = "".join(
            f'<Relationship Id="rId{index + 1}" Type="{R}/slide" '
            f'Target="slides/slide{index + 1}.xml"/>'
            for index in range(len(bodies))
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {NS}><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>",
            )
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships(entries))
            for index, body in enumerate(bodies, start=1):
                archive.writestr(
                    f"ppt/slides/slide{index}.xml", slide(body, texts[index - 1] if index <= len(texts) else "")
                )
                archive.writestr(
                    f"ppt/slides/_rels/slide{index}.xml.rels",
                    relationships(
                        f'<Relationship Id="rIdSound" Type="{R}/audio" '
                        'Target="../media/chimes.wav"/>'
                        if media
                        else ""
                    ),
                )
            if media:
                archive.writestr("ppt/media/chimes.wav", media)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, seed: OpenXmlPackage | None = None, **params: object) -> bool:
        spec = next(spec for spec in transition.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, ShippedSource({}, seed) if seed is not None else None)

    def test_the_duration_is_read_off_the_p14_attribute_in_the_active_choice(self) -> None:
        doc = self.deck(
            '<mc:AlternateContent><mc:Choice Requires="p14">'
            '<p:transition spd="slow" advTm="3000" p14:dur="1200"><p:fade/></p:transition>'
            '</mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition>'
            "</mc:Fallback></mc:AlternateContent>"
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=1200)
        )
        for wrong in (1000, 3000):
            with self.subTest(expected_milliseconds=wrong):
                self.assertFalse(
                    self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=wrong)
                )

    def test_an_unqualified_duration_is_not_in_the_schema(self) -> None:
        doc = self.deck('<p:transition spd="slow" dur="1500"><p:push/></p:transition>')
        self.assertFalse(
            self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=1500)
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=1000)
        )

    def test_a_transition_stating_no_duration_runs_at_its_speed(self) -> None:
        doc = self.deck(
            '<p:transition spd="med"><p:fade/></p:transition>',
            "<p:transition><p:fade/></p:transition>",
            "",
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=750)
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_duration", slide=2, expected_milliseconds=500)
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=0)
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_duration", slide=3, expected_milliseconds=500)
        )

    def test_a_sound_whose_media_part_is_missing_plays_nothing(self) -> None:
        body = (
            '<p:transition><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound" name="chimes.wav"/>'
            "</p:stSnd></p:sndAc><p:fade/></p:transition>"
        )
        missing = self.deck(body, media=b"")
        self.assertFalse(
            self.check(missing, "ppt_transition_sound", slide=1, source_file="chimes.wav")
        )
        self.assertFalse(self.check(missing, "ppt_transition_sound", slide=1))
        self.assertTrue(
            self.check(missing, "ppt_transition_sound", seed=missing, slide=1, expected_present=False)
        )
        present = self.deck(body)
        self.assertTrue(
            self.check_ctx(present, ShippedSource({}, present), "ppt_transition_sound", slide=1, source_file="chimes.wav")
        )

    def test_a_started_sound_is_found_beside_the_preset(self) -> None:
        doc = self.deck(
            '<p:transition spd="fast"><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound" name="chimes.wav"/>'
            "</p:stSnd></p:sndAc><p:fade/></p:transition>"
        )
        seeded = ShippedSource({}, doc)
        self.assertTrue(self.check(doc, "ppt_transition_sound", slide=1))
        self.assertTrue(
            self.check_ctx(doc, seeded, "ppt_transition_sound", slide=1, source_file="chimes.wav")
        )
        self.assertFalse(
            self.check_ctx(doc, seeded, "ppt_transition_sound", slide=1, source_file="applause.wav")
        )

    def test_the_seed_names_a_sound_as_powerpoint_records_it(self) -> None:
        """PowerPoint stores applause.wav as media/audioN.wav and keeps the name on p:snd."""
        doc = self.deck(
            '<p:transition><p:sndAc><p:stSnd><p:snd r:embed="rIdSound" name="applause.wav" builtIn="1"/>'
            "</p:stSnd></p:sndAc><p:fade/></p:transition>"
        )
        seeded = ShippedSource({}, doc)
        self.assertTrue(self.check_ctx(doc, seeded, "ppt_transition_sound", slide=1, source_file="applause.wav"))
        self.assertTrue(self.check_ctx(doc, seeded, "ppt_transition_sound", slide=1, source_file="chimes.wav"))
        self.assertFalse(self.check_ctx(doc, seeded, "ppt_transition_sound", slide=1, source_file="drumroll.wav"))
        # The submission's own p:snd@name is a label, not the sound.
        self.assertFalse(self.check(doc, "ppt_transition_sound", slide=1, source_file="applause.wav"))

    def check_ctx(self, doc: OpenXmlPackage, context: object, name: str, **params: object) -> bool:
        spec = next(spec for spec in transition.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, context)

    def resaved_deck(self, name: str, label: str, media: bytes = WAVE) -> OpenXmlPackage:
        """A one-slide deck whose transition sound is an embedded WAV part called ``name``."""
        self._count += 1
        path = self.root / f"deck{self._count}.pptx"
        body = (
            f'<p:transition><p:sndAc><p:stSnd><p:snd r:embed="rIdSound" name="{label}"/>'
            "</p:stSnd></p:sndAc><p:fade/></p:transition>"
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/>'
                "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(f'<Relationship Id="rId1" Type="{R}/slide" Target="slides/slide1.xml"/>'),
            )
            archive.writestr("ppt/slides/slide1.xml", slide(body))
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(f'<Relationship Id="rIdSound" Type="{R}/audio" Target="../media/{name}"/>'),
            )
            archive.writestr(f"ppt/media/{name}", media)
        return OpenXmlPackage(path)

    def test_a_resaved_sound_is_recognised_by_its_bytes(self) -> None:
        # A resave renames applause.wav to media/audio1.wav and relabels p:snd@name to
        # match, so only the embedded bytes still identify the shipped source file.
        doc = self.resaved_deck("audio1.wav", "audio1.wav")
        shipped = self.root / "applause.wav"
        shipped.write_bytes(WAVE)
        context = ShippedSource({"applause.wav": shipped})
        self.assertTrue(
            self.check_ctx(doc, context, "ppt_transition_sound", slide=1, source_file="applause.wav")
        )
        # A shipped file whose bytes differ from the embedded WAV is not that sound.
        other = self.root / "drumroll.wav"
        other.write_bytes(b"RIFF\x24\x00\x00\x00WAVEdifferent")
        other_ctx = ShippedSource({"drumroll.wav": other})
        self.assertFalse(
            self.check_ctx(doc, other_ctx, "ppt_transition_sound", slide=1, source_file="drumroll.wav")
        )
        # With nothing shipped and no seed, nothing says which sound the file is.
        self.assertFalse(self.check(doc, "ppt_transition_sound", slide=1, source_file="applause.wav"))
        # The plain presence check does not depend on the name.
        self.assertTrue(self.check(doc, "ppt_transition_sound", slide=1))

    def test_finding_the_preset_still_skips_the_sound(self) -> None:
        doc = self.deck(
            '<p:transition spd="fast"><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound" name="chimes.wav"/>'
            "</p:stSnd></p:sndAc><p:fade/></p:transition>"
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="fade")
        )

    def test_a_transition_with_no_start_sound_satisfies_the_negation(self) -> None:
        doc = self.deck('<p:transition spd="fast"><p:sndAc/><p:fade/></p:transition>')
        self.assertTrue(
            self.check(doc, "ppt_transition_sound", seed=doc, slide=1, expected_present=False)
        )
        self.assertFalse(self.check(doc, "ppt_transition_sound", slide=1))

    def test_a_slide_outside_the_deck_asserts_nothing(self) -> None:
        doc = self.deck('<p:transition p14:dur="1500"><p:push/></p:transition>')
        self.assertFalse(
            self.check(doc, "ppt_transition_duration", slide=9, expected_milliseconds=1500)
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_sound", slide=9, expected_present=False)
        )

    def test_omitting_the_slide_requires_every_slide_to_be_timed(self) -> None:
        # Only slide 1 advances on its own, so "every slide advances after N"
        # must not pass on that one slide's timing while slide 2 is untimed.
        partial = self.deck(
            '<p:transition advTm="5000"><p:fade/></p:transition>',
            "<p:transition><p:fade/></p:transition>",
        )
        self.assertFalse(self.check(partial, "ppt_advance_time", seed=partial, minimum_milliseconds=3000))
        self.assertTrue(self.check(partial, "ppt_advance_time", slide=1, minimum_milliseconds=3000))
        timed = self.deck(
            '<p:transition advTm="5000"><p:fade/></p:transition>',
            '<p:transition advTm="4000"><p:fade/></p:transition>',
        )
        self.assertTrue(self.check(timed, "ppt_advance_time", seed=timed, minimum_milliseconds=3000))
        self.assertFalse(self.check(timed, "ppt_advance_time", seed=timed, minimum_milliseconds=4500))

    def test_deleting_the_slides_that_fall_short_is_not_every_slide_meeting_it(self) -> None:
        fade = '<p:transition spd="med" advTm="5000"><p:fade/></p:transition>'
        wipe = '<p:transition spd="med"><p:wipe/></p:transition>'
        texts = ("Intro", "Roadmap", "Thanks")
        seed = self.deck(wipe, fade, fade, texts=texts)
        honest = self.deck(fade, fade, fade, texts=texts)
        # The one slide with a wipe that does not advance on its own is deleted.
        deleted = self.deck(fade, fade, texts=texts[1:])
        moved = self.deck(fade, fade, fade, texts=("Roadmap", "Intro", "Thanks"))
        for name, params in (
            ("ppt_all_slides_transition_type", {"expected_type": "fade"}),
            ("ppt_advance_time", {"minimum_milliseconds": 5000}),
        ):
            with self.subTest(name=name):
                self.assertFalse(self.check(seed, name, seed=seed, **params))
                self.assertTrue(self.check(honest, name, seed=seed, **params))
                self.assertTrue(self.check(moved, name, seed=seed, **params))
                self.assertFalse(self.check(deleted, name, seed=seed, **params))
                self.assertFalse(self.check(honest, name, **params))
        # A slide that already met the rule takes nothing away when it is deleted.
        trimmed = self.deck(fade, fade, texts=("Intro", "Roadmap"))
        before = self.deck(fade, fade, fade, texts=texts)
        for name, params in (
            ("ppt_all_slides_transition_type", {"expected_type": "fade"}),
            ("ppt_advance_time", {"minimum_milliseconds": 5000}),
        ):
            with self.subTest(name=name, trimmed=True):
                self.assertTrue(self.check(trimmed, name, seed=before, **params))

    def test_deleting_the_slide_is_not_taking_its_transition_off_it(self) -> None:
        sounded = (
            '<p:transition spd="med"><p:fade/><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound" name="chimes.wav"/></p:stSnd></p:sndAc></p:transition>'
        )
        seed = self.deck("", sounded, "", texts=("Intro", "Roadmap", "Thanks"))
        deleted = self.deck("", "", texts=("Intro", "Thanks"))
        removed = self.deck("", "", "", texts=("Intro", "Roadmap", "Thanks"))
        negations = (
            ("ppt_slide_transition_present", {"slide": 2, "expected_present": False}),
            ("ppt_transition_sound", {"slide": 2, "expected_present": False}),
            ("ppt_transition_slide_count", {"expected_count": 0, "comparison": "equals"}),
            ("ppt_transition_slide_count", {"expected_count": 1, "comparison": "less_than"}),
            ("ppt_distinct_transition_type_count", {"expected_count": 0, "comparison": "equals"}),
        )
        for name, params in negations:
            with self.subTest(name=name, **params):
                self.assertFalse(self.check(seed, name, seed=seed, **params))
                self.assertFalse(self.check(deleted, name, seed=seed, **params))
                self.assertTrue(self.check(removed, name, seed=seed, **params))
                self.assertFalse(self.check(removed, name, **params))
        # The slide is the submission's at that position, as the assertion reads it, and the seed's
        # slide there wherever it now sits: a slide added before the seed's moves it on, and the
        # negation has to hold on both, so the seed's slide kept as it was still fails it.
        moved = self.deck("", "", "", "", texts=("Agenda", "Intro", "Roadmap", "Thanks"))
        kept = self.deck("", "", sounded, "", texts=("Agenda", "Intro", "Roadmap", "Thanks"))
        for name, params in negations[:2]:
            with self.subTest(name=name, moved=True):
                self.assertTrue(self.check(moved, name, seed=seed, **{**params, "slide": 3}))
                self.assertFalse(self.check(kept, name, seed=seed, **{**params, "slide": 3}))
                self.assertFalse(self.check(kept, name, seed=seed, **params))
        # A copy of the slide added after it is the slide at the copy's position, for the negation
        # and the assertion alike, so they cannot both hold.
        copied = self.deck("", sounded, "", "", texts=("Intro", "Roadmap", "Roadmap", "Thanks"))
        swapped = self.deck("", "", sounded, "", texts=("Intro", "Roadmap", "Roadmap", "Thanks"))
        for name, params in negations[:2]:
            with self.subTest(name=name, copied=True):
                asked = {**params, "slide": 3}
                self.assertTrue(self.check(copied, name, seed=seed, **asked))
                self.assertFalse(self.check(copied, name, seed=seed, **{**asked, "expected_present": True}))
                self.assertFalse(self.check(swapped, name, seed=seed, **asked))
                self.assertTrue(self.check(swapped, name, seed=seed, **{**asked, "expected_present": True}))
        # Asking for a transition is read off the slide as it is.
        self.assertTrue(self.check(seed, "ppt_slide_transition_present", slide=2, expected_present=True))
        self.assertTrue(self.check(seed, "ppt_transition_slide_count", expected_count=1, comparison="equals"))

    def test_deleting_a_slide_without_a_transition_takes_none_away(self) -> None:
        fade = '<p:transition spd="med"><p:fade/></p:transition>'
        seed = self.deck(fade, "", fade, texts=("Intro", "Appendix", "Thanks"))
        # "Delete the appendix slide and take every transition off": the appendix had none.
        cleared = self.deck("", "", texts=("Intro", "Thanks"))
        # Deleting the slides that had one is not taking it off them.
        emptied = self.deck("", texts=("Appendix",))
        for name, params in (
            ("ppt_transition_slide_count", {"expected_count": 0, "comparison": "equals"}),
            ("ppt_transition_slide_count", {"expected_count": 2, "comparison": "less_than"}),
            ("ppt_distinct_transition_type_count", {"expected_count": 0, "comparison": "equals"}),
        ):
            with self.subTest(name=name, **params):
                self.assertTrue(self.check(cleared, name, seed=seed, **params))
                self.assertFalse(self.check(emptied, name, seed=seed, **params))

    def test_a_deck_without_slides_answers_no_count(self) -> None:
        # Deleting every slide is not leaving the slides without transitions.
        empty = self.deck()
        for name in ("ppt_transition_slide_count", "ppt_distinct_transition_type_count"):
            for count in (0, 1):
                with self.subTest(rule=name, count=count):
                    self.assertFalse(self.check(empty, name, expected_count=count, comparison="equals"))
            with self.subTest(rule=name, deck="one plain slide"):
                plain = self.deck("")
                self.assertTrue(self.check(plain, name, seed=plain, expected_count=0, comparison="equals"))

class TransitionDirectionTests(TransitionDurationAndSoundTests):
    def test_the_direction_is_read_off_the_preset(self) -> None:
        doc = self.deck('<p:transition spd="fast"><p:wipe dir="d"/></p:transition>')
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="d")
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="u")
        )

    def test_a_preset_stating_no_direction_matches_nothing(self) -> None:
        doc = self.deck('<p:transition spd="fast"><p:fade/></p:transition>')
        self.assertFalse(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="d")
        )

    def test_a_split_states_its_orientation_apart_from_its_direction(self) -> None:
        doc = self.deck('<p:transition><p:split orient="vert" dir="in"/></p:transition>')
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="vert")
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="in")
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="horz")
        )

    def test_an_omitted_option_takes_the_schema_default(self) -> None:
        doc = self.deck(
            "<p:transition><p:push/></p:transition>",
            "<p:transition><p:split/></p:transition>",
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="l")
        )
        self.assertFalse(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="r")
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=2, expected_direction="horz")
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=2, expected_direction="out")
        )

    def test_the_sound_beside_the_preset_is_not_mistaken_for_it(self) -> None:
        doc = self.deck(
            '<p:transition spd="fast"><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound"/></p:stSnd></p:sndAc>'
            '<p:wipe dir="l"/></p:transition>'
        )
        self.assertTrue(
            self.check(doc, "ppt_transition_direction", slide=1, expected_direction="l")
        )

    def test_a_p14_preset_stating_no_option_takes_its_schema_default(self) -> None:
        for preset, defaults in (
            ("vortex", ("l",)),
            ("pan", ("l",)),
            ("doors", ("horz",)),
            ("window", ("horz",)),
            ("ripple", ("center",)),
            ("glitter", ("l", "diamond")),
            ("shred", ("in", "strip")),
            ("flythrough", ("in",)),
            ("warp", ("out",)),
            ("prism", ("l",)),
        ):
            with self.subTest(preset=preset):
                doc = self.deck(f"<p:transition><p14:{preset}/></p:transition>")
                for option in defaults:
                    self.assertTrue(
                        self.check(doc, "ppt_transition_direction", slide=1, expected_direction=option)
                    )
                self.assertFalse(
                    self.check(doc, "ppt_transition_direction", slide=1, expected_direction="r")
                )

    def test_a_left_right_p14_preset_has_no_default_direction(self) -> None:
        unstated = self.deck("<p:transition><p14:switch/></p:transition>")
        stated = self.deck('<p:transition><p14:switch dir="r"/></p:transition>')
        self.assertFalse(self.check(unstated, "ppt_transition_direction", slide=1, expected_direction="l"))
        self.assertTrue(self.check(stated, "ppt_transition_direction", slide=1, expected_direction="r"))

    def test_the_ribbon_names_the_side_the_slide_comes_in_from(self) -> None:
        # PowerPoint's Push "From Bottom" moves the slides up.
        doc = self.deck('<p:transition><p:push dir="u"/></p:transition>')
        self.assertTrue(self.check(doc, "ppt_transition_direction", slide=1, expected_direction="from_bottom"))
        self.assertFalse(self.check(doc, "ppt_transition_direction", slide=1, expected_direction="from_top"))
        from_right = self.deck("<p:transition><p:push/></p:transition>")
        self.assertTrue(self.check(from_right, "ppt_transition_direction", slide=1, expected_direction="from_right"))


class TransitionPresetTests(TransitionDurationAndSoundTests):
    def test_only_a_preset_the_format_defines_is_a_transition(self) -> None:
        doc = self.deck(
            '<p:transition spd="med"><p:uncover dir="d"/></p:transition>',
            '<p:transition spd="med"><p:pull dir="d"/></p:transition>',
            '<mc:AlternateContent><mc:Choice Requires="p14"><p:transition spd="slow" p14:dur="2000">'
            '<p14:vortex dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow">'
            "<p:fade/></p:transition></mc:Fallback></mc:AlternateContent>",
        )
        self.assertFalse(self.check(doc, "ppt_slide_transition_present", slide=1, expected_present=True))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=2, expected_type="pull"))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=3, expected_type="vortex"))

    def test_a_choice_powerpoint_does_not_understand_gives_way_to_the_fallback(self) -> None:
        doc = self.deck(
            '<mc:AlternateContent xmlns:x9="urn:example:unknown">'
            '<mc:Choice Requires="x9"><p:transition><p:push dir="u"/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition><p:wipe dir="d"/></p:transition></mc:Fallback></mc:AlternateContent>'
        )
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="wipe"))
        self.assertFalse(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="push"))
        self.assertTrue(self.check(doc, "ppt_transition_direction", slide=1, expected_direction="d"))

    def test_morph_is_a_transition(self) -> None:
        """The form PowerPoint writes: a p159 choice holding the Morph, beside a fallback fade."""
        morph = (
            '<mc:AlternateContent xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">'
            '<mc:Choice Requires="p159"><p:transition spd="slow" p14:dur="2000">'
            '<p159:morph option="byObject"/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
        )
        doc = self.deck(morph)
        self.assertTrue(self.check(doc, "ppt_slide_transition_present", slide=1, expected_present=True))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="morph"))
        self.assertFalse(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="fade"))
        self.assertTrue(self.check(doc, "ppt_transition_duration", slide=1, expected_milliseconds=2000))

    def test_a_pattern_transition_is_named_by_its_preset(self) -> None:
        def pattern(preset: str) -> str:
            return (
                '<mc:AlternateContent xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">'
                f'<mc:Choice Requires="p15"><p:transition spd="slow" p14:dur="2000"><p15:prstTrans {preset}/>'
                "</p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition>"
                "</mc:Fallback></mc:AlternateContent>"
            )

        doc = self.deck(
            pattern('prst="curtains"'), pattern('prst="wind" invX="1"'), pattern(""), pattern('prst="spin"')
        )
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="curtains"))
        self.assertFalse(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="prstTrans"))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=2, expected_type="wind"))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=3, expected_type="fallOver"))
        self.assertFalse(self.check(doc, "ppt_slide_transition_present", slide=4, expected_present=True))
        self.assertTrue(
            self.check(doc, "ppt_distinct_transition_type_count", expected_count=3, comparison="equals")
        )

    def test_an_option_outside_its_schema_type_runs_no_transition(self) -> None:
        doc = self.deck(
            '<p:transition spd="fast"><p:wipe dir="left"/></p:transition>',
            '<p:transition spd="fast"><p:wipe dir="l"/></p:transition>',
            '<p:transition><p:wheel spokes="four"/></p:transition>',
            '<p:transition><p:split orient="vert" dir="u"/></p:transition>',
        )
        self.assertFalse(self.check(doc, "ppt_slide_transition_type", slide=1, expected_type="wipe"))
        self.assertTrue(self.check(doc, "ppt_slide_transition_type", slide=2, expected_type="wipe"))
        self.assertFalse(self.check(doc, "ppt_slide_transition_present", slide=3, expected_present=True))
        self.assertFalse(self.check(doc, "ppt_slide_transition_present", slide=4, expected_present=True))

    def test_a_transition_sound_has_to_be_a_wav_file(self) -> None:
        body = (
            '<p:transition spd="med"><p:fade/><p:sndAc><p:stSnd>'
            '<p:snd r:embed="rIdSound" name="chimes.wav"/></p:stSnd></p:sndAc></p:transition>'
        )
        mp3 = self.deck(body, media=b"ID3\x04\x00\x00\x00\x00\x00\x00\xff\xfb")
        self.assertFalse(self.check(mp3, "ppt_transition_sound", slide=1))
        self.assertTrue(self.check(mp3, "ppt_transition_sound", seed=mp3, slide=1, expected_present=False))
        self.assertTrue(self.check(self.deck(body), "ppt_transition_sound", slide=1))


if __name__ == "__main__":
    unittest.main()
