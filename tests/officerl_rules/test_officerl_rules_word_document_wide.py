"""Rules about every paragraph of a Word document's body at once."""

from __future__ import annotations

import re
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import Pt

from officerl_rules.engine import ScoreContext
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import RULE_REGISTRY


def each_run(edit: Callable[[object], None], *, headings: bool = True) -> Callable[[docx.document.Document], None]:
    """An edit applied to every run of the body, or of its paragraphs that are no heading."""

    def apply(document: docx.document.Document) -> None:
        for paragraph in document.paragraphs:
            if headings or not paragraph.style.name.startswith("Heading"):
                for run in paragraph.runs:
                    edit(run)

    return apply


def table_font(name: str) -> Callable[[docx.document.Document], None]:
    """An edit setting the font of the text in the document's one table cell."""

    def apply(document: docx.document.Document) -> None:
        document.tables[0].cell(0, 0).paragraphs[0].runs[0].font.name = name

    return apply


class DocumentWideCase(unittest.TestCase):
    def setUp(self) -> None:
        self._directory = tempfile.TemporaryDirectory()
        self.addCleanup(self._directory.cleanup)
        self.root = Path(self._directory.name)
        self.seed = self.build("seed")

    def build(self, name: str, *edits: Callable[[docx.document.Document], None]) -> Path:
        document = docx.Document()
        document.add_heading("Quarterly Report", 1)
        paragraph = document.add_paragraph("America's well-known results ")
        paragraph.add_run("rose sharply").font.highlight_color = WD_COLOR_INDEX.YELLOW
        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).paragraphs[0].add_run("Cell text")
        document.add_paragraph("Second paragraph of the body.")
        for edit in edits:
            edit(document)
        path = self.root / f"{name}.docx"
        document.save(path)
        return path

    def check(self, path: Path, name: str, *, seed: Path | None = None, **params: object) -> bool:
        context = ScoreContext(self.root, {}, result_path=path, seed=(seed or self.seed).read_bytes())
        with OpenXmlPackage(path) as doc:
            return RULE_REGISTRY[name].evaluate(doc, RuleDefinition(name, params, "g", "e"), context)


class DocumentFormatTests(DocumentWideCase):
    def test_a_font_set_on_every_run_answers_and_one_left_out_does_not(self) -> None:
        font = each_run(lambda run: setattr(run.font, "name", "Times New Roman"))
        # The paragraphs outside the table, and then the table cell too.
        missed = self.build("missed", font)
        self.assertFalse(self.check(missed, "word_document_font", expected_font="Times New Roman"))
        everywhere = self.build("everywhere", font, table_font("Times New Roman"))
        self.assertTrue(self.check(everywhere, "word_document_font", expected_font="Times New Roman"))
        self.assertFalse(self.check(self.seed, "word_document_font", expected_font="Times New Roman"))

    def test_scope_can_leave_the_headings_out(self) -> None:
        body = self.build(
            "body",
            each_run(lambda run: setattr(run.font, "name", "Times New Roman"), headings=False),
            table_font("Times New Roman"),
        )
        self.assertFalse(self.check(body, "word_document_font", expected_font="Times New Roman"))
        self.assertTrue(
            self.check(body, "word_document_font", expected_font="Times New Roman", scope="except_headings")
        )
        self.assertFalse(self.check(body, "word_document_font", expected_font="Times New Roman", scope="headings"))

    def test_size_and_format_are_read_on_every_run(self) -> None:
        def size(document: docx.document.Document) -> None:
            each_run(lambda run: setattr(run.font, "size", Pt(12)))(document)
            document.tables[0].cell(0, 0).paragraphs[0].runs[0].font.size = Pt(12)

        sized = self.build("sized", size)
        self.assertTrue(self.check(sized, "word_document_font_size", expected_size=12))
        self.assertFalse(self.check(sized, "word_document_font_size", expected_size=11))

        def italic(document: docx.document.Document) -> None:
            each_run(lambda run: setattr(run.font, "italic", True))(document)
            document.tables[0].cell(0, 0).paragraphs[0].runs[0].font.italic = True

        slanted = self.build("slanted", italic)
        self.assertTrue(self.check(slanted, "word_document_text_format", format="italic"))
        self.assertFalse(self.check(self.seed, "word_document_text_format", format="italic"))
        self.assertTrue(self.check(self.seed, "word_document_text_format", format="italic", expected_state=False))

    def test_removing_all_highlighting_is_highlight_off(self) -> None:
        cleared = self.build("cleared", each_run(lambda run: setattr(run.font, "highlight_color", None)))
        self.assertTrue(self.check(cleared, "word_document_text_format", format="highlight", expected_state=False))
        self.assertFalse(self.check(self.seed, "word_document_text_format", format="highlight", expected_state=False))
        # One run highlighted is not all of them.
        self.assertFalse(self.check(self.seed, "word_document_text_format", format="highlight"))

    def test_alignment_and_line_spacing_are_read_on_every_paragraph(self) -> None:
        def justified_double(document: docx.document.Document) -> None:
            paragraphs = [*document.paragraphs, document.tables[0].cell(0, 0).paragraphs[0]]
            for paragraph in paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                paragraph.paragraph_format.line_spacing = 2.0

        done = self.build("done", justified_double)
        self.assertTrue(self.check(done, "word_document_alignment", expected_alignment="justify"))
        self.assertTrue(self.check(done, "word_document_line_spacing", expected=2, unit="multiple"))
        self.assertFalse(self.check(done, "word_document_line_spacing", expected=2, unit="points"))
        self.assertFalse(self.check(self.seed, "word_document_alignment", expected_alignment="justify"))
        self.assertFalse(self.check(self.seed, "word_document_line_spacing", expected=2, unit="multiple"))


class DocumentTextCaseTests(DocumentWideCase):
    @staticmethod
    def retyped(transform: Callable[[str], str]) -> Callable[[docx.document.Document], None]:
        def apply(document: docx.document.Document) -> None:
            paragraphs = [*document.paragraphs, document.tables[0].cell(0, 0).paragraphs[0]]
            for paragraph in paragraphs:
                for run in paragraph.runs:
                    run.text = transform(run.text)

        return apply

    def test_typed_text_in_the_asked_case_answers(self) -> None:
        lower = self.build("lower", self.retyped(str.lower))
        self.assertTrue(self.check(lower, "word_document_text_case", expected_case="lower"))
        self.assertFalse(self.check(lower, "word_document_text_case", expected_case="upper"))
        upper = self.build("upper", self.retyped(str.upper))
        self.assertTrue(self.check(upper, "word_document_text_case", expected_case="upper"))
        self.assertFalse(self.check(self.seed, "word_document_text_case", expected_case="lower"))

    def test_a_title_cased_word_keeps_its_apostrophe_and_splits_at_a_hyphen(self) -> None:
        def title(text: str) -> str:
            return re.sub(r"[^\W_]+(?:'[^\W_]+)*", lambda word: word[0][:1].upper() + word[0][1:].lower(), text)

        titled = self.build("titled", self.retyped(title))
        self.assertTrue(self.check(titled, "word_document_text_case", expected_case="title"))
        python_title = self.build("python_title", self.retyped(str.title))
        self.assertFalse(self.check(python_title, "word_document_text_case", expected_case="title"))

    def test_all_caps_formatting_is_upper_case_as_drawn(self) -> None:
        def caps(document: docx.document.Document) -> None:
            each_run(lambda run: setattr(run.font, "all_caps", True))(document)
            document.tables[0].cell(0, 0).paragraphs[0].runs[0].font.all_caps = True

        capped = self.build("capped", caps)
        self.assertTrue(self.check(capped, "word_document_text_case", expected_case="upper"))
        self.assertFalse(self.check(capped, "word_document_text_case", expected_case="lower"))
        small = self.build("small", each_run(lambda run: setattr(run.font, "small_caps", True)))
        self.assertFalse(self.check(small, "word_document_text_case", expected_case="upper"))

    def test_rewording_or_a_missing_seed_fails(self) -> None:
        reworded = self.build("reworded", self.retyped(lambda text: text.lower().replace("rose", "climbed")))
        self.assertFalse(self.check(reworded, "word_document_text_case", expected_case="lower"))
        lower = self.build("lower", self.retyped(str.lower))
        self.assertFalse(self.check(lower, "word_document_text_case", seed=lower, expected_case="lower"))
        with OpenXmlPackage(lower) as doc:
            rule = RuleDefinition("word_document_text_case", {"expected_case": "lower"}, "g", "e")
            self.assertFalse(RULE_REGISTRY["word_document_text_case"].evaluate(doc, rule, ScoreContext(self.root, {})))


if __name__ == "__main__":
    unittest.main()
