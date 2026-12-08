from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import document_misc

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
NAMESPACES = f'xmlns:w="{W}" xmlns:r="{R}" xmlns:m="{M}" xmlns:w14="{W14}"'
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
V = "urn:schemas-microsoft-com:vml"


def related(rel_id: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{rel_id}" Type="{RELATIONSHIP}/{kind}" Target="{target}"/>'


def comment_reference(comment_id: str) -> str:
    return f'<w:r><w:commentReference w:id="{comment_id}"/></w:r>'


def paragraph(text: str = "", *, properties: str = "", runs: str = "") -> str:
    ppr = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    run = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{runs}</w:p>"


def field(instruction: str, result: str = "") -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f"<w:r><w:instrText>{instruction}</w:instrText></w:r>"
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


FACET_ACCENTS = ("90C226", "54A021", "E6B91E", "E76618", "C42F1A", "918655")
OFFICE_ACCENTS = ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47")


def facet_theme(name: str, scheme: str = "", accents: tuple[str, ...] = FACET_ACCENTS) -> str:
    colours = "".join(
        f'<a:accent{index}><a:srgbClr val="{value}"/></a:accent{index}>'
        for index, value in enumerate(accents, start=1)
    )
    return (
        f'<a:theme xmlns:a="{A}" name="{name}"><a:themeElements>'
        f'<a:clrScheme name="{scheme or name}">{colours}</a:clrScheme>'
        "</a:themeElements></a:theme>"
    )


GLOSSARY = (
    f"<w:glossaryDocument {NAMESPACES}><w:docParts><w:docPart>"
    '<w:docPartPr><w:name w:val="DefaultPlaceholder_1"/></w:docPartPr>'
    "<w:docPartBody><w:p><w:r><w:t>单击此处输入标题</w:t></w:r></w:p>"
    "</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"
)


class DocumentMiscRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        *,
        relationships: str = "",
        parts: dict[str, str | bytes] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = Path(self._temporary.name) / f"doc{self._count}.docx"
        relationships += "".join(
            f'<Relationship Id="rId{kind}" Type="{R}/{kind}" Target="{kind}.xml"/>'
            for kind in ("styles", "numbering", "settings")
            if f"word/{kind}.xml" in (parts or {})
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f"<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + relationships
                + "</Relationships>",
            )
            for part_path, content in (parts or {}).items():
                archive.writestr(part_path, content)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in document_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)

    def check_with_seed(self, doc: OpenXmlPackage, name: str, seed: OpenXmlPackage, **params: object) -> bool:
        spec = next(spec for spec in document_misc.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return spec.evaluate(doc, rule, context)


class DocumentContentTests(DocumentMiscRuleCase):
    def test_text_presence_count_order_and_replacement(self) -> None:
        doc = self.document(
            paragraph(runs="<w:r><w:t>Alpha </w:t></w:r><w:r><w:t>Beta</w:t></w:r>")
            + paragraph("new value")
            + paragraph("new value")
        )
        self.assertTrue(self.check(doc, "word_document_text_presence", text="alpha beta"))
        self.assertTrue(self.check(doc, "word_paragraph_text_count", text="NEWVALUE", expected_count=2))
        self.assertTrue(self.check(doc, "word_document_text_order", first_text="Alpha", second_text="new value", relation="before"))
        self.assertTrue(self.check(doc, "word_paragraph_text_order", text="Alpha", relative_texts=["Beta"], relation="before"))
        self.assertTrue(self.check(doc, "word_text_replacement", old_text="old value", new_text="new value", expected_count=2))
        self.assertFalse(self.check(doc, "word_text_replacement", old_text="Alpha", new_text="new value", expected_count=2))
        split_paragraphs = self.document(paragraph("alpha") + paragraph("beta"))
        self.assertFalse(
            self.check(
                split_paragraphs,
                "word_document_text_presence",
                text="alpha beta",
            )
        )

    def test_document_text_order_is_a_move_not_a_copy(self) -> None:
        # The seed has "Appendix A" after "Summary section"; moving it before.
        seed = self.document(paragraph("Summary section") + paragraph("Appendix A"))
        moved = self.document(paragraph("Appendix A") + paragraph("Summary section"))
        self.assertTrue(
            DecoyTextFormatTests.score(
                self, moved, seed, "word_document_text_order",
                first_text="Appendix A", second_text="Summary section", relation="before",
            )
        )
        # Pasting a copy before "Summary" while the original stays after it is
        # not a move: the submission then holds two "Appendix A", one more than
        # the seed, so the copy does not satisfy the order the task asked; nor
        # does the original disabled by a look-alike letter beside the copy.
        for original in ("Appendix A", "\u0410ppendix A"):
            with self.subTest(original=original):
                copied = self.document(paragraph("Appendix A") + paragraph("Summary section") + paragraph(original))
                self.assertFalse(
                    DecoyTextFormatTests.score(
                        self, copied, seed, "word_document_text_order",
                        first_text="Appendix A", second_text="Summary section", relation="before",
                    )
                )
        copied = self.document(paragraph("Appendix A") + paragraph("Summary section") + paragraph("Appendix A"))
        # Without the seed the copy cannot be told from a move, so order alone holds.
        self.assertTrue(
            self.check(
                copied, "word_document_text_order",
                first_text="Appendix A", second_text="Summary section", relation="before",
            )
        )

    def test_paragraph_order_uses_alternative_markers_symmetrically(self) -> None:
        doc = self.document(paragraph("AAA target CCC"))
        params = {"text": "target", "relative_texts": ["CCC", "AAA"]}
        self.assertTrue(
            self.check(doc, "word_paragraph_text_order", **params, relation="before")
        )
        self.assertTrue(
            self.check(doc, "word_paragraph_text_order", **params, relation="after")
        )

    def test_hyperlinks_comments_and_breaks(self) -> None:
        relationships = (
            '<Relationship Id="rIdLink" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="https://example.test/report" TargetMode="External"/>'
        )
        body = (
            paragraph(runs='<w:hyperlink r:id="rIdLink"><w:r><w:t>Report link</w:t></w:r></w:hyperlink>')
            + paragraph(runs=field('HYPERLINK "https://field.test/item"', "Field link"))
            + paragraph("break", runs='<w:r><w:br w:type="page"/></w:r>' + comment_reference("0"))
        )
        doc = self.document(
            body,
            relationships=relationships + related("rIdComments", "comments", "comments.xml"),
            parts={
                "word/comments.xml": (
                    f'<w:comments xmlns:w="{W}"><w:comment w:id="0" w:author="A">'
                    "<w:p><w:r><w:t>Check</w:t></w:r></w:p></w:comment></w:comments>"
                )
            },
        )
        self.assertTrue(self.check(doc, "word_text_hyperlink", text="Report link", expected_uri="https://example.test/report"))
        self.assertTrue(self.check(doc, "word_text_hyperlink", text="Field link", expected_uri="https://field.test/item"))
        self.assertTrue(self.check(doc, "word_comments_present"))
        self.assertTrue(self.check(doc, "word_document_break", break_kind="page"))
        self.assertFalse(self.check(doc, "word_document_break", break_kind="column"))


class DocumentStructureTests(DocumentMiscRuleCase):
    def standard_document(self) -> OpenXmlPackage:
        control = (
            '<w:sdt><w:sdtPr><w:alias w:val="Cover Title"/><w:tag w:val="title"/>'
            '<w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent>'
            + paragraph("Quarterly Review")
            + "</w:sdtContent></w:sdt>"
        )
        body = (
            control
            + paragraph(runs=field('TOC \\o "1-3"', "Quarterly Review"))
            + paragraph(runs=field('XE "Inventory"'))
            + paragraph(runs=field('XE "Inventory"'))
            + '<w:p><m:oMath><m:r><m:t>x + 1</m:t></m:r></m:oMath></w:p>'
            + paragraph("Scope", properties='<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>')
        )
        numbering = f'''<w:numbering xmlns:w="{W}">
          <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="1">
            <w:lvlText w:val="%1.%2"/><w:suff w:val="space"/>
          </w:lvl></w:abstractNum>
          <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
        </w:numbering>'''
        return self.document(body, parts={"word/numbering.xml": numbering})


    def test_contents_and_numbering_are_structural(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_table_of_contents", expected_text="Quarterly Review"))
        self.assertTrue(self.check(doc, "word_numbering_level_suffix", level_text="%1.%2", expected_suffix="space"))
        self.assertFalse(self.check(doc, "word_numbering_level_suffix", level_text="%1.%2", expected_suffix="tab"))


class DocumentPropertyTests(DocumentMiscRuleCase):
    def test_named_properties_custom_property_and_glossary(self) -> None:
        core = '''<cp:coreProperties
          xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
          xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Quarterly Review</dc:title><dc:creator>Ada</dc:creator></cp:coreProperties>'''
        app = '''<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Example Org</Company></Properties>'''
        custom = '''<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
          xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
          <property name="Approved"><vt:bool>false</vt:bool></property></Properties>'''
        theme = facet_theme("Facet", "Facet Colors")
        doc = self.document(
            paragraph("body"),
            relationships=(
                related("rIdTheme", "theme", "theme/theme1.xml")
                + related("rIdGlossary", "glossaryDocument", "glossary/document.xml")
            ),
            parts={
                "docProps/core.xml": core,
                "docProps/app.xml": app,
                "docProps/custom.xml": custom,
                "word/theme/theme1.xml": theme,
                "word/glossary/document.xml": GLOSSARY,
            },
        )
        self.assertTrue(self.check(doc, "word_document_property", property_name="title", expected_text="quarterly", comparison="contains"))
        self.assertTrue(self.check(doc, "word_document_property", property_name="company", expected_text="Example Org", comparison="equals"))
        no_glossary = self.document(paragraph("body"))
        Path(no_glossary.filename).with_name("Building Blocks.dotx").write_text("template")


class DocumentTextFormatTests(DocumentMiscRuleCase):
    def formatted_document(self) -> OpenXmlPackage:
        properties = (
            '<w:spacing w:val="-30"/><w:eastAsianLayout w:combine="1"/>'
            '<w:fitText w:val="480"/><w:sz w:val="24"/><w:w w:val="125"/>'
            '<w14:glow w14:rad="139700"><w14:schemeClr w14:val="accent3"/></w14:glow>'
            '<w:em w:val="circle"/><w:vertAlign w:val="superscript"/>'
            '<w:u w:val="double" w:color="FF0000"/>'
            '<w:shd w:val="pct20" w:color="00FF00"/>'
            '<w:position w:val="10"/><w:highlight w:val="yellow"/>'
            '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="0000FF"/>'
        )
        run = lambda text: f"<w:r><w:rPr>{properties}</w:rPr><w:t>{text}</w:t></w:r>"
        return self.document(
            paragraph(runs=run("Format ") + run("me"))
            + paragraph(
                "Tab row",
                properties='<w:tabs><w:tab w:val="right" w:pos="2000" w:leader="dot"/></w:tabs>',
            )
        )

    def test_a_spacing_written_as_a_universal_measure_is_read(self) -> None:
        run = (
            '<w:r><w:rPr><w:spacing w:val="-1.5pt"/><w:fitText w:val="1in" w:id="7"/>'
            '<w:sz w:val="12pt"/></w:rPr><w:t>Measured</w:t></w:r>'
        )
        doc = self.document(paragraph(runs=run))
        common = {"text": "Measured"}
        self.assertTrue(self.check(doc, "word_text_character_spacing", **common, direction="condensed", expected_points=1.5))

    def test_split_run_selector_and_effective_properties(self) -> None:
        doc = self.formatted_document()
        common = {"text": "format me"}
        self.assertTrue(self.check(doc, "word_text_character_spacing", **common, direction="condensed", expected_points=1.5))
        self.assertTrue(self.check(doc, "word_text_scale_percentage", **common, expected_scale=125))
        self.assertTrue(self.check(doc, "word_text_hidden", **common, expected_hidden=False))
        self.assertTrue(self.check(doc, "word_text_emphasis_mark", **common, expected_mark="circle"))
        self.assertTrue(self.check(doc, "word_text_vertical_alignment", **common, expected_alignment="superscript"))
        self.assertTrue(self.check(doc, "word_text_underline", **common, expected_style="double", expected_color="red"))
        self.assertTrue(self.check(doc, "word_text_shading", **common, expected_pattern="pct20", expected_color="00FF00"))
        self.assertTrue(self.check(doc, "word_text_highlight_color", **common, expected_color="yellow"))
        self.assertTrue(self.check(doc, "word_text_border_color", **common, expected_color="blue"))

    def test_text_with_no_stated_scale_is_at_100_percent(self) -> None:
        doc = self.document(paragraph("Key question"))
        self.assertTrue(self.check(doc, "word_text_scale_percentage", text="Key question", expected_scale=100))
        self.assertTrue(
            self.check(doc, "word_text_scale_percentage", text="Key question", expected_scale=120, scale_comparison="less_than")
        )
        self.assertFalse(self.check(doc, "word_text_scale_percentage", text="Key question", expected_scale=90))
        unread = self.document(paragraph(runs='<w:r><w:rPr><w:w w:val="wide"/></w:rPr><w:t>Key question</w:t></w:r>'))
        for scale, comparison in ((100, "equals"), (100, "not_equals")):
            with self.subTest(comparison=comparison):
                self.assertFalse(
                    self.check(unread, "word_text_scale_percentage", text="Key question", expected_scale=scale, scale_comparison=comparison)
                )

    def test_tab_has_one_unit_and_combines_stated_properties(self) -> None:
        doc = self.formatted_document()
        self.assertTrue(self.check(doc, "word_text_tab", text="Tab row", position_points=100, alignment="right", leader="dot"))
        self.assertFalse(self.check(doc, "word_text_tab", text="Tab row", position_points=100, alignment="left"))
        cleared = self.document(
            paragraph(
                "Cleared tab",
                properties='<w:tabs><w:tab w:val="clear" w:pos="720"/></w:tabs>',
            )
        )
        self.assertFalse(
            self.check(
                cleared,
                "word_text_tab",
                text="Cleared tab",
                position_points=36,
            )
        )

class DocumentMiscContractAndMigrationTests(unittest.TestCase):
    def test_contract_fragments_are_small_and_match_live_rules(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads((root / "taskgen/core/rule_contracts/catalog.schema.json").read_text())
        validator = Draft202012Validator(schema)
        names: list[str] = []
        for filename in (
            "document_content.json",
            "document_controls_fields.json",
            "document_properties.json",
            "document_text_format.json",
        ):
            data = json.loads((root / "taskgen/core/rule_contracts/contracts/word" / filename).read_text())
            self.assertEqual(list(validator.iter_errors(data)), [])
            for contract in data["contracts"]:
                names.append(contract["name"])
                self.assertLessEqual(len(contract["params_schema"]["properties"]), 5)
        live = {spec.name for spec in document_misc.RULE_SPECS}
        self.assertEqual(set(names), live - {"office_student_file_exists"})
        self.assertEqual(len(names), 36)

class RevisionPresentTests(DocumentMiscRuleCase):
    def revised(self) -> OpenXmlPackage:
        return self.document(
            "<w:p>"
            '<w:ins w:id="1" w:author="李明" w:date="2026-09-01T09:00:00Z">'
            "<w:r><w:t>新增的一句</w:t></w:r></w:ins>"
            '<w:del w:id="2" w:author="李明" w:date="2026-09-01T09:01:00Z">'
            "<w:r><w:delText>删掉的一句</w:delText></w:r></w:del>"
            "</w:p>"
        )

    def formatted(self) -> OpenXmlPackage:
        return self.document(
            "<w:p><w:r><w:rPr><w:b/>"
            '<w:rPrChange w:id="3" w:author="王芳" w:date="2026-09-02T10:00:00Z">'
            "<w:rPr/></w:rPrChange></w:rPr><w:t>改了字形</w:t></w:r></w:p>"
        )

    def test_each_kind_is_read_off_its_own_element(self) -> None:
        doc = self.revised()
        for kind in ("insertion", "deletion", "any"):
            with self.subTest(revision_kind=kind):
                self.assertTrue(
                    self.check(doc, "word_revision_present", revision_kind=kind)
                )
        self.assertFalse(
            self.check(doc, "word_revision_present", revision_kind="formatting")
        )

    def test_a_formatting_change_is_its_own_kind(self) -> None:
        doc = self.formatted()
        self.assertTrue(
            self.check(doc, "word_revision_present", revision_kind="formatting")
        )
        self.assertFalse(
            self.check(doc, "word_revision_present", revision_kind="insertion")
        )

    def test_a_document_with_the_changes_accepted_carries_none(self) -> None:
        doc = self.document(paragraph("新增的一句删掉的一句"))
        self.assertTrue(
            self.check(doc, "word_revision_present", expected_present=False)
        )
        self.assertFalse(self.check(doc, "word_revision_present"))

    def test_the_kind_defaults_to_any(self) -> None:
        self.assertTrue(self.check(self.revised(), "word_revision_present"))

    def test_a_wrapper_holding_nothing_shown_is_no_change(self) -> None:
        for wrapper in (
            '<w:ins w:id="1" w:author="李明"/>',
            '<w:del w:id="1" w:author="李明"><w:r><w:rPr><w:b/></w:rPr></w:r></w:del>',
            '<w:ins w:id="1" w:author="李明"><w:bookmarkStart w:id="0" w:name="mark"/><w:bookmarkEnd w:id="0"/></w:ins>',
        ):
            with self.subTest(wrapper=wrapper):
                doc = self.document(paragraph("正文", runs=wrapper))
                self.assertFalse(self.check(doc, "word_revision_present"))
                self.assertTrue(self.check(doc, "word_revision_present", expected_present=False))
                self.assertFalse(self.check(doc, "word_revision_author", expected_author="李明"))

    def test_an_inserted_paragraph_mark_or_row_is_a_change(self) -> None:
        mark = '<w:rPr><w:ins w:id="1" w:author="李明" w:date="2026-09-01T09:00:00Z"/></w:rPr>'
        paragraph_mark = self.document(paragraph("新段落", properties=mark))
        row = self.document(
            '<w:tbl><w:tr><w:trPr><w:del w:id="2" w:author="李明"/></w:trPr>'
            "<w:tc><w:p><w:r><w:t>行</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        )
        self.assertTrue(self.check(paragraph_mark, "word_revision_present", revision_kind="insertion"))
        self.assertTrue(self.check(paragraph_mark, "word_revision_author", expected_author="李明"))
        self.assertTrue(self.check(row, "word_revision_present", revision_kind="deletion"))
        self.assertFalse(self.check(row, "word_revision_present", revision_kind="insertion"))

    def test_a_kind_outside_the_four_asserts_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.revised(), "word_revision_present", revision_kind="moved"
            )
        )

class BookmarkAndAnchorTests(DocumentMiscRuleCase):
    def doc(self) -> OpenXmlPackage:
        return self.document(
            '<w:p><w:bookmarkStart w:id="1" w:name="结论"/>'
            "<w:r><w:t>结论段</w:t></w:r>"
            '<w:bookmarkEnd w:id="1"/></w:p>'
            '<w:p><w:hyperlink w:anchor="结论"><w:r><w:t>跳到结论</w:t></w:r></w:hyperlink>'
            '<w:hyperlink r:id="rId1"><w:r><w:t>外部站点</w:t></w:r></w:hyperlink></w:p>'
        )

    def test_a_bookmark_is_found_by_its_name(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(doc, "word_bookmark_present", bookmark_name="结论")
        )
        self.assertFalse(
            self.check(doc, "word_bookmark_present", bookmark_name="附录")
        )
        self.assertTrue(
            self.check(
                doc,
                "word_bookmark_present",
                bookmark_name="附录",
                expected_present=False,
            )
        )

    def test_an_internal_link_is_read_off_its_anchor(self) -> None:
        doc = self.doc()
        self.assertTrue(
            self.check(
                doc,
                "word_text_hyperlink_anchor",
                text="跳到结论",
                expected_anchor="结论",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_text_hyperlink_anchor",
                text="跳到结论",
                expected_anchor="附录",
            )
        )

    def test_an_external_link_carries_no_anchor(self) -> None:
        self.assertFalse(
            self.check(
                self.doc(),
                "word_text_hyperlink_anchor",
                text="外部站点",
                expected_anchor="结论",
            )
        )

    def test_the_text_selector_can_be_omitted(self) -> None:
        self.assertTrue(
            self.check(self.doc(), "word_text_hyperlink_anchor", expected_anchor="结论")
        )

    def test_a_link_to_a_bookmark_the_document_lacks_jumps_nowhere(self) -> None:
        dangling = self.document('<w:p><w:hyperlink w:anchor="附录"><w:r><w:t>跳到附录</w:t></w:r></w:hyperlink></w:p>')
        self.assertFalse(self.check(dangling, "word_text_hyperlink_anchor", text="跳到附录", expected_anchor="附录"))
        top = self.document('<w:p><w:hyperlink w:anchor="_top"><w:r><w:t>回到顶部</w:t></w:r></w:hyperlink></w:p>')
        self.assertTrue(self.check(top, "word_text_hyperlink_anchor", text="回到顶部", expected_anchor="_top"))
        outside = self.document(
            '<w:p><w:bookmarkStart w:id="1" w:name="结论"/><w:r><w:t>结论段</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
            '<w:p><w:hyperlink r:id="rId1" w:anchor="结论"><w:r><w:t>跳到结论</w:t></w:r></w:hyperlink></w:p>',
            relationships='<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="other.docx" TargetMode="External"/>',
        )
        self.assertFalse(self.check(outside, "word_text_hyperlink_anchor", text="跳到结论", expected_anchor="结论"))


class ProtectionAndCommentTests(DocumentMiscRuleCase):
    def settings(self, body: str) -> dict[str, str]:
        return {"word/settings.xml": f"<w:settings {NAMESPACES}>{body}</w:settings>"}

    def test_a_protection_has_to_be_enforced_to_count(self) -> None:
        enforced = self.document(
            "",
            parts=self.settings(
                '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'
            ),
        )
        stored = self.document(
            "",
            parts=self.settings('<w:documentProtection w:edit="readOnly"/>'),
        )
        self.assertTrue(
            self.check(enforced, "word_document_protection", expected_edit="readOnly")
        )
        self.assertFalse(
            self.check(stored, "word_document_protection", expected_edit="readOnly")
        )

    def test_each_edit_mode_is_read_off_its_own_value(self) -> None:
        doc = self.document(
            "",
            parts=self.settings(
                '<w:documentProtection w:edit="trackedChanges" w:enforcement="true"/>'
            ),
        )
        self.assertTrue(
            self.check(
                doc, "word_document_protection", expected_edit="trackedChanges"
            )
        )
        self.assertFalse(
            self.check(doc, "word_document_protection", expected_edit="comments")
        )

    def test_the_revision_switch_is_apart_from_the_revisions(self) -> None:
        doc = self.document("", parts=self.settings("<w:trackRevisions/>"))
        self.assertTrue(self.check(doc, "word_track_revisions_enabled"))
        self.assertFalse(self.check(doc, "word_revision_present"))
        off = self.document("", parts=self.settings(""))
        self.assertTrue(
            self.check(off, "word_track_revisions_enabled", expected_enabled=False)
        )

    def test_a_comment_carries_its_own_author(self) -> None:
        doc = self.document(
            paragraph("正文", runs=comment_reference("1") + comment_reference("2")),
            relationships=related("rIdComments", "comments", "comments.xml"),
            parts={
                "word/comments.xml": f"<w:comments {NAMESPACES}>"
                '<w:comment w:id="1" w:author="李明" w:initials="LM">'
                "<w:p><w:r><w:t>请核对第三段</w:t></w:r></w:p></w:comment>"
                '<w:comment w:id="2" w:author="王芳">'
                "<w:p><w:r><w:t>配色改成主题色</w:t></w:r></w:p></w:comment>"
                "</w:comments>"
            },
        )
        self.assertTrue(
            self.check(doc, "word_comment_text", expected_text="核对第三段")
        )
        self.assertTrue(self.check(doc, "word_comment_text", expected_author="王芳"))
        self.assertTrue(
            self.check(
                doc,
                "word_comment_text",
                expected_text="配色",
                expected_author="王芳",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_comment_text",
                expected_text="配色",
                expected_author="李明",
            )
        )

    def test_a_comment_rule_stating_neither_asserts_nothing(self) -> None:
        self.assertFalse(self.check(self.document(paragraph("正文")), "word_comment_text"))

class RevisionAuthorAndNumberingDepthTests(DocumentMiscRuleCase):
    def revised(self) -> OpenXmlPackage:
        return self.document(
            '<w:p><w:ins w:id="1" w:author="李明" w:date="2026-09-01T09:00:00Z">'
            "<w:r><w:t>新增</w:t></w:r></w:ins>"
            '<w:del w:id="2" w:author="王芳"><w:r><w:delText>删除</w:delText></w:r></w:del>'
            "</w:p>"
        )

    def test_the_author_is_read_off_the_change_itself(self) -> None:
        doc = self.revised()
        self.assertTrue(
            self.check(doc, "word_revision_author", expected_author="李明")
        )
        self.assertFalse(
            self.check(doc, "word_revision_author", expected_author="张三")
        )

    def test_the_kind_narrows_which_changes_are_read(self) -> None:
        doc = self.revised()
        self.assertTrue(
            self.check(
                doc,
                "word_revision_author",
                revision_kind="deletion",
                expected_author="王芳",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_revision_author",
                revision_kind="insertion",
                expected_author="王芳",
            )
        )

    def numbered(self, levels: list[str], used: list[int], hint: str = "") -> OpenXmlPackage:
        """One list whose levels write ``levels``, numbering a paragraph at each of ``used``."""
        stated = f'<w:multiLevelType w:val="{hint}"/>' if hint else ""
        definitions = "".join(
            f'<w:lvl w:ilvl="{depth}"><w:numFmt w:val="decimal"/><w:lvlText w:val="{text}"/></w:lvl>'
            for depth, text in enumerate(levels)
        )
        body = "".join(
            paragraph(
                f"条目{depth}",
                properties=f'<w:numPr><w:ilvl w:val="{depth}"/><w:numId w:val="1"/></w:numPr>',
            )
            for depth in used
        )
        return self.document(
            body,
            parts={
                "word/numbering.xml": f"<w:numbering {NAMESPACES}>"
                f'<w:abstractNum w:abstractNumId="0">{stated}{definitions}</w:abstractNum>'
                '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
                "</w:numbering>"
            },
        )

    def test_the_numbering_depth_is_read_off_its_use(self) -> None:
        # LibreOffice writes no w:multiLevelType; the outline numbering and
        # its use below the first level are what make the list multi-level.
        outline = self.numbered(["%1.", "%1.%2", "%1.%2.%3"], [0, 1, 2])
        self.assertTrue(self.check(outline, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertFalse(self.check(outline, "word_numbering_multi_level_type", expected_type="singleLevel"))
        # Levels numbered on their own (hybridMultilevel) are multi-level just the same.
        own_levels = self.numbered(["%1.", "%2)"], [0, 1])
        self.assertTrue(self.check(own_levels, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertFalse(self.check(own_levels, "word_numbering_multi_level_type", expected_type="singleLevel"))
        hybrid = self.numbered(["%1.", "%2)"], [0, 1], hint="hybridMultilevel")
        self.assertTrue(self.check(hybrid, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertFalse(self.check(hybrid, "word_numbering_multi_level_type", expected_type="hybridMultilevel"))
        stated = self.numbered(["%1.", "%1.%2"], [0, 1], hint="multilevel")
        self.assertTrue(self.check(stated, "word_numbering_multi_level_type", expected_type="multilevel"))

    def test_a_single_level_hint_does_not_limit_the_levels_used(self) -> None:
        # multiLevelType is a user-interface hint: a list marked singleLevel
        # still numbers a paragraph at a deeper level by that level.
        for levels, kind in ((["%1.", "(%2)"], "hybridMultilevel"), (["%1.", "%1.%2"], "multilevel")):
            with self.subTest(levels=levels):
                deep = self.numbered(levels, [0, 1, 1, 0], hint="singleLevel")
                self.assertEqual(document_misc.numbering_use_types(deep), {kind})
                self.assertTrue(self.check(deep, "word_numbering_multi_level_type", expected_type="multilevel"))
                self.assertFalse(self.check(deep, "word_numbering_multi_level_type", expected_type="singleLevel"))

    def test_a_multi_level_hint_on_a_list_used_at_one_level_shows_one_level(self) -> None:
        flat = self.numbered(["%1.", "%1.%2"], [0, 0], hint="multilevel")
        self.assertFalse(self.check(flat, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertTrue(self.check(flat, "word_numbering_multi_level_type", expected_type="singleLevel"))
        unused = self.document(
            paragraph("列表"),
            parts={
                "word/numbering.xml": f"<w:numbering {NAMESPACES}>"
                '<w:abstractNum w:abstractNumId="0">'
                '<w:multiLevelType w:val="hybridMultilevel"/></w:abstractNum>'
                '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
                "</w:numbering>"
            },
        )
        self.assertFalse(self.check(unused, "word_numbering_multi_level_type", expected_type="multilevel"))

    def test_the_text_selects_which_list_answers(self) -> None:
        numbering = (
            f"<w:numbering {NAMESPACES}>"
            '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
            '<w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:lvlText w:val="%2)"/></w:lvl>'
            "</w:abstractNum>"
            '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>'
            '<w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:lvlText w:val="%2)"/></w:lvl>'
            "</w:abstractNum>"
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
            '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
        )

        def item(text: str, depth: int, num_id: int) -> str:
            return paragraph(
                text, properties=f'<w:numPr><w:ilvl w:val="{depth}"/><w:numId w:val="{num_id}"/></w:numPr>'
            )

        doc = self.document(
            paragraph("Setup steps") + item("Unpack the kit", 0, 1) + item("Check the cables", 1, 1)
            + item("Sign the sheet", 0, 2) + item("Return the badge", 0, 2),
            parts={"word/numbering.xml": numbering},
        )
        # Without a selector any list answers: one is used deeper, one is not.
        self.assertTrue(self.check(doc, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertTrue(self.check(doc, "word_numbering_multi_level_type", expected_type="singleLevel"))
        # A hybridMultilevel list answers by how deep the body uses it.
        self.assertTrue(self.check(doc, "word_numbering_multi_level_type", expected_type="multilevel", text="Unpack"))
        self.assertFalse(self.check(doc, "word_numbering_multi_level_type", expected_type="singleLevel", text="Unpack"))
        self.assertTrue(self.check(doc, "word_numbering_multi_level_type", expected_type="singleLevel", text="Sign the"))
        self.assertFalse(self.check(doc, "word_numbering_multi_level_type", expected_type="multilevel", text="Sign the"))
        # Text no numbered paragraph holds selects no list.
        for expected in ("singleLevel", "multilevel"):
            self.assertFalse(self.check(doc, "word_numbering_multi_level_type", expected_type=expected, text="Setup steps"))
            self.assertFalse(self.check(doc, "word_numbering_multi_level_type", expected_type=expected, text=""))

    def test_a_document_with_no_numbering_declares_none(self) -> None:
        self.assertFalse(
            self.check(
                self.document(paragraph("正文")),
                "word_numbering_multi_level_type",
                expected_type="singleLevel",
            )
        )


class ReliefPlaceholderAndHeaderSettingTests(DocumentMiscRuleCase):
    def settings(self, body: str) -> dict[str, str]:
        return {"word/settings.xml": f"<w:settings {NAMESPACES}>{body}</w:settings>"}


    def test_the_even_and_odd_header_box_is_a_document_setting(self) -> None:
        on = self.document("", parts=self.settings("<w:evenAndOddHeaders/>"))
        off = self.document("", parts=self.settings(""))
        self.assertTrue(self.check(on, "word_even_and_odd_headers"))
        self.assertTrue(
            self.check(off, "word_even_and_odd_headers", expected_present=False)
        )

if __name__ == "__main__":
    unittest.main()


class ReferenceFieldCase(DocumentMiscRuleCase):
    """A document whose body is whatever field instructions a case needs."""

    def book(self, *instructions: str) -> OpenXmlPackage:
        return self.document(
            "".join(paragraph(runs=field(instruction)) for instruction in instructions)
        )


class TocLevelsTests(ReferenceFieldCase):
    def test_the_range_is_read_off_the_o_switch(self) -> None:
        doc = self.book('TOC \\o "1-3" \\h')
        self.assertTrue(self.check(doc, "word_toc_levels", expected_levels="1-3"))
        self.assertFalse(self.check(doc, "word_toc_levels", expected_levels="1-2"))

    def test_a_longer_range_is_not_a_prefix_match(self) -> None:
        self.assertFalse(
            self.check(
                self.book('TOC \\o "1-9" \\h'),
                "word_toc_levels",
                expected_levels="1-1",
            )
        )

    def test_a_contents_stating_no_range_answers_nothing(self) -> None:
        self.assertFalse(
            self.check(self.book("TOC \\h"), "word_toc_levels", expected_levels="1-3")
        )

    def test_a_range_the_rule_cannot_read_fails(self) -> None:
        for stated in ("__not_a_range__", "3-1", "0-3", ""):
            with self.subTest(stated=stated):
                self.assertFalse(
                    self.check(
                        self.book('TOC \\o "1-3"'),
                        "word_toc_levels",
                        expected_levels=stated,
                    )
                )


class TocFromStyleTests(ReferenceFieldCase):
    def test_the_style_and_its_level_are_read_as_a_pair(self) -> None:
        doc = self.book('TOC \\t "附录标题,1,图表标题,2" \\h')
        self.assertTrue(
            self.check(doc, "word_toc_from_style", expected_style="附录标题", expected_level=1)
        )
        self.assertTrue(
            self.check(doc, "word_toc_from_style", expected_style="图表标题", expected_level=2)
        )
        self.assertFalse(
            self.check(doc, "word_toc_from_style", expected_style="附录标题", expected_level=2)
        )

    def test_a_list_separated_by_semicolons_is_read_alike(self) -> None:
        doc = self.book('TOC \\t "附录标题;1;图表标题;2" \\h')
        self.assertTrue(self.check(doc, "word_toc_from_style", expected_style="图表标题", expected_level=2))
        self.assertFalse(self.check(doc, "word_toc_from_style", expected_style="附录标题", expected_level=2))

    def test_omitting_the_level_asks_only_that_the_style_is_collected(self) -> None:
        self.assertTrue(
            self.check(
                self.book('TOC \\t "附录标题,3"'),
                "word_toc_from_style",
                expected_style="附录标题",
            )
        )

    def test_a_style_the_contents_never_names_is_not_collected(self) -> None:
        self.assertFalse(
            self.check(
                self.book('TOC \\t "附录标题,1"'),
                "word_toc_from_style",
                expected_style="图表标题",
            )
        )

    def test_a_contents_built_from_the_headings_names_no_style(self) -> None:
        self.assertFalse(
            self.check(
                self.book('TOC \\o "1-3"'),
                "word_toc_from_style",
                expected_style="标题 1",
            )
        )


class SequenceFieldTests(ReferenceFieldCase):
    def test_the_sequence_is_named_by_the_first_argument(self) -> None:
        doc = self.book("SEQ 图 \\* ARABIC")
        self.assertTrue(
            self.check(doc, "word_sequence_field", expected_identifier="图")
        )
        self.assertFalse(
            self.check(doc, "word_sequence_field", expected_identifier="表")
        )

    def test_the_format_is_the_star_switch(self) -> None:
        doc = self.book("SEQ 表 \\* CHINESENUM2")
        self.assertTrue(
            self.check(
                doc, "word_sequence_field", expected_identifier="表",
                expected_format="CHINESENUM2",
            )
        )
        self.assertFalse(
            self.check(
                doc, "word_sequence_field", expected_identifier="表",
                expected_format="ARABIC",
            )
        )

    def test_a_rule_stating_neither_asserts_nothing(self) -> None:
        self.assertFalse(self.check(self.book("SEQ 图 \\* ARABIC"), "word_sequence_field"))

    def test_roman_and_alphabetic_are_compared_with_the_case_of_the_numbers(self) -> None:
        lower = self.book("SEQ 表 \\* roman")
        self.assertTrue(self.check(lower, "word_sequence_field", expected_identifier="表", expected_format="roman"))
        self.assertFalse(self.check(lower, "word_sequence_field", expected_identifier="表", expected_format="ROMAN"))
        upper = self.book("SEQ 附录 \\* ALPHABETIC")
        self.assertTrue(self.check(upper, "word_sequence_field", expected_identifier="附录", expected_format="ALPHABETIC"))
        self.assertFalse(self.check(upper, "word_sequence_field", expected_identifier="附录", expected_format="alphabetic"))
        self.assertTrue(self.check(self.book("SEQ 图 \\* Arabic"), "word_sequence_field", expected_format="ARABIC"))


class StyleReferenceFieldTests(ReferenceFieldCase):
    def test_the_style_is_the_first_argument(self) -> None:
        doc = self.book("STYLEREF 标题 1 \\* MERGEFORMAT")
        self.assertTrue(
            self.check(doc, "word_style_reference_field", expected_style="标题")
        )
        self.assertFalse(
            self.check(doc, "word_style_reference_field", expected_style="标题 2")
        )

    def test_an_outline_level_names_the_style_as_a_number(self) -> None:
        self.assertTrue(
            self.check(
                self.book("STYLEREF 1 \\s"),
                "word_style_reference_field",
                expected_style="1",
            )
        )

    def test_a_header_part_is_searched_as_well(self) -> None:
        header = paragraph(runs=field("STYLEREF 1 \\\\s"))
        doc = self.document(
            paragraph("正文"),
            relationships=(
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                'officeDocument/2006/relationships/header" Target="header1.xml"/>'
            ),
            parts={"word/header1.xml": f"<w:hdr {NAMESPACES}>{header}</w:hdr>"},
        )
        self.assertTrue(
            self.check(doc, "word_style_reference_field", expected_style="1")
        )


class FieldEffectTests(ReferenceFieldCase):
    """Field rules read what the field shows, in every story that shows it."""

    def test_a_contents_entry_has_to_be_in_the_generated_result(self) -> None:
        heading = paragraph("Findings and Linguistic Validation", properties='<w:pStyle w:val="Heading1"/>')
        empty = self.document(paragraph(runs=field('TOC \\o "1-3" \\h \\z \\u')) + heading)
        # A contents never updated shows no entries, so the page shows no table of contents.
        self.assertFalse(self.check(empty, "word_table_of_contents"))
        self.assertFalse(
            self.check(empty, "word_table_of_contents", expected_text="Findings and Linguistic Validation")
        )
        entry = (
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText>TOC \\o "1-3" \\h</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            "<w:r><w:t>Findings and Linguistic Validation</w:t></w:r><w:r><w:tab/></w:r>"
            + field("PAGEREF _Toc1 \\h", "3")
        )
        populated = self.document(
            paragraph(runs=entry)
            + paragraph(runs='<w:r><w:fldChar w:fldCharType="end"/></w:r>')
            + heading
        )
        self.assertTrue(
            self.check(populated, "word_table_of_contents", expected_text="Findings and Linguistic Validation")
        )
        self.assertTrue(self.check(populated, "word_table_of_contents"))


    def test_a_bare_outline_level_is_the_heading_of_that_level(self) -> None:
        self.assertTrue(
            self.check(self.book("STYLEREF 1 \\* MERGEFORMAT"), "word_style_reference_field", expected_style="Heading 1")
        )
        self.assertTrue(
            self.check(self.book('STYLEREF "Heading 1"'), "word_style_reference_field", expected_style="1")
        )
        self.assertFalse(
            self.check(self.book("STYLEREF 2"), "word_style_reference_field", expected_style="Heading 1")
        )


class DocumentStoryTests(DocumentMiscRuleCase):
    """Text rules read the paragraph a reader means, in every story."""

    def test_a_heading_order_is_not_answered_by_an_earlier_mention(self) -> None:
        heading = lambda text: paragraph(text, properties='<w:pStyle w:val="Heading1"/>')
        doc = self.document(
            paragraph("This report contains an Action plan and Event notes.")
            + heading("Event notes")
            + paragraph("Notes body.")
            + heading("Action plan")
        )
        params = {"first_text": "Action plan", "second_text": "Event notes"}
        self.assertFalse(self.check(doc, "word_document_text_order", relation="before", **params))
        self.assertTrue(self.check(doc, "word_document_text_order", relation="after", **params))

    def test_old_text_left_in_a_header_fails_the_replacement(self) -> None:
        header = f'<w:hdr {NAMESPACES}>{paragraph("Case file AC-17")}</w:hdr>'
        doc = self.document(
            paragraph("Site code: BW-17"),
            relationships=related("rIdHeader", "header", "header1.xml"),
            parts={"word/header1.xml": header},
        )
        self.assertFalse(
            self.check(doc, "word_text_replacement", old_text="AC-17", new_text="BW-17", expected_count=1)
        )
        replaced = self.document(
            paragraph("Site code: BW-17"),
            relationships=related("rIdHeader", "header", "header1.xml"),
            parts={"word/header1.xml": f'<w:hdr {NAMESPACES}>{paragraph("Case file BW-17")}</w:hdr>'},
        )
        self.assertTrue(
            self.check(replaced, "word_text_replacement", old_text="AC-17", new_text="BW-17", expected_count=1)
        )

    def test_a_comment_has_to_be_anchored_to_show(self) -> None:
        comments = (
            f'<w:comments {NAMESPACES}><w:comment w:id="0" w:author="A">'
            "<w:p><w:r><w:t>Confirm allocator telemetry before rollout.</w:t></w:r></w:p>"
            "</w:comment></w:comments>"
        )
        empty = self.document(
            paragraph("Decision gate"),
            relationships=related("rIdComments", "comments", "comments.xml"),
            parts={"word/comments.xml": f"<w:comments {NAMESPACES}/>"},
        )
        self.assertFalse(self.check(empty, "word_comments_present"))
        self.assertTrue(self.check(empty, "word_comments_present", expected_present=False))
        unanchored = self.document(
            paragraph("Decision gate"),
            relationships=related("rIdComments", "comments", "comments.xml"),
            parts={"word/comments.xml": comments},
        )
        self.assertFalse(
            self.check(unanchored, "word_comment_text", expected_text="Confirm allocator telemetry")
        )
        unrelated = self.document(
            paragraph("Decision gate", runs=comment_reference("0")),
            parts={"word/comments.xml": comments},
        )
        self.assertFalse(self.check(unrelated, "word_comments_present"))
        anchored = self.document(
            paragraph("Decision gate", runs=comment_reference("0")),
            relationships=related("rIdComments", "comments", "comments.xml"),
            parts={"word/comments.xml": comments},
        )
        self.assertTrue(self.check(anchored, "word_comments_present"))
        self.assertTrue(
            self.check(anchored, "word_comment_text", expected_text="Confirm allocator telemetry")
        )


class DefinitionReachTests(DocumentMiscRuleCase):
    """A definition counts only when the document uses it."""

    def test_an_unbound_numbering_definition_answers_nothing(self) -> None:
        numbering = (
            f"<w:numbering {NAMESPACES}>"
            '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>'
            '<w:lvl w:ilvl="0"><w:lvlText w:val="%1."/><w:suff w:val="tab"/></w:lvl></w:abstractNum>'
            '<w:abstractNum w:abstractNumId="5"><w:multiLevelType w:val="multilevel"/>'
            '<w:lvl w:ilvl="0"><w:lvlText w:val="%1)"/></w:lvl>'
            '<w:lvl w:ilvl="1"><w:lvlText w:val="%1.%2."/><w:suff w:val="space"/></w:lvl></w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
        )
        doc = self.document(
            paragraph("Care step", properties='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
            parts={"word/numbering.xml": numbering},
        )
        self.assertFalse(self.check(doc, "word_numbering_level_suffix", level_text="%1.", expected_suffix="space"))
        self.assertTrue(self.check(doc, "word_numbering_level_suffix", level_text="%1.", expected_suffix="tab"))
        self.assertFalse(self.check(doc, "word_numbering_multi_level_type", expected_type="multilevel"))
        self.assertTrue(self.check(doc, "word_numbering_multi_level_type", expected_type="singleLevel"))

    def test_a_suffix_is_read_only_on_a_level_the_body_numbers_with(self) -> None:
        # python-docx's template binds several "%1." lists no paragraph uses:
        # editing one of those, or one keeping the default tab, shows nothing.
        def numbered(used_num_id: str, shown_suffix: str) -> OpenXmlPackage:
            numbering = (
                f"<w:numbering {NAMESPACES}>"
                '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
                f'<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:suff w:val="{shown_suffix}"/>'
                '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
                '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
                '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
            )
            return self.document(
                paragraph("First step", properties=f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{used_num_id}"/></w:numPr>'),
                parts={"word/numbering.xml": numbering},
            )

        unused_edited = numbered("1", "space")
        self.assertFalse(self.check(unused_edited, "word_numbering_level_suffix", level_text="%1.", expected_suffix="space"))
        self.assertTrue(self.check(unused_edited, "word_numbering_level_suffix", level_text="%1.", expected_suffix="tab"))
        shown_edited = numbered("2", "space")
        self.assertTrue(self.check(shown_edited, "word_numbering_level_suffix", level_text="%1.", expected_suffix="space"))
        # The unused list's default tab no longer answers "tab".
        self.assertFalse(self.check(shown_edited, "word_numbering_level_suffix", level_text="%1.", expected_suffix="tab"))
        unnumbered = self.document(paragraph("Plain"), parts={"word/numbering.xml": (
            f"<w:numbering {NAMESPACES}>"
            '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
        )})
        self.assertFalse(self.check(unnumbered, "word_numbering_level_suffix", level_text="%1.", expected_suffix="tab"))


class CharacterLayoutEffectTests(DocumentMiscRuleCase):

    def test_a_border_that_draws_nothing_has_no_colour(self) -> None:
        for border in (
            '<w:bdr w:val="none" w:sz="0" w:space="0" w:color="2F75B5"/>',
            '<w:bdr w:val="nil" w:color="2F75B5"/>',
            '<w:bdr w:color="2F75B5"/>',
            '<w:bdr w:val="single" w:sz="0" w:color="2F75B5"/>',
        ):
            with self.subTest(border=border):
                doc = self.document(paragraph(runs=f"<w:r><w:rPr>{border}</w:rPr><w:t>AUTHENTICITY CHECK</w:t></w:r>"))
                self.assertFalse(
                    self.check(doc, "word_text_border_color", text="AUTHENTICITY CHECK", expected_color="#2F75B5")
                )

    def test_a_themed_colour_holds_only_where_word_and_libreoffice_paint_it_alike(self) -> None:
        # Word paints the theme colour stated beside w:color, LibreOffice the
        # w:color: a border or underline whose w:color is not the theme
        # colour's cache shows no one colour.
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office">'
            '<a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>'
        )

        def themed(cache: str) -> OpenXmlPackage:
            border = f'<w:bdr w:val="single" w:sz="4" w:space="0" w:color="{cache}" w:themeColor="accent1"/>'
            underline = f'<w:u w:val="single" w:color="{cache}" w:themeColor="accent1"/>'
            return self.document(
                paragraph(runs=f"<w:r><w:rPr>{border}</w:rPr><w:t>Boxed</w:t></w:r>")
                + paragraph(runs=f"<w:r><w:rPr>{underline}</w:rPr><w:t>Lined</w:t></w:r>"),
                relationships=related("rIdTheme", "theme", "theme/theme1.xml"),
                parts={"word/theme/theme1.xml": theme},
            )

        for rule, text in (("word_text_border_color", "Boxed"), ("word_text_underline", "Lined")):
            with self.subTest(rule=rule):
                for expected in ("4472C4", "FF0000", "accent1"):
                    self.assertFalse(self.check(themed("FF0000"), rule, text=text, expected_color=expected))
                for expected in ("4472C4", "accent1"):
                    self.assertTrue(self.check(themed("4472C4"), rule, text=text, expected_color=expected))

    def test_an_automatic_underline_is_drawn_in_the_text_colour_both_paint(self) -> None:
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office">'
            '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2></a:clrScheme></a:themeElements></a:theme>'
        )

        def lined(color: str) -> OpenXmlPackage:
            return self.document(
                paragraph(runs=f'<w:r><w:rPr>{color}<w:u w:val="single"/></w:rPr><w:t>Lined</w:t></w:r>'),
                relationships=related("rIdTheme", "theme", "theme/theme1.xml"),
                parts={"word/theme/theme1.xml": theme},
            )

        stale = lined('<w:color w:val="FF0000" w:themeColor="accent2"/>')
        for expected in ("FF0000", "ED7D31"):
            self.assertFalse(self.check(stale, "word_text_underline", text="Lined", expected_color=expected))
        cached = lined('<w:color w:val="ED7D31" w:themeColor="accent2"/>')
        self.assertTrue(self.check(cached, "word_text_underline", text="Lined", expected_color="ED7D31"))

    def test_tab_stops_merge_across_the_style_and_the_paragraph(self) -> None:
        styles = (
            f'<w:styles {NAMESPACES}><w:style w:type="paragraph" w:styleId="Routing"><w:name w:val="Routing"/>'
            '<w:pPr><w:tabs><w:tab w:val="right" w:pos="7920"/><w:tab w:val="left" w:pos="2880"/></w:tabs></w:pPr>'
            "</w:style></w:styles>"
        )
        doc = self.document(
            paragraph(
                "Review routing:",
                properties=(
                    '<w:pStyle w:val="Routing"/><w:tabs><w:tab w:val="left" w:pos="1440"/>'
                    '<w:tab w:val="clear" w:pos="2880"/></w:tabs>'
                ),
            ),
            parts={"word/styles.xml": styles},
        )
        params = {"text": "Review routing:"}
        self.assertTrue(self.check(doc, "word_text_tab", **params, alignment="right", position_points=396))
        self.assertTrue(self.check(doc, "word_text_tab", **params, alignment="left", position_points=72))
        self.assertFalse(self.check(doc, "word_text_tab", **params, position_points=144))


class ResavedEncodingTests(DocumentMiscRuleCase):
    """Each rule accepts the equivalent form LibreOffice saves, and rejects markup that shows nothing."""

    def custom(self, value: str) -> OpenXmlPackage:
        return self.document(
            paragraph("body"),
            parts={
                "docProps/custom.xml": (
                    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
                    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                    f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="Revision">{value}</property>'
                    "</Properties>"
                )
            },
        )

    def bookmarked(self, name: str) -> OpenXmlPackage:
        return self.document(
            f'<w:p><w:bookmarkStart w:id="0" w:name="{name}"/><w:r><w:t>Notes</w:t></w:r>'
            '<w:bookmarkEnd w:id="0"/></w:p>'
        )

    def test_a_bookmark_needs_a_name_libreoffice_and_word_keep(self) -> None:
        self.assertFalse(self.check(self.bookmarked("Goldendale Notes"), "word_bookmark_present", bookmark_name="Goldendale Notes"))
        self.assertTrue(self.check(self.bookmarked("Goldendale_Notes"), "word_bookmark_present", bookmark_name="Goldendale Notes"))
        self.assertTrue(self.check(self.bookmarked("GoldendaleNotes"), "word_bookmark_present", bookmark_name="GoldendaleNotes"))
        self.assertTrue(self.check(self.bookmarked("_Toc123456"), "word_bookmark_present", bookmark_name="_Toc123456"))
        self.assertTrue(self.check(self.bookmarked("结论2"), "word_bookmark_present", bookmark_name="结论2"))
        self.assertTrue(self.check(self.bookmarked("2Notes"), "word_bookmark_present", bookmark_name="2Notes"))
        self.assertTrue(
            self.check(self.bookmarked("counterpoint-thesis"), "word_bookmark_present", bookmark_name="counterpoint-thesis")
        )
        self.assertTrue(self.check(self.bookmarked("sec_2.1"), "word_bookmark_present", bookmark_name="sec_2.1"))
        self.assertFalse(self.check(self.bookmarked("N" * 41), "word_bookmark_present", bookmark_name="N" * 41))

    def test_field_characters_outside_a_run_make_no_field(self) -> None:
        loose = self.document(
            '<w:p><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText>'
            '<w:fldChar w:fldCharType="separate"/><w:r><w:t>1  Frame</w:t></w:r><w:fldChar w:fldCharType="end"/></w:p>'
        )
        self.assertFalse(self.check(loose, "word_toc_levels", expected_levels="1-3"))
        wrapped = self.document(paragraph(runs=field(' TOC \\o "1-3" \\h ', "1  Frame")))
        self.assertTrue(self.check(wrapped, "word_toc_levels", expected_levels="1-3"))


    def test_a_document_break_is_judged_new_versus_the_seed(self) -> None:
        seed = self.document(paragraph("first") + paragraph("second"))
        added = self.document(
            paragraph("first", runs='<w:r><w:br w:type="page"/></w:r>') + paragraph("second")
        )
        # The submission has a page break the seed did not: it is new.
        self.assertTrue(self.check_with_seed(added, "word_document_break", seed, break_kind="page"))
        # A page break the seed already carried, or one a resave merely rewrote, is not new.
        pre_existing = self.document(
            paragraph("first", runs='<w:r><w:br w:type="page"/></w:r>') + paragraph("second")
        )
        self.assertFalse(self.check_with_seed(added, "word_document_break", pre_existing, break_kind="page"))
        # Without the seed, presence alone still passes (the no-original fallback).
        self.assertTrue(self.check(added, "word_document_break", break_kind="page"))

    def test_a_page_break_before_counts_as_a_page_break(self) -> None:
        seed = self.document(paragraph("first") + paragraph("second"))
        added = self.document(paragraph("first") + paragraph("second", properties="<w:pageBreakBefore/>"))
        self.assertTrue(self.check_with_seed(added, "word_document_break", seed, break_kind="page"))
        self.assertTrue(self.check(added, "word_document_break", break_kind="page"))

    def test_a_break_beside_a_page_break_before_adds_no_page(self) -> None:
        # The seed starts "second" on a new page with pageBreakBefore (two
        # pages). Adding a page break at the end of "first", right beside that
        # pageBreakBefore, starts no further page: LibreOffice renders two
        # pages either way and merges the two breaks into one w:br on save.
        # Counting the extra break as a new one would reward adding nothing.
        seed = self.document(
            paragraph("first") + paragraph("second", properties="<w:pageBreakBefore/>")
        )
        beside = self.document(
            paragraph("first", runs='<w:r><w:br w:type="page"/></w:r>')
            + paragraph("second", properties="<w:pageBreakBefore/>")
        )
        self.assertFalse(self.check_with_seed(beside, "word_document_break", seed, break_kind="page"))
        # Two page breaks at the end of the same paragraph are one boundary too.
        doubled = self.document(
            paragraph(
                "first",
                runs='<w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r>',
            )
            + paragraph("second", properties="<w:pageBreakBefore/>")
        )
        self.assertFalse(self.check_with_seed(doubled, "word_document_break", seed, break_kind="page"))
        # A genuinely new page break, where the seed had none, still counts.
        plain = self.document(paragraph("first") + paragraph("second"))
        real = self.document(
            paragraph("first", runs='<w:r><w:br w:type="page"/></w:r>') + paragraph("second")
        )
        self.assertTrue(self.check_with_seed(real, "word_document_break", plain, break_kind="page"))

    def test_a_page_break_before_a_table_saved_both_ways_is_one_break(self) -> None:
        # LibreOffice saves a page break before a table as a trailing w:br in
        # the paragraph before the table and pageBreakBefore on the table's
        # first cell paragraph: one page boundary, so the resave adds none.
        def table(first_properties: str = "") -> str:
            return (
                f"<w:tbl><w:tr><w:tc>{paragraph('Quarter', properties=first_properties)}</w:tc>"
                f"<w:tc>{paragraph()}</w:tc></w:tr><w:tr><w:tc>{paragraph('Q1')}</w:tc>"
                f"<w:tc>{paragraph()}</w:tc></w:tr></w:tbl>"
            )

        page_break = '<w:r><w:br w:type="page"/></w:r>'
        trailing = self.document(paragraph("Intro", runs=page_break) + table() + paragraph("After"))
        before = self.document(paragraph("Intro") + table("<w:pageBreakBefore/>") + paragraph("After"))
        resaved = self.document(
            paragraph("Intro", runs=page_break) + table("<w:pageBreakBefore/>") + paragraph("After")
        )
        for label, seed in (("trailing break", trailing), ("page break before", before)):
            with self.subTest(label):
                self.assertFalse(self.check_with_seed(resaved, "word_document_break", seed, break_kind="page"))
                self.assertFalse(self.check_with_seed(resaved, "word_document_break", seed, break_kind="any"))
        # A break added where the seed had none still counts in either form.
        plain = self.document(paragraph("Intro") + table() + paragraph("After"))
        self.assertTrue(self.check_with_seed(resaved, "word_document_break", plain, break_kind="page"))
        # The block before the table has to end with the break.
        after_text = self.document(
            paragraph("Intro", runs=page_break + "<w:r><w:t>more</w:t></w:r>")
            + table("<w:pageBreakBefore/>")
            + paragraph("After")
        )
        self.assertTrue(self.check_with_seed(after_text, "word_document_break", trailing, break_kind="page"))

    def test_a_carriage_return_is_a_text_wrapping_break(self) -> None:
        # Word shows w:cr as a line break and LibreOffice resaves it as w:br,
        # so the resave adds no break the seed did not show.
        seed = self.document(paragraph(runs="<w:r><w:t>one</w:t><w:cr/><w:t>two</w:t></w:r>"))
        resaved = self.document(paragraph(runs="<w:r><w:t>one</w:t><w:br/><w:t>two</w:t></w:r>"))
        self.assertTrue(self.check(seed, "word_document_break", break_kind="textWrapping"))
        self.assertFalse(self.check(seed, "word_document_break", break_kind="textWrapping", expected_present=False))
        self.assertFalse(self.check(seed, "word_document_break", break_kind="page"))
        self.assertFalse(self.check_with_seed(resaved, "word_document_break", seed, break_kind="textWrapping"))
        self.assertFalse(self.check_with_seed(resaved, "word_document_break", seed, break_kind="any"))

    def test_a_page_break_before_set_on_the_style_breaks_each_paragraph_of_it(self) -> None:
        def styles(on: bool) -> str:
            setting = "<w:pPr><w:pageBreakBefore/></w:pPr>" if on else ""
            return (
                f'<w:styles {NAMESPACES}><w:style w:type="paragraph" w:styleId="Heading1">'
                f'<w:name w:val="heading 1"/>{setting}</w:style></w:styles>'
            )

        body = (
            paragraph("Chapter 1", properties='<w:pStyle w:val="Heading1"/>')
            + paragraph("text")
            + paragraph("Chapter 2", properties='<w:pStyle w:val="Heading1"/>')
        )
        seed = self.document(body, parts={"word/styles.xml": styles(False)})
        styled = self.document(body, parts={"word/styles.xml": styles(True)})
        self.assertTrue(self.check_with_seed(styled, "word_document_break", seed, break_kind="page"))
        self.assertFalse(self.check(styled, "word_document_break", break_kind="page", expected_present=False))
        # A paragraph turning the style's setting off does not break.
        off = self.document(
            paragraph("Chapter 1", properties='<w:pStyle w:val="Heading1"/><w:pageBreakBefore w:val="0"/>'),
            parts={"word/styles.xml": styles(True)},
        )
        self.assertTrue(self.check(off, "word_document_break", break_kind="page", expected_present=False))

    def test_only_a_break_both_applications_show_counts(self) -> None:
        def table(first: str, later: str = "r1c0") -> str:
            def cell(content: str) -> str:
                return f"<w:tc>{content if content.startswith('<') else paragraph(content)}</w:tc>"

            return (
                f"<w:tbl><w:tr>{cell(first)}{cell('r0c1')}</w:tr>"
                f"<w:tr>{cell(later)}{cell('r1c1')}</w:tr></w:tbl>"
            )

        def boxed(inner: str) -> str:
            return (
                f'<w:r><w:drawing><wp:anchor xmlns:wp="{WP}"><a:graphic xmlns:a="{A}"><a:graphicData>'
                f'<wps:wsp xmlns:wps="{WPS}"><wps:txbx><w:txbxContent>{inner}</w:txbxContent></wps:txbx>'
                "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"
            )

        break_before = "<w:pageBreakBefore/>"
        page_break = '<w:r><w:br w:type="page"/></w:r>'
        lead = paragraph("before")
        cases = {
            # Both start the table on a new page.
            "table opening paragraph": (lead + table(paragraph("r0c0", properties=break_before)), True),
            # Word moves the row to a new page; LibreOffice ignores the setting.
            "later row": (lead + table("r0c0", paragraph("r1c0", properties=break_before)), None),
            "nested table": (lead + table(table(paragraph("in", properties=break_before))), None),
            # Neither breaks a page inside a table cell or for a text box paragraph.
            "page break in a cell": (lead + table("r0c0", paragraph("r1c0", runs=page_break)), False),
            "text box paragraph": (
                paragraph("anchor", runs=boxed(paragraph("box") + paragraph("box", properties=break_before))),
                False,
            ),
            # Word drops a page break in a text box; LibreOffice carries it to the body.
            "page break in a text box": (paragraph("anchor", runs=boxed(paragraph("box", runs=page_break))), None),
            # The document's first paragraph already starts a page.
            "first paragraph": (paragraph("first", properties=break_before) + paragraph("second"), False),
        }
        for label, (body, shown) in cases.items():
            with self.subTest(label):
                doc = self.document(body)
                present = self.check(doc, "word_document_break", break_kind="page")
                absent = self.check(doc, "word_document_break", break_kind="page", expected_present=False)
                if shown is None:
                    self.assertFalse(present)
                    self.assertFalse(absent)
                else:
                    self.assertEqual(present, shown)
                    self.assertEqual(absent, not shown)


HYPERLINK_REL = related("rIdLink", "hyperlink", "https://example.test/report").replace(
    "/>", ' TargetMode="External"/>'
)


def text_box_choice(chosen: str, fallback: str) -> str:
    """A text box offered as a DrawingML choice and a VML fallback, each holding its own run content."""
    def box(runs: str) -> str:
        return f"<w:txbxContent><w:p>{runs}</w:p></w:txbxContent>"

    def text(value: str) -> str:
        return value if value.startswith("<") else f'<w:r><w:t xml:space="preserve">{value}</w:t></w:r>'

    return (
        f'<w:r><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps"><w:drawing><wp:anchor xmlns:wp="{WP}">'
        f'<a:graphic xmlns:a="{A}"><a:graphicData><wps:wsp xmlns:wps="{WPS}"><wps:txbx>{box(text(chosen))}</wps:txbx>'
        "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"
        f'<mc:Fallback><w:pict><v:shape xmlns:v="{V}"><v:textbox>{box(text(fallback))}</v:textbox></v:shape></w:pict>'
        "</mc:Fallback></mc:AlternateContent></w:r>"
    )


class ExactTextPresenceTests(DocumentMiscRuleCase):
    """word_document_text_presence with exact: whitespace is compared as written."""

    def test_runs_of_spaces_and_full_width_spaces_are_matched_exactly(self) -> None:
        doc = self.document(
            paragraph(runs='<w:r><w:t xml:space="preserve">甲  乙</w:t></w:r>')
            + paragraph("丙　丁")
        )
        present = {"expected_present": True, "exact": True}
        self.assertTrue(self.check(doc, "word_document_text_presence", text="  ", **present))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="　", **present))
        self.assertFalse(self.check(doc, "word_document_text_presence", text="   ", **present))
        self.assertFalse(self.check(doc, "word_document_text_presence", text="  ", exact=True, expected_present=False))
        self.assertTrue(
            self.check(doc, "word_document_text_presence", text="甲 乙 丙", expected_present=False, exact=True)
        )
        self.assertFalse(self.check(doc, "word_document_text_presence", text="甲乙", exact=True))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="甲乙"))

    def test_what_word_does_not_show_is_not_text(self) -> None:
        cleaned = self.document(
            paragraph(runs="<w:r><w:t>甲</w:t></w:r><w:r><w:t> </w:t></w:r><w:r><w:t> 乙</w:t></w:r>")
            + paragraph(runs='<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">  </w:t></w:r>')
            + paragraph(
                runs='<w:del w:id="1" w:author="a"><w:r><w:delText xml:space="preserve">  </w:delText></w:r></w:del>'
            )
        )
        self.assertTrue(
            self.check(cleaned, "word_document_text_presence", text="  ", exact=True, expected_present=False)
        )
        self.assertTrue(self.check(cleaned, "word_document_text_presence", text="甲乙", exact=True))
        split = self.document(
            paragraph(runs='<w:r><w:t xml:space="preserve">甲 </w:t></w:r><w:r><w:t xml:space="preserve"> 乙</w:t></w:r>')
        )
        self.assertTrue(self.check(split, "word_document_text_presence", text="甲  乙", exact=True))
        self.assertFalse(self.check(split, "word_document_text_presence", text="", exact=True))

    def test_tab_stops_are_not_tab_characters_and_moved_away_text_is_gone(self) -> None:
        tab_stop = self.document(
            paragraph("姓名", properties='<w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>')
        )
        self.assertFalse(self.check(tab_stop, "word_document_text_presence", text="\t姓名", exact=True))
        self.assertTrue(
            self.check(tab_stop, "word_document_text_presence", text="\t", exact=True, expected_present=False)
        )
        tabbed = self.document(paragraph(runs="<w:r><w:tab/><w:t>姓名</w:t></w:r>"))
        self.assertTrue(self.check(tabbed, "word_document_text_presence", text="\t姓名", exact=True))
        moved = self.document(
            paragraph(runs='<w:moveFrom w:id="1" w:author="a"><w:r><w:t xml:space="preserve">甲  乙</w:t></w:r></w:moveFrom>')
            + paragraph(runs='<w:moveTo w:id="2" w:author="a"><w:r><w:t>甲乙</w:t></w:r></w:moveTo>')
        )
        self.assertFalse(self.check(moved, "word_document_text_presence", text="  ", exact=True))
        self.assertTrue(self.check(moved, "word_document_text_presence", text="甲乙", exact=True))

    def test_all_caps_shows_upper_case(self) -> None:
        doc = self.document(paragraph(runs="<w:r><w:rPr><w:caps/></w:rPr><w:t>abc</w:t></w:r><w:r><w:t>d</w:t></w:r>"))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="ABCd", exact=True))
        self.assertFalse(self.check(doc, "word_document_text_presence", text="abc", exact=True))
        off = self.document(paragraph(runs='<w:r><w:rPr><w:caps w:val="0"/></w:rPr><w:t>abc</w:t></w:r>'))
        self.assertTrue(self.check(off, "word_document_text_presence", text="abc", exact=True))

    def test_an_unchosen_fallback_is_not_read(self) -> None:
        doc = self.document(paragraph(runs=text_box_choice("x y", "x  y")))
        self.assertTrue(
            self.check(doc, "word_document_text_presence", text="  ", exact=True, expected_present=False)
        )
        self.assertTrue(self.check(doc, "word_document_text_presence", text="x y", exact=True))


class HyperlinkRemovalTests(DocumentMiscRuleCase):
    """word_text_hyperlink with expected_present false: the link is gone and the text stays."""

    def test_removing_the_link_but_keeping_the_text_passes(self) -> None:
        linked = self.document(
            paragraph(runs='<w:hyperlink r:id="rIdLink"><w:r><w:t>Annual report</w:t></w:r></w:hyperlink>'),
            relationships=HYPERLINK_REL,
        )
        self.assertTrue(self.check(linked, "word_text_hyperlink", text="Annual report", expected_uri="https://example.test/report"))
        self.assertFalse(self.check(linked, "word_text_hyperlink", text="Annual report", expected_present=False))
        plain = self.document(paragraph("See the Annual report here"), relationships=HYPERLINK_REL)
        self.assertTrue(self.check(plain, "word_text_hyperlink", text="Annual report", expected_present=False))
        self.assertFalse(self.check(plain, "word_text_hyperlink", text="Annual report"))

    def test_every_kind_of_link_and_a_partial_link_still_count(self) -> None:
        field_link = self.document(paragraph(runs=field('HYPERLINK "https://field.test"', "Annual report")))
        anchor_link = self.document(
            paragraph(runs='<w:hyperlink w:anchor="Summary"><w:r><w:t>Annual report</w:t></w:r></w:hyperlink>')
        )
        partial = self.document(
            paragraph(
                runs='<w:hyperlink r:id="rIdLink"><w:r><w:t>Annual</w:t></w:r></w:hyperlink>'
                '<w:r><w:t xml:space="preserve"> report</w:t></w:r>'
            ),
            relationships=HYPERLINK_REL,
        )
        dead = self.document(
            paragraph(runs='<w:hyperlink r:id="rIdMissing"><w:r><w:t>Annual report</w:t></w:r></w:hyperlink>')
        )
        for doc, expected in ((field_link, False), (anchor_link, False), (partial, False), (dead, True)):
            with self.subTest(doc=doc.filename):
                self.assertEqual(
                    self.check(doc, "word_text_hyperlink", text="Annual report", expected_present=False),
                    expected,
                )

    def contents_and_heading(self, heading_runs: str) -> OpenXmlPackage:
        """A table of contents whose entry links to the heading, then the heading made of ``heading_runs``."""
        entry = (
            '<w:hyperlink w:anchor="_Toc1"><w:r><w:t>Escalation playbook</w:t></w:r><w:r><w:tab/></w:r>'
            "<w:r><w:t>1</w:t></w:r></w:hyperlink>"
        )
        return self.document(
            paragraph(runs=field('TOC \\o "1-3" \\h', "").replace("<w:r><w:t></w:t></w:r>", entry))
            + '<w:p><w:bookmarkStart w:id="1" w:name="_Toc1"/>' + heading_runs + '<w:bookmarkEnd w:id="1"/></w:p>'
            + paragraph("Read the Escalation playbook before calling."),
            relationships=HYPERLINK_REL,
        )

    def test_a_contents_entry_listing_the_text_is_not_a_link_on_it(self) -> None:
        unlinked = self.contents_and_heading("<w:r><w:t>Escalation playbook</w:t></w:r>")
        self.assertTrue(self.check(unlinked, "word_text_hyperlink", text="Escalation playbook", expected_present=False))
        linked = self.contents_and_heading(
            '<w:hyperlink r:id="rIdLink"><w:r><w:t>Escalation playbook</w:t></w:r></w:hyperlink>'
        )
        self.assertFalse(self.check(linked, "word_text_hyperlink", text="Escalation playbook", expected_present=False))
        self.assertTrue(
            self.check(linked, "word_text_hyperlink", text="Escalation playbook", expected_uri="https://example.test/report")
        )
        styled = self.document(
            paragraph(
                properties='<w:pStyle w:val="Contents1"/>',
                runs='<w:hyperlink w:anchor="__RefHeading___Toc1"><w:r><w:t>Escalation playbook</w:t></w:r></w:hyperlink>',
            )
            + paragraph("Escalation playbook"),
            parts={
                "word/styles.xml": f'<w:styles {NAMESPACES}><w:style w:type="paragraph" w:styleId="Contents1">'
                '<w:name w:val="Contents 1"/></w:style></w:styles>'
            },
        )
        self.assertTrue(self.check(styled, "word_text_hyperlink", text="Escalation playbook", expected_present=False))

    def test_the_text_itself_has_to_stay(self) -> None:
        gone = self.document(paragraph("Nothing linked here"))
        self.assertFalse(self.check(gone, "word_text_hyperlink", text="Annual report", expected_present=False))

    def test_a_link_counts_only_on_the_text_it_sits_on(self) -> None:
        other_field = self.document(paragraph("访问百度或", runs=field('HYPERLINK "https://www.baidu.com"', "谷歌")))
        self.assertFalse(self.check(other_field, "word_text_hyperlink", text="百度", expected_uri="https://www.baidu.com"))
        own_field = self.document(paragraph("访问", runs=field('HYPERLINK "https://www.baidu.com"', "百度")))
        self.assertTrue(self.check(own_field, "word_text_hyperlink", text="百度", expected_uri="https://www.baidu.com"))
        short_link = self.document(
            paragraph("百度官网，详见", runs='<w:hyperlink r:id="rIdLink"><w:r><w:t>网</w:t></w:r></w:hyperlink>'),
            relationships=HYPERLINK_REL,
        )
        self.assertTrue(self.check(short_link, "word_text_hyperlink", text="百度官网", expected_present=False))
        spanning = self.document(
            paragraph(
                runs='<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://www.baidu.com" </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>见</w:t></w:r>'
            )
            + paragraph(runs='<w:r><w:t>百度</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
        )
        self.assertFalse(self.check(spanning, "word_text_hyperlink", text="百度", expected_present=False))
        self.assertTrue(self.check(spanning, "word_text_hyperlink", text="百度", expected_uri="https://www.baidu.com"))


def anchored_comment_document(case: DocumentMiscRuleCase, body: str) -> OpenXmlPackage:
    return case.document(
        body,
        relationships=related("rIdComments", "comments", "comments.xml"),
        parts={
            "word/comments.xml": f"<w:comments {NAMESPACES}>"
            '<w:comment w:id="1" w:author="李明"><w:p><w:r><w:t>请核实数据</w:t></w:r></w:p></w:comment>'
            '<w:comment w:id="2" w:author="王芳"><w:p><w:r><w:t>措辞</w:t></w:r></w:p></w:comment>'
            "</w:comments>"
        },
    )


class CommentAnchorTests(DocumentMiscRuleCase):
    """word_comment_text's anchor_text: the text a comment is attached to."""

    def test_the_anchor_is_the_text_between_the_range_marks(self) -> None:
        doc = anchored_comment_document(
            self,
            "<w:p><w:r><w:t>第一季度</w:t></w:r>"
            '<w:commentRangeStart w:id="1"/><w:r><w:t>销售额增长</w:t></w:r></w:p>'
            "<w:p><w:r><w:t>百分之十</w:t></w:r>"
            '<w:commentRangeEnd w:id="1"/>' + comment_reference("1")
            + comment_reference("2") + "</w:p>",
        )
        self.assertTrue(self.check(doc, "word_comment_text", anchor_text="销售额增长"))
        self.assertTrue(self.check(doc, "word_comment_text", anchor_text="增长百分之十", expected_author="李明"))
        self.assertFalse(self.check(doc, "word_comment_text", anchor_text="第一季度"))
        self.assertFalse(self.check(doc, "word_comment_text", anchor_text="销售额", expected_author="王芳"))
        self.assertTrue(self.check(doc, "word_comment_text", expected_text="措辞", expected_author="王芳"))

    def test_deleted_text_is_not_part_of_the_anchor(self) -> None:
        doc = anchored_comment_document(
            self,
            '<w:p><w:commentRangeStart w:id="1"/>'
            '<w:del w:id="9" w:author="a"><w:r><w:delText>旧说法</w:delText></w:r></w:del>'
            '<w:r><w:t>新说法</w:t></w:r><w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "</w:p>",
        )
        self.assertTrue(self.check(doc, "word_comment_text", anchor_text="新说法"))
        self.assertFalse(self.check(doc, "word_comment_text", anchor_text="旧说法"))

    def test_a_range_over_much_more_than_the_text_is_not_on_it(self) -> None:
        whole = anchored_comment_document(
            self,
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>第一段项目背景</w:t></w:r></w:p>'
            + paragraph("第二段")
            + paragraph("第三段全文", runs='<w:commentRangeEnd w:id="1"/>' + comment_reference("1")),
        )
        self.assertFalse(self.check(whole, "word_comment_text", anchor_text="项目背景"))
        paragraph_wide = anchored_comment_document(
            self,
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>第一段项目背景</w:t></w:r>'
            '<w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "</w:p>" + paragraph("第二段"),
        )
        self.assertTrue(self.check(paragraph_wide, "word_comment_text", anchor_text="项目背景"))
        spanning = anchored_comment_document(
            self,
            '<w:p><w:r><w:t>项目</w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>背</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>景介绍</w:t></w:r><w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "</w:p>",
        )
        self.assertTrue(self.check(spanning, "word_comment_text", anchor_text="背景介绍"))

    def test_hidden_text_is_not_part_of_the_anchor(self) -> None:
        doc = anchored_comment_document(
            self,
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:rPr><w:vanish/></w:rPr><w:t>项目背景</w:t></w:r>'
            '<w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "</w:p>",
        )
        self.assertFalse(self.check(doc, "word_comment_text", anchor_text="项目背景"))


def symbol_run(font: str, char: str) -> str:
    return f'<w:r><w:sym w:font="{font}" w:char="{char}"/></w:r>'


class SymbolTests(DocumentMiscRuleCase):
    """word_symbol_present: an inserted symbol, as w:sym or as text in the symbol font."""

    def test_a_sym_element_names_its_font_and_code(self) -> None:
        doc = self.document(paragraph("完成", runs=symbol_run("Wingdings", "F0FC")))
        self.assertTrue(self.check(doc, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))
        self.assertTrue(self.check(doc, "word_symbol_present", symbol_font="wingdings", char_code="fc"))
        self.assertFalse(self.check(doc, "word_symbol_present", symbol_font="Wingdings 2", char_code="F0FC"))
        self.assertFalse(self.check(doc, "word_symbol_present", symbol_font="Wingdings", char_code="F0FB"))
        self.assertFalse(
            self.check(doc, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC", expected_present=False)
        )

    def test_text_in_the_symbol_font_is_the_same_glyph(self) -> None:
        private_use = self.document(
            paragraph(runs='<w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><w:t></w:t></w:r>')
        )
        latin = self.document(
            paragraph(runs='<w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><w:t>ü</w:t></w:r>')
        )
        star = self.document(
            paragraph(runs='<w:r><w:rPr><w:rFonts w:hAnsi="Segoe UI Symbol"/></w:rPr><w:t>★</w:t></w:r>')
        )
        for doc in (private_use, latin):
            with self.subTest(doc=doc.filename):
                self.assertTrue(self.check(doc, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))
        self.assertTrue(self.check(star, "word_symbol_present", symbol_font="Segoe UI Symbol", char_code="U+2605"))
        self.assertFalse(self.check(star, "word_symbol_present", symbol_font="Segoe UI Symbol", char_code="F005"))
        plain = self.document(paragraph("ü"))
        self.assertFalse(self.check(plain, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))
        self.assertTrue(
            self.check(plain, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC", expected_present=False)
        )

    def test_hidden_or_deleted_symbols_are_gone(self) -> None:
        doc = self.document(
            paragraph(runs='<w:del w:id="1" w:author="a"><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r></w:del>')
            + paragraph(runs='<w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font="Symbol" w:char="F0B7"/></w:r>')
        )
        self.assertTrue(
            self.check(doc, "word_symbol_present", symbol_font="Symbol", char_code="F0B7", expected_present=False)
        )
        self.assertFalse(self.check(doc, "word_symbol_present", symbol_font="Symbol", char_code="not hex"))

    def test_a_symbol_only_in_an_unchosen_fallback_is_not_shown(self) -> None:
        stale = self.document(paragraph(runs=text_box_choice("x", symbol_run("Wingdings", "F0FC"))))
        self.assertFalse(self.check(stale, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))
        chosen = self.document(paragraph(runs=text_box_choice(symbol_run("Wingdings", "F0FC"), "x")))
        self.assertTrue(self.check(chosen, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))


def control(properties: str, content: str) -> str:
    return f"<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"


def checkbox(tag: str, checked: str, glyph: str) -> str:
    return control(
        f'<w:tag w:val="{tag}"/><w14:checkbox><w14:checked w14:val="{checked}"/>'
        '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
        '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>',
        f"<w:r><w:t>{glyph}</w:t></w:r>",
    )


class CoverPageTests(DocumentMiscRuleCase):
    """word_cover_page: a cover page building block, or none."""

    def cover(self, content: str, gallery: str = "Cover Pages") -> str:
        return control(
            f'<w:docPartObj><w:docPartGallery w:val="{gallery}"/><w:docPartUnique/></w:docPartObj>',
            content,
        )

    def test_a_cover_page_control_with_content_is_a_cover_page(self) -> None:
        doc = self.document(self.cover(paragraph("年度报告")) + paragraph("正文"))
        self.assertTrue(self.check(doc, "word_cover_page"))
        self.assertFalse(self.check(doc, "word_cover_page", expected_present=False))
        self.assertTrue(self.check(self.document(self.cover(paragraph("年度报告"), "cover pages")), "word_cover_page"))

    def test_other_galleries_and_emptied_covers_are_none(self) -> None:
        for body in (
            self.cover(paragraph("目录"), "Table of Contents"),
            self.cover("<w:p/>"),
            paragraph("封面") + paragraph("正文"),
        ):
            with self.subTest(body=body[:40]):
                doc = self.document(body)
                self.assertFalse(self.check(doc, "word_cover_page"))
                self.assertTrue(self.check(doc, "word_cover_page", expected_present=False))

    def test_only_the_body_s_first_block_is_a_cover_page(self) -> None:
        at_end = self.document(paragraph("正文第一页") + self.cover(paragraph("年度报告")))
        inline = self.document(
            paragraph(runs=self.cover('<w:r><w:t>年度报告</w:t></w:r>')) + paragraph("正文")
        )
        for doc in (at_end, inline):
            with self.subTest(doc=doc.filename):
                self.assertFalse(self.check(doc, "word_cover_page"))
                self.assertTrue(self.check(doc, "word_cover_page", expected_present=False))
        after_bookmark = self.document(
            '<w:bookmarkStart w:id="0" w:name="top"/>' + self.cover(paragraph("年度报告")) + paragraph("正文")
        )
        self.assertTrue(self.check(after_bookmark, "word_cover_page"))

    def test_a_cover_emptied_but_still_making_a_page_is_not_removed(self) -> None:
        for content in (
            "<w:p/>" + paragraph(runs='<w:r><w:br w:type="page"/></w:r>'),
            paragraph(properties="<w:sectPr><w:titlePg/></w:sectPr>"),
            paragraph(properties="<w:pageBreakBefore/>"),
        ):
            with self.subTest(content=content[:60]):
                doc = self.document(self.cover(content) + paragraph("正文"))
                self.assertFalse(self.check(doc, "word_cover_page", expected_present=False))
                self.assertTrue(self.check(doc, "word_cover_page"))
        line_break = self.document(self.cover(paragraph(runs="<w:r><w:br/></w:r>")) + paragraph("正文"))
        self.assertTrue(self.check(line_break, "word_cover_page", expected_present=False))


class DocumentPropertyAdditionsTests(DocumentMiscRuleCase):
    """word_document_property's Comments, Status and Manager boxes."""

    def test_comments_status_and_manager_read_their_own_elements(self) -> None:
        core = (
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description>内部审阅稿</dc:description>'
            "<cp:contentStatus>草稿</cp:contentStatus></cp:coreProperties>"
        )
        app = (
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Manager>张经理</Manager><Company>示例公司</Company></Properties>"
        )
        doc = self.document(paragraph("body"), parts={"docProps/core.xml": core, "docProps/app.xml": app})
        for name, text in (
            ("description", "内部审阅稿"), ("comments", "审阅"), ("content_status", "草稿"), ("manager", "张经理"),
        ):
            with self.subTest(name=name):
                self.assertTrue(self.check(doc, "word_document_property", property_name=name, expected_text=text))
        self.assertFalse(self.check(doc, "word_document_property", property_name="manager", expected_text="示例公司"))
        empty = self.document(paragraph("body"))
        self.assertFalse(
            self.check(empty, "word_document_property", property_name="content_status", expected_text="草稿")
        )


class ShownMarkupTests(DocumentMiscRuleCase):
    """Every text and field selector reads only the markup Word shows."""

    def test_a_text_box_offered_twice_is_counted_once(self) -> None:
        doc = self.document(paragraph(runs=text_box_choice("重要通知", "重要通知")) + paragraph("正文"))
        self.assertTrue(self.check(doc, "word_paragraph_text_count", text="重要通知", expected_count=1))
        self.assertTrue(
            self.check(doc, "word_text_replacement", old_text="旧", new_text="重要通知", expected_count=1)
        )

    def test_moved_away_and_hidden_text_is_not_shown(self) -> None:
        moved = self.document(
            '<w:p><w:moveFrom w:id="1" w:author="A"><w:r><w:t>移动段</w:t></w:r></w:moveFrom></w:p>'
            '<w:p><w:moveTo w:id="2" w:author="A"><w:r><w:t>移动段</w:t></w:r></w:moveTo></w:p>'
        )
        self.assertTrue(self.check(moved, "word_paragraph_text_count", text="移动段", expected_count=1))
        hidden = self.document(paragraph(runs="<w:r><w:rPr><w:vanish/></w:rPr><w:t>机密内容</w:t></w:r>"))
        self.assertFalse(self.check(hidden, "word_document_text_presence", text="机密内容"))
        self.assertTrue(self.check(hidden, "word_document_text_presence", text="机密内容", expected_present=False))

    def test_a_deleted_break_breaks_nothing(self) -> None:
        doc = self.document(
            paragraph(runs='<w:del w:id="1" w:author="A"><w:r><w:br w:type="page"/></w:r></w:del>') + paragraph("x")
        )
        self.assertTrue(self.check(doc, "word_document_break", break_kind="page", expected_present=False))
        self.assertFalse(self.check(doc, "word_document_break", break_kind="page"))


    def test_a_table_of_contents_line_does_not_stand_in_for_its_heading(self) -> None:
        toc = (
            '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>第一章 引言</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>第二章 方法</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        )
        doc = self.document(toc + paragraph("第一章 引言") + paragraph("第二章 方法"))
        self.assertFalse(self.check(doc, "word_document_text_order", first_text="方法", second_text="引言", relation="before"))
        self.assertTrue(self.check(doc, "word_document_text_order", first_text="引言", second_text="方法", relation="before"))

    def test_a_ruby_shows_its_base_text(self) -> None:
        def ruby(guide: str, base: str) -> str:
            return (
                '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/></w:rubyPr>'
                f"<w:rt><w:r><w:t>{guide}</w:t></w:r></w:rt>"
                f"<w:rubyBase><w:r><w:t>{base}</w:t></w:r></w:rubyBase></w:ruby></w:r>"
            )

        doc = self.document(paragraph(runs=ruby("běi", "北") + ruby("jīng", "京") + "<w:r><w:t>大学</w:t></w:r>"))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="北京大学"))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="北京大学", exact=True))
        self.assertTrue(self.check(doc, "word_document_text_presence", text="běi", expected_present=False))
        self.assertTrue(
            self.check(doc, "word_document_text_presence", text="jīng", exact=True, expected_present=False)
        )

    def test_a_table_of_contents_line_is_not_counted_as_a_paragraph_holding_its_heading(self) -> None:
        toc = (
            '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>第一章 引言</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>第二章 方法</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        )
        doc = self.document(toc + paragraph("第一章 引言") + paragraph("第二章 方法"))
        self.assertTrue(self.check(doc, "word_paragraph_text_count", text="引言", expected_count=1))
        self.assertFalse(self.check(doc, "word_paragraph_text_count", text="方法", expected_count=2))


class RepeatedSwitchAndHyperlinkFieldTests(ReferenceFieldCase):
    """A switch stated twice, and HYPERLINK fields that jump to a bookmark."""

    def test_any_occurrence_of_a_switch_answers(self) -> None:
        seq = self.document(paragraph(runs=field(" SEQ 图 \\* MERGEFORMAT \\* ROMAN ", "I")))
        self.assertTrue(self.check(seq, "word_sequence_field", expected_identifier="图", expected_format="ROMAN"))
        self.assertFalse(self.check(seq, "word_sequence_field", expected_identifier="图", expected_format="ARABIC"))

    def test_a_hyperlink_field_with_l_jumps_to_its_bookmark(self) -> None:
        doc = self.document(
            paragraph(runs=field(' HYPERLINK \\l "第一章" ', "跳转到第一章"))
            + '<w:p><w:bookmarkStart w:id="0" w:name="第一章"/><w:r><w:t>第一章</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>'
        )
        self.assertTrue(self.check(doc, "word_text_hyperlink_anchor", text="跳转到第一章", expected_anchor="第一章"))
        self.assertFalse(self.check(doc, "word_text_hyperlink_anchor", text="跳转到第一章", expected_anchor="第二章"))
        self.assertFalse(self.check(doc, "word_text_hyperlink", text="跳转到第一章", expected_uri="l"))
        external = self.document(paragraph(runs=field(' HYPERLINK "https://example.test/a" \\l "part" ', "官网")))
        self.assertTrue(self.check(external, "word_text_hyperlink", text="官网", expected_uri="https://example.test/a"))
        self.assertTrue(self.check(external, "word_text_hyperlink", text="官网", expected_uri="https://example.test/a#part"))
        self.assertFalse(self.check(external, "word_text_hyperlink", text="官网", expected_uri="https://example.test/a#other"))
        # A link to a place in another file does not jump inside this one.
        self.assertFalse(self.check(external, "word_text_hyperlink_anchor", text="官网", expected_anchor="part"))


class UnstatedTextFormatTests(DocumentMiscRuleCase):
    """Run formats read as what text nobody formatted shows."""

    def test_plain_text_is_on_the_baseline_without_highlight(self) -> None:
        doc = self.document(paragraph("Plain words"))
        self.assertTrue(self.check(doc, "word_text_vertical_alignment", text="Plain words", expected_alignment="baseline"))
        self.assertFalse(self.check(doc, "word_text_vertical_alignment", text="Plain words", expected_alignment="superscript"))
        self.assertTrue(self.check(doc, "word_text_highlight_color", text="Plain words", expected_color="none"))
        self.assertFalse(self.check(doc, "word_text_highlight_color", text="Plain words", expected_color="yellow"))

    def test_shading_is_compared_by_the_colour_its_pattern_paints(self) -> None:
        run = lambda text, shading: f"<w:r><w:rPr>{shading}</w:rPr><w:t>{text}</w:t></w:r>"
        doc = self.document(
            paragraph(runs=run("Clear fill", '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'))
            + paragraph(runs=run("Solid colour", '<w:shd w:val="solid" w:color="FF0000" w:fill="FFFF00"/>'))
        )
        self.assertTrue(self.check(doc, "word_text_shading", text="Clear fill", expected_pattern="clear", expected_color="FFFF00"))
        self.assertTrue(self.check(doc, "word_text_shading", text="Solid colour", expected_pattern="solid", expected_color="FF0000"))
        self.assertFalse(self.check(doc, "word_text_shading", text="Solid colour", expected_pattern="solid", expected_color="FFFF00"))

    def test_an_automatic_underline_or_border_colour_is_the_texts_colour(self) -> None:
        run = lambda text, properties: f"<w:r><w:rPr>{properties}</w:rPr><w:t>{text}</w:t></w:r>"
        doc = self.document(
            paragraph(runs=run("Red line", '<w:color w:val="FF0000"/><w:u w:val="single"/>'))
            + paragraph(runs=run("Auto line", '<w:u w:val="single" w:color="auto"/>'))
            + paragraph(runs=run("Boxed", '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>'))
        )
        self.assertTrue(self.check(doc, "word_text_underline", text="Red line", expected_color="FF0000"))
        self.assertTrue(self.check(doc, "word_text_underline", text="Auto line", expected_color="000000"))
        self.assertTrue(self.check(doc, "word_text_border_color", text="Boxed", expected_color="000000"))

    def test_shading_in_a_palette_colour_is_that_highlight(self) -> None:
        """LibreOffice saves its highlighting as a clear run shading filled with the colour."""
        run = lambda text, properties: f"<w:r><w:rPr>{properties}</w:rPr><w:t>{text}</w:t></w:r>"
        doc = self.document(
            paragraph(runs=run("Shaded yellow", '<w:shd w:val="clear" w:color="auto" w:fill="ffff00"/>'))
            + paragraph(runs=run("Solid green", '<w:shd w:val="solid" w:color="00FF00" w:fill="auto"/>'))
            + paragraph(runs=run("Pale shade", '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>'))
            + paragraph(runs=run("Marked over", '<w:highlight w:val="cyan"/><w:shd w:val="clear" w:fill="FFFF00"/>'))
            + paragraph(runs=run("Unmarked", '<w:highlight w:val="none"/><w:shd w:val="clear" w:fill="FF0000"/>'))
            + paragraph(runs=run("Hex mark", '<w:highlight w:val="FFFF00"/>'))
        )
        highlight = lambda text, colour: self.check(doc, "word_text_highlight_color", text=text, expected_color=colour)
        self.assertTrue(highlight("Shaded yellow", "yellow"))
        self.assertFalse(highlight("Shaded yellow", "none"))
        self.assertTrue(
            self.check(doc, "word_text_shading", text="Shaded yellow", expected_pattern="clear", expected_color="FFFF00")
        )
        self.assertTrue(highlight("Solid green", "green"))
        self.assertTrue(highlight("Pale shade", "none"))
        self.assertFalse(highlight("Pale shade", "yellow"))
        self.assertTrue(highlight("Marked over", "cyan"))
        self.assertFalse(highlight("Marked over", "yellow"))
        self.assertTrue(highlight("Unmarked", "red"))
        self.assertFalse(highlight("Unmarked", "none"))
        self.assertFalse(highlight("Hex mark", "yellow"))
        self.assertFalse(highlight("Hex mark", "none"))

    def test_a_heavy_underline_belongs_to_its_patterns_family(self) -> None:
        run = lambda text, style: f'<w:r><w:rPr><w:u w:val="{style}"/></w:rPr><w:t>{text}</w:t></w:r>'
        lines = {
            "dashedHeavy": "dash", "dashLongHeavy": "dash", "dottedHeavy": "dotted",
            "wavyHeavy": "wave", "thick": "thick", "dashed": None, "heavy": None, "doubleWave": None,
        }
        doc = self.document("".join(paragraph(runs=run(f"[{style}]", style)) for style in lines))
        for style, family in lines.items():
            with self.subTest(style=style):
                for candidate in ("single", "double", "wave", "dotted", "dash", "thick"):
                    self.assertEqual(
                        self.check(doc, "word_text_underline", text=f"[{style}]", expected_style=candidate),
                        candidate == family,
                    )


class ReplacementContainingTheOldTextTests(DocumentMiscRuleCase):
    def test_old_text_inside_the_replacement_is_not_left_over(self) -> None:
        doc = self.document(paragraph("北京市位于华北") + paragraph("首都北京市"))
        self.assertTrue(
            self.check(doc, "word_text_replacement", old_text="北京", new_text="北京市", expected_count=2)
        )
        left = self.document(paragraph("北京市位于华北") + paragraph("首都北京"))
        self.assertFalse(
            self.check(left, "word_text_replacement", old_text="北京", new_text="北京市", expected_count=1)
        )


class ClearedTabStopTests(DocumentMiscRuleCase):
    def styled(self, tabs: str) -> OpenXmlPackage:
        styles = (
            f'<w:styles {NAMESPACES}><w:style w:type="paragraph" w:styleId="Routing"><w:name w:val="Routing"/>'
            '<w:pPr><w:tabs><w:tab w:val="right" w:pos="7920"/></w:tabs></w:pPr></w:style></w:styles>'
        )
        return self.document(
            paragraph("目录行", properties=f'<w:pStyle w:val="Routing"/>{tabs}'),
            parts={"word/styles.xml": styles},
        )

    def test_a_cleared_stop_is_no_stop_at_its_position(self) -> None:
        cleared = self.styled('<w:tabs><w:tab w:val="clear" w:pos="7920"/></w:tabs>')
        kept = self.styled("")
        self.assertTrue(self.check(cleared, "word_text_tab", text="目录行", alignment="clear", position_points=396))
        self.assertTrue(self.check(cleared, "word_text_tab", text="目录行", alignment="clear"))
        self.assertFalse(self.check(kept, "word_text_tab", text="目录行", alignment="clear", position_points=396))
        self.assertFalse(self.check(kept, "word_text_tab", text="目录行", alignment="clear"))
        self.assertTrue(self.check(kept, "word_text_tab", text="目录行", alignment="clear", position_points=72))


class TableOfFiguresTests(ReferenceFieldCase):
    def test_a_table_of_figures_is_not_a_table_of_contents(self) -> None:
        figures = paragraph(runs=field(' TOC \\h \\z \\c "图" ', "图 1 系统架构\t3"))
        only_figures = self.document(figures + paragraph("正文"))
        self.assertFalse(self.check(only_figures, "word_table_of_contents"))
        both = self.document(paragraph(runs=field(' TOC \\o "1-3" \\h \\z \\u ', "第一章\t1")) + figures)
        self.assertTrue(self.check(both, "word_table_of_contents", expected_text="第一章"))
        self.assertFalse(self.check(both, "word_table_of_contents", expected_text="系统架构"))

    def test_a_level_the_rule_cannot_read_fails(self) -> None:
        doc = self.book('TOC \\h \\z \\t "附录标题,1"')
        for level in (1.0, 2.0, 0, 10, "1"):
            with self.subTest(level=level):
                self.assertFalse(
                    self.check(doc, "word_toc_from_style", expected_style="附录标题", expected_level=level)
                )
        self.assertTrue(self.check(doc, "word_toc_from_style", expected_style="附录标题", expected_level=1))


class RevisionElementCoverageTests(DocumentMiscRuleCase):
    def test_a_tracked_move_is_an_insertion_and_a_deletion(self) -> None:
        doc = self.document(
            '<w:p><w:moveFrom w:id="1" w:author="王芳" w:date="2026-01-01T00:00:00Z">'
            "<w:r><w:t>移动段</w:t></w:r></w:moveFrom></w:p>"
            '<w:p><w:moveTo w:id="2" w:author="李明" w:date="2026-01-01T00:00:00Z">'
            "<w:r><w:t>移动段</w:t></w:r></w:moveTo></w:p>"
        )
        self.assertFalse(self.check(doc, "word_revision_present", expected_present=False))
        self.assertTrue(self.check(doc, "word_revision_present", revision_kind="insertion"))
        self.assertTrue(self.check(doc, "word_revision_present", revision_kind="deletion"))
        self.assertFalse(self.check(doc, "word_revision_present", revision_kind="formatting"))
        self.assertTrue(self.check(doc, "word_revision_author", revision_kind="insertion", expected_author="李明"))
        self.assertFalse(self.check(doc, "word_revision_author", revision_kind="insertion", expected_author="王芳"))

    def test_section_list_and_cell_changes_are_revisions(self) -> None:
        cell = lambda marks: (
            f"<w:tbl><w:tr><w:tc><w:tcPr>{marks}</w:tcPr><w:p><w:r><w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        )
        cases = {
            "formatting": [
                '<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:sectPrChange w:id="3" w:author="A">'
                '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange></w:sectPr>',
                '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>'
                '<w:numberingChange w:id="4" w:author="A" w:original="%1."/></w:numPr></w:pPr></w:p>',
                cell('<w:cellMerge w:id="5" w:author="A" w:vMerge="cont"/>'),
            ],
            "insertion": [cell('<w:cellIns w:id="6" w:author="A"/>')],
            "deletion": [cell('<w:cellDel w:id="7" w:author="A"/>')],
        }
        for kind, bodies in cases.items():
            for body in bodies:
                with self.subTest(kind=kind, body=body):
                    doc = self.document(body)
                    self.assertTrue(self.check(doc, "word_revision_present", revision_kind=kind))
                    self.assertFalse(self.check(doc, "word_revision_present", expected_present=False))


class SymbolFontSlotTests(DocumentMiscRuleCase):
    def test_the_character_is_drawn_from_the_slot_word_takes_it_from(self) -> None:
        hinted = self.document(
            paragraph(
                runs='<w:r><w:rPr><w:rFonts w:hAnsi="Times New Roman" w:eastAsia="Wingdings" w:hint="eastAsia"/>'
                "</w:rPr><w:t></w:t></w:r>"
            )
        )
        plain = self.document(
            paragraph(
                runs='<w:r><w:rPr><w:rFonts w:hAnsi="Times New Roman" w:eastAsia="Wingdings"/>'
                "</w:rPr><w:t></w:t></w:r>"
            )
        )
        complex_script = self.document(
            paragraph(
                runs='<w:r><w:rPr><w:rFonts w:hAnsi="Times New Roman" w:cs="Wingdings"/><w:rtl/>'
                "</w:rPr><w:t></w:t></w:r>"
            )
        )
        for doc in (hinted, complex_script):
            with self.subTest(doc=doc.filename):
                self.assertTrue(self.check(doc, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))
        self.assertFalse(self.check(plain, "word_symbol_present", symbol_font="Wingdings", char_code="F0FC"))


LIBREOFFICE_APP = (
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    "<Application>LibreOffice/26.2.6.3$Linux_X86_64 LibreOffice_project/0</Application>"
    "<AppVersion>15.0000</AppVersion></Properties>"
)
"""Extended properties as every LibreOffice save writes them."""


class LibreOfficeSavedPropertyAndLinkTests(DocumentMiscRuleCase):
    """What LibreOffice writes on save reads as the same keywords, links and contents options."""

    def keywords(self, text: str) -> OpenXmlPackage:
        core = (
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">'
            f"<cp:keywords>{text}</cp:keywords></cp:coreProperties>"
        )
        return self.document(paragraph("body"), parts={"docProps/core.xml": core})

    def test_keywords_are_compared_as_the_keywords_they_list(self) -> None:
        for written in ("budget, forecast, 2026", "budget forecast 2026", "2026；forecast，budget"):
            with self.subTest(written=written):
                doc = self.keywords(written)
                for comparison in ("equals", "contains"):
                    self.assertTrue(
                        self.check(doc, "word_document_property", property_name="keywords",
                                   expected_text="budget, forecast, 2026", comparison=comparison)
                    )
                self.assertTrue(self.check(doc, "word_document_property", property_name="keywords", expected_text="forecast"))
                self.assertFalse(self.check(doc, "word_document_property", property_name="keywords", expected_text="fore"))
        partial = self.keywords("budget forecast")
        self.assertFalse(
            self.check(partial, "word_document_property", property_name="keywords",
                       expected_text="budget, forecast, 2026", comparison="equals")
        )
        self.assertFalse(
            self.check(partial, "word_document_property", property_name="keywords", expected_text="budget, 2026")
        )

    def linked(self, target: str) -> OpenXmlPackage:
        relationship = related("rIdLink", "hyperlink", target).replace("/>", ' TargetMode="External"/>')
        return self.document(
            paragraph(runs='<w:hyperlink r:id="rIdLink"><w:r><w:t>公司官网</w:t></w:r></w:hyperlink>'),
            relationships=relationship,
        )

    def test_a_link_target_is_compared_whole(self) -> None:
        cases = {
            "https://www.example.com": True,
            "http://www.example.com/": True,
            "http://www.example.com.evil.net/phish": False,
            "http://www.example.com/wrong/page": False,
        }
        for target, expected in cases.items():
            with self.subTest(target=target):
                self.assertEqual(
                    self.check(self.linked(target), "word_text_hyperlink", text="公司官网", expected_uri="http://www.example.com"),
                    expected,
                )


    def test_a_comment_is_read_as_the_text_it_shows(self) -> None:
        doc = self.document(
            paragraph("正文", runs=comment_reference("1")),
            relationships=related("rIdComments", "comments", "comments.xml"),
            parts={
                "word/comments.xml": f"<w:comments {NAMESPACES}>"
                '<w:comment w:id="1" w:author="李明"><w:p>'
                '<w:del w:id="9" w:author="A"><w:r><w:delText>Yves</w:delText></w:r></w:del>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://example.com/z" </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Bob</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:comment></w:comments>'
            },
        )
        self.assertTrue(self.check(doc, "word_comment_text", expected_text="Bob"))
        for hidden in ("Yves", "example.com", "HYPERLINK"):
            with self.subTest(hidden=hidden):
                self.assertFalse(self.check(doc, "word_comment_text", expected_text=hidden))


if __name__ == "__main__":
    unittest.main()


class DecoyTextFormatTests(DocumentMiscRuleCase):
    """A copy of the phrase the submission adds does not answer for the seed's own text."""

    def score(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def test_a_highlighted_copy_added_before_the_phrase_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Check the budget numbers."))
        decoy = paragraph(
            runs='<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/><w:highlight w:val="yellow"/></w:rPr>'
            "<w:t>budget numbers</w:t></w:r>"
        )
        submission = self.document(decoy + paragraph("Check the budget numbers."))
        for expected in ("yellow", "green"):
            with self.subTest(expected=expected):
                self.assertFalse(self.score(submission, seed, "word_text_highlight_color", text="budget numbers", expected_color=expected))
        formatted = self.document(
            paragraph(
                runs='<w:r><w:t xml:space="preserve">Check the </w:t></w:r>'
                '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>budget numbers</w:t></w:r><w:r><w:t>.</w:t></w:r>'
            )
        )
        self.assertTrue(self.score(formatted, seed, "word_text_highlight_color", text="budget numbers", expected_color="yellow"))
        self.assertFalse(self.score(seed, seed, "word_text_highlight_color", text="budget numbers", expected_color="yellow"))

    def test_a_hidden_copy_does_not_answer_for_hiding_the_phrase(self) -> None:
        seed = self.document(paragraph("Check the budget numbers."))
        hidden_copy = paragraph(runs='<w:r><w:rPr><w:vanish/></w:rPr><w:t>budget numbers</w:t></w:r>')
        submission = self.document(hidden_copy + paragraph("Check the budget numbers."))
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.score(submission, seed, "word_text_hidden", text="budget numbers", expected_hidden=expected))
        hidden = self.document(
            paragraph(
                runs='<w:r><w:t xml:space="preserve">Check the </w:t></w:r>'
                '<w:r><w:rPr><w:vanish/></w:rPr><w:t>budget numbers</w:t></w:r><w:r><w:t>.</w:t></w:r>'
            )
        )
        self.assertTrue(self.score(hidden, seed, "word_text_hidden", text="budget numbers", expected_hidden=True))
        self.assertFalse(self.score(seed, seed, "word_text_hidden", text="budget numbers", expected_hidden=True))
        self.assertTrue(self.score(seed, seed, "word_text_hidden", text="budget numbers", expected_hidden=False))

    def test_an_original_disabled_by_a_look_alike_letter_beside_a_formatted_copy_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Check the budget numbers before Friday."))
        # The original's "e" swapped for the Cyrillic "е", and a 1 pt white copy formatted as asked.
        decoy = '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/>{format}</w:rPr><w:t>budget numbers</w:t></w:r>'
        cases = {
            "word_text_underline": ('<w:u w:val="double" w:color="FF0000"/>', {"expected_style": "double", "expected_color": "FF0000"}),
            "word_text_highlight_color": ('<w:highlight w:val="yellow"/>', {"expected_color": "yellow"}),
            "word_text_vertical_alignment": ('<w:vertAlign w:val="superscript"/>', {"expected_alignment": "superscript"}),
            "word_text_character_spacing": ('<w:spacing w:val="40"/>', {"direction": "expanded", "expected_points": 2}),
        }
        for name, (properties, params) in cases.items():
            with self.subTest(name=name):
                submission = self.document(
                    paragraph(runs=decoy.format(format=properties)) + paragraph("Check the budgеt numbers before Friday.")
                )
                self.assertFalse(self.score(submission, seed, name, text="budget numbers", **params))
                formatted = self.document(
                    paragraph(
                        runs='<w:r><w:t xml:space="preserve">Check the </w:t></w:r>'
                        f"<w:r><w:rPr>{properties}</w:rPr><w:t>budget numbers</w:t></w:r>"
                        '<w:r><w:t xml:space="preserve"> before Friday.</w:t></w:r>'
                    )
                )
                self.assertTrue(self.score(formatted, seed, name, text="budget numbers", **params))
        hidden = self.document(
            paragraph(runs='<w:r><w:rPr><w:vanish/></w:rPr><w:t>budget numbers</w:t></w:r>')
            + paragraph("Check the budgеt numbers before Friday.")
        )
        self.assertFalse(self.score(hidden, seed, "word_text_hidden", text="budget numbers", expected_hidden=True))


class DecoyLinkAndCommentTests(DocumentMiscRuleCase):
    """A copy of the phrase the submission adds, linked or commented on, does not answer for the phrase."""

    score = DecoyTextFormatTests.score

    def test_a_linked_copy_of_the_phrase_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Watch the Berlin Boiler Room Set tonight."), relationships=HYPERLINK_REL)
        copy = paragraph(
            runs='<w:hyperlink r:id="rIdLink"><w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
            "<w:t>Berlin Boiler Room Set</w:t></w:r></w:hyperlink>"
        )
        submission = self.document(copy + paragraph("Watch the Berlin Boiler Room Set tonight."), relationships=HYPERLINK_REL)
        params = {"text": "Berlin Boiler Room Set", "expected_uri": "https://example.test/report"}
        self.assertFalse(self.score(submission, seed, "word_text_hyperlink", **params))
        linked = self.document(
            paragraph(
                runs='<w:r><w:t xml:space="preserve">Watch the </w:t></w:r><w:hyperlink r:id="rIdLink"><w:r>'
                '<w:t>Berlin Boiler Room Set</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> tonight.</w:t></w:r>'
            ),
            relationships=HYPERLINK_REL,
        )
        self.assertTrue(self.score(linked, seed, "word_text_hyperlink", **params))
        self.assertFalse(self.score(seed, seed, "word_text_hyperlink", **params))
        # The same with a link to a bookmark.
        anchored = copy.replace('r:id="rIdLink"', 'w:anchor="Sets"')
        sets = '<w:p><w:bookmarkStart w:id="0" w:name="Sets"/><w:r><w:t>Sets</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>'
        bookmark = self.document(anchored + paragraph("Watch the Berlin Boiler Room Set tonight.") + sets)
        self.assertFalse(
            self.score(bookmark, seed, "word_text_hyperlink_anchor", text="Berlin Boiler Room Set", expected_anchor="Sets")
        )

    def test_a_comment_on_a_copy_of_the_phrase_answers_neither_way(self) -> None:
        seed = anchored_comment_document(self, paragraph("第一季度销售额增长百分之十。"))
        commented = (
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr>'
            '<w:t>销售额增长</w:t></w:r><w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "</w:p>"
        )
        submission = anchored_comment_document(self, commented + paragraph("第一季度销售额增长百分之十。"))
        self.assertFalse(self.score(submission, seed, "word_comment_text", anchor_text="销售额增长", expected_author="李明"))
        honest = anchored_comment_document(
            self,
            '<w:p><w:r><w:t>第一季度</w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>销售额增长</w:t></w:r>'
            '<w:commentRangeEnd w:id="1"/>' + comment_reference("1") + "<w:r><w:t>百分之十。</w:t></w:r></w:p>",
        )
        self.assertTrue(self.score(honest, seed, "word_comment_text", anchor_text="销售额增长", expected_author="李明"))


class DecoyOrderMarkerTests(DocumentMiscRuleCase):
    """A copy of a relative_texts marker does not stand in for the marker word_paragraph_text_order compares with."""

    score = DecoyTextFormatTests.score

    def order(self, doc: OpenXmlPackage, seed: OpenXmlPackage, relation: str) -> bool:
        return self.score(
            doc, seed, "word_paragraph_text_order", text="Call 911", relative_texts=["Call Laura"], relation=relation
        )

    def test_a_marker_copy_or_a_disabled_marker_answers_neither_way(self) -> None:
        seed = self.document(paragraph("Call Laura for backup, then Call 911 for emergencies."))
        white = '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:t xml:space="preserve">{text} </w:t></w:r>'
        # A 1 pt white copy of the marker before the original text.
        front = self.document(
            paragraph(runs=white.format(text="Call Laura") + "<w:r><w:t>Call 911 now, or Call Laura for backup.</w:t></w:r>")
        )
        self.assertFalse(self.order(front, seed, "after"))
        self.assertFalse(self.order(front, seed, "before"))
        # The original marker disabled by a Cyrillic "а", a 1 pt white copy put after the text.
        disabled = self.document(
            paragraph(runs="<w:r><w:t xml:space=\"preserve\">Cаll Laura for backup, then Call 911 for emergencies. </w:t></w:r>" + white.format(text="Call Laura"))
        )
        self.assertFalse(self.order(disabled, seed, "before"))
        moved = self.document(paragraph("Call 911 for emergencies, then Call Laura for backup."))
        self.assertTrue(self.order(moved, seed, "before"))
        self.assertFalse(self.order(moved, seed, "after"))
        self.assertTrue(self.order(seed, seed, "after"))

    def test_a_marker_hidden_through_its_style_is_not_read(self) -> None:
        styles = (
            f"<w:styles {NAMESPACES}>"
            '<w:style w:type="character" w:styleId="Gone"><w:name w:val="Gone"/><w:rPr><w:vanish/></w:rPr></w:style>'
            "</w:styles>"
        )
        doc = self.document(
            paragraph(
                runs='<w:r><w:rPr><w:rStyle w:val="Gone"/></w:rPr><w:t xml:space="preserve">Call Laura </w:t></w:r>'
                "<w:r><w:t>Call 911 for emergencies.</w:t></w:r>"
            ),
            parts={"word/styles.xml": styles},
        )
        self.assertFalse(
            self.check(doc, "word_paragraph_text_order", text="Call 911", relative_texts=["Call Laura"], relation="after")
        )


class SequenceFieldDefaultFormatTests(ReferenceFieldCase):
    def test_a_field_naming_no_number_format_numbers_in_arabic(self) -> None:
        for instruction in ("SEQ Figure", "SEQ Figure \\* MERGEFORMAT", "SEQ Figure \\* Upper \\* CHARFORMAT"):
            with self.subTest(instruction=instruction):
                doc = self.book(instruction)
                self.assertTrue(self.check(doc, "word_sequence_field", expected_identifier="Figure", expected_format="ARABIC"))
                self.assertFalse(self.check(doc, "word_sequence_field", expected_identifier="Figure", expected_format="ROMAN"))
        roman = self.book("SEQ Figure \\* ROMAN \\* MERGEFORMAT")
        self.assertTrue(self.check(roman, "word_sequence_field", expected_identifier="Figure", expected_format="ROMAN"))
        self.assertFalse(self.check(roman, "word_sequence_field", expected_identifier="Figure", expected_format="ARABIC"))
