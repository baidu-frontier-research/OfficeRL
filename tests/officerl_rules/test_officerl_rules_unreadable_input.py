from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from officerl_rules.engine import RULE_REGISTRIES_BY_APP
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

#: A value no rule's enumeration contains, so every rule reading one has to
#: report that it could not read the parameter rather than compare it.
UNREADABLE = "__not_a_value_any_rule_knows__"


class UnreadableEnumParameterTests(unittest.TestCase):
    """A parameter no rule can read must fail the rule and its negation alike.

    Three rules have shipped with the same defect: given a value outside the
    enumeration they accept, they fell through to ``False`` and a task stating
    ``expected_*: false`` then *passed*, reporting "not struck through" or "no
    sound on this slide" for a property nobody managed to read. A wrong answer
    that reads as a correct one is worse than a loud failure, so this sweeps
    every registered rule rather than waiting for the next one.

    Rejecting the value by raising is allowed: ``evaluate_rule`` turns an
    exception into a ``runtime_error``, which fails the group *and* names
    itself in the log and the report, so it is the loud failure this is
    protecting. But only the exceptions that come from parsing the parameter
    are -- a ``NameError`` is a rule that cannot run at all, and treating it
    as "rejected the value" once hid exactly that for a whole afternoon.
    """

    #: Raised while rejecting a value the rule cannot parse. Anything else is
    #: a defect in the rule rather than a verdict about the parameter.
    PARSE_REJECTIONS = (ValueError, KeyError)

    @classmethod
    def setUpClass(cls) -> None:
        cls.catalog = load_rule_contract_catalog()
        cls._temporary = tempfile.TemporaryDirectory()
        root = Path(cls._temporary.name)
        cls.addClassCleanup(cls._temporary.cleanup)
        cls.documents = {
            "Word": cls.word_document(root),
            "Excel": cls.workbook(root),
            "PPT": cls.presentation(root),
        }

    @staticmethod
    def word_document(root: Path) -> OpenXmlPackage:
        path = root / "doc.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>'
                "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>"
                "<w:r><w:rPr><w:b/></w:rPr><w:t>甲</w:t></w:r></w:p>"
                '<w:tbl><w:tblPr/><w:tr><w:trPr/><w:tc><w:tcPr/>'
                "<w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                "<w:sectPr/></w:body></w:document>",
            )
            archive.writestr(
                "word/styles.xml",
                f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" '
                'w:styleId="Normal"><w:name w:val="Normal"/><w:pPr/></w:style></w:styles>',
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" '
                f'Type="{R}/styles" Target="styles.xml"/></Relationships>',
            )
        return OpenXmlPackage(path)

    @staticmethod
    def workbook(root: Path) -> OpenXmlPackage:
        path = root / "book.xlsx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" '
                f'Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" '
                f'Type="{R}/styles" Target="styles.xml"/></Relationships>',
            )
            archive.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetViews><sheetView/>'
                "</sheetViews><sheetData><row r=\"1\">"
                '<c r="A1" s="0"><v>1</v></c></row></sheetData>'
                "<sheetProtection/><printOptions/></worksheet>",
            )
            archive.writestr(
                "xl/styles.xml",
                f'<styleSheet xmlns="{S}"><fonts><font/></fonts>'
                '<fills><fill><patternFill patternType="none"/></fill></fills>'
                "<borders><border/></borders><cellXfs><xf/></cellXfs></styleSheet>",
            )
        return OpenXmlPackage(path)

    @staticmethod
    def presentation(root: Path) -> OpenXmlPackage:
        path = root / "deck.pptx"
        namespaces = (
            f'xmlns:p="{P}" xmlns:r="{R}" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        )
        tree = (
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>"
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="标题"/><p:cNvSpPr/><p:nvPr/>'
            "</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>"
            "<a:r><a:rPr/><a:t>甲</a:t></a:r></a:p></p:txBody></p:sp>"
            "</p:spTree></p:cSld>"
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {namespaces}><p:sldIdLst>"
                '<p:sldId id="256" r:id="rId1"/></p:sldIdLst>'
                '<p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" '
                f'Type="{R}/slide" Target="slides/slide1.xml"/></Relationships>',
            )
            archive.writestr(
                "ppt/slides/slide1.xml", f"<p:sld {namespaces}>{tree}</p:sld>"
            )
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels", f'<Relationships xmlns="{PKG}"/>'
            )
        return OpenXmlPackage(path)

    @staticmethod
    def placeholder(definition: dict[str, Any]) -> Any:
        """A value of the declared type, so only the tested parameter is unreadable."""
        kind = definition.get("type")
        if isinstance(kind, list):
            kind = kind[0]
        if "enum" in definition:
            return definition["enum"][0]
        return {
            "integer": 1,
            "number": 1.0,
            "boolean": True,
            "array": [],
            "object": {},
        }.get(kind, "甲")

    def parameters(self, contract: Any, unreadable: str) -> dict[str, Any]:
        """Every declared parameter, with one of them made unreadable."""
        properties = contract.params_schema.get("properties", {})
        params = {
            name: self.placeholder(definition)
            for name, definition in properties.items()
        }
        params[unreadable] = UNREADABLE
        return params

    def required_names(self, contract: Any) -> list[list[str]]:
        """Each set of parameters a rule cannot do without.

        ``required`` names them one at a time. ``anyOf`` names alternatives -
        a paragraph reached by its text *or* by its index - and only dropping
        every alternative leaves the rule with no way to select anything.
        """
        schema = contract.params_schema
        groups = [[name] for name in schema.get("required", [])]
        alternatives = [
            name
            for option in schema.get("anyOf", [])
            for name in option.get("required", [])
        ]
        if alternatives:
            groups.append(sorted(set(alternatives)))
        return groups

    def test_a_missing_required_parameter_fails_the_rule_and_its_negation(self) -> None:
        """A parameter the contract calls required cannot be quietly defaulted.

        Most rules read their parameters with ``params.get(name, default)``,
        which is right for the optional ones and wrong for the rest: dropping
        a required parameter then silently asks a different question, and a
        negated assertion answers it "correctly".
        """
        checked = 0
        for app, registry in RULE_REGISTRIES_BY_APP.items():
            document = self.documents[app]
            for contract in self.catalog.list(app):
                spec = registry[contract.name]
                properties = contract.params_schema.get("properties", {})
                booleans = [
                    name
                    for name, item in properties.items()
                    if item.get("type") == "boolean"
                ]
                for group in self.required_names(contract):
                    for state in (True, False):
                        params = {
                            name: self.placeholder(item)
                            for name, item in properties.items()
                        }
                        for flag in booleans:
                            params[flag] = state
                        for name in group:
                            params.pop(name, None)
                        with self.subTest(
                            app=app,
                            rule=contract.name,
                            dropped=",".join(group),
                            state=state,
                        ):
                            rule = RuleDefinition(
                                contract.name,
                                params,
                                id="test",
                                error_message="test",
                            )
                            try:
                                verdict = spec.evaluate(document, rule, None)
                            except self.PARSE_REJECTIONS:
                                continue
                            self.assertFalse(
                                verdict,
                                f"{contract.name} passed without {group}",
                            )
                        checked += 1
        self.assertGreater(checked, 500)

    #: The outermost thing a rule speaks about, and a value naming one the
    #: package does not have. Only containers are swept: an *inner* selector
    #: finding nothing is what a presence rule exists to report -
    #: ``word_table_cell_exists`` answering "no cell there" is its whole job -
    #: but a container that is not there is not evidence about its contents.
    #: Its own absence is asked elsewhere (``ppt_slide_count``,
    #: ``excel_sheet_name``), so no rule taking these may pass on a miss.
    MISSING_CONTAINERS = {
        "PPT": ("slide", 97),
        "Excel": ("sheet", "__no_such_sheet__"),
    }

    def test_a_container_that_is_not_there_fails_every_rule(self) -> None:
        """A slide or a sheet the package lacks is not a verdict about it.

        ``ppt_transition_sound`` shipped reporting "this slide plays no sound"
        for slide 9 of a five-slide deck, which reads as a correct answer about
        the wrong thing.
        """
        checked = 0
        for app, (selector, missing) in self.MISSING_CONTAINERS.items():
            document = self.documents[app]
            registry = RULE_REGISTRIES_BY_APP[app]
            for contract in self.catalog.list(app):
                properties = contract.params_schema.get("properties", {})
                if selector not in properties:
                    continue
                params = {
                    key: self.placeholder(item) for key, item in properties.items()
                }
                params[selector] = missing
                for name, item in properties.items():
                    if item.get("type") == "boolean":
                        params[name] = False
                with self.subTest(app=app, rule=contract.name):
                    rule = RuleDefinition(
                        contract.name, params, id="test", error_message="test"
                    )
                    try:
                        verdict = registry[contract.name].evaluate(document, rule, None)
                    except self.PARSE_REJECTIONS:
                        continue
                    self.assertFalse(
                        verdict,
                        f"{contract.name} passed for a {selector} that is not there",
                    )
                checked += 1
        self.assertGreater(checked, 150)

    def test_an_unreadable_enum_fails_the_rule_and_its_negation(self) -> None:
        checked = 0
        for app, registry in RULE_REGISTRIES_BY_APP.items():
            document = self.documents[app]
            for contract in self.catalog.list(app):
                spec = registry[contract.name]
                properties = contract.params_schema.get("properties", {})
                enums = [
                    name for name, item in properties.items() if "enum" in item
                ]
                booleans = [
                    name
                    for name, item in properties.items()
                    if item.get("type") == "boolean"
                ]
                for name in enums:
                    params = self.parameters(contract, name)
                    for state in (True, False):
                        for flag in booleans:
                            params[flag] = state
                        with self.subTest(app=app, rule=contract.name, param=name, state=state):
                            rule = RuleDefinition(
                                contract.name,
                                params,
                                id="test",
                                error_message="test",
                            )
                            try:
                                verdict = spec.evaluate(document, rule, None)
                            except self.PARSE_REJECTIONS:
                                continue
                            self.assertFalse(
                                verdict,
                                f"{contract.name} passed with {name}={UNREADABLE!r}",
                            )
                        checked += 1
        self.assertGreater(checked, 500)


if __name__ == "__main__":
    unittest.main()
