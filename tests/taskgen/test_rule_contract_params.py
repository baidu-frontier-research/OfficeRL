from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import RULE_REGISTRIES_BY_APP
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.schema import validate_json_instance

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
PPT_NAMESPACES = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'


def relationships(*entries: tuple[str, str, str]) -> str:
    body = "".join(
        f'<Relationship Id="{identifier}" Type="{R}/{kind}" Target="{target}"/>' for identifier, kind, target in entries
    )
    return f'<Relationships xmlns="{RELATIONSHIPS}">{body}</Relationships>'


def deck_parts(paragraph: str) -> dict[str, str]:
    """A one-slide deck whose one text box holds ``paragraph``."""
    return {
        "ppt/presentation.xml": (
            f"<p:presentation {PPT_NAMESPACES}>"
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>'
            '<p:sldSz cx="12192000" cy="6858000"/></p:presentation>'
        ),
        "ppt/_rels/presentation.xml.rels": relationships(("rId1", "slide", "slides/slide1.xml")),
        "ppt/slides/slide1.xml": (
            f"<p:sld {PPT_NAMESPACES}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>"
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Date"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f"<p:spPr/><p:txBody><a:bodyPr/>{paragraph}</p:txBody></p:sp>"
            "</p:spTree></p:cSld></p:sld>"
        ),
    }


def workbook_parts(shape_properties: str) -> dict[str, str]:
    """A workbook whose one worksheet draws one shape with ``shape_properties``."""
    return {
        "xl/workbook.xml": (
            f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
            '<sheet name="Plan" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": relationships(("rId1", "worksheet", "worksheets/sheet1.xml")),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>'
        ),
        "xl/worksheets/_rels/sheet1.xml.rels": relationships(("rIdDrawing", "drawing", "../drawings/drawing1.xml")),
        "xl/drawings/drawing1.xml": (
            f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"><xdr:twoCellAnchor>'
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Panel"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f"<xdr:spPr>{shape_properties}</xdr:spPr></xdr:sp>"
            "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"
        ),
    }


class RuleContractParamsCase(unittest.TestCase):
    """A contract states the parameters its scorer reads, with the scorer's own values and defaults."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.catalog = load_rule_contract_catalog()

    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def package(self, parts: dict[str, str], suffix: str) -> Path:
        self._count += 1
        path = self.root / f"package{self._count}{suffix}"
        with zipfile.ZipFile(path, "w") as archive:
            for name, body in parts.items():
                archive.writestr(name, body)
        return path

    def score(self, app: str, name: str, path: Path, **params: object) -> bool:
        errors = validate_json_instance(params, self.catalog.get(app, name).params_schema)
        self.assertEqual(errors, [], f"{name} rejects {params}")
        spec = RULE_REGISTRIES_BY_APP[app][name]
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(OpenXmlPackage(path), rule, None)


class SlideDateOrderTests(RuleContractParamsCase):
    def property(self) -> dict:
        schema = self.catalog.get("PPT", "ppt_slide_shows_date").params_schema
        return schema["properties"]["date_order"]

    def test_the_contract_offers_the_orders_the_scorer_reads(self) -> None:
        self.assertEqual(self.property()["enum"], ["year_month_day", "any"])
        schema = self.catalog.get("PPT", "ppt_slide_shows_date").params_schema
        self.assertTrue(validate_json_instance({"slide": 1, "date_order": "day_month_year"}, schema))

    def test_the_stated_default_is_the_order_the_scorer_assumes(self) -> None:
        month_first = self.package(deck_parts("<a:p><a:r><a:t>9/28/2026</a:t></a:r></a:p>"), ".pptx")
        default = self.property()["default"]
        self.assertFalse(self.score("PPT", "ppt_slide_shows_date", month_first, slide=1))
        self.assertFalse(self.score("PPT", "ppt_slide_shows_date", month_first, slide=1, date_order=default))
        self.assertTrue(self.score("PPT", "ppt_slide_shows_date", month_first, slide=1, date_order="any"))


if __name__ == "__main__":
    unittest.main()
