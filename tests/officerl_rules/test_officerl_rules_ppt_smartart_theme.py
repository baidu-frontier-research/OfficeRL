from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.ppt_rules import smartart_theme


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:dgm="{DGM}" xmlns:r="{R}"'


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{R}/{kind}" Target="{target}"/>'


def relationships(*entries: str) -> str:
    return f'<Relationships xmlns="{PKG_R}">{"".join(entries)}</Relationships>'


class SmartArtThemeCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        path = Path(self._temporary.name) / "structural.pptx"
        slide_shape = (
            '<p:sp><p:nvSpPr><p:cNvPr id="9" name="Unrelated glow"/>'
            '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:effectLst><a:glow rad="10"/></a:effectLst></p:spPr>'
            '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>WrongStyle</a:t>'
            '</a:r></a:p></p:txBody></p:sp>'
        )
        slide_one = (
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent2">'
            '<a:lumMod val="70000"/><a:lumOff val="10000"/>'
            '<a:alpha val="80000"/></a:schemeClr></a:solidFill></p:bgPr></p:bg>'
            f'<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{slide_shape}'
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="Diagram"/>'
            '</p:nvGraphicFramePr><a:graphic><a:graphicData uri="diagram">'
            '<dgm:relIds r:dm="rIdData" r:lo="rIdLayout" '
            'r:qs="rIdQuick" r:cs="rIdColors"/>'
            '</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld>'
        )
        slide_two = '<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>'
        layout = (
            '<p:cSld name="Title and Content"><p:bg><p:bgPr><a:gradFill/>'
            '</p:bgPr></p:bg><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Footer prompt"/>'
            '<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>'
            '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>Research Archive</a:t>'
            '</a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>'
        )
        master = (
            '<p:cSld><p:bg><p:bgPr><a:pattFill/></p:bgPr></p:bg>'
            '<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="1" r:id="rIdLayout"/>'
            '</p:sldLayoutIdLst><p:txStyles><p:titleStyle>'
            '<a:lvl1pPr><a:buFont typeface="Arial"/><a:buNone/></a:lvl1pPr>'
            '</p:titleStyle>'
            '<p:bodyStyle><a:lvl1pPr algn="ctr"><a:buChar char="•"/>'
            '<a:defRPr sz="1800"><a:latin typeface="Aptos"/>'
            '<a:ea typeface="Microsoft YaHei"/><a:cs typeface="Noto Sans"/>'
            '</a:defRPr></a:lvl1pPr>'
            '</p:bodyStyle><p:otherStyle><a:lvl1pPr><a:buClr><a:srgbClr '
            'val="000000"/></a:buClr><a:buSzPct val="100000"/><a:buNone/>'
            '</a:lvl1pPr></p:otherStyle></p:txStyles>'
        )
        diagram_data = (
            '<dgm:ptLst><dgm:pt modelId="doc" type="doc"/>'
            '<dgm:pt modelId="a" type="node"><dgm:t><a:txBody><a:bodyPr vert="vert"/>'
            '<a:p><a:r><a:rPr><a:latin typeface="Aptos"/>'
            '<a:ea typeface="Microsoft YaHei"/><a:cs typeface="Noto Sans"/>'
            '</a:rPr><a:t>Alpha</a:t></a:r>'
            '</a:p></a:txBody></dgm:t></dgm:pt>'
            '<dgm:pt modelId="b" type="asst"><dgm:t><a:txBody><a:bodyPr/>'
            '<a:p><a:r><a:rPr/><a:t>Beta</a:t></a:r></a:p>'
            '</a:txBody></dgm:t></dgm:pt>'
            '<dgm:pt modelId="c" type="node"><dgm:t><a:txBody><a:bodyPr/>'
            '<a:p><a:r><a:rPr/><a:t>Gamma</a:t></a:r></a:p>'
            '</a:txBody></dgm:t></dgm:pt></dgm:ptLst>'
            '<dgm:cxnLst><dgm:cxn modelId="x" srcId="a" destId="b"/>'
            '</dgm:cxnLst>'
        )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="1" '
                'r:id="rIdMaster"/></p:sldMasterIdLst><p:sldIdLst>'
                '<p:sldId id="256" r:id="rIdSlide1"/>'
                '<p:sldId id="257" r:id="rIdSlide2"/>'
                '</p:sldIdLst></p:presentation>',
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                    relationship("rIdSlide1", "slide", "slides/slide1.xml"),
                    relationship("rIdSlide2", "slide", "slides/slide2.xml"),
                ),
            )
            archive.writestr("ppt/slides/slide1.xml", f'<p:sld {NS}>{slide_one}</p:sld>')
            archive.writestr("ppt/slides/slide2.xml", f'<p:sld {NS}>{slide_two}</p:sld>')
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(
                    relationship("rIdApplied", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    relationship("rIdData", "diagramData", "../diagrams/data1.xml"),
                    relationship("rIdLayout", "diagramLayout", "../diagrams/layout1.xml"),
                    relationship("rIdQuick", "diagramQuickStyle", "../diagrams/quickStyle1.xml"),
                    relationship("rIdColors", "diagramColors", "../diagrams/colors1.xml"),
                ),
            )
            archive.writestr(
                "ppt/slides/_rels/slide2.xml.rels",
                relationships(
                    relationship("rIdApplied", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    relationship("rIdOrphanData", "diagramData", "../diagrams/data1.xml"),
                ),
            )
            archive.writestr("ppt/slideLayouts/slideLayout1.xml", f'<p:sldLayout {NS}>{layout}</p:sldLayout>')
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")
                ),
            )
            archive.writestr("ppt/slideMasters/slideMaster1.xml", f'<p:sldMaster {NS}>{master}</p:sldMaster>')
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    relationship("rIdTheme", "theme", "../theme/theme1.xml"),
                ),
            )
            archive.writestr(
                "ppt/theme/theme1.xml",
                f'<a:theme {NS} name="Facet"><a:themeElements>'
                '<a:fontScheme name="Facet Fonts"><a:majorFont/><a:minorFont/>'
                '</a:fontScheme></a:themeElements></a:theme>',
            )
            archive.writestr(
                "ppt/notesMasters/notesMaster1.xml",
                f'<p:notesMaster {NS}><p:cSld/></p:notesMaster>',
            )
            archive.writestr(
                "ppt/notesMasters/_rels/notesMaster1.xml.rels",
                relationships(
                    relationship("rIdTheme", "theme", "../theme/theme12.xml")
                ),
            )
            archive.writestr(
                "ppt/theme/theme12.xml",
                f'<a:theme {NS} name="Notes"><a:themeElements>'
                '<a:fontScheme name="Notes Fonts"><a:majorFont/><a:minorFont/>'
                '</a:fontScheme></a:themeElements></a:theme>',
            )
            archive.writestr("ppt/diagrams/data1.xml", f'<dgm:dataModel {NS}>{diagram_data}</dgm:dataModel>')
            archive.writestr(
                "ppt/diagrams/layout1.xml",
                f'<dgm:layoutDef {NS} uniqueId="urn:layout/radial">'
                '<dgm:catLst><dgm:cat type="hierarchy"/></dgm:catLst>'
                '<dgm:layoutNode><dgm:shape type="roundRect"/>'
                '<dgm:shape type="roundRect"/><dgm:shape type="rect"/>'
                '</dgm:layoutNode></dgm:layoutDef>',
            )
            archive.writestr(
                "ppt/diagrams/quickStyle1.xml",
                f'<dgm:styleDef {NS} uniqueId="urn:quick/polished">'
                '<dgm:catLst><dgm:cat type="3D"/></dgm:catLst>'
                '<dgm:style><a:effectLst><a:bevelT/></a:effectLst></dgm:style>'
                '</dgm:styleDef>',
            )
            archive.writestr(
                "ppt/diagrams/colors1.xml",
                f'<dgm:colorsDef {NS} uniqueId="urn:colors/colorful">'
                '<dgm:catLst><dgm:cat type="accent"/></dgm:catLst>'
                '<dgm:styleLbl><a:schemeClr val="accent1"/></dgm:styleLbl>'
                '</dgm:colorsDef>',
            )
        self.doc = OpenXmlPackage(path)

    def check(self, name: str, **params: object) -> bool:
        spec = next(spec for spec in smartart_theme.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(self.doc, rule, SeedContext(self.doc))


class SmartArtStructureTests(SmartArtThemeCase):
    def test_parts_and_names_are_relationship_bound(self) -> None:
        self.assertTrue(self.check("ppt_smartart_exists", slide=1))
        self.assertTrue(self.check("ppt_smartart_exists", slide=2, expected_present=False))
        self.assertTrue(self.check("ppt_smartart_layout_name", slide=1, expected_name="radial"))

    def test_point_properties_stay_on_the_selected_point(self) -> None:
        self.assertTrue(self.check("ppt_smartart_node_type", slide=1, point_text="Beta", expected_type="assistant"))
        self.assertFalse(self.check("ppt_smartart_node_type", slide=1, point_text="Alpha", expected_type="assistant"))

    def test_connection_requires_the_two_point_ids_as_endpoints(self) -> None:
        self.assertTrue(self.check("ppt_smartart_point_connection", slide=1, first_point_text="Alpha", second_point_text="Beta"))
        self.assertFalse(self.check("ppt_smartart_point_connection", slide=1, first_point_text="Alpha", second_point_text="Gamma"))

    def test_effect_and_counts_use_their_own_diagram_parts(self) -> None:
        self.assertTrue(self.check("ppt_smartart_point_count", slide=1, expected_count=3))


class ThemeLayoutTests(SmartArtThemeCase):

    def test_layout_master_and_theme_relationships_are_structural(self) -> None:
        self.assertTrue(self.check("ppt_slide_layout_count", expected_count=1))
        self.assertTrue(self.check("ppt_master_count", expected_count=1))
        self.assertTrue(self.check("ppt_master_has_layout", master_index=1, expected_layout="Title and Content"))
        self.assertTrue(self.check("ppt_slide_master_layout_count", slide=1, expected_count=1))
        self.assertTrue(self.check("ppt_slide_master_has_layout", slide=1, expected_layout="Title and Content"))

    def test_layout_shape_text_binds_name_and_text_to_one_shape(self) -> None:
        self.assertTrue(self.check("ppt_layout_shape_text", slide=1, layout_name="Title and Content", shape_name="Footer prompt", expected_text="Archive"))
        self.assertFalse(self.check("ppt_layout_shape_text", slide=1, layout_name="Title and Content", shape_name="Missing", expected_text="Archive"))

    def test_a_layout_name_is_matched_whole(self) -> None:
        self.assertTrue(
            self.check("ppt_master_has_layout", master_index=1, expected_layout="Title Slide", expected_present=False)
        )


    def test_backgrounds_do_not_scan_other_parts(self) -> None:
        self.assertTrue(self.check("ppt_slide_background_present", slide=1))
        self.assertTrue(self.check("ppt_slide_background_solid_fill", slide=1, expected_opacity_percent=80))
        self.assertFalse(self.check("ppt_slide_background_solid_fill", slide=1, expected_opacity_percent=79.999))
        # The fill is accent2 darkened and lightened, which is not the accent2 swatch.
        self.assertFalse(self.check("ppt_slide_background_solid_fill", slide=1, expected_color="accent2"))
        self.assertTrue(self.check("ppt_slide_background_scheme_color", slide=1, expected_scheme_color="accent2", expected_lum_mod_percent=70, expected_lum_off_percent=10))
        self.assertFalse(self.check("ppt_slide_background_scheme_color", slide=1, expected_scheme_color="accent2", expected_lum_mod_percent=69.999, expected_lum_off_percent=10))
        self.assertTrue(self.check("ppt_master_background_fill", master_index=1, fill_kind="pattern"))
        self.assertTrue(self.check("ppt_slide_layout_background_fill", slide=1, expected_layout="Title and Content", fill_kind="gradient"))
        self.assertFalse(self.check("ppt_slide_background_solid_fill", slide=2, expected_color="accent2"))
        self.assertFalse(self.check("ppt_slide_background_solid_fill", slide=1))
        self.assertFalse(self.check("ppt_slide_background_solid_fill"))
        # Slide 2 states no background, so the deck as a whole is not filled.
        self.assertFalse(self.check("ppt_slide_background_solid_fill", expected_opacity_percent=80))

    def test_master_text_style_is_bound_to_area_level_and_script(self) -> None:
        self.assertTrue(self.check("ppt_master_text_style_level_font", master_index=1, text_style_area="body", paragraph_level=1, font_script="east_asian", expected_font="Microsoft YaHei"))
        self.assertTrue(self.check("ppt_master_text_style_level_font", master_index=1, text_style_area="body", paragraph_level=1, font_script="complex_script", expected_font="Noto Sans"))
        self.assertFalse(self.check("ppt_master_text_style_level_font", master_index=1, text_style_area="title", paragraph_level=1, font_script="east_asian", expected_font="Microsoft YaHei"))
        self.assertFalse(self.check("ppt_master_text_style_level_font", master_index=1, text_style_area="body", paragraph_level=1, font_script="ascii", expected_font="Microsoft YaHei"))
        self.assertTrue(self.check("ppt_master_text_style_level_font_size", master_index=1, text_style_area="body", paragraph_level=1, expected_size_points=18))
        self.assertTrue(self.check("ppt_master_text_style_level_alignment", master_index=1, text_style_area="body", paragraph_level=1, expected_alignment="center"))
        self.assertTrue(self.check("ppt_master_text_style_level_bullet", master_index=1, text_style_area="body", paragraph_level=1, bullet_kind="character"))
        for area in ("title", "other"):
            with self.subTest(area=area):
                self.assertTrue(self.check("ppt_master_text_style_level_bullet", master_index=1, text_style_area=area, paragraph_level=1, expected_present=False))
                self.assertFalse(self.check("ppt_master_text_style_level_bullet", master_index=1, text_style_area=area, paragraph_level=1, expected_present=True))


class SmartArtThemeContractTests(unittest.TestCase):
    def test_contract_fragments_are_small_and_match_live_rules(self) -> None:
        from jsonschema import Draft202012Validator

        root = Path(__file__).resolve().parents[2]
        schema = json.loads((root / "taskgen/core/rule_contracts/catalog.schema.json").read_text())
        validator = Draft202012Validator(schema)
        names: list[str] = []
        contracts: dict[str, dict[str, object]] = {}
        for filename in (
            "smartart_structure.json",
            "theme_layout.json",
            "slide_background.json",
            "master_text_styles.json",
        ):
            data = json.loads((root / "taskgen/core/rule_contracts/contracts/ppt" / filename).read_text())
            self.assertEqual(list(validator.iter_errors(data)), [])
            for contract in data["contracts"]:
                names.append(contract["name"])
                contracts[contract["name"]] = contract
                self.assertLessEqual(len(contract["params_schema"]["properties"]), 5)
        # theme_layout also holds the theme colour scheme rule, which text_slide implements, and
        # the rule giving a slide a layout sits with the other slide operations in deck_structure.
        self.assertEqual(
            set(names) - {"ppt_theme_color_scheme"},
            {spec.name for spec in smartart_theme.RULE_SPECS} - {"ppt_slide_uses_layout"},
        )
        self.assertEqual(len(names), 26)
        background_schema = contracts["ppt_slide_background_solid_fill"]["params_schema"]
        background_validator = Draft202012Validator(background_schema)
        self.assertTrue(list(background_validator.iter_errors({})))
        self.assertTrue(list(background_validator.iter_errors({"slide": 1})))
        self.assertEqual(
            list(background_validator.iter_errors({"expected_color": "accent2"})),
            [],
        )

class MasterPartAndHeaderFooterTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def deck(
        self,
        *,
        master_hf: str = "",
        layout_hf: str = "",
        second_layout_hf: str | None = None,
        slide_placeholders: tuple[tuple[str, ...], ...] = (),
        notes_master: bool = False,
        handout_master: bool = False,
        notes_page: bool = False,
    ) -> OpenXmlPackage:
        """A deck whose masters state whatever the test needs.

        Each layout is applied by a slide of its own, so both are in use.
        ``slide_placeholders`` lists the placeholder kinds each slide carries.
        ``notes_page`` gives the first slide a notes page drawn from the
        notes master.
        """
        self._count += 1
        path = self.root / f"deck{self._count}.pptx"
        empty_tree = "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
        with zipfile.ZipFile(path, "w") as archive:
            layouts = [layout_hf] + ([] if second_layout_hf is None else [second_layout_hf])
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {NS}><p:sldIdLst>"
                + "".join(f'<p:sldId id="{256 + index}" r:id="rId{index}"/>' for index in range(1, len(layouts) + 1))
                + "</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    *(
                        relationship(f"rId{index}", "slide", f"slides/slide{index}.xml")
                        for index in range(1, len(layouts) + 1)
                    )
                ),
            )
            for index, hf in enumerate(layouts, start=1):
                kinds = slide_placeholders[index - 1] if index <= len(slide_placeholders) else ()
                placeholders = "".join(
                    f'<p:sp><p:nvSpPr><p:cNvPr id="{number}" name="{kind}"/><p:cNvSpPr/>'
                    f'<p:nvPr><p:ph type="{kind}"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
                    for number, kind in enumerate(kinds, start=2)
                )
                archive.writestr(
                    f"ppt/slides/slide{index}.xml",
                    f"<p:sld {NS}>{empty_tree.replace('</p:spTree>', placeholders + '</p:spTree>')}</p:sld>",
                )
                notes = (
                    relationship("rIdNotes", "notesSlide", "../notesSlides/notesSlide1.xml")
                    if notes_page and index == 1
                    else ""
                )
                archive.writestr(
                    f"ppt/slides/_rels/slide{index}.xml.rels",
                    relationships(
                        relationship("rIdLayout", "slideLayout", f"../slideLayouts/slideLayout{index}.xml"),
                        notes,
                    ),
                )
                archive.writestr(
                    f"ppt/slideLayouts/slideLayout{index}.xml",
                    f"<p:sldLayout {NS}>{empty_tree}{hf}</p:sldLayout>",
                )
                archive.writestr(
                    f"ppt/slideLayouts/_rels/slideLayout{index}.xml.rels",
                    relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
                )
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f"<p:sldMaster {NS}>{empty_tree}{master_hf}</p:sldMaster>",
            )
            if notes_master:
                archive.writestr(
                    "ppt/notesMasters/notesMaster1.xml",
                    f"<p:notesMaster {NS}>{empty_tree}</p:notesMaster>",
                )
            if handout_master:
                archive.writestr(
                    "ppt/handoutMasters/handoutMaster1.xml",
                    f"<p:handoutMaster {NS}>{empty_tree}</p:handoutMaster>",
                )
            if notes_page:
                archive.writestr(
                    "ppt/notesSlides/notesSlide1.xml", f"<p:notes {NS}>{empty_tree}</p:notes>"
                )
                archive.writestr(
                    "ppt/notesSlides/_rels/notesSlide1.xml.rels",
                    relationships(
                        relationship("rIdMaster", "notesMaster", "../notesMasters/notesMaster1.xml"),
                        relationship("rIdSlide", "slide", "../slides/slide1.xml"),
                    ),
                )
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(
            spec for spec in smartart_theme.RULE_SPECS if spec.name == name
        )
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)

    def test_a_field_is_shown_on_the_slides_carrying_its_placeholder(self) -> None:
        doc = self.deck(second_layout_hf="", slide_placeholders=(("sldNum", "ftr"), ("sldNum", "ftr")))
        self.assertTrue(self.check(doc, "ppt_header_footer_option", field="slide_number"))
        self.assertTrue(self.check(doc, "ppt_header_footer_option", field="footer"))
        self.assertTrue(
            self.check(doc, "ppt_header_footer_option", field="date_time", expected_shown=False)
        )
        self.assertFalse(self.check(doc, "ppt_header_footer_option", field="date_time"))

    def test_hf_alone_neither_shows_nor_hides_a_field(self) -> None:
        # p:hf only remembers the dialog's choice for slides added later, and
        # LibreOffice drops it on save: what the slides carry is what shows.
        for master_hf in ("", '<p:hf hdr="0"/>'):
            with self.subTest(master_hf=master_hf):
                doc = self.deck(master_hf=master_hf)
                self.assertFalse(self.check(doc, "ppt_header_footer_option", field="slide_number"))
                self.assertTrue(
                    self.check(doc, "ppt_header_footer_option", field="slide_number", expected_shown=False)
                )
        doc = self.deck(master_hf='<p:hf sldNum="0"/>', slide_placeholders=(("sldNum",),))
        self.assertTrue(self.check(doc, "ppt_header_footer_option", field="slide_number"))

    def test_a_field_the_slides_of_one_layout_lack_is_still_shown_by_the_others(self) -> None:
        doc = self.deck(second_layout_hf="", slide_placeholders=(("sldNum",), ()))
        for part in ("layout", "master"):
            for expected in (True, False):
                with self.subTest(part=part, expected_shown=expected):
                    self.assertFalse(
                        self.check(
                            doc,
                            "ppt_header_footer_option",
                            part=part,
                            field="slide_number",
                            expected_shown=expected,
                        )
                    )

    def test_a_layout_no_slide_uses_is_not_asked_about(self) -> None:
        doc = self.deck(slide_placeholders=(("sldNum",),))
        with zipfile.ZipFile(doc.filename, "a") as archive:
            archive.writestr(
                "ppt/slideLayouts/slideLayout9.xml",
                f'<p:sldLayout {NS}><p:cSld/><p:hf sldNum="0"/></p:sldLayout>',
            )
        doc = OpenXmlPackage(doc.filename)
        self.assertTrue(
            self.check(doc, "ppt_header_footer_option", part="layout", field="slide_number", expected_shown=True)
        )

    def test_a_placeholder_shows_its_field_only_when_it_prints_something(self) -> None:
        def with_body(kind: str, body: str) -> OpenXmlPackage:
            doc = self.deck(slide_placeholders=((kind,),))
            source = Path(doc.filename)
            doc.close()
            rewritten = source.with_name(f"body{self._count}.pptx")
            with zipfile.ZipFile(source) as original, zipfile.ZipFile(rewritten, "w") as archive:
                for item in original.infolist():
                    data = original.read(item.filename)
                    if item.filename == "ppt/slides/slide1.xml":
                        data = data.replace(b"<p:spPr/></p:sp>", f"<p:spPr/>{body}</p:sp>".encode())
                    archive.writestr(item, data)
            result = OpenXmlPackage(rewritten)
            self.addCleanup(result.close)
            return result

        field = {"sldNum": ("slide_number", "slidenum"), "dt": ("date_time", "datetime1"), "ftr": ("footer", "")}
        for kind, (name, field_type) in field.items():
            cases = [
                ("<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>", False),
                ("<p:txBody><a:bodyPr/><a:p><a:r><a:t> </a:t></a:r></a:p></p:txBody>", False),
                ("<p:txBody><a:bodyPr/><a:p><a:r><a:t>Contoso</a:t></a:r></a:p></p:txBody>", True),
            ]
            if field_type:
                cases.append(
                    (f'<p:txBody><a:bodyPr/><a:p><a:fld id="{{1}}" type="{field_type}"/></a:p></p:txBody>', True)
                )
            for body, shown in cases:
                with self.subTest(field=name, body=body):
                    doc = with_body(kind, body)
                    self.assertIs(self.check(doc, "ppt_header_footer_option", field=name), shown)
                    self.assertIs(
                        self.check(doc, "ppt_header_footer_option", field=name, expected_shown=False), not shown
                    )

    def test_an_unknown_field_or_part_fails_both_ways(self) -> None:
        doc = self.deck(slide_placeholders=(("sldNum", "dt", "ftr"),))
        for params in ({"field": "header"}, {"field": "slide_number", "part": "notes"}):
            for expected in (True, False):
                with self.subTest(expected_shown=expected, **params):
                    self.assertFalse(
                        self.check(doc, "ppt_header_footer_option", expected_shown=expected, **params)
                    )


EMPTY_TREE = "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree>"
THEME = (
    '<a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1>'
    '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2>'
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
    "</a:clrScheme>"
    '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>'
    '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    "</a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst>"
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>'
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>'
    '<a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="60000"/></a:schemeClr></a:gs></a:gsLst>'
    "</a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements>"
)
COLOR_MAP = (
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
)


class EquivalentEncodingCase(unittest.TestCase):
    """Decks built from parts the way Office writes them, one variation at a time."""

    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def deck(
        self,
        *,
        slide_background: str = "",
        slide_tree: str = EMPTY_TREE,
        slide_extra: str = "",
        layout_name: str = "Title and Content",
        layout_type: str = "",
        layout_background: str = "",
        master_background: str = "",
        master_extra: str = "",
        master_theme: bool = True,
        diagrams: dict[str, str] | None = None,
        files: dict[str, str] | None = None,
    ) -> OpenXmlPackage:
        self._count += 1
        path = self.root / f"deck{self._count}.pptx"
        slide_background = f"<p:bg>{slide_background}</p:bg>" if slide_background else ""
        master_background = f"<p:bg>{master_background}</p:bg>" if master_background else ""
        layout_background = f"<p:bg>{layout_background}</p:bg>" if layout_background else ""
        typed = f' type="{layout_type}"' if layout_type else ""
        diagram_rels = [
            relationship(f"rId{kind}", kind, f"../diagrams/{kind}.xml") for kind in (diagrams or {})
        ]
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/>'
                '</p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst></p:presentation>',
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                    relationship("rIdSlide", "slide", "slides/slide1.xml"),
                ),
            )
            archive.writestr(
                "ppt/slides/slide1.xml",
                f"<p:sld {NS}><p:cSld>{slide_background}{slide_tree}</p:cSld>{slide_extra}</p:sld>",
            )
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"), *diagram_rels
                ),
            )
            archive.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f'<p:sldLayout {NS}{typed}><p:cSld name="{layout_name}">{layout_background}{EMPTY_TREE}'
                "</p:cSld></p:sldLayout>",
            )
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
            )
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f"<p:sldMaster {NS}><p:cSld>{master_background}{EMPTY_TREE}</p:cSld>{COLOR_MAP}"
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout"/></p:sldLayoutIdLst>'
                f"{master_extra}</p:sldMaster>",
            )
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    relationship("rIdTheme", "theme", "../theme/theme1.xml") if master_theme else "",
                ),
            )
            archive.writestr("ppt/theme/theme1.xml", f'<a:theme {NS} name="Office Theme">{THEME}</a:theme>')
            for kind, body in (diagrams or {}).items():
                archive.writestr(f"ppt/diagrams/{kind}.xml", body)
            for name, body in (files or {}).items():
                archive.writestr(name, body)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in smartart_theme.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


def diagram_frame() -> str:
    return (
        "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr>"
        '<p:cNvPr id="4" name="Diagram"/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="diagram">'
        '<dgm:relIds r:dm="rIddiagramData" r:qs="rIddiagramQuickStyle" r:cs="rIddiagramColors" '
        'r:lo="rIddiagramLayout"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree>'
    )


OFFICE_LAYOUT_ALGORITHMS = {"layout/process1": "lin", "layout/orgChart1": "hierRoot", "layout/hierarchy1": "hierRoot",
                            "layout/cycle2": "cycle"}
"""The ``dgm:alg`` each Office layout a test names arranges its shapes with."""


def office_definition(tag: str, unique_id: str, title: str = "", algorithm: str = "") -> str:
    """A definition part under Office's identifier; a layout's root node states the algorithm that
    layout arranges its shapes with (:data:`OFFICE_LAYOUT_ALGORITHMS`) unless ``algorithm`` names another."""
    algorithm = algorithm or OFFICE_LAYOUT_ALGORITHMS.get(unique_id, "")
    nodes = f'<dgm:layoutNode name="diagram"><dgm:alg type="{algorithm}"/></dgm:layoutNode>' if algorithm else ""
    return (
        f'<dgm:{tag} {NS} uniqueId="urn:microsoft.com/office/officeart/2005/8/{unique_id}">'
        f'<dgm:title val="{title}"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple"/></dgm:catLst>'
        f"{nodes}</dgm:{tag}>"
    )


def data_model(points: str) -> str:
    return f'<dgm:dataModel {NS}><dgm:ptLst><dgm:pt modelId="0" type="doc"/>{points}</dgm:ptLst></dgm:dataModel>'


def node(model_id: str, text: str = "", *, body: str = "<a:bodyPr/>", runs: str = "") -> str:
    runs = runs or f"<a:r><a:rPr/><a:t>{text}</a:t></a:r>"
    return f'<dgm:pt modelId="{model_id}"><dgm:t>{body}<a:p>{runs}</a:p></dgm:t></dgm:pt>'


class SmartArtEncodingTests(EquivalentEncodingCase):
    def smartart(self, **parts: str) -> OpenXmlPackage:
        return self.deck(slide_tree=diagram_frame(), diagrams=parts)


    def test_a_gallery_name_is_the_office_definition_it_names(self) -> None:
        doc = self.smartart(
            diagramQuickStyle=office_definition("styleDef", "quickstyle/simple1"),
            diagramColors=office_definition("colorsDef", "colors/accent1_2"),
            diagramLayout=office_definition("layoutDef", "layout/process1"),
        )
        self.assertTrue(self.check(doc, "ppt_smartart_layout_name", slide=1, expected_name="Basic Process"))

    def test_a_category_spelled_as_a_gallery_name_is_not_that_layout(self) -> None:
        org_chart = office_definition("layoutDef", "layout/orgChart1").replace(
            '<dgm:cat type="simple"/>', '<dgm:cat type="hierarchy" pri="1000"/>'
        )
        doc = self.smartart(diagramLayout=org_chart)
        self.assertFalse(self.check(doc, "ppt_smartart_layout_name", slide=1, expected_name="Hierarchy"))
        self.assertTrue(
            self.check(doc, "ppt_smartart_layout_name", slide=1, expected_name="Hierarchy", comparison="not_equals")
        )
        self.assertTrue(self.check(doc, "ppt_smartart_layout_name", slide=1, expected_name="Organization Chart"))
        hierarchy = self.smartart(
            diagramLayout=office_definition("layoutDef", "layout/hierarchy1").replace(
                '<dgm:cat type="simple"/>', '<dgm:cat type="hierarchy" pri="1000"/>'
            )
        )
        self.assertTrue(self.check(hierarchy, "ppt_smartart_layout_name", slide=1, expected_name="Hierarchy"))


    def test_a_layout_is_what_it_draws_not_what_it_is_called(self) -> None:
        """A cycle's definition relabelled -- Basic Process's identifier, an identifier of the author's
        own, a process category -- still arranges its shapes round a circle."""
        cycle = office_definition("layoutDef", "layout/cycle2").replace(
            '<dgm:cat type="simple"/>', '<dgm:cat type="cycle" pri="1000"/>'
        )
        office_id = "urn:microsoft.com/office/officeart/2005/8/layout/cycle2"
        relabelled = {
            "office identifier": cycle.replace(office_id, office_id.replace("cycle2", "process1")),
            "own identifier": cycle.replace(office_id, "process"),
            "own identifier, Office tail": cycle.replace(office_id, "urn:example.com/layout/process1"),
            "category": cycle.replace(office_id, "urn:example.com/layout/mine").replace(
                '<dgm:cat type="cycle" pri="1000"/>', '<dgm:cat type="process" pri="1000"/>'
            ),
        }
        for label, definition in relabelled.items():
            doc = self.smartart(diagramLayout=definition)
            for name in ("process", "process1", "Basic Process"):
                with self.subTest(label=label, name=name):
                    self.assertFalse(self.check(doc, "ppt_smartart_layout_name", slide=1, expected_name=name))
        self.assertTrue(self.check(self.smartart(diagramLayout=cycle), "ppt_smartart_layout_name", slide=1,
                                   expected_name="cycle"))
        # Its categories dropped, a cycle is still a cycle.
        unfiled = self.smartart(diagramLayout=relabelled["category"].replace('<dgm:cat type="process" pri="1000"/>', ""))
        self.assertFalse(self.check(unfiled, "ppt_smartart_layout_name", slide=1, expected_name="cycle",
                                    comparison="not_equals"))
        self.assertTrue(self.check(unfiled, "ppt_smartart_layout_name", slide=1, expected_name="cycle"))
        # A layout of the author's own drawn in a row is a process when it says so.
        own = cycle.replace(office_id, "urn:example.com/layout/steps").replace(
            '<dgm:alg type="cycle"/>', '<dgm:alg type="lin"/>'
        ).replace('<dgm:cat type="cycle" pri="1000"/>', '<dgm:cat type="process" pri="1000"/>')
        self.assertTrue(self.check(self.smartart(diagramLayout=own), "ppt_smartart_layout_name", slide=1,
                                   expected_name="process"))

    def test_only_a_parent_connection_joins_two_nodes(self) -> None:
        nodes = node("1", "Plan") + node("2", "Build")
        for kind, joined in (("", True), (' type="parOf"', True), (' type="presOf"', False), (' type="presParOf"', False)):
            model = data_model(nodes).replace(
                "</dgm:ptLst>", f'</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="9"{kind} srcId="1" destId="2"/></dgm:cxnLst>'
            )
            with self.subTest(kind=kind):
                self.assertIs(
                    self.check(
                        self.smartart(diagramData=model), "ppt_smartart_point_connection", slide=1,
                        first_point_text="Plan", second_point_text="Build",
                    ),
                    joined,
                )

    def test_an_office_identifier_office_does_not_ship_answers_to_nothing(self) -> None:
        moderate = self.smartart(
            diagramQuickStyle=office_definition("styleDef", "quickstyle/moderate1").replace(
                '<dgm:cat type="simple"/>', '<dgm:cat type="moderate"/>'
            ),
            diagramColors=office_definition("colorsDef", "colors/colorful").replace(
                '<dgm:cat type="simple"/>', '<dgm:cat type="colorful"/>'
            ),
            diagramLayout=office_definition("layoutDef", "layout/basicProcess").replace(
                '<dgm:cat type="simple"/>', '<dgm:cat type="process"/>'
            ),
        )
        for name, expected in (
            ("ppt_smartart_layout_name", "process"),
            ("ppt_smartart_layout_name", "basicProcess"),
        ):
            for comparison in ("equals", "contains", "not_equals"):
                with self.subTest(name=name, expected=expected, comparison=comparison):
                    self.assertFalse(
                        self.check(moderate, name, slide=1, expected_name=expected, comparison=comparison)
                    )
        # A real identifier answers to the categories Office files it under, not to what the part claims.
        genuine = self.smartart(
            diagramQuickStyle=office_definition("styleDef", "quickstyle/simple4").replace(
                '<dgm:cat type="simple"/>', '<dgm:cat type="moderate"/>'
            ),
            diagramLayout=office_definition("layoutDef", "layout/process1"),
        )
        self.assertTrue(self.check(genuine, "ppt_smartart_layout_name", slide=1, expected_name="process"))
        self.assertFalse(self.check(genuine, "ppt_smartart_layout_name", slide=1, expected_name="simple"))


    def test_a_point_stating_no_type_is_a_node(self) -> None:
        points = "".join(node(str(index), f"Step {index}") for index in range(1, 6)) + "".join(
            f'<dgm:pt modelId="p{index}" type="parTrans"/><dgm:pt modelId="s{index}" type="sibTrans"/>'
            f'<dgm:pt modelId="r{index}" type="pres"/>'
            for index in range(1, 6)
        )
        doc = self.smartart(diagramData=data_model(points))
        self.assertTrue(self.check(doc, "ppt_smartart_point_count", slide=1, point_type="node", expected_count=5))
        self.assertTrue(self.check(doc, "ppt_smartart_point_count", slide=1, expected_count=5))
        self.assertFalse(self.check(doc, "ppt_smartart_point_count", slide=1, expected_count=20))
        self.assertTrue(
            self.check(doc, "ppt_smartart_node_type", slide=1, point_text="Step 2", expected_type="node")
        )


DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram"


def drawn_model(points: str) -> str:
    """A data model whose shapes Office cached in the drawing part ``rIddiagramDrawing`` names."""
    extension = (
        f'<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
        f'<dsp:dataModelExt xmlns:dsp="{DSP}" relId="rIddiagramDrawing" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>'
        "</a:ext></dgm:extLst>"
    )
    return data_model(points).replace("</dgm:dataModel>", f"{extension}</dgm:dataModel>")


def drawing(*texts: str) -> str:
    """The drawing part caching one shape per text, as LibreOffice draws a SmartArt graphic."""
    shapes = "".join(
        f'<dsp:sp modelId="{{S{index}}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>'
        f'<dsp:spPr/><dsp:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dsp:txBody></dsp:sp>'
        for index, text in enumerate(texts)
    )
    return f'<dsp:drawing xmlns:dsp="{DSP}" xmlns:a="{A}"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/>{shapes}</dsp:spTree></dsp:drawing>'


class SmartArtShownNodesTests(EquivalentEncodingCase):
    """A SmartArt rule reads the nodes PowerPoint and LibreOffice both show, and the nodes a task is about."""

    def smartart(self, **parts: str) -> OpenXmlPackage:
        return self.deck(slide_tree=diagram_frame(), diagrams=parts)

    def scored(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        from officerl_rules.engine import evaluate_rule

        rule = RuleDefinition(name, {"slide": 1, **params}, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def test_a_node_added_to_the_data_alone_is_counted_neither_way(self) -> None:
        steps = [f"Step {index}" for index in range(1, 5)]
        points = "".join(node(str(index), text) for index, text in enumerate(steps, start=1))
        stale = self.smartart(
            diagramData=drawn_model(points + node("5", "Linger")), diagramDrawing=drawing(*steps)
        )
        redrawn = self.smartart(
            diagramData=drawn_model(points + node("5", "Linger")), diagramDrawing=drawing(*steps, "Linger")
        )
        for count in (4, 5):
            with self.subTest(count=count):
                self.assertFalse(self.check(stale, "ppt_smartart_point_count", slide=1, expected_count=count))
        self.assertTrue(self.check(redrawn, "ppt_smartart_point_count", slide=1, expected_count=5))
        self.assertFalse(self.check(stale, "ppt_smartart_node_type", slide=1, point_text="Step 2", expected_type="node"))
        self.assertTrue(self.check(redrawn, "ppt_smartart_node_type", slide=1, point_text="Step 2", expected_type="node"))
        # A point type no SmartArt point has counts nothing, so no count is met.
        self.assertFalse(self.check(redrawn, "ppt_smartart_point_count", slide=1, point_type="manager", expected_count=0))
        self.assertTrue(self.check(redrawn, "ppt_smartart_point_count", slide=1, point_type="assistant", expected_count=0))

    def test_a_node_added_saying_the_text_of_another_settles_no_node(self) -> None:
        points = node("1", "Director") + node("2", "Deputy") + node("3", "Analyst")
        seed = self.smartart(diagramData=data_model(points))
        assistant = '<dgm:pt modelId="9" type="asst"><dgm:t><a:bodyPr/><a:p><a:r><a:rPr/><a:t>Deputy</a:t></a:r></a:p></dgm:t></dgm:pt>'
        decoy = self.smartart(diagramData=data_model(points + assistant))
        made = self.smartart(diagramData=data_model(points.replace('<dgm:pt modelId="2">', '<dgm:pt modelId="2" type="asst">')))
        asked = {"point_text": "Deputy", "expected_type": "assistant"}
        self.assertFalse(self.scored(decoy, seed, "ppt_smartart_node_type", **asked))
        self.assertTrue(self.scored(made, seed, "ppt_smartart_node_type", **asked))


class ThemeEncodingTests(EquivalentEncodingCase):
    def test_a_transparent_background_shows_the_white_beneath_it(self) -> None:
        def background(alpha: str) -> OpenXmlPackage:
            colour = f'<a:srgbClr val="1F4E79">{alpha}</a:srgbClr>'
            return self.deck(slide_background=f"<p:bgPr><a:solidFill>{colour}</a:solidFill><a:effectLst/></p:bgPr>")

        clear = background('<a:alpha val="0"/>')
        self.assertFalse(self.check(clear, "ppt_slide_background_color", slide=1, expected_color="#1F4E79"))
        self.assertTrue(self.check(clear, "ppt_slide_background_color", slide=1, expected_color="#FFFFFF"))
        self.assertFalse(self.check(clear, "ppt_slide_background_solid_fill", slide=1, expected_color="#1F4E79"))
        self.assertFalse(self.check(clear, "ppt_slide_background_fill", slide=1, fill_kind="solid",
                                    expected_colors=["#1F4E79"]))
        # Half see-through, it shows half way to white.
        half = background('<a:alpha val="50000"/>')
        self.assertTrue(self.check(half, "ppt_slide_background_color", slide=1, expected_color="#8FA7BC"))
        self.assertTrue(self.check(background(""), "ppt_slide_background_color", slide=1, expected_color="#1F4E79"))

    def test_a_master_background_libreoffice_moved_onto_its_layouts_is_still_the_masters(self) -> None:
        from officerl_rules.engine import evaluate_rule

        gradient = (
            '<p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="1F4E79"/></a:gs></a:gsLst></a:gradFill><a:effectLst/></p:bgPr>'
        )
        solid = '<p:bgPr><a:solidFill><a:srgbClr val="EAF4EC"/></a:solidFill><a:effectLst/></p:bgPr>'

        def scored(doc: OpenXmlPackage, seed: OpenXmlPackage, kind: str) -> bool:
            rule = RuleDefinition("ppt_master_background_fill", {"master_index": 1, "fill_kind": kind}, id="t", error_message="t")
            return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

        # The layout stated its own background in the seed and keeps it: the master's gradient, saved by
        # LibreOffice onto every layout but that one, leaves only it, which says nothing about the master.
        seed = self.deck(layout_background=solid)
        self.assertFalse(scored(self.deck(layout_background=solid), seed, "gradient"))
        self.assertTrue(scored(self.deck(layout_background=gradient), self.deck(), "gradient"))
        # A master and a layout stating no background paint none.
        bare = self.deck()
        self.assertTrue(scored(bare, bare, "none"))
        self.assertFalse(scored(bare, bare, "solid"))

    def test_a_background_style_reference_is_the_theme_fill_it_names(self) -> None:
        gradient = self.deck(master_background='<p:bgRef idx="1003"><a:schemeClr val="bg1"/></p:bgRef>')
        self.assertTrue(self.check(gradient, "ppt_master_background_fill", master_index=1, fill_kind="gradient"))
        self.assertFalse(self.check(gradient, "ppt_master_background_fill", master_index=1, fill_kind="solid"))
        styled = self.deck(slide_background='<p:bgRef idx="1001"><a:schemeClr val="accent1"/></p:bgRef>')
        self.assertTrue(self.check(styled, "ppt_slide_background_present", slide=1))
        self.assertTrue(self.check(styled, "ppt_slide_background_solid_fill", slide=1, expected_color="#4472C4"))
        self.assertTrue(self.check(styled, "ppt_slide_background_solid_fill", slide=1, expected_color="accent1"))
        self.assertFalse(self.check(styled, "ppt_slide_background_solid_fill", slide=1, expected_color="#FFFFFF"))
        # The hex accent 1 renders as, as LibreOffice writes the swatch back, answers to the slot.
        written_out = self.deck(slide_background='<p:bgPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:bgPr>')
        self.assertTrue(self.check(written_out, "ppt_slide_background_solid_fill", slide=1, expected_color="accent1"))
        self.assertFalse(self.check(written_out, "ppt_slide_background_solid_fill", slide=1, expected_color="accent2"))
        unresolved = self.deck(slide_background='<p:bgRef idx="1009"><a:schemeClr val="bg2"/></p:bgRef>')
        self.assertTrue(self.check(unresolved, "ppt_slide_background_present", slide=1))
        none = self.deck(slide_background='<p:bgRef idx="0"><a:schemeClr val="bg1"/></p:bgRef>')
        self.assertFalse(self.check(none, "ppt_slide_background_solid_fill", slide=1, expected_color="#FFFFFF"))

    def test_a_theme_colour_background_matches_the_hex_it_renders_as(self) -> None:
        doc = self.deck(
            slide_background='<p:bgPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:effectLst/></p:bgPr>'
        )
        self.assertTrue(self.check(doc, "ppt_slide_background_solid_fill", slide=1, expected_color="#4472C4"))
        self.assertFalse(self.check(doc, "ppt_slide_background_solid_fill", slide=1, expected_color="#ED7D31"))

    def test_a_scheme_background_answers_to_the_theme_slot_it_maps_to(self) -> None:
        for slot, theme_slot in (("tx1", "dk1"), ("bg1", "lt1")):
            with self.subTest(slot=slot):
                doc = self.deck(
                    slide_background=(
                        f'<p:bgPr><a:solidFill><a:schemeClr val="{slot}"/></a:solidFill><a:effectLst/></p:bgPr>'
                    )
                )
                for expected in (theme_slot, slot):
                    self.assertTrue(
                        self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color=expected)
                    )
                self.assertFalse(
                    self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color="accent1")
                )

    def test_a_theme_slot_background_answers_to_the_name_that_maps_to_it(self) -> None:
        doc = self.deck(
            slide_background='<p:bgPr><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:effectLst/></p:bgPr>'
        )
        for expected in ("tx1", "Text 1", "dk1"):
            with self.subTest(expected=expected):
                self.assertTrue(
                    self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color=expected)
                )
        self.assertFalse(self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color="bg1"))

    def test_a_slide_colour_map_override_redirects_the_background_slot(self) -> None:
        doc = self.deck(
            slide_background='<p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr>',
            slide_extra=(
                '<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1"'
                ' accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6"'
                ' hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'
            ),
        )
        self.assertTrue(self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color="dk1"))
        self.assertTrue(self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color="bg1"))
        self.assertFalse(self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color="lt1"))

    def test_a_theme_font_reference_is_the_font_the_theme_names(self) -> None:
        doc = self.deck(
            master_extra='<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr><a:latin typeface="+mj-lt"/>'
            "</a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles>"
        )
        for font, expected in (("Georgia", True), ("Calibri", False)):
            with self.subTest(expected_font=font):
                self.assertEqual(
                    self.check(
                        doc,
                        "ppt_master_text_style_level_font",
                        master_index=1,
                        text_style_area="title",
                        paragraph_level=1,
                        font_script="latin",
                        expected_font=font,
                    ),
                    expected,
                )

    def test_a_built_in_layout_is_its_type_not_its_name(self) -> None:
        localised = self.deck(layout_name="Titel und Inhalt", layout_type="obj")
        self.assertTrue(
            self.check(localised, "ppt_master_has_layout", master_index=1, expected_layout="Title and Content")
        )

    def test_a_master_offers_a_built_in_layout_under_its_name(self) -> None:
        master_rules = (
            ("ppt_master_has_layout", {"master_index": 1}),
            ("ppt_slide_master_has_layout", {"slide": 1}),
        )
        cases = (
            ("Evidence Board", "obj", "Title and Content", False),
            ("Cover", "title", "Title Slide", False),
            ("Two Content", "twoObj", "Comparison", False),
            ("Content with Caption", "objTx", "Picture with Caption", False),
            ("Title and Content", "obj", "Title and Content", True),
            ("1_Section Header", "secHead", "Section Header", True),
            ("标题和内容", "obj", "Title and Content", True),
            ("Titre et contenu", "obj", "titleAndContent", True),
            ("Title and Content", "cust", "Title and Content", True),
            ("Evidence Board", "cust", "Evidence Board", True),
        )
        for name, layout_type, expected, present in cases:
            doc = self.deck(layout_name=name, layout_type=layout_type)
            for rule, params in master_rules:
                with self.subTest(rule=rule, name=name, layout_type=layout_type, expected=expected):
                    self.assertIs(self.check(doc, rule, expected_layout=expected, **params), present)

    def test_masters_sharing_a_theme_have_no_count(self) -> None:
        # LibreOffice takes two masters on one theme part for one master and saves them as one.
        def two_masters(second_theme: str) -> OpenXmlPackage:
            master = f"<p:sldMaster {NS}><p:cSld>{EMPTY_TREE}</p:cSld>{COLOR_MAP}</p:sldMaster>"
            files = {
                "ppt/presentation.xml": (
                    f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/>'
                    '<p:sldMasterId id="2147483660" r:id="rIdMaster2"/></p:sldMasterIdLst>'
                    '<p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst></p:presentation>'
                ),
                "ppt/_rels/presentation.xml.rels": relationships(
                    relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                    relationship("rIdMaster2", "slideMaster", "slideMasters/slideMaster2.xml"),
                    relationship("rIdSlide", "slide", "slides/slide1.xml"),
                ),
                "ppt/slideMasters/slideMaster2.xml": master,
                "ppt/slideMasters/_rels/slideMaster2.xml.rels": relationships(
                    relationship("rIdTheme", "theme", f"../theme/{second_theme}")
                ),
                "ppt/theme/theme2.xml": f'<a:theme {NS} name="Second">{THEME}</a:theme>',
            }
            return self.deck(files=files)

        separate = two_masters("theme2.xml")
        self.assertTrue(self.check(separate, "ppt_master_count", expected_count=2))
        self.assertFalse(self.check(separate, "ppt_master_count", expected_count=1))
        shared = two_masters("theme1.xml")
        for count in (1, 2):
            with self.subTest(count=count):
                self.assertFalse(self.check(shared, "ppt_master_count", expected_count=count))

    def test_counts_are_of_the_masters_and_layouts_the_presentation_lists(self) -> None:
        orphan_master = f"<p:sldMaster {NS}><p:cSld>{EMPTY_TREE}</p:cSld></p:sldMaster>"
        orphan_layout = f'<p:sldLayout {NS}><p:cSld name="Leftover">{EMPTY_TREE}</p:cSld></p:sldLayout>'
        doc = self.deck(
            files={
                "ppt/slideMasters/slideMaster2.xml": orphan_master,
                "ppt/slideLayouts/slideLayout2.xml": orphan_layout,
            }
        )
        self.assertTrue(self.check(doc, "ppt_master_count", expected_count=1))
        self.assertFalse(self.check(doc, "ppt_master_count", expected_count=2))
        self.assertTrue(self.check(doc, "ppt_slide_layout_count", expected_count=1))
        # A master the presentation does not list has no number.
        self.assertFalse(self.check(doc, "ppt_master_background_fill", master_index=2, fill_kind="none"))

    def test_masters_are_numbered_in_the_order_the_presentation_lists_them(self) -> None:
        # LibreOffice names a master it adds after the layouts it imported: slideMaster12.xml.
        background = (
            '<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill><a:effectLst/></p:bgPr></p:bg>'
        )
        files = {
            "ppt/presentation.xml": (
                f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/>'
                '<p:sldMasterId id="2147483660" r:id="rIdMaster12"/></p:sldMasterIdLst>'
                '<p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst></p:presentation>'
            ),
            "ppt/_rels/presentation.xml.rels": relationships(
                relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                relationship("rIdMaster12", "slideMaster", "slideMasters/slideMaster12.xml"),
                relationship("rIdSlide", "slide", "slides/slide1.xml"),
            ),
            "ppt/slideMasters/slideMaster12.xml": (
                f"<p:sldMaster {NS}><p:cSld>{background}{EMPTY_TREE}</p:cSld>{COLOR_MAP}</p:sldMaster>"
            ),
            "ppt/slideMasters/_rels/slideMaster12.xml.rels": relationships(
                relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout12.xml"),
                relationship("rIdTheme", "theme", "../theme/theme1.xml"),
            ),
            "ppt/slideLayouts/slideLayout12.xml": (
                f'<p:sldLayout {NS}><p:cSld name="My Master">{EMPTY_TREE}</p:cSld></p:sldLayout>'
            ),
        }
        doc = self.deck(files=files)
        self.assertTrue(self.check(doc, "ppt_master_background_fill", master_index=2, fill_kind="gradient"))
        self.assertTrue(self.check(doc, "ppt_master_has_layout", master_index=2, expected_layout="My Master"))
        self.assertFalse(self.check(doc, "ppt_master_has_layout", master_index=1, expected_layout="My Master"))
        self.assertFalse(self.check(doc, "ppt_master_background_fill", master_index=12, fill_kind="gradient"))


class BackgroundEffectTests(EquivalentEncodingCase):
    """A background rule reads the fill the part shows, however it is written."""

    NO_FILL = "<p:bgPr><a:noFill/><a:effectLst/></p:bgPr>"
    SOLID = '<p:bgPr><a:solidFill><a:srgbClr val="FFF8EE"/></a:solidFill><a:effectLst/></p:bgPr>'

    def layout_fill(self, doc: OpenXmlPackage, fill_kind: str) -> bool:
        return self.check(
            doc,
            "ppt_slide_layout_background_fill",
            slide=1,
            expected_layout="Title and Content",
            fill_kind=fill_kind,
        )

    def test_a_layout_stating_no_background_shows_its_masters(self) -> None:
        """LibreOffice writes a layout painting nothing as one stating no background."""
        stated = self.deck(layout_background=self.NO_FILL, master_background=self.SOLID)
        self.assertTrue(self.layout_fill(stated, "none"))
        self.assertFalse(self.layout_fill(stated, "solid"))
        unstated = self.deck()
        self.assertTrue(self.layout_fill(unstated, "none"))
        self.assertFalse(self.layout_fill(unstated, "solid"))
        inherited = self.deck(master_background=self.SOLID)
        self.assertTrue(self.layout_fill(inherited, "solid"))
        self.assertFalse(self.layout_fill(inherited, "none"))
        self.assertFalse(self.check(inherited, "ppt_slide_layout_background_fill", slide=1, fill_kind=""))

    def test_luminance_modifiers_left_out_change_nothing(self) -> None:
        """LibreOffice drops a lumMod of 100% and a lumOff of 0%."""
        def background(modifiers: str) -> OpenXmlPackage:
            return self.deck(
                slide_background=(
                    f'<p:bgPr><a:solidFill><a:schemeClr val="accent1">{modifiers}</a:schemeClr>'
                    "</a:solidFill><a:effectLst/></p:bgPr>"
                )
            )

        cases = (
            ('<a:lumMod val="100000"/><a:lumOff val="0"/>', 100, 0, True),
            ("", 100, 0, True),
            ('<a:lumMod val="80000"/>', 80, 0, True),
            ('<a:lumMod val="80000"/><a:lumOff val="0"/>', 80, 0, True),
            ("", 80, 0, False),
            ('<a:lumMod val="80000"/>', 80, 20, False),
            ('<a:lumOff val="20000"/>', 100, 20, True),
        )
        for modifiers, lum_mod, lum_off, matches in cases:
            with self.subTest(modifiers=modifiers, lum_mod=lum_mod, lum_off=lum_off):
                self.assertIs(
                    self.check(
                        background(modifiers),
                        "ppt_slide_background_scheme_color",
                        slide=1,
                        expected_scheme_color="accent1",
                        expected_lum_mod_percent=lum_mod,
                        expected_lum_off_percent=lum_off,
                    ),
                    matches,
                )


DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram"
THEME_COLORS = (
    '<a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
    "</a:clrScheme>"
)
BACKGROUND_STYLES = (
    '<a:fmtScheme name="Office"><a:fillStyleLst/><a:bgFillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>'
    "</a:bgFillStyleLst></a:fmtScheme>"
)


def spread_tree(body: str = "", background: str = "") -> str:
    return f"<p:cSld>{background}<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld>"


class SeedContext:
    """The scorer's context as a check that compares with the seed reads it: the seed alone."""

    def __init__(self, seed: OpenXmlPackage | None) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage | None:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


def plain_shape(identifier: int, name: str, placeholder: str = "", list_style: str = "") -> str:
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{name}"/><p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr>'
        f"</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>{list_style}<a:p/></p:txBody></p:sp>"
    )


class ThemeFormatCase(unittest.TestCase):
    """A deck of given slides on one layout and master whose theme is Office's colours."""

    def deck(self, slides: list[str], *, slide_attributes: list[str] | None = None, layout: str = "",
             master: str = "", text_styles: str = "", layout_attributes: str = "",
             parts: dict[str, str] | None = None, slide_rels: str = "",
             layout_background: str = "", master_background: str = "") -> OpenXmlPackage:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "deck.pptx"
        with zipfile.ZipFile(path, "w") as archive:
            ids = "".join(f'<p:sldId id="{256 + n}" r:id="rIdSlide{n}"/>' for n in range(1, len(slides) + 1))
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="1" r:id="rIdMaster"/>'
                f"</p:sldMasterIdLst><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>",
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                    *(relationship(f"rIdSlide{n}", "slide", f"slides/slide{n}.xml") for n in range(1, len(slides) + 1)),
                ),
            )
            for number, body in enumerate(slides, start=1):
                attributes = (slide_attributes or [""] * len(slides))[number - 1]
                archive.writestr(f"ppt/slides/slide{number}.xml", f"<p:sld {NS}{attributes}>{body}</p:sld>")
                archive.writestr(
                    f"ppt/slides/_rels/slide{number}.xml.rels",
                    relationships(
                        relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"), slide_rels
                    ),
                )
            archive.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f"<p:sldLayout {NS}{layout_attributes}>{spread_tree(layout, layout_background)}</p:sldLayout>",
            )
            archive.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
            )
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f"<p:sldMaster {NS}>{spread_tree(master, master_background)}"
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>'
                f"<p:txStyles>{text_styles}</p:txStyles></p:sldMaster>",
            )
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                    relationship("rIdTheme", "theme", "../theme/theme1.xml"),
                ),
            )
            archive.writestr(
                "ppt/theme/theme1.xml",
                f'<a:theme {NS} name="Office"><a:themeElements>{THEME_COLORS}{BACKGROUND_STYLES}'
                "</a:themeElements></a:theme>",
            )
            for name, body in (parts or {}).items():
                archive.writestr(name, body)
        doc = OpenXmlPackage(path)
        self.addCleanup(doc.close)
        return doc

    def check(
        self, doc: OpenXmlPackage, name: str, *, seed: OpenXmlPackage | None = None, **params: object
    ) -> bool:
        spec = next(spec for spec in smartart_theme.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, SeedContext(seed))

    def target(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in smartart_theme.RULE_SPECS if spec.name == name)
        return spec.target(doc, RuleDefinition(name, params, id="test", error_message="test"))


class MasterTextStyleFormatTests(ThemeFormatCase):
    STYLES = (
        '<p:titleStyle><a:lvl1pPr><a:defRPr sz="4400" b="1"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'
        "</a:defRPr></a:lvl1pPr></p:titleStyle>"
        '<p:bodyStyle><a:lvl1pPr><a:defRPr><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="75000"/>'
        '<a:lumOff val="25000"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr>'
        '<a:lvl2pPr><a:defRPr b="0"/></a:lvl2pPr></p:bodyStyle>'
    )

    def fmt(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_master_text_style_level_format", master_index=1, **params)

    def test_a_level_renders_its_colour_and_weight(self) -> None:
        doc = self.deck([spread_tree()], text_styles=self.STYLES)
        self.assertTrue(self.fmt(doc, text_style_area="title", expected_color="C0504D", expected_bold=True))
        self.assertTrue(self.fmt(doc, text_style_area="title", expected_color="accent2"))
        self.assertFalse(self.fmt(doc, text_style_area="title", expected_bold=False))
        # Text 1 at 75% with 25% added is a dark grey, not Text 1.
        self.assertTrue(self.fmt(doc, text_style_area="body", paragraph_level=1, expected_color="404040"))
        self.assertFalse(self.fmt(doc, text_style_area="body", paragraph_level=1, expected_color="tx1"))
        self.assertTrue(self.fmt(doc, text_style_area="body", paragraph_level=2, expected_bold=False))
        # A level nothing gives a colour matches none; one nothing sets bold is not bold.
        self.assertFalse(self.fmt(doc, text_style_area="body", paragraph_level=3, expected_color="000000"))
        self.assertTrue(self.fmt(doc, text_style_area="body", paragraph_level=3, expected_bold=False))
        self.assertFalse(self.fmt(doc, text_style_area="body", paragraph_level=6, expected_bold=False))
        self.assertFalse(self.fmt(doc, text_style_area="title"))

    def test_the_master_placeholder_list_style_covers_the_text_style(self) -> None:
        list_style = (
            '<a:lstStyle><a:lvl1pPr><a:defRPr b="0"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill>'
            "</a:defRPr></a:lvl1pPr></a:lstStyle>"
        )
        master = plain_shape(2, "Title Placeholder 1", '<p:ph type="title"/>', list_style)
        doc = self.deck([spread_tree()], master=master, text_styles=self.STYLES)
        self.assertTrue(self.fmt(doc, text_style_area="title", expected_color="00B050", expected_bold=False))
        self.assertFalse(self.fmt(doc, text_style_area="title", expected_color="C0504D"))


class SlideBackgroundFillTests(ThemeFormatCase):
    GRADIENT = (
        '<p:cSld><p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>'
        '<a:gs pos="100000"><a:srgbClr val="FFFF00"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
        "<a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
    )
    REFERENCED = (
        '<p:cSld><p:bg><p:bgRef idx="1002"><a:schemeClr val="accent2"/></p:bgRef></p:bg>'
        "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>"
    )

    def fill(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_slide_background_fill", **params)

    def test_the_slides_own_background_kind_and_colours(self) -> None:
        doc = self.deck([self.GRADIENT, self.REFERENCED, spread_tree()])
        self.assertTrue(self.fill(doc, slide=1, fill_kind="gradient", expected_colors=["4F81BD", "yellow"]))
        self.assertTrue(self.fill(doc, slide=1, fill_kind="gradient", expected_colors=["accent1"]))
        self.assertFalse(self.fill(doc, slide=1, fill_kind="gradient", expected_colors=["C0504D"]))
        self.assertFalse(self.fill(doc, slide=1, fill_kind="solid"))
        # A background style reference is the theme's gradient coloured by the reference.
        self.assertTrue(self.fill(doc, slide=2, fill_kind="gradient", expected_colors=["C0504D", "FFFFFF"]))
        # A slide stating no background, on a layout and master stating none, shows none.
        self.assertFalse(self.fill(doc, slide=3, fill_kind="solid"))
        self.assertFalse(self.fill(doc, fill_kind="gradient"))
        self.assertFalse(self.fill(doc, slide=1, fill_kind="picture", expected_colors=["4F81BD"]))

    def test_a_slide_stating_no_background_shows_its_layouts_or_masters(self) -> None:
        white = '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        red = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="C0504D"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        from_master = self.deck([spread_tree()], master_background=white)
        self.assertTrue(self.fill(from_master, slide=1, fill_kind="solid", expected_colors=["FFFFFF"]))
        self.assertTrue(self.check(from_master, "ppt_slide_background_color", slide=1, expected_color="FFFFFF"))
        # A theme slot is the colour it paints on the slide.
        self.assertTrue(self.check(from_master, "ppt_slide_background_color", slide=1, expected_color="Background 1"))
        self.assertTrue(self.check(from_master, "ppt_slide_background_color", slide=1, expected_color="bg1"))
        self.assertFalse(self.check(from_master, "ppt_slide_background_color", slide=1, expected_color="accent1"))
        self.assertFalse(self.fill(from_master, slide=1, fill_kind="gradient"))
        # The layout's background covers the master's.
        from_layout = self.deck([spread_tree()], layout_background=red, master_background=white)
        self.assertTrue(self.fill(from_layout, slide=1, fill_kind="solid", expected_colors=["C0504D"]))
        self.assertFalse(self.fill(from_layout, slide=1, fill_kind="solid", expected_colors=["FFFFFF"]))
        # And the slide's own covers both.
        own = self.deck([self.GRADIENT], layout_background=red, master_background=white)
        self.assertTrue(self.fill(own, slide=1, fill_kind="gradient", expected_colors=["accent1"]))
        self.assertFalse(self.fill(own, slide=1, fill_kind="solid"))


class BackgroundGraphicsTests(ThemeFormatCase):
    def test_hiding_background_graphics_is_the_slides_own_switch(self) -> None:
        logo = plain_shape(5, "Band")
        doc = self.deck([spread_tree(), spread_tree()], slide_attributes=[' showMasterSp="0"', ""], master=logo)
        rule = "ppt_slide_background_graphics_hidden"
        self.assertTrue(self.check(doc, rule, slide=1))
        self.assertFalse(self.check(doc, rule, slide=1, expected_hidden=False, seed=doc))
        self.assertTrue(self.check(doc, rule, slide=2, expected_hidden=False, seed=doc))
        self.assertFalse(self.check(doc, rule))
        self.assertTrue(self.target(doc, rule, slide=2))

    def test_showing_the_graphics_is_not_deleting_the_slide(self) -> None:
        logo = plain_shape(5, "Band")
        slides = [spread_tree(plain_shape(2, "Title").replace("<a:p/>", f"<a:p><a:r><a:t>第{n}页</a:t></a:r></a:p>"))
                  for n in (1, 2, 3)]
        seed = self.deck(slides, slide_attributes=["", ' showMasterSp="0"', ""], master=logo)
        shown = self.deck(slides, master=logo)
        deleted = self.deck([slides[0], slides[2]], master=logo)
        rule = "ppt_slide_background_graphics_hidden"
        self.assertTrue(self.check(shown, rule, seed=seed, slide=2, expected_hidden=False))
        # Deleting the slide moves one that shows the graphics into its place.
        self.assertFalse(self.check(deleted, rule, seed=seed, slide=2, expected_hidden=False))
        self.assertFalse(self.check(shown, rule, slide=2, expected_hidden=False))
        self.assertFalse(self.check(seed, rule, seed=seed, slide=2, expected_hidden=False))
        self.assertTrue(self.check(seed, rule, slide=2))
        self.assertTrue(self.check(shown, rule, seed=seed, expected_hidden=False))
        self.assertFalse(self.check(deleted, rule, seed=seed, expected_hidden=False))
        # A slide added before the seed's moves it down, and the rule reads it at its new position.
        added = spread_tree(plain_shape(2, "Title").replace("<a:p/>", "<a:p><a:r><a:t>目录</a:t></a:r></a:p>"))
        moved = self.deck([added, *slides], master=logo)
        still_hidden = self.deck([added, *slides], slide_attributes=["", "", ' showMasterSp="0"', ""], master=logo)
        self.assertTrue(self.check(moved, rule, seed=seed, slide=3, expected_hidden=False))
        self.assertFalse(self.check(still_hidden, rule, seed=seed, slide=3, expected_hidden=False))

    def test_the_target_needs_graphics_the_slide_would_show(self) -> None:
        rule = "ppt_slide_background_graphics_hidden"
        placeholders_only = self.deck([spread_tree()], master=plain_shape(2, "Title", '<p:ph type="title"/>'))
        self.assertFalse(self.target(placeholders_only, rule, slide=1))
        hidden_by_layout = self.deck(
            [spread_tree()], master=plain_shape(5, "Band"), layout_attributes=' showMasterSp="0"'
        )
        self.assertFalse(self.target(hidden_by_layout, rule, slide=1))
        on_layout = self.deck([spread_tree()], layout=plain_shape(6, "Stripe"), layout_attributes=' showMasterSp="0"')
        self.assertTrue(self.target(on_layout, rule, slide=1))


class SeedGuardedNegationTests(ThemeFormatCase):
    """A negation reads the slide at the position the assertion reads, the submission's, so a copy the task adds
    is read as itself and no deck passes both ways; over the whole deck a deleted slide showing nothing forbidden
    is not missed."""

    RED = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></p:bgPr></p:bg>'
    DIAGRAM = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="Diagram"/></p:nvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
        '<dgm:relIds r:dm="rIdData"/></a:graphicData></a:graphic></p:graphicFrame>'
    )

    @staticmethod
    def page(text: str, extra: str = "", background: str = "") -> str:
        title = plain_shape(2, "Title").replace("<a:p/>", f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>")
        return spread_tree(title + extra, background)

    def diagrams(self, slides: list[str]) -> OpenXmlPackage:
        return self.deck(
            slides,
            slide_rels=relationship("rIdData", "diagramData", "../diagrams/data1.xml"),
            parts={"ppt/diagrams/data1.xml": f'<dgm:dataModel {NS}><dgm:ptLst><dgm:pt modelId="1"/></dgm:ptLst>'
                   "</dgm:dataModel>"},
        )

    def test_a_copy_the_task_adds_is_read_as_itself(self) -> None:
        first, second, third = (self.page(text) for text in ("概况", "销售", "展望"))
        backed = self.page("概况", background=self.RED)
        seed = self.deck([backed, second, third])
        for copy, free in ((first, True), (backed, False)):
            doc = self.deck([backed, copy, second, third])
            with self.subTest(rule="ppt_slide_background_present", free=free):
                self.assertIs(
                    self.check(doc, "ppt_slide_background_present", seed=seed, slide=2, expected_present=False), free
                )
                self.assertIs(self.check(doc, "ppt_slide_background_present", seed=seed, slide=2), not free)
        appended = self.deck([backed, second, third, self.page("结束")])
        self.assertTrue(
            self.check(appended, "ppt_slide_background_present", seed=seed, slide=4, expected_present=False)
        )
        charted = self.page("概况", self.DIAGRAM)
        seed = self.diagrams([charted, second, third])
        for copy, free in ((first, True), (charted, False)):
            doc = self.diagrams([charted, copy, second, third])
            with self.subTest(rule="ppt_smartart_exists", free=free):
                self.assertIs(self.check(doc, "ppt_smartart_exists", seed=seed, slide=2, expected_present=False), free)
                self.assertIs(self.check(doc, "ppt_smartart_exists", seed=seed, slide=2), not free)

    def test_a_deleted_slide_showing_nothing_forbidden_is_not_missed(self) -> None:
        first, second, third = (self.page(text) for text in ("概况", "销售", "展望"))
        seed = self.deck([self.page("概况", background=self.RED), second, third])
        absent = {"seed": seed, "expected_present": False}
        self.assertTrue(self.check(self.deck([first, second]), "ppt_slide_background_present", **absent))
        self.assertFalse(self.check(self.deck([second, third]), "ppt_slide_background_present", **absent))
        seed = self.diagrams([self.page("概况", self.DIAGRAM), second, third])
        absent = {"seed": seed, "expected_present": False}
        self.assertTrue(self.check(self.diagrams([first, second]), "ppt_smartart_exists", **absent))
        self.assertFalse(self.check(self.diagrams([second, third]), "ppt_smartart_exists", **absent))
        rule, logo = "ppt_slide_background_graphics_hidden", plain_shape(5, "Band")
        seed = self.deck([first, second, third], slide_attributes=["", ' showMasterSp="0"', ""], master=logo)
        self.assertTrue(self.check(self.deck([first, second], master=logo), rule, seed=seed, expected_hidden=False))
        self.assertFalse(self.check(self.deck([first, third], master=logo), rule, seed=seed, expected_hidden=False))


def placeholder_shape(identifier: int, kind: str, list_style: str = "") -> str:
    return plain_shape(identifier, f"{kind} placeholder", f'<p:ph type="{kind}"/>', f"<a:lstStyle>{list_style}</a:lstStyle>")


def title_level(size: int, alignment: str) -> str:
    return f'<a:lvl1pPr algn="{alignment}"><a:buNone/><a:defRPr sz="{size}"/></a:lvl1pPr>'


BULLETED_BODY = '<a:lvl1pPr algn="l"><a:buChar char="&#8226;"/><a:defRPr sz="3200"/></a:lvl1pPr>'

GRADIENT_BACKGROUND = (
    '<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>'
)


class LibreOfficeMasterTests(ThemeFormatCase):
    """LibreOffice saves a master's text styles and background onto its layouts and types
    every layout it has no type for as blank."""

    def lo_deck(
        self, layouts: list[tuple[str, str, str, str]], *, text_styles: str = "", slide_layout: int = 1
    ) -> OpenXmlPackage:
        """A one-slide deck whose master states nothing but ``text_styles`` and owns ``layouts``,
        each a name, a ``p:sldLayout@type``, a shape tree body and a background; the slide uses
        the ``slide_layout``-th, and no layout of the master when it is 0."""
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "lo.pptx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="1" r:id="rIdMaster"/>'
                '</p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rIdSlide"/></p:sldIdLst></p:presentation>',
            )
            archive.writestr(
                "ppt/_rels/presentation.xml.rels",
                relationships(
                    relationship("rIdMaster", "slideMaster", "slideMasters/slideMaster1.xml"),
                    relationship("rIdSlide", "slide", "slides/slide1.xml"),
                ),
            )
            archive.writestr("ppt/slides/slide1.xml", f"<p:sld {NS}>{spread_tree()}</p:sld>")
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(
                    relationship("rIdLayout", "slideLayout", f"../slideLayouts/slideLayout{slide_layout}.xml")
                    if slide_layout
                    else ""
                ),
            )
            for number, (name, kind, body, background) in enumerate(layouts, start=1):
                archive.writestr(
                    f"ppt/slideLayouts/slideLayout{number}.xml",
                    f'<p:sldLayout {NS} type="{kind}"><p:cSld name="{name}">{background}'
                    f"<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld></p:sldLayout>",
                )
                archive.writestr(
                    f"ppt/slideLayouts/_rels/slideLayout{number}.xml.rels",
                    relationships(relationship("rIdMaster", "slideMaster", "../slideMasters/slideMaster1.xml")),
                )
            styles = f"<p:txStyles>{text_styles}</p:txStyles>" if text_styles else ""
            archive.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f'<p:sldMaster {NS}>{spread_tree()}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>{styles}</p:sldMaster>',
            )
            archive.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                relationships(
                    *(
                        relationship(f"rIdLayout{number}", "slideLayout", f"../slideLayouts/slideLayout{number}.xml")
                        for number in range(1, len(layouts) + 1)
                    ),
                    relationship("rIdTheme", "theme", "../theme/theme1.xml"),
                ),
            )
            archive.writestr(
                "ppt/theme/theme1.xml",
                f'<a:theme {NS} name="Office"><a:themeElements>{THEME_COLORS}{BACKGROUND_STYLES}'
                "</a:themeElements></a:theme>",
            )
        doc = OpenXmlPackage(path)
        self.addCleanup(doc.close)
        return doc

    def test_a_blank_typed_layout_laying_out_content_is_the_layout_it_is_named(self) -> None:
        section = placeholder_shape(2, "title") + placeholder_shape(3, "body")
        doc = self.lo_deck([("Section Header", "blank", section, ""), ("Blank", "blank", placeholder_shape(4, "sldNum"), "")])
        self.assertTrue(self.check(doc, "ppt_master_has_layout", master_index=1, expected_layout="Blank"))
        self.assertTrue(self.check(doc, "ppt_master_has_layout", master_index=1, expected_layout="Section Header"))

    def test_a_master_stating_nothing_answers_with_what_its_layouts_agree_on(self) -> None:
        gradient = GRADIENT_BACKGROUND
        content = placeholder_shape(2, "title", title_level(4400, "ctr")) + placeholder_shape(3, "body", BULLETED_BODY)
        agreeing = self.lo_deck([("Title and Content", "obj", content, gradient), ("Title Only", "titleOnly",
                                 placeholder_shape(2, "title", title_level(4400, "ctr")), gradient)])
        title = {"master_index": 1, "text_style_area": "title", "paragraph_level": 1}
        body = {"master_index": 1, "text_style_area": "body", "paragraph_level": 1}
        self.assertTrue(self.check(agreeing, "ppt_master_text_style_level_font_size", expected_size_points=44, **title))
        self.assertTrue(self.check(agreeing, "ppt_master_text_style_level_alignment", expected_alignment="center", **title))
        self.assertTrue(self.check(agreeing, "ppt_master_text_style_level_bullet", **body))
        self.assertFalse(self.check(agreeing, "ppt_master_text_style_level_bullet", expected_present=False, **body))
        self.assertTrue(self.check(agreeing, "ppt_master_background_fill", master_index=1, fill_kind="gradient"))
        solid = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        layouts = [("Title and Content", "obj", content, gradient), ("Section Header", "secHead",
                   placeholder_shape(2, "title", title_level(4000, "l")), solid)]
        # A master no slide uses answers with what all its layouts agree on.
        disagreeing = self.lo_deck(layouts, slide_layout=0)
        for size in (44, 40):
            with self.subTest(size=size):
                self.assertFalse(
                    self.check(disagreeing, "ppt_master_text_style_level_font_size", expected_size_points=size, **title)
                )
        for kind in ("gradient", "solid"):
            with self.subTest(kind=kind):
                self.assertFalse(self.check(disagreeing, "ppt_master_background_fill", master_index=1, fill_kind=kind))
        # LibreOffice's Slide Master view edits the layout the slides use, and leaves the others as they were.
        for used, size, kind in ((1, 44, "gradient"), (2, 40, "solid")):
            with self.subTest(used=used):
                doc = self.lo_deck(layouts, slide_layout=used)
                self.assertTrue(self.check(doc, "ppt_master_text_style_level_font_size", expected_size_points=size, **title))
                self.assertFalse(
                    self.check(doc, "ppt_master_text_style_level_font_size", expected_size_points=84 - size, **title)
                )
                self.assertTrue(self.check(doc, "ppt_master_background_fill", master_index=1, fill_kind=kind))
        # A master stating its text styles answers with them alone.
        stated = self.lo_deck(
            [("Section Header", "secHead", placeholder_shape(2, "title", title_level(4000, "l")), solid)],
            text_styles='<p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>',
        )
        self.assertTrue(self.check(stated, "ppt_master_text_style_level_font_size", expected_size_points=44, **title))

    def test_a_placeholder_libreoffice_adds_to_a_layout_says_nothing_about_the_master(self) -> None:
        # LibreOffice gives the Blank layout a body placeholder, without the master's bullets.
        seed = self.lo_deck(
            [
                ("Title and Content", "obj", placeholder_shape(2, "title") + placeholder_shape(3, "body"), ""),
                ("Blank", "blank", placeholder_shape(4, "sldNum"), ""),
            ],
            text_styles=f"<p:bodyStyle>{BULLETED_BODY}</p:bodyStyle>",
        )
        added = placeholder_shape(2, "title") + placeholder_shape(3, "body", '<a:lvl1pPr algn="l"><a:defRPr sz="3200"/></a:lvl1pPr>')
        saved = self.lo_deck(
            [
                ("Title and Content", "blank", placeholder_shape(3, "body", BULLETED_BODY), ""),
                ("Blank", "blank", added, ""),
            ],
            slide_layout=2,
        )
        body = {"master_index": 1, "text_style_area": "body", "paragraph_level": 1}
        self.assertTrue(self.check(saved, "ppt_master_text_style_level_bullet", seed=seed, **body))
        self.assertFalse(self.check(saved, "ppt_master_text_style_level_bullet", seed=seed, expected_present=False, **body))

    def test_a_layout_overriding_the_level_in_the_seed_does_not_have_to_agree(self) -> None:
        # The seed's master states the levels and its Section Header overrides them; LibreOffice
        # then writes the restyled master's level on every layout and the Section Header's own on it.
        section_seed = placeholder_shape(2, "title", title_level(4000, "l")) + placeholder_shape(
            3, "body", '<a:lvl1pPr><a:buNone/><a:defRPr sz="2000"/></a:lvl1pPr>'
        )
        seed = self.lo_deck(
            [
                ("Title and Content", "obj", placeholder_shape(2, "title") + placeholder_shape(3, "body"), ""),
                ("Section Header", "secHead", section_seed, ""),
            ],
            text_styles=f'<p:titleStyle>{title_level(4400, "ctr")}</p:titleStyle><p:bodyStyle>{BULLETED_BODY}</p:bodyStyle>',
        )
        content = placeholder_shape(2, "title", title_level(3600, "ctr")) + placeholder_shape(3, "body", BULLETED_BODY)
        saved = self.lo_deck(
            [("Title and Content", "blank", content, ""), ("Section Header", "blank", section_seed, "")],
            slide_layout=0,
        )
        title = {"master_index": 1, "text_style_area": "title", "paragraph_level": 1}
        body = {"master_index": 1, "text_style_area": "body", "paragraph_level": 1}
        for name, params, holds in (
            ("ppt_master_text_style_level_font_size", {"expected_size_points": 36, **title}, True),
            ("ppt_master_text_style_level_font_size", {"expected_size_points": 40, **title}, False),
            ("ppt_master_text_style_level_alignment", {"expected_alignment": "center", **title}, True),
            ("ppt_master_text_style_level_bullet", {**body}, True),
            ("ppt_master_text_style_level_bullet", {"expected_present": False, **body}, False),
        ):
            with self.subTest(name=name, **params):
                self.assertIs(self.check(saved, name, seed=seed, **params), holds)
                # Without the seed the layouts disagree and neither answer holds.
                self.assertFalse(self.check(saved, name, **params))
        # A layout the seed did not override still has to agree.
        plain_seed = self.lo_deck(
            [
                ("Title and Content", "obj", placeholder_shape(2, "title"), ""),
                ("Section Header", "secHead", placeholder_shape(2, "title"), ""),
            ],
            text_styles=f'<p:titleStyle>{title_level(4400, "ctr")}</p:titleStyle>',
        )
        for size in (36, 40):
            with self.subTest(size=size):
                self.assertFalse(
                    self.check(
                        saved, "ppt_master_text_style_level_font_size", seed=plain_seed, expected_size_points=size, **title
                    )
                )


class MasterPlaceholderListStyleTests(ThemeFormatCase):
    """The master's own title and body placeholders state list styles that cover p:txStyles."""

    STYLES = (
        '<p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"><a:latin typeface="Calibri"/></a:defRPr>'
        "</a:lvl1pPr></p:titleStyle>"
        f"<p:bodyStyle>{BULLETED_BODY}</p:bodyStyle>"
    )

    def test_a_placeholder_list_style_covers_the_text_styles(self) -> None:
        master = placeholder_shape(
            2, "title", '<a:lvl1pPr algn="l"><a:defRPr sz="5400"><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr>'
        ) + placeholder_shape(3, "body", "<a:lvl1pPr><a:buNone/></a:lvl1pPr>")
        doc = self.deck([spread_tree()], master=master, text_styles=self.STYLES)
        title = {"master_index": 1, "text_style_area": "title", "paragraph_level": 1}
        body = {"master_index": 1, "text_style_area": "body", "paragraph_level": 1}
        for name, params, shown in (
            ("ppt_master_text_style_level_font", {"font_script": "latin", "expected_font": "Arial"}, True),
            ("ppt_master_text_style_level_font", {"font_script": "latin", "expected_font": "Calibri"}, False),
            ("ppt_master_text_style_level_font_size", {"expected_size_points": 54}, True),
            ("ppt_master_text_style_level_font_size", {"expected_size_points": 44}, False),
            ("ppt_master_text_style_level_alignment", {"expected_alignment": "left"}, True),
            ("ppt_master_text_style_level_alignment", {"expected_alignment": "center"}, False),
        ):
            with self.subTest(name=name, **params):
                self.assertIs(self.check(doc, name, **title, **params), shown)
        # The placeholder's buNone takes away the body style's bullet.
        self.assertFalse(self.check(doc, "ppt_master_text_style_level_bullet", **body))
        self.assertTrue(self.check(doc, "ppt_master_text_style_level_bullet", expected_present=False, **body))

    def test_an_unreadable_level_fails_both_ways(self) -> None:
        doc = self.deck([spread_tree()], text_styles=self.STYLES)
        for level in ("1", 0, 6, 1.0, True):
            for present in (True, False):
                with self.subTest(level=level, present=present):
                    self.assertFalse(
                        self.check(
                            doc, "ppt_master_text_style_level_bullet", master_index=1, text_style_area="body",
                            paragraph_level=level, expected_present=present,
                        )
                    )


class BackgroundSchemeColorTests(ThemeFormatCase):
    def background(self, fill: str) -> OpenXmlPackage:
        return self.deck([spread_tree(background=fill)])

    def scheme(self, doc: OpenXmlPackage, slot: str, **params: object) -> bool:
        return self.check(doc, "ppt_slide_background_scheme_color", slide=1, expected_scheme_color=slot, **params)

    def test_a_background_style_reference_paints_its_own_colour(self) -> None:
        doc = self.background('<p:bg><p:bgRef idx="1001"><a:schemeClr val="tx2"/></p:bgRef></p:bg>')
        self.assertTrue(self.scheme(doc, "tx2"))
        self.assertTrue(self.scheme(doc, "dk2"))
        self.assertFalse(self.scheme(doc, "accent1"))

    def test_a_modifier_the_rule_leaves_unnamed_changes_nothing_only_when_absent(self) -> None:
        def solid(modifiers: str) -> OpenXmlPackage:
            return self.background(
                f'<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1">{modifiers}</a:schemeClr></a:solidFill>'
                "<a:effectLst/></p:bgPr></p:bg>"
            )

        darker = solid('<a:lumMod val="50000"/>')
        self.assertFalse(self.scheme(darker, "accent1"))
        self.assertTrue(self.scheme(darker, "accent1", expected_lum_mod_percent=50))
        self.assertTrue(self.scheme(darker, "accent1", expected_lum_mod_percent=50, expected_lum_off_percent=0))
        shaded = solid('<a:shade val="50000"/>')
        self.assertFalse(self.scheme(shaded, "accent1"))
        self.assertFalse(self.scheme(shaded, "accent1", expected_lum_mod_percent=100, expected_lum_off_percent=0))
        self.assertTrue(self.scheme(solid(""), "accent1"))

    def test_plain_black_answers_a_slot_painting_black(self) -> None:
        """LibreOffice saves a theme colour rendering as pure black as the literal, dropping the slot."""
        def literal(color: str) -> OpenXmlPackage:
            return self.background(
                f'<p:bg><p:bgPr><a:solidFill>{color}</a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            )

        black = literal('<a:srgbClr val="000000"/>')
        for slot in ("dk1", "tx1", "Text 1"):
            with self.subTest(slot=slot):
                self.assertTrue(self.scheme(black, slot))
        self.assertFalse(self.scheme(black, "lt1"))
        self.assertFalse(self.scheme(black, "dk2"))
        self.assertFalse(self.scheme(black, "dk1", expected_lum_mod_percent=50))
        self.assertFalse(self.scheme(literal('<a:srgbClr val="44546A"/>'), "dk2"))
        self.assertFalse(self.scheme(literal('<a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr>'), "dk1"))


class WholeDeckBackgroundTests(ThemeFormatCase):
    def test_a_rule_naming_no_slide_asks_every_slide(self) -> None:
        red = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        plain = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        one = self.deck([spread_tree(background=red), spread_tree(background=plain), spread_tree()])
        every = self.deck([spread_tree(background=red), spread_tree(background=red)])
        for name, params in (
            ("ppt_slide_background_solid_fill", {"expected_color": "accent2"}),
            ("ppt_slide_background_scheme_color", {"expected_scheme_color": "accent2"}),
        ):
            with self.subTest(name=name):
                self.assertTrue(self.check(one, name, slide=1, **params))
                self.assertFalse(self.check(one, name, **params))
                self.assertTrue(self.check(every, name, **params))

    def test_moving_a_slide_does_not_satisfy_background_or_smartart_absence(self) -> None:
        # "Slide 1 has no background of its own" must not be met by moving the backgrounded
        # slide elsewhere: with the seed, position 1 then holds a seed slide moved up into it,
        # and which slide the task meant is not settled (:func:`ppt_seed_guarded_slides`).
        red = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:bgPr></p:bg>'

        def titled(text: str) -> str:
            return (
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>'
            )

        chart = spread_tree(titled("Chart Slide"), background=red)
        agenda = spread_tree(titled("Agenda Slide"))
        seed = self.deck([chart, agenda])
        moved = self.deck([agenda, chart])
        removed = self.deck([spread_tree(titled("Chart Slide")), agenda])
        # Moving the backgrounded slide out of position 1 does not clear position 1's background.
        self.assertFalse(self.check(moved, "ppt_slide_background_present", seed=seed, slide=1, expected_present=False))
        # Genuinely dropping the background from the slide in place does.
        self.assertTrue(self.check(removed, "ppt_slide_background_present", seed=seed, slide=1, expected_present=False))
        # Without the seed the move cannot be told, so absence is not credited.
        self.assertFalse(self.check(moved, "ppt_slide_background_present", slide=1, expected_present=False))
        # The present answer needs no seed.
        self.assertTrue(self.check(seed, "ppt_slide_background_present", slide=1))


class FullSizeMasterLevelTests(LibreOfficeMasterTests):
    """A master text-style level is read off the full-size placeholder's layout (bug item 6)."""

    def body(self, size: int, sz: str = "") -> str:
        attr = f' sz="{sz}"' if sz else ""
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/>'
            f'<p:nvPr><p:ph type="body"{attr}/></p:nvPr></p:nvSpPr><p:spPr/>'
            f'<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="{size}"/></a:lvl1pPr>'
            "</a:lstStyle><a:p/></p:txBody></p:sp>"
        )

    def test_the_half_size_layouts_do_not_have_to_agree(self) -> None:
        doc = self.lo_deck(
            [
                ("Title and Content", "blank", self.body(3200), ""),
                ("Two Content", "blank", self.body(2000, "half"), ""),
            ]
        )
        body = {"master_index": 1, "text_style_area": "body", "paragraph_level": 1}
        self.assertTrue(self.check(doc, "ppt_master_text_style_level_font_size", expected_size_points=32, **body))
        self.assertFalse(self.check(doc, "ppt_master_text_style_level_font_size", expected_size_points=20, **body))


class BlankedLayoutTypeTests(LibreOfficeMasterTests):
    """A layout LibreOffice saved as blank is the type its namesake in the seed states;
    a layout stating no type is a custom one, whatever placeholders it lays out."""

    TITLE_AND_CONTENT = placeholder_shape(2, "title") + placeholder_shape(3, "body")


    def test_a_layout_placeholder_answers_to_powerpoints_name_for_its_kind(self) -> None:
        def said(identifier: int, name: str, placeholder: str, text: str) -> str:
            return plain_shape(identifier, name, placeholder).replace("<a:p/>", f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>")

        # LibreOffice renames every layout placeholder "PlaceHolder N" when it saves.
        body = (
            said(2, "PlaceHolder 1", '<p:ph type="title"/>', "Quarterly Review")
            + said(3, "PlaceHolder 2", '<p:ph idx="1"/>', "Agenda items")
            + said(4, "Brand Tag", "", "ACME")
        )
        doc = self.lo_deck([("Title and Content", "obj", body, "")])
        for shape_name, text, found in (
            ("Title 1", "Quarterly Review", True),
            ("标题 1", "Quarterly Review", True),
            ("Content Placeholder 2", "Agenda items", True),
            ("Text Placeholder 2", "Agenda items", True),
            ("Title 1", "Agenda items", False),
            ("Footer Placeholder 4", "Agenda items", False),
            ("Brand Tag", "ACME", True),
            ("Brand", "ACME", True),
            ("Brand Tag", "Quarterly Review", False),
        ):
            with self.subTest(shape_name=shape_name, text=text):
                self.assertIs(
                    self.check(
                        doc, "ppt_layout_shape_text", slide=1, layout_name="Title and Content",
                        shape_name=shape_name, expected_text=text,
                    ),
                    found,
                )
        # A name is not cut short at a number.
        numbered = self.lo_deck([("Title and Content", "obj", said(5, "Tag 10", "", "ACME"), "")])
        self.assertFalse(
            self.check(
                numbered, "ppt_layout_shape_text", slide=1, layout_name="Title and Content",
                shape_name="Tag 1", expected_text="ACME",
            )
        )
        # A placeholder's own name is gone after a LibreOffice save, so it is never read.
        named = self.lo_deck([("Title and Content", "obj", said(2, "Headline", '<p:ph type="title"/>', "Quarterly Review"), "")])
        for shape_name, found in (("Headline", False), ("Title 1", True)):
            with self.subTest(shape_name=shape_name):
                self.assertIs(
                    self.check(
                        named, "ppt_layout_shape_text", slide=1, layout_name="Title and Content",
                        shape_name=shape_name, expected_text="Quarterly Review",
                    ),
                    found,
                )

    def test_a_custom_layout_is_no_built_in(self) -> None:
        # PowerPoint writes a layout the user inserts with no type: the schema's "cust".
        custom = self.lo_deck([("Agenda", "", self.TITLE_AND_CONTENT, "")])
        self.assertFalse(self.check(custom, "ppt_master_has_layout", master_index=1, expected_layout="Title and Content"))
        self.assertTrue(
            self.check(
                custom, "ppt_master_has_layout", master_index=1, expected_layout="Title and Content", expected_present=False
            )
        )
        self.assertFalse(self.check(custom, "ppt_slide_master_has_layout", slide=1, expected_layout="Title and Content"))


class SlideUsesLayoutTests(LibreOfficeMasterTests):
    """A slide is given one of the layouts its master already offered."""

    TITLE_AND_CONTENT = placeholder_shape(2, "title") + placeholder_shape(3, "body")
    TWO_CONTENT = TITLE_AND_CONTENT + placeholder_shape(4, "body")
    TWO = {"slide": 1, "expected_layout": "Two Content"}

    def offered(
        self, first: tuple[str, str] = ("Title and Content", "obj"), second: tuple[str, str] = ("Two Content", "twoObj")
    ) -> list[tuple[str, str, str, str]]:
        return [(*first, self.TITLE_AND_CONTENT, ""), (*second, self.TWO_CONTENT, "")]

    def test_the_slide_points_at_the_layout_the_task_names(self) -> None:
        seed = self.lo_deck(self.offered(), slide_layout=1)
        applied = self.lo_deck(self.offered(), slide_layout=2)
        self.assertTrue(self.check(applied, "ppt_slide_uses_layout", seed=seed, **self.TWO))
        self.assertFalse(self.check(seed, "ppt_slide_uses_layout", seed=seed, **self.TWO))
        self.assertFalse(self.check(applied, "ppt_slide_uses_layout", **self.TWO))
        self.assertFalse(self.check(applied, "ppt_slide_uses_layout", seed=seed, slide=2, expected_layout="Two Content"))
        # LibreOffice saves Two Content typed blank; its name still says which layout it was.
        saved = self.lo_deck(self.offered(second=("Two Content", "blank")), slide_layout=2)
        self.assertTrue(self.check(saved, "ppt_slide_uses_layout", seed=seed, **self.TWO))

    def test_retyping_or_renaming_the_slides_own_layout_applies_no_other(self) -> None:
        seed = self.lo_deck(self.offered(), slide_layout=1)
        retyped = self.lo_deck(self.offered(first=("Title and Content", "twoObj")), slide_layout=1)
        self.assertFalse(self.check(retyped, "ppt_slide_uses_layout", seed=seed, **self.TWO))
        renamed = self.lo_deck(self.offered(first=("Two Content", "twoObj")), slide_layout=1)
        self.assertFalse(self.check(renamed, "ppt_slide_uses_layout", seed=seed, **self.TWO))


class LayoutColorMapOverrideTests(ThemeFormatCase):
    """A slide with no colour-map override of its own uses its layout's (bug item 7)."""

    SLIDE_BG = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:bgPr></p:bg>'
    OVERRIDE = (
        '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" '
        'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
        'hlink="hlink" folHlink="folHlink"/>'
    )

    def deck_with_layout_map(self, mapping: str) -> OpenXmlPackage:
        layout = (
            f"<p:sldLayout {NS}>{mapping}"
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>"
        )
        return self.deck(
            [spread_tree(background=self.SLIDE_BG)],
            parts={"ppt/slideLayouts/slideLayout1.xml": layout},
        )

    def test_the_layouts_override_repaints_the_slides_scheme_background(self) -> None:
        dark = self.deck_with_layout_map(f"<p:clrMapOvr>{self.OVERRIDE}</p:clrMapOvr>")
        self.assertTrue(self.check(dark, "ppt_slide_background_color", slide=1, expected_color="000000"))
        self.assertFalse(self.check(dark, "ppt_slide_background_color", slide=1, expected_color="FFFFFF"))
        kept = self.deck_with_layout_map("<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>")
        self.assertTrue(self.check(kept, "ppt_slide_background_color", slide=1, expected_color="FFFFFF"))


class BackgroundColorToleranceTests(ThemeFormatCase):
    """The background colour rule allows the usual per-channel window by default (bug item 9)."""

    def background(self, color: str) -> OpenXmlPackage:
        fill = f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:bgPr></p:bg>'
        return self.deck([spread_tree(background=fill)])

    def test_a_shade_a_channel_off_still_answers_without_an_explicit_tolerance(self) -> None:
        close = self.background("FEFEFE")
        self.assertTrue(self.check(close, "ppt_slide_background_color", slide=1, expected_color="FFFFFF"))
        self.assertFalse(
            self.check(close, "ppt_slide_background_color", slide=1, expected_color="FFFFFF", tolerance=0)
        )
        far = self.background("F0F0F0")
        self.assertFalse(self.check(far, "ppt_slide_background_color", slide=1, expected_color="FFFFFF"))


if __name__ == "__main__":
    unittest.main()
