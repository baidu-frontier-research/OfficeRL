from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Cm, Pt

from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import DRAWINGML_NS, OpenXmlPackage, first_child
from officerl_rules.ppt_rules import chart_table

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NAMESPACES = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:c="{C}" xmlns:r="{R}"'
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_TYPE = f"{R}/slide"
CHART_TYPE = f"{R}/chart"
IMAGE_TYPE = f"{R}/image"
TABLE_STYLES_TYPE = f"{R}/tableStyles"
TABLE_URI = f"{A}/table"
CHART_URI = f"{C}"

CM = 360000
POINT = 12700
NO_GRID = "<a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId>"
"""The built-in "No Style, No Grid": both applications draw no line a cell leaves unstated."""

LIGHT_RIG = '<a:lightRig rig="threePt" dir="t"/>'
"""The light rig ``a:cell3D`` has to state after its bevel."""

THEME = (
    f'<a:theme {NAMESPACES} name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="2F75B5"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    '</a:clrScheme><a:fontScheme name="Office">'
    '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    "</a:fontScheme></a:themeElements></a:theme>"
)
"""A theme whose accent 1 is 2F75B5 and whose minor font is Calibri."""


def relationships(entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{entries}</Relationships>'


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{kind}" Target="{target}"/>'


def tree(body: str) -> str:
    return f"<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{body}</p:spTree></p:cSld>"


def transform(x: int = 0, y: int = 0, cx: int = 4 * CM, cy: int = 2 * CM) -> str:
    return (
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
    )


def frame(content: str, *, uri: str = TABLE_URI, geometry: str = "") -> str:
    """One p:graphicFrame, which is how a slide draws a table or a chart."""
    return (
        "<p:graphicFrame>"
        '<p:nvGraphicFramePr><p:cNvPr id="5" name="Frame 1"/>'
        "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        f"{geometry or transform()}"
        f'<a:graphic><a:graphicData uri="{uri}">{content}'
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def hidden(drawn: str) -> str:
    """An object or group as the Selection Pane hides it: ``cNvPr@hidden``."""
    return drawn.replace("<p:cNvPr ", '<p:cNvPr hidden="1" ', 1)


def group(body: str, *, offset: tuple[int, int], extent: tuple[int, int],
          child_offset: tuple[int, int], child_extent: tuple[int, int]) -> str:
    """A p:grpSp mapping the box its children are placed in onto the box it is drawn in."""
    return (
        '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr><a:xfrm><a:off x="{offset[0]}" y="{offset[1]}"/><a:ext cx="{extent[0]}" cy="{extent[1]}"/>'
        f'<a:chOff x="{child_offset[0]}" y="{child_offset[1]}"/>'
        f'<a:chExt cx="{child_extent[0]}" cy="{child_extent[1]}"/></a:xfrm></p:grpSpPr>'
        f"{body}</p:grpSp>"
    )


def run(text: str, *, attributes: str = "", inner: str = "") -> str:
    properties = (
        f"<a:rPr{attributes}>{inner}</a:rPr>" if inner else f"<a:rPr{attributes}/>"
    )
    return f"<a:r>{properties}<a:t>{text}</a:t></a:r>"


def cell(
    text: str = "",
    *,
    inner: str = "",
    anchor: str = "",
    attributes: str = "",
    runs: str = "",
    paragraph_properties: str = "",
) -> str:
    """One a:tc, the cell every table rule addresses by row and column."""
    body = runs if runs else (run(text) if text else "")
    anchored = f' anchor="{anchor}"' if anchor else ""
    properties = (
        f"<a:tcPr{anchored}>{inner}</a:tcPr>"
        if inner
        else f"<a:tcPr{anchored}/>"
    )
    return (
        f"<a:tc{attributes}><a:txBody><a:bodyPr/>"
        f"<a:p>{paragraph_properties}{body}</a:p></a:txBody>"
        f"{properties}</a:tc>"
    )


def row(cells: str, *, height: int = CM) -> str:
    return f'<a:tr h="{height}">{cells}</a:tr>'


def table(
    rows: str,
    *,
    attributes: str = "",
    inner: str = "",
    columns: int = 2,
    column_width: int = 2 * CM,
) -> str:
    grid = "".join(f'<a:gridCol w="{column_width}"/>' for _ in range(columns))
    properties = (
        f"<a:tblPr{attributes}>{inner}</a:tblPr>"
        if inner
        else f"<a:tblPr{attributes}/>"
    )
    return (
        f"<a:tbl>{properties}<a:tblGrid>{grid}</a:tblGrid>{rows}</a:tbl>"
    )


def grid_table(texts: list[list[str]], **keywords: object) -> str:
    """A table stating one cell per text, laid out as the lists describe it."""
    rows = "".join(row("".join(cell(text) for text in line)) for line in texts)
    return table(rows, columns=max(len(line) for line in texts), **keywords)


def points(values: list[str]) -> str:
    return "".join(
        f'<c:pt idx="{index}"><c:v>{value}</c:v></c:pt>'
        for index, value in enumerate(values)
    )


def series(
    name: str = "",
    *,
    categories: list[str] | None = None,
    values: list[str] | None = None,
    properties: str = "",
    marker: str = "",
    labels: str = "",
    explosion: str = "",
) -> str:
    title = (
        f"<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>"
        f"<c:strCache>{points([name])}</c:strCache></c:strRef></c:tx>"
        if name
        else ""
    )
    category = (
        f"<c:cat><c:strRef><c:strCache>{points(categories)}"
        "</c:strCache></c:strRef></c:cat>"
        if categories
        else ""
    )
    value = (
        f"<c:val><c:numRef><c:numCache>{points(values)}"
        "</c:numCache></c:numRef></c:val>"
        if values
        else ""
    )
    return (
        f'<c:ser><c:idx val="0"/><c:order val="0"/>{title}{explosion}'
        f"{properties}{marker}{labels}{category}{value}</c:ser>"
    )


def axis(
    name: str,
    *,
    position: str = "b",
    deleted: str = "0",
    title: str = "",
    scaling: str = "",
    major_unit: str = "",
    gridlines: str = "",
    number_format: str = "",
    identifier: str = "1",
    crosses_axis: str = "",
    crossing: str = "",
    labels: str = "",
) -> str:
    heading = (
        f"<c:title><c:tx><c:rich><a:p>{run(title)}</a:p></c:rich></c:tx></c:title>"
        if title
        else ""
    )
    unit = f'<c:majorUnit val="{major_unit}"/>' if major_unit else ""
    formatting = (
        f'<c:numFmt formatCode="{number_format}" sourceLinked="0"/>'
        if number_format
        else ""
    )
    crossed = f'<c:crossAx val="{crosses_axis}"/>' if crosses_axis else ""
    crosses = f'<c:crosses val="{crossing}"/>' if crossing else ""
    label_position = f'<c:tickLblPos val="{labels}"/>' if labels else ""
    return (
        f'<c:{name}><c:axId val="{identifier}"/><c:scaling>{scaling}</c:scaling>'
        f'<c:delete val="{deleted}"/><c:axPos val="{position}"/>'
        f"{formatting}{gridlines}{heading}{label_position}{crossed}{crosses}{unit}</c:{name}>"
    )


def chart(
    plot: str,
    *,
    title: str = "",
    auto_title_deleted: str = "",
    axes: str = "",
    legend: str = "",
) -> str:
    heading = (
        f"<c:title><c:tx><c:rich><a:p>{run(title)}</a:p></c:rich></c:tx></c:title>"
        if title
        else ""
    )
    deleted = (
        f'<c:autoTitleDeleted val="{auto_title_deleted}"/>'
        if auto_title_deleted
        else ""
    )
    return (
        f"<c:chart>{heading}{deleted}"
        f"<c:plotArea><c:layout/>{plot}{axes}</c:plotArea>{legend}"
        "</c:chart>"
    )


def bar_chart(inner: str = "", *, grouping: str = "clustered") -> str:
    return (
        f'<c:barChart><c:barDir val="col"/><c:grouping val="{grouping}"/>'
        f"{inner or series('销量', categories=['一月', '二月'], values=['4', '7'])}"
        "</c:barChart>"
    )


OFFICE_2007_APP = (
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    "<Application>Microsoft Office PowerPoint</Application><AppVersion>12.0000</AppVersion></Properties>"
)
"""Extended properties claiming PowerPoint 2007, as ``presentation(app=...)`` takes them."""


class SeedContext:
    """The scorer context a seed-comparing check reads: the seed document alone."""

    def __init__(self, seed: OpenXmlPackage) -> None:
        self.seed = seed

    def seed_document(self) -> OpenXmlPackage:
        return self.seed

    def find_question_file(self, name: str) -> Path | None:
        return None


class ChartTableCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        (self.root / "oracle").mkdir()
        self._count = 0

    def presentation(
        self,
        slides: list[str],
        *,
        charts: dict[int, str] | None = None,
        table_styles: str = "",
        media: dict[str, bytes] | None = None,
        slide_rels: list[str] | None = None,
        master: str = "",
        theme: str = THEME,
        app: str = "",
    ) -> OpenXmlPackage:
        """Build a deck holding the given slide shape trees.

        ``charts`` gives the chart part a slide draws, keyed by the slide's
        one-based position, and the frame that draws it is expected in that
        slide's own body. ``master`` puts every slide on one layout and
        master whose theme is :data:`THEME`, and is the master's
        ``p:txStyles`` content. ``app`` is the deck's ``docProps/app.xml``.
        """
        self._count += 1
        path = self.root / "oracle" / f"deck{self._count}.pptx"
        slide_ids = "".join(
            f'<p:sldId id="{256 + index}" r:id="rId{index + 1}"/>'
            for index in range(len(slides))
        )
        entries = "".join(
            relationship(f"rId{index + 1}", SLIDE_TYPE, f"slides/slide{index + 1}.xml")
            for index in range(len(slides))
        )
        if table_styles:
            entries += relationship(
                "rIdStyles", TABLE_STYLES_TYPE, "tableStyles.xml"
            )
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "ppt/presentation.xml",
                f"<p:presentation {NAMESPACES}>"
                f"<p:sldIdLst>{slide_ids}</p:sldIdLst>"
                '<p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
            )
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships(entries))
            for index, body in enumerate(slides, start=1):
                archive.writestr(
                    f"ppt/slides/slide{index}.xml",
                    f"<p:sld {NAMESPACES}>{body}</p:sld>",
                )
                rels = ""
                if charts and index in charts:
                    rels += relationship(
                        "rIdChart", CHART_TYPE, f"../charts/chart{index}.xml"
                    )
                for name in media or {}:
                    rels += relationship(
                        f"rIdImage{name}", IMAGE_TYPE, f"../media/{name}"
                    )
                if slide_rels and index <= len(slide_rels):
                    rels += slide_rels[index - 1]
                if master:
                    rels += relationship(
                        "rIdLayout", f"{R}/slideLayout", "../slideLayouts/slideLayout1.xml"
                    )
                archive.writestr(
                    f"ppt/slides/_rels/slide{index}.xml.rels", relationships(rels)
                )
            for number, body in (charts or {}).items():
                archive.writestr(
                    f"ppt/charts/chart{number}.xml",
                    f"<c:chartSpace {NAMESPACES}>{body}</c:chartSpace>",
                )
                archive.writestr(
                    f"ppt/charts/_rels/chart{number}.xml.rels", relationships("")
                )
            if table_styles:
                archive.writestr(
                    "ppt/tableStyles.xml",
                    f"<a:tblStyleLst {NAMESPACES}>{table_styles}</a:tblStyleLst>",
                )
            for name, payload in (media or {}).items():
                archive.writestr(f"ppt/media/{name}", payload)
            if master:
                archive.writestr(
                    "ppt/slideLayouts/slideLayout1.xml",
                    f"<p:sldLayout {NAMESPACES}>{tree('')}</p:sldLayout>",
                )
                archive.writestr(
                    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                    relationships(
                        relationship(
                            "rIdMaster", f"{R}/slideMaster", "../slideMasters/slideMaster1.xml"
                        )
                    ),
                )
                archive.writestr(
                    "ppt/slideMasters/slideMaster1.xml",
                    f"<p:sldMaster {NAMESPACES}>{tree('')}"
                    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
                    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
                    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                    f"<p:txStyles>{master}</p:txStyles></p:sldMaster>",
                )
                archive.writestr(
                    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                    relationships(relationship("rIdTheme", f"{R}/theme", "../theme/theme1.xml")),
                )
                archive.writestr("ppt/theme/theme1.xml", theme)
            if app:
                archive.writestr("docProps/app.xml", app)
        return OpenXmlPackage(path)

    def question_file(self, name: str, payload: bytes) -> None:
        """Put a file where a task's own question folder would hold it."""
        folder = self.root / "question"
        folder.mkdir(exist_ok=True)
        (folder / name).write_bytes(payload)

    def check(self, doc: OpenXmlPackage, name: str, seed: OpenXmlPackage | None = None, **params: object) -> bool:
        spec = next(spec for spec in chart_table.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, SeedContext(seed) if seed is not None else None)


class TableContentTests(ChartTableCase):
    def test_cell_text_is_read_across_runs_and_spacing(self) -> None:
        split = run("100") + run(" Hz")
        doc = self.presentation(
            [tree(frame(table(row(cell(runs=split) + cell("刷新频率")))))]
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=1,
                column=1,
                expected_text="100 Hz",
                relation="equals",
            )
        )

    def test_cell_text_equals_rejects_a_longer_cell(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["已确认并归档"]])))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=1,
                column=1,
                expected_text="已确认",
                relation="equals",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=1,
                column=1,
                expected_text="已确认",
                relation="contains",
            )
        )

    def test_cell_text_addresses_the_stated_row_and_column(self) -> None:
        doc = self.presentation(
            [tree(frame(grid_table([["地点", "状态"], ["南侧水井", "待办"]])))]
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=2,
                column=1,
                expected_text="南侧水井",
                relation="equals",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=1,
                column=1,
                expected_text="南侧水井",
                relation="equals",
            )
        )

    def test_cell_text_beyond_the_table_finds_nothing(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["甲", "乙"]])))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=4,
                column=1,
                expected_text="甲",
            )
        )

    def test_cell_text_reads_every_table_the_slide_draws(self) -> None:
        body = frame(grid_table([["日程"]])) + frame(grid_table([["预算"]]))
        doc = self.presentation([tree(body)])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_text",
                slide=1,
                row=1,
                column=1,
                expected_text="预算",
                relation="equals",
            )
        )

    def test_dimensions_count_rows_and_the_widest_row(self) -> None:
        doc = self.presentation(
            [tree(frame(grid_table([["a", "b", "c"], ["d", "e", "f"]])))]
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_dimensions",
                slide=1,
                expected_row_count=2,
                expected_column_count=3,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_dimensions",
                slide=1,
                expected_row_count=2,
                expected_column_count=2,
            )
        )

    def test_dimensions_need_both_counts(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["a"]])))])
        self.assertFalse(
            self.check(doc, "ppt_table_dimensions", slide=1, expected_row_count=1)
        )

    def test_slide_has_table_and_a_slide_without_one(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["a"]]))), tree("")])
        self.assertTrue(self.check(doc, "ppt_slide_has_table", slide=1))
        self.assertFalse(self.check(doc, "ppt_slide_has_table", slide=2))

    def test_a_table_the_selection_pane_hides_is_not_on_the_slide(self) -> None:
        drawn = frame(grid_table([["Shown"]]))
        for body in (hidden(drawn), hidden(group(drawn, offset=(0, 0), extent=(4 * CM, 2 * CM),
                                                 child_offset=(0, 0), child_extent=(4 * CM, 2 * CM)))):
            with self.subTest(body=body[:40]):
                doc = self.presentation([tree(body)])
                self.assertFalse(self.check(doc, "ppt_slide_has_table", slide=1))
                self.assertFalse(self.check(doc, "ppt_table_cell_text", slide=1, expected_text="Shown"))
                self.assertFalse(self.check(doc, "ppt_table_position", slide=1, expected_left_cm=0))

    def test_slide_omitted_asks_the_whole_deck(self) -> None:
        doc = self.presentation([tree(""), tree(frame(grid_table([["a"]])))])
        self.assertTrue(self.check(doc, "ppt_slide_has_table"))

    def test_merged_cell_reads_the_span_the_anchor_states(self) -> None:
        merged = row(
            cell("机械直觉", attributes=' rowSpan="2"') + cell("第一段")
        ) + row(cell(attributes=' vMerge="1"') + cell("第二段"))
        doc = self.presentation([tree(frame(table(merged)))])
        self.assertTrue(
            self.check(
                doc, "ppt_table_merged_cell", slide=1, row=1, column=1, row_span=2
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_table_merged_cell", slide=1, row=1, column=1, row_span=3
            )
        )

    def test_merged_cell_defaults_to_a_single_cell(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["甲", "乙"]])))])
        self.assertTrue(
            self.check(doc, "ppt_table_merged_cell", slide=1, row=1, column=1)
        )

    def test_merged_cell_reads_a_column_span(self) -> None:
        merged = row(cell("合计", attributes=' gridSpan="2"') + cell(attributes=' hMerge="1"'))
        doc = self.presentation([tree(frame(table(merged)))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_merged_cell",
                slide=1,
                row=1,
                column=1,
                column_span=2,
            )
        )

    def test_a_merge_shows_its_anchor_text_and_hides_what_it_swallowed(self) -> None:
        # The swallowed cell keeps its text in the file; only the anchor's is drawn.
        rows = (
            row(cell("Name") + cell("Score", attributes=' gridSpan="2"') + cell("Rank", attributes=' hMerge="1"'))
            + row(cell("Ann") + cell("90") + cell("1"))
        )
        doc = self.presentation([tree(frame(table(rows, columns=3)))])
        self.assertFalse(self.check(doc, "ppt_table_contains_texts", slide=1, expected_texts=["Rank"]))
        self.assertTrue(self.check(doc, "ppt_table_contains_texts", slide=1, expected_texts=["Score", "Ann"]))
        self.assertFalse(self.check(doc, "ppt_table_cell_text", slide=1, expected_text="Rank"))
        self.assertTrue(self.check(doc, "ppt_table_cell_text", slide=1, row=1, column=3, expected_text="Score"))
        self.assertTrue(self.check(doc, "ppt_table_row_text", slide=1, index=1, expected_texts=["Name", "Score"]))
        self.assertFalse(
            self.check(doc, "ppt_table_row_text", slide=1, index=1, expected_texts=["Name", "Score", "Rank"])
        )
        self.assertTrue(
            self.check(doc, "ppt_table_row_text", slide=1, axis="column", index=3, expected_texts=["Score", "1"])
        )

    def test_a_cell_merged_down_a_column_is_read_once(self) -> None:
        rows = (
            row(cell("Region") + cell("Sales"))
            + row(cell("North", attributes=' rowSpan="2"') + cell("10"))
            + row(cell("Zzz", attributes=' vMerge="1"') + cell("20"))
            + row(cell("South") + cell("30"))
        )
        doc = self.presentation([tree(frame(table(rows)))])
        self.assertTrue(self.check(doc, "ppt_table_column_sorted", slide=1, column=1))
        self.assertTrue(
            self.check(doc, "ppt_table_row_text", slide=1, axis="column", index=1, expected_texts=["Region", "North", "South"])
        )
        self.assertTrue(self.check(doc, "ppt_table_row_text", slide=1, index=3, expected_texts=["North", "20"]))

    def test_a_blank_entry_keeps_its_cell_position(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["项目", "", "备注"], ["项目", "备注", "X"]])))])
        for index, relation, texts, answers in (
            (1, "equals", ["项目", "", "备注"], True),
            (1, "equals", ["项目", "备注"], False),
            (2, "equals", ["项目", "", "X"], False),
            (2, "contains", ["项目", "", "X"], True),
            (2, "contains", ["项目", "", "备注"], False),
            (1, "contains", ["", ""], False),
        ):
            with self.subTest(index=index, relation=relation, texts=texts):
                self.assertIs(
                    self.check(
                        doc, "ppt_table_row_text", slide=1, index=index, relation=relation, expected_texts=texts
                    ),
                    answers,
                )

    def test_a_number_column_reads_currency_and_units(self) -> None:
        def column(*values: str) -> OpenXmlPackage:
            return self.presentation([tree(frame(grid_table([["价格"], *([value] for value in values)])))])

        for values, order, answers in (
            (("¥1,200", "¥980", "¥45"), "descending", True),
            (("¥1,200", "¥980", "¥45"), "ascending", False),
            (("45元", "980元", "1200元"), "ascending", True),
            (("$-5", "-$2", "$3.50"), "ascending", True),
            (("12元/件", "8元/件"), "descending", True),
            (("5%", "12.5%"), "ascending", True),
            (("1kg", "500g"), "ascending", False),
            (("1kg", "500g"), "descending", False),
            (("¥45", "980元"), "ascending", False),
            (("第3名", "第5名"), "ascending", False),
        ):
            with self.subTest(values=values, order=order):
                self.assertIs(
                    self.check(
                        column(*values), "ppt_table_column_sorted", slide=1, column=1, order=order,
                        value_type="number",
                    ),
                    answers,
                )

    def test_a_text_column_sorts_as_the_applications_collate_it(self) -> None:
        def column(*values: str) -> OpenXmlPackage:
            return self.presentation([tree(frame(grid_table([["姓名"], *([value] for value in values)])))])

        for values, order, answers in (
            # Sort A to Z in a Chinese locale orders names by pinyin: li, wang, zhang, zhao.
            (("李四", "王五", "张三", "赵六"), "ascending", True),
            (("赵六", "张三", "王五", "李四"), "descending", True),
            (("王五", "李四", "张三", "赵六"), "ascending", False),
            # LibreOffice outside a Chinese locale sorts by radical and stroke: 弓, 木, 王, 走.
            (("张三", "李四", "王五", "赵六"), "ascending", True),
            # An accented letter sorts among its plain letters, not after z as its code does.
            (("adam", "Émile", "Fred"), "ascending", True),
            (("adam", "Fred", "Émile"), "ascending", False),
            (("New York", "Newark"), "ascending", True),
            (("Newark", "New York"), "ascending", True),
        ):
            with self.subTest(values=values, order=order):
                self.assertIs(
                    self.check(column(*values), "ppt_table_column_sorted", slide=1, column=1, order=order),
                    answers,
                )


class TableHeaderRowsTests(ChartTableCase):
    def test_header_rows_count_physical_rows(self) -> None:
        """A header cell merged down two rows is two header rows, not one drawn cell."""

        def deck(*names: str) -> OpenXmlPackage:
            header = row(cell("Product", attributes=' rowSpan="2"') + cell("Sales")) + row(
                cell(attributes=' vMerge="1"') + cell("Q1")
            )
            body = "".join(row(cell(name) + cell("1")) for name in names)
            return self.presentation([tree(frame(table(header + body)))])

        params = {"slide": 1, "column": 1, "header_rows": 2, "order": "ascending"}
        self.assertFalse(self.check(deck("Zeta", "Alpha", "Beta", "Gamma"), "ppt_table_column_sorted", **params))
        self.assertTrue(self.check(deck("Alpha", "Beta", "Gamma", "Zeta"), "ppt_table_column_sorted", **params))


class TableFormatTests(ChartTableCase):
    def test_alignment_reads_the_paragraph_the_cell_holds(self) -> None:
        centered = cell("中文名称", paragraph_properties='<a:pPr algn="ctr"/>')
        doc = self.presentation([tree(frame(table(row(centered))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_alignment",
                slide=1,
                row=1,
                column=1,
                expected_alignment="center",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_alignment",
                slide=1,
                row=1,
                column=1,
                expected_alignment="right",
            )
        )

    def test_alignment_speaks_about_every_paragraph_it_addresses(self) -> None:
        mixed = row(
            cell("甲", paragraph_properties='<a:pPr algn="ctr"/>')
            + cell("乙", paragraph_properties='<a:pPr algn="l"/>')
        )
        doc = self.presentation([tree(frame(table(mixed)))])
        self.assertFalse(
            self.check(
                doc, "ppt_table_cell_alignment", slide=1, row=1, expected_alignment="center"
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_alignment",
                slide=1,
                row=1,
                column=1,
                expected_alignment="center",
            )
        )

    def test_alignment_leaves_out_a_paragraph_showing_no_text(self) -> None:
        centred = '<a:pPr algn="ctr"/>'
        header = row(cell() + cell("Q1", paragraph_properties=centred) + cell("Q2", paragraph_properties=centred))
        doc = self.presentation([tree(frame(table(header, columns=3)))])
        self.assertTrue(self.check(doc, "ppt_table_cell_alignment", slide=1, row=1, expected_alignment="center"))
        self.assertFalse(self.check(doc, "ppt_table_cell_alignment", slide=1, row=1, column=1,
                                    expected_alignment="center"))

    def test_alignment_can_name_the_paragraph_by_its_text(self) -> None:
        paragraphs = (
            '<a:p><a:pPr algn="ctr"/>' + run("居中一行") + "</a:p>"
            '<a:p><a:pPr algn="l"/>' + run("靠左一行") + "</a:p>"
        )
        body = (
            "<a:tc><a:txBody><a:bodyPr/>"
            f"{paragraphs}</a:txBody><a:tcPr/></a:tc>"
        )
        doc = self.presentation([tree(frame(table(row(body))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_alignment",
                slide=1,
                row=1,
                column=1,
                text="居中一行",
                expected_alignment="center",
            )
        )

    def test_alignment_left_unstated_is_the_inherited_or_the_left(self) -> None:
        """LibreOffice drops ``algn="l"``, the alignment a paragraph has when nothing states one."""
        def aligned(properties: str, *, inner: str = "", master: str = "") -> OpenXmlPackage:
            body = (
                f"<a:tc><a:txBody><a:bodyPr/>{inner}<a:p>{properties}{run('甲')}</a:p></a:txBody>"
                "<a:tcPr/></a:tc>"
            )
            return self.presentation([tree(frame(table(row(body))))], master=master)

        def alignment(doc: OpenXmlPackage, expected: str) -> bool:
            return self.check(doc, "ppt_table_cell_alignment", slide=1, expected_alignment=expected)

        unstated = aligned("")
        self.assertTrue(alignment(unstated, "left"))
        self.assertFalse(alignment(unstated, "center"))
        self.assertTrue(alignment(aligned('<a:pPr defTabSz="457200"/>'), "left"))
        listed = aligned("", inner='<a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>')
        self.assertTrue(alignment(listed, "center"))
        self.assertFalse(alignment(listed, "left"))
        styled = aligned("", master='<p:otherStyle><a:lvl1pPr algn="r"/></p:otherStyle>')
        self.assertTrue(alignment(styled, "right"))
        overridden = aligned('<a:pPr algn="l"/>', master='<p:otherStyle><a:lvl1pPr algn="r"/></p:otherStyle>')
        self.assertTrue(alignment(overridden, "left"))
        self.assertFalse(alignment(aligned('<a:pPr algn="dist"/>'), "justify"))
        self.assertTrue(alignment(aligned('<a:pPr algn="just"/>'), "justify"))
        self.assertFalse(alignment(aligned('<a:pPr algn="left"/>'), "left"))

    def test_a_merged_cell_is_formatted_where_it_is_drawn(self) -> None:
        """A cell a merge swallowed draws nothing, whatever LibreOffice writes into it."""
        merged = row(
            cell("合并标题", anchor="ctr", attributes=' gridSpan="2"', paragraph_properties='<a:pPr algn="ctr"/>')
            + cell(anchor="t", attributes=' hMerge="1"')
        )
        below = row(
            cell("甲", anchor="ctr", paragraph_properties='<a:pPr algn="ctr"/>')
            + cell("乙", anchor="ctr", paragraph_properties='<a:pPr algn="ctr"/>')
        )
        doc = self.presentation([tree(frame(table(merged + below)))])
        self.assertTrue(self.check(doc, "ppt_table_cell_anchor", slide=1, expected_anchor="center"))
        self.assertFalse(self.check(doc, "ppt_table_cell_anchor", slide=1, expected_anchor="top"))
        self.assertTrue(
            self.check(doc, "ppt_table_cell_anchor", slide=1, row=1, column=2, expected_anchor="center")
        )
        self.assertTrue(self.check(doc, "ppt_table_cell_alignment", slide=1, expected_alignment="center"))
        spanning = row(cell("跨行", anchor="b", attributes=' rowSpan="2"') + cell("甲", anchor="b"))
        covered = row(cell(anchor="t", attributes=' vMerge="1"') + cell("乙", anchor="b"))
        doc = self.presentation([tree(frame(table(spanning + covered)))])
        self.assertTrue(self.check(doc, "ppt_table_cell_anchor", slide=1, expected_anchor="bottom"))
        self.assertTrue(self.check(doc, "ppt_table_cell_anchor", slide=1, row=2, expected_anchor="bottom"))

    def test_anchor_defaults_to_the_top_when_the_cell_states_none(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["甲"]])))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_anchor",
                slide=1,
                row=1,
                column=1,
                expected_anchor="top",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_anchor",
                slide=1,
                row=1,
                column=1,
                expected_anchor="center",
            )
        )

    def test_anchor_reads_the_middle_of_a_cell(self) -> None:
        centered = cell("统一重量级冠军", anchor="ctr")
        doc = self.presentation([tree(frame(table(row(centered))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_anchor",
                slide=1,
                row=1,
                column=1,
                expected_anchor="center",
            )
        )

    def test_font_reads_what_the_run_states(self) -> None:
        styled = cell(
            runs=run(
                "统一重量级冠军",
                inner='<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/>',
            )
        )
        doc = self.presentation([tree(frame(table(row(styled))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                expected_font="微软雅黑",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                expected_font="幼圆",
            )
        )

    def test_font_stated_for_one_script_does_not_answer_for_the_other(self) -> None:
        """Chinese text whose run names only a Latin face is not drawn in it: LibreOffice draws it in a
        CJK face of its own, PowerPoint in the theme's or the system's face for Chinese."""
        styled = cell(runs=run("日月潭", inner='<a:latin typeface="幼圆"/>'))
        doc = self.presentation([tree(frame(table(row(styled))))])
        for script, answers in (("east_asian", False), ("latin", True), ("", False)):
            with self.subTest(script=script):
                params = {"script": script} if script else {}
                self.assertIs(
                    self.check(
                        doc, "ppt_table_cell_font", slide=1, row=1, column=1, expected_font="幼圆", **params
                    ),
                    answers,
                )

    def test_font_without_a_script_answers_for_each_script_the_text_uses(self) -> None:
        latin = cell(
            runs=run(
                "Sun Moon Lake",
                inner='<a:latin typeface="Arial"/><a:ea typeface="宋体"/>',
            )
        )
        mixed = cell(
            runs=run(
                "Sun 日月潭",
                inner='<a:latin typeface="Arial"/><a:ea typeface="宋体"/>',
            )
        )
        doc = self.presentation([tree(frame(table(row(latin + mixed))))])
        for column, font, answers in (
            (1, "Arial", True),
            (1, "宋体", False),
            (2, "Arial", False),
            (2, "宋体", False),
        ):
            with self.subTest(column=column, font=font):
                self.assertIs(
                    self.check(
                        doc,
                        "ppt_table_cell_font",
                        slide=1,
                        row=1,
                        column=column,
                        expected_font=font,
                    ),
                    answers,
                )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                script="east_asian",
                expected_font="Arial",
            )
        )

    def test_font_named_for_latin_alone_leaves_chinese_in_the_theme_face(self) -> None:
        """python-pptx's ``font.name`` writes only ``a:latin``; the Chinese text keeps the theme's Hans face."""
        theme = THEME.replace(
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>',
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>'
            '<a:font script="Hans" typeface="等线"/>',
        )
        latin_only = cell(runs=run("日月潭", inner='<a:latin typeface="幼圆"/>'))
        both = cell(runs=run("日月潭", inner='<a:latin typeface="幼圆"/><a:ea typeface="幼圆"/>'))
        doc = self.presentation(
            [tree(frame(table(row(latin_only + both))))], master=OTHER_STYLE, theme=theme
        )
        for column, script, answers in (
            (1, "", False),
            (1, "east_asian", False),
            (1, "latin", True),
            (2, "", True),
        ):
            with self.subTest(column=column, script=script):
                params = {"script": script} if script else {}
                self.assertIs(
                    self.check(
                        doc,
                        "ppt_table_cell_font",
                        slide=1,
                        row=1,
                        column=column,
                        expected_font="幼圆",
                        **params,
                    ),
                    answers,
                )

    def test_font_speaks_about_a_whole_row(self) -> None:
        mixed = row(
            cell(runs=run("Sun", inner='<a:latin typeface="Arial"/>'))
            + cell(runs=run("Moon", inner='<a:latin typeface="Times"/>'))
        )
        doc = self.presentation([tree(frame(table(mixed)))])
        self.assertFalse(
            self.check(doc, "ppt_table_cell_font", slide=1, row=1, expected_font="Arial")
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                expected_font="Arial",
            )
        )

    def test_font_ignores_a_run_that_defers_to_the_theme(self) -> None:
        deferred = cell(runs=run("主题字体", inner='<a:latin typeface="+mn-lt"/>'))
        doc = self.presentation([tree(frame(table(row(deferred))))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                expected_font="+mn-lt",
            )
        )

    def test_font_size_converts_hundredths_of_a_point(self) -> None:
        sized = cell(runs=run("20 磅", attributes=' sz="2000"'))
        doc = self.presentation([tree(frame(table(row(sized))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_font_size",
                slide=1,
                row=1,
                column=1,
                expected_size_pt=20,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_font_size",
                slide=1,
                row=1,
                column=1,
                expected_size_pt=18,
            )
        )

    def test_font_size_takes_a_comparison(self) -> None:
        sized = cell(runs=run("大字", attributes=' sz="2400"'))
        doc = self.presentation([tree(frame(table(row(sized))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_font_size",
                slide=1,
                row=1,
                column=1,
                expected_size_pt=20,
                size_comparison="greater_than",
            )
        )

    def test_color_reads_the_fill_the_run_states(self) -> None:
        colored = cell(
            runs=run(
                "标准黄",
                inner='<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>',
            )
        )
        doc = self.presentation([tree(frame(table(row(colored))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_color",
                slide=1,
                row=1,
                column=1,
                expected_color="FFFF00",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_color",
                slide=1,
                row=1,
                column=1,
                expected_color="002060",
            )
        )

    def test_color_finds_nothing_when_no_run_states_one(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["甲"]])))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_color",
                slide=1,
                row=1,
                column=1,
                expected_color="FFFF00",
            )
        )

    def test_cell_border_reads_a_side_and_its_absence(self) -> None:
        bordered = cell(
            "边框",
            inner='<a:lnT><a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
            "</a:lnT><a:lnB><a:noFill/></a:lnB>",
        )
        doc = self.presentation([tree(frame(table(row(bordered))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_border",
                slide=1,
                row=1,
                column=1,
                side="top",
                expected_present=True,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_border",
                slide=1,
                row=1,
                column=1,
                side="bottom",
                expected_present=False,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_border",
                slide=1,
                row=1,
                column=1,
                side="bottom",
                expected_present=True,
            )
        )

    def test_a_row_or_column_no_cell_sits_at_addresses_nothing(self) -> None:
        """``row`` 0 is no row: it does not widen the rule to the whole table, negations included."""
        sides = "".join(f"<a:{side}><a:noFill/></a:{side}>" for side in ("lnL", "lnR", "lnT", "lnB"))
        plain = cell("甲", inner=f"{sides}<a:noFill/>")
        doc = self.presentation([tree(frame(table(row(plain + plain) + row(plain + plain))))])
        specs = {spec.name: spec for spec in chart_table.RULE_SPECS}
        for name, params in (
            ("ppt_table_cell_text", {"expected_text": "甲"}),
            ("ppt_table_cell_alignment", {"expected_alignment": "left"}),
            ("ppt_table_cell_anchor", {"expected_anchor": "top"}),
            ("ppt_table_cell_text_style", {"style": "bold", "expected_on": False}),
            ("ppt_table_cell_border", {"side": "bottom", "expected_present": False}),
            ("ppt_table_cell_fill", {"fill_kind": "none"}),
        ):
            for address, answers in (
                ({"row": 1, "column": 1}, True),
                ({}, True),
                ({"row": 0, "column": 0}, False),
                ({"row": 0}, False),
                ({"row": 1, "column": 0}, False),
                ({"row": "1"}, False),
            ):
                with self.subTest(name=name, address=address):
                    self.assertIs(self.check(doc, name, slide=1, **params, **address), answers)
                    if specs[name].target is not None:
                        rule = RuleDefinition(name, {"slide": 1, **params, **address}, id="t", error_message="t")
                        self.assertIs(specs[name].target(doc, rule), answers)

    def test_cell_border_reads_a_diagonal(self) -> None:
        diagonal = cell(
            "对角",
            inner='<a:lnTlToBr><a:solidFill><a:srgbClr val="000000"/>'
            "</a:solidFill></a:lnTlToBr>",
        )
        doc = self.presentation([tree(frame(table(row(diagonal))))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_cell_border",
                slide=1,
                row=1,
                column=1,
                side="diagonal_down",
                expected_present=True,
            )
        )

    def test_table_border_reads_width_in_points_and_colour(self) -> None:
        line = (
            f'<a:lnT w="{POINT // 2}"><a:solidFill><a:srgbClr val="C00000"/>'
            "</a:solidFill></a:lnT>"
        )
        rows = row(cell("甲") + cell("乙")) + row(cell("丙", inner=line) + cell("丁", inner=line))
        doc = self.presentation([tree(frame(table(rows, inner=NO_GRID)))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_border",
                slide=1,
                side="horizontal",
                expected_width_pt=0.5,
                expected_color="C00000",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_border",
                slide=1,
                side="horizontal",
                expected_width_pt=1.5,
            )
        )

    def test_table_border_needs_every_line_to_match(self) -> None:
        fill = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
        thin = f'<a:lnT w="{POINT // 2}">{fill}</a:lnT>'
        thick = f'<a:lnT w="{POINT * 3}">{fill}</a:lnT>'
        rows = row(cell("甲") + cell("乙")) + row(cell("丙", inner=thin) + cell("丁", inner=thick))
        doc = self.presentation([tree(frame(table(rows, inner=NO_GRID)))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_border",
                slide=1,
                side="horizontal",
                expected_width_pt=0.5,
            )
        )

    def test_table_border_needs_every_boundary_drawn(self) -> None:
        """One styled edge does not stand for the lines between every row."""
        line = (
            f'<a:lnB w="{int(1.5 * POINT)}"><a:solidFill><a:srgbClr val="2F75B5"/>'
            "</a:solidFill></a:lnB>"
        )
        one_edge = (
            row(cell("a", inner=line) + cell("b"))
            + row(cell("c") + cell("d"))
            + row(cell("e") + cell("f"))
        )
        every_edge = "".join(
            row(cell(text, inner=line) + cell(text, inner=line)) for text in "ab"
        ) + row(cell("e") + cell("f"))
        for rows, drawn in ((one_edge, False), (every_edge, True)):
            with self.subTest(drawn=drawn):
                doc = self.presentation([tree(frame(table(rows, inner=NO_GRID)))])
                self.assertIs(
                    self.check(
                        doc,
                        "ppt_table_border",
                        slide=1,
                        side="horizontal",
                        expected_width_pt=1.5,
                        expected_color="#2F75B5",
                    ),
                    drawn,
                )

    def test_table_border_reads_the_lines_between_not_the_outline(self) -> None:
        """The outer edge is not between columns, a merged cell has no line inside it, and the
        lines a cell the merge swallowed states are not drawn: the merged cell's are."""
        fill = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
        inner = f'<a:lnR w="{POINT}">{fill}</a:lnR>'
        outer = f'<a:lnL w="{POINT * 6}">{fill}</a:lnL>'
        swallowed = f'<a:lnR w="{POINT * 3}">{fill}</a:lnR>'
        merged = row(
            cell("合并", attributes=' gridSpan="2"', inner=outer + inner)
            + cell(attributes=' hMerge="1"', inner=swallowed)
            + cell("乙")
        ) + row(cell("丙", inner=outer + inner) + cell("丁", inner=inner) + cell("戊"))
        doc = self.presentation([tree(frame(table(merged, columns=3, inner=NO_GRID)))])
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_border",
                slide=1,
                side="vertical",
                expected_width_pt=1,
            )
        )


    def test_table_border_named_by_any_name_of_its_theme_slot(self) -> None:
        """LibreOffice saves a line in the theme's Light 1 as the hex it paints, FFFFFF."""
        for colour in ('<a:schemeClr val="lt1"/>', '<a:srgbClr val="FFFFFF"/>'):
            line = f'<a:lnT w="{POINT}"><a:solidFill>{colour}</a:solidFill></a:lnT>'
            rows = row(cell("甲") + cell("乙")) + row(cell("丙", inner=line) + cell("丁", inner=line))
            doc = self.presentation([tree(frame(table(rows, inner=NO_GRID)))], master="<p:otherStyle/>")
            with self.subTest(colour=colour):
                for expected in ("lt1", "Light 1", "bg1", "背景1", "FFFFFF"):
                    self.assertTrue(
                        self.check(doc, "ppt_table_border", slide=1, side="horizontal", expected_color=expected),
                        expected,
                    )
                for expected in ("dk1", "文字1", "accent1"):
                    self.assertFalse(
                        self.check(doc, "ppt_table_border", slide=1, side="horizontal", expected_color=expected),
                        expected,
                    )

    STYLE_IDS = {
        "Medium Style 2 - Accent 1": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        "No Style, No Grid": "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
        "No Style, Table Grid": "{5940675A-B579-460E-94D1-54222C63F5DA}",
    }

    def styled_deck(self, style: str, rows: str, *, attributes: str = ' firstRow="1" bandRow="1"') -> OpenXmlPackage:
        style_id = self.STYLE_IDS.get(style, style)
        return self.presentation(
            [tree(frame(table(rows, attributes=attributes, inner=f"<a:tableStyleId>{style_id}</a:tableStyleId>")))],
            master="<p:otherStyle/>",
        )

    def test_a_table_style_draws_the_lines_a_cell_leaves_unstated(self) -> None:
        rows = row(cell("甲") + cell("乙")) + row(cell("丙") + cell("丁"))
        cases = (("No Style, Table Grid", True), ("Medium Style 2 - Accent 1", True), ("No Style, No Grid", False))
        for style, drawn in cases:
            with self.subTest(style=style):
                doc = self.styled_deck(style, rows)
                for side in ("left", "top", "bottom"):
                    self.assertIs(
                        self.check(doc, "ppt_table_cell_border", slide=1, row=2, column=2, side=side,
                                   expected_present=True),
                        drawn,
                    )
                    self.assertIs(
                        self.check(doc, "ppt_table_cell_border", slide=1, row=2, column=2, side=side,
                                   expected_present=False),
                        not drawn,
                    )
                self.assertIs(
                    self.check(doc, "ppt_table_border", slide=1, side="horizontal", expected_width_pt=1),
                    drawn,
                )
        # Medium Style 2 draws its grid in white.
        doc = self.styled_deck("Medium Style 2 - Accent 1", rows)
        self.assertTrue(self.check(doc, "ppt_table_border", slide=1, side="vertical", expected_color="FFFFFF"))
        self.assertFalse(self.check(doc, "ppt_table_border", slide=1, side="vertical", expected_color="000000"))

    def test_a_line_in_the_colour_of_the_cells_it_divides_is_not_seen(self) -> None:
        white = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
        black = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
        rows = row(cell("标题") + cell("数量") + cell("备注")) + "".join(
            row("".join(cell(text, inner=white) for text in texts)) for texts in (("甲", "乙", "丙"), ("丁", "戊", "己"))
        )
        # Medium Style 2 draws its inside lines in white, which vanish between white cells.
        doc = self.styled_deck("Medium Style 2 - Accent 1", rows)
        for side in ("bottom", "right"):
            with self.subTest(side=side):
                self.assertFalse(self.check(doc, "ppt_table_cell_border", slide=1, row=2, column=2, side=side,
                                            expected_present=True))
                self.assertTrue(self.check(doc, "ppt_table_cell_border", slide=1, row=2, column=2, side=side,
                                           expected_present=False))
        # Half over a white cell, the white line only seems to extend that cell: beside the accent header
        # it draws no line between the two, and on an outer edge none either.
        for row_number, column, side in ((1, 2, "bottom"), (2, 2, "top"), (3, 3, "bottom")):
            with self.subTest(row=row_number, column=column, side=side):
                self.assertFalse(self.check(doc, "ppt_table_cell_border", slide=1, row=row_number, column=column,
                                            side=side, expected_present=True))
                self.assertTrue(self.check(doc, "ppt_table_cell_border", slide=1, row=row_number, column=column,
                                           side=side, expected_present=False))
        self.assertFalse(self.check(doc, "ppt_table_border", slide=1, side="vertical", expected_width_pt=1))
        # Between the style's own tinted bands it shows.
        banded = self.styled_deck(
            "Medium Style 2 - Accent 1", "".join(row(cell(first) + cell(second)) for first, second in ("甲乙", "丙丁", "戊己"))
        )
        self.assertTrue(self.check(banded, "ppt_table_cell_border", slide=1, row=2, column=2, side="bottom",
                                   expected_present=True))
        # A rule naming the colour reads the line as stated.
        self.assertTrue(self.check(doc, "ppt_table_border", slide=1, side="vertical", expected_color="FFFFFF"))

        def bottom_of(stated: str, below: str = "") -> OpenXmlPackage:
            return self.styled_deck(
                "Medium Style 2 - Accent 1",
                row(cell("标题") + cell("数量") + cell("备注"))
                + row(cell("甲", inner=white) + cell("乙", inner=f"{stated}{white}") + cell("丙", inner=white))
                + row(cell("丁", inner=white) + cell("戊", inner=f"{below}{white}") + cell("己", inner=white)),
            )

        # Stated on both cells, as PowerPoint writes a border, the black line is drawn.
        drawn = bottom_of(f'<a:lnB w="12700">{black}</a:lnB>', f'<a:lnT w="12700">{black}</a:lnT>')
        self.assertTrue(self.check(drawn, "ppt_table_cell_border", slide=1, row=2, column=2, side="bottom",
                                   expected_present=True))
        self.assertTrue(self.check(drawn, "ppt_table_cell_border", slide=1, row=3, column=2, side="top",
                                   expected_present=True))
        self.assertFalse(self.check(drawn, "ppt_table_cell_border", slide=1, row=2, column=1, side="bottom",
                                    expected_present=True))
        # Stated on the upper cell alone, the style's white line of the cell below, as wide, is drawn over it:
        # LibreOffice draws one line on the edge, the wider, or the lower cell's.
        hidden_under = bottom_of(f'<a:lnB w="12700">{black}</a:lnB>')
        self.assertFalse(self.check(hidden_under, "ppt_table_cell_border", slide=1, row=2, column=2, side="bottom",
                                    expected_present=True))
        wider = bottom_of(f'<a:lnB w="25400">{black}</a:lnB>')
        self.assertTrue(self.check(wider, "ppt_table_cell_border", slide=1, row=2, column=2, side="bottom",
                                   expected_present=True))

    def test_a_line_too_close_to_the_cells_colour_to_tell_apart_is_not_seen(self) -> None:
        def filled(colour: str) -> OpenXmlPackage:
            paint = f'<a:solidFill><a:srgbClr val="{colour}"/></a:solidFill>'
            rows = row(cell("标题") + cell("数量")) + "".join(
                row("".join(cell(text, inner=paint) for text in texts)) for texts in (("甲", "乙"), ("丙", "丁"))
            )
            return self.styled_deck("Medium Style 2 - Accent 1", rows)

        # Medium Style 2's white inside line beside cells a shade off white draws nothing to see.
        for colour, seen in (("FFFDF9", False), ("FFFEFB", False), ("D9D9D9", True)):
            with self.subTest(colour=colour):
                self.assertIs(
                    self.check(filled(colour), "ppt_table_cell_border", slide=1, row=2, column=1, side="bottom",
                               expected_present=True),
                    seen,
                )

    def test_a_built_in_style_the_deck_defines_empty_is_not_read(self) -> None:
        """LibreOffice draws the deck's own empty entry, so no style, where PowerPoint draws the built-in one."""
        style_id = self.STYLE_IDS["Medium Style 2 - Accent 1"]
        rows = row(cell("标题") + cell("数量")) + row(cell("甲") + cell("乙")) + row(cell("丙") + cell("丁"))
        doc = self.presentation(
            [tree(frame(table(rows, attributes=' firstRow="1" bandRow="1"',
                              inner=f"<a:tableStyleId>{style_id}</a:tableStyleId>")))],
            master="<p:otherStyle/>",
            table_styles=f'<a:tblStyle styleId="{style_id}" styleName="Medium Style 2 - Accent 1"/>',
        )
        for present in (True, False):
            with self.subTest(present=present):
                self.assertFalse(self.check(doc, "ppt_table_cell_border", slide=1, row=2, column=2, side="bottom",
                                            expected_present=present))
        self.assertTrue(self.check(self.styled_deck("Medium Style 2 - Accent 1", rows), "ppt_table_cell_border",
                                   slide=1, row=1, column=2, side="bottom", expected_present=True))

    def test_a_shared_edge_is_drawn_by_either_cell(self) -> None:
        red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
        rows = row(cell("甲", inner=f'<a:lnR w="{3 * POINT}">{red}</a:lnR>') + cell("乙")) + row(
            cell("丙", inner=f"<a:lnB>{red}</a:lnB>") + cell("丁")
        )
        doc = self.styled_deck("No Style, No Grid", rows)
        cases = ((1, 2, "left", True), (1, 1, "bottom", False), (2, 1, "bottom", True), (1, 2, "top", False))
        for row_number, column, side, drawn in cases:
            with self.subTest(row=row_number, column=column, side=side):
                self.assertIs(
                    self.check(doc, "ppt_table_cell_border", slide=1, row=row_number, column=column, side=side,
                               expected_present=True),
                    drawn,
                )

    def test_a_side_filled_with_nothing_is_weighed_by_its_width(self) -> None:
        """A noFill side takes part in LibreOffice's choice between the two cells, as wide as it states or as
        the style's line there, and erases the edge when chosen: python-pptx removes a border this way."""
        red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
        nothing = "<a:noFill/>"

        def edge(style: str, upper: str, lower: str) -> dict[str, bool]:
            rows = row(cell("甲", inner=upper) + cell("乙")) + row(cell("丙", inner=lower) + cell("丁"))
            doc = self.styled_deck(style, rows) if style else self.presentation([tree(frame(table(rows)))])
            return {
                present: self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=1, side="bottom",
                                    expected_present=present)
                for present in (True, False)
            }

        drawn, absent, unknown = {True: True, False: False}, {True: False, False: True}, {True: False, False: False}
        cases = (
            # The lower cell's noFill top alone removes the grid line between them; on the upper cell it gives way.
            ("No Style, Table Grid", "", f"<a:lnT>{nothing}</a:lnT>", absent),
            ("No Style, Table Grid", f"<a:lnB>{nothing}</a:lnB>", "", drawn),
            ("Medium Style 2 - Accent 1", "", f"<a:lnT>{nothing}</a:lnT>", absent),
            # A red line no wider than the noFill side across the edge is erased by it; a wider one shows.
            ("No Style, Table Grid", f'<a:lnB w="{POINT}">{red}</a:lnB>', f"<a:lnT>{nothing}</a:lnT>", absent),
            ("No Style, Table Grid", f'<a:lnB w="{2 * POINT}">{red}</a:lnB>', f"<a:lnT>{nothing}</a:lnT>", drawn),
            ("No Style, No Grid", f'<a:lnB w="{POINT}">{red}</a:lnB>', f"<a:lnT>{nothing}</a:lnT>", drawn),
            (
                "No Style, No Grid",
                f'<a:lnB w="{2 * POINT}">{red}</a:lnB>',
                f'<a:lnT w="{2 * POINT}">{nothing}</a:lnT>',
                absent,
            ),
            ("No Style, No Grid", f'<a:lnB w="{POINT}">{red}</a:lnB>', f'<a:lnT w="{2 * POINT}"/>', absent),
            # Naming no style, a noFill side stating no width is none in PowerPoint and LibreOffice's 1 pt line.
            ("", f'<a:lnB w="{POINT}">{red}</a:lnB>', f"<a:lnT>{nothing}</a:lnT>", unknown),
            ("", f'<a:lnB w="{3 * POINT // 2}">{red}</a:lnB>', f"<a:lnT>{nothing}</a:lnT>", drawn),
            ("", f"<a:lnB>{nothing}</a:lnB>", f'<a:lnT w="{POINT}">{red}</a:lnT>', drawn),
        )
        for style, upper, lower, expected in cases:
            with self.subTest(style=style, upper=upper, lower=lower):
                self.assertEqual(edge(style, upper, lower), expected)

    def test_a_line_stating_no_fill_takes_its_style_fill(self) -> None:
        width_only = row(cell("甲", inner=f'<a:lnR w="{3 * POINT}"/>') + cell("乙"))
        for style, drawn in (("No Style, No Grid", False), ("No Style, Table Grid", True)):
            with self.subTest(style=style):
                doc = self.styled_deck(style, width_only, attributes="")
                self.assertIs(
                    self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=1, side="right",
                               expected_present=True),
                    drawn,
                )

    def test_an_unreadable_table_style_leaves_an_unstated_side_unknown(self) -> None:
        doc = self.styled_deck("{00000000-0000-0000-0000-000000000000}", row(cell("甲") + cell("乙")))
        for present in (True, False):
            with self.subTest(present=present):
                self.assertFalse(
                    self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=1, side="right",
                               expected_present=present)
                )
        self.assertFalse(self.check(doc, "ppt_table_cell_color", slide=1, row=1, column=1, expected_color="000000"))

    def test_a_table_naming_no_style_leaves_an_unstated_side_unknown(self) -> None:
        """PowerPoint draws no line there and LibreOffice a thin black one, which its save writes out."""
        black = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
        rows = row(cell("甲", inner=f'<a:lnB w="{POINT}">{black}</a:lnB>') + cell("乙")) + row(
            cell("丙", inner=f'<a:lnT w="{POINT}">{black}</a:lnT>') + cell("丁")
        )
        doc = self.presentation([tree(frame(table(rows)))])
        specs = {spec.name: spec for spec in chart_table.RULE_SPECS}

        def target(name: str, **params: object) -> bool:
            return specs[name].target(doc, RuleDefinition("r", {"slide": 1, **params}, id="t", error_message="t"))

        for present in (True, False):
            with self.subTest(present=present):
                self.assertFalse(self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=2, side="bottom",
                                            expected_present=present))
        # Both cells state the edge between them; neither application draws an unstated diagonal.
        self.assertTrue(self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=1, side="bottom",
                                   expected_present=True))
        self.assertTrue(self.check(doc, "ppt_table_cell_border", slide=1, row=1, column=1, side="diagonal_down",
                                   expected_present=False))
        self.assertFalse(self.check(doc, "ppt_table_border", slide=1, side="horizontal", expected_width_pt=1))
        self.assertTrue(target("ppt_table_cell_border", row=1, column=1, side="bottom"))
        self.assertFalse(target("ppt_table_cell_border", row=1, column=2, side="bottom"))
        self.assertFalse(target("ppt_table_cell_border", row=1, column=1, side="top"))
        self.assertFalse(target("ppt_table_border", side="horizontal"))
        stated = self.presentation([tree(frame(table(rows, inner=NO_GRID)))])
        self.assertTrue(specs["ppt_table_border"].target(
            stated, RuleDefinition("r", {"slide": 1, "side": "horizontal"}, id="t", error_message="t")
        ))

    def test_a_table_style_sets_the_text_colour_a_run_leaves_unstated(self) -> None:
        rows = row(cell("标题") + cell("数量")) + row(cell("苹果") + cell(runs=run("3", inner=(
            '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
        ))))
        doc = self.styled_deck("Medium Style 2 - Accent 1", rows)
        for color in ("FFFFFF", "bg1", "lt1"):
            with self.subTest(color=color):
                self.assertTrue(self.check(doc, "ppt_table_cell_color", slide=1, row=1, expected_color=color))
        self.assertFalse(self.check(doc, "ppt_table_cell_color", slide=1, row=2, column=1, expected_color="FFFFFF"))
        self.assertTrue(self.check(doc, "ppt_table_cell_color", slide=1, row=2, column=1, expected_color="000000"))
        self.assertTrue(self.check(doc, "ppt_table_cell_color", slide=1, row=2, column=2, expected_color="FF0000"))


class TableLayoutTests(ChartTableCase):
    def test_row_height_reads_each_rows_declared_height(self) -> None:
        rows = row(cell("甲"), height=int(1.2 * CM)) + row(cell("乙"), height=CM)
        doc = self.presentation([tree(frame(table(rows, columns=1)))])
        self.assertTrue(
            self.check(doc, "ppt_table_row_height", slide=1, expected_height_cm=1.2)
        )
        self.assertFalse(
            self.check(doc, "ppt_table_row_height", slide=1, expected_height_cm=1.5)
        )

    def test_size_reads_the_grid_in_centimetres(self) -> None:
        rows = row(cell("甲") + cell("乙"), height=2 * CM) + row(
            cell("丙") + cell("丁"), height=4 * CM
        )
        doc = self.presentation(
            [
                tree(
                    frame(
                        table(rows, column_width=4 * CM),
                        geometry=transform(cx=8 * CM, cy=6 * CM),
                    )
                )
            ]
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_size",
                slide=1,
                expected_width_cm=8,
                expected_height_cm=6,
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_table_size", slide=1, expected_height_cm=5)
        )

    def test_size_asserts_only_the_dimension_it_states(self) -> None:
        doc = self.presentation(
            [tree(frame(grid_table([["甲", "乙"]], column_width=4 * CM)))]
        )
        self.assertTrue(
            self.check(doc, "ppt_table_size", slide=1, expected_width_cm=8)
        )

    def test_size_is_not_the_frame_resized_alone(self) -> None:
        """PowerPoint draws the grid, so a frame-only resize leaves the table as it was."""
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        drawn = slide.shapes.add_table(3, 3, Cm(2), Cm(2), Cm(9), Cm(3))
        drawn.width, drawn.height = Cm(16), Cm(4.5)
        frame_only = self.root / "oracle" / "frame_only.pptx"
        presentation.save(frame_only)
        for column in drawn.table.columns:
            column.width = Cm(16) // 3
        for line in drawn.table.rows:
            line.height = Cm(1.5)
        resized = self.root / "oracle" / "resized.pptx"
        presentation.save(resized)
        for path, sized in ((frame_only, False), (resized, True)):
            with self.subTest(path=path.name):
                self.assertIs(
                    self.check(
                        OpenXmlPackage(path),
                        "ppt_table_size",
                        slide=1,
                        expected_width_cm=16,
                        expected_height_cm=4.5,
                    ),
                    sized,
                )

    def test_size_reads_the_height_rows_grow_to_fit_their_text(self) -> None:
        """LibreOffice keeps a row's stated height and writes the height its text grows the table to into the frame."""
        rows = "".join(
            row(
                cell(runs=run(f"第{number}行内容", attributes=' sz="2400"'))
                + cell(runs=run("说明", attributes=' sz="2400"')),
                height=CM // 2,
            )
            for number in range(4)
        )

        def drawn(height: float) -> OpenXmlPackage:
            return self.presentation(
                [tree(frame(table(rows, column_width=6 * CM), geometry=transform(cx=12 * CM, cy=int(height * CM))))]
            )

        for frame_height, answers in (
            (5.08, {2: False, 5.08: True}),
            # A frame the rows cannot be laid out at was not written by a layout.
            (8, {2: False, 5.08: False, 8: False}),
            (2, {2: False, 5.08: False}),
        ):
            for expected, answer in answers.items():
                with self.subTest(frame=frame_height, expected=expected):
                    self.assertIs(
                        self.check(drawn(frame_height), "ppt_table_size", slide=1, expected_height_cm=expected),
                        answer,
                    )

    def test_size_is_not_a_frame_taller_than_its_text_can_grow_the_rows(self) -> None:
        rows = row(cell("甲") + cell("乙"), height=CM) * 3
        doc = self.presentation(
            [tree(frame(table(rows), geometry=transform(cx=4 * CM, cy=int(4.5 * CM))))]
        )
        self.assertTrue(self.check(doc, "ppt_table_size", slide=1, expected_height_cm=3))
        self.assertFalse(self.check(doc, "ppt_table_size", slide=1, expected_height_cm=4.5))

    def test_size_is_not_a_frame_resized_alone_within_what_the_text_could_grow_to(self) -> None:
        """Text that fits its rows is drawn at their stated heights: a taller frame its text could have grown
        the rows to was still resized alone, and LibreOffice draws the table at the rows' height."""
        rows = row(cell("甲") + cell("乙"), height=CM) * 3
        doc = self.presentation(
            [tree(frame(table(rows), geometry=transform(cx=4 * CM, cy=int(3.5 * CM))))]
        )
        self.assertTrue(self.check(doc, "ppt_table_size", slide=1, expected_height_cm=3))
        self.assertFalse(self.check(doc, "ppt_table_size", slide=1, expected_height_cm=3.5))

    def test_size_needs_a_dimension_to_assert(self) -> None:
        doc = self.presentation([tree(frame(grid_table([["甲"]])))])
        self.assertFalse(self.check(doc, "ppt_table_size", slide=1))

    def test_position_reads_the_frame_corner(self) -> None:
        placed = transform(x=2 * CM, y=int(4.5 * CM))
        doc = self.presentation([tree(frame(grid_table([["甲"]]), geometry=placed))])
        self.assertTrue(
            self.check(doc, "ppt_table_position", slide=1, expected_top_cm=4.5)
        )
        self.assertTrue(
            self.check(doc, "ppt_table_position", slide=1, expected_left_cm=2)
        )
        self.assertFalse(
            self.check(doc, "ppt_table_position", slide=1, expected_top_cm=2)
        )

    def test_a_grouped_table_is_placed_where_the_group_draws_it(self) -> None:
        # The group was moved 4 cm right and 2 cm down after it was made.
        grouped = group(
            frame(grid_table([["甲"]]), geometry=transform(x=CM, y=CM)),
            offset=(5 * CM, 3 * CM), extent=(4 * CM, 2 * CM),
            child_offset=(CM, CM), child_extent=(4 * CM, 2 * CM),
        )
        doc = self.presentation([tree(grouped)])
        self.assertTrue(self.check(doc, "ppt_table_position", slide=1, expected_left_cm=5, expected_top_cm=3))
        self.assertFalse(self.check(doc, "ppt_table_position", slide=1, expected_left_cm=1, expected_top_cm=1))

    def test_column_width_speaks_about_every_column(self) -> None:
        doc = self.presentation(
            [tree(frame(grid_table([["甲", "乙"]], column_width=int(2.8 * CM))))]
        )
        self.assertTrue(
            self.check(doc, "ppt_table_column_width", slide=1, expected_width_cm=2.8)
        )
        self.assertFalse(
            self.check(doc, "ppt_table_column_width", slide=1, expected_width_cm=2.1)
        )

    def test_column_width_rejects_an_uneven_grid(self) -> None:
        uneven = (
            "<a:tbl><a:tblPr/><a:tblGrid>"
            f'<a:gridCol w="{int(2.8 * CM)}"/><a:gridCol w="{int(4.2 * CM)}"/>'
            f"</a:tblGrid>{row(cell('甲') + cell('乙'))}</a:tbl>"
        )
        doc = self.presentation([tree(frame(uneven))])
        self.assertFalse(
            self.check(doc, "ppt_table_column_width", slide=1, expected_width_cm=2.8)
        )

    def test_column_index_names_the_one_column_to_measure(self) -> None:
        uneven = (
            "<a:tbl><a:tblPr/><a:tblGrid>"
            f'<a:gridCol w="{int(2.8 * CM)}"/><a:gridCol w="{int(4.2 * CM)}"/>'
            f"</a:tblGrid>{row(cell('甲') + cell('乙'))}</a:tbl>"
        )
        doc = self.presentation([tree(frame(uneven))])

        def width(column: int, expected: float) -> bool:
            return self.check(
                doc,
                "ppt_table_column_width",
                slide=1,
                column_index=column,
                expected_width_cm=expected,
            )

        self.assertTrue(width(1, 2.8))
        self.assertTrue(width(2, 4.2))
        self.assertFalse(width(1, 4.2))
        self.assertFalse(width(3, 2.8))
        self.assertFalse(width(0, 2.8))


class ChartDataTests(ChartTableCase):
    def deck(self, body: str, *, slides: int = 1, app: str = "") -> OpenXmlPackage:
        """A deck whose first slide draws one chart part."""
        trees = [tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))]
        trees.extend(tree("") for _ in range(slides - 1))
        return self.presentation(trees, charts={1: body}, app=app)

    def test_chart_count_counts_the_parts_a_slide_draws(self) -> None:
        doc = self.deck(chart(bar_chart()), slides=2)
        self.assertTrue(
            self.check(doc, "ppt_slide_chart_count", slide=1, expected_count=1)
        )
        self.assertTrue(
            self.check(doc, "ppt_slide_chart_count", seed=doc, slide=2, expected_count=0)
        )

    def test_no_chart_holds_on_the_seeds_slide_wherever_it_now_sits(self) -> None:
        """A blank slide put in front of the one whose chart is to go moves it on; its chart is still there."""

        def title(text: str) -> str:
            return (
                f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>'
                f"<p:txBody><a:bodyPr/><a:p>{run(text)}</a:p></p:txBody></p:sp>"
            )

        drawn = frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI)
        plotted = chart(bar_chart(), title="Revenue")
        seed = self.presentation([tree(title("Overview")), tree(title("Revenue by region") + drawn)], charts={2: plotted})
        inserted = self.presentation(
            [tree(title("Overview")), tree(""), tree(title("Revenue by region") + drawn)], charts={3: plotted}
        )
        removed = self.presentation([tree(title("Overview")), tree(title("Revenue by region"))])
        none = {"slide": 2, "expected_count": 0}
        self.assertFalse(self.check(inserted, "ppt_slide_chart_count", seed=seed, **none))
        self.assertTrue(self.check(removed, "ppt_slide_chart_count", seed=seed, **none))

    def test_a_chart_the_selection_pane_hides_is_not_on_the_slide(self) -> None:
        drawn = frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI)
        doc = self.presentation([tree(hidden(drawn))], charts={1: chart(bar_chart())})
        self.assertTrue(self.check(doc, "ppt_slide_chart_count", seed=doc, slide=1, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_chart_type", slide=1, expected_type="column"))

    def test_chart_text_reads_the_title_and_the_cached_labels(self) -> None:
        doc = self.deck(
            chart(
                bar_chart(
                    series("历史线索数量", categories=["旧城门", "码头遗址"], values=["6", "8"])
                ),
                title="不同地点可见的历史线索",
                axes=axis("catAx", title="地点"),
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_text",
                slide=1,
                expected_texts=["历史线索数量", "旧城门", "地点"],
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_text", slide=1, expected_texts=["历史线索数量", "新城门"])
        )

    def test_a_series_a_chart_filter_hides_shows_no_text(self) -> None:
        hidden = series("隐藏系列", categories=["一月", "二月"], values=["1", "2"]).replace(
            "<c:ser>", '<c15:ser xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">'
        ).replace("</c:ser>", "</c15:ser>")
        filtered = (
            '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" '
            'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">'
            f"<c15:filteredBarSeries>{hidden}</c15:filteredBarSeries></c:ext></c:extLst>"
        )
        plot = bar_chart().replace("</c:barChart>", f"{filtered}</c:barChart>")
        doc = self.deck(chart(plot))
        self.assertTrue(self.check(doc, "ppt_chart_text", slide=1, expected_texts=["销量"]))
        self.assertFalse(self.check(doc, "ppt_chart_text", slide=1, expected_texts=["隐藏系列"]))
        self.assertFalse(self.check(doc, "ppt_chart_text", slide=1, chart="隐藏系列", expected_texts=["销量"]))

    def test_chart_is_named_by_a_text_it_shows(self) -> None:
        doc = self.deck(chart(bar_chart(), title="风险趋势"))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_text", slide=1, chart="风险趋势", expected_texts=["销量"]
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_chart_text", slide=1, chart="收益趋势", expected_texts=["销量"]
            )
        )

    def test_chart_type_answers_to_the_label_a_task_uses(self) -> None:
        doc = self.deck(chart(bar_chart()))
        self.assertTrue(
            self.check(doc, "ppt_chart_type", slide=1, expected_type="column")
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_type", slide=1, expected_type="line")
        )

    def test_a_bar_chart_and_a_column_chart_are_told_apart_by_direction(self) -> None:
        upright = self.deck(chart(bar_chart()))
        sideways = self.deck(chart(bar_chart().replace('val="col"', 'val="bar"')))
        undirected = self.deck(chart(bar_chart().replace('<c:barDir val="col"/>', "")))
        for doc, bar, column in ((upright, False, True), (sideways, True, False), (undirected, False, True)):
            with self.subTest(bar=bar):
                self.assertIs(self.check(doc, "ppt_chart_type", slide=1, expected_type="bar"), bar)
                self.assertIs(
                    self.check(doc, "ppt_chart_type", slide=1, expected_type="column"), column
                )

    def test_every_addressed_chart_has_to_draw_the_kind(self) -> None:
        line = (
            '<c:lineChart><c:grouping val="standard"/>'
            f"{series('销量', categories=['一月', '二月'], values=['4', '7'])}</c:lineChart>"
        )
        drawn = tree(frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI))
        # A new line chart showing the old chart's title does not convert the column chart.
        both = self.presentation(
            [drawn, drawn], charts={1: chart(bar_chart(), title="Sales"), 2: chart(line, title="Sales")}
        )
        self.assertFalse(self.check(both, "ppt_chart_type", chart="Sales", expected_type="line"))
        self.assertFalse(self.check(both, "ppt_chart_type", chart="Sales", expected_type="column"))
        self.assertTrue(self.check(both, "ppt_chart_type", slide=2, chart="Sales", expected_type="line"))
        converted = self.presentation(
            [drawn, drawn], charts={1: chart(line, title="Sales"), 2: chart(line, title="Sales")}
        )
        self.assertTrue(self.check(converted, "ppt_chart_type", chart="Sales", expected_type="line"))
        # A plot holding no series draws nothing; a combination chart draws both its kinds.
        empty_line = '<c:lineChart><c:grouping val="standard"/></c:lineChart>'
        hollow = self.deck(chart(bar_chart() + empty_line))
        self.assertFalse(self.check(hollow, "ppt_chart_type", slide=1, expected_type="line"))
        combined = self.deck(chart(bar_chart() + line))
        for kind in ("line", "column"):
            with self.subTest(kind=kind):
                self.assertTrue(self.check(combined, "ppt_chart_type", slide=1, expected_type=kind))

    def test_chart_type_rejects_a_label_no_chart_is_written_as(self) -> None:
        doc = self.deck(chart(bar_chart()))
        self.assertFalse(
            self.check(doc, "ppt_chart_type", slide=1, expected_type="柱状图")
        )

    def test_chart_grouping_reads_how_the_series_are_stacked(self) -> None:
        doc = self.deck(chart(bar_chart(grouping="percentStacked")))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_grouping", slide=1, expected_grouping="percentStacked"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_grouping", slide=1, expected_grouping="stacked")
        )

    def test_chart_grouping_left_unstated_is_the_schema_default(self) -> None:
        drawn = series("销量", values=["4"])
        for label, plot, grouping in (
            ("a bar plot with no grouping", f'<c:barChart><c:barDir val="col"/>{drawn}</c:barChart>', "clustered"),
            ("a grouping with no value", f'<c:barChart><c:barDir val="col"/><c:grouping/>{drawn}</c:barChart>',
             "clustered"),
            ("a line plot's grouping with no value", f"<c:lineChart><c:grouping/>{drawn}</c:lineChart>", "standard"),
            ("an area plot with no grouping", f"<c:areaChart>{drawn}</c:areaChart>", "standard"),
        ):
            doc = self.deck(chart(plot))
            for expected in ("clustered", "standard", "stacked"):
                with self.subTest(plot=label, expected=expected):
                    self.assertIs(
                        self.check(doc, "ppt_chart_grouping", slide=1, expected_grouping=expected),
                        expected == grouping,
                    )

    def test_chart_grouping_skips_a_plot_drawing_no_series(self) -> None:
        leftover = '<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/></c:barChart>'
        doc = self.deck(chart(bar_chart() + leftover))
        self.assertTrue(self.check(doc, "ppt_chart_grouping", slide=1, expected_grouping="clustered"))
        self.assertFalse(self.check(doc, "ppt_chart_grouping", slide=1, expected_grouping="stacked"))

    def test_scatter_style_reads_how_the_points_are_joined(self) -> None:
        def scatter(smooth: str) -> str:
            joined = series("遗产点", values=["3", "8"]).replace("</c:ser>", f"{smooth}</c:ser>")
            return f'<c:scatterChart><c:scatterStyle val="smoothMarker"/>{joined}</c:scatterChart>'

        doc = self.deck(chart(scatter('<c:smooth val="1"/>')))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_scatter_style", slide=1, expected_style="smoothMarker"
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_scatter_style", slide=1, expected_style="marker")
        )
        # A series stating no c:smooth is straight in a deck claiming PowerPoint
        # 2007; elsewhere LibreOffice smooths it and PowerPoint does not.
        for app, straight in (("", False), (OFFICE_2007_APP, True)):
            with self.subTest(app=app):
                doc = self.deck(chart(scatter("")), app=app)
                self.assertIs(
                    self.check(doc, "ppt_chart_scatter_style", slide=1, expected_style="lineMarker"), straight
                )
                self.assertFalse(self.check(doc, "ppt_chart_scatter_style", slide=1, expected_style="smoothMarker"))

    def test_series_names_read_the_cached_names(self) -> None:
        doc = self.deck(chart(bar_chart(series("同比增长率（%）", values=["3"]))))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_series_names", slide=1, expected_names=["同比增长率（%）"]
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_series_names", slide=1, expected_names=["同比增长"])
        )

    def test_category_names_read_every_cached_category(self) -> None:
        doc = self.deck(
            chart(bar_chart(series("胜场", categories=["1901", "1980", "2000"], values=["1", "2", "3"])))
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_category_names",
                slide=1,
                expected_names=["1901", "1980", "2000"],
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_chart_category_names", slide=1, expected_names=["1901", "1990"]
            )
        )

    def test_numeric_categories_are_named_by_the_labels_they_show(self) -> None:
        def numbered(values: list[str], code: str) -> OpenXmlPackage:
            categories = (
                f"<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$4</c:f><c:numCache><c:formatCode>{code}</c:formatCode>"
                f"{points(values)}</c:numCache></c:numRef></c:cat>"
            )
            body = (
                '<c:ser><c:idx val="0"/><c:order val="0"/>'
                f"{categories}<c:val><c:numRef><c:numCache>{points(['10', '20', '15'])}</c:numCache></c:numRef></c:val></c:ser>"
            )
            return self.deck(chart(bar_chart(body)))

        # python-pptx caches years given as floats as 2021.0, which General shows as 2021.
        years = numbered(["2021.0", "2022.0", "2023.0"], "General")
        self.assertTrue(self.check(years, "ppt_chart_category_names", slide=1, expected_names=["2021", "2023"]))
        self.assertTrue(self.check(years, "ppt_chart_text", slide=1, expected_texts=["2021", "2022"]))
        self.assertFalse(self.check(years, "ppt_chart_category_names", slide=1, expected_names=["2024"]))
        # Dates are cached as serial numbers and shown through the cache's format code.
        dates = numbered(["45292.0", "45323.0", "45352.0"], "yyyy\\-mm\\-dd")
        self.assertTrue(self.check(dates, "ppt_chart_category_names", slide=1, expected_names=["2024-01-01", "2024-03-01"]))
        self.assertTrue(self.check(dates, "ppt_chart_text", slide=1, expected_texts=["2024-02-01"]))
        self.assertFalse(self.check(dates, "ppt_chart_category_names", slide=1, expected_names=["45292"]))
        chinese = numbered(["45292", "45323", "45352"], 'yyyy"年"m"月"')
        self.assertTrue(self.check(chinese, "ppt_chart_category_names", slide=1, expected_names=["2024年1月", "2024年3月"]))
        # A month name is not rendered, so such a label is no name at all.
        named = numbered(["45292", "45323", "45352"], "mmm-yy")
        self.assertFalse(self.check(named, "ppt_chart_category_names", slide=1, expected_names=["45292"]))

    def test_values_read_the_numbers_the_chart_plots(self) -> None:
        doc = self.deck(
            chart(bar_chart(series("规模", categories=["甲"], values=["15", "100", "900"])))
        )
        self.assertTrue(
            self.check(doc, "ppt_chart_values", slide=1, expected_values=["15", "100", "900"])
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_values", slide=1, expected_values=["15", "101"])
        )

    def test_style_id_reads_what_the_chart_records(self) -> None:
        doc = self.deck(f'<c:style val="259"/>{chart(bar_chart())}')
        self.assertTrue(
            self.check(doc, "ppt_chart_style_id", slide=1, expected_style_id="259")
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_style_id", slide=1, expected_style_id="258")
        )

    def test_uses_color_finds_a_colour_the_chart_states(self) -> None:
        painted = series(
            "告警数",
            values=["4", "2"],
            properties='<c:spPr><a:solidFill><a:srgbClr val="00C2BE"/>'
            "</a:solidFill></c:spPr>",
        )
        doc = self.deck(chart(bar_chart(painted)))
        self.assertTrue(
            self.check(doc, "ppt_chart_uses_color", slide=1, expected_color="00C2BE")
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_uses_color", slide=1, expected_color="FF0000")
        )


    def test_uses_color_reads_only_what_the_chart_draws(self) -> None:
        red_line = '<c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'
        red_text = (
            '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill>'
            "</a:defRPr></a:pPr></a:p></c:txPr>"
        )

        def labelled(shown: str) -> str:
            return series(
                "销量", categories=["一月"], values=["4"],
                labels=f'<c:dLbls>{red_text}<c:showVal val="{shown}"/><c:showCatName val="0"/>'
                '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>',
            )

        def axed(deleted: str) -> str:
            return axis("catAx", deleted=deleted).replace("</c:catAx>", f"{red_line}</c:catAx>")

        for body, color, answers in (
            (chart(bar_chart(), axes=axed("1")), "FF0000", False),
            (chart(bar_chart(), axes=axed("0")), "FF0000", True),
            (chart(bar_chart(labelled("0"))), "00B050", False),
            (chart(bar_chart(labelled("1"))), "00B050", True),
        ):
            with self.subTest(body=body, color=color):
                self.assertIs(
                    self.check(self.deck(body), "ppt_chart_uses_color", slide=1, expected_color=color), answers
                )


class ChartFurnitureTests(ChartTableCase):
    def deck(self, body: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))],
            charts={1: body},
        )

    def test_title_shown_reads_the_title_element(self) -> None:
        doc = self.deck(chart(bar_chart(), title="季度趋势"))
        self.assertTrue(
            self.check(doc, "ppt_chart_title_shown", slide=1, expected_shown=True)
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_title_shown", slide=1, expected_shown=False)
        )

    def test_title_shown_is_false_only_once_the_automatic_one_is_deleted(self) -> None:
        automatic = self.deck(chart(bar_chart(), auto_title_deleted="0"))
        self.assertTrue(
            self.check(automatic, "ppt_chart_title_shown", slide=1, expected_shown=True)
        )
        deleted = self.deck(chart(bar_chart(), auto_title_deleted="1"))
        self.assertTrue(
            self.check(deleted, "ppt_chart_title_shown", slide=1, expected_shown=False)
        )

    def test_an_unstated_title_deletion_is_told_only_in_an_office_2007_package(self) -> None:
        # PowerPoint reads a one-series chart without c:autoTitleDeleted as showing its
        # series name; LibreOffice reads it so only in a package claiming Office 2007,
        # and elsewhere hides the title and saves the deletion.
        body = chart(bar_chart())
        unknown = self.presentation([tree(frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI))], charts={1: body})
        for shown in (True, False):
            with self.subTest(shown=shown):
                self.assertFalse(self.check(unknown, "ppt_chart_title_shown", slide=1, expected_shown=shown))
        office_2007 = self.presentation(
            [tree(frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI))], charts={1: body}, app=OFFICE_2007_APP
        )
        self.assertTrue(self.check(office_2007, "ppt_chart_title_shown", slide=1, expected_shown=True))
        self.assertFalse(self.check(office_2007, "ppt_chart_title_shown", slide=1, expected_shown=False))
        # A chart of several series has no automatic title to tell, wherever it was saved.
        several = chart(bar_chart(series("甲", values=["1"]) + series("乙", values=["2"])))
        doc = self.presentation([tree(frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI))], charts={1: several})
        self.assertTrue(self.check(doc, "ppt_chart_title_shown", slide=1, expected_shown=False))

    def test_legend_shown_reads_its_presence(self) -> None:
        shown = self.deck(chart(bar_chart(), legend='<c:legend><c:legendPos val="b"/></c:legend>'))
        self.assertTrue(
            self.check(shown, "ppt_chart_legend_shown", slide=1, expected_shown=True)
        )
        hidden = self.deck(chart(bar_chart()))
        self.assertTrue(
            self.check(hidden, "ppt_chart_legend_shown", slide=1, expected_shown=False)
        )

    def test_a_legend_has_no_deletion_to_hide_it(self) -> None:
        # The schema gives c:legend no c:delete: a legend is hidden by removing it.
        doc = self.deck(chart(bar_chart(), legend='<c:legend><c:delete val="1"/></c:legend>'))
        self.assertTrue(self.check(doc, "ppt_chart_legend_shown", slide=1, expected_shown=True))
        self.assertFalse(self.check(doc, "ppt_chart_legend_shown", slide=1, expected_shown=False))

    def test_legend_position_answers_to_a_chinese_label(self) -> None:
        doc = self.deck(
            chart(bar_chart(), legend='<c:legend><c:legendPos val="t"/></c:legend>')
        )
        self.assertTrue(
            self.check(
                doc, "ppt_chart_legend_position", slide=1, expected_position="上方"
            )
        )
        self.assertTrue(
            self.check(
                doc, "ppt_chart_legend_position", slide=1, expected_position="top"
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_chart_legend_position", slide=1, expected_position="下方"
            )
        )

    def test_legend_position_defaults_to_the_right(self) -> None:
        doc = self.deck(chart(bar_chart(), legend="<c:legend/>"))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_legend_position", slide=1, expected_position="right"
            )
        )

    def test_axis_shown_reads_the_deletion_of_the_named_axis(self) -> None:
        axes = axis("catAx") + axis("valAx", position="l", deleted="1")
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_axis_shown", slide=1, axis="value", expected_shown=False
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_shown",
                slide=1,
                axis="category",
                expected_shown=True,
            )
        )

    def test_a_deletion_stating_no_value_hides_the_axis(self) -> None:
        bare = axis("valAx", position="l").replace('<c:delete val="0"/>', "<c:delete/>")
        self.assertIn("<c:delete/>", bare)
        doc = self.deck(chart(bar_chart(), axes=axis("catAx") + bare))
        self.assertTrue(
            self.check(doc, "ppt_chart_axis_shown", slide=1, axis="value", expected_shown=False)
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_axis_shown", slide=1, axis="value", expected_shown=True)
        )

    def test_axis_shown_finds_nothing_without_such_an_axis(self) -> None:
        doc = self.deck(chart(bar_chart(), axes=axis("catAx")))
        self.assertFalse(
            self.check(
                doc, "ppt_chart_axis_shown", slide=1, axis="value", expected_shown=False
            )
        )

    def test_a_combo_chart_shows_the_kind_its_primary_axis_shows(self) -> None:
        # A secondary value axis brings a secondary category axis PowerPoint writes deleted.
        axes = (
            axis("catAx", identifier="1", title="Month") + axis("valAx", position="l", identifier="2", title="Units")
            + axis("valAx", position="r", identifier="3") + axis("catAx", identifier="4", deleted="1")
        )
        doc = self.deck(chart(bar_chart(), axes=axes))
        for kind in ("category", "value"):
            with self.subTest(axis=kind):
                self.assertTrue(self.check(doc, "ppt_chart_axis_shown", slide=1, axis=kind, expected_shown=True))
                self.assertFalse(self.check(doc, "ppt_chart_axis_shown", slide=1, axis=kind, expected_shown=False))
                self.assertTrue(self.check(doc, "ppt_chart_axis_title_shown", slide=1, axis=kind, expected_shown=True))
                self.assertFalse(self.check(doc, "ppt_chart_axis_title_shown", slide=1, axis=kind, expected_shown=False))
        hidden_axes = axis("catAx", identifier="1", deleted="1") + axis("catAx", identifier="4", deleted="1")
        hidden = self.deck(chart(bar_chart(), axes=hidden_axes))
        self.assertTrue(self.check(hidden, "ppt_chart_axis_shown", slide=1, axis="category", expected_shown=False))
        self.assertTrue(self.check(hidden, "ppt_chart_axis_title_shown", slide=1, axis="category", expected_shown=False))

    def test_a_deleted_axis_keeps_drawing_its_title(self) -> None:
        doc = self.deck(chart(bar_chart(), axes=axis("valAx", position="l", deleted="1", title="Units")))
        self.assertTrue(self.check(doc, "ppt_chart_axis_title_shown", slide=1, axis="value", expected_shown=True))
        self.assertFalse(self.check(doc, "ppt_chart_axis_title_shown", slide=1, axis="value", expected_shown=False))

    def test_axis_title_shown_looks_only_at_the_named_axis(self) -> None:
        axes = axis("catAx", title="训练周次") + axis("valAx", position="l")
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_title_shown",
                slide=1,
                axis="value",
                expected_shown=False,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_title_shown",
                slide=1,
                axis="category",
                expected_shown=True,
            )
        )

    def test_axis_title_text_is_compared_whole(self) -> None:
        axes = axis("valAx", position="l", title="每十万人报告数")
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_title_text",
                slide=1,
                axis="value",
                expected_text="每十万人报告数",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_axis_title_text",
                slide=1,
                axis="value",
                expected_text="报告数",
            )
        )

    def test_a_linked_axis_title_says_the_text_it_caches(self) -> None:
        linked = (
            "<c:title><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f><c:strCache><c:ptCount val=\"1\"/>"
            '<c:pt idx="0"><c:v>Reports</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>'
        )
        axes = axis("valAx", position="l").replace('<c:axId val="1"/>', f'<c:axId val="1"/>{linked}', 1)
        doc = self.deck(chart(bar_chart(), axes=axes))
        for text, said in (("Reports", True), ("Sheet1!$C$1Reports", False), ("Sheet1!$C$1", False)):
            with self.subTest(text=text):
                self.assertIs(
                    self.check(doc, "ppt_chart_axis_title_text", slide=1, axis="value", expected_text=text), said
                )

    def test_axis_position_reads_where_the_axis_runs(self) -> None:
        axes = axis("catAx", position="b", identifier="1", crosses_axis="2") + axis(
            "valAx", position="l", identifier="2", crosses_axis="1"
        )
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_position",
                slide=1,
                axis="category",
                expected_position="Bottom",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_axis_position",
                slide=1,
                axis="category",
                expected_position="left",
            )
        )

    def test_an_axis_deleted_without_a_value_runs_along_no_side(self) -> None:
        category = axis("catAx", position="b", identifier="1", crosses_axis="2")
        bare = category.replace('<c:delete val="0"/>', "<c:delete/>")
        self.assertIn("<c:delete/>", bare)
        value = axis("valAx", position="l", identifier="2", crosses_axis="1")
        for label, category_axis, runs in (
            ("no c:delete", category.replace('<c:delete val="0"/>', ""), True),
            ("a bare c:delete", bare, False),
        ):
            with self.subTest(category=label):
                doc = self.deck(chart(bar_chart(), axes=category_axis + value))
                self.assertIs(
                    self.check(
                        doc, "ppt_chart_axis_position", slide=1, axis="category", expected_position="bottom"
                    ),
                    runs,
                )

    def test_value_axis_scale_reads_its_bounds_and_unit(self) -> None:
        axes = axis(
            "valAx",
            position="l",
            scaling='<c:max val="80"/><c:min val="0"/>',
            major_unit="0.2",
        )
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_value_axis_scale", slide=1, expected_maximum=80
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_value_axis_scale",
                slide=1,
                expected_minimum=0,
                expected_major_unit=0.2,
            )
        )
        self.assertFalse(
            self.check(
                doc, "ppt_chart_value_axis_scale", slide=1, expected_major_unit=10
            )
        )

    def test_value_axis_scale_needs_a_bound_to_assert(self) -> None:
        doc = self.deck(chart(bar_chart(), axes=axis("valAx", position="l")))
        self.assertFalse(self.check(doc, "ppt_chart_value_axis_scale", slide=1))

    def test_gridlines_read_both_kinds_apart(self) -> None:
        axes = axis("valAx", position="l", gridlines="<c:majorGridlines/>")
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_gridlines_shown",
                slide=1,
                gridlines="major",
                expected_shown=True,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_gridlines_shown",
                slide=1,
                gridlines="minor",
                expected_shown=False,
            )
        )

    def test_gridlines_drawn_with_no_line_are_not_shown(self) -> None:
        # Format Major Gridlines > Line > No line, which LibreOffice drops on saving.
        no_line = "<c:majorGridlines><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:majorGridlines>"
        hidden = self.deck(chart(bar_chart(), axes=axis("valAx", position="l", gridlines=no_line)))
        self.assertTrue(self.check(hidden, "ppt_chart_gridlines_shown", slide=1, gridlines="major", expected_shown=False))
        self.assertFalse(self.check(hidden, "ppt_chart_gridlines_shown", slide=1, gridlines="major", expected_shown=True))
        lined = "<c:majorGridlines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"D9D9D9\"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>"
        shown = self.deck(chart(bar_chart(), axes=axis("valAx", position="l", gridlines=lined)))
        self.assertTrue(self.check(shown, "ppt_chart_gridlines_shown", slide=1, gridlines="major", expected_shown=True))

    def test_a_chart_with_no_axis_has_no_gridlines_to_hide(self) -> None:
        """A column chart turned into a pie has not hidden its gridlines."""
        pie = self.deck(chart(f'<c:pieChart><c:varyColors val="1"/>{series("销量", values=["4", "7"])}</c:pieChart>'))
        for gridlines in ("major", "minor"):
            for expected in (True, False):
                self.assertFalse(
                    self.check(pie, "ppt_chart_gridlines_shown", slide=1, gridlines=gridlines, expected_shown=expected)
                )

    def test_a_chart_with_no_bubble_has_no_bubble_size_to_hide(self) -> None:
        labels = '<c:dLbls><c:showVal val="1"/><c:showBubbleSize val="0"/></c:dLbls>'
        doc = self.deck(chart(bar_chart(series("销量", values=["4"], labels=labels))))
        for expected in (True, False):
            self.assertFalse(
                self.check(doc, "ppt_chart_data_label_content", slide=1, content="bubble_size", expected_shown=expected)
            )
        self.assertTrue(self.check(doc, "ppt_chart_data_label_content", slide=1, content="value", expected_shown=True))

    def test_data_labels_shown_asks_whether_any_content_is_written(self) -> None:
        labeled = series(
            "销量",
            values=["4"],
            labels='<c:dLbls><c:showVal val="1"/><c:showPercent val="0"/></c:dLbls>',
        )
        doc = self.deck(chart(bar_chart(labeled)))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_data_label_content",
                slide=1,
                content="value",
                expected_shown=True,
            )
        )
        # A bar has no percentage to show or leave out.
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_data_label_content",
                slide=1,
                content="percentage",
                expected_shown=False,
            )
        )

    def test_a_percentage_is_written_only_on_a_pie(self) -> None:
        """A bar has no share of a whole to label, so its showPercent writes nothing."""
        labels = '<c:dLbls><c:showVal val="0"/><c:showPercent val="1"/></c:dLbls>'
        labeled = series("销量", values=["4", "7"], labels=labels)
        pie = f'<c:pieChart><c:varyColors val="1"/>{labeled}</c:pieChart>'
        doughnut = f'<c:doughnutChart><c:varyColors val="1"/>{labeled}<c:holeSize val="50"/></c:doughnutChart>'
        # None: a bar can neither show a percentage nor leave one out.
        for plot, written in ((pie, True), (doughnut, True), (bar_chart(labeled), None)):
            with self.subTest(plot=plot[:16]):
                doc = self.deck(chart(plot))
                for expected in (True, False):
                    self.assertIs(
                        self.check(
                            doc, "ppt_chart_data_label_content", slide=1,
                            content="percentage", expected_shown=expected,
                        ),
                        written is expected,
                    )
                self.assertIs(
                    self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True),
                    written is True,
                )
        plot_level = bar_chart(series("销量", values=["4"]) + labels)
        self.assertFalse(
            self.check(
                self.deck(chart(plot_level)), "ppt_chart_data_label_content", slide=1,
                content="percentage", expected_shown=True,
            )
        )

    def test_data_labels_shown_is_false_without_any(self) -> None:
        doc = self.deck(chart(bar_chart()))
        self.assertTrue(
            self.check(
                doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=False
            )
        )


class ChartDrawingTests(ChartTableCase):
    def deck(self, body: str, *, geometry: str = "") -> OpenXmlPackage:
        return self.presentation(
            [
                tree(
                    frame(
                        "<c:chart r:id=\"rIdChart\"/>",
                        uri=CHART_URI,
                        geometry=geometry,
                    )
                )
            ],
            charts={1: body},
        )


    def test_line_dash_reads_the_series_line(self) -> None:
        dashed = series(
            "争议风险",
            values=["7"],
            properties='<c:spPr><a:ln><a:prstDash val="dash"/></a:ln></c:spPr>',
        )
        doc = self.deck(chart(bar_chart(dashed)))
        self.assertTrue(
            self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="Dash")
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="lgDash")
        )

    def test_a_drawn_line_stating_no_dash_is_solid(self) -> None:
        """LibreOffice writes a solid series line with no a:prstDash; a noFill line has no dash."""
        for line, solid in (
            ('<a:ln w="28440"><a:solidFill><a:srgbClr val="004586"/></a:solidFill><a:round/></a:ln>', True),
            ('<a:ln><a:prstDash/></a:ln>', True),
            ('<a:ln><a:noFill/></a:ln>', False),
            ('<a:ln><a:custDash><a:ds d="100000" sp="100000"/></a:custDash></a:ln>', False),
        ):
            with self.subTest(line=line):
                drawn = series("争议风险", values=["7"], properties=f"<c:spPr>{line}</c:spPr>")
                doc = self.deck(chart(bar_chart(drawn)))
                self.assertIs(self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="solid"), solid)
                self.assertFalse(self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="dash"))

    def test_line_dash_asks_only_for_a_preset_the_menu_offers(self) -> None:
        dotted = series(
            "争议风险",
            values=["7"],
            properties='<c:spPr><a:ln><a:prstDash val="sysDashDot"/></a:ln></c:spPr>',
        )
        doc = self.deck(chart(bar_chart(dotted)))
        self.assertFalse(
            self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="sysDashDot")
        )

    def test_line_dash_ignores_a_dashed_gridline(self) -> None:
        axes = axis(
            "valAx",
            position="l",
            gridlines="<c:majorGridlines><c:spPr><a:ln>"
            '<a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>',
        )
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertFalse(
            self.check(doc, "ppt_chart_line_dash", slide=1, expected_dash="dash")
        )


    def test_chart_rules_ignore_a_slide_that_draws_none(self) -> None:
        doc = self.presentation([tree("")])
        self.assertFalse(self.check(doc, "ppt_chart_type", slide=1, expected_type="bar"))
        self.assertFalse(
            self.check(doc, "ppt_chart_title_shown", slide=1, expected_shown=False)
        )

class ChartLabelPositionAndAxisFormatTests(ChartTableCase):
    def deck(self, body: str, *, app: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))],
            charts={1: body},
            app=app,
        )


    def test_a_series_own_labels_replace_its_plots(self) -> None:
        plot_labels = '<c:dLbls><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbls>'
        cases = {
            "the plot labels every series": ("", True),
            "the series deletes its labels": ('<c:dLbls><c:delete val="1"/></c:dLbls>', False),
            "the series switches its labels off": (
                '<c:dLbls><c:dLblPos val="ctr"/>' + "".join(
                    f'<c:{name} val="0"/>'
                    for name in (
                        "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"
                    )
                ) + "</c:dLbls>",
                False,
            ),
        }
        for label, (own, shown) in cases.items():
            with self.subTest(label):
                doc = self.deck(chart(bar_chart(series("销量", values=["4"], labels=own) + plot_labels)))
                self.assertIs(self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True), shown)
                self.assertIs(
                    self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=False), not shown
                )
                self.assertIs(
                    self.check(doc, "ppt_chart_data_label_content", slide=1, content="value", expected_shown=True),
                    shown,
                )
        # One point's own label shows even when its series' labels do not.
        point = '<c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>'
        doc = self.deck(chart(bar_chart(series("销量", values=["4"], labels=point))))
        self.assertTrue(self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True))

    def test_a_label_content_left_out_is_read_by_the_writer(self) -> None:
        """Left out, a content is off in a deck claiming PowerPoint 2007 and cannot be told
        elsewhere, where LibreOffice shows it and PowerPoint does not."""
        labels = '<c:dLbls><c:dLblPos val="ctr"/><c:showVal val="0"/></c:dLbls>'
        for app, hidden in (("", False), (OFFICE_2007_APP, True)):
            with self.subTest(app=app):
                doc = self.deck(chart(bar_chart(series("销量", values=["4"], labels=labels))), app=app)
                self.assertFalse(self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True))
                self.assertIs(self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=False), hidden)
                for shown, answer in ((False, hidden), (True, False)):
                    self.assertIs(
                        self.check(
                            doc, "ppt_chart_data_label_content", slide=1, content="category_name", expected_shown=shown
                        ),
                        answer,
                    )
                self.assertTrue(
                    self.check(doc, "ppt_chart_data_label_content", slide=1, content="value", expected_shown=False)
                )

    def test_a_marker_only_series_is_drawn_in_its_marker_colour(self) -> None:
        markers = series(
            "点",
            values=["4"],
            properties='<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>',
            marker='<c:marker><c:symbol val="circle"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/>'
            "</a:solidFill></c:spPr></c:marker>",
        )
        scatter = f'<c:scatterChart><c:scatterStyle val="lineMarker"/>{markers}</c:scatterChart>'
        doc = self.deck(chart(scatter))
        self.assertTrue(self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="FF0000"))
        hidden = markers.replace('<c:symbol val="circle"/>', '<c:symbol val="none"/>')
        doc = self.deck(chart(f'<c:scatterChart><c:scatterStyle val="lineMarker"/>{hidden}</c:scatterChart>'))
        self.assertFalse(self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="FF0000"))

    def test_labels_shown_without_a_position_match_none(self) -> None:
        labeled = series(
            "销量", values=["4"], labels='<c:dLbls><c:showVal val="1"/></c:dLbls>'
        )
        doc = self.deck(chart(bar_chart(labeled)))
        self.assertTrue(
            self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True)
        )

    def test_an_axis_number_format_is_read_off_the_axis_asked_about(self) -> None:
        doc = self.deck(
            chart(
                bar_chart(),
                axes=axis("catAx", number_format="yyyy-mm")
                + axis("valAx", position="l", number_format="0.00%"),
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_number_format",
                slide=1,
                axis="value",
                expected_format="0.00%",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_axis_number_format",
                slide=1,
                axis="category",
                expected_format="0.00%",
            )
        )

    def test_an_escaped_literal_is_the_same_literal_written_bare(self) -> None:
        """LibreOffice writes ``$#,##0.0B`` back as ``\\$#,##0.0\\B``; both print the same labels."""
        cases = (
            ("$#,##0.0B", "\\$#,##0.0\\B", True),
            ("$0.00", "\\$0.00", True),
            ('0.0"K"', "0.0\\K", True),
            ("0.0 K", '0.0" K"', True),
            ("0.00%", "0.00%", True),
            ("0.0E+0", "0.0\\E+0", False),
            ("0%", '0"%"', False),
            ("yyyy", "\\y\\y\\y\\y", False),
            ("$#,##0.0B", "$#,##0.0M", False),
        )
        for expected, stated, matches in cases:
            with self.subTest(expected=expected, stated=stated):
                code = stated.replace('"', "&quot;")
                doc = self.deck(chart(bar_chart(), axes=axis("valAx", position="l", number_format=code)))
                self.assertIs(
                    self.check(
                        doc, "ppt_chart_axis_number_format", slide=1, axis="value", expected_format=expected
                    ),
                    matches,
                )

    def test_an_axis_stating_no_format_matches_nothing(self) -> None:
        doc = self.deck(chart(bar_chart(), axes=axis("valAx", position="l")))
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_axis_number_format",
                slide=1,
                axis="value",
                expected_format="General",
            )
        )

    def test_an_axis_linked_to_its_source_shows_the_cached_format(self) -> None:
        values = (
            '<c:val><c:numRef><c:numCache><c:formatCode>0.0%</c:formatCode><c:ptCount val="2"/>'
            '<c:pt idx="0"><c:v>0.12</c:v></c:pt><c:pt idx="1"><c:v>0.3</c:v></c:pt></c:numCache></c:numRef></c:val>'
        )
        plot = (
            '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
            f'<c:ser><c:idx val="0"/><c:order val="0"/>{values}</c:ser>'
            '<c:axId val="1"/><c:axId val="2"/></c:barChart>'
        )

        def shown(formatting: str, expected: str) -> bool:
            value_axis = axis("valAx", position="l", identifier="2").replace("<c:axPos", f"{formatting}<c:axPos")
            doc = self.deck(chart(plot, axes=axis("catAx", identifier="1") + value_axis))
            return self.check(doc, "ppt_chart_axis_number_format", slide=1, axis="value", expected_format=expected)

        # No format of its own: the source's, in both applications.
        self.assertTrue(shown("", "0.0%"))
        # A code linked to the source: PowerPoint shows the source, LibreOffice the code.
        self.assertFalse(shown('<c:numFmt formatCode="0.00" sourceLinked="1"/>', "0.00"))
        self.assertFalse(shown('<c:numFmt formatCode="0.00" sourceLinked="1"/>', "0.0%"))
        self.assertTrue(shown('<c:numFmt formatCode="0.0%" sourceLinked="1"/>', "0.0%"))
        self.assertTrue(shown('<c:numFmt formatCode="0.00" sourceLinked="0"/>', "0.00"))


class ChartTrendlineAndFillTests(ChartTableCase):
    def deck(self, body: str) -> OpenXmlPackage:
        return self.presentation(
            [tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))],
            charts={1: body},
        )

    def test_a_trendline_is_read_off_its_own_type(self) -> None:
        fitted = series(
            "销量",
            values=["4"],
            properties='<c:trendline><c:trendlineType val="movingAvg"/></c:trendline>',
        )
        doc = self.deck(chart(bar_chart(fitted)))
        self.assertTrue(
            self.check(doc, "ppt_chart_trendline", slide=1, expected_type="movingAvg")
        )
        self.assertFalse(
            self.check(doc, "ppt_chart_trendline", slide=1, expected_type="linear")
        )

    def test_a_chart_with_no_trendline_matches_nothing(self) -> None:
        self.assertFalse(
            self.check(
                self.deck(chart(bar_chart())),
                "ppt_chart_trendline",
                slide=1,
                expected_type="linear",
            )
        )


    def test_a_surface_fill_is_read_off_its_shape_properties(self) -> None:
        body = chart(bar_chart()).replace(
            "<c:plotArea><c:layout/>",
            '<c:plotArea><c:layout/><c:spPr><a:gradFill/></c:spPr>',
        )
        doc = self.deck(body)
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_area_fill",
                slide=1,
                area="plot_area",
                fill_kind="gradient",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_area_fill",
                slide=1,
                area="plot_area",
                fill_kind="solid",
            )
        )

    def test_the_chart_area_is_filled_by_its_chart_shape_properties(self) -> None:
        """A chart surface reads ``c:spPr``; an ``a:spPr`` in the chart part fills nothing."""
        for namespace, filled in (("c", True), ("a", False)):
            with self.subTest(namespace=namespace):
                body = chart(bar_chart()) + (
                    f'<{namespace}:spPr><a:solidFill><a:srgbClr val="F4F7F9"/></a:solidFill></{namespace}:spPr>'
                )
                self.assertIs(
                    self.check(
                        self.deck(body), "ppt_chart_area_fill", slide=1, area="chart_area", fill_kind="solid"
                    ),
                    filled,
                )

    def test_a_surface_stating_no_properties_matches_no_fill(self) -> None:
        doc = self.deck(chart(bar_chart()))
        for kind in ("solid", "none"):
            with self.subTest(fill_kind=kind):
                self.assertFalse(
                    self.check(
                        doc,
                        "ppt_chart_area_fill",
                        slide=1,
                        area="plot_area",
                        fill_kind=kind,
                    )
                )

    def test_a_series_colour_can_be_picked_by_position(self) -> None:
        first = series(
            "去年",
            values=["4"],
            properties='<c:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c:spPr>',
        )
        second = series(
            "今年",
            values=["6"],
            properties='<c:spPr><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill></c:spPr>',
        )
        doc = self.deck(chart(bar_chart(first + second)))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_series_fill_color",
                slide=1,
                series_index=2,
                expected_color="0070C0",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_series_fill_color",
                slide=1,
                series_index=1,
                expected_color="0070C0",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_series_fill_color",
                slide=1,
                expected_color="0070C0",
            )
        )


class ChartTickMarkTests(ChartTableCase):
    def deck(self, body: str, *, app: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))],
            charts={1: body},
            app=app,
        )

    def test_the_tick_mark_is_read_off_its_own_element(self) -> None:
        axes = axis("valAx", position="l").replace(
            "</c:valAx>", '<c:majorTickMark val="cross"/></c:valAx>'
        )
        doc = self.deck(chart(bar_chart(), axes=axes))
        self.assertTrue(
            self.check(
                doc,
                "ppt_chart_axis_tick_mark",
                slide=1,
                axis="value",
                expected_position="cross",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "ppt_chart_axis_tick_mark",
                slide=1,
                axis="value",
                expected_position="out",
            )
        )

    def test_an_axis_stating_nothing_is_read_by_the_writer(self) -> None:
        """PowerPoint draws an unstated major tick outside and no minor tick; LibreOffice
        does so only in a deck claiming PowerPoint 2007 and crosses both elsewhere."""
        for app in ("", OFFICE_2007_APP):
            doc = self.deck(chart(bar_chart(), axes=axis("valAx", position="l")), app=app)
            for kind, drawn in (("major", "out"), ("minor", "none")):
                for position in ("out", "in", "cross", "none"):
                    with self.subTest(app=app, kind=kind, position=position):
                        self.assertIs(
                            self.check(
                                doc, "ppt_chart_axis_tick_mark", slide=1, axis="value",
                                tick_kind=kind, expected_position=position,
                            ),
                            bool(app) and position == drawn,
                        )
        bare = axis("valAx", position="l").replace("</c:valAx>", "<c:majorTickMark/></c:valAx>")
        doc = self.deck(chart(bar_chart(), axes=bare))
        self.assertTrue(
            self.check(doc, "ppt_chart_axis_tick_mark", slide=1, axis="value", expected_position="cross")
        )


OTHER_STYLE = (
    '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1400"><a:latin typeface="+mn-lt"/>'
    '<a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:otherStyle>'
)
"""A master text style for table text: 14 pt, in the theme's minor font."""


class TableStructureEffectTests(ChartTableCase):
    """A table's rows, columns and merges are what its grid and marks draw."""

    def test_dimensions_read_the_grid_not_a_stray_cell(self) -> None:
        stray = "".join(row(cell("a") + cell("b") + cell("c")) for _ in range(4))
        doc = self.presentation([tree(frame(table(stray, columns=2)))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_dimensions",
                slide=1,
                expected_row_count=4,
                expected_column_count=3,
            )
        )
        widened = self.presentation([tree(frame(table(stray, columns=3)))])
        self.assertTrue(
            self.check(
                widened,
                "ppt_table_dimensions",
                slide=1,
                expected_row_count=4,
                expected_column_count=3,
            )
        )

    def test_a_span_without_continued_cells_is_not_a_merge(self) -> None:
        bare = row(cell("a") + cell("b", attributes=' gridSpan="2"') + cell("c")) + row(
            cell("d") + cell("e") + cell("f")
        )
        doc = self.presentation([tree(frame(table(bare, columns=3)))])
        self.assertFalse(
            self.check(
                doc, "ppt_table_merged_cell", slide=1, row=1, column=2, column_span=2
            )
        )

    def test_a_python_pptx_merge_marks_every_covered_cell(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        grid = slide.shapes.add_table(3, 3, Cm(2), Cm(2), Cm(9), Cm(3)).table
        grid.cell(0, 0).merge(grid.cell(1, 1))
        path = self.root / "oracle" / "merged.pptx"
        presentation.save(path)
        doc = OpenXmlPackage(path)
        self.assertTrue(
            self.check(
                doc,
                "ppt_table_merged_cell",
                slide=1,
                row=1,
                column=1,
                row_span=2,
                column_span=2,
            )
        )
        self.assertFalse(
            self.check(doc, "ppt_table_merged_cell", slide=1, row=2, column=2)
        )


class TableTextEffectTests(ChartTableCase):
    """Every run of text a formatting rule addresses has to render as asked."""

    STYLED = (
        '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill><a:latin typeface="Arial"/>'
    )

    def split_cell_deck(self) -> OpenXmlPackage:
        runs = run("Brazil ", attributes=' sz="1100"', inner=self.STYLED) + run(
            "+ Portugal", attributes=' lang="en-US"'
        )
        return self.presentation([tree(frame(table(row(cell(runs=runs) + cell("x")))))])

    def test_an_unformatted_run_fails_every_run_rule(self) -> None:
        doc = self.split_cell_deck()
        for name, params in (
            ("ppt_table_cell_font", {"expected_font": "Arial"}),
            ("ppt_table_cell_font_size", {"expected_size_pt": 11}),
            ("ppt_table_cell_color", {"expected_color": "#2F75B5"}),
        ):
            with self.subTest(rule=name):
                self.assertFalse(self.check(doc, name, slide=1, row=1, column=1, **params))

    def test_one_formatted_cell_does_not_answer_for_the_table(self) -> None:
        sized = cell(runs=run("a", attributes=' sz="1100"'))
        rows = row(sized + cell("b")) + row(cell("c") + cell("d"))
        doc = self.presentation([tree(frame(table(rows)))])
        self.assertFalse(
            self.check(doc, "ppt_table_cell_font_size", slide=1, expected_size_pt=11)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_table_cell_font_size", slide=1, row=1, column=1, expected_size_pt=11
            )
        )

    def test_latin_text_does_not_borrow_the_east_asian_face(self) -> None:
        east_asian_only = cell(runs=run("Latin text", inner='<a:ea typeface="Arial"/>'))
        doc = self.presentation([tree(frame(table(row(east_asian_only + cell("x")))))])
        self.assertFalse(
            self.check(
                doc,
                "ppt_table_cell_font",
                slide=1,
                row=1,
                column=1,
                script="latin",
                expected_font="Arial",
            )
        )

    def test_unstated_size_and_face_come_from_the_text_styles(self) -> None:
        """A run stating nothing renders in the master text style and the theme font."""
        doc = self.presentation(
            [tree(frame(table(row(cell("甲") + cell("乙")))))], master=OTHER_STYLE
        )
        self.assertTrue(
            self.check(doc, "ppt_table_cell_font_size", slide=1, expected_size_pt=14)
        )
        self.assertTrue(
            self.check(
                doc, "ppt_table_cell_font", slide=1, script="latin", expected_font="Calibri"
            )
        )
        listed = (
            "<a:tc><a:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr>"
            '<a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle>'
            f"<a:p>{run('大字')}</a:p></a:txBody><a:tcPr/></a:tc>"
        )
        doc = self.presentation([tree(frame(table(row(listed))))], master=OTHER_STYLE)
        self.assertTrue(
            self.check(doc, "ppt_table_cell_font_size", slide=1, expected_size_pt=20)
        )

    def test_a_theme_colour_answers_to_the_hex_it_shows(self) -> None:
        themed = cell(
            runs=run("主题色", inner='<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>')
        )
        doc = self.presentation([tree(frame(table(row(themed))))], master=OTHER_STYLE)
        self.assertTrue(
            self.check(doc, "ppt_table_cell_color", slide=1, expected_color="2F75B5")
        )
        self.assertTrue(
            self.check(doc, "ppt_table_cell_color", slide=1, expected_color="accent1")
        )

    def test_python_pptx_formatting_of_every_run_passes(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        grid = slide.shapes.add_table(2, 2, Cm(2), Cm(2), Cm(9), Cm(3)).table
        for position, text in enumerate(("甲", "乙", "丙", "丁")):
            frame_text = grid.cell(position // 2, position % 2).text_frame
            frame_text.text = text
            for paragraph in frame_text.paragraphs:
                for piece in paragraph.runs:
                    piece.font.size = Pt(11)
                    piece.font.name = "Arial"
        path = self.root / "oracle" / "formatted.pptx"
        presentation.save(path)
        doc = OpenXmlPackage(path)
        self.assertTrue(
            self.check(doc, "ppt_table_cell_font_size", slide=1, expected_size_pt=11)
        )
        self.assertTrue(
            self.check(doc, "ppt_table_cell_font", slide=1, script="latin", expected_font="Arial")
        )


class ChartEffectTests(ChartTableCase):
    """A chart rule reads what the chart is drawn as, not a summary a raw edit can change."""

    def deck(self, body: str, *, master: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI))],
            charts={1: body},
            master=master,
        )

    def library_chart(self, kind: object, data: object, *, title: str = "") -> Path:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        drawn = slide.shapes.add_chart(kind, Cm(2), Cm(2), Cm(16), Cm(7), data)
        if title:
            drawn.chart.has_title = True
            drawn.chart.chart_title.text_frame.text = title
        self._count += 1
        path = self.root / "oracle" / f"library_chart{self._count}.pptx"
        presentation.save(path)
        return path

    def edited(self, path: Path, old: bytes, new: bytes) -> OpenXmlPackage:
        """A copy of a deck with one byte string of its chart part replaced."""
        self._count += 1
        target = self.root / "oracle" / f"edited{self._count}.pptx"
        with zipfile.ZipFile(path) as source, zipfile.ZipFile(target, "w") as copy:
            for name in source.namelist():
                payload = source.read(name)
                if name == "ppt/charts/chart1.xml":
                    self.assertIn(old, payload)
                    payload = payload.replace(old, new)
                copy.writestr(name, payload)
        return OpenXmlPackage(target)

    @staticmethod
    def category_data(*names: str) -> CategoryChartData:
        data = CategoryChartData()
        data.categories = ["First", "Second", "Third"]
        for number, name in enumerate(names):
            data.add_series(name, (4 + number, 7, 5))
        return data

    def test_an_untitled_chart_of_several_series_shows_no_title(self) -> None:
        several = OpenXmlPackage(
            self.library_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, self.category_data("A", "B"))
        )
        self.assertFalse(self.check(several, "ppt_chart_title_shown", slide=1, expected_shown=True))
        self.assertTrue(self.check(several, "ppt_chart_title_shown", slide=1, expected_shown=False))
        single = OpenXmlPackage(
            self.library_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, self.category_data("A"))
        )
        self.assertTrue(self.check(single, "ppt_chart_title_shown", slide=1, expected_shown=True))

    def test_a_chart_whose_frame_is_gone_is_not_on_the_slide(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        drawn = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(2), Cm(16), Cm(7), self.category_data("A")
        )
        drawn._element.getparent().remove(drawn._element)
        path = self.root / "oracle" / "frame_removed.pptx"
        presentation.save(path)
        doc = OpenXmlPackage(path)
        self.assertTrue(self.check(doc, "ppt_slide_chart_count", seed=doc, slide=1, expected_count=0))
        self.assertFalse(self.check(doc, "ppt_chart_type", slide=1, expected_type="column"))

    def test_deleting_the_slide_is_not_taking_its_chart_off_it(self) -> None:
        def deck(*, with_chart: bool = True, deleted: bool = False) -> OpenXmlPackage:
            presentation = Presentation()
            for title in ("Overview", "Quarterly sales", "Next steps"):
                slide = presentation.slides.add_slide(presentation.slide_layouts[5])
                slide.shapes.title.text = title
                if title == "Quarterly sales" and with_chart:
                    slide.shapes.add_chart(
                        XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(4), Cm(16), Cm(10), self.category_data("A")
                    )
            if deleted:
                entry = presentation.slides._sldIdLst[1]
                presentation.part.drop_rel(entry.rId)
                presentation.slides._sldIdLst.remove(entry)
            self._count += 1
            path = self.root / "oracle" / f"slides{self._count}.pptx"
            presentation.save(path)
            return OpenXmlPackage(path)

        seed = deck()
        for doc, kept_free, deck_free in (
            (seed, False, False),
            (deck(with_chart=False), True, True),
            (deck(deleted=True), False, False),
        ):
            with self.subTest(kept_free=kept_free):
                self.assertIs(self.check(doc, "ppt_slide_chart_count", seed=seed, slide=2, expected_count=0), kept_free)
                self.assertIs(self.check(doc, "ppt_slide_chart_count", seed=seed, expected_count=0), deck_free)
        # Without the seed the count none cannot tell a deleted slide from an emptied one.
        self.assertFalse(self.check(deck(with_chart=False), "ppt_slide_chart_count", slide=2, expected_count=0))
        self.assertTrue(self.check(seed, "ppt_slide_chart_count", slide=2, expected_count=1))
        self.assertFalse(self.check(seed, "ppt_slide_chart_count", seed=seed, slide=4, expected_count=0))

    def test_a_count_of_none_reads_the_slide_the_count_reads(self) -> None:
        """The slide is the submission's at that position, as for any other count: a copy the task adds is
        read as itself, so no deck passes both ways, and a slide deleted that held no chart is not missed."""

        def deck(*plan: tuple[str, bool]) -> OpenXmlPackage:
            presentation = Presentation()
            for title, charted in plan:
                slide = presentation.slides.add_slide(presentation.slide_layouts[5])
                slide.shapes.title.text = title
                slide.shapes.add_textbox(Cm(2), Cm(16), Cm(16), Cm(1)).text_frame.text = f"{title} notes"
                if charted:
                    slide.shapes.add_chart(
                        XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(4), Cm(16), Cm(10), self.category_data("A")
                    )
            self._count += 1
            path = self.root / "oracle" / f"slides{self._count}.pptx"
            presentation.save(path)
            return OpenXmlPackage(path)

        seed = deck(("Overview", False), ("Quarterly sales", True), ("Next steps", False))
        opening, sales, closing = ("Overview", False), ("Quarterly sales", True), ("Next steps", False)
        copied_free = deck(opening, sales, ("Quarterly sales", False), closing)
        copied_kept = deck(opening, sales, sales, closing)
        for doc, free in ((copied_free, True), (copied_kept, False)):
            with self.subTest(free=free):
                self.assertIs(self.check(doc, "ppt_slide_chart_count", seed=seed, slide=3, expected_count=0), free)
                self.assertIs(self.check(doc, "ppt_slide_chart_count", seed=seed, slide=3, expected_count=1), not free)
        appended = deck(("Overview", False), ("Quarterly sales", True), ("Next steps", False), ("Closing", False))
        self.assertTrue(self.check(appended, "ppt_slide_chart_count", seed=seed, slide=4, expected_count=0))
        # Over the whole deck, a deleted slide that held no chart is not missed; the charted one is.
        trimmed = deck(("Overview", False), ("Quarterly sales", False))
        self.assertTrue(self.check(trimmed, "ppt_slide_chart_count", seed=seed, expected_count=0))
        dropped = deck(("Overview", False), ("Next steps", False))
        self.assertFalse(self.check(dropped, "ppt_slide_chart_count", seed=seed, expected_count=0))

    def test_a_line_series_shows_its_line_and_markers_not_its_body_fill(self) -> None:
        def drawn(kind: object, *, fill: str = "", line: str = "", marker: str = "") -> OpenXmlPackage:
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            plotted = slide.shapes.add_chart(kind, Cm(2), Cm(2), Cm(16), Cm(7), self.category_data("A")).chart
            series = plotted.plots[0].series[0]
            if fill:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = RGBColor.from_string(fill)
            if line:
                series.format.line.color.rgb = RGBColor.from_string(line)
            if marker:
                series.marker.format.fill.solid()
                series.marker.format.fill.fore_color.rgb = RGBColor.from_string(marker)
            self._count += 1
            path = self.root / "oracle" / f"series{self._count}.pptx"
            presentation.save(path)
            return OpenXmlPackage(path)

        uses = "ppt_chart_uses_color"
        # Setting a line series' fill leaves the line, and the chart, as it was.
        line = drawn(XL_CHART_TYPE.LINE, fill="FF0000", line="0000FF")
        self.assertFalse(self.check(line, uses, slide=1, expected_color="FF0000"))
        self.assertTrue(self.check(line, uses, slide=1, expected_color="0000FF"))
        marked = drawn(XL_CHART_TYPE.LINE_MARKERS, fill="FF0000", line="0000FF", marker="00B050")
        self.assertFalse(self.check(marked, uses, slide=1, expected_color="FF0000"))
        self.assertTrue(self.check(marked, uses, slide=1, expected_color="00B050"))
        self.assertTrue(self.check(drawn(XL_CHART_TYPE.RADAR_FILLED, fill="FF0000"), uses, slide=1, expected_color="FF0000"))
        self.assertFalse(self.check(drawn(XL_CHART_TYPE.RADAR, fill="FF0000"), uses, slide=1, expected_color="FF0000"))
        self.assertTrue(
            self.check(drawn(XL_CHART_TYPE.COLUMN_CLUSTERED, fill="FF0000"), uses, slide=1, expected_color="FF0000")
        )

    def test_a_legend_placed_by_hand_sits_on_no_side(self) -> None:
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        plotted = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(2), Cm(16), Cm(7), self.category_data("A", "B")
        ).chart
        plotted.has_legend = True
        plotted.legend.position = XL_LEGEND_POSITION.BOTTOM
        plotted.legend.include_in_layout = False
        path = self.root / "oracle" / "legend.pptx"
        presentation.save(path)
        stated = OpenXmlPackage(path)
        self.assertTrue(self.check(stated, "ppt_chart_legend_position", slide=1, expected_position="bottom"))
        # Dragged to the right edge: PowerPoint keeps legendPos and writes where it was dropped.
        dragged = self.edited(
            path,
            b'<c:legendPos val="b"/>',
            b'<c:legendPos val="b"/><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
            b'<c:x val="0.82"/><c:y val="0.35"/><c:w val="0.16"/><c:h val="0.2"/></c:manualLayout></c:layout>',
        )
        for side in ("bottom", "right"):
            with self.subTest(side=side):
                self.assertFalse(self.check(dragged, "ppt_chart_legend_position", slide=1, expected_position=side))

    def test_cached_values_compare_as_numbers(self) -> None:
        data = CategoryChartData()
        data.categories = ["2024", "2025"]
        data.add_series("Revenue", (620.0, 660.5))
        doc = OpenXmlPackage(self.library_chart(XL_CHART_TYPE.LINE, data))
        self.assertTrue(
            self.check(doc, "ppt_chart_values", slide=1, expected_values=["620", "660.5"])
        )
        self.assertFalse(self.check(doc, "ppt_chart_values", slide=1, expected_values=["62"]))

    def test_the_axis_side_follows_where_it_crosses(self) -> None:
        def axes(category_position: str, crossing: str = "") -> str:
            return axis(
                "catAx", position=category_position, identifier="1", crosses_axis="2",
                crossing=crossing,
            ) + axis("valAx", position="l", identifier="2", crosses_axis="1")

        position_only = self.deck(chart(bar_chart(), axes=axes("t")))
        crossed_at_top = self.deck(chart(bar_chart(), axes=axes("b", "max")))
        for doc, top in ((position_only, False), (crossed_at_top, True)):
            with self.subTest(top=top):
                self.assertIs(
                    self.check(
                        doc, "ppt_chart_axis_position", slide=1, axis="category",
                        expected_position="top",
                    ),
                    top,
                )

    def test_labels_drawn_high_or_low_place_the_axis(self) -> None:
        def axes(labels: str, *, crossing: str = "", value_scaling: str = "") -> str:
            return axis(
                "catAx", position="t", identifier="1", crosses_axis="2",
                crossing=crossing, labels=labels,
            ) + axis(
                "valAx", position="l", identifier="2", crosses_axis="1",
                scaling=value_scaling,
            )

        reversed_values = '<c:orientation val="maxMin"/>'
        for labels, crossing, value_scaling, side in (
            ("high", "", "", "top"),
            ("low", "max", "", "bottom"),
            ("high", "", reversed_values, "bottom"),
            ("nextTo", "", "", "bottom"),
            ("none", "max", "", "top"),
        ):
            doc = self.deck(chart(bar_chart(), axes=axes(
                labels, crossing=crossing, value_scaling=value_scaling,
            )))
            for expected in ("top", "bottom"):
                with self.subTest(labels=labels, crossing=crossing, reversed=bool(value_scaling), expected=expected):
                    self.assertIs(
                        self.check(
                            doc, "ppt_chart_axis_position", slide=1, axis="category",
                            expected_position=expected,
                        ),
                        expected == side,
                    )

    def test_a_bar_chart_runs_its_categories_up_the_left(self) -> None:
        path = self.library_chart(XL_CHART_TYPE.BAR_CLUSTERED, self.category_data("A"))
        doc = OpenXmlPackage(path)
        self.assertTrue(
            self.check(doc, "ppt_chart_axis_position", slide=1, axis="category", expected_position="left")
        )
        self.assertTrue(
            self.check(doc, "ppt_chart_axis_position", slide=1, axis="value", expected_position="bottom")
        )

    def scatter(self, kind: object) -> Path:
        data = XyChartData()
        points = data.add_series("Run")
        for x, y in ((1, 2), (2, 5), (3, 4)):
            points.add_data_point(x, y)
        return self.library_chart(kind, data)

    def test_a_scatter_style_is_read_off_its_series(self) -> None:
        for kind, style in (
            (XL_CHART_TYPE.XY_SCATTER, "marker"),
            (XL_CHART_TYPE.XY_SCATTER_LINES, "lineMarker"),
            (XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, "line"),
        ):
            with self.subTest(style=style):
                doc = OpenXmlPackage(self.scatter(kind))
                self.assertTrue(
                    self.check(doc, "ppt_chart_scatter_style", slide=1, expected_style=style)
                )

    def test_a_scatter_style_edited_alone_draws_nothing_new(self) -> None:
        """python-pptx's smooth scatter keeps c:smooth 0, which is drawn straight."""
        path = self.scatter(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS)
        restyled = self.edited(
            path, b'<c:scatterStyle val="lineMarker"/>', b'<c:scatterStyle val="smoothMarker"/>'
        )
        self.assertFalse(
            self.check(restyled, "ppt_chart_scatter_style", slide=1, expected_style="smoothMarker")
        )
        smoothed = self.edited(path, b'<c:smooth val="0"/>', b'<c:smooth val="1"/>')
        self.assertTrue(
            self.check(smoothed, "ppt_chart_scatter_style", slide=1, expected_style="smooth")
        )

    def test_a_bar_series_colour_is_its_fill_not_its_outline(self) -> None:
        outlined = series(
            "S1",
            values=["3"],
            properties='<c:spPr><a:solidFill><a:srgbClr val="A5A5A5"/></a:solidFill>'
            '<a:ln w="9525"><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill></a:ln></c:spPr>',
        )
        doc = self.deck(chart(bar_chart(outlined)))
        self.assertFalse(
            self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="2F75B5")
        )
        self.assertTrue(
            self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="A5A5A5")
        )

    def test_a_line_series_colour_is_its_line(self) -> None:
        drawn = series(
            "S1",
            values=["3"],
            properties='<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="C00000"/>'
            "</a:solidFill></a:ln></c:spPr>",
        )
        doc = self.deck(chart(f"<c:lineChart><c:grouping val=\"standard\"/>{drawn}</c:lineChart>"))
        self.assertTrue(
            self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="C00000")
        )

    def test_a_theme_series_colour_answers_to_the_hex_it_shows(self) -> None:
        themed = series(
            "S1",
            values=["3"],
            properties='<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr>',
        )
        doc = self.deck(chart(bar_chart(themed)), master=OTHER_STYLE)
        self.assertTrue(
            self.check(doc, "ppt_chart_series_fill_color", slide=1, series_index=1, expected_color="#2F75B5")
        )

    def test_a_style_written_for_office_2010_is_the_same_style(self) -> None:
        compatible = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">'
            '<c14:style val="110"/></mc:Choice><mc:Fallback><c:style val="10"/></mc:Fallback>'
            "</mc:AlternateContent>"
        )
        doc = self.deck(compatible + chart(bar_chart()))
        self.assertTrue(self.check(doc, "ppt_chart_style_id", slide=1, expected_style_id="10"))
        self.assertFalse(self.check(doc, "ppt_chart_style_id", slide=1, expected_style_id="110"))


MEDIUM_STYLE_2_ACCENT_1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
"""The built-in table style python-pptx and PowerPoint give a new table."""
STYLE_ID = f"<a:tableStyleId>{MEDIUM_STYLE_2_ACCENT_1}</a:tableStyleId>"
OTHER_TEXT_STYLE = "<p:otherStyle><a:lvl1pPr/></p:otherStyle>"


LIGHT_STYLE_2_ACCENT_1 = "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}"
"""A built-in style whose header is the theme's first fill style in accent 1, over an unfilled body."""
FILLED_THEME = THEME.replace(
    "</a:fontScheme>",
    '</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    "</a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>",
)
""":data:`THEME` with the fill styles a table style's ``a:fillRef`` points into."""


def style_id(identifier: str) -> str:
    return f"<a:tableStyleId>{identifier}</a:tableStyleId>"


class TableCellFillTests(ChartTableCase):
    """A cell shows its own fill, its table style's, or the table background."""

    def styled_table(self, cells: list[list[str]] | None = None, *, attributes: str = ' firstRow="1" bandRow="1"',
                     inner: str = STYLE_ID, table_styles: str = "", theme: str = THEME) -> OpenXmlPackage:
        texts = cells or [["Head", "Head"], ["a", "b"], ["c", "d"]]
        rows = "".join(
            row("".join(item if item.startswith("<a:tc") else cell(item) for item in line)) for line in texts
        )
        body = frame(table(rows, attributes=attributes, inner=inner, columns=max(len(line) for line in texts)))
        return self.presentation([tree(body)], master=OTHER_TEXT_STYLE, table_styles=table_styles, theme=theme)

    def target(self, doc: OpenXmlPackage, **params: object) -> bool:
        spec = next(spec for spec in chart_table.RULE_SPECS if spec.name == "ppt_table_cell_fill")
        return spec.target(doc, RuleDefinition("r", {"slide": 1, **params}, id="t", error_message="t"))

    def test_every_built_in_family_is_drawn_from_its_identifier(self) -> None:
        # Light Style 2 - Accent 1 draws its header in accent 1 and leaves the body unfilled.
        light = self.styled_table(inner=style_id(LIGHT_STYLE_2_ACCENT_1), theme=FILLED_THEME)
        self.assertTrue(self.fill(light, row=1, expected_color="accent1"))
        self.assertTrue(self.fill(light, row=1, expected_color="2F75B5"))
        self.assertTrue(self.fill(light, row=2, fill_kind="none"))
        self.assertFalse(self.fill(light, row=1, fill_kind="none"))
        self.assertTrue(self.target(light, row=1))
        # Clearing the header with the cell's own noFill is rewarded.
        cleared = cell("Head", inner="<a:noFill/>")
        edited = self.styled_table([[cleared, cleared], ["a", "b"]], inner=style_id(LIGHT_STYLE_2_ACCENT_1),
                                   theme=FILLED_THEME)
        self.assertTrue(self.fill(edited, row=1, fill_kind="none"))
        # Medium Style 4 - Accent 2 tints its header, body and bands; Dark Style 1 - Accent 1 fills the body solid.
        medium = self.styled_table(inner=style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Medium Style 4"][2]))
        self.assertTrue(self.fill(medium, row=1, fill_kind="solid"))
        self.assertFalse(self.fill(medium, row=1, expected_color="accent2"))
        dark = self.styled_table(inner=style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Dark Style 1"][1]),
                                 attributes="")
        self.assertTrue(self.fill(dark, expected_color="accent1"))
        # A Dark Style 2 pair takes its header from the second accent.
        pair = self.styled_table(inner=style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Dark Style 2"][1]))
        self.assertTrue(self.fill(pair, row=1, expected_color="accent2"))

    def test_every_built_in_style_but_two_is_known(self) -> None:
        unknown = []
        for family, identifiers in chart_table.BUILT_IN_TABLE_STYLE_IDS.items():
            for identifier in identifiers:
                style = chart_table.built_in_table_style(identifier)
                if style is None:
                    unknown.append(identifier)
                    continue
                with self.subTest(family=family, identifier=identifier):
                    self.assertIsNotNone(first_child(style, "wholeTbl", ns=DRAWINGML_NS))
        self.assertEqual(sorted(unknown), sorted(chart_table.BUILT_IN_TABLE_STYLE_IDS["Dark Style 2"][2:]))

    def test_a_cell_whose_fill_cannot_be_read_is_no_task(self) -> None:
        for inner in (
            "<a:tableStyleId>{99999999-2222-3333-4444-555555555555}</a:tableStyleId>",
            style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Dark Style 2"][2]),
        ):
            with self.subTest(inner=inner):
                doc = self.styled_table(inner=inner)
                self.assertFalse(self.target(doc, row=1))
                self.assertFalse(self.target(doc))
                self.assertFalse(self.fill(doc, row=1, fill_kind="none"))
        # A cell stating its own fill is read whatever the style.
        red = cell("x", inner='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
        doc = self.styled_table([[red, "h"]], inner="<a:tableStyleId>{99999999-2222-3333-4444-555555555555}</a:tableStyleId>")
        self.assertTrue(self.target(doc, row=1, column=1))
        self.assertFalse(self.target(doc, row=1))

    def fill(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_table_cell_fill", slide=1, **params)

    def test_a_built_in_style_paints_its_header_and_bands(self) -> None:
        doc = self.styled_table()
        self.assertTrue(self.fill(doc, row=1, expected_color="2F75B5"))
        self.assertTrue(self.fill(doc, row=1, expected_color="accent1"))
        # The first row under the header is the first band, two fifths of accent 1.
        self.assertTrue(self.fill(doc, row=2, expected_color="CDD6E5"))
        self.assertTrue(self.fill(doc, row=3, expected_color="E8ECF3"))
        self.assertFalse(self.fill(doc, row=2, expected_color="2F75B5"))
        self.assertFalse(self.fill(doc, expected_color="2F75B5"))
        self.assertTrue(self.fill(doc, fill_kind="solid"))
        self.assertFalse(self.fill(doc, row=1, fill_kind="none"))

    def test_the_cells_own_fill_covers_the_style(self) -> None:
        red = cell("x", inner='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
        clear = cell("y", inner="<a:noFill/>")
        doc = self.styled_table([["Head", "Head"], [red, clear]])
        self.assertTrue(self.fill(doc, row=2, column=1, expected_color="red"))
        self.assertTrue(self.fill(doc, row=2, column=2, fill_kind="none"))
        self.assertFalse(self.fill(doc, row=2, expected_color="FF0000"))

    def test_gradient_and_theme_colours_are_read_as_painted(self) -> None:
        gradient = cell("g", inner=(
            '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent2"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>'
        ))
        doc = self.styled_table([[gradient, "h"]], attributes="", inner="")
        self.assertTrue(self.fill(doc, row=1, column=1, fill_kind="gradient", expected_color="ED7D31"))
        self.assertTrue(self.fill(doc, row=1, column=1, fill_kind="gradient", expected_color="white"))
        self.assertFalse(self.fill(doc, row=1, column=1, expected_color="ED7D31"))
        # A table naming no style paints nothing where the cell states nothing.
        self.assertTrue(self.fill(doc, row=1, column=2, fill_kind="none"))

    def test_a_custom_style_is_read_from_the_table_style_part(self) -> None:
        style = (
            '<a:tblStyle styleId="{11111111-2222-3333-4444-555555555555}" styleName="Mine">'
            '<a:wholeTbl><a:tcStyle><a:fill><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:fill>'
            "</a:tcStyle></a:wholeTbl></a:tblStyle>"
        )
        doc = self.styled_table(
            attributes="",
            inner="<a:tableStyleId>{11111111-2222-3333-4444-555555555555}</a:tableStyleId>",
            table_styles=style,
        )
        self.assertTrue(self.fill(doc, expected_color="00FF00"))

    def test_a_style_defined_nowhere_answers_neither_way(self) -> None:
        doc = self.styled_table(inner="<a:tableStyleId>{99999999-2222-3333-4444-555555555555}</a:tableStyleId>")
        self.assertFalse(self.fill(doc, row=1, expected_color="2F75B5"))
        self.assertFalse(self.fill(doc, row=1, fill_kind="none"))
        # The table background stated on the table itself still shows through.
        background = self.styled_table(
            attributes="", inner='<a:solidFill><a:srgbClr val="123456"/></a:solidFill>'
        )
        self.assertTrue(self.fill(background, expected_color="123456"))

    def test_a_merged_cell_is_read_where_it_starts_and_the_target_needs_the_cell(self) -> None:
        merged = cell("m", attributes=' gridSpan="2"')
        swallowed = cell("", attributes=' hMerge="1"', inner='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
        doc = self.styled_table([["Head", "Head"], [merged, swallowed]])
        self.assertTrue(self.fill(doc, row=2, column=2, expected_color="CDD6E5"))
        spec = next(spec for spec in chart_table.RULE_SPECS if spec.name == "ppt_table_cell_fill")
        self.assertTrue(spec.target(doc, RuleDefinition("r", {"slide": 1, "row": 2}, id="t", error_message="t")))
        self.assertFalse(spec.target(doc, RuleDefinition("r", {"slide": 1, "row": 9}, id="t", error_message="t")))

    def test_a_see_through_fill_answers_to_no_colour(self) -> None:
        # Light Style 1 - Accent 1 bands its rows in accent 1 at 20%: a pale tint, not accent 1.
        light = self.styled_table(inner=style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Light Style 1"][1]))
        self.assertFalse(self.fill(light, row=2, expected_color="accent1"))
        self.assertFalse(self.fill(light, row=2, expected_color="2F75B5"))
        self.assertTrue(self.fill(light, row=2, fill_kind="solid"))
        # LibreOffice writes the band out as the cell's own translucent fill.
        written = cell("a", inner='<a:solidFill><a:srgbClr val="2F75B5"><a:alpha val="20000"/></a:srgbClr></a:solidFill>')
        doc = self.styled_table([["Head", "Head"], [written, written]], attributes="", inner="")
        self.assertFalse(self.fill(doc, row=2, expected_color="2F75B5"))
        # A fully transparent fill paints nothing, and the table beneath shows.
        clear = cell("x", inner='<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill>')
        bare = self.styled_table([[clear, "h"]], attributes="", inner="")
        self.assertFalse(self.fill(bare, row=1, column=1, expected_color="FF0000"))
        self.assertTrue(self.fill(bare, row=1, column=1, fill_kind="none"))
        # The cell's own fill covers its style's band, so nothing is painted there either.
        banded = self.styled_table([["Head", "Head"], [clear, "b"]])
        self.assertTrue(self.fill(banded, row=2, column=1, fill_kind="none"))
        self.assertFalse(self.fill(banded, row=2, column=1, expected_color="CDD6E5"))
        self.assertTrue(self.fill(banded, row=2, column=2, expected_color="CDD6E5"))
        # Over a table background of one opaque colour the cell shows the blend of the two,
        # which is what LibreOffice writes for a Themed Style 2 band.
        veil = cell("v", inner='<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="20000"/></a:srgbClr></a:solidFill>')
        backed = self.styled_table(
            [[veil, "h"]], attributes="", inner='<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>'
        )
        for color, shown in (("5991C4", True), ("FFFFFF", False), ("2F75B5", False)):
            with self.subTest(blend=color):
                self.assertIs(self.fill(backed, row=1, column=1, expected_color=color), shown)
        # A colour stating its full opacity is the colour.
        opaque = cell("o", inner='<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="100000"/></a:srgbClr></a:solidFill>')
        self.assertTrue(
            self.fill(self.styled_table([[opaque, "h"]], attributes="", inner=""), row=1, column=1, expected_color="FF0000")
        )

    def test_bands_leave_out_the_last_column_and_the_total_row(self) -> None:
        # Medium Style 1 - Accent 1: a white table banded in accent 1 at a 20% tint, whose
        # last column and total row state no fill of their own.
        medium = style_id(chart_table.BUILT_IN_TABLE_STYLE_IDS["Medium Style 1"][1])
        texts = [["h", "h", "h", "h"], ["a", "b", "c", "d"], ["e", "f", "g", "h"]]
        columns = self.styled_table(texts, attributes=' firstRow="1" firstCol="1" lastCol="1" bandCol="1"', inner=medium)
        self.assertTrue(self.fill(columns, row=2, column=4, expected_color="FFFFFF"))
        self.assertFalse(self.fill(columns, row=2, column=4, expected_color="D5E3F0"))
        self.assertFalse(self.fill(columns, row=2, column=2, expected_color="FFFFFF"))
        # Under the header, rows 2 and 4 are first bands -- unless row 4 is the total row.
        tall = [*texts, ["i", "j", "k", "l"]]
        rows = self.styled_table(tall, attributes=' firstRow="1" lastRow="1" bandRow="1"', inner=medium)
        self.assertTrue(self.fill(rows, row=4, expected_color="FFFFFF"))
        self.assertFalse(self.fill(rows, row=2, expected_color="FFFFFF"))
        open_rows = self.styled_table(tall, attributes=' firstRow="1" bandRow="1"', inner=medium)
        self.assertFalse(self.fill(open_rows, row=4, expected_color="FFFFFF"))

    def test_libreoffice_written_fills_read_the_same(self) -> None:
        # LibreOffice drops the style and writes the colours it drew on every cell.
        header = cell("Head", inner='<a:lnL w="12240"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:lnL>'
                      '<a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill>')
        doc = self.styled_table([[header, header]], attributes="", inner="")
        self.assertTrue(self.fill(doc, row=1, expected_color="accent1"))


def defined_style(identifier: str) -> str:
    """A table style part entry for a built-in style, as PowerPoint writes every style a deck uses."""
    return (
        f'<a:tblStyle styleId="{identifier}" styleName="Built-in">'
        '<a:firstRow><a:tcTxStyle b="on"/><a:tcStyle/></a:firstRow></a:tblStyle>'
    )


class TableCellTextStyleTests(ChartTableCase):
    def deck(self, cells: str, *, attributes: str = ' firstRow="1"', inner: str = STYLE_ID,
             table_styles: str = "") -> OpenXmlPackage:
        return self.presentation(
            [tree(frame(table(cells, attributes=attributes, inner=inner)))], master=OTHER_TEXT_STYLE,
            table_styles=table_styles,
        )

    def style(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "ppt_table_cell_text_style", slide=1, **params)

    def target(self, doc: OpenXmlPackage, **params: object) -> bool:
        spec = next(spec for spec in chart_table.RULE_SPECS if spec.name == "ppt_table_cell_text_style")
        return spec.target(doc, RuleDefinition("r", {"slide": 1, **params}, id="t", error_message="t"))

    def test_a_styled_header_row_is_bold_until_its_runs_say_otherwise(self) -> None:
        doc = self.deck(row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")),
                        table_styles=defined_style(MEDIUM_STYLE_2_ACCENT_1))
        self.assertTrue(self.style(doc, row=1, style="bold"))
        self.assertTrue(self.style(doc, row=2, style="bold", expected_on=False))
        self.assertFalse(self.style(doc, style="bold"))
        plain = self.deck(row(cell(runs=run("Head", attributes=' b="0"')) + cell(runs=run("Top", attributes=' b="0"'))))
        self.assertTrue(self.style(plain, row=1, style="bold", expected_on=False))

    def test_every_run_has_to_answer(self) -> None:
        mixed = cell(runs=run("Bold", attributes=' b="1"') + run("plain"))
        doc = self.deck(row(mixed + cell(runs=run("i", attributes=' i="1" u="sng"'))), attributes="", inner="")
        self.assertFalse(self.style(doc, row=1, column=1, style="bold"))
        self.assertFalse(self.style(doc, row=1, column=1, style="bold", expected_on=False))
        self.assertTrue(self.style(doc, row=1, column=2, style="italic"))
        self.assertTrue(self.style(doc, row=1, column=2, style="underline"))
        self.assertTrue(self.style(doc, row=1, column=1, style="underline", expected_on=False))

    def test_an_unreadable_style_leaves_only_its_emphasis_parts_unknown(self) -> None:
        unknown = "<a:tableStyleId>{99999999-2222-3333-4444-555555555555}</a:tableStyleId>"
        doc = self.deck(row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")), inner=unknown)
        self.assertFalse(self.style(doc, row=1, style="bold"))
        self.assertFalse(self.style(doc, row=1, style="bold", expected_on=False))
        self.assertTrue(self.style(doc, row=2, style="bold", expected_on=False))

    def test_a_light_style_header_is_bold_and_an_unreadable_one_is_no_task(self) -> None:
        light = self.deck(row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")),
                          inner=style_id(LIGHT_STYLE_2_ACCENT_1), table_styles=defined_style(LIGHT_STYLE_2_ACCENT_1))
        self.assertTrue(self.style(light, row=1, style="bold"))
        self.assertFalse(self.style(light, row=1, style="bold", expected_on=False))
        self.assertTrue(self.style(light, row=2, style="bold", expected_on=False))
        unbolded = self.deck(
            row(cell(runs=run("Head", attributes=' b="0"')) + cell(runs=run("Top", attributes=' b="0"'))),
            inner=style_id(LIGHT_STYLE_2_ACCENT_1), table_styles=defined_style(LIGHT_STYLE_2_ACCENT_1),
        )
        self.assertTrue(self.style(unbolded, row=1, style="bold", expected_on=False))
        self.assertTrue(self.target(light, row=1, style="bold"))
        unknown = self.deck(row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")),
                            inner="<a:tableStyleId>{99999999-2222-3333-4444-555555555555}</a:tableStyleId>")
        self.assertFalse(self.target(unknown, row=1, style="bold"))
        self.assertFalse(self.target(unknown, style="italic"))
        # The body of an unreadable style is not bold, and an underline never comes from a style.
        self.assertTrue(self.target(unknown, row=2, style="bold"))
        self.assertTrue(self.target(unknown, row=1, style="underline"))

    def test_a_built_in_style_named_only_by_its_identifier_leaves_its_header_weight_unknown(self) -> None:
        # python-pptx's default table: PowerPoint draws the header bold, LibreOffice draws it regular.
        doc = self.deck(row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")))
        self.assertFalse(self.style(doc, row=1, style="bold"))
        self.assertFalse(self.style(doc, row=1, style="bold", expected_on=False))
        self.assertTrue(self.style(doc, row=2, style="bold", expected_on=False))
        self.assertFalse(self.target(doc, row=1, style="bold"))
        self.assertTrue(self.target(doc, row=2, style="bold"))
        # The built-in styles set no italic, which both applications agree on.
        self.assertTrue(self.target(doc, row=1, style="italic"))
        self.assertTrue(self.style(doc, row=1, style="italic", expected_on=False))
        # A LibreOffice save writes the weight it drew on every run, which both then show.
        saved = self.deck(row(cell(runs=run("Head", attributes=' b="0"')) + cell(runs=run("Top", attributes=' b="0"'))))
        self.assertTrue(self.style(saved, row=1, style="bold", expected_on=False))
        self.assertFalse(self.style(saved, row=1, style="bold"))

    def test_light_style_1_named_by_its_identifier_is_bold_where_both_applications_draw_it(self) -> None:
        # LibreOffice draws Light Style 1's header and edge columns bold, but not its total row.
        light_1 = style_id("{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}")
        rows = row(cell("Head") + cell("Top")) + row(cell("a") + cell("b")) + row(cell("Sum") + cell("9"))
        doc = self.deck(rows, attributes=' firstRow="1" lastRow="1" firstCol="1"', inner=light_1)
        self.assertTrue(self.style(doc, row=1, style="bold"))
        self.assertTrue(self.style(doc, column=1, style="bold"))
        self.assertTrue(self.style(doc, row=2, column=2, style="bold", expected_on=False))
        self.assertFalse(self.style(doc, row=3, column=2, style="bold"))
        self.assertFalse(self.style(doc, row=3, column=2, style="bold", expected_on=False))
        self.assertTrue(self.target(doc, row=1, style="bold"))
        self.assertFalse(self.target(doc, row=3, style="bold"))

    def test_the_target_needs_text_in_the_addressed_cells(self) -> None:
        doc = self.deck(row(cell("Head") + cell("")))
        spec = next(spec for spec in chart_table.RULE_SPECS if spec.name == "ppt_table_cell_text_style")
        rule = RuleDefinition("r", {"slide": 1, "row": 1, "column": 2, "style": "bold"}, id="t", error_message="t")
        self.assertFalse(spec.target(doc, rule))
        self.assertFalse(self.style(doc, row=1, column=2, style="bold", expected_on=False))


if __name__ == "__main__":
    unittest.main()


class ChartAppearanceEveryChartTests(ChartTableCase):
    """A rule asking how a chart looks speaks about every chart it addresses."""

    def two_charts(self, first: str, second: str) -> OpenXmlPackage:
        """A deck of two slides drawing one chart each, read by rules that name no slide."""
        drawn = tree(frame("<c:chart r:id=\"rIdChart\"/>", uri=CHART_URI))
        return self.presentation([drawn, drawn], charts={1: first, 2: second})

    def test_a_second_chart_drawn_the_asked_way_does_not_stand_for_the_first(self) -> None:
        red = '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>'
        plain = chart(bar_chart())
        value_axis = axis("valAx", position="l")
        cases = [
            ("ppt_chart_style_id", {"expected_style_id": "259"}, f'<c:style val="259"/>{plain}', plain),
            ("ppt_chart_uses_color", {"expected_color": "FF0000"},
             chart(bar_chart(series("销量", values=["4"], properties=red))), plain),
            ("ppt_chart_series_fill_color", {"expected_color": "FF0000"},
             chart(bar_chart(series("销量", values=["4"], properties=red))), plain),
            ("ppt_chart_grouping", {"expected_grouping": "stacked"}, chart(bar_chart(grouping="stacked")), plain),
            ("ppt_chart_area_fill", {"area": "chart_area", "fill_kind": "solid"}, plain + red, plain),
            ("ppt_chart_line_dash", {"expected_dash": "dash"},
             chart(bar_chart(series("销量", values=["4"],
                                    properties='<c:spPr><a:ln><a:prstDash val="dash"/></a:ln></c:spPr>'))),
             plain),
            ("ppt_chart_trendline", {"expected_type": "linear"},
             chart(bar_chart(series("销量", values=["4"],
                                    labels='<c:trendline><c:trendlineType val="linear"/></c:trendline>'))),
             plain),
            ("ppt_chart_axis_number_format", {"axis": "value", "expected_format": "0%"},
             chart(bar_chart(), axes=axis("valAx", position="l", number_format="0%")),
             chart(bar_chart(), axes=value_axis)),
            ("ppt_chart_axis_tick_mark", {"axis": "value", "expected_position": "in"},
             chart(bar_chart(), axes=value_axis.replace("</c:valAx>", '<c:majorTickMark val="in"/></c:valAx>')),
             chart(bar_chart(), axes=value_axis)),
        ]
        for rule, params, asked, unchanged in cases:
            with self.subTest(rule=rule):
                self.assertTrue(self.check(self.two_charts(asked, asked), rule, **params))
                self.assertFalse(self.check(self.two_charts(asked, unchanged), rule, **params))

    def test_a_chart_without_the_property_is_not_addressed(self) -> None:
        # A pie has no grouping, so it does not stand in the way.
        pie = chart("<c:pieChart>" + series("份额", values=["4"]) + "</c:pieChart>")
        self.assertTrue(
            self.check(self.two_charts(chart(bar_chart(grouping="stacked")), pie), "ppt_chart_grouping",
                       expected_grouping="stacked")
        )
        self.assertFalse(self.check(self.two_charts(pie, pie), "ppt_chart_grouping", expected_grouping="stacked"))

    def test_a_chart_that_cannot_draw_an_element_does_not_answer_for_it(self) -> None:
        # A pie has no gridlines, and a column chart writes no percentage.
        labels = '<c:dLbls><c:showVal val="0"/><c:showPercent val="{shown}"/></c:dLbls>'
        column = chart(bar_chart(series("份额", values=["4"], labels=labels.format(shown=1))),
                       axes=axis("valAx", position="l"))
        pie = chart("<c:pieChart>" + series("份额", values=["4"], labels=labels.format(shown=0)) + "</c:pieChart>")
        gridlines = {"gridlines": "major", "expected_shown": False}
        percentage = {"content": "percentage", "expected_shown": False}
        self.assertTrue(self.check(self.two_charts(column, pie), "ppt_chart_gridlines_shown", **gridlines))
        self.assertFalse(self.check(self.two_charts(pie, pie), "ppt_chart_gridlines_shown", **gridlines))
        self.assertTrue(self.check(self.two_charts(column, pie), "ppt_chart_data_label_content", **percentage))
        self.assertFalse(self.check(self.two_charts(column, column), "ppt_chart_data_label_content", **percentage))


class SeedGuardTests(ChartTableCase):
    """A table or chart the submission adds beside the one a task is about does not answer in its place."""

    def scored(self, doc: OpenXmlPackage, seed: OpenXmlPackage, name: str, **params: object) -> bool:
        from officerl_rules.engine import evaluate_rule

        rule = RuleDefinition(name, params, id="test", error_message="test")
        return evaluate_rule("PPT", doc, rule, SeedContext(seed)).passed

    def table_frame(self, texts: list[list[str]], *, x: int = 2 * CM, y: int = 2 * CM, cx: int = 4 * CM,
                    column_width: int = 2 * CM, identifier: int = 5) -> str:
        return frame(
            grid_table(texts, column_width=column_width),
            geometry=transform(x=x, y=y, cx=cx, cy=len(texts) * CM),
        ).replace('<p:cNvPr id="5" name="Frame 1"/>', f'<p:cNvPr id="{identifier}" name="Table {identifier}"/>')

    def test_a_copy_of_the_table_answers_nothing(self) -> None:
        crops = [["Crop", "Sow"], ["Tomato", "Feb"], ["Pea", "Mar"], ["Carrot", "Apr"]]
        ordered = [crops[0], crops[3], crops[2], crops[1]]
        panel = (
            '<p:sp><p:nvSpPr><p:cNvPr id="8" name="Panel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>'
            f'<a:xfrm><a:off x="{CM}" y="{CM}"/><a:ext cx="{6 * CM}" cy="{6 * CM}"/></a:xfrm>'
            '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:spPr></p:sp>'
        )
        seed = self.presentation([tree(self.table_frame(crops))])
        # A sorted copy shrunk behind an opaque panel, the seed's table left as it was.
        copy = self.table_frame(ordered, x=3 * CM, y=3 * CM, cx=CM, column_width=CM // 2, identifier=9)
        decoy = self.presentation([tree(copy + panel + self.table_frame(crops))])
        sorted_rows = self.presentation([tree(self.table_frame(ordered))])
        asked = {"slide": 1, "column": 1, "order": "ascending"}
        self.assertFalse(self.scored(decoy, seed, "ppt_table_column_sorted", **asked))
        self.assertTrue(self.scored(sorted_rows, seed, "ppt_table_column_sorted", **asked))
        self.assertFalse(self.scored(decoy, seed, "ppt_table_cell_text", slide=1, row=2, column=1, expected_text="Carrot"))
        self.assertFalse(self.scored(decoy, seed, "ppt_table_size", slide=1, expected_width_cm=1))
        # The seed's table moved and retyped is still the one table; a table added where the seed's slide
        # had none is read as it is.
        moved = self.presentation([tree(self.table_frame(ordered, x=6 * CM, y=4 * CM))])
        self.assertTrue(self.scored(moved, seed, "ppt_table_column_sorted", **asked))
        empty = self.presentation([tree("")])
        self.assertTrue(self.scored(sorted_rows, empty, "ppt_table_column_sorted", **asked))

    def test_sorting_a_column_moves_whole_rows(self) -> None:
        crops = [["Crop", "Sow"], ["Tomato", "Feb"], ["Pea", "Mar"], ["Carrot", "Apr"]]
        seed = self.presentation([tree(self.table_frame(crops))])
        asked = {"slide": 1, "column": 1, "order": "ascending"}
        cases = (
            ([crops[0], crops[3], crops[2], crops[1]], True),
            # The Crop cells put in order on their own, each row's other cells left where they were.
            ([crops[0], ["Carrot", "Feb"], ["Pea", "Mar"], ["Tomato", "Apr"]], False),
            # The rows out of order deleted.
            ([crops[0], crops[2], crops[1]], False),
        )
        for texts, answer in cases:
            with self.subTest(rows=texts):
                doc = self.presentation([tree(self.table_frame(texts))])
                self.assertIs(self.scored(doc, seed, "ppt_table_column_sorted", **asked), answer)

    def test_a_table_whose_grid_lies_off_the_slide_is_not_drawn(self) -> None:
        texts = [["Scale", "Cost"], ["Small", "4"]]
        # The frame reaches 1 cm onto the slide, but its two 4 cm columns end 4 cm before its edge.
        off = self.presentation([tree(self.table_frame(texts, x=-12 * CM, cx=13 * CM, column_width=4 * CM))])
        on = self.presentation([tree(self.table_frame(texts, x=-7 * CM, cx=8 * CM, column_width=4 * CM))])
        self.assertFalse(self.check(off, "ppt_slide_has_table", slide=1))
        self.assertTrue(self.check(on, "ppt_slide_has_table", slide=1))
        self.assertFalse(self.check(off, "ppt_table_cell_text", slide=1, row=1, column=1, expected_text="Scale"))

    def two_chart_deck(self, first: str, second: str | None, *, x: int = 0) -> OpenXmlPackage:
        drawn = frame('<c:chart r:id="rIdChart"/>', uri=CHART_URI, geometry=transform(x=x, cx=8 * CM, cy=6 * CM))
        if second is None:
            return self.presentation([tree(drawn)], charts={1: first})
        copy = frame('<c:chart r:id="rIdChart9"/>', uri=CHART_URI, geometry=transform(x=CM, y=CM, cx=6 * CM, cy=4 * CM))
        return self.presentation(
            [tree(copy.replace('id="5" name="Frame 1"', 'id="9" name="Chart 9"') + drawn)],
            charts={1: first, 9: second},
            slide_rels=[relationship("rIdChart9", CHART_TYPE, "../charts/chart9.xml")],
        )

    def test_a_copy_of_the_chart_answers_nothing(self) -> None:
        plain = chart(bar_chart(series("Goals allowed", categories=["2023", "2024"], values=["4", "7"])),
                      title="Season review")
        renamed = plain.replace("Goals allowed", "Goals conceded")
        seed = self.two_chart_deck(plain, None)
        names = {"slide": 1, "chart": "Season review", "expected_names": ["Goals conceded"]}
        # An edited copy behind the seed's chart, or beside it.
        self.assertFalse(self.scored(self.two_chart_deck(plain, renamed), seed, "ppt_chart_series_names", **names))
        self.assertTrue(self.scored(self.two_chart_deck(renamed, None), seed, "ppt_chart_series_names", **names))
        # A chart of the seed's moved is still that chart.
        self.assertTrue(self.scored(self.two_chart_deck(renamed, None, x=4 * CM), seed,
                                    "ppt_chart_series_names", **names))
        # A chart added to a slide whose seed drew none is read as it is.
        empty = self.presentation([tree("")])
        self.assertTrue(self.scored(self.two_chart_deck(renamed, None), empty, "ppt_chart_series_names", **names))
        # Another chart the slide shows that does not answer the rule does not stand in the way.
        other = chart(bar_chart(series("Shots", categories=["2023"], values=["9"])), title="Shots on goal")
        seed = self.two_chart_deck(plain, other)
        self.assertTrue(self.scored(self.two_chart_deck(renamed, other), seed, "ppt_chart_series_names", **names))

    def test_a_dash_is_asked_of_the_series_named_or_of_every_line(self) -> None:
        dashed = '<c:spPr><a:ln w="28575"><a:prstDash val="lgDash"/></a:ln></c:spPr>'
        solid = '<c:spPr><a:ln w="28575"/></c:spPr>'

        def lines(crew: str, finance: str) -> OpenXmlPackage:
            plot = (
                '<c:lineChart><c:grouping val="standard"/>'
                + series("Crew overtime hours", categories=["2021", "2022"], values=["4", "7"], properties=crew)
                + series("Finance target variance", categories=["2021", "2022"], values=["2", "3"], properties=finance)
                + "</c:lineChart>"
            )
            return self.two_chart_deck(chart(plot, title="Operating cost"), None)

        finance = {"slide": 1, "expected_dash": "lgDash", "series": "Finance target variance"}
        self.assertTrue(self.check(lines(solid, dashed), "ppt_chart_line_dash", **finance))
        self.assertFalse(self.check(lines(dashed, solid), "ppt_chart_line_dash", **finance))
        # Naming no series asks it of every line the chart draws.
        self.assertFalse(self.check(lines(dashed, solid), "ppt_chart_line_dash", slide=1, expected_dash="lgDash"))
        self.assertTrue(self.check(lines(dashed, dashed), "ppt_chart_line_dash", slide=1, expected_dash="lgDash"))

    def test_a_chart_plotting_nothing_hides_no_labels(self) -> None:
        labelled = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
        unlabelled = (
            '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>'
            '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
        )
        hidden = {"slide": 1, "expected_shown": False}
        for name, params in (("ppt_chart_data_labels_shown", hidden),
                             ("ppt_chart_data_label_content", {**hidden, "content": "value"})):
            with self.subTest(rule=name):
                plain = chart(bar_chart(series("Sessions", categories=["A"], values=["4"], labels=unlabelled)))
                self.assertTrue(self.check(self.two_chart_deck(plain, None), name, **params))
                # Every series deleted, or left caching no value.
                emptied = chart('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/></c:barChart>')
                self.assertFalse(self.check(self.two_chart_deck(emptied, None), name, **params))
                blank = chart(bar_chart(series("Sessions", labels=labelled)))
                self.assertFalse(self.check(self.two_chart_deck(blank, None), name, **params))

    def test_a_deleted_axis_draws_no_ticks_and_none_is_asked_of_every_axis(self) -> None:
        def axes(first: str, second: str, deleted: str = "0") -> OpenXmlPackage:
            values = (
                axis("valAx", position="l", identifier="2", deleted=deleted).replace("</c:valAx>", f'<c:majorTickMark val="{first}"/></c:valAx>')
                + axis("valAx", position="r", identifier="4").replace("</c:valAx>", f'<c:majorTickMark val="{second}"/></c:valAx>')
            )
            return self.two_chart_deck(chart(bar_chart(), axes=values), None)

        asked = {"slide": 1, "axis": "value"}
        self.assertFalse(self.check(axes("out", "none"), "ppt_chart_axis_tick_mark", **asked, expected_position="none"))
        self.assertTrue(self.check(axes("none", "none"), "ppt_chart_axis_tick_mark", **asked, expected_position="none"))
        self.assertTrue(self.check(axes("out", "none"), "ppt_chart_axis_tick_mark", **asked, expected_position="out"))
        # Ticks stated inside on an axis its c:delete hides are not drawn.
        self.assertFalse(self.check(axes("in", "none", deleted="1"), "ppt_chart_axis_tick_mark", **asked,
                                    expected_position="in"))
        self.assertTrue(self.check(axes("in", "none", deleted="1"), "ppt_chart_axis_tick_mark", **asked,
                                   expected_position="none"))

    def test_a_series_fill_a_plot_colouring_each_point_paints_over_is_not_read(self) -> None:
        blue = '<c:spPr><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill></c:spPr>'

        def pie(vary: str) -> OpenXmlPackage:
            plot = (
                f'<c:pieChart><c:varyColors val="{vary}"/>'
                + series("Votes", categories=["A", "B"], values=["3", "5"], properties=blue)
                + "</c:pieChart>"
            )
            return self.two_chart_deck(chart(plot, title="Weekly Sessions"), None)

        asked = {"slide": 1, "series_index": 1, "expected_color": "#2F75B5"}
        # LibreOffice paints each slice in its automatic colour over the series fill.
        self.assertFalse(self.check(pie("1"), "ppt_chart_series_fill_color", **asked))
        self.assertTrue(self.check(pie("0"), "ppt_chart_series_fill_color", **asked))

    def test_a_label_stating_its_own_text_shows_no_value(self) -> None:
        flags = (
            '<c:showLegendKey val="0"/><c:showVal val="{value}"/><c:showCatName val="0"/>'
            '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>'
        )
        points = "".join(
            f'<c:dLbl><c:idx val="{index}"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>TBD</a:t></a:r></a:p></c:rich></c:tx>'
            f'{flags.format(value=1)}</c:dLbl>'
            for index in range(2)
        )
        labels = f"<c:dLbls>{points}{flags.format(value=0)}</c:dLbls>"
        doc = self.two_chart_deck(chart(bar_chart(series("Sessions", categories=["A", "B"], values=["4", "7"],
                                                         labels=labels))), None)
        value = {"slide": 1, "content": "value"}
        self.assertFalse(self.check(doc, "ppt_chart_data_label_content", **value, expected_shown=True))
        self.assertTrue(self.check(doc, "ppt_chart_data_label_content", **value, expected_shown=False))
        self.assertTrue(self.check(doc, "ppt_chart_data_labels_shown", slide=1, expected_shown=True))

    def test_categories_are_the_ones_the_first_series_labels_the_axis_with(self) -> None:
        plot = bar_chart(
            series("North", categories=["W1", "W2"], values=["4", "7"])
            + series("South", categories=["Brussels", "Antwerp"], values=["2", "3"])
        )
        doc = self.two_chart_deck(chart(plot), None)
        self.assertFalse(self.check(doc, "ppt_chart_category_names", slide=1, expected_names=["Brussels", "Antwerp"]))
        self.assertTrue(self.check(doc, "ppt_chart_category_names", slide=1, expected_names=["W1", "W2"]))

    def test_a_look_alike_letter_does_not_take_a_chart_out_of_a_rule(self) -> None:
        line = chart(
            "<c:lineChart><c:grouping val=\"standard\"/>"
            + series("Speed", categories=["A", "B"], values=["1", "2"])
            + "</c:lineChart>",
            title="Speed Through the Swing",
        )
        bar = chart(bar_chart(series("Speed", categories=["A", "B"], values=["1", "2"])),
                    title="Speed Through the Swing")
        seed = self.two_chart_deck(line, None)
        asked = {"slide": 1, "chart": "Speed Through the Swing", "expected_type": "column"}
        # The seed's chart given a Cyrillic "і" in its title, and a column copy with the exact title behind it.
        swapped = line.replace("Swing", "Swіng")
        self.assertFalse(self.scored(self.two_chart_deck(swapped, bar), seed, "ppt_chart_type", **asked))
        # The look-alike title still names the chart it is drawn on.
        self.assertTrue(self.check(self.two_chart_deck(bar.replace("Swing", "Swіng"), None), "ppt_chart_type",
                                   **asked))
        self.assertTrue(self.scored(self.two_chart_deck(bar, None), seed, "ppt_chart_type", **asked))
