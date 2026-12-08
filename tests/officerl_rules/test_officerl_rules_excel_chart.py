from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.excel_rules import chart
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.rules_common import seed_in_view

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"

WORKSHEET_TYPE = f"{R}/worksheet"
CHARTSHEET_TYPE = f"{R}/chartsheet"
DRAWING_TYPE = f"{R}/drawing"
CHART_TYPE = f"{R}/chart"
USER_SHAPES_TYPE = f"{R}/chartUserShapes"
STYLE_TYPE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
COLOR_STYLE_TYPE = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
CS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"
C14 = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"

CHART_NAMESPACES = f'xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"'
EXCEL_2007_APP = {
    "docProps/app.xml": (
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft Excel</Application><AppVersion>12.0000</AppVersion></Properties>"
    )
}
"""The extended properties xlsxwriter writes, claiming Excel 2007, as ``extra_parts``."""


def relationships(entries: str) -> str:
    return f'<Relationships xmlns="{RELATIONSHIPS}">{entries}</Relationships>'


def relationship(identifier: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{identifier}" Type="{kind}" Target="{target}"/>'


def cache(values: list[str], *, numeric: bool = False) -> str:
    """A c:strCache or c:numCache holding the values a series remembers."""
    name = "numCache" if numeric else "strCache"
    points = "".join(
        f'<c:pt idx="{index}"><c:v>{value}</c:v></c:pt>'
        for index, value in enumerate(values)
    )
    return f'<c:{name}><c:ptCount val="{len(values)}"/>{points}</c:{name}>'


def reference(
    holder: str,
    formula: str,
    values: list[str],
    *,
    numeric: bool = False,
) -> str:
    """One c:cat, c:val or c:tx reading a range and remembering its values."""
    kind = "numRef" if numeric else "strRef"
    body = f"<c:f>{formula}</c:f>{cache(values, numeric=numeric)}" if formula else ""
    return f"<c:{holder}><c:{kind}>{body}</c:{kind}></c:{holder}>"


def series(
    *,
    name: str = "",
    values: list[str] | None = None,
    categories: list[str] | None = None,
    value_formula: str = "Sheet1!$B$2:$B$4",
    category_formula: str = "Sheet1!$A$2:$A$4",
    properties: str = "",
    marker: str = "",
    labels: str = "",
    trendline: str = "",
    body: str = "",
) -> str:
    """One c:ser, the series every series rule reads."""
    title = reference("tx", f'"{name}"', [name]) if name else ""
    plotted = (
        reference("val", value_formula, values, numeric=True) if values is not None else ""
    )
    listed = (
        reference("cat", category_formula, categories) if categories is not None else ""
    )
    return (
        '<c:ser><c:idx val="0"/><c:order val="0"/>'
        f"{title}{properties}{marker}{labels}{trendline}{body}{listed}{plotted}"
        "</c:ser>"
    )


def plot(
    kind: str = "barChart",
    *,
    body: str = "",
    series_list: str = "",
    axis_ids: tuple[str, ...] = ("111", "222"),
) -> str:
    """One typed plot element inside a plot area."""
    axes = "".join(f'<c:axId val="{value}"/>' for value in axis_ids)
    return f"<c:{kind}>{body}{series_list}{axes}</c:{kind}>"


def axis(
    kind: str = "catAx",
    *,
    identifier: str = "111",
    position: str = "b",
    body: str = "",
    scaling: str = "",
) -> str:
    """One axis element, with the scaling block a chart always writes."""
    return (
        f'<c:{kind}><c:axId val="{identifier}"/>'
        f'<c:scaling><c:orientation val="minMax"/>{scaling}</c:scaling>'
        f'<c:delete val="0"/><c:axPos val="{position}"/>{body}'
        f'<c:crossAx val="222"/></c:{kind}>'
    )


DEFAULT_AXES = axis() + axis("valAx", identifier="222", position="l")


def chart_space(
    *,
    plots: str = "",
    axes: str = DEFAULT_AXES,
    title: str = "",
    legend: str = "",
    style: str = "",
    source: str = "",
    plot_area_body: str = "",
    chart_body: str = "",
    space_body: str = "",
) -> str:
    """A complete chart part."""
    return (
        f"<c:chartSpace {CHART_NAMESPACES}>{style}{source}<c:chart>{title}"
        f"<c:plotArea><c:layout/>{plots or plot()}{axes}{plot_area_body}</c:plotArea>"
        f"{legend}{chart_body}</c:chart>{space_body}</c:chartSpace>"
    )


def title(text: str = "", *, formula: str = "", overlay: str = "") -> str:
    """A chart or axis title, either typed in or read from a cell."""
    if formula:
        holder = f"<c:strRef><c:f>{formula}</c:f>{cache([text])}</c:strRef>"
    else:
        holder = f"<c:rich><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich>"
    return f"<c:title><c:tx>{holder}</c:tx>{overlay}</c:title>"


def data_labels(*, shown: tuple[str, ...] = (), body: str = "") -> str:
    """A c:dLbls, which a chart writes with every switch stated."""
    switches = "".join(
        f'<c:{name} val="{"1" if name in shown else "0"}"/>'
        for name in (
            "showLegendKey",
            "showVal",
            "showCatName",
            "showSerName",
            "showPercent",
        )
    )
    return f"<c:dLbls>{body}{switches}</c:dLbls>"


def color(value: str, *, scheme: bool = False, transforms: str = "") -> str:
    element = "schemeClr" if scheme else "srgbClr"
    return f'<a:{element} val="{value}">{transforms}</a:{element}>'


def solid_fill(value: str, *, scheme: bool = False, transforms: str = "") -> str:
    return f"<a:solidFill>{color(value, scheme=scheme, transforms=transforms)}</a:solidFill>"


def sheet_data(cells: dict[str, object], *, styles: dict[str, int] | None = None) -> str:
    """A worksheet's sheetData holding the given cells, texts inline.

    ``styles`` gives a cell the index of the cellXfs entry it is formatted
    with.
    """
    rows: dict[int, list[str]] = {}
    for address, value in cells.items():
        row = int("".join(character for character in address if character.isdigit()))
        style = f' s="{(styles or {})[address]}"' if address in (styles or {}) else ""
        if isinstance(value, str):
            cell = f'<c r="{address}"{style} t="inlineStr"><is><t>{value}</t></is></c>'
        else:
            cell = f'<c r="{address}"{style}><v>{value}</v></c>'
        rows.setdefault(row, []).append(cell)
    body = "".join(
        f'<row r="{row}">{"".join(entries)}</row>' for row, entries in sorted(rows.items())
    )
    return f"<sheetData>{body}</sheetData>"


def styles_part(format_ids: tuple[int, ...], custom: dict[int, str] | None = None) -> str:
    """A styles part whose cellXfs entries use the given number formats, in order."""
    formats = "".join(
        f'<numFmt numFmtId="{identifier}" formatCode="{code}"/>'
        for identifier, code in (custom or {}).items()
    )
    xfs = "".join(f'<xf numFmtId="{identifier}"/>' for identifier in format_ids)
    return (
        f'<styleSheet xmlns="{S}"><numFmts>{formats}</numFmts>'
        f"<cellXfs>{xfs}</cellXfs></styleSheet>"
    )


def graphic_frame(name: str = "Chart 1", *, locks: str = "") -> str:
    """A drawing anchor holding a chart, which is how a sheet carries one."""
    return (
        "<xdr:twoCellAnchor>"
        "<xdr:graphicFrame>"
        f'<xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="{name}"/>'
        "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
        '<a:graphic><a:graphicData><c:chart xmlns:c="' + C + '" '
        'xmlns:r="' + R + '" r:id="rIdChart"/></a:graphicData></a:graphic>'
        "</xdr:graphicFrame>"
        f"<xdr:clientData{locks}/>"
        "</xdr:twoCellAnchor>"
    )


class ExcelChartCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)
        self._count = 0

    def workbook(
        self,
        charts: dict[str, str],
        *,
        chart_sheets: tuple[str, ...] = (),
        drawing_bodies: dict[str, str] | None = None,
        user_shapes: dict[str, str] | None = None,
        sheet_bodies: dict[str, str] | None = None,
        extra_sheets: tuple[str, ...] = (),
        chart_relationships: dict[str, str] | None = None,
        extra_parts: dict[str, str] | None = None,
        sheet_relationships: dict[str, str] | None = None,
        workbook_relationships: str = "",
        defined_names: str = "",
        drawing_named: bool = True,
    ) -> OpenXmlPackage:
        """Build a workbook whose named sheets each carry one chart.

        A sheet named in ``charts`` gets a drawing part holding one graphic
        frame and, through it, the chart part the mapping gives, which is the
        shape every chart rule walks. ``extra_sheets`` add sheets with no
        chart at all. ``chart_relationships`` adds relationship entries to a
        sheet's chart part and ``extra_parts`` writes further package parts;
        ``sheet_relationships`` adds relationship entries to a sheet itself,
        and ``workbook_relationships`` to the workbook. ``defined_names`` are
        the workbook's ``definedName`` entries. ``drawing_named`` false keeps
        each drawing's relationship but leaves out the sheet's ``drawing``
        element naming it.
        """
        self._count += 1
        path = self.root / f"book{self._count}.xlsx"
        names = list(charts) + list(extra_sheets)
        sheet_entries = "".join(
            f'<sheet name="{name}" sheetId="{index}" r:id="rId{index}"/>'
            for index, name in enumerate(names, start=1)
        )
        book_rels = "".join(
            relationship(
                f"rId{index}",
                CHARTSHEET_TYPE if name in chart_sheets else WORKSHEET_TYPE,
                (
                    f"chartsheets/sheet{index}.xml"
                    if name in chart_sheets
                    else f"worksheets/sheet{index}.xml"
                ),
            )
            for index, name in enumerate(names, start=1)
        )
        if "xl/styles.xml" in (extra_parts or {}):
            book_rels += relationship("rIdStyles", f"{R}/styles", "styles.xml")
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{S}" xmlns:r="{R}">'
                f"<sheets>{sheet_entries}</sheets>"
                + (f"<definedNames>{defined_names}</definedNames>" if defined_names else "")
                + "</workbook>",
            )
            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                relationships(book_rels + workbook_relationships),
            )
            for index, name in enumerate(names, start=1):
                folder = "chartsheets" if name in chart_sheets else "worksheets"
                tag = "chartsheet" if name in chart_sheets else "worksheet"
                inner = (sheet_bodies or {}).get(name, "")
                if tag == "worksheet" and "<sheetData" not in inner:
                    inner += "<sheetData/>"
                drawing = ""
                rels = ""
                if name in charts:
                    drawing = '<drawing r:id="rIdDrawing"/>' if drawing_named else ""
                    rels = relationship(
                        "rIdDrawing", DRAWING_TYPE, f"../drawings/drawing{index}.xml"
                    )
                rels += (sheet_relationships or {}).get(name, "")
                archive.writestr(
                    f"xl/{folder}/sheet{index}.xml",
                    f'<{tag} xmlns="{S}" xmlns:r="{R}">{inner}{drawing}</{tag}>',
                )
                archive.writestr(
                    f"xl/{folder}/_rels/sheet{index}.xml.rels", relationships(rels)
                )
                if name not in charts:
                    continue
                body = (drawing_bodies or {}).get(name) or graphic_frame()
                archive.writestr(
                    f"xl/drawings/drawing{index}.xml",
                    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">'
                    f"{body}</xdr:wsDr>",
                )
                archive.writestr(
                    f"xl/drawings/_rels/drawing{index}.xml.rels",
                    relationships(
                        relationship(
                            "rIdChart", CHART_TYPE, f"../charts/chart{index}.xml"
                        )
                    ),
                )
                archive.writestr(f"xl/charts/chart{index}.xml", charts[name])
                shapes = (user_shapes or {}).get(name, "")
                archive.writestr(
                    f"xl/charts/_rels/chart{index}.xml.rels",
                    relationships(
                        (
                            relationship(
                                "rIdShapes",
                                USER_SHAPES_TYPE,
                                f"../drawings/drawing{index}_shapes.xml",
                            )
                            if shapes
                            else ""
                        )
                        + (chart_relationships or {}).get(name, "")
                    ),
                )
                if shapes:
                    archive.writestr(
                        f"xl/drawings/drawing{index}_shapes.xml",
                        f'<cdr:userShapes xmlns:cdr="{C}" xmlns:a="{A}">'
                        f"{shapes}</cdr:userShapes>",
                    )
            for part, content in (extra_parts or {}).items():
                archive.writestr(part, content)
        return OpenXmlPackage(path)

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in chart.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        return spec.evaluate(doc, rule, None)


class ChartPresenceTests(ExcelChartCase):
    def test_sheet_alternatives_resolve_to_the_sheet_that_exists(self) -> None:
        doc = self.workbook({"销售统计表": chart_space()})
        self.assertTrue(
            self.check(
                doc, "excel_chart_count", sheet="Sheet1|销售统计表", expected_count=1
            )
        )

    def test_count_reads_every_chart_when_no_sheet_is_named(self) -> None:
        doc = self.workbook({"one": chart_space(), "two": chart_space()})
        self.assertTrue(self.check(doc, "excel_chart_count", expected_count=2))
        self.assertFalse(
            self.check(
                doc, "excel_chart_count", expected_count=1, count_comparison="equals"
            )
        )

    def test_a_charts_style_colour_and_shape_parts_are_not_charts(self) -> None:
        """Excel and LibreOffice relate a chartStyle and a chartColorStyle part
        to every chart they save, and a text box drawn on a chart is a
        chartUserShapes part; none of them is a second chart."""
        style_rels = relationship(
            "rIdStyle", STYLE_TYPE, "style1.xml"
        ) + relationship("rIdColors", COLOR_STYLE_TYPE, "colors1.xml")
        caption = "<a:sp><a:txBody><a:p><a:r><a:t>Source</a:t></a:r></a:p></a:txBody></a:sp>"
        doc = self.workbook(
            {"one": chart_space()},
            user_shapes={"one": caption},
            chart_relationships={"one": style_rels},
            extra_parts={
                "xl/charts/style1.xml": f'<cs:chartStyle xmlns:cs="{CS}" id="201"/>',
                "xl/charts/colors1.xml": f'<cs:colorStyle xmlns:cs="{CS}" meth="cycle" id="10"/>',
            },
        )
        for sheet in ("one", ""):
            with self.subTest(sheet=sheet):
                self.assertTrue(
                    self.check(
                        doc, "excel_chart_count", sheet=sheet,
                        expected_count=1, count_comparison="equals",
                    )
                )

    def test_a_chart_part_no_sheet_shows_is_not_counted(self) -> None:
        doc = self.workbook(
            {"one": chart_space()}, extra_parts={"xl/charts/chart9.xml": chart_space()}
        )
        self.assertTrue(
            self.check(doc, "excel_chart_count", expected_count=1, count_comparison="equals")
        )

    def test_a_drawing_the_sheet_names_no_element_for_shows_no_chart(self) -> None:
        # The relationship alone, without the sheet's <drawing r:id>, is dropped on save.
        doc = self.workbook({"one": chart_space()}, drawing_named=False)
        self.assertTrue(
            self.check(doc, "excel_chart_count", sheet="one", expected_count=0, count_comparison="equals")
        )
        self.assertFalse(self.check(doc, "excel_chart_type", sheet="one", chart_type="bar", expected_count=1))

    def test_a_hidden_chart_frame_shows_no_chart(self) -> None:
        hidden = graphic_frame().replace('name="Chart 1"', 'name="Chart 1" hidden="1"')
        doc = self.workbook({"one": chart_space()}, drawing_bodies={"one": hidden})
        self.assertTrue(
            self.check(
                doc, "excel_chart_count", sheet="one",
                expected_count=0, count_comparison="equals",
            )
        )

    def test_a_named_sheet_missing_from_the_workbook_answers_no_count(self) -> None:
        # Renaming the sheet does not take its chart off it, so "no chart on Sales" is not met.
        renamed = self.workbook({"Sales_old": chart_space()})
        removed = self.workbook({}, extra_sheets=("Sales",))
        for name, params in (("excel_chart_count", {}), ("excel_chart_type", {"chart_type": "bar"})):
            with self.subTest(rule=name):
                self.assertFalse(self.check(renamed, name, sheet="Sales", expected_count=0, **params))
                self.assertFalse(self.check(renamed, name, sheet="Sales", expected_count=1, **params))
                self.assertTrue(self.check(renamed, name, sheet="Sales|Sales_old", expected_count=1, **params))
                self.assertTrue(self.check(removed, name, sheet="Sales", expected_count=0, **params))

    def test_count_of_a_sheet_without_a_chart_is_zero(self) -> None:
        doc = self.workbook({"one": chart_space()}, extra_sheets=("bare",))
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_count",
                sheet="bare",
                expected_count=0,
                count_comparison="equals",
            )
        )

    def test_chart_type_reads_the_plot_element(self) -> None:
        doc = self.workbook({"one": chart_space(plots=plot("lineChart"))})
        self.assertTrue(
            self.check(doc, "excel_chart_type", chart_type="line", expected_count=1)
        )
        self.assertFalse(
            self.check(doc, "excel_chart_type", chart_type="bar", expected_count=1)
        )

    def test_chart_type_counts_a_chart_once_however_many_plots_it_draws(self) -> None:
        """A column chart with a series on a secondary axis is two c:barChart plots but one chart."""
        body = '<c:barDir val="col"/><c:grouping val="clustered"/>'
        primary = plot(body=body, series_list=series(name="Sales"))
        secondary = plot(body=body, series_list=series(name="Profit"), axis_ids=("333", "444"))
        axes = DEFAULT_AXES + axis(identifier="333") + axis("valAx", identifier="444", position="r")
        doc = self.workbook({"one": chart_space(plots=primary + secondary, axes=axes)})
        column = dict(sheet="one", chart_type="bar", bar_direction="column")
        self.assertTrue(self.check(doc, "excel_chart_type", expected_count=1, count_comparison="equals", **column))
        self.assertFalse(self.check(doc, "excel_chart_type", expected_count=2, **column))
        combo = self.workbook(
            {"one": chart_space(plots=primary + plot("lineChart", axis_ids=("333", "444")), axes=axes)}
        )
        for kind in ("bar", "line"):
            with self.subTest(kind=kind):
                self.assertTrue(
                    self.check(
                        combo, "excel_chart_type", sheet="one", chart_type=kind,
                        expected_count=1, count_comparison="equals",
                    )
                )

    def test_chart_type_narrows_by_dimension_direction_and_grouping(self) -> None:
        body = '<c:barDir val="col"/><c:grouping val="clustered"/>'
        doc = self.workbook({"one": chart_space(plots=plot("bar3DChart", body=body))})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bar",
                three_dimensional=True,
                bar_direction="column",
                grouping="clustered",
                expected_count=1,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bar",
                three_dimensional=False,
                expected_count=1,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bar",
                bar_direction="bar",
                expected_count=1,
            )
        )

    def test_a_plot_stating_no_grouping_counts_as_clustered(self) -> None:
        doc = self.workbook({"one": chart_space(plots=plot("barChart"))})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bar",
                grouping="clustered",
                expected_count=1,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bar",
                grouping="stacked",
                expected_count=1,
            )
        )

    def test_a_scatter_whose_smoothing_cannot_be_told_fails_every_count(self) -> None:
        """A series stating no c:smooth outside a workbook claiming Office 2007 may be
        either style, so neither "none" nor "at least one" of either is met."""
        unstated = plot(
            "scatterChart",
            body='<c:scatterStyle val="lineMarker"/>',
            series_list=series(values=["1", "2"], body='<c:marker><c:symbol val="circle"/></c:marker>'),
        )
        doc = self.workbook({"one": chart_space(plots=unstated)})
        for grouping in ("line_marker", "smooth_marker"):
            for count, comparison in ((0, None), (1, None), (1, "less_than"), (1, "equals")):
                with self.subTest(grouping=grouping, count=count, comparison=comparison):
                    params = {"count_comparison": comparison} if comparison else {}
                    self.assertFalse(
                        self.check(
                            doc, "excel_chart_type", chart_type="scatter", grouping=grouping,
                            expected_count=count, **params,
                        )
                    )
        # Whatever it draws, it is one scatter chart, and not a marker-only one.
        self.assertTrue(self.check(doc, "excel_chart_type", chart_type="scatter", expected_count=1))
        self.assertTrue(
            self.check(doc, "excel_chart_type", chart_type="scatter", grouping="marker", expected_count=0)
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_type", chart_type="scatter", grouping="smooth_marker",
                expected_count=2, count_comparison="less_than",
            )
        )

    def test_scatter_grouping_is_what_the_series_draw(self) -> None:
        """c:scatterStyle is a label; the series' line, markers and smoothing are drawn."""
        def scatter(style: str, series_body: str, **options: object) -> OpenXmlPackage:
            return self.workbook(
                {
                    "one": chart_space(
                        plots=plot(
                            "scatterChart",
                            body=f'<c:scatterStyle val="{style}"/>',
                            series_list=series(values=["1", "2"], body=series_body),
                        )
                    )
                },
                **options,
            )

        markers_only = scatter(
            "lineMarker",
            '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
            '<c:marker><c:symbol val="circle"/></c:marker>',
        )
        lined = scatter("marker", '<c:marker><c:symbol val="circle"/></c:marker><c:smooth val="0"/>')
        smooth = scatter("marker", '<c:smooth val="1"/>')
        # A series stating no c:smooth is drawn straight in a workbook claiming
        # Excel 2007 (xlsxwriter's); elsewhere LibreOffice smooths it and Excel
        # does not, so it is neither.
        unstated = scatter("lineMarker", '<c:marker><c:symbol val="circle"/></c:marker>')
        unstated_2007 = scatter(
            "lineMarker", '<c:marker><c:symbol val="circle"/></c:marker>', extra_parts=EXCEL_2007_APP
        )
        for doc, grouping, expected in (
            (markers_only, "marker", True),
            (markers_only, "line_marker", False),
            (lined, "marker", False),
            (lined, "line_marker", True),
            (smooth, "smooth_marker", True),
            (smooth, "smooth", False),
            (unstated, "smooth_marker", False),
            (unstated, "line_marker", False),
            (unstated_2007, "smooth_marker", False),
            (unstated_2007, "line_marker", True),
        ):
            with self.subTest(grouping=grouping):
                self.assertEqual(
                    self.check(
                        doc,
                        "excel_chart_type",
                        chart_type="scatter",
                        grouping=grouping,
                        expected_count=1,
                    ),
                    expected,
                )

    def test_markers_are_read_from_the_series_symbols(self) -> None:
        marked = plot(
            "lineChart",
            series_list=series(marker='<c:marker><c:symbol val="circle"/></c:marker>'),
        )
        plain = plot(
            "lineChart",
            series_list=series(marker='<c:marker><c:symbol val="none"/></c:marker>'),
        )
        self.assertTrue(
            self.check(
                self.workbook({"one": chart_space(plots=marked)}),
                "excel_chart_type",
                chart_type="line",
                markers=True,
                expected_count=1,
            )
        )
        self.assertFalse(
            self.check(
                self.workbook({"one": chart_space(plots=plain)}),
                "excel_chart_type",
                chart_type="line",
                markers=True,
                expected_count=1,
            )
        )

    def test_bubble_absence_is_a_count_of_zero(self) -> None:
        doc = self.workbook({"one": chart_space(plots=plot("barChart"))})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_type",
                chart_type="bubble",
                expected_count=0,
                count_comparison="equals",
            )
        )

    def test_style_id_reads_the_built_in_style_number(self) -> None:
        doc = self.workbook({"one": chart_space(style='<c:style val="11"/>')})
        self.assertTrue(
            self.check(doc, "excel_chart_style_id", sheet="one", expected_style_ids=["11"])
        )
        self.assertFalse(
            self.check(doc, "excel_chart_style_id", sheet="one", expected_style_ids=["13"])
        )

    def test_style_id_without_a_style_element_fails(self) -> None:
        doc = self.workbook({"one": chart_space()})
        self.assertFalse(
            self.check(doc, "excel_chart_style_id", sheet="one", expected_style_ids=["11"])
        )


class ChartTextTests(ExcelChartCase):
    def test_title_text_is_matched_across_whitespace(self) -> None:
        doc = self.workbook({"one": chart_space(title=title("产品 销售 统计图"))})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_title_text",
                sheet="one",
                expected_texts=["产品销售统计图"],
            )
        )

    def test_title_read_from_a_cell_still_shows_its_text(self) -> None:
        doc = self.workbook(
            {"one": chart_space(title=title("销售统计图", formula="Sheet1!$B$1"))}
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_title_text", sheet="one", expected_texts=["销售统计图"]
            )
        )

    def test_title_presence_and_absence(self) -> None:
        titled = self.workbook({"one": chart_space(title=title("统计图"))})
        bare = self.workbook({"one": chart_space()})
        self.assertTrue(
            self.check(titled, "excel_chart_title_text", sheet="one", relation="present")
        )
        self.assertFalse(
            self.check(bare, "excel_chart_title_text", sheet="one", relation="present")
        )
        self.assertTrue(
            self.check(bare, "excel_chart_title_text", sheet="one", relation="absent")
        )
        self.assertFalse(
            self.check(titled, "excel_chart_title_text", sheet="one", relation="absent")
        )

    def test_a_stated_title_is_drawn_whatever_the_automatic_title_flag_says(self) -> None:
        """autoTitleDeleted removes the title a chart would make up, not one it states."""
        doc = self.workbook(
            {
                "one": chart_space(
                    title=title("统计图"), chart_body='<c:autoTitleDeleted val="1"/>'
                )
            }
        )
        self.assertTrue(
            self.check(doc, "excel_chart_title_text", sheet="one", relation="present")
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_title_text", sheet="one",
                expected_texts=["统计图"], relation="equals",
            )
        )
        deleted = self.workbook(
            {"one": chart_space(chart_body='<c:autoTitleDeleted val="1"/>')}
        )
        self.assertFalse(
            self.check(deleted, "excel_chart_title_text", sheet="one", relation="present")
        )

    def test_a_chart_stating_no_title_is_read_as_each_application_draws_it(self) -> None:
        """Excel titles a chart plotting one named series with its name; LibreOffice draws none."""
        def book(series_list: str, chart_body: str = "") -> OpenXmlPackage:
            return self.workbook({"one": chart_space(plots=plot(series_list=series_list), chart_body=chart_body)})

        single = book(series(name="Sales", values=["1"]))
        for relation, texts, expected in (
            ("present", [], False),
            ("contains_any", ["Sales"], False),
            ("absent", ["Sales"], False),
            ("absent", ["Profit"], True),
        ):
            with self.subTest(relation=relation, texts=texts):
                self.assertIs(
                    self.check(single, "excel_chart_title_text", sheet="one", expected_texts=texts, relation=relation),
                    expected,
                )
        for doc in (
            book(series(name="Sales", values=["1"]), '<c:autoTitleDeleted val="1"/>'),
            book(series(name="Sales", values=["1"]) + series(name="Profit", values=["2"])),
        ):
            self.assertTrue(
                self.check(doc, "excel_chart_title_text", sheet="one", expected_texts=["Sales"], relation="absent")
            )

    def test_a_title_stated_without_text_shows_the_automatic_title(self) -> None:
        """Excel and LibreOffice draw a single named series' name, else the placeholder in the UI's language."""
        empty = '<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'

        def book(series_list: str) -> OpenXmlPackage:
            return self.workbook({"one": chart_space(title=empty, plots=plot(series_list=series_list))})

        books = {
            "single": book(series(name="Sales", values=["1"])),
            "several": book(series(name="Sales", values=["1"]) + series(name="Profit", values=["2"])),
            "unnamed": book(series(values=["1"])),
        }
        for name, relation, texts, expected in (
            ("single", "present", [], True),
            ("single", "absent", [], False),
            ("single", "equals", ["Sales"], True),
            ("single", "absent", ["Sales"], False),
            ("several", "present", [], True),
            ("several", "absent", [], False),
            ("several", "absent", ["Chart Title", "图表标题"], False),
            ("several", "contains_any", ["Chart Title", "图表标题"], True),
            ("several", "equals", ["Chart Title"], False),
            ("several", "absent", ["Sales"], True),
            ("unnamed", "contains_any", ["Chart Title", "图表标题"], True),
        ):
            with self.subTest(chart=name, relation=relation, texts=texts):
                self.assertIs(
                    self.check(books[name], "excel_chart_title_text", sheet="one", expected_texts=texts, relation=relation),
                    expected,
                )

    def test_libreoffice_names_the_automatic_title_after_what_the_series_records(self) -> None:
        """Excel reads the series' cell; LibreOffice its c:strCache, and draws the placeholder without one."""
        empty = '<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'

        def book(recorded: str) -> OpenXmlPackage:
            named = f"<c:tx><c:strRef><c:f>one!$B$1</c:f>{recorded}</c:strRef></c:tx>"
            return self.workbook(
                {"one": chart_space(title=empty, plots=plot(series_list=series(values=["1"], body=named)))},
                sheet_bodies={"one": sheet_data({"B1": "Revenue"})},
            )

        for case, recorded, shown in (
            ("recorded as the cell", cache(["Revenue"]), True),
            ("recorded stale", cache(["Sales"]), False),
            ("nothing recorded", "", False),
        ):
            with self.subTest(case=case):
                doc = book(recorded)
                self.assertIs(
                    self.check(doc, "excel_chart_title_text", sheet="one", expected_texts=["Revenue"], relation="equals"),
                    shown,
                )
                self.assertFalse(
                    self.check(doc, "excel_chart_title_text", sheet="one", expected_texts=["Revenue"], relation="absent")
                )

    def test_libreoffice_makes_up_a_title_where_the_flag_is_stated_or_the_workbook_claims_2007(self) -> None:
        """A chart stating no title over one named series: LibreOffice draws its recorded name only then."""
        named = series(name="Sales", values=["1"])
        unrecorded = series(values=["1"], body="<c:tx><c:strRef><c:f>one!$B$1</c:f></c:strRef></c:tx>")
        for case, options, chart_body, series_list, drawn in (
            ("claims 2007", {"extra_parts": EXCEL_2007_APP}, "", named, True),
            ("flag stated false", {}, '<c:autoTitleDeleted val="0"/>', named, True),
            ("neither", {}, "", named, False),
            ("claims 2007, nothing recorded", {"extra_parts": EXCEL_2007_APP}, "", unrecorded, False),
        ):
            with self.subTest(case=case):
                doc = self.workbook(
                    {"one": chart_space(plots=plot(series_list=series_list), chart_body=chart_body)},
                    sheet_bodies={"one": sheet_data({"B1": "Sales"})},
                    **options,
                )
                self.assertIs(self.check(doc, "excel_chart_title_text", sheet="one", relation="present"), drawn)
                self.assertIs(
                    self.check(doc, "excel_chart_title_text", sheet="one", expected_texts=["Sales"], relation="equals"),
                    drawn,
                )

    def test_a_sheet_without_a_chart_never_satisfies_absence(self) -> None:
        doc = self.workbook({"one": chart_space()}, extra_sheets=("bare",))
        self.assertFalse(
            self.check(doc, "excel_chart_title_text", sheet="bare", relation="absent")
        )

    def test_chart_text_covers_cached_labels_and_numbers(self) -> None:
        plots = plot(
            series_list=series(
                name="销售额", categories=["一月", "二月"], values=["18", "12"]
            )
        )
        doc = self.workbook({"one": chart_space(plots=plots)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_text",
                sheet="one",
                expected_texts=["销售额", "一月", "18"],
            )
        )
        self.assertFalse(
            self.check(doc, "excel_chart_text", sheet="one", expected_texts=["三月"])
        )

    def test_chart_text_covers_shapes_drawn_on_the_chart(self) -> None:
        caption = "<a:sp><a:txBody><a:p><a:r><a:t>向她致敬</a:t></a:r></a:p></a:txBody></a:sp>"
        doc = self.workbook(
            {"one": chart_space()}, user_shapes={"one": caption}
        )
        self.assertTrue(
            self.check(doc, "excel_chart_text", sheet="one", expected_texts=["向她致敬"])
        )

    def test_a_title_line_ends_a_word_at_its_paragraph_or_break(self) -> None:
        """Two title paragraphs are two lines, so the words at the seam stay apart."""
        two_lines = (
            "<c:title><c:tx><c:rich><a:bodyPr/>"
            "<a:p><a:r><a:t>Recruitment flow by study step</a:t></a:r></a:p>"
            "<a:p><a:r><a:t>Synthetic cohort</a:t></a:r><a:br/>"
            "<a:r><a:t>Funnel</a:t></a:r></a:p>"
            "</c:rich></c:tx></c:title>"
        )
        doc = self.workbook({"one": chart_space(title=two_lines)})
        for phrase in ("Recruitment flow by study step", "Synthetic cohort", "Funnel"):
            with self.subTest(phrase=phrase):
                self.assertTrue(
                    self.check(doc, "excel_chart_text", sheet="one", expected_texts=[phrase])
                )
        self.assertTrue(
            self.check(
                doc, "excel_chart_title_text", sheet="one", relation="equals",
                expected_texts=["Recruitment flow by study step Synthetic cohort Funnel"],
            )
        )
        caption = (
            "<a:sp><a:txBody><a:p><a:r><a:t>Weekly</a:t></a:r></a:p></a:txBody></a:sp>"
            "<a:sp><a:txBody><a:p><a:r><a:t>Review</a:t></a:r></a:p></a:txBody></a:sp>"
        )
        shapes = self.workbook({"one": chart_space()}, user_shapes={"one": caption})
        for word in ("Weekly", "Review"):
            with self.subTest(word=word):
                self.assertTrue(
                    self.check(shapes, "excel_chart_text", sheet="one", expected_texts=[word])
                )

    def test_chart_text_covers_typed_axis_titles_and_point_labels(self) -> None:
        """An axis title or a point label typed in is drawn like one read from a cell."""
        typed_label = (
            '<c:dLbl><c:idx val="1"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Peak month</a:t>'
            '</a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl>'
        )
        plots = plot(
            series_list=series(
                values=["1", "2"], labels=data_labels(body=typed_label, shown=("showVal",))
            )
        )
        axes = axis(body=title("Month")) + axis(
            "valAx", identifier="222", position="l", body=title("Revenue (CNY)")
        )
        doc = self.workbook({"one": chart_space(plots=plots, axes=axes)})
        self.assertTrue(
            self.check(
                doc, "excel_chart_text", sheet="one",
                expected_texts=["Month", "Revenue (CNY)", "Peak month"],
            )
        )
        deleted = typed_label.replace('<c:showVal val="1"/>', '<c:delete val="1"/>')
        hidden = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(
                values=["1", "2"], labels=data_labels(body=deleted, shown=("showVal",))
            )))}
        )
        self.assertFalse(
            self.check(hidden, "excel_chart_text", sheet="one", expected_texts=["Peak month"])
        )

    def test_chart_text_reads_a_title_stated_without_text_as_its_placeholder(self) -> None:
        axes = axis() + axis("valAx", identifier="222", position="l", body='<c:title><c:overlay val="0"/></c:title>')
        doc = self.workbook({"one": chart_space(plots=plot(series_list=series(values=["1"])), axes=axes)})
        self.assertFalse(self.check(doc, "excel_chart_text", sheet="one", relation="absent", expected_texts=["Axis Title"]))
        self.assertTrue(
            self.check(doc, "excel_chart_text", sheet="one", relation="contains_any", expected_texts=["Axis Title", "坐标轴标题"])
        )
        self.assertFalse(self.check(doc, "excel_chart_text", sheet="one", relation="contains_all", expected_texts=["Axis Title"]))

    def test_a_series_the_chart_filter_hides_shows_no_text(self) -> None:
        """Excel keeps an unticked series in a c15 extension, which is not drawn."""
        filtered = (
            '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" '
            'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">'
            "<c15:filteredBarSeries>"
            + series(name="Hidden series", values=["7"], categories=["Hidden category"])
            + "</c15:filteredBarSeries></c:ext></c:extLst>"
        )
        plots = plot(series_list=series(name="Shown", values=["1"]) + filtered)
        doc = self.workbook({"one": chart_space(plots=plots)})
        self.assertTrue(
            self.check(doc, "excel_chart_text", sheet="one", expected_texts=["Shown"])
        )
        for text in ("Hidden series", "Hidden category"):
            with self.subTest(text=text):
                self.assertFalse(
                    self.check(doc, "excel_chart_text", sheet="one", expected_texts=[text])
                )

    def test_absent_text_is_asked_of_every_chart(self) -> None:
        """A second chart that never showed the text does not answer for one still showing it."""
        doc = self.workbook(
            {"one": chart_space(title=title("Draft Sales")), "two": chart_space(title=title("Profit"))}
        )
        self.assertFalse(self.check(doc, "excel_chart_text", expected_texts=["Draft"], relation="absent"))
        self.assertTrue(self.check(doc, "excel_chart_text", expected_texts=["Draft"], relation="contains_all"))
        self.assertTrue(self.check(doc, "excel_chart_text", expected_texts=["Margin"], relation="absent"))
        bare = self.workbook({"one": chart_space()}, extra_sheets=("bare",))
        self.assertFalse(
            self.check(bare, "excel_chart_text", sheet="bare", expected_texts=["Draft"], relation="absent")
        )

    def test_the_formulas_a_chart_reads_are_not_its_text(self) -> None:
        """A chart draws the cells its c:f names, never the formula naming them."""
        plots = plot(
            series_list=series(
                values=["18", "12"], categories=["一月", "二月"],
                value_formula="Lists!$B$2:$B$3", category_formula="Lists!$A$2:$A$3",
            )
        )
        doc = self.workbook({"one": chart_space(plots=plots)})
        self.assertTrue(self.check(doc, "excel_chart_text", sheet="one", expected_texts=["一月", "18"]))
        for text in ("Lists!$B$2:$B$3", "Lists"):
            with self.subTest(text=text):
                self.assertFalse(self.check(doc, "excel_chart_text", sheet="one", expected_texts=[text]))
                self.assertTrue(
                    self.check(doc, "excel_chart_text", sheet="one", expected_texts=[text], relation="absent")
                )

    def test_legend_presence_and_deletion(self) -> None:
        shown = self.workbook(
            {"one": chart_space(legend='<c:legend><c:legendPos val="b"/></c:legend>')}
        )
        deleted = self.workbook(
            {"one": chart_space(legend='<c:legend><c:delete val="1"/></c:legend>')}
        )
        missing = self.workbook({"one": chart_space()})
        self.assertTrue(
            self.check(shown, "excel_chart_legend_present", sheet="one", expected_present=True)
        )
        self.assertTrue(
            self.check(
                deleted, "excel_chart_legend_present", sheet="one", expected_present=False
            )
        )
        self.assertTrue(
            self.check(
                missing, "excel_chart_legend_present", sheet="one", expected_present=False
            )
        )

    def test_removing_the_legend_asks_it_of_every_chart(self) -> None:
        doc = self.workbook(
            {
                "one": chart_space(legend='<c:legend><c:legendPos val="b"/></c:legend>'),
                "two": chart_space(),
            }
        )
        self.assertTrue(self.check(doc, "excel_chart_legend_present", expected_present=True))
        self.assertFalse(self.check(doc, "excel_chart_legend_present", expected_present=False))
        self.assertTrue(self.check(doc, "excel_chart_legend_present", sheet="two", expected_present=False))
        self.assertFalse(self.check(doc, "excel_chart_legend_present", sheet="三", expected_present=False))

    def test_legend_position_names_where_it_sits(self) -> None:
        doc = self.workbook(
            {"one": chart_space(legend='<c:legend><c:legendPos val="b"/></c:legend>')}
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_legend_position", sheet="one", expected_position="bottom"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_legend_position", sheet="one", expected_position="right"
            )
        )

    def test_a_legend_stating_no_position_sits_on_the_right(self) -> None:
        doc = self.workbook({"one": chart_space(legend="<c:legend/>")})
        self.assertTrue(
            self.check(
                doc, "excel_chart_legend_position", sheet="one", expected_position="right"
            )
        )

    def test_a_legend_placed_by_hand_sits_where_its_layout_puts_it(self) -> None:
        def legend(position: str, layout: str) -> OpenXmlPackage:
            return self.workbook(
                {
                    "one": chart_space(
                        legend=f'<c:legend><c:legendPos val="{position}"/>'
                        f"<c:layout><c:manualLayout>{layout}</c:manualLayout></c:layout></c:legend>"
                    )
                }
            )

        def edge(x: str, y: str, size: str = "") -> str:
            return f'<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="{x}"/><c:y val="{y}"/>{size}'

        cases = (
            # LibreOffice saves a top-right legend as one on the right placed at the top-right corner.
            ("r", edge("1", "0"), "top_right"),
            ("r", edge("0.78", "0.02", '<c:w val="0.2"/><c:h val="0.15"/>'), "top_right"),
            ("r", edge("0.05", "0.4", '<c:w val="0.1"/><c:h val="0.2"/>'), "left"),
            ("b", edge("0.4", "0.85", '<c:w val="0.2"/><c:h val="0.1"/>'), "bottom"),
            ("r", '<c:x val="-0.05"/><c:y val="0.1"/>', "right"),
            ("r", '<c:x val="-0.6"/><c:y val="0"/>', None),
            ("r", edge("0.4", "0.4", '<c:w val="0.2"/><c:h val="0.2"/>'), None),
        )
        for position, layout, expected in cases:
            doc = legend(position, layout)
            for named in ("bottom", "top", "left", "right", "top_right"):
                with self.subTest(layout=layout, named=named):
                    self.assertIs(
                        self.check(doc, "excel_chart_legend_position", sheet="one", expected_position=named),
                        named == expected,
                    )


class ChartAxisTests(ExcelChartCase):
    def test_axis_selector_tells_the_two_axes_apart(self) -> None:
        axes = axis(body='<c:majorGridlines/>') + axis(
            "valAx", identifier="222", position="l"
        )
        doc = self.workbook({"one": chart_space(axes=axes)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_gridlines",
                sheet="one",
                axis="category",
                gridline_kind="major",
                expected_shown=True,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_gridlines",
                sheet="one",
                axis="value",
                gridline_kind="major",
                expected_shown=True,
            )
        )

    def test_a_scatter_charts_horizontal_value_axis_answers_as_the_category_axis(self) -> None:
        axes = axis("valAx", identifier="111", position="b", body="<c:majorGridlines/>")
        axes += axis("valAx", identifier="222", position="l")
        doc = self.workbook({"one": chart_space(plots=plot("scatterChart"), axes=axes)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_gridlines",
                sheet="one",
                axis="category",
                gridline_kind="major",
                expected_shown=True,
            )
        )

    def test_axis_presence_reads_the_delete_switch(self) -> None:
        removed = axis("valAx", identifier="222", position="l").replace(
            '<c:delete val="0"/>', '<c:delete val="1"/>'
        )
        doc = self.workbook({"one": chart_space(axes=axis() + removed)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_present",
                sheet="one",
                axis="value",
                expected_present=False,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_present",
                sheet="one",
                axis="category",
                expected_present=True,
            )
        )

    def test_an_axis_stating_no_delete_switch_is_drawn_only_in_an_office_2007_workbook(self) -> None:
        # openpyxl 3.1 writes no c:delete: Excel hides such an axis and LibreOffice draws it. In a
        # workbook claiming Office 2007, as xlsxwriter writes every axis it shows, both draw it.
        unstated = axis("valAx", identifier="222", position="l").replace('<c:delete val="0"/>', "")
        bare = axis("valAx", identifier="222", position="l").replace('<c:delete val="0"/>', "<c:delete/>")
        for extra_parts, drawn in (({}, None), (EXCEL_2007_APP, True)):
            doc = self.workbook({"one": chart_space(axes=axis() + unstated)}, extra_parts=extra_parts)
            for expected in (True, False):
                with self.subTest(extra_parts=bool(extra_parts), expected=expected):
                    for name, stated in (
                        ("excel_chart_axis_present", {"expected_present": expected}),
                        ("excel_chart_axis_line_visible", {"expected_visible": expected}),
                    ):
                        self.assertIs(
                            self.check(doc, name, sheet="one", axis="value", **stated), drawn is expected
                        )
            # Another axis of the role that is drawn settles it.
            self.assertTrue(
                self.check(doc, "excel_chart_axis_present", sheet="one", axis="category", expected_present=True)
            )
        # A bare switch deletes the axis by the schema, which LibreOffice reads off in an Office 2007 workbook.
        for extra_parts, deleted in (({}, True), (EXCEL_2007_APP, None)):
            doc = self.workbook({"one": chart_space(axes=axis() + bare)}, extra_parts=extra_parts)
            for expected in (True, False):
                with self.subTest(bare=True, extra_parts=bool(extra_parts), expected=expected):
                    self.assertEqual(
                        self.check(doc, "excel_chart_axis_present", sheet="one", axis="value", expected_present=expected),
                        deleted is not None and expected is not deleted,
                    )

    def test_axis_bounds_come_from_the_scaling_block(self) -> None:
        value_axis = axis(
            "valAx",
            identifier="222",
            position="l",
            scaling='<c:max val="100"/><c:min val="20"/>',
            body='<c:majorUnit val="10"/>',
        )
        doc = self.workbook({"one": chart_space(axes=axis() + value_axis)})
        for name, expected in (("maximum", 100), ("minimum", 20), ("major_unit", 10)):
            self.assertTrue(
                self.check(
                    doc,
                    "excel_chart_axis_scale",
                    sheet="one",
                    axis="value",
                    axis_property=name,
                    expected_value=expected,
                ),
                name,
            )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_axis_scale",
                sheet="one",
                axis="value",
                axis_property="minor_unit",
                expected_value=5,
            )
        )

    def test_axis_scale_honours_its_comparison(self) -> None:
        value_axis = axis(
            "valAx", identifier="222", position="l", scaling='<c:max val="100"/>'
        )
        doc = self.workbook({"one": chart_space(axes=axis() + value_axis)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_scale",
                sheet="one",
                axis="value",
                axis_property="maximum",
                expected_value=50,
                number_comparison="greater_than",
            )
        )

    def test_unstated_tick_marks_are_read_by_the_writer(self) -> None:
        """Excel draws an unstated major tick outside and no minor tick; LibreOffice
        does so only in a workbook claiming Excel 2007 and crosses both elsewhere."""
        def tick(doc: OpenXmlPackage, kind: str, position: str) -> bool:
            return self.check(
                doc, "excel_chart_axis_tick_mark", sheet="one", axis="category",
                tick_kind=kind, expected_position=position,
            )

        doc = self.workbook({"one": chart_space()})
        claimed = self.workbook({"one": chart_space()}, extra_parts=EXCEL_2007_APP)
        for kind in ("major", "minor"):
            for position in ("out", "in", "cross", "none"):
                with self.subTest(kind=kind, position=position):
                    self.assertFalse(tick(doc, kind, position))
                    self.assertEqual(tick(claimed, kind, position), position == {"major": "out", "minor": "none"}[kind])
        # A tick mark stated without a value crosses by the schema.
        bare = self.workbook({"one": chart_space(axes=axis(body="<c:majorTickMark/>"))})
        self.assertTrue(tick(bare, "major", "cross"))

    def test_an_axis_that_may_not_be_drawn_tells_only_that_it_draws_no_ticks(self) -> None:
        """An axis stating no c:delete, as openpyxl writes it, is hidden by Excel and drawn by LibreOffice."""
        def tick(stated: str, position: str) -> bool:
            undecided = axis(body=f'<c:majorTickMark val="{stated}"/>').replace('<c:delete val="0"/>', "")
            doc = self.workbook({"one": chart_space(axes=undecided + axis("valAx", identifier="222", position="l"))})
            return self.check(
                doc, "excel_chart_axis_tick_mark", sheet="one", axis="category",
                tick_kind="major", expected_position=position,
            )

        self.assertFalse(tick("out", "out"))
        self.assertFalse(tick("out", "none"))
        self.assertTrue(tick("none", "none"))

    def test_tick_marks_read_the_stated_position(self) -> None:
        doc = self.workbook(
            {"one": chart_space(axes=axis(body='<c:majorTickMark val="out"/>'))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_tick_mark",
                sheet="one",
                tick_kind="major",
                expected_position="out",
            )
        )

    def test_no_tick_marks_are_asked_of_every_axis_of_the_role(self) -> None:
        """A combo chart's secondary value axis stating none does not answer for the primary one."""
        def book(primary: str, secondary: str, *, deleted: bool = False) -> OpenXmlPackage:
            secondary_axis = axis(
                "valAx", identifier="444", position="r", body=f'<c:majorTickMark val="{secondary}"/>'
            )
            if deleted:
                secondary_axis = secondary_axis.replace('<c:delete val="0"/>', '<c:delete val="1"/>')
            axes = (
                axis()
                + axis("valAx", identifier="222", position="l", body=f'<c:majorTickMark val="{primary}"/>')
                + axis(identifier="333").replace('<c:delete val="0"/>', '<c:delete val="1"/>')
                + secondary_axis
            )
            plots = plot(series_list=series(values=["1"])) + plot(
                "lineChart", series_list=series(values=["2"]), axis_ids=("333", "444")
            )
            return self.workbook({"one": chart_space(plots=plots, axes=axes)})

        def tick(doc: OpenXmlPackage, position: str) -> bool:
            return self.check(
                doc, "excel_chart_axis_tick_mark", sheet="one", axis="value",
                tick_kind="major", expected_position=position,
            )

        combo = book("out", "none")
        self.assertFalse(tick(combo, "none"))
        self.assertTrue(tick(combo, "out"))
        self.assertTrue(tick(book("none", "none"), "none"))
        # A deleted axis draws no tick marks, whatever it states.
        hidden = book("none", "out", deleted=True)
        self.assertTrue(tick(hidden, "none"))
        self.assertFalse(tick(hidden, "out"))

    def test_axis_title_and_number_format(self) -> None:
        value_axis = axis(
            "valAx",
            identifier="222",
            position="l",
            body=(
                title("平均成绩")
                + '<c:numFmt formatCode="0.0%"/>'
            ),
        )
        doc = self.workbook({"one": chart_space(axes=axis() + value_axis)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_title",
                sheet="one",
                axis="value",
                expected_texts=["平均成绩"],
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_number_format",
                sheet="one",
                axis="value",
                expected_formats=["0.0%"],
            )
        )

    def test_an_axis_title_stated_without_text_shows_the_placeholder(self) -> None:
        """Excel and LibreOffice draw "Axis Title", or its translation, in an axis title with no text."""
        empty = '<c:title><c:overlay val="0"/></c:title>'
        value_axis = axis("valAx", identifier="222", position="l", body=empty)
        doc = self.workbook({"one": chart_space(axes=axis() + value_axis)})
        for axis_name, relation, texts, expected in (
            ("value", "absent", ["Axis Title"], False),
            ("value", "absent", ["坐标轴标题"], False),
            ("value", "absent", ["Sales"], True),
            ("value", "contains_any", ["Axis Title", "坐标轴标题"], True),
            ("value", "equals", ["Axis Title"], False),
            ("category", "absent", ["Axis Title"], True),
            ("category", "contains_any", ["Axis Title", "坐标轴标题"], False),
            ("", "contains_any", ["Axis Title", "坐标轴标题"], True),
            ("", "absent", ["Axis Title"], False),
        ):
            with self.subTest(axis=axis_name, relation=relation, texts=texts):
                self.assertIs(
                    self.check(
                        doc, "excel_chart_axis_title", sheet="one", axis=axis_name,
                        relation=relation, expected_texts=texts,
                    ),
                    expected,
                )

    def test_a_linked_axis_reads_the_cells_from_the_recalculated_copy(self) -> None:
        # openpyxl writes a formula cell with an empty <v/>; an axis linked to its
        # source, saved by LibreOffice with the source's own code ("Source format"
        # ticked), would show no format over the submission's blank cells. The
        # scorer reads the cells from the recalculated copy, where the values and
        # their 0.0% format are present.
        value_axis = axis(
            "valAx", identifier="222", position="l",
            body='<c:numFmt formatCode="0.0%" sourceLinked="1"/>',
        )
        space = chart_space(
            plots=plot(series_list=series(values=["0.1", "0.2", "0.3"])),
            axes=axis() + value_axis,
        )
        styles = styles_part((0, 164), {164: "0.0%"})
        empty = ('<sheetData>'
                 '<row r="2"><c r="B2" s="1"><f>0.1+0</f><v></v></c></row>'
                 '<row r="3"><c r="B3" s="1"><f>0.2+0</f><v></v></c></row>'
                 '<row r="4"><c r="B4" s="1"><f>0.3+0</f><v></v></c></row>'
                 '</sheetData>')
        filled = empty.replace("<v></v>", "<v>0.1</v>", 1)
        filled = filled.replace("<v></v>", "<v>0.2</v>", 1).replace("<v></v>", "<v>0.3</v>", 1)
        submission = self.workbook({"Sheet1": space}, sheet_bodies={"Sheet1": empty},
                                   extra_parts={"xl/styles.xml": styles})
        recalc = self.workbook({"Sheet1": space}, sheet_bodies={"Sheet1": filled},
                               extra_parts={"xl/styles.xml": styles})
        spec = next(s for s in chart.RULE_SPECS if s.name == "excel_chart_axis_number_format")
        rule = RuleDefinition(
            "excel_chart_axis_number_format",
            {"sheet": "Sheet1", "axis": "value", "expected_formats": ["0.0%"]},
            id="t", error_message="t",
        )
        self.assertFalse(spec.evaluate(submission, rule, None, None))
        self.assertTrue(spec.evaluate(submission, rule, None, recalc))

    def test_label_rotation_is_compared_by_its_size_unless_a_direction_is_stated(self) -> None:
        """``rot`` turns clockwise; Excel's Custom angle shows it as it is and LibreOffice's Rotate text negated.

        +2700000 is what Excel's 45 degrees and LibreOffice's -45 write, labels
        falling to the right; -2700000 is LibreOffice's 45 and Excel's -45,
        labels rising; -5400000 reads upwards. A number of degrees alone is
        either, since the two applications count it opposite ways.
        """
        for rotation, answers in (
            ("-5400000", {(90, ""): True, (-90, ""): True, (90, "counterclockwise"): True, (90, "clockwise"): False, (45, ""): False}),
            ("2700000", {(45, ""): True, (-45, ""): True, (45, "clockwise"): True, (45, "counterclockwise"): False, (315, ""): False}),
            ("-2700000", {(45, ""): True, (45, "counterclockwise"): True, (45, "clockwise"): False}),
            ("-60", {(0.001, ""): True, (0, ""): True, (0, "clockwise"): True, (1, ""): False}),
            ("0", {(0, ""): True, (0, "clockwise"): True, (0, "counterclockwise"): True}),
        ):
            rotated = axis(body=f'<c:txPr><a:bodyPr rot="{rotation}" vert="horz"/><a:lstStyle/><a:p/></c:txPr>')
            doc = self.workbook({"one": chart_space(axes=rotated)})
            for (degrees, direction), answer in answers.items():
                with self.subTest(rotation=rotation, degrees=degrees, direction=direction):
                    stated = {"direction": direction} if direction else {}
                    self.assertEqual(
                        self.check(
                            doc,
                            "excel_chart_axis_text_rotation",
                            sheet="one",
                            axis="category",
                            expected_degrees=degrees,
                            **stated,
                        ),
                        answer,
                    )

    def test_a_rotation_beyond_a_quarter_turn_states_no_angle(self) -> None:
        # Excel writes rot="-60000000" on labels it leaves to place as they fit; LibreOffice draws
        # any angle past a quarter turn unturned, and Excel's pane offers none.
        for rotation in ("-60000000", "25200000", "16200000", "18900000", "8100000"):
            rotated = axis(
                body=f'<c:txPr><a:bodyPr rot="{rotation}" vert="horz"/><a:lstStyle/><a:p/></c:txPr>'
            )
            doc = self.workbook({"one": chart_space(axes=rotated)})
            for degrees in (0, 80, 60, 45, 90, 135):
                with self.subTest(rotation=rotation, degrees=degrees):
                    self.assertFalse(
                        self.check(
                            doc,
                            "excel_chart_axis_text_rotation",
                            sheet="one",
                            axis="category",
                            expected_degrees=degrees,
                        )
                    )

    def test_vertical_or_stacked_labels_state_no_angle(self) -> None:
        # Excel turns vert="vert" text a quarter turn and stacks wordArtVert; LibreOffice stacks
        # the latter and reads the former by rot alone.
        for vertical in ("vert", "vert270", "wordArtVert", "eaVert"):
            rotated = axis(body=f'<c:txPr><a:bodyPr rot="0" vert="{vertical}"/><a:lstStyle/><a:p/></c:txPr>')
            doc = self.workbook({"one": chart_space(axes=rotated)})
            for degrees in (0, 90, -90):
                with self.subTest(vertical=vertical, degrees=degrees):
                    self.assertFalse(
                        self.check(
                            doc, "excel_chart_axis_text_rotation", sheet="one", axis="category", expected_degrees=degrees
                        )
                    )
        plain = axis(body='<c:txPr><a:bodyPr rot="-2700000"/><a:lstStyle/><a:p/></c:txPr>')
        doc = self.workbook({"one": chart_space(axes=plain)})
        self.assertTrue(
            self.check(doc, "excel_chart_axis_text_rotation", sheet="one", axis="category", expected_degrees=45)
        )

    def test_a_direction_outside_the_two_is_not_guessed_at(self) -> None:
        rotated = axis(body='<c:txPr><a:bodyPr rot="-2700000"/><a:lstStyle/><a:p/></c:txPr>')
        doc = self.workbook({"one": chart_space(axes=rotated)})
        self.assertFalse(
            self.check(
                doc, "excel_chart_axis_text_rotation", sheet="one", axis="category", expected_degrees=45, direction="up"
            )
        )

    def test_only_an_explicit_no_fill_hides_an_axis_line(self) -> None:
        hidden = axis(body="<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>")
        doc = self.workbook({"one": chart_space(axes=hidden)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_axis_line_visible",
                sheet="one",
                axis="category",
                expected_visible=False,
            )
        )
        plain = self.workbook({"one": chart_space(axes=axis())})
        self.assertTrue(
            self.check(
                plain,
                "excel_chart_axis_line_visible",
                sheet="one",
                axis="category",
                expected_visible=True,
            )
        )

    def test_axis_pairs_count_the_secondary_axis(self) -> None:
        primary = plot("barChart", axis_ids=("111", "222"))
        secondary = plot("lineChart", axis_ids=("333", "444"))
        axes = (
            axis()
            + axis("valAx", identifier="222", position="l")
            + axis(identifier="333", position="b")
            + axis("valAx", identifier="444", position="r")
        )
        doc = self.workbook({"one": chart_space(plots=primary + secondary, axes=axes)})
        self.assertTrue(
            self.check(doc, "excel_chart_axis_pair_count", sheet="one", expected_count=2)
        )
        single = self.workbook({"one": chart_space()})
        self.assertTrue(
            self.check(single, "excel_chart_axis_pair_count", sheet="one", expected_count=1)
        )
        self.assertFalse(
            self.check(single, "excel_chart_axis_pair_count", sheet="one", expected_count=2)
        )


class ChartSeriesTests(ExcelChartCase):
    def two_series(self, **kwargs: object) -> OpenXmlPackage:
        first = series(name="计划发布", values=["1", "2", "3"], categories=["一", "二", "三"])
        second = series(name="实际发布", values=["4", "5", "6"], **kwargs)
        return self.workbook({"one": chart_space(plots=plot(series_list=first + second))})

    def test_series_index_counts_in_plot_order(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_name",
                sheet="one",
                series_index=2,
                expected_texts=["实际发布"],
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_name",
                sheet="one",
                series_index=1,
                expected_texts=["实际发布"],
            )
        )

    def test_series_name_selects_by_overlapping_text(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_values",
                sheet="one",
                series_name="实际",
                expected_values=[4, 5, 6],
            )
        )

    def test_series_values_must_match_in_count_and_order(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_values",
                sheet="one",
                series_index=1,
                expected_values=[1, 2, 3],
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_values",
                sheet="one",
                series_index=1,
                expected_values=[1, 2],
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_values",
                sheet="one",
                series_index=1,
                expected_values=[3, 2, 1],
            )
        )

    def test_series_names_read_the_ordered_legend(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_names",
                sheet="one",
                expected_names=["计划发布", "实际发布"],
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_names",
                sheet="one",
                expected_names=["计划发布"],
                relation="starts_with",
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_series_names", sheet="one", expected_names=["计划发布"]
            )
        )

    def test_series_categories_in_order_and_by_containment(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_categories",
                sheet="one",
                series_index=1,
                expected_categories=["一", "二", "三"],
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_categories",
                sheet="one",
                series_index=1,
                expected_categories=["三", "一"],
                relation="contains_all",
            )
        )

    def test_series_reference_names_the_range_exactly(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_reference",
                sheet="one",
                series_index=1,
                reference_kind="values",
                expected_references=["B2:B4"],
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_reference",
                sheet="one",
                series_index=1,
                reference_kind="categories",
                expected_references=["Sheet1!$A$2:$A$4"],
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_reference",
                sheet="one",
                series_index=1,
                reference_kind="values",
                expected_references=["C2:C4"],
            )
        )
        # B2:B4 is part of B2:B40, but is another range.
        longer = self.workbook(
            {
                "one": chart_space(
                    plots=plot(
                        series_list=series(values=["1"], value_formula="Sheet1!$B$2:$B$40")
                    ),
                )
            }
        )
        self.assertFalse(
            self.check(
                longer,
                "excel_chart_series_reference",
                sheet="one",
                series_index=1,
                reference_kind="values",
                expected_references=["B2:B4"],
            )
        )

    def test_a_defined_name_reads_the_range_it_stands_for(self) -> None:
        """Excel and LibreOffice write a workbook name as [0]!Name, a sheet's as 'Sheet'!Name."""
        names = (
            "<definedName name=\"Sales\">'My Sheet'!$B$2:$B$4</definedName>"
            "<definedName name=\"Sales\" localSheetId=\"1\">'My Sheet'!$B$2:$B$9</definedName>"
            "<definedName name=\"Local\" localSheetId=\"0\">'My Sheet'!$B$2:$B$4</definedName>"
        )
        for formula, expected in (
            ("[0]!Sales", True),
            ("'My Sheet'!Local", True),
            ("Other!Sales", False),
            ("[0]!Missing", False),
        ):
            with self.subTest(formula=formula):
                doc = self.workbook(
                    {
                        "My Sheet": chart_space(
                            plots=plot(series_list=series(values=["1"], value_formula=formula)),
                        )
                    },
                    extra_sheets=("Other",),
                    defined_names=names,
                )
                for references, found in ((["'My Sheet'!B2:B4"], expected), (["B2:B5"], False)):
                    self.assertEqual(
                        self.check(
                            doc, "excel_chart_series_reference", sheet="My Sheet",
                            series_index=1, reference_kind="values",
                            expected_references=references,
                        ),
                        found,
                    )

    def test_series_fill_and_line_colours(self) -> None:
        properties = (
            "<c:spPr>"
            + solid_fill("4F81BD")
            + "<a:ln>"
            + solid_fill("FFFFFF")
            + "</a:ln></c:spPr>"
        )
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(properties=properties)))}
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_fill_color", sheet="one", expected_color="4F81BD"
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_line_color", sheet="one", expected_color="FFFFFF"
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_series_fill_color", sheet="one", expected_color="FFFFFF"
            )
        )

    def test_a_theme_colour_carries_its_darken_step(self) -> None:
        properties = "<c:spPr>" + solid_fill(
            "accent3", scheme=True, transforms='<a:lumMod val="75000"/>'
        ) + "</c:spPr>"
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(properties=properties)))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_fill_color",
                sheet="one",
                expected_color="accent3",
                expected_luminance_percent=-25,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_fill_color",
                sheet="one",
                expected_color="accent3",
                expected_luminance_percent=-24.999,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_series_fill_color",
                sheet="one",
                expected_color="accent3",
                expected_luminance_percent=-50,
            )
        )

    def test_a_preset_colour_is_the_one_the_preset_table_paints(self) -> None:
        """DrawingML's preset green is 008000, not the CSS lime 00FF00, with or without a step."""
        for transforms, luminance in (("", None), ('<a:lumMod val="75000"/>', -25)):
            properties = (
                f'<c:spPr><a:solidFill><a:prstClr val="green">{transforms}</a:prstClr></a:solidFill></c:spPr>'
            )
            doc = self.workbook({"one": chart_space(plots=plot(series_list=series(properties=properties)))})
            step = {} if luminance is None else {"expected_luminance_percent": luminance}
            with self.subTest(transforms=transforms):
                self.assertTrue(
                    self.check(doc, "excel_chart_series_fill_color", sheet="one", expected_color="008000", **step)
                )
                self.assertFalse(
                    self.check(doc, "excel_chart_series_fill_color", sheet="one", expected_color="00FF00", **step)
                )

    def test_a_theme_colour_carries_its_lighten_step(self) -> None:
        transforms = '<a:lumMod val="40000"/><a:lumOff val="60000"/>'
        properties = "<c:spPr>" + solid_fill(
            "accent4", scheme=True, transforms=transforms
        ) + "</c:spPr>"
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(properties=properties)))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_fill_color",
                sheet="one",
                expected_color="accent4",
                expected_luminance_percent=60,
            )
        )

    def test_a_theme_colour_answers_to_the_hex_it_paints(self) -> None:
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
            '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1>'
            "</a:clrScheme></a:themeElements></a:theme>"
        )

        def book(fill: str) -> OpenXmlPackage:
            return self.workbook(
                {"one": chart_space(plots=plot(series_list=series(properties=f"<c:spPr>{fill}</c:spPr>")))},
                workbook_relationships=relationship("rIdTheme", f"{R}/theme", "theme/theme1.xml"),
                extra_parts={"xl/theme/theme1.xml": theme},
            )

        plain = book(solid_fill("accent1", scheme=True))
        self.assertTrue(
            self.check(plain, "excel_chart_series_fill_color", sheet="one", expected_color="5B9BD5")
        )
        self.assertTrue(
            self.check(plain, "excel_chart_series_fill_color", sheet="one", expected_color="accent1")
        )
        # Darker 25% of accent 1 in the Office 2013 palette is the swatch 2F75B5.
        darker = book(solid_fill("accent1", scheme=True, transforms='<a:lumMod val="75000"/>'))
        self.assertTrue(
            self.check(darker, "excel_chart_series_fill_color", sheet="one", expected_color="2F75B5")
        )
        self.assertFalse(
            self.check(darker, "excel_chart_series_fill_color", sheet="one", expected_color="5B9BD5")
        )
        self.assertFalse(
            self.check(darker, "excel_chart_series_fill_color", sheet="one", expected_color="accent1")
        )

    def test_a_darkened_rgb_is_not_the_colour_it_starts_from(self) -> None:
        properties = "<c:spPr>" + solid_fill("FF0000", transforms='<a:lumMod val="50000"/>') + "</c:spPr>"
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(properties=properties)))}
        )
        self.assertFalse(
            self.check(doc, "excel_chart_series_fill_color", sheet="one", expected_color="FF0000")
        )
        self.assertTrue(
            self.check(doc, "excel_chart_series_fill_color", sheet="one", expected_color="800000")
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_fill_color", sheet="one",
                expected_color="FF0000", expected_luminance_percent=-50,
            )
        )

    def test_a_stepped_colour_saved_as_rgb_answers_the_step(self) -> None:
        theme = (
            f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
            '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1>'
            "</a:clrScheme></a:themeElements></a:theme>"
        )

        def painted(fill: str, expected: str, luminance: float) -> bool:
            doc = self.workbook(
                {"one": chart_space(plots=plot(series_list=series(properties=f"<c:spPr>{fill}</c:spPr>")))},
                workbook_relationships=relationship("rIdTheme", f"{R}/theme", "theme/theme1.xml"),
                extra_parts={"xl/theme/theme1.xml": theme},
            )
            return self.check(
                doc, "excel_chart_series_fill_color", sheet="one",
                expected_color=expected, expected_luminance_percent=luminance,
            )

        # Darker 25% and lighter 60% of accent 1 are the swatches 2F75B5 and BDD7EE.
        for fill, expected, luminance, answer in (
            (solid_fill("2F75B5"), "accent1", -25, True),
            (solid_fill("2F75B5"), "5B9BD5", -25, True),
            (solid_fill("BDD7EE"), "accent1", 60, True),
            (solid_fill("5B9BD5"), "accent1", -25, False),
            (solid_fill("2F75B5"), "accent1", -50, False),
            (solid_fill("accent1", scheme=True), "accent1", -25, False),
        ):
            with self.subTest(fill=fill, expected=expected, luminance=luminance):
                self.assertIs(painted(fill, expected, luminance), answer)


    def test_a_theme_colour_asked_for_answers_to_the_hex_the_theme_gives_it(self) -> None:
        """A LibreOffice save writes a theme fill back as its hex, as a script typing the hex does."""
        def book(fill: str) -> OpenXmlPackage:
            return self.workbook(
                {"one": chart_space(plots=plot(series_list=series(properties=f"<c:spPr>{fill}</c:spPr>")))},
                workbook_relationships=relationship("rIdTheme", f"{R}/theme", "theme/theme1.xml"),
                extra_parts={"xl/theme/theme1.xml": ACCENT_THEME},
            )

        for fill, expected, answer in (
            (solid_fill("5B9BD5"), "accent1", True),
            (solid_fill("5B9BD5"), "Accent 1", True),
            (solid_fill("5B9BD5"), "accent2", False),
            (solid_fill("ED7D31"), "accent2", True),
            (solid_fill("000000"), "tx1", True),
            (solid_fill("000000"), "Text 1", True),
            (solid_fill("000000"), "dk1", True),
            (solid_fill("FFFFFF"), "bg1", True),
            (solid_fill("tx1", scheme=True), "dk1", True),
            (solid_fill("5B9BD5", transforms='<a:lumMod val="75000"/>'), "accent1", False),
            (solid_fill("5B9BD6"), "accent1", False),
        ):
            with self.subTest(fill=fill, expected=expected):
                self.assertIs(
                    self.check(book(fill), "excel_chart_series_fill_color", sheet="one", expected_color=expected),
                    answer,
                )

    def test_overlap_is_a_percentage(self) -> None:
        body = '<c:gapWidth val="60"/><c:overlap val="-27"/>'
        doc = self.workbook({"one": chart_space(plots=plot(body=body))})
        self.assertTrue(
            self.check(doc, "excel_chart_series_overlap", sheet="one", expected_percent=-27)
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_series_overlap",
                sheet="one",
                expected_percent=0,
                number_comparison="not_equals",
            )
        )


    def test_a_bar_plot_stating_no_overlap_draws_the_schema_default(self) -> None:
        for kind, body in (("barChart", ""), ("bar3DChart", ""), ("barChart", "<c:overlap/>")):
            doc = self.workbook({"one": chart_space(plots=plot(kind, body=body))})
            with self.subTest(kind=kind, body=body):
                self.assertIs(
                    self.check(doc, "excel_chart_series_overlap", sheet="one", expected_percent=0),
                    kind == "barChart",
                )
        # A stacked plot stating no overlap is drawn overlapping fully by LibreOffice and
        # at 0% by Excel.
        stacked = self.workbook(
            {"one": chart_space(plots=plot(body='<c:grouping val="stacked"/>'))}
        )
        for expected in (0, 100):
            self.assertFalse(
                self.check(stacked, "excel_chart_series_overlap", sheet="one", expected_percent=expected)
            )

class ChartTrendlineTests(ExcelChartCase):
    def trendline(self, body: str) -> OpenXmlPackage:
        return self.workbook(
            {
                "one": chart_space(
                    plots=plot(
                        "scatterChart",
                        series_list=series(name="产品B", trendline=f"<c:trendline>{body}</c:trendline>"),
                    )
                )
            }
        )

    def test_trendline_kind_defaults_to_linear(self) -> None:
        doc = self.trendline("")
        self.assertTrue(
            self.check(doc, "excel_chart_trendline", sheet="one", expected_type="linear")
        )
        self.assertFalse(
            self.check(doc, "excel_chart_trendline", sheet="one", expected_type="exp")
        )

    def test_trendline_kind_is_read_when_stated(self) -> None:
        doc = self.trendline('<c:trendlineType val="movingAvg"/>')
        self.assertTrue(
            self.check(doc, "excel_chart_trendline", sheet="one", expected_type="movingAvg")
        )


class ChartDataLabelTests(ExcelChartCase):
    def test_a_chart_plotting_no_series_answers_neither_way(self) -> None:
        # Every c:ser deleted, the plot's own labels left on.
        labels = data_labels(shown=("showVal",))
        doc = self.workbook({"one": chart_space(plots=plot(body=labels))})
        for expected in (True, False):
            with self.subTest(expected=expected):
                self.assertFalse(self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=expected))
                self.assertFalse(
                    self.check(
                        doc, "excel_chart_data_label_content", sheet="one", content="value", expected_shown=expected
                    )
                )

    def test_label_settings_with_every_switch_off_show_no_labels(self) -> None:
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=data_labels())))}
        )
        self.assertFalse(
            self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=True)
        )
        self.assertTrue(
            self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=False)
        )

    def test_labels_are_shown_when_a_field_is_switched_on(self) -> None:
        labels = data_labels(shown=("showPercent",))
        doc = self.workbook(
            {"one": chart_space(plots=plot("pieChart", series_list=series(labels=labels)))}
        )
        self.assertTrue(
            self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=True)
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_data_label_content",
                sheet="one",
                content="percent",
                expected_shown=True,
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_data_label_content",
                sheet="one",
                content="series_name",
                expected_shown=False,
            )
        )

    def test_a_field_a_label_group_does_not_state_is_read_by_the_writer(self) -> None:
        # openpyxl's DataLabelList(showVal=True) and xlsxwriter's data_labels
        # write showVal alone. In a workbook claiming Excel 2007 (xlsxwriter's)
        # Excel and LibreOffice hide every field it leaves out; elsewhere
        # LibreOffice shows them and Excel does not, so they answer neither way.
        labels = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
        for options, unstated in (({}, None), ({"extra_parts": EXCEL_2007_APP}, False)):
            bar = self.workbook({"one": chart_space(plots=plot(series_list=series(labels=labels)))}, **options)
            pie = self.workbook(
                {"one": chart_space(plots=plot("pieChart", series_list=series(labels=labels)))}, **options
            )
            self.assertTrue(self.check(bar, "excel_chart_data_label_content", sheet="one", content="value"))
            self.assertTrue(self.check(bar, "excel_chart_data_labels", sheet="one"))
            for doc, content in (
                (bar, "category_name"),
                (bar, "series_name"),
                (bar, "legend_key"),
                (pie, "percent"),
            ):
                with self.subTest(options=options, content=content):
                    for expected in (True, False):
                        self.assertEqual(
                            self.check(
                                doc, "excel_chart_data_label_content", sheet="one",
                                content=content, expected_shown=expected,
                            ),
                            unstated is expected,
                        )
            # Only a pie shows a percentage, and only a bubble chart a bubble size.
            self.assertTrue(
                self.check(bar, "excel_chart_data_label_content", sheet="one", content="percent", expected_shown=False)
            )
            self.assertTrue(
                self.check(
                    pie, "excel_chart_data_label_content", sheet="one", content="bubble_size", expected_shown=False
                )
            )
        off = '<c:dLbls><c:showVal val="1"/><c:showCatName val="0"/></c:dLbls>'
        doc = self.workbook({"one": chart_space(plots=plot(series_list=series(labels=off)))})
        self.assertTrue(
            self.check(doc, "excel_chart_data_label_content", sheet="one", content="category_name", expected_shown=False)
        )

    def test_a_label_group_stating_no_field_answers_neither_way_outside_excel_2007(self) -> None:
        empty = '<c:dLbls><c:dLblPos val="t"/></c:dLbls>'
        doc = self.workbook({"one": chart_space(plots=plot("lineChart", series_list=series(labels=empty)))})
        self.assertFalse(self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=True))
        self.assertFalse(self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=False))
        claimed = self.workbook(
            {"one": chart_space(plots=plot("lineChart", series_list=series(labels=empty)))},
            extra_parts=EXCEL_2007_APP,
        )
        self.assertTrue(self.check(claimed, "excel_chart_data_labels", sheet="one", expected_shown=False))
        # A field written without a value is on by the schema, which LibreOffice
        # follows except in a workbook claiming Excel 2007.
        bare = '<c:dLbls><c:showVal/></c:dLbls>'
        doc = self.workbook({"one": chart_space(plots=plot(series_list=series(labels=bare)))})
        self.assertTrue(self.check(doc, "excel_chart_data_label_content", sheet="one", content="value"))
        claimed = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=bare)))}, extra_parts=EXCEL_2007_APP
        )
        for expected in (True, False):
            self.assertFalse(
                self.check(
                    claimed, "excel_chart_data_label_content", sheet="one", content="value", expected_shown=expected
                )
            )


    def test_a_chart_stating_no_labels_hides_every_field(self) -> None:
        doc = self.workbook({"one": chart_space(plots=plot(series_list=series()))})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_data_label_content",
                sheet="one",
                content="series_name",
                expected_shown=False,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_data_label_content",
                sheet="one",
                content="series_name",
                expected_shown=True,
            )
        )

    def test_hiding_labels_is_not_answered_by_a_chart_holding_literal_data(self) -> None:
        # Excel plots a series of literal values and LibreOffice drops it, so neither the labels
        # nor their absence can be told.
        literal = (
            '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt>'
            '<c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit></c:val>'
        )
        plotted = '<c:ser><c:idx val="0"/><c:order val="0"/>' + data_labels(shown=("showVal",)) + literal + "</c:ser>"
        doc = self.workbook({"one": chart_space(plots=plot(series_list=plotted))})
        for name, params in (("excel_chart_data_labels", {}), ("excel_chart_data_label_content", {"content": "value"})):
            for shown in (True, False):
                with self.subTest(rule=name, shown=shown):
                    self.assertFalse(self.check(doc, name, sheet="one", expected_shown=shown, **params))

    def test_label_number_format(self) -> None:
        labels = data_labels(
            shown=("showVal",),
            body='<c:numFmt formatCode="0.0%" sourceLinked="0"/>',
        )
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=labels)))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_data_label_number_format",
                sheet="one",
                expected_formats=["0.0%"],
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_data_label_number_format",
                sheet="one",
                expected_formats=["#,##0"],
            )
        )

    def test_a_format_code_is_compared_by_how_it_shows_a_value(self) -> None:
        # LibreOffice respells the codes it saves: it escapes the literals of yyyy-mm-dd and
        # #,##0"元" and writes a colour in capitals.
        for stated, expected, answer in (
            ("yyyy\\-mm\\-dd", "yyyy-mm-dd", True),
            ("#,##0\\元", '#,##0"元"', True),
            ("[BLUE]0.00", "[Blue]0.00", True),
            ("0.00", "0.0", False),
            ("yyyy\\-mm\\-dd", "yyyy/mm/dd", False),
        ):
            number_format = f'<c:numFmt formatCode="{stated}" sourceLinked="0"/>'
            labels = data_labels(shown=("showVal",), body=number_format)
            value_axis = axis("valAx", identifier="222", position="l", body=number_format)
            doc = self.workbook(
                {"one": chart_space(plots=plot(series_list=series(labels=labels)), axes=axis() + value_axis)}
            )
            for name, params in (
                ("excel_chart_data_label_number_format", {}),
                ("excel_chart_axis_number_format", {"axis": "value"}),
            ):
                with self.subTest(stated=stated, rule=name):
                    self.assertIs(self.check(doc, name, sheet="one", expected_formats=[expected], **params), answer)

    def test_a_linked_format_libreoffice_respelled_in_its_copy_is_the_cells_format(self) -> None:
        # The recalculated copy is a LibreOffice save, which writes the cells' yyyy-mm-dd as
        # yyyy\-mm\-dd.
        labels = data_labels(shown=("showVal",))
        space = chart_space(plots=plot(series_list=series(values=["45000", "45001", "45002"], labels=labels)))
        cells = sheet_data({"B2": 45000, "B3": 45001, "B4": 45002}, styles={"B2": 1, "B3": 1, "B4": 1})

        def book(code: str) -> OpenXmlPackage:
            return self.workbook(
                {"Sheet1": space},
                sheet_bodies={"Sheet1": cells},
                extra_parts={"xl/styles.xml": styles_part((0, 164), {164: code})},
            )

        submission, recalculated = book("yyyy-mm-dd"), book("yyyy\\-mm\\-dd")
        for name, params in (
            ("excel_chart_data_label_number_format", {}),
            ("excel_chart_axis_number_format", {"axis": "value"}),
        ):
            with self.subTest(rule=name):
                spec = next(spec for spec in chart.RULE_SPECS if spec.name == name)
                rule = RuleDefinition(
                    name, {"sheet": "Sheet1", "expected_formats": ["yyyy-mm-dd"], **params}, id="t", error_message="t"
                )
                self.assertTrue(spec.evaluate(submission, rule, None, recalculated))

    def test_point_label_number_format_overrides_the_group_default(self) -> None:
        labels = data_labels(
            shown=("showVal",),
            body=(
                '<c:numFmt formatCode="0.00" sourceLinked="0"/>'
                '<c:dLbl><c:idx val="0"/><c:numFmt formatCode="0%" sourceLinked="0"/><c:showVal val="1"/></c:dLbl>'
            )
        )
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=labels)))}
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_data_label_number_format",
                sheet="one",
                expected_formats=["0%"],
            )
        )

    def test_a_label_format_linked_to_its_source_shows_the_cells_format(self) -> None:
        # Linked labels, and labels stating no format, show each plotted cell's format;
        # one leaving sourceLinked out is drawn linked by LibreOffice and with its code
        # by Excel, so it is told only when the two agree.
        def book(number_format: str, cell_formats: tuple[int, int, int] = (1, 1, 1)) -> OpenXmlPackage:
            labels = data_labels(shown=("showVal",), body=number_format)
            return self.workbook(
                {"Sheet1": chart_space(plots=plot(series_list=series(values=["0.1", "0.2", "0.3"], labels=labels)))},
                sheet_bodies={
                    "Sheet1": sheet_data(
                        {"B2": 0.1, "B3": 0.2, "B4": 0.3},
                        styles=dict(zip(("B2", "B3", "B4"), cell_formats)),
                    )
                },
                extra_parts={"xl/styles.xml": styles_part((0, 164), {164: "0.0%"})},
            )

        for number_format, cell_formats, expected in (
            ('<c:numFmt formatCode="General" sourceLinked="1"/>', (1, 1, 1), {"0.0%": True, "General": False}),
            ("", (1, 1, 1), {"0.0%": True, "General": False}),
            ('<c:numFmt formatCode="General" sourceLinked="1"/>', (1, 0, 1), {"0.0%": False, "General": False}),
            ('<c:numFmt formatCode="0.0%"/>', (1, 1, 1), {"0.0%": True, "General": False}),
            ('<c:numFmt formatCode="0%"/>', (1, 1, 1), {"0.0%": False, "0%": False}),
            ('<c:numFmt formatCode="0%" sourceLinked="0"/>', (1, 1, 1), {"0.0%": False, "0%": True}),
        ):
            doc = book(number_format, cell_formats)
            for code, answer in expected.items():
                with self.subTest(number_format=number_format, cell_formats=cell_formats, code=code):
                    self.assertIs(
                        self.check(
                            doc, "excel_chart_data_label_number_format", sheet="Sheet1", expected_formats=[code]
                        ),
                        answer,
                    )

    def test_a_linked_label_reads_the_cells_from_the_recalculated_copy(self) -> None:
        # openpyxl writes a formula cell with an empty <v/>, so the submission's
        # cells read as blank and a label linked to its source would show no
        # format. The scorer reads the cells from LibreOffice's recalculated
        # copy, where the formula's value and its 0.0% format are present.
        labels = data_labels(shown=("showVal",), body='<c:numFmt formatCode="General" sourceLinked="1"/>')
        space = chart_space(plots=plot(series_list=series(values=["0.1", "0.2", "0.3"], labels=labels)))
        styles = styles_part((0, 164), {164: "0.0%"})
        empty = ('<sheetData>'
                 '<row r="2"><c r="B2" s="1"><f>0.1+0</f><v></v></c></row>'
                 '<row r="3"><c r="B3" s="1"><f>0.2+0</f><v></v></c></row>'
                 '<row r="4"><c r="B4" s="1"><f>0.3+0</f><v></v></c></row>'
                 '</sheetData>')
        filled = empty.replace("<v></v>", "<v>0.1</v>", 1)
        filled = filled.replace("<v></v>", "<v>0.2</v>", 1).replace("<v></v>", "<v>0.3</v>", 1)
        submission = self.workbook({"Sheet1": space}, sheet_bodies={"Sheet1": empty},
                                   extra_parts={"xl/styles.xml": styles})
        recalc = self.workbook({"Sheet1": space}, sheet_bodies={"Sheet1": filled},
                               extra_parts={"xl/styles.xml": styles})
        spec = next(s for s in chart.RULE_SPECS if s.name == "excel_chart_data_label_number_format")
        rule = RuleDefinition(
            "excel_chart_data_label_number_format",
            {"sheet": "Sheet1", "expected_formats": ["0.0%"]}, id="t", error_message="t",
        )
        self.assertFalse(spec.evaluate(submission, rule, None, None))
        self.assertTrue(spec.evaluate(submission, rule, None, recalc))


        # The share is worked out, not read from a cell: linked, it is drawn as 0%
        # whatever the cells or the stated code say; a value shown beside it keeps
        # its cell's format, so the label shows both.
        def book(number_format: str, shown: tuple[str, ...]) -> OpenXmlPackage:
            labels = data_labels(shown=shown, body=number_format)
            return self.workbook(
                {"Sheet1": chart_space(plots=plot("pieChart", series_list=series(values=["1", "2", "3"], labels=labels)), axes="")},
                sheet_bodies={
                    "Sheet1": sheet_data({"B2": 1, "B3": 2, "B4": 3}, styles={"B2": 1, "B3": 1, "B4": 1})
                },
                extra_parts={"xl/styles.xml": styles_part((0, 164), {164: "0.000"})},
            )

        share = ("showPercent",)
        both = ("showVal", "showPercent")
        for number_format, shown, expected in (
            ("", share, {"0%": True, "0.000": False}),
            ('<c:numFmt formatCode="0.00%" sourceLinked="1"/>', share, {"0%": True, "0.00%": False, "0.000": False}),
            ('<c:numFmt formatCode="0.0%" sourceLinked="0"/>', share, {"0.0%": True, "0%": False}),
            ('<c:numFmt formatCode="0%"/>', share, {"0%": True}),
            ('<c:numFmt formatCode="0.0%"/>', share, {"0.0%": False, "0%": False}),
            ("", both, {"0%": False, "0.000": False, "0%|0.000": True}),
            ('<c:numFmt formatCode="0.0%" sourceLinked="0"/>', both, {"0.0%": True, "0%|0.000": False}),
        ):
            doc = book(number_format, shown)
            for codes, answer in expected.items():
                with self.subTest(number_format=number_format, shown=shown, codes=codes):
                    self.assertIs(
                        self.check(
                            doc,
                            "excel_chart_data_label_number_format",
                            sheet="Sheet1",
                            expected_formats=codes.split("|"),
                        ),
                        answer,
                    )

    def test_a_label_showing_only_names_shows_no_number_format(self) -> None:
        for shown, answer in ((("showCatName",), False), (("showSerName", "showLegendKey"), False), (("showVal",), True)):
            labels = data_labels(shown=shown, body='<c:numFmt formatCode="0.0%" sourceLinked="0"/>')
            doc = self.workbook({"one": chart_space(plots=plot(series_list=series(values=["1", "2"], labels=labels)))})
            with self.subTest(shown=shown):
                self.assertIs(
                    self.check(doc, "excel_chart_data_label_number_format", sheet="one", expected_formats=["0.0%"]),
                    answer,
                )

    def test_a_linked_bubble_label_shows_the_formats_of_its_values_and_sizes(self) -> None:
        # Excel labels a bubble with its Y value and LibreOffice with its size, so a
        # linked label is told only by a format list holding both.
        data = (
            reference("xVal", "Sheet1!$A$2:$A$3", ["1", "2"], numeric=True)
            + reference("yVal", "Sheet1!$B$2:$B$3", ["3", "4"], numeric=True)
            + reference("bubbleSize", "Sheet1!$C$2:$C$3", ["50", "60"], numeric=True)
        )
        cells = sheet_data(
            {"A2": 1, "A3": 2, "B2": 3, "B3": 4, "C2": 50, "C3": 60},
            styles={"B2": 1, "B3": 1, "C2": 2, "C3": 2},
        )
        switches = '<c:showBubbleSize val="0"/>'
        for number_format, expected in (
            ("", {"0.00": False, "#,##0": False, "0.00|#,##0": True}),
            ('<c:numFmt formatCode="0.0%" sourceLinked="0"/>', {"0.0%": True, "0.00|#,##0": False}),
        ):
            labels = data_labels(shown=("showVal",), body=number_format).replace(
                "</c:dLbls>", f"{switches}</c:dLbls>"
            )
            doc = self.workbook(
                {"Sheet1": chart_space(plots=plot("bubbleChart", series_list=series(labels=labels, body=data)))},
                sheet_bodies={"Sheet1": cells},
                extra_parts={"xl/styles.xml": styles_part((0, 2, 3))},
            )
            for codes, answer in expected.items():
                with self.subTest(number_format=number_format, codes=codes):
                    self.assertIs(
                        self.check(
                            doc,
                            "excel_chart_data_label_number_format",
                            sheet="Sheet1",
                            expected_formats=codes.split("|"),
                        ),
                        answer,
                    )

    def test_a_linked_label_format_without_its_cells_reads_the_cache(self) -> None:
        values = (
            '<c:val><c:numRef><c:f>Gone!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.0%</c:formatCode>'
            '<c:ptCount val="2"/><c:pt idx="0"><c:v>0.1</c:v></c:pt>'
            '<c:pt idx="1" formatCode="0.00%"><c:v>0.2</c:v></c:pt></c:numCache></c:numRef></c:val>'
        )
        point = '<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>'
        for body, answer in (("", False), (point, True)):
            labels = data_labels(shown=("showVal",), body=f'{body}<c:numFmt formatCode="General" sourceLinked="1"/>')
            doc = self.workbook({"one": chart_space(plots=plot(series_list=series(labels=labels, body=values)))})
            with self.subTest(body=body):
                self.assertIs(
                    self.check(doc, "excel_chart_data_label_number_format", sheet="one", expected_formats=["0.0%"]),
                    answer,
                )

    def test_one_point_carries_a_label_of_its_own(self) -> None:
        singled = '<c:dLbl><c:idx val="1"/><c:showVal val="1"/></c:dLbl>'
        labels = data_labels(body=singled)
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=labels)))}
        )
        self.assertTrue(
            self.check(doc, "excel_chart_point_data_label", sheet="one", point_index=2)
        )
        self.assertFalse(
            self.check(doc, "excel_chart_point_data_label", sheet="one", point_index=1)
        )

    def test_a_deleted_point_label_is_not_a_label(self) -> None:
        singled = '<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>'
        doc = self.workbook(
            {
                "one": chart_space(
                    plots=plot(series_list=series(labels=data_labels(body=singled)))
                )
            }
        )
        self.assertFalse(
            self.check(doc, "excel_chart_point_data_label", sheet="one", point_index=2)
        )


class ChartFormattingTests(ExcelChartCase):
    def test_plot_area_and_chart_area_fills_are_told_apart(self) -> None:
        doc = self.workbook(
            {
                "one": chart_space(
                    plot_area_body="<c:spPr>" + solid_fill("F2F7FB") + "</c:spPr>",
                    space_body="<c:spPr>" + solid_fill("FFFFFF") + "</c:spPr>",
                )
            }
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="solid",
                expected_color="F2F7FB",
            )
        )
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="chart_area",
                fill_kind="solid",
                expected_color="FFFFFF",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="solid",
                expected_color="FFFFFF",
            )
        )

    def test_pattern_fill_names_its_preset(self) -> None:
        fill = (
            '<c:spPr><a:pattFill prst="dotGrid">'
            f'<a:fgClr>{color("000000")}</a:fgClr></a:pattFill></c:spPr>'
        )
        doc = self.workbook({"one": chart_space(plot_area_body=fill)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="pattern",
                expected_pattern="dotGrid",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="pattern",
                expected_pattern="solidDmnd",
            )
        )

    def test_a_texture_fill_is_answered_by_the_picture_fill(self) -> None:
        fill = '<c:spPr><a:blipFill><a:blip r:embed="rIdImage"/></a:blipFill></c:spPr>'
        doc = self.workbook({"one": chart_space(plot_area_body=fill)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="texture",
            )
        )

    def test_a_gradient_answers_a_colour_in_any_stop(self) -> None:
        fill = (
            "<c:spPr><a:gradFill><a:gsLst>"
            f'<a:gs pos="0">{color("FFFFFF")}</a:gs>'
            f'<a:gs pos="100000">{color("accent5", scheme=True)}</a:gs>'
            "</a:gsLst></a:gradFill></c:spPr>"
        )
        doc = self.workbook({"one": chart_space(plot_area_body=fill)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="plot_area",
                fill_kind="gradient",
                expected_color="accent5",
            )
        )

    def test_wall_fill_reads_the_named_surface(self) -> None:
        walls = (
            "<c:backWall><c:spPr>" + solid_fill("DDDDDD") + "</c:spPr></c:backWall>"
            "<c:floor><c:spPr>" + solid_fill("EEEEEE") + "</c:spPr></c:floor>"
        )
        doc = self.workbook({"one": chart_space(chart_body=walls)})
        self.assertTrue(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="back_wall",
                fill_kind="solid",
                expected_color="DDDDDD",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "excel_chart_area_fill",
                sheet="one",
                area="back_wall",
                fill_kind="solid",
                expected_color="EEEEEE",
            )
        )


class ChartPlottedDataTests(ExcelChartCase):
    """A chart plots what its formulas' cells hold, not what its cache recorded."""

    def book(
        self,
        cells: dict[str, object],
        series_list: str,
        *,
        styles: dict[str, int] | None = None,
        extra_parts: dict[str, str] | None = None,
        chart_title: str = "",
    ) -> OpenXmlPackage:
        return self.workbook(
            {"数据": chart_space(plots=plot(series_list=series_list), title=chart_title)},
            sheet_bodies={"数据": sheet_data(cells, styles=styles)},
            extra_parts=extra_parts,
        )

    def stale_series(self) -> str:
        """A series whose cache still holds the cells' earlier contents."""
        return (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("tx", "数据!$B$1", ["旧名称"])
            + reference("cat", "数据!$A$2:$A$3", ["Week 1", "Week 2"])
            + reference("val", "数据!$B$2:$B$3", ["10", "16"], numeric=True)
            + "</c:ser>"
        )

    def test_the_cells_decide_and_a_stale_cache_does_not(self) -> None:
        doc = self.book(
            {"A2": "Mon", "A3": "Tue", "B1": "新名称", "B2": 12, "B3": 18},
            self.stale_series(),
        )
        cases = (
            ("excel_chart_series_values", {"expected_values": [12, 18]}, True),
            ("excel_chart_series_values", {"expected_values": [10, 16]}, False),
            ("excel_chart_series_name", {"expected_texts": ["新名称"], "relation": "equals"}, True),
            ("excel_chart_series_name", {"expected_texts": ["旧名称"], "relation": "equals"}, False),
            ("excel_chart_series_names", {"expected_names": ["新名称"]}, True),
            ("excel_chart_series_categories", {"expected_categories": ["Mon", "Tue"]}, True),
            ("excel_chart_series_categories", {"expected_categories": ["Week 1", "Week 2"]}, False),
            ("excel_chart_text", {"expected_texts": ["Week 1"]}, False),
            ("excel_chart_text", {"expected_texts": ["Tue", "18"]}, True),
        )
        for name, params, expected in cases:
            with self.subTest(rule=name, params=params):
                self.assertEqual(
                    self.check(doc, name, sheet="数据", series_index=1, **params)
                    if name != "excel_chart_text"
                    else self.check(doc, name, sheet="数据", **params),
                    expected,
                )

    def test_a_series_reading_a_defined_name_plots_the_cells_it_stands_for(self) -> None:
        named = self.stale_series().replace("数据!$B$2:$B$3", "[0]!Sales")
        doc = self.workbook(
            {"数据": chart_space(plots=plot(series_list=named))},
            sheet_bodies={"数据": sheet_data({"A2": "Mon", "A3": "Tue", "B2": 12, "B3": 18})},
            defined_names='<definedName name="Sales">数据!$B$2:$B$3</definedName>',
        )
        for values, expected in (([12, 18], True), ([10, 16], False)):
            with self.subTest(values=values):
                self.assertEqual(
                    self.check(
                        doc, "excel_chart_series_values", sheet="数据", series_index=1,
                        expected_values=values,
                    ),
                    expected,
                )

    def test_a_series_a_library_wrote_without_a_cache_is_read_from_its_cells(self) -> None:
        """openpyxl writes a formula and no cache; Excel plots the cells."""
        bare = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            "<c:tx><c:strRef><c:f>'数据'!$B$1</c:f></c:strRef></c:tx>"
            "<c:val><c:numRef><c:f>'数据'!$B$2:$B$3</c:f></c:numRef></c:val>"
            "</c:ser>"
        )
        doc = self.book({"B1": "访问量", "B2": 3, "B3": 5}, bare)
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_values", sheet="数据", series_name="访问量",
                expected_values=[3, 5],
            )
        )

    def test_a_scatter_series_plots_its_y_values(self) -> None:
        scatter = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("xVal", "数据!$A$2:$A$3", ["1", "2"], numeric=True)
            + reference("yVal", "数据!$B$2:$B$3", ["0", "0"], numeric=True)
            + "</c:ser>"
        )
        doc = self.workbook(
            {"数据": chart_space(plots=plot("scatterChart", series_list=scatter))},
            sheet_bodies={"数据": sheet_data({"A2": 1, "A3": 2, "B2": 7, "B3": 9})},
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_values", sheet="数据", series_index=1,
                expected_values=[7, 9],
            )
        )

    def test_the_cache_answers_for_a_formula_naming_no_cell_of_this_workbook(self) -> None:
        external = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("val", "[1]其他!$B$2:$B$3", ["4", "6"], numeric=True)
            + "</c:ser>"
        )
        doc = self.book({"B2": 1, "B3": 2}, external)
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_values", sheet="数据", series_index=1,
                expected_values=[4, 6],
            )
        )

    def test_a_formatted_number_label_is_read_as_the_cache_shows_it(self) -> None:
        """Only the cache records how a number cell's format writes it."""
        dated = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("cat", "数据!$A$2:$A$3", ["Jan-24", "Feb-24"])
            + reference("val", "数据!$B$2:$B$3", ["1", "2"], numeric=True)
            + "</c:ser>"
        )
        doc = self.book(
            {"A2": 45292, "A3": 45323, "B2": 1, "B3": 2},
            dated,
            styles={"A2": 1, "A3": 1},
            extra_parts={"xl/styles.xml": styles_part((0, 17))},
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_categories", sheet="数据", series_index=1,
                expected_categories=["Jan-24", "Feb-24"],
            )
        )

    def test_categories_are_the_labels_the_axis_shows(self) -> None:
        # openpyxl writes categories as a number reference with no cache, over text cells or
        # dates; xlsxwriter caches a date as its bare serial. The axis shows the text and the
        # date as the cell's format draws it.
        for cached in (None, ["45292", "45323"]):
            listed = (
                f"<c:cat><c:numRef><c:f>数据!$A$2:$A$3</c:f>{'' if cached is None else cache(cached, numeric=True)}"
                "</c:numRef></c:cat>"
            )
            text_categories = (
                '<c:ser><c:idx val="0"/><c:order val="0"/>'
                + listed.replace("$A$", "$C$")
                + reference("val", "数据!$B$2:$B$3", ["1", "2"], numeric=True)
                + "</c:ser>"
            )
            dated = text_categories.replace("$C$", "$A$")
            for series_list, cells, shown, hidden in (
                (text_categories, {"C2": "Jan", "C3": "Feb"}, ["Jan", "Feb"], "45292"),
                (dated, {"A2": 45292, "A3": 45323}, ["2024-01", "2024-02"], "45292"),
            ):
                with self.subTest(cached=cached, shown=shown):
                    doc = self.book(
                        {**cells, "B2": 1, "B3": 2},
                        series_list,
                        styles={"A2": 1, "A3": 1},
                        extra_parts={"xl/styles.xml": styles_part((0, 164), {164: "yyyy-mm"})},
                    )
                    self.assertTrue(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=shown))
                    self.assertFalse(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=[hidden]))
                    self.assertTrue(
                        self.check(
                            doc, "excel_chart_series_categories", sheet="数据", series_index=1,
                            expected_categories=shown,
                        )
                    )

    def test_chart_text_reads_the_cells_of_the_recalculated_copy(self) -> None:
        # openpyxl saves a formula with no result; the shapes over the chart stay in the submission.
        spec = next(spec for spec in chart.RULE_SPECS if spec.name == "excel_chart_text")
        computed = "<c:tx><c:strRef><c:f>数据!$B$1</c:f></c:strRef></c:tx>"
        series_list = (
            f'<c:ser><c:idx val="0"/><c:order val="0"/>{computed}'
            + reference("val", "数据!$B$2:$B$3", ["1", "2"], numeric=True)
            + "</c:ser>"
        )
        submitted = self.workbook(
            {"数据": chart_space(plots=plot(series_list=series_list))},
            sheet_bodies={"数据": '<sheetData><row r="1"><c r="B1" t="str"><f>"2024 "&amp;"Sales"</f></c></row></sheetData>'},
            user_shapes={"数据": "<a:sp><a:txBody><a:p><a:r><a:t>Note</a:t></a:r></a:p></a:txBody></a:sp>"},
        )
        recalculated = self.book({"B1": "2024 Sales", "B2": 1, "B3": 2}, series_list)
        for texts, values, expected in (
            (["2024 Sales"], None, False),
            (["2024 Sales", "Note"], recalculated, True),
        ):
            with self.subTest(values=values is not None):
                rule = RuleDefinition("excel_chart_text", {"sheet": "数据", "expected_texts": texts}, id="t", error_message="t")
                self.assertEqual(spec.evaluate(submitted, rule, None, values), expected)
        self.assertFalse(spec.recalculated)
        self.assertTrue(spec.reads_recalculated)

    def test_a_title_read_from_a_cell_shows_the_cells_text(self) -> None:
        doc = self.book(
            {"B1": "年度节省", "B2": 1},
            series(values=["1"], value_formula="数据!$B$2"),
            chart_title=title("旧标题", formula="数据!$B$1"),
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_title_text", sheet="数据",
                expected_texts=["年度节省"], relation="equals",
            )
        )
        # The formula naming the cell is not part of what the title shows.
        self.assertFalse(
            self.check(
                doc, "excel_chart_title_text", sheet="数据",
                expected_texts=["数据"], relation="contains_any",
            )
        )

    def test_a_linked_title_reads_its_cell_from_the_recalculated_copy(self) -> None:
        # LibreOffice's save replaces a title read from a cell with fixed text -- the cache beside
        # its formula, stale here, or a placeholder without one -- so the chart is read as
        # submitted and only the cell from the recalculated copy.
        spec = next(spec for spec in chart.RULE_SPECS if spec.name == "excel_chart_title_text")
        plotted = series(values=["1"], value_formula="数据!$B$2")
        submitted = self.workbook(
            {"数据": chart_space(plots=plot(series_list=plotted), title=title("旧标题", formula="数据!$D$1"))},
            sheet_bodies={
                "数据": '<sheetData><row r="1"><c r="D1" t="str"><f>"销售"&amp;"报告"</f></c></row>'
                '<row r="2"><c r="B2"><v>1</v></c></row></sheetData>'
            },
        )
        recalculated = self.book({"D1": "销售报告", "B2": 1}, plotted, chart_title=title("旧标题"))
        for texts, expected in ((["销售报告"], True), (["旧标题"], False)):
            with self.subTest(texts=texts):
                rule = RuleDefinition(
                    "excel_chart_title_text", {"sheet": "数据", "expected_texts": texts, "relation": "equals"},
                    id="t", error_message="t",
                )
                self.assertIs(spec.evaluate(submitted, rule, None, recalculated), expected)
        self.assertFalse(spec.recalculated)
        self.assertTrue(spec.reads_recalculated)

    def test_a_reformatted_date_category_is_drawn_from_its_cell_not_the_cache(self) -> None:
        # A library reformatting the dates keeps the cache the last application drew them in.
        stale = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("cat", "数据!$A$2:$A$3", ["2023-03-15", "2023-03-16"])
            + reference("val", "数据!$B$2:$B$3", ["1", "2"], numeric=True)
            + "</c:ser>"
        )
        doc = self.book(
            {"A2": 45000, "A3": 45001, "B2": 1, "B3": 2},
            stale,
            styles={"A2": 1, "A3": 1},
            extra_parts={"xl/styles.xml": styles_part((0, 164), {164: "yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"})},
        )
        shown = ["2023年3月15日", "2023年3月16日"]
        self.assertTrue(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=shown, relation="contains_all"))
        self.assertTrue(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=["2023-03-15"], relation="absent"))
        self.assertTrue(
            self.check(doc, "excel_chart_series_categories", sheet="数据", series_index=1, expected_categories=shown)
        )

    def test_another_formatted_category_is_read_as_libreoffice_drew_it_in_the_recalculated_copy(self) -> None:
        # No date renders a percentage. The recalculated copy's own cache is what LibreOffice drew
        # from its cells, leaving out the hidden row's; the submission's cache is stale.
        spec = next(spec for spec in chart.RULE_SPECS if spec.name == "excel_chart_text")

        def space(cached: list[str]) -> str:
            listed = (
                '<c:ser><c:idx val="0"/><c:order val="0"/>'
                + reference("cat", "数据!$A$2:$A$4", cached)
                + reference("val", "数据!$B$2:$B$4", ["1", "2", "3"], numeric=True)
                + "</c:ser>"
            )
            return chart_space(plots=plot(series_list=listed))

        cells = (
            '<sheetData><row r="2"><c r="A2" s="1"><v>0.25</v></c><c r="B2"><v>1</v></c></row>'
            '<row r="3" hidden="1"><c r="A3" s="1"><v>0.4</v></c><c r="B3"><v>2</v></c></row>'
            '<row r="4"><c r="A4" s="1"><v>0.5</v></c><c r="B4"><v>3</v></c></row></sheetData>'
        )
        styles = {"xl/styles.xml": styles_part((0, 164), {164: "0%"})}
        submitted = self.workbook(
            {"数据": space(["25.0%", "40.0%", "50.0%"])}, sheet_bodies={"数据": cells}, extra_parts=styles
        )
        recalculated = self.workbook({"数据": space(["25%", "50%"])}, sheet_bodies={"数据": cells}, extra_parts=styles)
        for texts, relation, expected in (
            (["25%", "50%"], "contains_all", True),
            (["25.0%"], "absent", True),
            (["40%"], "absent", True),
        ):
            with self.subTest(texts=texts, relation=relation):
                rule = RuleDefinition(
                    "excel_chart_text", {"sheet": "数据", "expected_texts": texts, "relation": relation},
                    id="t", error_message="t",
                )
                self.assertIs(spec.evaluate(submitted, rule, None, recalculated), expected)

    def test_multi_level_categories_name_each_point_by_its_levels(self) -> None:
        # Categories read from two columns are multi-level: Excel and LibreOffice state them as a
        # c:multiLvlStrRef, openpyxl as a number reference over the block. A point is named by its
        # levels, outermost first, a blank outer cell continuing the group above it.
        cells = {
            "A2": "2023", "B2": "Q1", "B3": "Q2", "A4": "2024", "B4": "Q1", "B5": "Q2",
            "C2": 10, "C3": 12, "C4": 15, "C5": 9,
        }
        levels = (
            '<c:multiLvlStrCache><c:ptCount val="4"/>'
            '<c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt>'
            '<c:pt idx="2"><c:v>Q1</c:v></c:pt><c:pt idx="3"><c:v>Q2</c:v></c:pt></c:lvl>'
            '<c:lvl><c:pt idx="0"><c:v>2023</c:v></c:pt><c:pt idx="2"><c:v>2024</c:v></c:pt></c:lvl>'
            "</c:multiLvlStrCache>"
        )

        def series_list(listed: str) -> str:
            return (
                '<c:ser><c:idx val="0"/><c:order val="0"/>'
                + listed
                + reference("val", "数据!$C$2:$C$5", ["10", "12", "15", "9"], numeric=True)
                + "</c:ser>"
            )

        shown = ["2023 Q1", "2023 Q2", "2024 Q1", "2024 Q2"]
        for form, listed in (
            ("multi-level", f"<c:cat><c:multiLvlStrRef><c:f>数据!$A$2:$B$5</c:f>{levels}</c:multiLvlStrRef></c:cat>"),
            ("openpyxl", "<c:cat><c:numRef><c:f>'数据'!$A$2:$B$5</c:f></c:numRef></c:cat>"),
        ):
            doc = self.book(cells, series_list(listed))
            with self.subTest(form=form):
                self.assertTrue(
                    self.check(doc, "excel_chart_series_categories", sheet="数据", series_index=1, expected_categories=shown)
                )
                self.assertTrue(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=["2024", "Q2"]))
                self.assertFalse(self.check(doc, "excel_chart_text", sheet="数据", expected_texts=["Q2"], relation="absent"))
                self.assertTrue(
                    self.check(
                        doc, "excel_chart_series_reference", sheet="数据", series_index=1,
                        reference_kind="categories", expected_references=["数据!$A$2:$B$5"],
                    )
                )
        # A block of another workbook is read from the levels its cache records.
        external = self.book(
            {"C2": 10}, series_list(f"<c:cat><c:multiLvlStrRef><c:f>[1]其他!$A$2:$B$5</c:f>{levels}</c:multiLvlStrRef></c:cat>")
        )
        self.assertTrue(
            self.check(external, "excel_chart_series_categories", sheet="数据", series_index=1, expected_categories=shown)
        )

    def test_no_chart_rule_reads_libreoffices_copy_of_a_chart(self) -> None:
        """The rules reading plotted data read only cells from the recalculated copy: a LibreOffice
        save drops the shapes over a chart, replaces a cell-linked title, drops a series holding
        literal data and renumbers c:order."""
        self.assertEqual({spec.name for spec in chart.RULE_SPECS if spec.recalculated}, set())
        for name in (
            "excel_chart_series_name",
            "excel_chart_series_names",
            "excel_chart_series_values",
            "excel_chart_series_categories",
        ):
            with self.subTest(name=name):
                spec = next(spec for spec in chart.RULE_SPECS if spec.name == name)
                self.assertTrue(spec.reads_recalculated)

    def test_the_series_rules_read_the_submitted_chart_and_the_recalculated_cells(self) -> None:
        computed = (
            '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>数据!$B$1</c:f></c:strRef></c:tx>'
            + reference("val", "数据!$B$2:$B$3", ["1", "2"], numeric=True)
            + "</c:ser>"
        )
        literal = (
            '<c:ser><c:idx val="1"/><c:order val="1"/>'
            + reference("tx", '"Cost"', ["Cost"])
            + '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>7</c:v></c:pt>'
            '<c:pt idx="1"><c:v>8</c:v></c:pt></c:numLit></c:val></c:ser>'
        )
        cells = '<row r="1"><c r="B1" t="str"><f>"Sa"&amp;"les"</f></c></row><row r="2"><c r="B2"><v>1</v></c></row>'
        submitted = self.workbook(
            {"数据": chart_space(plots=plot(series_list=computed + literal))},
            sheet_bodies={"数据": f"<sheetData>{cells}</sheetData>"},
        )
        # LibreOffice's save computes the name and drops the series it cannot plot.
        recalculated = self.book({"B1": "Sales", "B2": 1, "B3": 2}, computed)

        def evaluate(doc: OpenXmlPackage, name: str, **params: object) -> bool:
            rule = RuleDefinition(name, params, id="t", error_message="t")
            return evaluate_rule("Excel", doc, rule, ScoreContext("/tmp", {}), recalculated).passed

        self.assertFalse(evaluate(submitted, "excel_chart_series_name", sheet="数据", expected_texts=["Cost"], relation="absent"))
        self.assertFalse(evaluate(submitted, "excel_chart_series_names", sheet="数据", expected_names=["Sales"]))
        self.assertFalse(evaluate(submitted, "excel_chart_series_values", sheet="数据", series_index=1, expected_values=[1, 2]))
        plain = self.workbook(
            {"数据": chart_space(plots=plot(series_list=computed))},
            sheet_bodies={"数据": f"<sheetData>{cells}</sheetData>"},
        )
        self.assertTrue(evaluate(plain, "excel_chart_series_name", sheet="数据", expected_texts=["Sales"], relation="equals"))
        self.assertTrue(evaluate(plain, "excel_chart_series_names", sheet="数据", expected_names=["Sales"]))
        self.assertTrue(evaluate(plain, "excel_chart_series_values", sheet="数据", series_index=1, expected_values=[1, 2]))


    def test_a_series_name_is_not_absent_while_a_chart_in_scope_cannot_be_told(self) -> None:
        told = '<c:ser><c:idx val="0"/><c:order val="0"/>' + reference("tx", '"Sales"', ["Sales"]) + "</c:ser>"
        literal = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("tx", '"Cost"', ["Cost"])
            + '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numLit></c:val></c:ser>'
        )
        doc = self.workbook({"one": chart_space(plots=plot(series_list=told)), "two": chart_space(plots=plot(series_list=literal))})
        self.assertFalse(self.check(doc, "excel_chart_series_name", expected_texts=["Cost"], relation="absent"))
        self.assertTrue(self.check(doc, "excel_chart_series_name", sheet="one", expected_texts=["Cost"], relation="absent"))


class ChartAxisRoleTests(ExcelChartCase):
    """The plot using an axis decides its role, wherever the axis is drawn."""

    def test_a_horizontal_bar_charts_value_axis_is_at_the_bottom(self) -> None:
        axes = axis(position="l") + axis(
            "valAx", identifier="222", position="b", scaling='<c:max val="100"/>'
        )
        doc = self.workbook(
            {"one": chart_space(plots=plot(body='<c:barDir val="bar"/>'), axes=axes)}
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_axis_scale", sheet="one", axis="value",
                axis_property="maximum", expected_value=100,
            )
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_axis_scale", sheet="one", axis="category",
                axis_property="maximum", expected_value=100,
            )
        )

    def test_a_scatter_charts_first_listed_axis_carries_its_x_values(self) -> None:
        """openpyxl writes both scatter axes with axPos l, the X axis listed first."""
        axes = axis(
            "valAx", identifier="111", position="l",
            body=title("Hours") + "<c:majorGridlines/>",
        ) + axis("valAx", identifier="222", position="l", body=title("Score"))
        doc = self.workbook(
            {"one": chart_space(plots=plot("scatterChart"), axes=axes)}
        )
        for role, text, expected in (
            ("category", "Hours", True),
            ("value", "Hours", False),
            ("value", "Score", True),
        ):
            with self.subTest(role=role, text=text):
                self.assertEqual(
                    self.check(
                        doc, "excel_chart_axis_title", sheet="one", axis=role,
                        expected_texts=[text], relation="equals",
                    ),
                    expected,
                )
        self.assertFalse(
            self.check(
                doc, "excel_chart_gridlines", sheet="one", axis="value",
                gridline_kind="major", expected_shown=True,
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_gridlines", sheet="one", axis="value",
                gridline_kind="major", expected_shown=False,
            )
        )

    def test_gridlines_formatted_with_no_line_are_not_drawn(self) -> None:
        hidden = '<c:majorGridlines><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:majorGridlines>'
        axes = axis() + axis("valAx", identifier="222", position="l", body=hidden)
        doc = self.workbook({"one": chart_space(axes=axes)})
        self.assertFalse(
            self.check(
                doc, "excel_chart_gridlines", sheet="one", axis="value",
                gridline_kind="major", expected_shown=True,
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_gridlines", sheet="one", axis="value",
                gridline_kind="major", expected_shown=False,
            )
        )

    def test_a_deleted_axis_keeps_its_gridlines_and_draws_no_line(self) -> None:
        """Deleting the value axis removes its line and labels; Excel and LibreOffice still draw its gridlines."""
        deleted = axis("valAx", identifier="222", position="l", body="<c:majorGridlines/>").replace(
            '<c:delete val="0"/>', '<c:delete val="1"/>'
        )
        doc = self.workbook({"one": chart_space(axes=axis() + deleted)})
        gridlines = dict(sheet="one", axis="value", gridline_kind="major")
        self.assertTrue(self.check(doc, "excel_chart_gridlines", expected_shown=True, **gridlines))
        self.assertFalse(self.check(doc, "excel_chart_gridlines", expected_shown=False, **gridlines))
        line = dict(sheet="one", axis="value")
        self.assertTrue(self.check(doc, "excel_chart_axis_line_visible", expected_visible=False, **line))
        self.assertFalse(self.check(doc, "excel_chart_axis_line_visible", expected_visible=True, **line))

    def test_hiding_an_axis_line_is_asked_of_every_axis_of_the_role(self) -> None:
        """A combo chart's secondary value axis drawing no line does not answer for the primary one."""
        bars = plot(series_list=series(name="Revenue"))
        line = plot("lineChart", series_list=series(name="Margin"), axis_ids=("333", "444"))
        secondaries = {
            "deleted": axis("valAx", identifier="444", position="r").replace(
                '<c:delete val="0"/>', '<c:delete val="1"/>'
            ),
            "no line": axis(
                "valAx", identifier="444", position="r", body="<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>"
            ),
        }
        hidden_category = axis(identifier="333").replace('<c:delete val="0"/>', '<c:delete val="1"/>')
        for case, secondary in secondaries.items():
            with self.subTest(case=case):
                axes = DEFAULT_AXES + hidden_category + secondary
                doc = self.workbook({"one": chart_space(plots=bars + line, axes=axes)})
                params = dict(sheet="one", axis="value")
                self.assertFalse(self.check(doc, "excel_chart_axis_line_visible", expected_visible=False, **params))
                self.assertTrue(self.check(doc, "excel_chart_axis_line_visible", expected_visible=True, **params))

    def test_an_axis_number_format_is_the_whole_code(self) -> None:
        def formatted(code: str) -> OpenXmlPackage:
            numbers = f'<c:numFmt formatCode="{code}" sourceLinked="0"/>'
            axes = axis() + axis("valAx", identifier="222", position="l", body=numbers)
            return self.workbook({"one": chart_space(axes=axes)})

        for code, wanted, expected in (
            ("0.00%", "0%", False),
            ("0.0%", "0.0", False),
            ("0.0%", "0.0%", True),
        ):
            with self.subTest(code=code, wanted=wanted):
                self.assertEqual(
                    self.check(
                        formatted(code), "excel_chart_axis_number_format", sheet="one",
                        axis="value", expected_formats=[wanted], relation="contains_any",
                    ),
                    expected,
                )

    def test_an_axis_linked_to_its_source_shows_the_source_format_where_both_applications_agree(self) -> None:
        # The values are formatted 0.0%. An axis stating no numFmt shows that in Excel and
        # LibreOffice; one linked to its source shows it in Excel and its own code in LibreOffice.
        def book(numbers: str) -> OpenXmlPackage:
            axes = axis() + axis("valAx", identifier="222", position="l", body=numbers)
            return self.workbook(
                {"Sheet1": chart_space(plots=plot(series_list=series(values=["0.1", "0.2", "0.3"])), axes=axes)},
                sheet_bodies={"Sheet1": sheet_data({"B2": 0.1, "B3": 0.2, "B4": 0.3}, styles={"B2": 1, "B3": 1, "B4": 1})},
                extra_parts={"xl/styles.xml": styles_part((0, 164), {164: "0.0%"})},
            )

        for numbers, shown in (
            ("", ["0.0%"]),
            ('<c:numFmt formatCode="0.0%" sourceLinked="1"/>', ["0.0%"]),
            ('<c:numFmt formatCode="General" sourceLinked="1"/>', []),
            ('<c:numFmt formatCode="0.00" sourceLinked="0"/>', ["0.00"]),
            ('<c:numFmt formatCode="0.00"/>', ["0.00"]),
        ):
            doc = book(numbers)
            for code in ("0.0%", "General", "0.00"):
                with self.subTest(numbers=numbers, code=code):
                    params = dict(sheet="Sheet1", axis="value", expected_formats=[code])
                    self.assertEqual(self.check(doc, "excel_chart_axis_number_format", **params), code in shown)
                    self.assertEqual(
                        self.check(doc, "excel_chart_axis_number_format", relation="absent", **params),
                        bool(shown) and code not in shown,
                    )


class ChartDataLabelScopeTests(ExcelChartCase):
    """Each series shows its own label settings, or its plot's when it states none."""

    def test_plot_wide_labels_label_a_named_series(self) -> None:
        """openpyxl's chart.dataLabels writes the labels once, on the plot."""
        named = series(name="飞行次数", values=["4", "7"])
        doc = self.workbook(
            {
                "one": chart_space(
                    plots=plot(
                        series_list=named, body=data_labels(shown=("showVal",))
                    )
                )
            }
        )
        params = dict(sheet="one", series_name="飞行次数")
        self.assertTrue(self.check(doc, "excel_chart_data_labels", expected_shown=True, **params))
        self.assertFalse(self.check(doc, "excel_chart_data_labels", expected_shown=False, **params))
        self.assertTrue(
            self.check(
                doc, "excel_chart_data_label_content", content="value",
                expected_shown=True, **params,
            )
        )

    def test_a_series_override_under_a_plot_block_that_shows_nothing(self) -> None:
        own = series(values=["4"], labels=data_labels(shown=("showVal",)))
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=own, body=data_labels()))}
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_data_label_content", sheet="one", content="value",
                expected_shown=False,
            )
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_data_label_content", sheet="one", content="value",
                expected_shown=True,
            )
        )

    def test_a_point_label_with_every_field_off_is_no_label(self) -> None:
        """LibreOffice writes such a c:dLbl for every point of a chart it saves."""
        off = '<c:dLbl><c:idx val="2"/><c:dLblPos val="outEnd"/>' + "".join(
            f'<c:{name} val="0"/>'
            for name in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent")
        ) + "</c:dLbl>"
        on = '<c:dLbl><c:idx val="2"/><c:showVal val="1"/></c:dLbl>'
        # A point's label stating no field does not take its group's fields: they
        # are off in a workbook claiming Excel 2007 and cannot be told elsewhere.
        unstated = '<c:dLbl><c:idx val="2"/><c:dLblPos val="outEnd"/></c:dLbl>'
        for body, group, options, expected in (
            (off, (), {}, False),
            (off, ("showVal",), {}, False),
            (on, (), {}, True),
            (unstated, (), {}, False),
            (unstated, ("showVal",), {}, False),
            (unstated, ("showVal",), {"extra_parts": EXCEL_2007_APP}, False),
        ):
            with self.subTest(body=body, group=group, options=options):
                labels = data_labels(shown=group, body=body)
                doc = self.workbook(
                    {"one": chart_space(plots=plot(series_list=series(labels=labels)))}, **options
                )
                self.assertEqual(
                    self.check(
                        doc, "excel_chart_point_data_label", sheet="one",
                        series_index=1, point_index=3,
                    ),
                    expected,
                )

    def test_a_point_label_alone_labels_its_series(self) -> None:
        """Excel's "label one point": the group shows no field and one point's c:dLbl shows the value."""
        switches = "".join(
            f'<c:{name} val="{"1" if name == "showVal" else "0"}"/>'
            for name in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent")
        )
        point = f'<c:dLbl><c:idx val="1"/>{switches}</c:dLbl>'
        groups = {
            "fields off": data_labels(body=point),
            "group deleted": f'<c:dLbls>{point}<c:delete val="1"/></c:dLbls>',
        }
        for case, labels in groups.items():
            with self.subTest(case=case):
                doc = self.workbook(
                    {"one": chart_space(plots=plot(series_list=series(values=["1", "2"], labels=labels)))}
                )
                params = dict(sheet="one")
                self.assertTrue(self.check(doc, "excel_chart_data_labels", expected_shown=True, **params))
                self.assertFalse(self.check(doc, "excel_chart_data_labels", expected_shown=False, **params))
                self.assertTrue(
                    self.check(doc, "excel_chart_data_label_content", content="value", expected_shown=True, **params)
                )
                self.assertFalse(
                    self.check(doc, "excel_chart_data_label_content", content="value", expected_shown=False, **params)
                )
                self.assertTrue(
                    self.check(
                        doc, "excel_chart_data_label_content", content="category_name", expected_shown=False, **params
                    )
                )
        deleted_point = point.replace(switches, '<c:delete val="1"/>')
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(values=["1", "2"], labels=data_labels(body=deleted_point))))}
        )
        self.assertTrue(self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=False))

    def test_a_group_every_point_overrides_shows_nothing(self) -> None:
        """Deleting each label in turn leaves the group on but a c:dLbl of its own on every point."""
        deleted = '<c:dLbl><c:idx val="{}"/><c:delete val="1"/></c:dLbl>'
        # LibreOffice saves a hidden point label as one with every field off.
        blank = '<c:dLbl><c:idx val="{}"/>' + "".join(
            f'<c:{name} val="0"/>' for name in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent")
        ) + "</c:dLbl>"
        group_format = (
            '<c:numFmt formatCode="0.0%" sourceLinked="0"/>'
            '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr b="0"/></a:pPr></a:p></c:txPr>'
        )
        for point, points, shown in ((deleted, 3, False), (blank, 3, False), (deleted, 2, True)):
            body = "".join(point.format(index) for index in range(points)) + group_format
            labels = data_labels(shown=("showVal",), body=body)
            doc = self.workbook(
                {"one": chart_space(plots=plot(series_list=series(values=["1", "2", "3"], labels=labels)))}
            )
            with self.subTest(point=point, points=points):
                self.assertIs(self.check(doc, "excel_chart_data_labels", sheet="one"), shown)
                self.assertIs(self.check(doc, "excel_chart_data_labels", sheet="one", expected_shown=False), not shown)
                self.assertIs(self.check(doc, "excel_chart_data_label_content", sheet="one", content="value"), shown)
                self.assertIs(
                    self.check(
                        doc, "excel_chart_data_label_content", sheet="one", content="value", expected_shown=False
                    ),
                    not shown,
                )
                self.assertIs(
                    self.check(doc, "excel_chart_data_label_number_format", sheet="one", expected_formats=["0.0%"]),
                    shown,
                )
                self.assertIs(
                    self.check(doc, "excel_chart_text_format", sheet="one", element="data_labels", expected_bold=False),
                    shown,
                )

    def test_hidden_labels_show_no_number_format(self) -> None:
        labels = data_labels(body='<c:numFmt formatCode="0.0%" sourceLinked="0"/>')
        doc = self.workbook(
            {"one": chart_space(plots=plot(series_list=series(labels=labels)))}
        )
        self.assertFalse(
            self.check(
                doc, "excel_chart_data_label_number_format", sheet="one",
                expected_formats=["0.0%"],
            )
        )


class ChartDrawnFormattingTests(ExcelChartCase):
    """Formatting is judged by what the chart draws."""

    def test_point_fills_override_the_series_fill(self) -> None:
        def pie(points: str) -> OpenXmlPackage:
            body = (
                f'<c:spPr>{solid_fill("2F75B5")}</c:spPr>{points}'
            )
            return self.workbook(
                {
                    "one": chart_space(
                        plots=plot(
                            "pieChart",
                            series_list=series(values=["1", "2"], body=body),
                            axis_ids=(),
                        ),
                        axes="",
                    )
                }
            )

        def point(index: int, fill: str) -> str:
            return (
                f'<c:dPt><c:idx val="{index}"/><c:spPr>{solid_fill(fill)}</c:spPr></c:dPt>'
            )

        params = dict(sheet="one", series_index=1, expected_color="2F75B5")
        overridden = pie(point(0, "70AD47") + point(1, "ED7D31"))
        self.assertFalse(self.check(overridden, "excel_chart_series_fill_color", **params))
        self.assertFalse(
            self.check(pie(point(1, "ED7D31")), "excel_chart_series_fill_color", **params)
        )
        self.assertTrue(self.check(pie(""), "excel_chart_series_fill_color", **params))
        self.assertTrue(
            self.check(pie(point(1, "2F75B5")), "excel_chart_series_fill_color", **params)
        )

    def test_a_point_stating_shape_properties_is_painted_by_them_alone(self) -> None:
        # LibreOffice paints a point with its c:dPt's shape properties in place of the series',
        # whole: a fill or outline they leave out is the automatic one, not the series'.
        painted = f'<c:spPr>{solid_fill("FFFF00")}<a:ln w="38100">{solid_fill("0000FF")}</a:ln></c:spPr>'

        def bars(point: str) -> OpenXmlPackage:
            plotted = series(values=["10", "20", "15"], properties=painted, body=point)
            return self.workbook({"one": chart_space(plots=plot(series_list=plotted))})

        for point, filled, outlined in (
            (data_point(1, f'<c:spPr><a:ln w="38100">{solid_fill("FF0000")}</a:ln></c:spPr>'), False, False),
            (data_point(1, f"<c:spPr>{solid_fill('FFFF00')}</c:spPr>"), True, False),
            (data_point(1, '<c:invertIfNegative val="0"/>'), True, True),
        ):
            doc = bars(point)
            with self.subTest(point=point):
                self.assertIs(
                    self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="FFFF00"),
                    filled,
                )
                self.assertIs(
                    self.check(doc, "excel_chart_series_line_color", sheet="one", series_index=1, expected_color="0000FF"),
                    outlined,
                )


ACCENT_THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    "</a:clrScheme></a:themeElements></a:theme>"
)


def data_point(index: int, properties: str = "", marker: str = "") -> str:
    """One c:dPt formatting a single point of a series apart from the rest."""
    return f'<c:dPt><c:idx val="{index}"/>{marker}{properties}</c:dPt>'


class ExcelChartRuleCase(ExcelChartCase):
    def themed(self, space: str) -> OpenXmlPackage:
        return self.workbook(
            {"图表": space},
            workbook_relationships=relationship("rIdTheme", f"{R}/theme", "theme/theme1.xml"),
            extra_parts={"xl/theme/theme1.xml": ACCENT_THEME},
        )

    def target(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        spec = next(spec for spec in chart.RULE_SPECS if spec.name == name)
        rule = RuleDefinition(name, {"sheet": "图表", **params}, id="t", error_message="t")
        return spec.target(doc, rule)


class ChartPointColorTests(ExcelChartRuleCase):
    def book(self, points: str, kind: str = "barChart") -> OpenXmlPackage:
        plotted = series(name="Sales", values=["3", "5", "4"], body=points)
        return self.themed(chart_space(plots=plot(kind, series_list=plotted)))

    def color(self, doc: OpenXmlPackage, point: int, expected: str, **params: object) -> bool:
        return self.check(
            doc, "excel_chart_point_color", sheet="图表", point_index=point, expected_color=expected, **params
        )

    def test_the_point_is_painted_apart_from_the_series(self) -> None:
        doc = self.book(data_point(1, f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"))
        self.assertTrue(self.color(doc, 2, "FF0000"))
        self.assertTrue(self.color(doc, 2, "red", series_name="Sales"))
        self.assertFalse(self.color(doc, 1, "FF0000"))
        self.assertFalse(self.color(doc, 2, "00FF00"))
        self.assertFalse(self.color(doc, 2, "FF0000", series_name="Costs"))

    def test_a_theme_colour_is_the_hex_it_paints(self) -> None:
        doc = self.book(data_point(0, f"<c:spPr>{solid_fill('accent2', scheme=True)}</c:spPr>"))
        self.assertTrue(self.color(doc, 1, "ED7D31"))
        self.assertTrue(self.color(doc, 1, "accent2"))

    def test_a_point_past_the_last_one_shows_nothing(self) -> None:
        doc = self.book(data_point(5, f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"))
        self.assertFalse(self.color(doc, 6, "FF0000"))
        self.assertFalse(self.target(doc, "excel_chart_point_color", point_index=6))
        self.assertTrue(self.target(doc, "excel_chart_point_color", point_index=3))

    def test_a_line_point_is_painted_by_its_marker_or_its_segment(self) -> None:
        marker = f'<c:marker><c:symbol val="circle"/><c:spPr>{solid_fill("FF0000")}</c:spPr></c:marker>'
        doc = self.book(data_point(1, marker=marker), kind="lineChart")
        self.assertTrue(self.color(doc, 2, "FF0000"))
        segment = data_point(1, f"<c:spPr><a:ln>{solid_fill('00B050')}</a:ln></c:spPr>")
        self.assertTrue(self.color(self.book(segment, kind="lineChart"), 2, "00B050"))
        self.assertFalse(self.color(self.book(segment), 2, "00B050"))

    def test_a_marker_fill_paints_only_a_point_drawing_a_marker(self) -> None:
        fill = f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"
        no_markers = series(name="Sales", values=["3", "5", "4"], marker='<c:marker><c:symbol val="none"/></c:marker>', body=data_point(1, marker=f"<c:marker>{fill}</c:marker>"))
        doc = self.themed(chart_space(plots=plot("lineChart", series_list=no_markers)))
        self.assertFalse(self.color(doc, 2, "FF0000"))
        # The point's own symbol draws its marker whatever the series says.
        shown = no_markers.replace(f"<c:marker>{fill}</c:marker>", f'<c:marker><c:symbol val="square"/>{fill}</c:marker>')
        self.assertTrue(self.color(self.themed(chart_space(plots=plot("lineChart", series_list=shown))), 2, "FF0000"))
        # A series stating no symbol draws the automatic marker, even with its line plot's marker
        # switch off: LibreOffice draws it so.
        plain = series(name="Sales", values=["3", "5", "4"], body=data_point(1, marker=f"<c:marker>{fill}</c:marker>"))
        off = plot("lineChart", series_list=plain, body='<c:grouping val="standard"/>').replace("<c:axId", '<c:marker val="0"/><c:axId', 1)
        self.assertTrue(self.color(self.themed(chart_space(plots=off)), 2, "FF0000"))
        on = off.replace('<c:marker val="0"/>', '<c:marker val="1"/>')
        self.assertTrue(self.color(self.themed(chart_space(plots=on)), 2, "FF0000"))

    def test_no_segment_leads_to_the_first_point(self) -> None:
        segment = data_point(0, f"<c:spPr><a:ln>{solid_fill('00B050')}</a:ln></c:spPr>")
        self.assertFalse(self.color(self.book(segment, kind="lineChart"), 1, "00B050"))
        second = data_point(1, f"<c:spPr><a:ln>{solid_fill('00B050')}</a:ln></c:spPr>")
        self.assertTrue(self.color(self.book(second, kind="lineChart"), 2, "00B050"))

    def test_a_point_whose_value_is_blank_draws_nothing(self) -> None:
        painted = data_point(1, f"<c:spPr>{solid_fill('FF0000')}</c:spPr>")
        gap = series(name="Sales", values=["3", "", "4"], body=painted).replace('<c:pt idx="1"><c:v></c:v></c:pt>', "")
        doc = self.themed(chart_space(plots=plot(series_list=gap)))
        self.assertFalse(self.color(doc, 2, "FF0000"))
        self.assertFalse(self.target(doc, "excel_chart_point_color", point_index=2))
        self.assertTrue(self.target(doc, "excel_chart_point_color", point_index=3))
        # Read from the cells, a blank cell is a blank point and a filled one is plotted.
        cells = sheet_data({"B2": 3, "B4": 4})
        linked = series(name="Sales", values=["3", "5", "4"], value_formula="图表!$B$2:$B$4", body=painted)
        book = self.workbook(
            {"图表": chart_space(plots=plot(series_list=linked))}, sheet_bodies={"图表": cells}
        )
        self.assertFalse(self.color(book, 2, "FF0000"))
        filled = self.workbook(
            {"图表": chart_space(plots=plot(series_list=linked))}, sheet_bodies={"图表": sheet_data({"B2": 3, "B3": 5, "B4": 4})}
        )
        self.assertTrue(self.color(filled, 2, "FF0000"))


class ChartSeriesLineStyleTests(ExcelChartRuleCase):
    def book(self, line: str, kind: str = "lineChart") -> OpenXmlPackage:
        properties = f"<c:spPr>{line}</c:spPr>" if line else ""
        return self.themed(chart_space(plots=plot(kind, series_list=series(name="Trend", properties=properties))))

    def style(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "excel_chart_series_line_style", sheet="图表", **params)

    def test_width_and_dash(self) -> None:
        doc = self.book(f'<a:ln w="38100">{solid_fill("FF0000")}<a:prstDash val="dash"/></a:ln>')
        self.assertTrue(self.style(doc, expected_width_points=3))
        self.assertTrue(self.style(doc, expected_dash="dash", series_name="Trend"))
        self.assertTrue(self.style(doc, expected_width_points=3, expected_dash="dash"))
        self.assertFalse(self.style(doc, expected_width_points=2.25))
        self.assertFalse(self.style(doc, expected_dash="sysDot"))
        self.assertFalse(self.style(doc, expected_dash="wavy"))
        self.assertFalse(self.style(doc))

    def test_a_stated_line_without_a_dash_is_solid(self) -> None:
        self.assertTrue(self.style(self.book('<a:ln w="28575"/>'), expected_dash="solid"))

    def test_a_line_left_to_the_style_or_hidden_answers_nothing(self) -> None:
        self.assertFalse(self.style(self.book(""), expected_dash="solid"))
        self.assertFalse(self.style(self.book('<a:ln w="28575"><a:noFill/></a:ln>'), expected_width_points=2.25))
        self.assertTrue(self.target(self.book(""), "excel_chart_series_line_style", series_name="Trend"))
        self.assertFalse(self.target(self.book(""), "excel_chart_series_line_style", series_name="Other"))

    def test_a_filled_plot_draws_an_outline_only_with_its_fill_stated(self) -> None:
        bare = '<a:ln w="38100"><a:prstDash val="dash"/></a:ln>'
        for kind in ("barChart", "areaChart", "pieChart"):
            with self.subTest(kind=kind):
                self.assertFalse(self.style(self.book(bare, kind), expected_width_points=3, expected_dash="dash"))
                filled = f'<a:ln w="38100">{solid_fill("FF0000")}<a:prstDash val="dash"/></a:ln>'
                self.assertTrue(self.style(self.book(filled, kind), expected_width_points=3, expected_dash="dash"))
        for kind in ("lineChart", "scatterChart", "radarChart"):
            with self.subTest(kind=kind):
                self.assertTrue(self.style(self.book(bare, kind), expected_width_points=3, expected_dash="dash"))


class ChartAxisReversedTests(ExcelChartRuleCase):
    def book(self, orientation: str) -> OpenXmlPackage:
        category = axis().replace('val="minMax"', f'val="{orientation}"')
        axes = category + axis("valAx", identifier="222", position="l")
        return self.themed(chart_space(axes=axes))

    def test_categories_in_reverse_order(self) -> None:
        doc = self.book("maxMin")
        self.assertTrue(self.check(doc, "excel_chart_axis_reversed", sheet="图表", axis="category"))
        self.assertFalse(self.check(doc, "excel_chart_axis_reversed", sheet="图表", axis="value"))
        self.assertTrue(
            self.check(doc, "excel_chart_axis_reversed", sheet="图表", axis="value", expected_reversed=False)
        )

    def test_an_axis_stating_no_orientation_runs_forwards(self) -> None:
        doc = self.book("minMax")
        self.assertFalse(self.check(doc, "excel_chart_axis_reversed", sheet="图表", axis="category"))
        axes = axis().replace('<c:orientation val="minMax"/>', "") + axis("valAx", identifier="222", position="l")
        bare = self.themed(chart_space(axes=axes))
        self.assertTrue(
            self.check(bare, "excel_chart_axis_reversed", sheet="图表", axis="category", expected_reversed=False)
        )

    def test_a_chart_with_no_such_axis_answers_nothing(self) -> None:
        doc = self.themed(chart_space(plots=plot("pieChart", axis_ids=()), axes=""))
        self.assertFalse(self.target(doc, "excel_chart_axis_reversed", axis="category"))
        self.assertFalse(
            self.check(doc, "excel_chart_axis_reversed", sheet="图表", axis="category", expected_reversed=False)
        )

    def test_restoring_the_order_asks_it_of_every_chart(self) -> None:
        reversed_axes = axis().replace('val="minMax"', 'val="maxMin"') + axis("valAx", identifier="222", position="l")
        doc = self.workbook({"图表": chart_space(axes=reversed_axes), "图表2": chart_space()})
        self.assertFalse(self.check(doc, "excel_chart_axis_reversed", axis="category", expected_reversed=False))
        self.assertTrue(self.check(doc, "excel_chart_axis_reversed", axis="category"))
        fixed = self.workbook({"图表": chart_space(), "图表2": chart_space()})
        self.assertTrue(self.check(fixed, "excel_chart_axis_reversed", axis="category", expected_reversed=False))

    def test_a_hidden_secondary_axis_does_not_decide_a_chart(self) -> None:
        primary = axis().replace('val="minMax"', 'val="maxMin"') + axis("valAx", identifier="222", position="l")
        hidden = axis(identifier="333").replace('<c:delete val="0"/>', '<c:delete val="1"/>') + axis(
            "valAx", identifier="444", position="r"
        )
        plots = plot(series_list=series(name="Revenue")) + plot(
            "lineChart", series_list=series(name="Margin"), axis_ids=("333", "444")
        )
        doc = self.themed(chart_space(plots=plots, axes=primary + hidden))
        category = {"sheet": "图表", "axis": "category"}
        self.assertFalse(self.check(doc, "excel_chart_axis_reversed", expected_reversed=False, **category))
        self.assertTrue(self.check(doc, "excel_chart_axis_reversed", **category))
        # A chart drawing no axis of the role is judged on its hidden ones.
        only_hidden = primary.replace('<c:delete val="0"/><c:axPos val="b"/>', '<c:delete val="1"/><c:axPos val="b"/>')
        self.assertTrue(self.check(self.themed(chart_space(axes=only_hidden)), "excel_chart_axis_reversed", **category))


class ChartErrorBarsTests(ExcelChartRuleCase):
    def book(self, bars: str) -> OpenXmlPackage:
        return self.themed(chart_space(plots=plot(series_list=series(name="Yield", body=bars))))

    def error_bars(self, doc: OpenXmlPackage, **params: object) -> bool:
        return self.check(doc, "excel_chart_error_bars", sheet="图表", **params)

    PERCENT_PLUS = (
        '<c:errBars><c:errDir val="y"/><c:errBarType val="plus"/><c:errValType val="percentage"/>'
        '<c:noEndCap val="0"/><c:val val="5"/></c:errBars>'
    )

    def test_type_and_direction(self) -> None:
        doc = self.book(self.PERCENT_PLUS)
        self.assertTrue(self.error_bars(doc))
        self.assertTrue(self.error_bars(doc, expected_type="percentage", expected_direction="plus"))
        self.assertFalse(self.error_bars(doc, expected_type="standard_error"))
        self.assertFalse(self.error_bars(doc, expected_direction="both"))
        self.assertFalse(self.error_bars(doc, expected_type="sideways"))

    def test_defaults_are_fixed_values_both_ways(self) -> None:
        doc = self.book('<c:errBars><c:val val="1"/></c:errBars>')
        self.assertTrue(self.error_bars(doc, expected_type="fixed_value", expected_direction="both"))

    def test_bars_with_no_line_or_no_bars_are_not_drawn(self) -> None:
        hidden = self.PERCENT_PLUS.replace(
            "</c:errBars>", "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:errBars>"
        )
        self.assertFalse(self.error_bars(self.book(hidden)))
        self.assertFalse(self.error_bars(self.book("")))
        self.assertTrue(self.target(self.book(""), "excel_chart_error_bars", series_name="Yield"))

    def test_bars_of_no_length_without_end_caps_are_not_drawn(self) -> None:
        zero = '<c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="1"/><c:val val="0"/></c:errBars>'
        self.assertFalse(self.error_bars(self.book(zero)))
        self.assertFalse(self.error_bars(self.book(zero.replace("fixedVal", "percentage")), expected_type="percentage"))
        self.assertTrue(self.error_bars(self.book(zero.replace('<c:noEndCap val="1"/>', '<c:noEndCap val="0"/>'))))
        self.assertTrue(self.error_bars(self.book(zero.replace('<c:val val="0"/>', '<c:val val="2"/>'))))

    def test_custom_bars_draw_only_the_values_they_state(self) -> None:
        empty = '<c:errBars><c:errBarType val="both"/><c:errValType val="cust"/></c:errBars>'
        self.assertFalse(self.error_bars(self.book(empty), expected_type="custom"))
        plus = empty.replace("</c:errBars>", "<c:plus><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef></c:plus></c:errBars>")
        self.assertTrue(self.error_bars(self.book(plus), expected_type="custom"))
        literal = empty.replace(
            "</c:errBars>",
            '<c:minus><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:minus></c:errBars>',
        )
        self.assertTrue(self.error_bars(self.book(literal), expected_type="custom"))
        # Bars reaching only up draw nothing from values stated for the down side.
        self.assertFalse(self.error_bars(self.book(literal.replace('val="both"', 'val="plus"')), expected_type="custom"))


def run(text: str, properties: str = "") -> str:
    return f"<a:r>{properties}<a:t>{text}</a:t></a:r>"


def text_properties(defaults: str) -> str:
    return f"<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{defaults}</a:pPr><a:endParaRPr/></a:p></c:txPr>"


class ChartTextFormatTests(ExcelChartRuleCase):
    def formatted(self, doc: OpenXmlPackage, element: str, **params: object) -> bool:
        return self.check(doc, "excel_chart_text_format", sheet="图表", element=element, **params)

    def rich_title(self, *runs: str, defaults: str = "") -> str:
        paragraph_properties = f"<a:pPr>{defaults}</a:pPr>" if defaults else ""
        return (
            "<c:title><c:tx><c:rich><a:bodyPr/>"
            f"<a:p>{paragraph_properties}{''.join(runs)}</a:p></c:rich></c:tx></c:title>"
        )

    def test_a_typed_titles_runs_carry_their_own_format(self) -> None:
        red = solid_fill("FF0000")
        properties = f'<a:rPr sz="1800" b="1">{red}</a:rPr>'
        title_xml = self.rich_title(run("Annual ", properties), run("Sales", properties))
        doc = self.themed(chart_space(title=title_xml))
        self.assertTrue(
            self.formatted(doc, "title", expected_size_points=18, expected_bold=True, expected_color="FF0000")
        )
        self.assertFalse(self.formatted(doc, "title", expected_size_points=14))
        self.assertFalse(self.formatted(doc, "title", expected_bold=False))

    def test_every_run_has_to_be_formatted(self) -> None:
        half = self.rich_title(run("Annual ", '<a:rPr b="1"/>'), run("Sales", '<a:rPr b="0"/>'))
        self.assertFalse(self.formatted(self.themed(chart_space(title=half)), "title", expected_bold=True))

    def test_a_run_takes_what_it_does_not_state_from_its_paragraph_and_the_chart(self) -> None:
        title_xml = self.rich_title(run("Sales", '<a:rPr lang="en-US"/>'), defaults='<a:defRPr sz="1600"/>')
        whole = text_properties(f'<a:defRPr b="1">{solid_fill("accent1", scheme=True)}</a:defRPr>')
        doc = self.themed(chart_space(title=title_xml, space_body=whole))
        self.assertTrue(
            self.formatted(doc, "title", expected_size_points=16, expected_bold=True, expected_color="5B9BD5")
        )

    def test_axis_labels_legend_and_data_labels_read_their_own_text_properties(self) -> None:
        axis_text = text_properties('<a:defRPr sz="900" b="0"/>')
        value_text = text_properties('<a:defRPr sz="1100"/>')
        axes = axis(body=axis_text) + axis("valAx", identifier="222", position="l", body=value_text)
        legend_text = text_properties('<a:defRPr sz="1000"/>')
        legend = f'<c:legend><c:legendPos val="b"/>{legend_text}</c:legend>'
        labels = data_labels(shown=("showVal",), body=text_properties('<a:defRPr sz="800" b="1"/>'))
        plotted = plot(series_list=series(name="Sales", labels=labels))
        doc = self.themed(chart_space(plots=plotted, axes=axes, legend=legend))
        self.assertTrue(self.formatted(doc, "category_axis", expected_size_points=9, expected_bold=False))
        self.assertTrue(self.formatted(doc, "value_axis", expected_size_points=11))
        self.assertFalse(self.formatted(doc, "value_axis", expected_bold=False))
        self.assertTrue(self.formatted(doc, "legend", expected_size_points=10))
        self.assertTrue(self.formatted(doc, "data_labels", expected_size_points=8, expected_bold=True))

    def test_a_point_label_alone_is_data_label_text(self) -> None:
        """A point's own label takes its own text properties, then its group's."""
        switches = "".join(
            f'<c:{name} val="{"1" if name == "showVal" else "0"}"/>'
            for name in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent")
        )
        own = text_properties('<a:defRPr b="1"/>')
        point = f'<c:dLbl><c:idx val="1"/>{own}{switches}</c:dLbl>'
        labels = data_labels(body=point + text_properties('<a:defRPr sz="800"/>'))
        doc = self.themed(chart_space(plots=plot(series_list=series(name="Sales", labels=labels))))
        self.assertTrue(self.formatted(doc, "data_labels", expected_size_points=8, expected_bold=True))
        self.assertFalse(self.formatted(doc, "data_labels", expected_size_points=10))

    def test_an_element_the_chart_does_not_show_answers_nothing(self) -> None:
        doc = self.themed(chart_space(space_body=text_properties('<a:defRPr sz="1000"/>')))
        self.assertFalse(self.target(doc, "excel_chart_text_format", element="title"))
        self.assertFalse(self.formatted(doc, "title", expected_size_points=10))
        self.assertFalse(self.formatted(doc, "legend", expected_size_points=10))
        self.assertTrue(self.target(doc, "excel_chart_text_format", element="category_axis"))
        self.assertTrue(self.formatted(doc, "category_axis", expected_size_points=10))
        self.assertFalse(self.formatted(doc, "category_axis"))
        self.assertFalse(self.formatted(doc, "caption", expected_size_points=10))

    def test_a_setting_nothing_states_is_left_to_the_style(self) -> None:
        doc = self.themed(chart_space(title=self.rich_title(run("Sales"))))
        self.assertFalse(self.formatted(doc, "title", expected_bold=False))
        self.assertFalse(self.formatted(doc, "title", expected_size_points=14))

    def test_an_axis_drawing_no_labels_shows_no_text(self) -> None:
        body = '<c:tickLblPos val="none"/>' + text_properties('<a:defRPr sz="1400" b="1"/>')
        axes = axis(body=body) + axis("valAx", identifier="222", position="l")
        doc = self.themed(chart_space(axes=axes))
        self.assertFalse(self.target(doc, "excel_chart_text_format", element="category_axis"))
        self.assertFalse(self.formatted(doc, "category_axis", expected_size_points=14, expected_bold=True))
        shown = self.themed(chart_space(axes=axes.replace('val="none"', 'val="nextTo"')))
        self.assertTrue(self.formatted(shown, "category_axis", expected_size_points=14, expected_bold=True))

    def test_taking_the_bold_off_asks_it_of_every_chart(self) -> None:
        bold = chart_space(title=self.rich_title(run("Sales", '<a:rPr b="1"/>')))
        plain = chart_space(title=self.rich_title(run("Sales", '<a:rPr b="0"/>')))
        doc = self.workbook({"图表": bold, "图表2": plain})
        self.assertFalse(self.check(doc, "excel_chart_text_format", element="title", expected_bold=False))
        self.assertTrue(self.check(doc, "excel_chart_text_format", element="title", expected_bold=True))
        both = self.workbook({"图表": plain, "图表2": plain})
        self.assertTrue(self.check(both, "excel_chart_text_format", element="title", expected_bold=False))


class ChartShownEffectTests(ExcelChartCase):
    """What LibreOffice and Excel draw where a chart leaves a setting unstated."""

    def one(self, space: str, **options: object) -> OpenXmlPackage:
        return self.workbook({"one": space}, **options)

    def test_a_style_written_for_newer_readers_is_the_same_style(self) -> None:
        # Excel 2010 and later: c14:style of 100 plus the number, c:style in the fallback.
        alternate = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            f'<mc:Choice Requires="c14" xmlns:c14="{C14}"><c14:style val="111"/></mc:Choice>'
            '<mc:Fallback><c:style val="11"/></mc:Fallback></mc:AlternateContent>'
        )
        doc = self.one(chart_space(style=alternate))
        self.assertTrue(self.check(doc, "excel_chart_style_id", sheet="one", expected_style_ids=["11"]))
        self.assertFalse(self.check(doc, "excel_chart_style_id", sheet="one", expected_style_ids=["111"]))

    def test_an_unstated_count_comparison_asks_for_at_least_that_many(self) -> None:
        doc = self.workbook(
            {"one": chart_space()},
            drawing_bodies={"one": graphic_frame() + graphic_frame("Chart 2")},
        )
        self.assertTrue(self.check(doc, "excel_chart_count", sheet="one", expected_count=1))
        self.assertTrue(self.check(doc, "excel_chart_type", sheet="one", chart_type="bar", expected_count=1))
        self.assertFalse(
            self.check(doc, "excel_chart_count", sheet="one", expected_count=3)
        )
        # Zero stated alone asks for none, which "at least none" would not.
        self.assertFalse(self.check(doc, "excel_chart_type", sheet="one", chart_type="bar", expected_count=0))
        self.assertTrue(self.check(doc, "excel_chart_type", sheet="one", chart_type="pie", expected_count=0))
        self.assertFalse(
            self.check(doc, "excel_chart_count", sheet="one", expected_count=1, count_comparison="sideways")
        )

    def test_a_line_series_stating_no_marker_draws_the_automatic_one(self) -> None:
        plain = series(values=["1", "2"])
        doc = self.one(chart_space(plots=plot("lineChart", series_list=plain, body='<c:grouping val="standard"/>')))
        self.assertTrue(self.check(doc, "excel_chart_type", sheet="one", chart_type="line", markers=True, expected_count=1))
        hidden = series(values=["1", "2"], marker='<c:marker><c:symbol val="none"/></c:marker>')
        doc = self.one(chart_space(plots=plot("lineChart", series_list=hidden)))
        self.assertTrue(self.check(doc, "excel_chart_type", sheet="one", chart_type="line", markers=False, expected_count=1))

    def test_a_line_series_is_filled_only_through_its_markers(self) -> None:
        line_fill = f"<c:spPr>{solid_fill('0000FF')}</c:spPr>"
        marker_fill = f'<c:marker><c:symbol val="circle"/><c:spPr>{solid_fill("FF0000")}</c:spPr></c:marker>'
        doc = self.one(
            chart_space(plots=plot("lineChart", series_list=series(values=["1", "2"], properties=line_fill, marker=marker_fill)))
        )
        self.assertTrue(self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="FF0000"))
        self.assertFalse(self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="0000FF"))
        unmarked = marker_fill.replace('val="circle"', 'val="none"')
        doc = self.one(
            chart_space(plots=plot("lineChart", series_list=series(values=["1", "2"], marker=unmarked)))
        )
        self.assertFalse(self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="FF0000"))

    def test_a_three_dimensional_line_is_a_ribbon_filled_like_a_bar(self) -> None:
        ribbon = f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"
        doc = self.one(
            chart_space(
                plots=plot(
                    "line3DChart",
                    body='<c:grouping val="standard"/>',
                    series_list=series(values=["1", "2"], properties=ribbon),
                )
            )
        )
        self.assertTrue(self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="FF0000"))
        self.assertTrue(self.check(doc, "excel_chart_type", sheet="one", chart_type="line", markers=False, expected_count=1))
        self.assertFalse(self.check(doc, "excel_chart_type", sheet="one", chart_type="line", markers=True, expected_count=1))

    def test_a_pie_varying_its_colours_does_not_paint_the_series_fill(self) -> None:
        red = f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"
        # An unstated switch is off in Excel and LibreOffice alike; one written
        # without a value is on by the schema, which LibreOffice follows except
        # in a workbook claiming Office 2007, where it reads it off.
        for vary, options, expected in (
            ('<c:varyColors val="1"/>', {}, False),
            ('<c:varyColors val="0"/>', {}, True),
            ("", {}, True),
            ("", {"extra_parts": EXCEL_2007_APP}, True),
            ("<c:varyColors/>", {}, False),
            ("<c:varyColors/>", {"extra_parts": EXCEL_2007_APP}, False),
        ):
            doc = self.one(
                chart_space(
                    plots=plot("pieChart", body=vary, series_list=series(values=["1", "2"], properties=red)), axes=""
                ),
                **options,
            )
            with self.subTest(vary=vary, options=options):
                self.assertIs(
                    self.check(doc, "excel_chart_series_fill_color", sheet="one", series_index=1, expected_color="FF0000"),
                    expected,
                )

    def two_series(self) -> OpenXmlPackage:
        red = f"<c:spPr>{solid_fill('FF0000')}</c:spPr>"
        blue = f"<c:spPr>{solid_fill('0000FF')}</c:spPr>"
        return self.one(
            chart_space(
                plots=plot(
                    series_list=series(name="East", values=["1", "2"], properties=red)
                    + series(name="Northeast", values=["3", "4"], properties=blue)
                )
            )
        )

    def test_a_series_named_exactly_is_the_one_meant(self) -> None:
        doc = self.two_series()
        self.assertTrue(
            self.check(doc, "excel_chart_series_fill_color", sheet="one", series_name="Northeast", expected_color="0000FF")
        )
        self.assertFalse(
            self.check(doc, "excel_chart_series_fill_color", sheet="one", series_name="Northeast", expected_color="FF0000")
        )
        self.assertTrue(
            self.check(doc, "excel_chart_series_fill_color", sheet="one", series_name="East", expected_color="FF0000")
        )

    def test_absent_asks_every_series_to_lack_the_text(self) -> None:
        doc = self.two_series()
        self.assertFalse(
            self.check(doc, "excel_chart_series_name", sheet="one", expected_texts=["Northeast"], relation="absent")
        )
        self.assertTrue(
            self.check(doc, "excel_chart_series_name", sheet="one", expected_texts=["West"], relation="absent")
        )


class ChartHiddenCellTests(ExcelChartCase):
    SERIES = (
        '<c:ser><c:idx val="0"/><c:order val="0"/>'
        + reference("cat", "数据!$A$2:$A$4", ["A", "B", "C"])
        + reference("val", "数据!$B$2:$B$4", ["10", "20", "30"], numeric=True)
        + "</c:ser>"
    )

    def test_a_hidden_row_is_not_plotted(self) -> None:
        cells = sheet_data({"A2": "A", "A3": "B", "A4": "C", "B2": 10, "B3": 20, "B4": 30})
        hidden = cells.replace('<row r="3">', '<row r="3" hidden="1">')
        for show_hidden, values, categories in (
            ("", [10, 30], ["A", "C"]),
            ('<c:plotVisOnly val="0"/>', [10, 20, 30], ["A", "B", "C"]),
        ):
            doc = self.workbook(
                {"数据": chart_space(plots=plot(series_list=self.SERIES), chart_body=show_hidden)},
                sheet_bodies={"数据": hidden},
            )
            with self.subTest(show_hidden=show_hidden):
                self.assertTrue(
                    self.check(doc, "excel_chart_series_values", sheet="数据", series_index=1, expected_values=values)
                )
                self.assertTrue(
                    self.check(doc, "excel_chart_series_categories", sheet="数据", series_index=1, expected_categories=categories)
                )

    def test_numbers_typed_as_text_plot_nothing(self) -> None:
        doc = self.workbook(
            {"数据": chart_space(plots=plot(series_list=self.SERIES))},
            sheet_bodies={"数据": sheet_data({"A2": "A", "A3": "B", "A4": "C", "B2": "10", "B3": "20", "B4": 30})},
        )
        self.assertFalse(
            self.check(doc, "excel_chart_series_values", sheet="数据", series_index=1, expected_values=[10, 20, 30])
        )
        self.assertTrue(
            self.check(doc, "excel_chart_series_values", sheet="数据", series_index=1, expected_values=[30])
        )

    def test_categories_typed_as_text_are_still_labels(self) -> None:
        series = (
            '<c:ser><c:idx val="0"/><c:order val="0"/>'
            + reference("cat", "数据!$A$2:$A$4", ["2022", "2023", "2024"], numeric=True)
            + reference("val", "数据!$B$2:$B$4", ["10", "20", "30"], numeric=True)
            + "</c:ser>"
        )
        doc = self.workbook(
            {"数据": chart_space(plots=plot(series_list=series))},
            sheet_bodies={"数据": sheet_data({"A2": "2022", "A3": "2023", "A4": "2024", "B2": 10, "B3": 20, "B4": 30})},
        )
        self.assertTrue(
            self.check(
                doc, "excel_chart_series_categories", sheet="数据", series_index=1,
                expected_categories=["2022", "2023", "2024"],
            )
        )


class ChartSeedGuardTests(ExcelChartCase):
    """A chart added beside the one a task is about does not answer in its place."""

    PLOTTED = series(name="Hours", values=["1", "2"], categories=["A", "B"])
    SEED = chart_space(
        plots=plot(series_list=PLOTTED, body='<c:barDir val="col"/><c:grouping val="clustered"/>'),
        title=title("Weekly Practice"),
        legend='<c:legend><c:legendPos val="r"/></c:legend>',
    )
    ASKED = chart_space(
        plots=plot(
            "lineChart",
            series_list=PLOTTED.replace("</c:ser>", data_labels(shown=("showVal",)) + "</c:ser>"),
            body='<c:grouping val="standard"/>',
        ),
        title=title("Ventriloquist Readiness"),
        legend='<c:legend><c:legendPos val="t"/></c:legend>',
    )
    RULES = (
        ("excel_chart_legend_position", {"expected_position": "top"}),
        ("excel_chart_type", {"chart_type": "line", "grouping": "standard", "expected_count": 1}),
        ("excel_chart_title_text", {"expected_texts": ["Ventriloquist"]}),
        ("excel_chart_text", {"expected_texts": ["Ventriloquist"]}),
        ("excel_chart_data_labels", {"expected_shown": True}),
    )

    def with_added(self, original: str, added: str, *, hidden: bool = False) -> OpenXmlPackage:
        """Sheet "one" drawing ``original`` and, in a frame of its own, ``added`` (or only ``original``)."""
        frame = graphic_frame()
        if hidden:
            frame = frame.replace('name="Chart 1"', 'name="Chart 1" hidden="1"')
        doc = self.workbook({"one": original}, drawing_bodies={"one": frame + (graphic_frame("Chart 9").replace("rIdChart", "rIdAdded") if added else "")})
        if not added:
            return doc
        path = self.root / f"book{self._count}.xlsx"
        target = self.root / f"book{self._count}_added.xlsx"
        with zipfile.ZipFile(path) as source, zipfile.ZipFile(target, "w") as archive:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "xl/drawings/_rels/drawing1.xml.rels":
                    data = data.replace(
                        b"</Relationships>",
                        relationship("rIdAdded", CHART_TYPE, "../charts/chart9.xml").encode() + b"</Relationships>",
                    )
                archive.writestr(item, data)
            archive.writestr("xl/charts/chart9.xml", added)
        return OpenXmlPackage(target)

    def answers(self, doc: OpenXmlPackage, seed: OpenXmlPackage | None, name: str, **params: object) -> bool:
        with seed_in_view(lambda: seed):
            return self.check(doc, name, sheet="one", **params)

    def test_an_added_chart_carrying_the_asked_property_does_not_answer(self) -> None:
        seed = self.with_added(self.SEED, "")
        for hidden in (False, True):
            with self.subTest(hidden=hidden):
                doc = self.with_added(self.SEED, self.ASKED, hidden=hidden)
                for name, params in self.RULES:
                    self.assertTrue(self.answers(doc, None, name, **params), name)
                    self.assertFalse(self.answers(doc, seed, name, **params), name)
                # Neither does any negation.
                self.assertFalse(self.answers(doc, seed, "excel_chart_type", chart_type="pie", expected_count=0))
                self.assertFalse(self.answers(doc, seed, "excel_chart_legend_present", expected_present=False))
                self.assertFalse(self.answers(doc, seed, "excel_chart_title_text", relation="absent", expected_texts=["Nothing"]))

    def test_the_seeds_chart_edited_answers(self) -> None:
        seed = self.with_added(self.SEED, "")
        edited = self.with_added(self.ASKED, "")
        for name, params in self.RULES:
            self.assertTrue(self.answers(edited, seed, name, **params), name)

    def test_a_chart_added_where_the_seed_had_none_is_read(self) -> None:
        empty = self.workbook({}, extra_sheets=("one",))
        doc = self.with_added(self.ASKED, "")
        for name, params in self.RULES:
            self.assertTrue(self.answers(doc, empty, name, **params), name)

    def test_the_chart_count_counts_the_added_chart(self) -> None:
        seed = self.with_added(self.SEED, "")
        doc = self.with_added(self.SEED, self.ASKED)
        self.assertTrue(self.answers(doc, seed, "excel_chart_count", expected_count=2, count_comparison="equals"))

