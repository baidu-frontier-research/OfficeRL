from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from jsonschema import Draft202012Validator

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage
from officerl_rules.word_rules import chart
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CHART_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"


def chart_graphic(relation_id: str) -> str:
    return f'<a:graphic><a:graphicData><c:chart r:id="{relation_id}"/></a:graphicData></a:graphic>'


def chart_drawing(relation_id: str) -> str:
    return f"<w:p><w:r><w:drawing><wp:inline>{chart_graphic(relation_id)}</wp:inline></w:drawing></w:r></w:p>"


RICH_CHART = f"""<c:chartSpace xmlns:c="{C}" xmlns:a="{A}">
  <c:style val="12"/>
  <c:chart>
    <c:title><c:tx><c:rich><a:p><a:r><a:t>Quarterly Sales</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="1"/></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser>
          <c:marker><c:symbol val="diamond"/></c:marker>
          <c:cat><c:strRef><c:strCache>
            <c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt>
          </c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache>
            <c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
          <c:dLbls><c:dLblPos val="outEnd"/><c:showVal val="1"/><c:showCatName val="0"/></c:dLbls>
        </c:ser>
        <c:ser>
          <c:val><c:numRef><c:numCache>
            <c:pt idx="0"><c:v>15</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
        <c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="1"/><c:axPos val="b"/><c:majorGridlines/><c:title><c:tx><c:rich><a:p><a:r><a:t>Region</a:t></a:r></a:p></c:rich></c:tx></c:title><c:crossAx val="2"/><c:crossesAt val="0"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="2"/><c:axPos val="l"/><c:scaling><c:logBase val="10"/><c:max val="100"/><c:min val="0"/></c:scaling>
        <c:title><c:tx><c:rich><a:p><a:r><a:t>Amount</a:t></a:r></a:p></c:rich></c:tx></c:title>
        <c:crossAx val="1"/><c:majorUnit val="20"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>
      </c:valAx>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>"""


OF_PIE_CHART = f"""<c:chartSpace xmlns:c="{C}"><c:chart>
  <c:autoTitleDeleted val="1"/>
  <c:plotArea><c:ofPieChart><c:ofPieType val="bar"/>
    <c:ser><c:explosion val="25"/><c:dLbls><c:showPercent val="1"/><c:dLblPos val="bestFit"/></c:dLbls>
      <c:val><c:numLit><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>
    <c:splitType val="pos"/><c:splitPos val="4"/>
  </c:ofPieChart></c:plotArea>
</c:chart></c:chartSpace>"""


MINIMUM_ONLY_CHART = f"""<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea>
  <c:barChart><c:barDir val="bar"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
  <c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>
  <c:valAx><c:axId val="2"/><c:scaling><c:min val="0"/></c:scaling><c:crossAx val="1"/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>"""


OFFICE_2007_APP = (
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    "<Application>Microsoft Office Word</Application><AppVersion>12.0000</AppVersion></Properties>"
)
"""Extended properties claiming Word 2007, as ``document(app=...)`` takes them."""


class WordChartRuleCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self._count = 0

    def document(
        self,
        body: str,
        charts: dict[str, str],
        relationships: dict[str, str],
        app: str = "",
    ) -> OpenXmlPackage:
        """A document drawing the given chart parts; ``app`` is its ``docProps/app.xml``."""
        self._count += 1
        path = Path(self._temporary.name) / f"chart-{self._count}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f'<w:document xmlns:w="{W}" xmlns:r="{R}" xmlns:a="{A}" xmlns:c="{C}" xmlns:mc="{MC}" xmlns:wp="{WP}" xmlns:wpg="{WPG}"><w:body>{body}</w:body></w:document>',
            )
            rels = "".join(
                f'<Relationship Id="{relation_id}" Type="{CHART_REL}" Target="charts/{filename}"/>'
                for relation_id, filename in relationships.items()
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                f'<Relationships xmlns="{PACKAGE_REL}">{rels}</Relationships>',
            )
            for filename, content in charts.items():
                archive.writestr(f"word/charts/{filename}", content)
            if app:
                archive.writestr("docProps/app.xml", app)
        return OpenXmlPackage(path)

    def standard_document(self) -> OpenXmlPackage:
        return self.document(
            chart_drawing("rId1") + chart_drawing("rId2"),
            {
                "chart1.xml": RICH_CHART,
                "chart2.xml": OF_PIE_CHART,
                "orphan.xml": MINIMUM_ONLY_CHART,
            },
            {"rId1": "chart1.xml", "rId2": "chart2.xml"},
        )

    def check(self, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        """The rule's verdict on ``doc`` scored as an untouched copy of its own seed."""
        return self.check_against(doc, doc, name, **params)

    def check_against(self, seed: OpenXmlPackage | None, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        """The rule's verdict on ``doc`` scored against ``seed`` (None: no seed given)."""
        spec = next(item for item in chart.RULE_SPECS if item.name == name)
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(
            self._temporary.name, {}, seed=Path(seed.filename).read_bytes() if seed is not None else None
        )
        return spec.evaluate(doc, rule, context)


class ChartSelectionAndDataTests(WordChartRuleCase):
    def test_only_relationship_bound_visible_charts_are_selected(self) -> None:
        choice = (
            "<mc:AlternateContent><mc:Choice Requires=\"c\">"
            + chart_drawing("rId2")
            + "</mc:Choice><mc:Fallback>"
            + chart_drawing("rId3")
            + "</mc:Fallback></mc:AlternateContent>"
        )
        doc = self.document(
            chart_drawing("rId1") + choice,
            {
                "chart1.xml": RICH_CHART,
                "chart2.xml": OF_PIE_CHART,
                "chart3.xml": MINIMUM_ONLY_CHART,
                "orphan.xml": RICH_CHART,
            },
            {"rId1": "chart1.xml", "rId2": "chart2.xml", "rId3": "chart3.xml"},
        )
        self.assertEqual(
            chart.word_chart_paths(doc),
            ["word/charts/chart1.xml", "word/charts/chart2.xml"],
        )

    def test_type_text_categories_and_values_are_structural(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_chart_type", chart_index=1, expected_type="column"))
        self.assertFalse(self.check(doc, "word_chart_type", chart_index=1, expected_type="bar"))
        self.assertFalse(self.check(doc, "word_chart_type", expected_type="column"))
        self.assertTrue(self.check(doc, "word_chart_grouping", chart_index=1, expected_grouping="clustered"))
        self.assertTrue(self.check(doc, "word_chart_text", chart_index=1, expected_texts=["quarterly sales", "north", "20"]))
        # Text running from one piece into the next -- the title into a category, two categories -- is shown nowhere.
        for phrase in ("Quarterly Sales North", "North South", "SalesNorth"):
            with self.subTest(phrase=phrase):
                self.assertFalse(self.check(doc, "word_chart_text", chart_index=1, expected_texts=[phrase]))
        self.assertTrue(self.check(doc, "word_chart_category_names", chart_index=1, expected_names=["North", "South"]))
        self.assertTrue(self.check(doc, "word_chart_values", chart_index=1, expected_values=[10, 20]))
        self.assertFalse(self.check(doc, "word_chart_values", chart_index=1, expected_values=[10]))


class ChartFurnitureAndFormatTests(WordChartRuleCase):
    def test_title_legend_axes_and_labels(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_chart_title_shown", chart_index=1, expected_shown=True))
        self.assertTrue(self.check(doc, "word_chart_title_shown", chart_index=2, expected_shown=False))
        self.assertTrue(self.check(doc, "word_chart_title_text", chart_index=1, expected_text="Quarterly Sales"))
        self.assertTrue(self.check(doc, "word_chart_legend_shown", chart_index=1, expected_shown=True))
        self.assertTrue(self.check(doc, "word_chart_legend_shown", chart_index=2, expected_shown=False))
        self.assertTrue(self.check(doc, "word_chart_legend_position", chart_index=1, expected_position="bottom"))
        self.assertTrue(self.check(doc, "word_chart_axis_title_text", chart_index=1, axis="value", axis_position="l", expected_text="Amount"))
        self.assertTrue(self.check(doc, "word_chart_gridlines_shown", chart_index=1, axis="category", gridlines="major", expected_shown=True))
        self.assertTrue(self.check(doc, "word_chart_data_label_content", chart_index=1, content="value", expected_shown=True))
        self.assertTrue(self.check(doc, "word_chart_data_label_content", chart_index=1, content="category_name", expected_shown=False))

    def test_scale_requires_every_stated_property(self) -> None:
        doc = self.standard_document()
        self.assertTrue(
            self.check(
                doc,
                "word_chart_value_axis_scale",
                chart_index=1,
                expected_minimum=0,
                expected_maximum=100,
                expected_log_base=10,
                expected_major_unit=20,
            )
        )
        minimum_only = self.document(
            chart_drawing("rId1"),
            {"chart1.xml": MINIMUM_ONLY_CHART},
            {"rId1": "chart1.xml"},
        )
        self.assertFalse(
            self.check(
                minimum_only,
                "word_chart_value_axis_scale",
                chart_index=1,
                expected_minimum=0,
                expected_maximum=100,
            )
        )

    def test_marker_and_pie_label_properties(self) -> None:
        doc = self.standard_document()
        self.assertTrue(self.check(doc, "word_chart_marker_presence", chart_index=1, expected_present=True))
        self.assertTrue(self.check(doc, "word_chart_data_label_content", chart_index=2, content="percentage", expected_shown=True))

    def test_invalid_enum_values_fail_without_raising(self) -> None:
        doc = self.standard_document()
        self.assertFalse(
            self.check(
                doc,
                "word_chart_legend_position",
                chart_index=1,
                expected_position="diagonal",
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_chart_gridlines_shown",
                chart_index=1,
                axis="category",
                gridlines="diagonal",
                expected_shown=True,
            )
        )
        self.assertFalse(
            self.check(
                doc,
                "word_chart_data_label_content",
                chart_index=1,
                content="formula",
                expected_shown=True,
            )
        )


def series(index: int, extra: str = "", labels: str = "") -> str:
    return (
        f'<c:ser><c:idx val="{index}"/><c:order val="{index}"/>'
        f'<c:tx><c:v>Series {index}</c:v></c:tx>{extra}{labels}'
        "<c:val><c:numRef><c:numCache><c:pt idx=\"0\"><c:v>1</c:v></c:pt>"
        "</c:numCache></c:numRef></c:val></c:ser>"
    )


def label_flags(value: str, position: str = "") -> str:
    placed = f'<c:dLblPos val="{position}"/>' if position else ""
    return (
        f"<c:dLbls>{placed}"
        f'<c:showLegendKey val="0"/><c:showVal val="{value}"/><c:showCatName val="0"/>'
        '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
    )


class ChartEffectTests(WordChartRuleCase):
    """Each rule reads what the chart draws, not a switch that draws nothing."""

    def single_chart(self, chart_xml: str, app: str = "") -> OpenXmlPackage:
        return self.document(
            chart_drawing("rId1"),
            {"chart1.xml": f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart>{chart_xml}</c:chart></c:chartSpace>'},
            {"rId1": "chart1.xml"},
            app,
        )

    def test_the_line_plot_marker_switch_is_not_a_marker(self) -> None:
        no_symbol = '<c:marker><c:symbol val="none"/></c:marker>'
        plain_line = self.single_chart(
            '<c:plotArea><c:lineChart><c:grouping val="standard"/>'
            + series(0, no_symbol)
            + series(1, no_symbol)
            + '<c:marker val="1"/></c:lineChart></c:plotArea>'
        )
        self.assertFalse(self.check(plain_line, "word_chart_marker_presence", chart_index=1, expected_present=True))
        self.assertTrue(self.check(plain_line, "word_chart_marker_presence", chart_index=1, expected_present=False))
        with_markers = self.single_chart(
            '<c:plotArea><c:lineChart><c:grouping val="standard"/>'
            + series(0)
            + '<c:marker val="1"/></c:lineChart></c:plotArea>'
        )
        self.assertTrue(self.check(with_markers, "word_chart_marker_presence", chart_index=1, expected_present=True))

    def test_a_chart_drawing_no_series_answers_neither_way(self) -> None:
        empty = self.single_chart(
            '<c:plotArea><c:lineChart><c:grouping val="standard"/>'
            + label_flags("0")
            + '<c:marker val="1"/></c:lineChart></c:plotArea>'
        )
        for shown in (True, False):
            with self.subTest(shown=shown):
                self.assertFalse(self.check(empty, "word_chart_marker_presence", chart_index=1, expected_present=shown))
                self.assertFalse(self.labels(empty, "value", shown))
                self.assertFalse(self.check(empty, "word_chart_legend_shown", chart_index=1, expected_shown=shown))
        params = {"chart_index": 1, "content": "value", "expected_shown": False}
        self.assertFalse(chart.chart_label_content_known(empty, RuleDefinition("t", params, id="t", error_message="t")))


    def test_an_empty_plot_does_not_make_a_chart_type(self) -> None:
        doc = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
            + series(0)
            + '</c:barChart><c:lineChart><c:grouping val="standard"/></c:lineChart></c:plotArea>'
        )
        self.assertFalse(self.check(doc, "word_chart_type", chart_index=1, expected_type="line"))
        self.assertTrue(self.check(doc, "word_chart_type", chart_index=1, expected_type="column"))

    def test_an_empty_plot_does_not_make_a_grouping(self) -> None:
        doc = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/></c:barChart>'
            '<c:lineChart><c:grouping val="standard"/>' + series(0) + series(1) + "</c:lineChart></c:plotArea>"
        )
        self.assertFalse(self.check(doc, "word_chart_grouping", chart_index=1, expected_grouping="stacked"))
        self.assertTrue(self.check(doc, "word_chart_grouping", chart_index=1, expected_grouping="standard"))

    def test_an_unstated_grouping_is_the_schema_default(self) -> None:
        for grouping in ("", "<c:grouping/>"):
            with self.subTest(grouping=grouping):
                bar = self.single_chart(
                    f'<c:plotArea><c:barChart><c:barDir val="col"/>{grouping}' + series(0) + series(1) + "</c:barChart></c:plotArea>"
                )
                self.assertTrue(self.check(bar, "word_chart_grouping", chart_index=1, expected_grouping="clustered"))
                self.assertFalse(self.check(bar, "word_chart_grouping", chart_index=1, expected_grouping="standard"))
                area = self.single_chart(
                    f"<c:plotArea><c:areaChart>{grouping}" + series(0) + series(1) + "</c:areaChart></c:plotArea>"
                )
                self.assertTrue(self.check(area, "word_chart_grouping", chart_index=1, expected_grouping="standard"))
                self.assertFalse(self.check(area, "word_chart_grouping", chart_index=1, expected_grouping="clustered"))
        pie = self.single_chart("<c:plotArea><c:pieChart>" + series(0) + "</c:pieChart></c:plotArea>")
        self.assertFalse(self.check(pie, "word_chart_grouping", chart_index=1, expected_grouping="standard"))

    def test_an_automatic_title_needs_a_single_series(self) -> None:
        plot = lambda count: (
            '<c:plotArea><c:barChart><c:barDir val="col"/>'
            + "".join(series(index) for index in range(count))
            + "</c:barChart></c:plotArea>"
        )
        two = self.single_chart('<c:autoTitleDeleted val="0"/>' + plot(2))
        self.assertFalse(self.check(two, "word_chart_title_shown", chart_index=1, expected_shown=True))
        self.assertTrue(self.check(two, "word_chart_title_shown", chart_index=1, expected_shown=False))
        one = self.single_chart('<c:autoTitleDeleted val="0"/>' + plot(1))
        self.assertTrue(self.check(one, "word_chart_title_shown", chart_index=1, expected_shown=True))

    def test_a_boolean_element_without_a_value_is_on(self) -> None:
        legend = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/>' + series(0) + "</c:barChart></c:plotArea>"
            '<c:legend><c:legendPos val="b"/><c:delete/></c:legend>'
        )
        self.assertFalse(self.check(legend, "word_chart_legend_shown", chart_index=1, expected_shown=True))
        self.assertTrue(self.check(legend, "word_chart_legend_shown", chart_index=1, expected_shown=False))
        deleted = self.single_chart("<c:autoTitleDeleted/><c:plotArea/>")
        self.assertTrue(self.check(deleted, "word_chart_title_shown", chart_index=1, expected_shown=False))

    def test_series_labels_override_the_plot_labels(self) -> None:
        doc = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/>'
            + series(0, labels=label_flags("0"))
            + series(1, labels=label_flags("0"))
            + label_flags("1")
            + "</c:barChart></c:plotArea>"
        )
        self.assertFalse(self.check(doc, "word_chart_data_label_content", chart_index=1, content="value", expected_shown=True))
        self.assertTrue(self.check(doc, "word_chart_data_label_content", chart_index=1, content="value", expected_shown=False))
        inherited = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/>'
            + series(0)
            + label_flags("1", "outEnd")
            + "</c:barChart></c:plotArea>"
        )
        self.assertTrue(self.check(inherited, "word_chart_data_label_content", chart_index=1, content="value", expected_shown=True))

    def labels(self, doc: OpenXmlPackage, content: str, shown: bool) -> bool:
        return self.check(doc, "word_chart_data_label_content", chart_index=1, content=content, expected_shown=shown)


    def test_a_label_component_left_out_is_read_by_the_writer(self) -> None:
        """Left out, a component is off in a document claiming Word 2007 and cannot be
        told elsewhere, where LibreOffice shows it and Word does not."""
        labels = '<c:dLbls><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbls>'
        chart_xml = (
            '<c:plotArea><c:barChart><c:barDir val="col"/>' + series(0, labels=labels) + "</c:barChart></c:plotArea>"
        )
        for app, hidden in (("", False), (OFFICE_2007_APP, True)):
            with self.subTest(app=app):
                doc = self.single_chart(chart_xml, app)
                self.assertTrue(self.labels(doc, "value", True))
                self.assertFalse(self.labels(doc, "series_name", True))
                self.assertIs(self.labels(doc, "series_name", False), hidden)


HIDDEN_LINE = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
"""A line series' look painting nothing: no line and no marker."""


def valueless_series(index: int, extra: str = "") -> str:
    return f'<c:ser><c:idx val="{index}"/><c:order val="{index}"/>{extra}</c:ser>'


def columns(*members: str, grouping: str = "clustered") -> str:
    return f'<c:barChart><c:barDir val="col"/><c:grouping val="{grouping}"/>{"".join(members)}<c:axId val="1"/><c:axId val="2"/></c:barChart>'


def line(*members: str, axes: tuple[str, str] = ("1", "2")) -> str:
    return (
        f'<c:lineChart><c:grouping val="standard"/>{"".join(members)}<c:marker val="1"/>'
        f'<c:axId val="{axes[0]}"/><c:axId val="{axes[1]}"/></c:lineChart>'
    )


PRIMARY_AXES = (
    '<c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
    '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>'
)
HIDDEN_SECONDARY_AXES = (
    '<c:catAx><c:axId val="3"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="4"/></c:catAx>'
    '<c:valAx><c:axId val="4"/><c:scaling><c:orientation val="minMax"/><c:max val="10"/></c:scaling>'
    '<c:delete val="1"/><c:axPos val="r"/><c:crossAx val="3"/></c:valAx>'
)


class ChartDrawnSeriesTests(WordChartRuleCase):
    """A series counts only as drawn: one with no values, or painted with nothing, is no plot, label, axis or value."""

    def single_chart(self, chart_xml: str) -> OpenXmlPackage:
        return self.document(
            chart_drawing("rId1"),
            {"chart1.xml": f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart>{chart_xml}</c:chart></c:chartSpace>'},
            {"rId1": "chart1.xml"},
        )

    def plotted(self, *plots: str, axes: str = PRIMARY_AXES) -> OpenXmlPackage:
        return self.single_chart(f"<c:plotArea>{''.join(plots)}{axes}</c:plotArea>")

    def chart_type(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_chart_type", chart_index=1, expected_type=expected)

    def grouping(self, doc: OpenXmlPackage, expected: str) -> bool:
        return self.check(doc, "word_chart_grouping", chart_index=1, expected_grouping=expected)

    def test_a_plot_drawing_nothing_makes_no_type_or_grouping(self) -> None:
        for hidden in (line(valueless_series(9, HIDDEN_LINE)), line(series(9, HIDDEN_LINE)), line(valueless_series(9))):
            with self.subTest(hidden=hidden):
                doc = self.plotted(columns(series(0), series(1)), hidden)
                self.assertFalse(self.chart_type(doc, "line"))
                self.assertTrue(self.chart_type(doc, "column"))
        stacked = self.plotted(columns(series(0), series(1)), columns(valueless_series(9), grouping="stacked"))
        self.assertFalse(self.grouping(stacked, "stacked"))
        self.assertTrue(self.grouping(stacked, "clustered"))
        zero = series(9).replace("<c:v>1</c:v>", "<c:v>0</c:v>")
        flat = self.plotted(columns(series(0), series(1)), columns(zero, zero, grouping="stacked"))
        self.assertFalse(self.grouping(flat, "stacked"))

    def test_a_combo_chart_is_none_of_its_types_and_groupings(self) -> None:
        combo = self.plotted(columns(series(0), series(1)), line(series(2)))
        self.assertFalse(self.chart_type(combo, "line"))
        self.assertFalse(self.chart_type(combo, "column"))
        both = self.plotted(columns(series(0), series(1)), columns(series(2), series(3), grouping="stacked"))
        self.assertFalse(self.grouping(both, "stacked"))
        self.assertFalse(self.grouping(both, "clustered"))
        # A line has no clustered layout, so columns beside it are asked alone.
        self.assertTrue(self.grouping(combo, "clustered"))

    def test_one_series_shows_no_grouping_but_full_height(self) -> None:
        stacked = self.plotted(columns(series(0), grouping="stacked"))
        self.assertFalse(self.grouping(stacked, "stacked"))
        self.assertFalse(self.grouping(stacked, "clustered"))
        full = self.plotted(columns(series(0), grouping="percentStacked"))
        self.assertTrue(self.grouping(full, "percentStacked"))
        self.assertFalse(self.grouping(full, "clustered"))

    def test_labels_axes_and_caches_of_a_series_drawing_nothing_are_not_read(self) -> None:
        names = (
            '<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>North</c:v></c:pt>'
            '<c:pt idx="1"><c:v>South</c:v></c:pt></c:strLit></c:cat>'
        )
        values = '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>9</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numLit></c:val>'
        labels = label_flags("0").replace('<c:showCatName val="0"/>', '<c:showCatName val="1"/>')
        labelled = self.plotted(columns(series(0), series(1)), line(valueless_series(9, HIDDEN_LINE + labels)))
        self.assertFalse(self.check(labelled, "word_chart_data_label_content", chart_index=1, content="category_name", expected_shown=True))
        hidden = valueless_series(9, HIDDEN_LINE + names + values)
        secondary = self.plotted(columns(series(0), series(1)), line(hidden, axes=("3", "4")), axes=PRIMARY_AXES + HIDDEN_SECONDARY_AXES)
        self.assertFalse(self.check(secondary, "word_chart_value_axis_scale", chart_index=1, expected_maximum=10))
        self.assertFalse(self.check(secondary, "word_chart_values", chart_index=1, expected_values=[9, 8]))
        self.assertFalse(self.check(secondary, "word_chart_category_names", chart_index=1, expected_names=["North", "South"]))
        drawn = valueless_series(9, '<c:marker><c:symbol val="circle"/></c:marker>' + names + values)
        shown = self.plotted(columns(series(0), series(1)), line(drawn, axes=("3", "4")), axes=PRIMARY_AXES + HIDDEN_SECONDARY_AXES)
        self.assertTrue(self.check(shown, "word_chart_values", chart_index=1, expected_values=[9, 8]))
        self.assertTrue(self.check(shown, "word_chart_value_axis_scale", chart_index=1, expected_maximum=10))

    def test_an_empty_title_is_not_shown(self) -> None:
        plot = "<c:plotArea>" + columns(series(0), series(1)) + "</c:plotArea>"
        for title in (
            "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:endParaRPr/></a:p></c:rich></c:tx></c:title>",
            "<c:title><c:tx><c:rich><a:p><a:r><a:t> </a:t></a:r></a:p></c:rich></c:tx></c:title>",
            "<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val=\"1\"/></c:strCache></c:strRef></c:tx></c:title>",
        ):
            with self.subTest(title=title):
                doc = self.single_chart(title + plot)
                self.assertFalse(self.check(doc, "word_chart_title_shown", chart_index=1, expected_shown=True))
                self.assertTrue(self.check(doc, "word_chart_title_shown", chart_index=1, expected_shown=False))
        automatic = self.single_chart("<c:title><c:overlay val=\"0\"/></c:title>" + plot)
        self.assertTrue(self.check(automatic, "word_chart_title_shown", chart_index=1, expected_shown=True))

    def test_a_legend_listing_nothing_is_not_shown(self) -> None:
        def legend(plot: str, deleted: tuple[int, ...]) -> OpenXmlPackage:
            entries = "".join(f'<c:legendEntry><c:idx val="{index}"/><c:delete val="1"/></c:legendEntry>' for index in deleted)
            return self.single_chart(f'<c:plotArea>{plot}</c:plotArea><c:legend><c:legendPos val="r"/>{entries}</c:legend>')

        def shown(doc: OpenXmlPackage, expected: bool) -> bool:
            return self.check(doc, "word_chart_legend_shown", chart_index=1, expected_shown=expected)

        bars = columns(series(0), series(1))
        empty = legend(bars, (0, 1))
        self.assertFalse(shown(empty, True))
        self.assertTrue(shown(empty, False))
        self.assertFalse(self.check(empty, "word_chart_legend_position", chart_index=1, expected_position="right"))
        one_left = legend(bars, (0,))
        self.assertTrue(shown(one_left, True))
        self.assertTrue(self.check(one_left, "word_chart_legend_position", chart_index=1, expected_position="right"))
        # An entry left for a series drawing nothing lists nothing either.
        self.assertFalse(shown(legend(columns(series(0), valueless_series(1)), (0,)), True))
        pie = "<c:pieChart><c:varyColors val=\"1\"/>" + colored_series("Share") + "</c:pieChart>"
        self.assertFalse(shown(legend(pie, (0, 1, 2)), True))
        self.assertTrue(shown(legend(pie, (0, 1)), True))
        # Entries 0 and 1 delete both series by their place, neither by their c:idx: not settled.
        renumbered = columns(series(0), series(1)).replace('<c:idx val="0"/>', '<c:idx val="5"/>').replace('<c:idx val="1"/>', '<c:idx val="6"/>')
        unsettled = legend(renumbered, (0, 1))
        self.assertFalse(shown(unsettled, True))
        self.assertFalse(shown(unsettled, False))

    def test_a_series_colour_is_that_of_every_series_drawn_under_the_name(self) -> None:
        blue = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>'
        red = '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>'

        def color(*members: str) -> bool:
            doc = self.single_chart("<c:plotArea>" + columns(*members) + "</c:plotArea>")
            return self.check(doc, "word_chart_series_color", chart_index=1, series_name="Sales", expected_color="FF0000")

        self.assertTrue(color(colored_series("Sales", red), colored_series("Costs", blue)))
        self.assertFalse(color(colored_series("Sales", blue), colored_series("Sales", red, count=0)))
        self.assertFalse(color(colored_series("Sales", blue), colored_series("Sales", red)))


def bound_plot(extra_axes: str = "", plot: str = "", scaling: str = "", value_axis: str = "", category_axis: str = "") -> str:
    """A line plot of one series drawn on axes 1 (category) and 2 (value)."""
    return (
        '<c:plotArea><c:lineChart><c:grouping val="standard"/>'
        + series(0)
        + f'{plot}<c:axId val="1"/><c:axId val="2"/></c:lineChart>'
        f'<c:catAx><c:axId val="1"/>{category_axis}<c:crossAx val="2"/></c:catAx>'
        f'<c:valAx><c:axId val="2"/><c:scaling>{scaling}</c:scaling>{value_axis.replace("CROSS", "<c:crossAx val=\"1\"/>")}</c:valAx>'
        f"{extra_axes}</c:plotArea>"
    )


class ResavedChartEncodingTests(WordChartRuleCase):
    """A chart counts only as drawn, and the forms LibreOffice saves count as what they show."""

    def chart_space(self, chart_xml: str, prefix: str = "") -> str:
        return f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:mc="{MC}">{prefix}<c:chart>{chart_xml}</c:chart></c:chartSpace>'

    def drawn(self, body: str, chart_xml: str = "", prefix: str = "") -> OpenXmlPackage:
        return self.document(
            body,
            {"chart1.xml": self.chart_space(chart_xml or bound_plot(), prefix)},
            {"rId1": "chart1.xml"},
        )

    def test_a_drawing_outside_a_run_draws_no_chart(self) -> None:
        inline = f"<wp:inline>{chart_graphic('rId1')}</wp:inline>"
        self.assertEqual(chart.word_chart_paths(self.drawn(f"<w:p><w:drawing>{inline}</w:drawing></w:p>")), [])
        paragraph_choice = (
            '<w:p><mc:AlternateContent><mc:Choice Requires="wps">'
            f"<w:drawing>{inline}</w:drawing></mc:Choice><mc:Fallback><w:r><w:t>chart</w:t></w:r>"
            "</mc:Fallback></mc:AlternateContent></w:p>"
        )
        self.assertEqual(chart.word_chart_paths(self.drawn(paragraph_choice)), [])
        run_choice = paragraph_choice.replace("<w:drawing>", "<w:r><w:drawing>").replace("</w:drawing>", "</w:drawing></w:r>")
        self.assertEqual(chart.word_chart_paths(self.drawn(run_choice)), ["word/charts/chart1.xml"])
        wrong_namespace = f'<w:p><w:r><w:drawing><a:inline>{chart_graphic("rId1")}</a:inline></w:drawing></w:r></w:p>'
        self.assertEqual(chart.word_chart_paths(self.drawn(wrong_namespace)), [])
        grouped = (
            "<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wpg:wgp>"
            f"<wpg:graphicFrame>{chart_graphic('rId1')}</wpg:graphicFrame>"
            "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"
        )
        self.assertEqual(chart.word_chart_paths(self.drawn(grouped)), ["word/charts/chart1.xml"])
        self.assertFalse(self.check(self.drawn(f"<w:p><w:drawing>{inline}</w:drawing></w:p>"), "word_chart_type", chart_index=1, expected_type="line"))

    def test_an_axis_no_plot_uses_is_not_drawn(self) -> None:
        unbound = self.drawn(
            chart_drawing("rId1"),
            '<c:plotArea><c:lineChart><c:grouping val="standard"/>' + series(0) + "</c:lineChart>"
            '<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>'
            '<c:valAx><c:axId val="2"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx></c:plotArea>',
        )
        self.assertFalse(self.check(unbound, "word_chart_gridlines_shown", chart_index=1, axis="value", gridlines="major", expected_shown=True))
        bound = self.drawn(chart_drawing("rId1"), bound_plot(value_axis="<c:majorGridlines/>CROSS"))
        self.assertTrue(self.check(bound, "word_chart_gridlines_shown", chart_index=1, axis="value", gridlines="major", expected_shown=True))

    def test_a_logarithmic_scale_needs_a_step_and_schema_order(self) -> None:
        def scale(scaling: str, unit: str) -> OpenXmlPackage:
            return self.drawn(chart_drawing("rId1"), bound_plot(scaling=scaling, value_axis=f'CROSS<c:majorUnit val="{unit}"/>'))

        ordered = '<c:logBase val="10"/><c:orientation val="minMax"/><c:max val="100"/><c:min val="1"/>'
        self.assertTrue(self.check(scale(ordered, "10"), "word_chart_value_axis_scale", chart_index=1, expected_minimum=1, expected_maximum=100, expected_log_base=10, expected_major_unit=10))
        self.assertFalse(self.check(scale(ordered, "1"), "word_chart_value_axis_scale", chart_index=1, expected_log_base=10, expected_major_unit=1))
        self.assertFalse(self.check(scale(ordered, "0"), "word_chart_value_axis_scale", chart_index=1, expected_log_base=10, expected_major_unit=0))
        swapped = '<c:min val="1"/><c:max val="100"/><c:logBase val="10"/>'
        self.assertFalse(self.check(scale(swapped, "10"), "word_chart_value_axis_scale", chart_index=1, expected_maximum=100))
        self.assertFalse(self.check(scale('<c:logBase val="1"/>', "10"), "word_chart_value_axis_scale", chart_index=1, expected_log_base=1))
        self.assertTrue(self.check(scale('<c:orientation val="minMax"/><c:max val="40"/><c:min val="0"/>', "1"), "word_chart_value_axis_scale", chart_index=1, expected_major_unit=1))

    def test_a_legend_placed_by_its_manual_layout_sits_where_the_layout_puts_it(self) -> None:
        def legend(xml: str) -> OpenXmlPackage:
            return self.drawn(chart_drawing("rId1"), bound_plot() + f"<c:legend>{xml}</c:legend>")

        corner = legend(
            '<c:legendPos val="r"/><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
            '<c:x val="0.8406875"/><c:y val="0"/><c:w val="0.159259953747109"/><c:h val="0.12168018668741"/>'
            "</c:manualLayout></c:layout>"
        )
        self.assertTrue(self.check(corner, "word_chart_legend_position", chart_index=1, expected_position="top_right"))
        self.assertFalse(self.check(corner, "word_chart_legend_position", chart_index=1, expected_position="right"))
        stated = legend('<c:legendPos val="tr"/><c:layout/>')
        self.assertTrue(self.check(stated, "word_chart_legend_position", chart_index=1, expected_position="top_right"))
        moved = legend(
            '<c:legendPos val="b"/><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
            '<c:x val="0.02"/><c:y val="0.4"/><c:w val="0.2"/><c:h val="0.2"/></c:manualLayout></c:layout>'
        )
        self.assertFalse(self.check(moved, "word_chart_legend_position", chart_index=1, expected_position="bottom"))
        self.assertTrue(self.check(moved, "word_chart_legend_position", chart_index=1, expected_position="left"))


class ChartContractAndMigrationTests(unittest.TestCase):
    def test_contracts_match_registration_and_are_focused(self) -> None:
        contracts = {
            item.name: item
            for item in load_rule_contract_catalog().list("Word")
            if item.implementation.source_file.endswith("/word_rules/chart.py")
        }
        self.assertEqual(set(contracts), {item.name for item in chart.RULE_SPECS})
        self.assertEqual(len(contracts), 15)
        for contract in contracts.values():
            self.assertLessEqual(len(contract.params_schema["properties"]), 5)
            self.assertIn("chart_index", contract.params_schema["required"])
            schema_text = json.dumps(dict(contract.params_schema))
            self.assertNotIn("token", schema_text)
            self.assertNotIn("base64", schema_text)

        scale = contracts["word_chart_value_axis_scale"].params_schema
        self.assertTrue(list(Draft202012Validator(scale).iter_errors({})))
        self.assertFalse(
            list(
                Draft202012Validator(scale).iter_errors(
                    {"chart_index": 1, "expected_maximum": 100}
                )
            )
        )

    def test_contract_fragments_follow_catalog_schema(self) -> None:
        root = Path(__file__).resolve().parents[2]
        schema = json.loads(
            (root / "taskgen/core/rule_contracts/catalog.schema.json").read_text()
        )
        validator = Draft202012Validator(schema)
        for path in sorted(
            (root / "taskgen/core/rule_contracts/contracts/word").glob(
                "chart_*.json"
            )
        ):
            with self.subTest(path=path.name):
                self.assertEqual(
                    list(validator.iter_errors(json.loads(path.read_text()))),
                    [],
                )

CHART_THEME = (
    f'<a:theme xmlns:a="{A}" name="Office"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"


def colored_series(name: str, properties: str = "", points: str = "", count: int = 3) -> str:
    values = "".join(f'<c:pt idx="{index}"><c:v>{index + 1}</c:v></c:pt>' for index in range(count))
    return (
        f'<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>'
        f'<c:ptCount val="1"/><c:pt idx="0"><c:v>{name}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        f"{properties}{points}<c:val><c:numRef><c:numCache><c:ptCount val=\"{count}\"/>{values}"
        "</c:numCache></c:numRef></c:val></c:ser>"
    )


def colored_chart(plot: str, *series: str, vary: str = "0") -> str:
    return (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:{plot}>'
        f'<c:varyColors val="{vary}"/>{"".join(series)}<c:axId val="1"/><c:axId val="2"/>'
        f"</c:{plot}></c:plotArea></c:chart></c:chartSpace>"
    )


class ChartSeriesColorTests(WordChartRuleCase):
    """word_chart_series_color: the colour of a series or of one data point."""

    def chart_document(self, chart_xml: str, app: str = "") -> OpenXmlPackage:
        """One drawn chart in a document whose theme it is painted with; ``app`` is its ``docProps/app.xml``."""
        self._count += 1
        path = Path(self._temporary.name) / f"colored-{self._count}.docx"
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f'<w:document xmlns:w="{W}" xmlns:r="{R}" xmlns:a="{A}" xmlns:c="{C}" xmlns:wp="{WP}">'
                f"<w:body>{chart_drawing('rId1')}</w:body></w:document>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                f'<Relationships xmlns="{PACKAGE_REL}">'
                f'<Relationship Id="rId1" Type="{CHART_REL}" Target="charts/chart1.xml"/>'
                f'<Relationship Id="rIdTheme" Type="{THEME_REL}" Target="theme/theme1.xml"/></Relationships>',
            )
            archive.writestr("word/charts/chart1.xml", chart_xml)
            archive.writestr("word/theme/theme1.xml", CHART_THEME)
            if app:
                archive.writestr("docProps/app.xml", app)
        return OpenXmlPackage(path)

    def color(self, doc: OpenXmlPackage, expected: str, **params: object) -> bool:
        return self.check(doc, "word_chart_series_color", chart_index=1, expected_color=expected, **params)

    def test_a_series_fill_and_line_are_read_apart(self) -> None:
        fill = (
            '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
            '<a:ln><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln></c:spPr>'
        )
        doc = self.chart_document(
            colored_chart("barChart", colored_series("销售额", fill), colored_series("成本"))
        )
        self.assertTrue(self.color(doc, "FF0000", series_name="销售额"))
        self.assertTrue(self.color(doc, "red", series_name="销售额", color_part="fill"))
        self.assertTrue(self.color(doc, "00B050", series_name="销售额", color_part="line"))
        self.assertFalse(self.color(doc, "00B050", series_name="销售额"))
        self.assertFalse(self.color(doc, "4472C4", series_name="成本"))
        self.assertFalse(self.color(doc, "FF0000", series_name="利润"))

    def test_theme_colours_and_luminance_steps_resolve(self) -> None:
        themed = (
            '<c:spPr><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>'
            "</a:solidFill></c:spPr>"
        )
        doc = self.chart_document(colored_chart("barChart", colored_series("销售额", themed)))
        self.assertTrue(self.color(doc, "C55A11", series_name="销售额"))
        self.assertFalse(self.color(doc, "ED7D31", series_name="销售额"))

    def test_a_data_point_overrides_its_series_unless_colours_vary(self) -> None:
        point = (
            '<c:dPt><c:idx val="1"/><c:bubble3D val="0"/>'
            '<c:spPr><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></c:spPr></c:dPt>'
        )
        series_fill = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>'
        bars = self.chart_document(colored_chart("barChart", colored_series("销售额", series_fill, point)))
        self.assertTrue(self.color(bars, "FFC000", series_name="销售额", point_index=2))
        self.assertTrue(self.color(bars, "4472C4", series_name="销售额", point_index=1))
        self.assertFalse(self.color(bars, "4472C4", series_name="销售额", point_index=4))
        pie = self.chart_document(colored_chart("pieChart", colored_series("份额", series_fill, point), vary="1"))
        self.assertTrue(self.color(pie, "FFC000", series_name="份额", point_index=2))
        self.assertFalse(self.color(pie, "4472C4", series_name="份额", point_index=1))
        spec = next(item for item in chart.RULE_SPECS if item.name == "word_chart_series_color")
        rule = RuleDefinition("r", {"chart_index": 1, "series_name": "份额", "point_index": 3}, id="t", error_message="t")
        self.assertTrue(spec.target(pie, rule))
        rule = RuleDefinition("r", {"chart_index": 1, "series_name": "份额", "point_index": 4}, id="t", error_message="t")
        self.assertFalse(spec.target(pie, rule))

    def test_colours_varied_by_a_switch_without_a_value_cannot_be_told_in_word_2007(self) -> None:
        """Left out, c:varyColors is off as both read it; written without a value it is on
        by the schema, which LibreOffice follows except in a document claiming Word 2007."""
        series_fill = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>'
        for vary, app, answer in (
            ("", "", True),
            ("<c:varyColors/>", "", False),
            ("<c:varyColors/>", OFFICE_2007_APP, False),
        ):
            pie = colored_chart("pieChart", colored_series("份额", series_fill), vary="0").replace(
                '<c:varyColors val="0"/>', vary
            )
            doc = self.chart_document(pie, app)
            with self.subTest(vary=vary, app=app):
                self.assertIs(self.color(doc, "4472C4", series_name="份额", point_index=1), answer)

    def test_a_line_series_shows_its_colour_in_its_line(self) -> None:
        red_line = '<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'
        red_fill = '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>'
        for plot in ("lineChart", "line3DChart", "stockChart", "scatterChart", "radarChart"):
            with self.subTest(plot=plot):
                lined = self.chart_document(colored_chart(plot, colored_series("销量", red_line)))
                self.assertTrue(self.color(lined, "FF0000", series_name="销量"))
                self.assertTrue(self.color(lined, "FF0000", series_name="销量", color_part="line"))
                self.assertFalse(self.color(lined, "FF0000", series_name="销量", color_part="fill"))
                filled = self.chart_document(colored_chart(plot, colored_series("销量", red_fill)))
                self.assertFalse(self.color(filled, "FF0000", series_name="销量"))
        radar = colored_chart("radarChart", colored_series("销量", red_fill)).replace(
            "<c:radarChart>", '<c:radarChart><c:radarStyle val="filled"/>'
        )
        self.assertTrue(self.color(self.chart_document(radar), "FF0000", series_name="销量"))

    def test_the_whole_series_colour_is_every_point_s(self) -> None:
        red = '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>'

        def points(*colors: str) -> str:
            return "".join(
                f'<c:dPt><c:idx val="{index}"/><c:bubble3D val="0"/>'
                f'<c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></c:spPr></c:dPt>'
                for index, color in enumerate(colors)
            )

        overridden = self.chart_document(
            colored_chart("pieChart", colored_series("份额", red, points("00B050", "0000FF", "FFC000")), vary="1")
        )
        self.assertFalse(self.color(overridden, "FF0000", series_name="份额"))
        varied = self.chart_document(colored_chart("pieChart", colored_series("份额", red), vary="1"))
        self.assertFalse(self.color(varied, "FF0000", series_name="份额"))
        all_red = self.chart_document(
            colored_chart("pieChart", colored_series("份额", "", points("FF0000", "FF0000", "FF0000")), vary="1")
        )
        self.assertTrue(self.color(all_red, "FF0000", series_name="份额"))
        bars = self.chart_document(colored_chart("barChart", colored_series("销量", "", points("FF0000", "FF0000", "FF0000"))))
        self.assertTrue(self.color(bars, "FF0000", series_name="销量"))
        one_off = self.chart_document(colored_chart("barChart", colored_series("销量", red, points("FF0000", "00B050"))))
        self.assertFalse(self.color(one_off, "FF0000", series_name="销量"))
        self.assertTrue(self.color(one_off, "FF0000", series_name="销量", point_index=3))
        # A series with no values draws nothing, so it shows no colour to ask about.
        empty = self.chart_document(colored_chart("barChart", colored_series("销量", red, count=0)))
        self.assertFalse(self.color(empty, "FF0000", series_name="销量"))

    def test_a_scatter_series_without_a_line_shows_its_marker_colour(self) -> None:
        no_line = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>"
        red_marker = (
            '<c:marker><c:symbol val="circle"/>'
            '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:marker>'
        )
        markers_only = self.chart_document(
            colored_chart("scatterChart", colored_series("销量", no_line + red_marker))
        )
        self.assertTrue(self.color(markers_only, "FF0000", series_name="销量"))
        self.assertTrue(self.color(markers_only, "FF0000", series_name="销量", color_part="line"))
        self.assertFalse(self.color(markers_only, "00B050", series_name="销量"))
        # A line that states its own solid colour still wins over the marker.
        green_line_red_marker = (
            '<c:spPr><a:ln><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln></c:spPr>' + red_marker
        )
        lined = self.chart_document(
            colored_chart("scatterChart", colored_series("销量", green_line_red_marker))
        )
        self.assertTrue(self.color(lined, "00B050", series_name="销量"))
        self.assertFalse(self.color(lined, "FF0000", series_name="销量"))


def axis_title(text: str) -> str:
    return f"<c:title><c:tx><c:rich><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx></c:title>"


SCATTER_CHART = f"""<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea>
<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>
<c:xVal><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:xVal>
<c:yVal><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:yVal></c:ser>
<c:axId val="1"/><c:axId val="2"/></c:scatterChart>
<c:valAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/><c:max val="100"/></c:scaling><c:axPos val="b"/>
<c:majorGridlines/>{axis_title("Time")}<c:crossAx val="2"/></c:valAx>
<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/>{axis_title("Amount")}
<c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"""


class ScatterAxisAndRevisionTests(WordChartRuleCase):
    """A scatter chart's X value axis is its category axis; a tracked-deleted chart is not drawn."""

    def test_scatter_x_axis_is_the_category_axis(self) -> None:
        doc = self.document(chart_drawing("rId1"), {"chart1.xml": SCATTER_CHART}, {"rId1": "chart1.xml"})
        self.assertTrue(self.check(doc, "word_chart_axis_title_text", chart_index=1, axis="category", expected_text="Time"))
        self.assertTrue(self.check(doc, "word_chart_axis_title_text", chart_index=1, axis="value", expected_text="Amount"))
        self.assertFalse(self.check(doc, "word_chart_axis_title_text", chart_index=1, axis="value", expected_text="Time"))
        self.assertTrue(
            self.check(doc, "word_chart_gridlines_shown", chart_index=1, axis="category", gridlines="major", expected_shown=True)
        )
        self.assertFalse(
            self.check(doc, "word_chart_gridlines_shown", chart_index=1, axis="category", gridlines="major", expected_shown=False)
        )
        self.assertFalse(self.check(doc, "word_chart_value_axis_scale", chart_index=1, expected_maximum=100))

    def test_a_tracked_deleted_chart_is_not_selected(self) -> None:
        body = (
            '<w:p><w:del w:id="1" w:author="x"><w:r><w:drawing><wp:inline>'
            + chart_graphic("rId1")
            + "</wp:inline></w:drawing></w:r></w:del></w:p>"
        )
        doc = self.document(body, {"chart1.xml": SCATTER_CHART}, {"rId1": "chart1.xml"})
        self.assertFalse(self.check(doc, "word_chart_type", chart_index=1, expected_type="scatter"))
        shown = self.document(chart_drawing("rId1"), {"chart1.xml": SCATTER_CHART}, {"rId1": "chart1.xml"})
        self.assertTrue(self.check(shown, "word_chart_type", chart_index=1, expected_type="scatter"))


def filtered_chart(filtered: str) -> str:
    """A pie chart drawing one series, with ``filtered`` in its plot's extension list."""
    return f"""<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:pieChart>
<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Shown</c:v></c:pt></c:strCache></c:strRef></c:tx>
<c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:cat>
<c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:extLst><c:ext uri="{{02D57815-91ED-43cb-92C2-25804820EDAC}}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">{filtered}</c:ext></c:extLst>
</c:pieChart></c:plotArea></c:chart></c:chartSpace>"""


HIDDEN_SERIES = (
    "<c15:filteredPieSeries><c15:ser><c:idx val=\"1\"/><c:order val=\"1\"/>"
    "<c:tx><c:strRef><c:strCache><c:pt idx=\"0\"><c:v>Hidden</c:v></c:pt></c:strCache></c:strRef></c:tx>"
    "<c:explosion val=\"30\"/>"
    "<c:cat><c:strRef><c:strCache><c:pt idx=\"0\"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>"
    "<c:val><c:numRef><c:numCache><c:pt idx=\"0\"><c:v>99</c:v></c:pt></c:numCache></c:numRef></c:val>"
    "</c15:ser></c15:filteredPieSeries>"
)


class FilteredSeriesAndGridlineTests(WordChartRuleCase):
    """A series a chart filter hides is not read; ``all`` gridlines are both kinds."""

    def test_a_filtered_series_is_not_read(self) -> None:
        doc = self.document(chart_drawing("rId1"), {"chart1.xml": filtered_chart(HIDDEN_SERIES)}, {"rId1": "chart1.xml"})
        self.assertTrue(self.check(doc, "word_chart_values", chart_index=1, expected_values=[1]))
        self.assertTrue(self.check(doc, "word_chart_text", chart_index=1, expected_texts=["Shown"]))
        self.assertFalse(self.check(doc, "word_chart_values", chart_index=1, expected_values=[99]))
        self.assertFalse(self.check(doc, "word_chart_category_names", chart_index=1, expected_names=["South"]))
        self.assertFalse(self.check(doc, "word_chart_text", chart_index=1, expected_texts=["Hidden"]))

    def test_all_gridlines_are_major_and_minor(self) -> None:
        def gridlines(markup: str) -> OpenXmlPackage:
            return self.document(
                chart_drawing("rId1"), {"chart1.xml": RICH_CHART.replace("<c:crossAx val=\"1\"/>", markup + "<c:crossAx val=\"1\"/>")}, {"rId1": "chart1.xml"}
            )

        params = {"chart_index": 1, "axis": "value", "gridlines": "all"}
        major = gridlines("<c:majorGridlines/>")
        self.assertFalse(self.check(major, "word_chart_gridlines_shown", expected_shown=True, **params))
        self.assertFalse(self.check(major, "word_chart_gridlines_shown", expected_shown=False, **params))
        both = gridlines("<c:majorGridlines/><c:minorGridlines/>")
        self.assertTrue(self.check(both, "word_chart_gridlines_shown", expected_shown=True, **params))
        none = gridlines("")
        self.assertTrue(self.check(none, "word_chart_gridlines_shown", expected_shown=False, **params))

    def test_a_chart_without_the_axis_answers_neither_way(self) -> None:
        pie = self.document(chart_drawing("rId1"), {"chart1.xml": filtered_chart("")}, {"rId1": "chart1.xml"})
        for shown in (True, False):
            with self.subTest(expected_shown=shown):
                self.assertFalse(
                    self.check(pie, "word_chart_gridlines_shown", chart_index=1, axis="value", gridlines="major", expected_shown=shown)
                )


class LibreOfficeChartDefaultTests(WordChartRuleCase):
    """What an untouched chart shows, read as LibreOffice writes it on save."""

    single_chart = ChartEffectTests.single_chart


    def title(self, doc: OpenXmlPackage, shown: bool) -> bool:
        return self.check(doc, "word_chart_title_shown", chart_index=1, expected_shown=shown)

    def test_an_unstated_auto_title_switch_is_read_by_the_writer(self) -> None:
        plot = '<c:plotArea><c:barChart><c:barDir val="col"/>' + series(0) + "</c:barChart></c:plotArea>"
        unstated = self.single_chart(plot)
        self.assertFalse(self.title(unstated, True))
        self.assertFalse(self.title(unstated, False))
        self.assertFalse(chart.chart_title_state_known(unstated, RuleDefinition("t", {"chart_index": 1}, id="t", error_message="t")))
        office_2007 = self.single_chart(plot, OFFICE_2007_APP)
        self.assertTrue(self.title(office_2007, True))
        self.assertTrue(chart.chart_title_state_known(office_2007, RuleDefinition("t", {"chart_index": 1}, id="t", error_message="t")))
        deleted = self.single_chart('<c:autoTitleDeleted val="1"/>' + plot)
        self.assertTrue(self.title(deleted, False))

    def test_a_label_task_needs_a_seed_stating_the_flag(self) -> None:
        def known(doc: OpenXmlPackage, content: str) -> bool:
            params = {"chart_index": 1, "content": content, "expected_shown": True}
            return chart.chart_label_content_known(doc, RuleDefinition("t", params, id="t", error_message="t"))

        omitted = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/>'
            + series(0, labels="<c:dLbls><c:showVal val=\"1\"/></c:dLbls>")
            + "</c:barChart></c:plotArea>"
        )
        self.assertTrue(known(omitted, "value"))
        self.assertFalse(known(omitted, "category_name"))
        stated = self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/>' + series(0, labels=label_flags("1")) + "</c:barChart></c:plotArea>"
        )
        self.assertTrue(known(stated, "category_name"))
        spec = next(item for item in chart.RULE_SPECS if item.name == "word_chart_data_label_content")
        self.assertIs(spec.target, chart.chart_label_content_known)

    def cached(self, categories: str, values: str) -> OpenXmlPackage:
        return self.single_chart(
            '<c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>'
            f"<c:cat>{categories}</c:cat><c:val><c:numRef><c:numCache>{values}</c:numCache></c:numRef></c:val>"
            "</c:ser></c:barChart></c:plotArea>"
        )

    def test_cached_points_are_placed_by_their_index(self) -> None:
        names = '<c:strRef><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef>'
        blank = '<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt>'
        doc = self.cached(names, blank)
        self.assertFalse(self.check(doc, "word_chart_values", chart_index=1, expected_values=[10, 30]))
        full = self.cached(names, blank.replace('<c:pt idx="2">', '<c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2">'))
        self.assertTrue(self.check(full, "word_chart_values", chart_index=1, expected_values=[10, 20, 30]))

    def test_a_multi_level_category_cache_is_read_by_level(self) -> None:
        levels = (
            '<c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="3"/>'
            '<c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:lvl>'
            '<c:lvl><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="2"><c:v>2026</c:v></c:pt></c:lvl>'
            "</c:multiLvlStrCache></c:multiLvlStrRef>"
        )
        doc = self.cached(levels, '<c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt>')
        self.assertTrue(self.check(doc, "word_chart_category_names", chart_index=1, expected_names=["Q1", "Q2", "Q3"]))
        self.assertFalse(self.check(doc, "word_chart_category_names", chart_index=1, expected_names=["2025", "2026"]))

    def test_the_axis_shows_the_first_series_categories(self) -> None:
        # Word and LibreOffice label the category axis from the first series a
        # plot draws; a later series' cache is not shown.
        def categories(*names: str) -> str:
            points = "".join(f'<c:pt idx="{index}"><c:v>{name}</c:v></c:pt>' for index, name in enumerate(names))
            return f'<c:cat><c:strRef><c:strCache><c:ptCount val="{len(names)}"/>{points}</c:strCache></c:strRef></c:cat>'

        def two_series(first: str, second: str) -> OpenXmlPackage:
            values = '<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>'
            return self.single_chart(
                '<c:plotArea><c:barChart><c:barDir val="col"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>{first}{values}</c:ser>'
                f'<c:ser><c:idx val="1"/><c:order val="1"/>{second}{values}</c:ser>'
                "</c:barChart></c:plotArea>"
            )

        params = {"chart_index": 1, "expected_names": ["Q1", "Q2"]}
        second_only = two_series(categories("North", "South"), categories("Q1", "Q2"))
        self.assertFalse(self.check(second_only, "word_chart_category_names", **params))
        first_only = two_series(categories("Q1", "Q2"), categories("North", "South"))
        self.assertTrue(self.check(first_only, "word_chart_category_names", **params))
        both = two_series(categories("Q1", "Q2"), categories("Q1", "Q2"))
        self.assertTrue(self.check(both, "word_chart_category_names", **params))


CELL_TITLE = (
    '<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/>'
    '<c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/></c:title>'
)
"""A chart or axis title read from a cell, as Word writes it."""


class ShownTitleAndGridlineTests(WordChartRuleCase):
    """Titles are the text they show and gridlines count only when they are drawn."""

    def single_chart(self, chart_xml: str) -> OpenXmlPackage:
        return self.document(
            chart_drawing("rId1"),
            {"chart1.xml": f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart>{chart_xml}</c:chart></c:chartSpace>'},
            {"rId1": "chart1.xml"},
        )

    def test_a_title_read_from_a_cell_shows_the_cell_text(self) -> None:
        axis = self.single_chart(bound_plot(category_axis=CELL_TITLE.format("Region")))
        self.assertTrue(self.check(axis, "word_chart_axis_title_text", chart_index=1, axis="category", expected_text="Region"))
        self.assertFalse(self.check(axis, "word_chart_axis_title_text", chart_index=1, axis="category", expected_text="Sheet1!$A$1Region"))
        titled = self.single_chart(CELL_TITLE.format("Sales") + bound_plot())
        self.assertTrue(self.check(titled, "word_chart_title_text", chart_index=1, expected_text="Sales"))
        self.assertFalse(self.check(titled, "word_chart_title_text", chart_index=1, expected_text="Sheet1"))

    def test_a_title_stating_no_text_shows_the_one_series_name(self) -> None:
        one = self.single_chart('<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>' + bound_plot())
        self.assertTrue(self.check(one, "word_chart_title_text", chart_index=1, expected_text="Series 0"))
        automatic = self.single_chart('<c:autoTitleDeleted val="0"/>' + bound_plot())
        self.assertTrue(self.check(automatic, "word_chart_title_text", chart_index=1, expected_text="Series 0"))
        deleted = self.single_chart('<c:autoTitleDeleted val="1"/>' + bound_plot())
        self.assertFalse(self.check(deleted, "word_chart_title_text", chart_index=1, expected_text="Series 0"))
        two = self.single_chart(
            '<c:title><c:overlay val="0"/></c:title><c:plotArea><c:barChart><c:barDir val="col"/>'
            + series(0) + series(1) + "</c:barChart></c:plotArea>"
        )
        self.assertFalse(self.check(two, "word_chart_title_text", chart_index=1, expected_text="Series 0"))

    def test_a_title_keeping_extra_wording_is_the_whole_title_only_under_contains(self) -> None:
        titled = self.single_chart(
            "<c:title><c:tx><c:rich><a:p><a:r><a:t>Monthly Sales (draft)</a:t></a:r></a:p></c:rich></c:tx></c:title>"
            "<c:autoTitleDeleted val=\"0\"/>" + bound_plot()
        )
        # equals (the default) wants the whole title, so extra wording fails it.
        self.assertFalse(self.check(titled, "word_chart_title_text", chart_index=1, expected_text="Monthly Sales"))
        self.assertTrue(
            self.check(titled, "word_chart_title_text", chart_index=1, expected_text="Monthly Sales (draft)")
        )
        # contains asks only for the text within it.
        self.assertTrue(
            self.check(
                titled, "word_chart_title_text", chart_index=1, expected_text="Monthly Sales", comparison="contains"
            )
        )

    def test_gridlines_without_a_painted_line_are_not_shown(self) -> None:
        params = {"chart_index": 1, "axis": "value", "gridlines": "major"}
        for line in ("<a:noFill/>", '<a:solidFill><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:solidFill>'):
            with self.subTest(line=line):
                hidden = self.single_chart(bound_plot(value_axis=f"<c:majorGridlines><c:spPr><a:ln>{line}</a:ln></c:spPr></c:majorGridlines>CROSS"))
                self.assertFalse(self.check(hidden, "word_chart_gridlines_shown", expected_shown=True, **params))
                self.assertTrue(self.check(hidden, "word_chart_gridlines_shown", expected_shown=False, **params))
        styled = self.single_chart(bound_plot(value_axis='<c:majorGridlines><c:spPr><a:ln w="9525"/></c:spPr></c:majorGridlines>CROSS'))
        self.assertTrue(self.check(styled, "word_chart_gridlines_shown", expected_shown=True, **params))


def named_chart_drawing(relation_id: str, name: str) -> str:
    return (
        f'<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="{name}"/>{chart_graphic(relation_id)}'
        "</wp:inline></w:drawing></w:r></w:p>"
    )


def furnished_chart(furnished: bool) -> str:
    """A one-series column chart with, or without, a title, legend, gridlines and value labels."""
    title = '<c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>' if furnished else ""
    flag = "1" if furnished else "0"
    gridlines = "<c:majorGridlines/>" if furnished else ""
    legend = '<c:legend><c:legendPos val="r"/></c:legend>' if furnished else ""
    return (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart>{title}<c:autoTitleDeleted val="1"/><c:plotArea>'
        '<c:barChart><c:barDir val="col"/>'
        f'<c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:showVal val="{flag}"/></c:dLbls>'
        '<c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
        '<c:axId val="1"/><c:axId val="2"/></c:barChart>'
        f'<c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/>{gridlines}</c:valAx>'
        f"</c:plotArea>{legend}</c:chart></c:chartSpace>"
    )


NEGATIONS = (
    ("word_chart_title_shown", {"expected_shown": False}),
    ("word_chart_legend_shown", {"expected_shown": False}),
    ("word_chart_gridlines_shown", {"axis": "value", "gridlines": "major", "expected_shown": False}),
    ("word_chart_data_label_content", {"content": "value", "expected_shown": False}),
    ("word_chart_marker_presence", {"expected_present": False}),
)
"""Each chart rule with a negated assertion, and its parameters asking for nothing shown."""


class SeedChartIdentityTests(WordChartRuleCase):
    """A negation is asked of the seed's chart: deleting an earlier chart moves the next one onto the index."""

    def charts(self, *drawn: tuple[str, bool]) -> OpenXmlPackage:
        """A document drawing one chart per (drawing name, furnished) pair, in order."""
        return self.document(
            "".join(named_chart_drawing(f"rId{index}", name) for index, (name, _furnished) in enumerate(drawn, 1)),
            {f"chart{index}.xml": furnished_chart(furnished) for index, (_name, furnished) in enumerate(drawn, 1)},
            {f"rId{index}": f"chart{index}.xml" for index in range(1, len(drawn) + 1)},
        )

    def test_deleting_the_chart_does_not_meet_a_negation(self) -> None:
        seed = self.charts(("Chart 1", True), ("Chart 2", False))
        deleted = self.charts(("Chart 2", False))
        cleared = self.charts(("Chart 1", False), ("Chart 2", False))
        later_deleted = self.charts(("Chart 1", False))
        for name, params in NEGATIONS:
            with self.subTest(rule=name):
                if name != "word_chart_marker_presence":  # a column chart draws no markers
                    self.assertFalse(self.check(seed, name, chart_index=1, **params))
                self.assertFalse(self.check_against(seed, deleted, name, chart_index=1, **params))
                # The chart moved onto the index does show nothing: only its identity fails it.
                self.assertTrue(self.check(deleted, name, chart_index=1, **params))
                self.assertTrue(self.check_against(seed, cleared, name, chart_index=1, **params))
                self.assertTrue(self.check_against(seed, later_deleted, name, chart_index=1, **params))
                # Without the seed the chart at the index cannot be told to be the seed's.
                self.assertFalse(self.check_against(None, cleared, name, chart_index=1, **params))
        # A positive assertion needs no seed.
        self.assertTrue(self.check_against(None, seed, "word_chart_legend_shown", chart_index=1, expected_shown=True))

    def test_charts_their_names_cannot_tell_apart_are_kept_by_count(self) -> None:
        params = {"chart_index": 1, "expected_shown": False}
        for names in (("", ""), ("Chart", "Chart")):
            with self.subTest(names=names):
                seed = self.charts((names[0], True), (names[1], False))
                deleted = self.charts((names[1], False))
                self.assertFalse(self.check_against(seed, deleted, "word_chart_legend_shown", **params))
                cleared = self.charts((names[0], False), (names[1], False))
                self.assertTrue(self.check_against(seed, cleared, "word_chart_legend_shown", **params))
        # An index past the seed's charts names a chart the task adds.
        seed = self.charts(("Chart 1", True))
        added = self.charts(("Chart 1", True), ("Chart 2", False))
        self.assertTrue(self.check_against(seed, added, "word_chart_legend_shown", chart_index=2, expected_shown=False))

    def test_a_chart_in_a_group_is_named_by_its_frame(self) -> None:
        frame = (
            '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Group 1"/><a:graphic><a:graphicData>'
            '<wpg:wgp><wpg:graphicFrame><wpg:cNvPr id="2" name="Sales chart"/>'
            f"{chart_graphic('rId1')}</wpg:graphicFrame></wpg:wgp></a:graphicData></a:graphic>"
            "</wp:inline></w:drawing></w:r></w:p>"
        )
        doc = self.document(frame, {"chart1.xml": furnished_chart(False)}, {"rId1": "chart1.xml"})
        self.assertEqual(chart.chart_drawings(doc), [("word/charts/chart1.xml", "Sales chart")])



class ChartCopyDecoyTests(WordChartRuleCase):
    """A chart the submission adds before the seed's does not answer for it."""

    def score(self, seed: OpenXmlPackage, doc: OpenXmlPackage, name: str, **params: object) -> bool:
        rule = RuleDefinition(name, params, id="test", error_message="test")
        context = ScoreContext(self._temporary.name, {}, seed=Path(seed.filename).read_bytes())
        return evaluate_rule("Word", doc, rule, context).passed

    def drawn(self, *charts: tuple[str, int]) -> OpenXmlPackage:
        """A document drawing each ``(chart XML, size in EMUs)`` in order, then a closing paragraph."""
        body = "".join(
            f'<w:p><w:r><w:drawing><wp:inline><wp:extent cx="{size}" cy="{size}"/><wp:docPr id="{index}" name="Chart {index}"/>'
            f"{chart_graphic(f'rId{index}')}</wp:inline></w:drawing></w:r></w:p>"
            for index, (_xml, size) in enumerate(charts, start=1)
        )
        return self.document(
            body + "<w:p><w:r><w:t>Closing</w:t></w:r></w:p>",
            {f"chart{index}.xml": xml for index, (xml, _size) in enumerate(charts, start=1)},
            {f"rId{index}": f"chart{index}.xml" for index in range(1, len(charts) + 1)},
        )

    def test_a_chart_copied_before_the_seeds_answers_neither_way(self) -> None:
        bar = RICH_CHART.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
        seed = self.drawn((RICH_CHART, 5400000))
        params = {"chart_index": 1, "expected_type": "bar"}
        # A copy of the seed's chart drawn 1.5 mm square before it, plotted as asked.
        speck = self.drawn((bar, 54000), (RICH_CHART, 5400000))
        self.assertFalse(self.score(seed, speck, "word_chart_type", **params))
        # Another chart of other data, too.
        other = self.drawn((MINIMUM_ONLY_CHART, 54000), (RICH_CHART, 5400000))
        self.assertFalse(self.score(seed, other, "word_chart_type", **params))
        self.assertTrue(self.score(seed, self.drawn((bar, 5400000)), "word_chart_type", **params))
        # A chart added after the seed's leaves the index on it; one past the seed's charts is the task's.
        appended = self.drawn((bar, 5400000), (MINIMUM_ONLY_CHART, 3600000))
        self.assertTrue(self.score(seed, appended, "word_chart_type", **params))
        self.assertTrue(self.score(seed, appended, "word_chart_type", chart_index=2, expected_type="bar"))
        self.assertFalse(self.score(seed, seed, "word_chart_type", **params))

    def test_text_the_seeds_chart_keeps_unseen_does_not_make_it_another(self) -> None:
        bar = RICH_CHART.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
        seed = self.drawn((RICH_CHART, 5400000))
        junk = "".join(f"<c:v>unseen filler {index}</c:v>" for index in range(40))
        padded = RICH_CHART.replace(
            "</c:strCache></c:strRef></c:cat>",
            f'</c:strCache><c:extLst><c:ext uri="{{00000000-0000-0000-0000-000000000003}}">{junk}</c:ext></c:extLst></c:strRef></c:cat>',
            1,
        )
        self.assertNotEqual(padded, RICH_CHART)
        decoy = self.drawn((bar, 54000), (padded, 5400000))
        self.assertFalse(self.score(seed, decoy, "word_chart_type", chart_index=1, expected_type="bar"))

if __name__ == "__main__":
    unittest.main()
