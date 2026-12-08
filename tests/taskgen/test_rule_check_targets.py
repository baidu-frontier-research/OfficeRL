"""A property rule's seed has to hold the object the task asks to change a property of."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.workflow.checks import verify_rule_behavior
from taskgen.core.workflow.task_spec import FinalTaskSpec

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
REGISTERED = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"


def workbook(path: Path, extension: str) -> Path:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets><sheet name="Report" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        archive.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{S}"><sheetData><row r="2"><c r="B2"><v>1</v></c><c r="C2"><v>3</v></c>'
            f"</row></sheetData>{extension}</worksheet>",
        )
    return path


def sparklines(uri: str) -> str:
    return (
        f'<extLst><ext xmlns:x14="{X14}" uri="{uri}"><x14:sparklineGroups xmlns:xm="{XM}">'
        "<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Report!B2:C2</xm:f>"
        "<xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"
        "</x14:sparklineGroups></ext></extLst>"
    )


def spec(rule_name: str, params: dict) -> FinalTaskSpec:
    return FinalTaskSpec.model_validate_json(
        json.dumps(
            {
                "title": "Report",
                "instruction": "1. Change the sparklines on Report to columns.",
                "file_name": "report.xlsx",
                "goals": [
                    {
                        "goal_id": "goal-1",
                        "instruction_clause": "Change the sparklines on Report to columns.",
                        "rationale": "Columns compare the two months.",
                        "initial_state": "The sparklines draw lines.",
                        "desired_state": ["The sparklines draw columns."],
                        "coverage_rationale": "The type is what the goal changes.",
                        "rules": [
                            {
                                "rule_name": rule_name,
                                "params": params,
                                "error_message": "The sparklines on Report must draw columns.",
                                "evidence": {
                                    "selector": "The Report sparklines.",
                                    "before": "Lines.",
                                    "after": "Columns.",
                                },
                                "rule_id": "goal-1/rule:1",
                            }
                        ],
                    }
                ],
            }
        )
    )


def verify(tmp_path: Path, extension: str) -> dict:
    seed = workbook(tmp_path / "report.xlsx", extension)
    return verify_rule_behavior(
        app="Excel",
        initial_path=seed,
        task_spec=spec("excel_sparkline_type", {"sheet": "Report", "expected_type": "column"}),
        catalog=load_rule_contract_catalog(),
        libreoffice_round_trip=False,
    )


def test_a_seed_with_the_sparklines_verifies(tmp_path):
    result = verify(tmp_path, sparklines(REGISTERED))
    assert result["errors"] == []
    assert result["rules"][0]["initial_target_present"] is True


def test_a_seed_without_sparklines_excel_draws_is_rejected(tmp_path):
    for index, extension in enumerate(("", sparklines("{05C60535-1F16-4fd2-B633-F4F36F0B64E9}"))):
        directory = tmp_path / str(index)
        directory.mkdir()
        result = verify(directory, extension)
        assert len(result["errors"]) == 1
        assert result["errors"][0]["problem"].startswith(
            "goal-1/rule:1: the initial document lacks the object excel_sparkline_type sets a property of"
        )
        assert result["rules"][0]["initial_target_present"] is False


def test_a_rule_that_may_create_its_object_has_no_target(tmp_path):
    seed = workbook(tmp_path / "report.xlsx", "")
    result = verify_rule_behavior(
        app="Excel",
        initial_path=seed,
        task_spec=spec("excel_sparkline_reference", {"sheet": "Report", "source_range": "B2:C2"}),
        catalog=load_rule_contract_catalog(),
        libreoffice_round_trip=False,
    )
    assert result["errors"] == []
