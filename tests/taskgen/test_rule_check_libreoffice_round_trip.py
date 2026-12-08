"""A task is verified on its artifacts as LibreOffice saves them, the file training scores."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import openpyxl
import pytest

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.workflow.checks import verify_rule_behavior
from taskgen.core.workflow.task_spec import FinalTaskSpec

pytestmark = pytest.mark.skipif(
    shutil.which("soffice") is None and shutil.which("libreoffice") is None,
    reason="LibreOffice is not installed",
)


def spec(file_name: str, rule_name: str, params: dict) -> FinalTaskSpec:
    return FinalTaskSpec.model_validate_json(
        json.dumps(
            {
                "title": "Report",
                "instruction": "1. Make the change.",
                "file_name": file_name,
                "goals": [
                    {
                        "goal_id": "goal-1",
                        "instruction_clause": "Make the change.",
                        "rationale": "The report needs it.",
                        "initial_state": "Unchanged.",
                        "desired_state": ["Changed."],
                        "coverage_rationale": "The change is what the goal asks.",
                        "rules": [
                            {
                                "rule_name": rule_name,
                                "params": params,
                                "error_message": "The change must be made.",
                                "evidence": {"selector": "The object.", "before": "Unchanged.", "after": "Changed."},
                                "rule_id": "goal-1/rule:1",
                            }
                        ],
                    }
                ],
            }
        )
    )


def verify(tmp_path: Path, app: str, initial: Path, task_spec: FinalTaskSpec, gold: Path | None = None) -> dict:
    return verify_rule_behavior(
        app=app,
        initial_path=initial,
        gold_path=gold,
        task_spec=task_spec,
        catalog=load_rule_contract_catalog(),
    )


def workbook(path: Path, *, bold: bool = False, page_layout: bool = False) -> Path:
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Report"
    sheet["A1"] = "Total"
    sheet["A1"].font = openpyxl.styles.Font(bold=bold)
    if page_layout:
        sheet.sheet_view.view = "pageLayout"
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    return path


def test_a_requirement_a_libreoffice_save_satisfies_is_rejected(tmp_path):
    # LibreOffice writes a paper size into every worksheet it saves.
    seed = workbook(tmp_path / "report.xlsx")
    result = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_paper_size", {"sheet": "Report", "expected_paper_size": 1}),
    )
    assert result["rules"][0]["passed"] is False
    assert result["libreoffice_round_trip"][0]["initial_passed"] is True
    assert len(result["errors"]) == 1
    assert "becomes true on the initial document when LibreOffice saves it unchanged" in result["errors"][0]["problem"]


def test_a_requirement_libreoffice_does_not_store_is_rejected(tmp_path):
    # LibreOffice saves the Page Layout view as the normal one.
    seed = workbook(tmp_path / "initial" / "report.xlsx")
    gold = workbook(tmp_path / "gold" / "report.xlsx", page_layout=True)
    result = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_sheet_view_kind", {"sheet": "Report", "expected_view": "pageLayout"}),
        gold,
    )
    assert result["rules"][0]["passed"] is True
    assert result["libreoffice_round_trip"][0]["gold_passed"] is False
    assert len(result["errors"]) == 1
    assert "holds on the gold document but not once LibreOffice saves it unchanged" in result["errors"][0]["problem"]


def test_a_change_libreoffice_keeps_verifies(tmp_path):
    seed = workbook(tmp_path / "initial" / "report.xlsx")
    gold = workbook(tmp_path / "gold" / "report.xlsx", bold=True)
    result = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_cell_font_bold", {"sheet": "Report", "addresses": "A1", "expected_bold": True}),
        gold,
    )
    assert result["errors"] == []
    assert result["libreoffice_round_trip"] == [
        {
            "rule_id": "goal-1/rule:1",
            "rule_name": "excel_cell_font_bold",
            "gold_passed": True,
            "gold_passed_reopened": True,
        }
    ]
    initial_check = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_cell_font_bold", {"sheet": "Report", "addresses": "A1", "expected_bold": True}),
    )
    assert initial_check["errors"] == []
    assert initial_check["libreoffice_round_trip"][0]["initial_passed"] is False
    assert initial_check["libreoffice_round_trip"][0]["initial_passed_reopened"] is False


def save_as_libreoffice_then(monkeypatch, rewrite_reopened) -> None:
    """Resave through LibreOffice, then apply ``rewrite_reopened`` to the second save's file only.

    The second save is the one of a file LibreOffice wrote and reopened; rewriting just it stands
    for LibreOffice reading back something other than what it wrote.
    """
    from taskgen.core.office import renderer

    real = renderer.resave_office_file_in_place

    def resave(path: Path, **kwargs):
        result = real(path, **kwargs)
        if path.parent.name.endswith("_libreoffice_reopened"):
            rewrite_reopened(path)
        return result

    monkeypatch.setattr(renderer, "resave_office_file_in_place", resave)


def set_bold(path: Path, bold: bool) -> None:
    book = openpyxl.load_workbook(path)
    book["Report"]["A1"].font = openpyxl.styles.Font(bold=bold)
    book.save(path)


def test_a_change_lost_when_libreoffice_reopens_its_own_save_is_rejected(tmp_path, monkeypatch):
    save_as_libreoffice_then(monkeypatch, lambda path: set_bold(path, False))
    seed = workbook(tmp_path / "initial" / "report.xlsx")
    gold = workbook(tmp_path / "gold" / "report.xlsx", bold=True)
    result = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_cell_font_bold", {"sheet": "Report", "addresses": "A1", "expected_bold": True}),
        gold,
    )
    row = result["libreoffice_round_trip"][0]
    assert row["gold_passed"] is True and row["gold_passed_reopened"] is False
    assert len(result["errors"]) == 1
    assert "not once that file is reopened and saved again" in result["errors"][0]["problem"]


def test_a_requirement_a_second_libreoffice_save_satisfies_is_rejected(tmp_path, monkeypatch):
    save_as_libreoffice_then(monkeypatch, lambda path: set_bold(path, True))
    seed = workbook(tmp_path / "initial" / "report.xlsx")
    result = verify(
        tmp_path,
        "Excel",
        seed,
        spec(seed.name, "excel_cell_font_bold", {"sheet": "Report", "addresses": "A1", "expected_bold": True}),
    )
    row = result["libreoffice_round_trip"][0]
    assert row["initial_passed"] is False and row["initial_passed_reopened"] is True
    assert len(result["errors"]) == 1
    assert "once LibreOffice has saved it, reopened it and saved it again" in result["errors"][0]["problem"]
