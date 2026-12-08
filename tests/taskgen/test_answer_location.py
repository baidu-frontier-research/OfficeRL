"""On a real document, a computed answer's goal must say where the answer goes: by address, by the file's own label, or by
editing cells the file already fills."""

from __future__ import annotations

from types import SimpleNamespace

import pytest

openpyxl = pytest.importorskip("openpyxl")

from taskgen.real_doc.answer_location import address_cells, answer_location_findings, mentioned_rectangles  # noqa: E402


@pytest.fixture
def workbook(tmp_path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Runs"
    sheet["A1"], sheet["B1"], sheet["C1"] = "Run", "Route Tag", "Distance"
    for row in range(2, 7):
        sheet[f"A{row}"], sheet[f"C{row}"] = f"R{row}", row * 10
    sheet["A9"] = "Step 9: send this form to support"
    path = tmp_path / "runs.xlsx"
    book.save(path)
    return path


def _spec(goal, addresses, rule="excel_answer_row_calc", sheet="Runs"):
    params = {"addresses": addresses, **({"sheet": sheet} if sheet else {})}
    scored_rule = SimpleNamespace(rule_name=rule, params=params, rule_id="goal-1/rule:1")
    return SimpleNamespace(goals=[SimpleNamespace(instruction_clause=goal, rules=[scored_rule])])


@pytest.mark.parametrize(
    "goal, addresses",
    [
        ("Fill Route Tag for every run with its distance band.", "B2:B6"),  # the file labels the answer column
        ("List the three longest runs in D11:D13.", "D11:D13"),  # the goal names the cells
        ("Starting at D11, list the three longest runs downward.", "D11:D13"),  # or the first of them
        ("In column D, rows 11 through 13, list the three longest runs.", "D11:D13"),
        ("Double every distance in place.", "C2:C6"),  # the answer edits cells the file fills
    ],
)
def test_an_answer_whose_place_is_fixed_is_no_finding(workbook, goal, addresses):
    assert answer_location_findings(_spec(goal, addresses), workbook) == []


def test_an_answer_left_to_the_unused_area_is_a_finding_naming_its_cells(workbook):
    [finding] = answer_location_findings(
        _spec("In the unused area below the Step 9 instruction, list the three longest runs.", "B11:B13"), workbook
    )
    assert "B11:B13" in finding["problem"] and "scores 0" in finding["problem"]


def test_a_heading_far_above_does_not_place_an_answer_and_other_rules_are_not_read(workbook):
    # Route Tag heads column B, but B11 sits below an empty gap: the heading says which column, not where in it.
    assert answer_location_findings(_spec("Fill Route Tag below the runs.", "B11:B13", sheet=None), workbook)
    assert answer_location_findings(_spec("Somewhere, a font.", "B11:B13", rule="excel_cell_font_bold"), workbook) == []


def test_addresses_and_prose_references_are_read_as_cells():
    assert address_cells("U69:U71|$W$2") == [(21, 69), (21, 70), (21, 71), (23, 2)]
    assert mentioned_rectangles("put them in E266 to F270, then in H2") == [(5, 266, 6, 270), (8, 2, 8, 2)]
