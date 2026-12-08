"""generation_plan.json is read back with what its schema pins: the file's format, one goal per selected rule, and only those rules."""

from __future__ import annotations

import json

import pytest

from taskgen.core.workflow.build_checks import read_plan_file
from taskgen.core.workflow.plan import plan_file_schema

RULES = ("word_text_replacement", "word_paragraph_alignment")


def goal(number, rule):
    return {
        "goal_id": f"goal-{number}",
        "goal": "Do it.",
        "rationale": "Why.",
        "initial_state": "Before.",
        "desired_state": ["After."],
        "scoring_rule_name": rule,
    }


def write(tmp_path, file_name="Memo.docx", goals=None):
    plan = {
        "content_plan": {
            "file_name": file_name,
            "title": "Memo",
            "purpose": "Inform.",
            "content_outline": ["One", "Two"],
            "required_elements": ["A", "B"],
        },
        "goals": goals if goals is not None else [goal(1, RULES[0]), goal(2, RULES[1])],
    }
    path = tmp_path / "generation_plan.json"
    path.write_text(json.dumps(plan), encoding="utf-8")
    return path


def test_a_plan_with_one_goal_per_rule_is_read_with_its_app_and_format(tmp_path):
    plan, assignments = read_plan_file(write(tmp_path), "Word", RULES)
    assert (plan.content_plan.app, plan.content_plan.file_format) == ("Word", "docx")
    assert [(item.goal_id, item.rule_name) for item in assignments] == [("goal-1", RULES[0]), ("goal-2", RULES[1])]


@pytest.mark.parametrize("file_name", ["Memo.txt", "drafts/Memo.docx", "Memo.DOCX"])
def test_a_file_name_the_schema_refuses_is_refused(tmp_path, file_name):
    with pytest.raises(ValueError, match="file_name"):
        read_plan_file(write(tmp_path, file_name=file_name), "Word", RULES)


def test_an_extra_goal_is_refused_even_when_every_rule_is_assigned(tmp_path):
    with pytest.raises(ValueError, match="exactly 2 goal"):
        read_plan_file(write(tmp_path, goals=[goal(1, RULES[0]), goal(2, RULES[1]), goal(3, RULES[0])]), "Word", RULES)


@pytest.mark.parametrize("second", [RULES[0], "word_section_orientation"])
def test_a_rule_assigned_twice_or_never_selected_is_refused(tmp_path, second):
    with pytest.raises(ValueError, match="every selected rule must be assigned exactly once"):
        read_plan_file(write(tmp_path, goals=[goal(1, RULES[0]), goal(2, second)]), "Word", RULES)


def test_the_schema_the_generator_is_shown_pins_the_same():
    schema = plan_file_schema("Word", RULES)
    goals = schema["properties"]["goals"]
    assert (goals["minItems"], goals["maxItems"]) == (2, 2)
    assert goals["items"]["properties"]["scoring_rule_name"]["enum"] == list(RULES)
    assert schema["properties"]["content_plan"]["properties"]["file_name"]["pattern"] == r"^[^/\\]+\.docx$"
    assert (
        plan_file_schema("Word", RULES[:1])["properties"]["goals"]["items"]["properties"]["scoring_rule_name"]["const"]
        == RULES[0]
    )
