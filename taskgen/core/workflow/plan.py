"""The PLAN file: what the Generator writes to generation_plan.json, the schema it is shown, and the plan Python keeps.

``app`` and ``file_format`` stay Python-owned and are added when the file is read back
(``read_plan_file`` in build_checks.py), where what the schema pins beyond these models is checked too.
"""

from __future__ import annotations

from typing import Annotated, Any, Literal

from pydantic import Field, model_validator

from ..schema import NonEmptyText, StrictModel

OfficeApp = Literal["Excel", "Word", "PPT"]
OfficeFileFormat = Literal["xlsx", "docx", "pptx"]
FILE_FORMAT_BY_APP: dict[OfficeApp, OfficeFileFormat] = {"Excel": "xlsx", "Word": "docx", "PPT": "pptx"}
#: The LibreOffice application that edits each app's files.
LIBREOFFICE_COMPONENTS: dict[OfficeApp, str] = {"Excel": "Calc", "Word": "Writer", "PPT": "Impress"}
PLAN_FILE_NAME = "generation_plan.json"


class ContentPlanResponse(StrictModel):
    file_name: NonEmptyText
    title: NonEmptyText
    purpose: NonEmptyText
    content_outline: Annotated[tuple[NonEmptyText, ...], Field(min_length=2)]
    required_elements: Annotated[tuple[NonEmptyText, ...], Field(min_length=2)]


class OfficeContentPlan(ContentPlanResponse):
    app: OfficeApp
    file_format: OfficeFileFormat


class TaskGoal(StrictModel):
    goal_id: NonEmptyText
    goal: NonEmptyText
    rationale: NonEmptyText
    initial_state: NonEmptyText
    desired_state: Annotated[tuple[NonEmptyText, ...], Field(min_length=1, max_length=3)]

    @model_validator(mode="after")
    def validate_unique_desired_state(self) -> TaskGoal:
        if len(self.desired_state) != len(set(self.desired_state)):
            raise ValueError("Task goal desired_state must not contain duplicates")
        return self


class OfficeGenerationPlan(StrictModel):
    content_plan: OfficeContentPlan
    goals: Annotated[tuple[TaskGoal, ...], Field(min_length=1)]

    @model_validator(mode="after")
    def validate_goals(self) -> OfficeGenerationPlan:
        expected_ids = tuple(f"goal-{index}" for index in range(1, len(self.goals) + 1))
        actual_ids = tuple(item.goal_id for item in self.goals)
        if actual_ids != expected_ids:
            raise ValueError(
                f"Generation plan goal ids must be ordered exactly as {expected_ids!r}, got {actual_ids!r}"
            )
        return self


class ScoringRuleAssignment(StrictModel):
    goal_id: NonEmptyText
    rule_name: NonEmptyText


class PlannedTaskGoalResponse(TaskGoal):
    scoring_rule_name: NonEmptyText


class PlanningArtifact(StrictModel):
    """generation_plan.json as it is read back, each goal naming the rule it is scored by."""

    content_plan: ContentPlanResponse
    goals: tuple[PlannedTaskGoalResponse, ...]


class PlanWriteResponse(StrictModel):
    """Small structured acknowledgement returned after writing the PLAN file."""

    plan_file: Literal["generation_plan.json"]


def plan_file_schema(app: OfficeApp, rule_names: tuple[str, ...], file_name: str | None = None) -> dict[str, Any]:
    """generation_plan.json's schema as the PLAN prompt shows it.

    Beyond the models above it pins the file's format, one goal per selected rule, and those
    rules' names; given ``file_name`` -- a task on a real document, whose file keeps its own name -- it
    pins that name.
    """

    goal_count = len(rule_names)
    text = {"minLength": 1, "type": "string"}
    rule_name = {"const": rule_names[0]} if goal_count == 1 else {"enum": list(rule_names)}

    return {
        "additionalProperties": False,
        "properties": {
            "content_plan": {
                "additionalProperties": False,
                "properties": {
                    "file_name": (
                        {"const": file_name, "title": "File Name", "type": "string"}
                        if file_name is not None
                        else {
                            "minLength": 1,
                            "pattern": rf"^[^/\\]+\.{FILE_FORMAT_BY_APP[app]}$",
                            "title": "File Name",
                            "type": "string",
                        }
                    ),
                    "title": {"minLength": 1, "title": "Title", "type": "string"},
                    "purpose": {"minLength": 1, "title": "Purpose", "type": "string"},
                    "content_outline": {
                        "items": dict(text),
                        "minItems": 2,
                        "title": "Content Outline",
                        "type": "array",
                    },
                    "required_elements": {
                        "items": dict(text),
                        "minItems": 2,
                        "title": "Required Elements",
                        "type": "array",
                    },
                },
                "required": ["file_name", "title", "purpose", "content_outline", "required_elements"],
                "title": f"{app}ContentPlanResponse",
                "type": "object",
            },
            "goals": {
                "items": {
                    "additionalProperties": False,
                    "properties": {
                        "goal_id": {"minLength": 1, "title": "Goal Id", "type": "string"},
                        "goal": {"minLength": 1, "title": "Goal", "type": "string"},
                        "rationale": {"minLength": 1, "title": "Rationale", "type": "string"},
                        "initial_state": {"minLength": 1, "title": "Initial State", "type": "string"},
                        "desired_state": {
                            "items": dict(text),
                            "maxItems": 3,
                            "minItems": 1,
                            "title": "Desired State",
                            "type": "array",
                        },
                        "scoring_rule_name": {**rule_name, "title": "Scoring Rule Name", "type": "string"},
                    },
                    "required": ["goal_id", "goal", "rationale", "initial_state", "desired_state", "scoring_rule_name"],
                    "title": f"{app}PlannedTaskGoalResponse{goal_count}",
                    "type": "object",
                },
                "maxItems": goal_count,
                "minItems": goal_count,
                "title": "Goals",
                "type": "array",
            },
        },
        "required": ["content_plan", "goals"],
        "title": f"{app}PlanningArtifact{goal_count}",
        "type": "object",
    }
