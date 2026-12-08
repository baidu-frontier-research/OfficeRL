"""What BUILD_INITIAL writes about its file, the schema it writes it against, and the final task spec built from it.

initial_result.json carries the Generator's claims about the initial document and binds each goal to its
frozen rule with parameters. Python injects the rule names, validates every parameter set against
its rule's specification, and keeps the result as final_task_spec.json.
"""

from __future__ import annotations

import json
from typing import Annotated, Any, Literal, Mapping, Sequence

from pydantic import Field

from ..rule_contracts.models import RuleContract
from ..schema import NonEmptyText, StrictModel, validate_json_instance
from .plan import OfficeGenerationPlan, ScoringRuleAssignment

FINAL_TASK_SPEC_FILE_NAME = "final_task_spec.json"
INITIAL_RESULT_FILE_NAME = "initial_result.json"


class RuleEvidence(StrictModel):
    """What one scored rule selects, and the two states it separates."""

    selector: NonEmptyText
    before: NonEmptyText
    after: NonEmptyText


class ScoredRule(StrictModel):
    rule_name: NonEmptyText
    params: dict[str, Any]
    error_message: NonEmptyText
    evidence: RuleEvidence
    rule_id: NonEmptyText


class FinalGoal(StrictModel):
    goal_id: NonEmptyText
    instruction_clause: NonEmptyText
    rationale: NonEmptyText
    #: The two states this goal separates, carried from the plan. This spec is what BUILD_GOLD
    #: reopens and implements from, so the goal has to say what state the edit is aiming at;
    #: `instruction_clause` names the action and rule evidence is written per rule, neither of
    #: which states the goal's own before and after. They stay itemized because the initial-document
    #: gate's coverage review is stated per `desired_state` item, matching each item to the rules
    #: that can evaluate it.
    initial_state: NonEmptyText
    desired_state: Annotated[tuple[NonEmptyText, ...], Field(min_length=1)]
    coverage_rationale: NonEmptyText
    rules: Annotated[tuple[ScoredRule, ...], Field(min_length=1)]


class FinalTaskSpec(StrictModel):
    title: NonEmptyText
    instruction: NonEmptyText
    file_name: NonEmptyText
    goals: Annotated[tuple[FinalGoal, ...], Field(min_length=1)]

    def scored_rules(self) -> tuple[ScoredRule, ...]:
        return tuple(rule for goal in self.goals for rule in goal.rules)


# initial_result.json as it is read back. What each field asks for is in the schema the Generator
# writes it against, initial_result_schema below.


class ScoredRuleResponse(StrictModel):
    """BUILD_INITIAL supplies parameters; Python owns the immutable rule name."""

    params: dict[str, Any]
    error_message: NonEmptyText
    evidence: RuleEvidence


class GoalBindingResponse(StrictModel):
    """How one goal is bound to its frozen rule, and why that binding covers it."""

    goal_id: NonEmptyText
    coverage_rationale: NonEmptyText
    #: A goal is one scored change, and a change can produce more facts than one call of
    #: its assigned rule can observe -- a "Page X of Y" footer is a PAGE field and a NUMPAGES
    #: field. Two parameter sets cover that. Older rule sets put up to thirty rules in
    #: one group, which is the shape this bound exists to keep out.
    rules: Annotated[tuple[ScoredRuleResponse, ...], Field(min_length=1, max_length=2)]


class GoalAnchorResponse(StrictModel):
    """Where one goal's target sits in the built initial document, as a claim to audit."""

    goal_id: NonEmptyText
    target_description: NonEmptyText
    visible_anchor: NonEmptyText
    initial_state_evidence: NonEmptyText
    location_hint: NonEmptyText


class InitialResultArtifact(StrictModel):
    """One BUILD_INITIAL turn's claims about the file it just wrote; one anchor and one binding per goal, in plan order."""

    content_summary: NonEmptyText
    checks_run: tuple[NonEmptyText, ...]
    known_limitations: tuple[str, ...]
    goal_anchors: tuple[GoalAnchorResponse, ...]
    goal_bindings: tuple[GoalBindingResponse, ...]


class InitialWriteResponse(StrictModel):
    plan_file: Literal["generation_plan.json"]
    initial_result_file: Literal["initial_result.json"]


def initial_result_schema(goals: int) -> dict[str, Any]:
    """initial_result.json's schema as the first BUILD_INITIAL prompt shows it: one anchor and one binding per goal."""

    evidence = {
        "additionalProperties": False,
        "description": "What one scored rule selects, and the two states it separates.",
        "properties": {
            "selector": {
                "description": "Which single object this parameter set picks out of the file, named the way a reader "
                "would name it.",
                "minLength": 1,
                "title": "Selector",
                "type": "string",
            },
            "before": {
                "description": "That object's state in the initial document, which makes the rule fail.",
                "minLength": 1,
                "title": "Before",
                "type": "string",
            },
            "after": {
                "description": "That object's state once the instruction is carried out, which makes the rule pass.",
                "minLength": 1,
                "title": "After",
                "type": "string",
            },
        },
        "required": ["selector", "before", "after"],
        "title": "RuleEvidence",
        "type": "object",
    }

    rule_item = {
        "additionalProperties": False,
        "description": "BUILD_INITIAL supplies parameters; Python owns the immutable rule name.",
        "properties": {
            "params": {
                "additionalProperties": True,
                "description": "This rule's parameters, valid against the assigned rule's specification schema.",
                "title": "Params",
                "type": "object",
            },
            "error_message": {
                "description": "What is wrong with the file when this rule fails, stated as the condition "
                'the file fails to meet: "The report\'s page size must be A4 portrait." It is '
                "published beside the rule and read by whoever inspects a failed submission. Do not "
                "write it as a command to the person doing the task and do not restate the "
                "instruction; the instruction already says what to do.",
                "minLength": 1,
                "title": "Error Message",
                "type": "string",
            },
            "evidence": evidence,
        },
        "required": ["params", "error_message", "evidence"],
        "title": "ScoredRuleResponse",
        "type": "object",
    }

    binding = {
        "additionalProperties": False,
        "description": "How one goal is bound to its frozen rule, and why that binding covers it.",
        "properties": {
            "goal_id": {
                "description": "The goal this binding belongs to, from generation_plan.json.",
                "minLength": 1,
                "title": "Goal Id",
                "type": "string",
            },
            "coverage_rationale": {
                "description": "Why exactly these parameter sets cover the goal's desired state: which "
                "parameter selects the target, and which value the rule compares. With "
                "two rule entries, also why neither alone establishes the change. This is a "
                "claim for the Auditor to review, not evidence.",
                "minLength": 1,
                "title": "Coverage Rationale",
                "type": "string",
            },
            "rules": {"items": rule_item, "maxItems": 2, "minItems": 1, "title": "Rules", "type": "array"},
        },
        "required": ["goal_id", "coverage_rationale", "rules"],
        "title": "GoalBindingResponse",
        "type": "object",
    }

    anchor = {
        "additionalProperties": False,
        "description": "Where one goal's target sits in the built initial document, as a claim to audit.",
        "properties": {
            "goal_id": {
                "description": "The goal this anchor belongs to, from generation_plan.json.",
                "minLength": 1,
                "title": "Goal Id",
                "type": "string",
            },
            "target_description": {
                "description": "Which Office object the goal edits, in the words a reader of the file would "
                "use. One phrase, not a sentence about the file's state.",
                "minLength": 1,
                "title": "Target Description",
                "type": "string",
            },
            "visible_anchor": {
                "description": "The text a reader actually sees on the page that locates this target, quoted "
                "verbatim from the file: a heading, a cell value, a caption. Not a description of "
                "the target and not a sentence about it. When the target carries no visible text "
                "of its own, quote the nearest visible text that identifies it.",
                "minLength": 1,
                "title": "Visible Anchor",
                "type": "string",
            },
            "initial_state_evidence": {
                "description": "What you inspected in the saved package that shows the target is still "
                "in its unedited state, so the scored rule fails before the edit.",
                "minLength": 1,
                "title": "Initial State Evidence",
                "type": "string",
            },
            "location_hint": {
                "description": "Where to find the target, as a reader would navigate to it: page, slide or sheet, "
                "then the section or region within it.",
                "minLength": 1,
                "title": "Location Hint",
                "type": "string",
            },
        },
        "required": ["goal_id", "target_description", "visible_anchor", "initial_state_evidence", "location_hint"],
        "title": "GoalAnchorResponse",
        "type": "object",
    }

    return {
        "additionalProperties": False,
        "properties": {
            "content_summary": {
                "description": "What the built file contains, in one paragraph.",
                "minLength": 1,
                "title": "Content Summary",
                "type": "string",
            },
            "checks_run": {
                "description": "The inspections you actually performed on the saved package and the rendered pages, "
                "one entry each. Not what you intended to check.",
                "items": {"minLength": 1, "type": "string"},
                "title": "Checks Run",
                "type": "array",
            },
            "known_limitations": {
                "description": "Anything about the file that falls short of the plan, that a later phase will "
                "have to work around, or that you could not verify. Empty when there is none; "
                "this is read when a task fails, so silence here costs a diagnosis.",
                "items": {"type": "string"},
                "title": "Known Limitations",
                "type": "array",
            },
            "goal_anchors": {
                "items": anchor,
                "maxItems": goals,
                "minItems": goals,
                "title": "Goal Anchors",
                "type": "array",
            },
            "goal_bindings": {
                "items": binding,
                "maxItems": goals,
                "minItems": goals,
                "title": "Goal Bindings",
                "type": "array",
            },
        },
        "required": ["content_summary", "checks_run", "known_limitations", "goal_anchors", "goal_bindings"],
        "title": f"InitialResultArtifact{goals}",
        "type": "object",
    }


EVALUATOR_LEAK_TERMS = (
    "officerl_rules",
    "evaluator",
    "scorer",
    "rule contract",
    "oracle file",
    "gold file",
    "ooxml",
    "text run",
)


def build_final_task_spec(
    payload: InitialResultArtifact,
    *,
    generation_plan: OfficeGenerationPlan,
    rule_assignments: Sequence[ScoringRuleAssignment],
    contracts: Mapping[str, RuleContract],
) -> tuple[FinalTaskSpec | None, list[str]]:
    """Inject frozen rule names and validate one BUILD_INITIAL candidate: every parameter set against its
    rule's specification, and no rule twice in the task.

    ``contracts`` are the ones the task was generated against, by rule name; a rule asked as a
    variant is validated against its pinned copy, not the catalog's.
    """
    errors, final_goals, seen = [], [], {}
    for goal, binding, assignment in zip(generation_plan.goals, payload.goal_bindings, rule_assignments, strict=True):
        contract = contracts[assignment.rule_name]
        rules = []

        for index, parsed in enumerate(binding.rules, start=1):
            path = f"{goal.goal_id}/rule:{index}"
            scored_rule = ScoredRule(
                rule_id=path,
                rule_name=assignment.rule_name,
                params=parsed.params,
                error_message=parsed.error_message,
                evidence=parsed.evidence,
            )
            errors.extend(
                f"{path}.params: {item}"
                for item in validate_json_instance(dict(scored_rule.params), contract.params_schema)
            )

            signature = rule_signature(scored_rule)
            if signature in seen:
                errors.append(f"Duplicate rule at {path}; first seen at {seen[signature]}")
            else:
                seen[signature] = path

            rules.append(scored_rule)

        final_goals.append(
            FinalGoal(
                goal_id=goal.goal_id,
                instruction_clause=goal.goal,
                rationale=goal.rationale,
                initial_state=goal.initial_state,
                desired_state=goal.desired_state,
                coverage_rationale=binding.coverage_rationale,
                rules=tuple(rules),
            )
        )
    if errors:
        return None, errors

    task_spec = FinalTaskSpec(
        title=generation_plan.content_plan.title,
        instruction="\n".join(f"{index}. {goal.goal}" for index, goal in enumerate(generation_plan.goals, start=1)),
        file_name=generation_plan.content_plan.file_name,
        goals=tuple(final_goals),
    )

    leaked = sorted(term for term in EVALUATOR_LEAK_TERMS if term in task_spec.instruction.casefold())
    if leaked:
        return None, ["Instruction leaks evaluator details: " + ", ".join(leaked)]
    return task_spec, []


def rule_signature(rule: ScoredRule) -> str:
    return (
        f"{rule.rule_name}:{json.dumps(dict(rule.params), ensure_ascii=False, sort_keys=True, separators=(',', ':'))}"
    )
