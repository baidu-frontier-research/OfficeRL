#!/usr/bin/env python3
from __future__ import annotations

import logging
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Self

from .models import (
    RuleDefinition,
    RuleGroupDefinition,
    rule_groups_from_mapping,
)
from .ooxml import OpenXmlPackage, UnreadableDocument, ppt_holds_as_shown
from .excel_rules import RULE_REGISTRY as EXCEL_RULE_REGISTRY
from .excel_rules.excel_dom import excel_holds_as_shown
from .ppt_rules import RULE_REGISTRY as PPT_RULE_REGISTRY
from .rules_common import RuleAdapter, RuleContext, RuleSpec, seed_in_view
from .word_rules import RULE_REGISTRY as WORD_RULE_REGISTRY
from .word_rules.word_dom import word_holds_as_shown


LOGGER = logging.getLogger(__name__)

RULE_REGISTRIES_BY_APP: dict[str, Mapping[str, RuleSpec]] = {
    "Word": WORD_RULE_REGISTRY,
    "Excel": EXCEL_RULE_REGISTRY,
    "PPT": PPT_RULE_REGISTRY,
}

SCORER_FAULT_ERROR_CODES: frozenset[str] = frozenset(
    {"runtime_error", "unsupported_rule"}
)
"""Error codes that mean the scorer failed, not that the submission was wrong.

A rule that raises, or that no module claims, says nothing about the student's
work. Such a rule still fails its group, so it must be loud in the log and in
the report rather than passing for an ordinary wrong answer.
"""


@dataclass
class RuleResult:
    """One rule's verdict, and why the scorer could not reach one.

    A registered check answers pass or fail and nothing else. ``error_code``
    and ``detail`` belong to this dispatch layer, which is where the cases that
    produce no verdict at all arise: an app with no registry, a rule name no
    module claims, or a check that raised. They are what lets a group that
    scored 0 say which of the two happened.
    """

    passed: bool
    error_code: str | None = None
    detail: str = ""


def _unsupported_rule(
    rule: RuleDefinition,
    detail: str | None = None,
) -> RuleResult:
    """Create the result for a rule that no registered evaluator claims."""
    return RuleResult(
        False,
        error_code="unsupported_rule",
        detail=detail or f"{rule.name}: no strict evaluator registered",
    )


def evaluate_rule(
    app: str,
    student_doc: OpenXmlPackage,
    rule: RuleDefinition,
    context: RuleContext,
    recalculated_doc: OpenXmlPackage | None = None,
) -> RuleResult:
    """Dispatch one canonical score rule to the selected app-specific evaluator.

    A rule registered ``recalculated`` reads ``recalculated_doc`` when one is
    given. Without one it reads the submission as it is, which is right when the
    submission already carries its computed values and wrong when a library wrote
    it -- callers that can recalculate do. A ``rule_recalculated`` rule reads the
    submission and is handed ``recalculated_doc`` beside it, registered
    ``recalculated`` or not.

    A Word rule has to hold as Word and as LibreOffice show the text of styled
    tables, which they format differently where a table style's conditional
    formats overlap (:func:`~.word_rules.word_dom.word_holds_as_shown`), a
    PowerPoint rule as PowerPoint and LibreOffice show a SmartArt graphic's
    text (:func:`~.ooxml.ppt_holds_as_shown`), and an Excel rule as Excel and
    LibreOffice show a cell stating no format inside a formatted row or column
    (:func:`~.excel_rules.excel_dom.excel_holds_as_shown`).

    The seed is in view of every selector while the rule runs
    (:func:`~.rules_common.seed_in_view`), so one that finds its object by
    text or name can tell a copy the submission added from the object the task
    is about (:func:`~.rules_common.phrase_places_outgrow_seed`,
    :func:`~.rules_common.objects_outgrow_seed`).

    A rule that meets something in the document its applications do not read
    as one thing -- a switch spelled outside the forms both read, a part that
    does not parse or that Office refuses (:class:`~.ooxml.UnreadableDocument`)
    -- fails, assertion and negation alike, with ``error_code="unreadable"``.
    That is a verdict on the submission, not a scorer fault.
    """
    name = rule.name
    try:
        registry = RULE_REGISTRIES_BY_APP.get(app)
        if registry is None:
            return _unsupported_rule(rule, f"unsupported app: {app}")
        spec = registry.get(name)
        if spec is None:
            return _unsupported_rule(rule)
        doc = (
            recalculated_doc
            if spec.recalculated and spec.adapter != RuleAdapter.RULE_RECALCULATED and recalculated_doc is not None
            else student_doc
        )
        with seed_in_view(getattr(context, "seed_document", None) or (lambda: None)):
            if app == "Word":
                return RuleResult(word_holds_as_shown(doc, lambda: spec.evaluate(doc, rule, context, recalculated_doc)))
            if app == "PPT":
                return RuleResult(ppt_holds_as_shown(doc, lambda: spec.evaluate(doc, rule, context, recalculated_doc)))
            if app == "Excel":
                return RuleResult(excel_holds_as_shown(doc, lambda: spec.evaluate(doc, rule, context, recalculated_doc)))
            return RuleResult(spec.evaluate(doc, rule, context, recalculated_doc))
    except UnreadableDocument as exc:
        return RuleResult(False, error_code="unreadable", detail=f"{name}: {exc}")
    except Exception as exc:
        LOGGER.exception("OfficeRL-Rules rule %s raised while evaluating %s", name, app)
        return RuleResult(
            False,
            error_code="runtime_error",
            detail=f"{name}: {exc}",
        )


@dataclass
class RuleLine:
    group_id: str
    rule_name: str
    passed: bool
    error_code: str | None = None
    detail: str = ""
    error_message: str = ""


@dataclass
class ScoreLine:
    group_id: str
    name: str
    passed: bool
    score: float
    full_score: float
    rules: list[RuleLine] = field(default_factory=list)


class ScoreContext:
    def __init__(
        self: Self,
        bundle_root: str | Path,
        task: Mapping[str, Any],
        result_path: str | Path | None = None,
        seed: bytes | None = None,
    ) -> None:
        """Store task resources needed while scoring one Office artifact."""
        self.bundle_root: Path = Path(bundle_root).resolve()
        self.task: Mapping[str, Any] = task
        self.result_path: Path | None = (
            Path(result_path).resolve() if result_path else None
        )
        self.seed = seed
        self._seed_document: OpenXmlPackage | None = None
        self._question_lookup: dict[str, Path] | None = None

    def seed_document(self: Self) -> OpenXmlPackage | None:
        """The file the submission started from, opened once for every rule that reads it."""
        if self.seed is None:
            return None
        if self._seed_document is None:
            self._seed_document = OpenXmlPackage(self.seed)
        return self._seed_document

    def find_question_file(self: Self, name: str) -> Path | None:
        """Find a referenced question file by basename within the task bundle."""
        if not name:
            return None
        if self._question_lookup is None:
            lookup: dict[str, Path] = {}
            for item in self.task.get("question_files", []):
                path = self.bundle_root / item["path"]
                lookup[Path(item["path"]).name.lower()] = path
            self._question_lookup = lookup
        return self._question_lookup.get(Path(name).name.lower())


def rules_need_recalculation(app: str, definition: Mapping[str, Any]) -> bool:
    """Whether any rule of one app's groups reads what only an application computes."""
    registry = RULE_REGISTRIES_BY_APP.get(app) or {}
    return any(
        registry[rule.name].reads_recalculated
        for group in rule_groups_from_mapping(definition)
        for rule in group.rules
        if rule.name in registry
    )


def score_app(
    app: str,
    definition: Mapping[str, Any],
    student_file: str | Path,
    context: RuleContext,
    recalculated_file: str | Path | None = None,
) -> list[ScoreLine]:
    """Score canonical JSON rule groups for one app against the submitted file.

    ``recalculated_file`` is the same submission after LibreOffice recalculated
    it; the rules registered ``recalculated`` read it and every other rule reads
    ``student_file``. See :func:`evaluate_rule`.
    """
    groups = rule_groups_from_mapping(definition)
    with OpenXmlPackage(student_file) as student_doc:
        if recalculated_file is None:
            return [score_group(app, group, student_doc, context) for group in groups]
        with OpenXmlPackage(recalculated_file) as recalculated_doc:
            return [score_group(app, group, student_doc, context, recalculated_doc) for group in groups]


def score_group(
    app: str,
    group: RuleGroupDefinition,
    student_doc: OpenXmlPackage,
    context: RuleContext,
    recalculated_doc: OpenXmlPackage | None = None,
) -> ScoreLine:
    """Evaluate every rule in a group and convert pass/fail into group score."""
    rules = group.rules
    rule_lines: list[RuleLine] = []
    for rule in rules:
        result = evaluate_rule(app, student_doc, rule, context, recalculated_doc)
        if result.error_code in SCORER_FAULT_ERROR_CODES:
            LOGGER.warning(
                "OfficeRL-Rules rule %s could not be evaluated (%s): %s",
                rule.name,
                result.error_code,
                result.detail,
            )
        rule_lines.append(RuleLine(
            group_id=rule.id,
            rule_name=rule.name,
            passed=result.passed,
            error_code=result.error_code,
            detail=result.detail,
            error_message=rule.error_message.strip(),
        ))
    passed = (
        all(line.passed for line in rule_lines)
        if group.logic == "AND"
        else any(line.passed for line in rule_lines)
    )
    full = group.full_score
    first = rules[0]
    return ScoreLine(
        group_id=first.id,
        name=first.name,
        passed=passed,
        full_score=full,
        score=full if passed else 0.0,
        rules=rule_lines,
    )
