"""The build-loop machinery both generation routes share.

Each route's generate_task -- taskgen/synth_doc/generate_task.py on a Generator-built initial document,
taskgen/real_doc/generate_task.py on a real document -- is one flat script over these helpers: reading
the Generator's JSON files back, shaping blocking findings for the next repair packet, the
LibreOffice resave, the inspect-and-render check, and the schema-diff check.
"""

from __future__ import annotations

import logging
import re
import zipfile
from collections.abc import Mapping
from pathlib import Path
from typing import Any

from pydantic import Field

from ..office.inspector import inspect_office_file, validate_inspection_summary
from ..office.renderer import LibreOfficeConversionError, render_office_file, resave_office_file_in_place
from ..schema import NonEmptyText, StrictModel
from .plan import (
    FILE_FORMAT_BY_APP,
    OfficeContentPlan,
    OfficeGenerationPlan,
    PlanningArtifact,
    ScoringRuleAssignment,
    TaskGoal,
)

RENDER_TIMEOUT = 180  # seconds for one LibreOffice save or render
#: Where the training side's file server serves file/; a published task downloads its input from here.
FILE_SERVER_BASE_URL = "http://localhost:8000"
#: Messages quoted per part in a schema finding. A part the edit broke usually repeats one mistake,
#: and the first few say what the schema expected there.
SCHEMA_ERRORS_SHOWN = 6


class GoldAgentResponse(StrictModel):
    """One BUILD_GOLD turn's account of the edits it made."""

    summary: NonEmptyText = Field(description="What you changed in the file, in one paragraph.")
    checks_run: tuple[NonEmptyText, ...] = Field(
        description="The inspections you actually performed on the saved package and "
        "the rendered pages, one entry each. Not what you intended to check."
    )
    known_limitations: tuple[str, ...] = Field(
        description="Any goal you could not fully reach and what stood in the way, "
        "including markup you wrote that something else may not preserve. "
        "Empty when there is none; this is read when a task fails, so silence "
        "here costs a diagnosis."
    )


def read_generator_json(path: Path, model: Any, label: str) -> Any:
    """A JSON file the Generator wrote, validated against ``model``; a ValueError says what is wrong with it."""
    if path.is_symlink() or not path.is_file():
        raise ValueError(f"Generator did not create a regular {label} JSON file at {path}")
    try:
        return model.model_validate_json(path.read_bytes())  # bytes that are not UTF-8 fail validation too
    except ValueError as exc:
        raise ValueError(f"Generator {label} file failed Python validation: {exc}") from exc


def read_plan_file(
    path: Path, app: str, rule_names: tuple[str, ...], file_name: str | None = None
) -> tuple[OfficeGenerationPlan, tuple[ScoringRuleAssignment, ...]]:
    """generation_plan.json as Python keeps it: the plan, with its app and file format added, and each goal's rule.

    The schema the Generator is shown (plan_file_schema) pins more than PlanningArtifact: the file's
    format, or given ``file_name`` the document's own name, one goal per selected rule, and only those
    rules. Those are checked here.
    """
    artifact = read_generator_json(path, PlanningArtifact, "generation plan")
    file_format = FILE_FORMAT_BY_APP[app]
    if file_name is not None and artifact.content_plan.file_name != file_name:
        raise ValueError(
            f"Generator generation plan file failed Python validation: content_plan.file_name must be the real "
            f"file's own name {file_name!r}, got {artifact.content_plan.file_name!r}"
        )
    if not re.fullmatch(rf"[^/\\]+\.{file_format}", artifact.content_plan.file_name):
        raise ValueError(
            f"Generator generation plan file failed Python validation: content_plan.file_name must name one "
            f".{file_format} file, with no folder, got {artifact.content_plan.file_name!r}"
        )
    if len(artifact.goals) != len(rule_names):
        raise ValueError(
            f"Generator generation plan file failed Python validation: goals must hold exactly "
            f"{len(rule_names)} goal(s), one per selected rule, got {len(artifact.goals)}"
        )

    goals = tuple(TaskGoal.model_validate(goal.model_dump(exclude={"scoring_rule_name"})) for goal in artifact.goals)
    plan = OfficeGenerationPlan(
        content_plan=OfficeContentPlan(app=app, file_format=file_format, **artifact.content_plan.model_dump()),
        goals=goals,
    )
    assignments = tuple(
        ScoringRuleAssignment(goal_id=goal.goal_id, rule_name=goal.scoring_rule_name) for goal in artifact.goals
    )

    if {item.rule_name for item in assignments} != set(rule_names):
        raise ValueError("Invalid PLAN rule assignment: every selected rule must be assigned exactly once")
    return plan, assignments


def finding(
    problem: str, evidence: str, suggested_fix: str = "", source: str = "python", check_id: str = ""
) -> dict[str, str]:
    """One blocking finding, as the repair packet and the audit show it; an empty fix or check id is left out."""
    item = {"source": source, "problem": problem.strip(), "evidence": evidence.strip()}
    if suggested_fix:
        item["suggested_fix"] = suggested_fix
    if check_id:
        item["check_id"] = check_id
    return item


def python_findings(errors: list, suggested_fix: str) -> list[dict[str, str]]:
    """Python-side failures as findings. A mapping carries its own evidence, which is how a rule-check
    failure ships the values the failing rule read; a plain string has none, so it is its own."""
    return [
        finding(str(error["problem"]), str(error["evidence"]), suggested_fix)
        if isinstance(error, Mapping)
        else finding(str(error), str(error), suggested_fix)
        for error in errors
    ]


def resave_with_libreoffice(
    office_path: Path, label: str, required: bool, logger: logging.Logger | None = None
) -> tuple[dict[str, Any], list[dict[str, str]]]:
    """Replace the Generator's file with LibreOffice's save of it, when the task's rules need that save.

    A rule reading what only an application computes -- a formula's cached result, a PivotTable's
    cells -- is false on a file a Python library wrote until LibreOffice saves it. The same save
    rewrites or drops markup LibreOffice does not model, so every other task keeps the Generator's bytes.
    """
    if not required:
        return {
            "file": office_path.name,
            "replaced": False,
            "reason": "no selected rule requires the LibreOffice resave",
        }, []
    try:
        return resave_office_file_in_place(office_path, timeout_seconds=RENDER_TIMEOUT, logger=logger), []
    except LibreOfficeConversionError as exc:  # LibreOffice refused the file, or did not finish with it in time
        detail = f"{type(exc).__name__}: {exc}"
        return {"file": office_path.name, "replaced": False, "error": detail}, [
            finding(
                f"LibreOffice could not replace the Generator-written {label}: {detail}",
                office_path.name,
                f"Repair the {label} so LibreOffice can reopen and save it in the required Office format.",
            )
        ]


def inspect_and_render(
    office_path: Path,
    workspace: Path,
    app: str,
    label: str,
    validate: bool = True,
    logger: logging.Logger | None = None,
) -> tuple[dict[str, Any], dict[str, Any], list[dict[str, str]]]:
    """Inspect the one Office file the workspace must hold, then render it to workspace/preview: (inspection, render, findings).

    The render runs whenever the file exists, whatever the inspection found, so a repair turn is told everything wrong
    with the file at once. ``validate`` holds the file to the minimum a generated initial document must reach; a real document was
    qualified when it was fetched, and its own layout -- no Heading style, one slide of text -- is not the Generator's to fix.
    """
    findings = []
    if not office_path.is_file():
        findings.append(
            finding(
                f"{label.title()} file does not exist: {office_path.name}",
                office_path.name,
                f"Create the required {label} Office file.",
            )
        )

    office_files = sorted(workspace.glob(f"*{office_path.suffix}"))
    if office_files != [office_path]:
        findings.append(
            finding(
                f"{label.title()} workspace must contain exactly one Office file.",
                ", ".join(path.name for path in office_files) or "none",
                "Keep only the required Office artifact in this workspace.",
            )
        )

    inspection = {}
    if office_path.is_file():
        try:
            inspection = inspect_office_file(office_path, app)
        except Exception as exc:
            findings.append(
                finding(
                    f"Office inspection failed: {type(exc).__name__}: {exc}",
                    office_path.name,
                    "Repair the Office package structure.",
                )
            )
        else:
            if validate:
                findings += python_findings(
                    validate_inspection_summary(inspection), "Repair the Office package structure."
                )

    render, fix = {}, f"Repair the {label} so every page renders correctly."
    if office_path.is_file():
        try:
            render = render_office_file(
                office_path, workspace / "preview", timeout_seconds=RENDER_TIMEOUT, logger=logger
            )
        except Exception as exc:
            render = {"pages": [], "errors": [f"{type(exc).__name__}: {exc}"]}
            findings.append(
                finding(f"LibreOffice {label} rendering failed: {type(exc).__name__}: {exc}", "preview", fix)
            )
        else:
            findings += python_findings(render["errors"], fix)

    return inspection, render, findings


def schema_findings(seed: Path, edited: Path) -> list[dict[str, str]]:
    """One finding per part in which ``edited`` has schema errors that ``seed`` did not.

    A rule reads only the element it checks, so an edit can pass it while leaving markup Office
    repairs or rejects: an attribute the schema does not declare, children out of order, one
    application's shape structure inside another's. The seed's own errors are left out, since an
    edit that leaves them alone introduced nothing.
    """
    from officerl_rules.ooxml_schema import new_errors

    try:
        introduced = new_errors(seed, edited)
    except (OSError, zipfile.BadZipFile):
        return []  # an unreadable package is already a finding of the inspection

    findings = []
    for part, errors in sorted(introduced.items()):
        more = [f"... and {len(errors) - SCHEMA_ERRORS_SHOWN} more"] if len(errors) > SCHEMA_ERRORS_SHOWN else []
        findings.append(
            finding(
                f"{part} has {len(errors)} schema error(s) the initial document does not have.",
                "\n".join([*errors[:SCHEMA_ERRORS_SHOWN], *more]),
                "Write only elements and attributes the OOXML schema declares, with valid values, and put each "
                "child where its parent's sequence requires; every message names the element and what the schema "
                "expected at that point. Do not remove or rewrite unrelated content to satisfy this.",
                check_id="schema",
            )
        )
    return findings
