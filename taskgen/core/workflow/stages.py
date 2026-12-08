"""Shared ``BUILD_GOLD`` and ``PUBLISH`` workflow stages for synthetic and real-doc generation."""

from __future__ import annotations

import filecmp
import logging
import shutil
import urllib.parse
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from taskgen.core.agents.base import PreviewTarget, TurnAccess, TurnSpec
from taskgen.core.agents.session import TaskAgentSession
from taskgen.core.schema import atomic_write_json
from taskgen.core.workflow.audit import AuditWriter
from taskgen.core.workflow.auditor import run_auditor_review
from taskgen.core.workflow.build_checks import (
    FILE_SERVER_BASE_URL,
    GoldAgentResponse,
    finding,
    inspect_and_render,
    python_findings,
    resave_with_libreoffice,
    schema_findings,
)
from taskgen.core.workflow.checks import compile_rule_groups, verify_rule_behavior
from taskgen.core.workflow.plan import LIBREOFFICE_COMPONENTS
from taskgen.core.workflow.prompts import gold_prompt
from taskgen.core.workflow.task_spec import FINAL_TASK_SPEC_FILE_NAME


def run_build_gold(
    session: TaskAgentSession,
    audit: AuditWriter,
    *,
    app: str,
    work_root: Path,
    initial_ws: Path,
    gold_ws: Path,
    office_path: Path,
    task_spec: Any,
    catalog: Any,
    resave_required: bool,
    initial_prior_resave: bool,
    seed_index: dict[str, Any],
    real_doc: bool,
    repair_attempts: int,
    logger: logging.Logger,
    validate_inspect: bool = True,
    style_reference_images: Sequence[Path] = (),
    extra_review_context: Mapping[str, Any] = (),
    extra_context_files: Mapping[str, Path] = (),
) -> Path:
    """Run the ``BUILD_GOLD`` repair loop on a copy of ``office_path`` and return the accepted gold path."""
    phase = "BUILD_GOLD"
    gold_path = gold_ws / office_path.name
    repair, prior_resave, accepted = None, initial_prior_resave, False

    for attempt in range(1, repair_attempts + 2):
        audit.emit("phase_started", phase=phase, attempt=attempt)
        prompt = gold_prompt(
            initial_file=office_path,
            app=app,
            workspace=gold_ws,
            repair_packet=repair,
            prior_libreoffice_resave=prior_resave,
            libreoffice_resave_enabled=resave_required,
            office_seed_index=seed_index,
            real_doc=real_doc,
        )
        access = TurnAccess(
            workspace=gold_ws,
            read_roots=(initial_ws, gold_ws),
            preview=PreviewTarget(review_id="gold", office_file=gold_path.resolve()),
        )
        generator_turn = session.turn(
            TurnSpec(
                role="generator",
                phase=phase,
                prompt=prompt,
                response_model=GoldAgentResponse,
                access=access,
            )
        )
        audit.record_turn(generator_turn)

        unchanged = (
            [
                finding(
                    "Gold document is byte-identical to the initial document.",
                    gold_path.name,
                    "Implement every final goal in the Office file.",
                )
            ]
            if gold_path.is_file() and filecmp.cmp(gold_path, office_path, shallow=False)
            else []
        )
        resave, resave_findings = resave_with_libreoffice(gold_path, "gold document", resave_required, logger=logger)
        if resave_findings:
            gold_inspection, gold_render, findings = {}, {}, [*resave_findings, *unchanged]
        else:
            gold_inspection, gold_render, findings = inspect_and_render(
                gold_path, gold_ws, app, "gold document", validate=validate_inspect, logger=logger
            )
            findings += [*unchanged, *schema_findings(office_path, gold_path)]
        audit.emit("phase_completed", phase=phase, attempt=attempt, payload={"python_findings": len(findings)})

        gold_check: dict[str, Any] = {}
        if not findings:
            audit.emit("phase_started", phase="VERIFY_RULES", attempt=attempt)
            gold_check = verify_rule_behavior(
                app=app,
                initial_path=office_path,
                gold_path=gold_path,
                task_spec=task_spec,
                catalog=catalog,
                logger=logger,
            )
            findings += python_findings(
                gold_check["errors"],
                "Repair only the gold document so every scored rule is False->True.",
            )
            audit.emit(
                "phase_completed",
                phase="VERIFY_RULES",
                attempt=attempt,
                payload={"blocking_findings": len(gold_check["errors"])},
            )

        auditor_findings = []
        if not findings:
            audit.emit("phase_started", phase="AUDIT_GOLD", attempt=attempt)
            review_context = {
                "attempt": attempt,
                "final_task_spec_file": FINAL_TASK_SPEC_FILE_NAME,
                "final_rule_check": gold_check,
                "generator_output": generator_turn.output.model_dump(mode="json"),
                "real_doc": real_doc,
                **dict(extra_review_context),
            }
            context_files = {
                FINAL_TASK_SPEC_FILE_NAME: initial_ws / FINAL_TASK_SPEC_FILE_NAME,
                **dict(extra_context_files),
            }
            auditor_turn = run_auditor_review(
                session,
                scope="gold",
                review_workspace=work_root / "review" / "gold",
                artifact_file=gold_path,
                render_manifest=gold_render,
                review_context=review_context,
                style_reference_images=style_reference_images,
                context_files=context_files,
            )
            auditor_findings = [
                finding(item.problem, item.evidence, source="auditor") for item in auditor_turn.output.blocking_findings
            ]
            audit.record_turn(auditor_turn)
            audit.emit(
                "phase_completed",
                phase="AUDIT_GOLD",
                attempt=attempt,
                payload={"blocking_findings": len(auditor_findings)},
            )

        blocking = [*findings, *auditor_findings]
        accepted = not blocking
        audit.emit(
            "attempt_completed",
            phase=phase,
            attempt=attempt,
            payload={
                "libreoffice_resave": resave,
                "inspection": gold_inspection,
                "render": gold_render,
                "rule_check": gold_check,
                "gate_decision": {"blocking_findings": blocking, "accepted": accepted},
            },
        )
        if accepted:
            break
        prior_resave = resave_required and not resave_findings
        repair = {"phase": "BUILD_GOLD", "attempt": attempt, "blocking_findings": blocking}

    if not accepted:
        raise RuntimeError("BUILD_GOLD failed after the configured repair attempts")
    return gold_path


def publish_task(
    audit: AuditWriter,
    *,
    run_dir: Path,
    task_id: str,
    app: str,
    plan_file_name: str,
    office_path: Path,
    gold_path: Path,
    task_spec: Any,
    rule_assignments: Sequence[Any],
    extra_manifest: Mapping[str, Any] = (),
) -> Path:
    """Copy the initial document under ``file/``, write ``generated_tasks/<id>.json``, and emit ``manifest.json``."""
    phase = "PUBLISH"
    audit.emit("phase_started", phase=phase)

    published_input = run_dir / "file" / task_id / office_path.name
    published_input.parent.mkdir(parents=True, exist_ok=False)
    shutil.copy2(office_path, published_input)

    vm_path = f"/home/user/Desktop/{published_input.name}"
    component = LIBREOFFICE_COMPONENTS[app]
    download_url = f"{FILE_SERVER_BASE_URL}/{urllib.parse.quote(task_id)}/{urllib.parse.quote(published_input.name)}"
    save_in_vm = "import pyautogui, time; pyautogui.hotkey('ctrl', 's'); time.sleep(0.5);"

    task = {
        "id": task_id,
        "snapshot": f"libreoffice_{component.lower()}",
        "instruction": task_spec.instruction,
        "source": "taskgen.core Agent SDK + officerl_rules",
        "config": [
            {"type": "download", "parameters": {"files": [{"url": download_url, "path": vm_path}]}},
            {"type": "open", "parameters": {"path": vm_path}},
        ],
        "evaluator": {
            "postconfig": [
                {
                    "type": "activate_window",
                    "parameters": {"window_name": f"{plan_file_name} - LibreOffice {component}", "strict": False},
                },
                {"type": "sleep", "parameters": {"seconds": 0.5}},
                {"type": "execute", "parameters": {"command": ["python", "-c", save_in_vm]}},
                {"type": "sleep", "parameters": {"seconds": 0.5}},
            ],
            "func": "score_office_rules",
            "result": {"type": "vm_file", "path": vm_path, "dest": published_input.name},
            "options": {
                "app": app,
                "bundle_root": ".",
                "officerl_rules_task": {
                    "target_files": {app: {"name": published_input.name}},
                    "rules": {app: {"groups": compile_rule_groups(task_spec)}},
                },
            },
        },
    }

    task_path = run_dir / "generated_tasks" / f"{task_id}.json"
    atomic_write_json(task_path, task)

    scored_rules = task_spec.scored_rules()
    audit.write_json(
        "manifest.json",
        {
            "task_id": task_id,
            "task_json": str(task_path),
            "published_initial": str(published_input),
            "gold": str(gold_path),
            "goal_ids": [goal.goal_id for goal in task_spec.goals],
            "rules": len(scored_rules),
            "rule_names": [item.rule_name for item in scored_rules],
            "rule_assignments": [item.model_dump(mode="json") for item in rule_assignments],
            **dict(extra_manifest),
        },
    )
    audit.emit("phase_completed", phase=phase, payload={"task_json": str(task_path)})
    return task_path
