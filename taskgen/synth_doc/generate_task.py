"""Generate one task on a synthetic initial document, top to bottom: PLAN, then BUILD_INITIAL, then BUILD_GOLD, then PUBLISH.

One Generator conversation plans the file, builds the initial document and edits it into the gold document; a
separate Auditor conversation reviews the initial document and then the gold document. Python decides every
acceptance. Both builds are repair loops: an attempt is one Generator turn, then Python's checks,
then -- only once those pass -- one Auditor turn, and whatever blocks goes back to the Generator as
the next attempt's repair packet.

    work/<task>/initial    the initial-document workspace: style references, seeds, plan, file, result JSON
    work/<task>/gold       the gold workspace, starting from a copy of the accepted initial document
    work/<task>/review     the Auditor's workspaces, synchronized before each review
    audit/<task>           events.jsonl and the evidence of every attempt, the rules drawn, the plan, the manifest
    file/<task>, generated_tasks/<task>.json   the published task
"""

from __future__ import annotations

import logging
import shutil
from pathlib import Path

from taskgen.core.agents.base import AgentBackend, PreviewTarget, TurnAccess, TurnSpec
from taskgen.core.agents.session import TaskAgentSession
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.models import rule_contract_prompt_view
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle
from taskgen.core.schema import atomic_write_json
from taskgen.core.workflow.audit import AuditWriter
from taskgen.core.workflow.auditor import run_auditor_review
from taskgen.core.workflow.build_checks import (
    finding,
    inspect_and_render,
    python_findings,
    read_generator_json,
    read_plan_file,
    resave_with_libreoffice,
)
from taskgen.core.workflow.checks import verify_rule_behavior
from taskgen.core.workflow.plan import PLAN_FILE_NAME, PlanWriteResponse
from taskgen.core.workflow.prompts import IMAGE_ASSETS_DIR_NAME
from taskgen.core.workflow.rule_selection import RuleSelection
from taskgen.core.workflow.stages import publish_task, run_build_gold
from taskgen.core.workflow.task_spec import (
    FINAL_TASK_SPEC_FILE_NAME,
    INITIAL_RESULT_FILE_NAME,
    InitialResultArtifact,
    InitialWriteResponse,
    build_final_task_spec,
)

from .office_seed import prepare_office_seeds
from .prompts import initial_prompt, planning_prompt
from .style_reference import prepare_style_reference

INITIAL_REPAIR_ATTEMPTS = GOLD_REPAIR_ATTEMPTS = 5  # repair turns a build gets after its first attempt


def generate_task(
    backend: AgentBackend, selection: RuleSelection, persona: str, index: int, run_dir: Path, logger: logging.Logger
) -> None:
    """Generate the task ``selection`` drew rules for, for ``persona``, under ``run_dir``.

    An exception ends the task: it is recorded as the run's failure, in the phase it happened in, and raised.
    """
    app, task_id, rules, rule_names = (
        selection.app,
        selection.task_id,
        selection.selected_rules,
        selection.selected_rule_names,
    )
    catalog = load_rule_contract_catalog()
    work_root = run_dir / "work" / task_id
    initial_ws, gold_ws = work_root / "initial", work_root / "gold"
    initial_ws.mkdir(parents=True)

    audit = AuditWriter(run_dir / "audit" / task_id)
    audit.emit(
        "run_started",
        payload={
            "task_id": task_id,
            "index": index,
            "persona": persona,
            "app": app,
            "provider": backend.provider,
            "model": backend.model,
            "task_goals": len(rules),
        },
    )
    phase = None
    try:
        with TaskAgentSession(backend, task_root=work_root, logger=logger) as session:
            # 1. PREPARE_REFERENCE. The run planner drew this task's rules before the batch started, and the audit
            #    records them first. Then one style-reference set, and the seeds of the native objects the rules can
            #    read (SmartArt, PivotTables), copied into the initial-document workspace.
            phase = "PREPARE_REFERENCE"
            audit.write_json("selected_rules.json", selection.audit_dict())
            audit.emit("phase_started", phase=phase)
            style_images, style_manifest = prepare_style_reference(app=app, initial_workspace=initial_ws)
            reference_manifest = {"style_reference": style_manifest}
            seed_index = prepare_office_seeds(app=app, selected_rule_names=rule_names, workspace=initial_ws)
            audit.emit(
                "phase_completed",
                phase=phase,
                payload={
                    "screenshots": len(style_images),
                    "office_seeds": [entry["file"] for entry in seed_index["seeds"]],
                },
            )

            # 2. PLAN. The Generator designs one file for the persona and one goal per rule, and writes
            #    them to generation_plan.json. Which rule scores which goal is frozen from here on.
            phase = "PLAN"
            audit.emit("phase_started", phase=phase)

            scorer_sources = rule_implementation_source_bundle(rules)
            rule_views = [rule_contract_prompt_view(rule) for rule in rules]
            reference_images = [image.relative_to(initial_ws).as_posix() for image in style_images]
            prompt = planning_prompt(
                persona=persona,
                app=app,
                selected_rule_specs=rule_views,
                scorer_sources=scorer_sources,
                reference_images=reference_images,
            )
            access = TurnAccess(workspace=initial_ws, read_roots=(initial_ws,))
            turn = session.turn(
                TurnSpec(
                    role="generator",
                    phase=phase,
                    prompt=prompt,
                    response_model=PlanWriteResponse,
                    access=access,
                    max_turns=max(16, len(reference_images) + 12),
                )
            )

            plan, rule_assignments = read_plan_file(initial_ws / PLAN_FILE_NAME, app, rule_names)
            audit.record_turn(turn)
            audit.write_json(
                "plan.json",
                {"initial_generation_plan": plan, "rule_assignments": rule_assignments, **reference_manifest},
            )
            audit.emit("phase_completed", phase=phase, payload={"task_goals": len(plan.goals)})

            # 3. BUILD_INITIAL. The Generator builds the file in its unedited state and binds every goal
            #    to its rule with parameters in initial_result.json; it may revise the plan except
            #    what is frozen. Python resaves the file if the rules need it, reads both JSON files
            #    back, builds and checks the task spec, inspects and renders the file and verifies every
            #    rule fails on it; once nothing blocks, the Initial Auditor reviews the whole task.
            phase = "BUILD_INITIAL"
            office_path = initial_ws / plan.content_plan.file_name
            web_images = app in ("Word", "PPT")
            # See resave_with_libreoffice: a rule reading what only an application computes is false on a
            # library-written file until LibreOffice saves it.
            resave_required = any(rule.recalculated for rule in rules)
            contracts = {rule.name: rule for rule in rules}
            repair, prior_resave, accepted = None, False, False

            for attempt in range(1, INITIAL_REPAIR_ATTEMPTS + 2):
                audit.emit("phase_started", phase=phase, attempt=attempt)
                logger.info("Generating initial document | task_id=%s | attempt=%s", task_id, attempt)
                prompt = initial_prompt(
                    plan=plan,
                    workspace=initial_ws,
                    enable_web_images=web_images,
                    repair_packet=repair,
                    prior_libreoffice_resave=prior_resave,
                    libreoffice_resave_enabled=resave_required,
                    office_seed_index=seed_index,
                )
                access = TurnAccess(
                    workspace=initial_ws,
                    read_roots=(initial_ws,),
                    network=web_images,
                    preview=PreviewTarget(review_id="initial", office_file=office_path.resolve()),
                )
                generator_turn = session.turn(
                    TurnSpec(
                        role="generator", phase=phase, prompt=prompt, response_model=InitialWriteResponse, access=access
                    )
                )
                audit.record_turn(generator_turn)

                resave, resave_findings = resave_with_libreoffice(
                    office_path, "initial document", resave_required, logger=logger
                )

                # 3a. The two JSON files the Generator owns. A plan that changes the file name or the
                #     goals' rules is not taken (read_plan_file already pins the goal count and
                #     ids); the anchors and bindings follow the plan.
                output_errors = []
                try:
                    candidate, assignments = read_plan_file(initial_ws / PLAN_FILE_NAME, app, rule_names)
                except ValueError as exc:
                    output_errors.append(str(exc))
                else:
                    plan_errors = []
                    if candidate.content_plan.file_name != plan.content_plan.file_name:
                        plan_errors.append(
                            f"generation_plan.json must preserve content_plan.file_name exactly: "
                            f"{plan.content_plan.file_name!r}"
                        )
                    if assignments != rule_assignments:
                        plan_errors.append("generation_plan.json must preserve every frozen goal-to-rule assignment")
                    output_errors += plan_errors
                    if not plan_errors:
                        plan = candidate

                payload = None
                try:
                    payload = read_generator_json(
                        initial_ws / INITIAL_RESULT_FILE_NAME, InitialResultArtifact, "initial result"
                    )
                except ValueError as exc:
                    output_errors.append(str(exc))
                else:
                    expected_ids = [goal.goal_id for goal in plan.goals]
                    anchor_ids, binding_ids = (
                        [anchor.goal_id for anchor in payload.goal_anchors],
                        [binding.goal_id for binding in payload.goal_bindings],
                    )
                    if anchor_ids != expected_ids:
                        output_errors.append(
                            f"initial_result.json goal_anchors must match generation_plan.json exactly and "
                            f"in order: expected={expected_ids!r}; actual={anchor_ids!r}"
                        )
                    if binding_ids != expected_ids:
                        output_errors.append(
                            f"initial_result.json goal_bindings must cover every current-plan goal exactly "
                            f"once and in order: expected={expected_ids!r}; actual={binding_ids!r}"
                        )

                # 3b. The task spec: the frozen rules with the Generator's parameters, valid against their specifications.
                #     Both files read cleanly whenever output_errors is empty.
                task_spec, binding_errors = None, []
                if not output_errors:
                    task_spec, binding_errors = build_final_task_spec(
                        payload, generation_plan=plan, rule_assignments=rule_assignments, contracts=contracts
                    )

                # 3c. The file: inspected and rendered, then every rule verified false on it,
                #     as saved and after LibreOffice saves it.
                if resave_findings:
                    inspection, initial_render, office_findings = {}, {}, resave_findings
                else:
                    inspection, initial_render, office_findings = inspect_and_render(
                        office_path, initial_ws, app, "initial document", logger=logger
                    )

                findings = [
                    *python_findings(
                        output_errors,
                        "Repair only the invalid Generator-owned JSON file and keep both generation_plan.json "
                        "and initial_result.json complete.",
                    ),
                    *python_findings(
                        binding_errors,
                        "Repair the current natural plan or complete the specification-valid parameters for "
                        "every frozen rule assignment.",
                    ),
                    *office_findings,
                ]

                initial_check = {}
                if task_spec is not None and not office_findings:
                    initial_check = verify_rule_behavior(
                        app=app, initial_path=office_path, task_spec=task_spec, catalog=catalog, logger=logger
                    )
                    findings += python_findings(
                        initial_check["errors"],
                        "Repair the initial document or full bindings so every scored rule fails "
                        "and the normalized score is 0.",
                    )

                audit.emit(
                    "phase_completed",
                    phase=phase,
                    attempt=attempt,
                    payload={"candidate_ready": not findings, "python_findings": len(findings)},
                )

                # 3d. The Initial Auditor, given the rules' specification semantics and scorer source for its coverage review.
                #     Nothing found means the task spec was built.
                auditor_findings = []
                if not findings:
                    audit.emit("phase_started", phase="AUDIT_INITIAL", attempt=attempt)
                    sources = {source["rule_name"]: source for source in scorer_sources["rules"]}
                    asked = [
                        contracts[item.rule_name] for item in rule_assignments
                    ]  # every rule, in the order the goals ask them
                    rule_semantics = {
                        "rules": [
                            {**rule_contract_prompt_view(rule), "implementation_source": sources[rule.name]}
                            for rule in asked
                        ],
                        "shared_helpers": scorer_sources["shared_helpers"],
                    }
                    review_context = {
                        "attempt": attempt,
                        "persona": persona,
                        "generation_plan": plan.model_dump(mode="json"),
                        "rule_semantics": rule_semantics,
                        "initial_result": payload.model_dump(mode="json", exclude={"goal_bindings"}),
                        "final_task_spec": task_spec.model_dump(mode="json"),
                        "initial_rule_check": initial_check,
                        "web_images_enabled": web_images,
                        "real_doc": False,
                    }
                    image_assets = initial_ws / IMAGE_ASSETS_DIR_NAME
                    auditor_turn = run_auditor_review(
                        session,
                        scope="initial",
                        review_workspace=work_root / "review" / "initial",
                        artifact_file=office_path,
                        render_manifest=initial_render,
                        review_context=review_context,
                        style_reference_images=style_images,
                        image_assets_dir=image_assets if image_assets.exists() else None,
                    )
                    auditor_findings = [
                        finding(item.problem, item.evidence, source="auditor", check_id=item.check_id)
                        for item in auditor_turn.output.blocking_findings
                    ]
                    audit.record_turn(auditor_turn)
                    audit.emit(
                        "phase_completed",
                        phase="AUDIT_INITIAL",
                        attempt=attempt,
                        payload={"blocking_findings": len(auditor_findings)},
                    )

                # 3e. The gate: accepted when nothing blocks; otherwise every finding goes into the next repair packet.
                #     The Generator's and the Auditor's replies are in the turn_completed events before this one.
                blocking = [*findings, *auditor_findings]
                accepted = not blocking
                audit.emit(
                    "attempt_completed",
                    phase=phase,
                    attempt=attempt,
                    payload={
                        "generation_plan": plan.model_dump(mode="json"),
                        "initial_result": payload.model_dump(mode="json") if payload is not None else None,
                        "libreoffice_resave": resave,
                        "inspection": inspection,
                        "schema_and_coverage_errors": output_errors,
                        "binding_validation_errors": binding_errors,
                        "final_task_spec": task_spec.model_dump(mode="json") if task_spec else None,
                        "render": initial_render,
                        "initial_rule_check": initial_check,
                        "gate_decision": {"blocking_findings": blocking, "accepted": accepted},
                    },
                )
                if accepted:
                    break
                prior_resave = resave_required and not resave_findings
                repair = {"phase": "BUILD_INITIAL", "attempt": attempt, "blocking_findings": blocking}

            if not accepted:
                raise RuntimeError("BUILD_INITIAL failed after the configured repair attempts")
            atomic_write_json(initial_ws / FINAL_TASK_SPEC_FILE_NAME, task_spec.model_dump(mode="json"))

            # 4. BUILD_GOLD. Edit a copy of the accepted initial document into the verified gold document.
            phase = "BUILD_GOLD"
            gold_ws.mkdir(parents=True, exist_ok=False)
            shutil.copy2(office_path, gold_ws / office_path.name)
            gold_seed_index = prepare_office_seeds(
                app=app, selected_rule_names=rule_names, workspace=gold_ws, like=seed_index
            )
            gold_path = run_build_gold(
                session,
                audit,
                app=app,
                work_root=work_root,
                initial_ws=initial_ws,
                gold_ws=gold_ws,
                office_path=office_path,
                task_spec=task_spec,
                catalog=catalog,
                resave_required=resave_required,
                initial_prior_resave=resave_required,
                seed_index=gold_seed_index,
                real_doc=False,
                repair_attempts=GOLD_REPAIR_ATTEMPTS,
                logger=logger,
            )

            # 5. PUBLISH. Export the initial document under file/ and write generated_tasks/<id>.json.
            phase = "PUBLISH"
            publish_task(
                audit,
                run_dir=run_dir,
                task_id=task_id,
                app=app,
                plan_file_name=plan.content_plan.file_name,
                office_path=office_path,
                gold_path=gold_path,
                task_spec=task_spec,
                rule_assignments=rule_assignments,
            )
        audit.emit("run_succeeded")
    except Exception as exc:
        audit.emit("run_failed", phase=phase, payload={"error_type": type(exc).__name__, "error": str(exc)})
        raise
