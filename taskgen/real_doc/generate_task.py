"""Generate one task on a real document, top to bottom: PLAN, then BUILD_INITIAL, then BUILD_GOLD, then PUBLISH.

The task is set on a real file -- one of the documents fetch_real_docs.py fetched and qualified -- instead of
one the Generator builds: PLAN asks edits of the file as it is, BUILD_INITIAL leaves it as supplied
unless an initial state needs one edit, and Python checks it is still the document. There is no persona:
the file's owner is the one asking.

One Generator conversation plans the edits and produces the gold document; a separate Auditor conversation
reviews the initial document and then the gold document. Python decides every acceptance. Both builds are repair
loops: an attempt is one Generator turn, then Python's checks, then -- only once those pass -- one
Auditor turn, and whatever blocks goes back to the Generator as the next attempt's repair packet.

    work/<task>/initial    the initial-document workspace: the document's file and profile, plan, result JSON
    work/<task>/original   the document as fetched and its rendered pages, which the Generator cannot write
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
from taskgen.core.office.renderer import render_office_file
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.models import rule_contract_prompt_view
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle
from taskgen.core.schema import atomic_write_json
from taskgen.core.workflow.audit import AuditWriter
from taskgen.core.workflow.auditor import run_auditor_review
from taskgen.core.workflow.build_checks import (
    RENDER_TIMEOUT,
    finding,
    inspect_and_render,
    python_findings,
    read_generator_json,
    read_plan_file,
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

from .answer_location import answer_location_findings
from .original_preservation import original_comparison, preservation_findings
from .prompts import real_doc_initial_prompt, real_doc_planning_prompt
from .real_doc import DOC_PROFILE_FILE_NAME, ORIGINAL_PAGES_DIR_NAME, RealDoc, prepare_real_doc

INITIAL_REPAIR_ATTEMPTS = GOLD_REPAIR_ATTEMPTS = 5  # repair turns a build gets after its first attempt
#: Where a real document's Generator finds the file as supplied, to restore from; the check reads the document itself, elsewhere.
ORIGINAL_COPY_DIR_NAME = "original"
#: Pages of a real document the PLAN turn's budget allows for opening, beyond its own work.
PLAN_PAGE_TURNS = 20

#: A real document holds the native objects its rules read, or is not asked them (real_doc_requirements.yaml),
#: so no seeds are staged.
NO_SEEDS = {"seeds": []}


def generate_task(
    backend: AgentBackend, selection: RuleSelection, index: int, run_dir: Path, logger: logging.Logger, doc: RealDoc
) -> None:
    """Generate the task ``selection`` drew rules for, on ``doc``, under ``run_dir``.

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
            "app": app,
            "provider": backend.provider,
            "model": backend.model,
            "task_goals": len(rules),
            "real_doc": doc.template_id,
        },
    )
    phase = None
    try:
        with TaskAgentSession(backend, task_root=work_root, logger=logger) as session:
            # 1. PREPARE_REFERENCE. The run planner drew this task's rules before the batch started, and the audit
            #    records them first. Then the document: its file and profile in the initial-document workspace, and its rendered
            #    pages, kept under work/<task>/original beside a copy of the file and copied for the Generator to read.
            phase = "PREPARE_REFERENCE"
            audit.write_json("selected_rules.json", selection.audit_dict())
            audit.emit("phase_started", phase=phase)
            prepare_real_doc(doc, initial_ws)
            original_dir = work_root / "original"
            original_dir.mkdir()
            shutil.copy2(doc.path, original_dir / doc.file_name)
            original_render = render_office_file(
                original_dir / doc.file_name, original_dir / "render", timeout_seconds=RENDER_TIMEOUT, logger=logger
            )
            style_images = tuple(original_dir / "render" / page["file"] for page in original_render["pages"])
            (initial_ws / ORIGINAL_PAGES_DIR_NAME).mkdir()
            (initial_ws / ORIGINAL_COPY_DIR_NAME).mkdir()
            for image in style_images:
                shutil.copy2(image, initial_ws / ORIGINAL_PAGES_DIR_NAME / image.name)
            shutil.copy2(doc.path, initial_ws / ORIGINAL_COPY_DIR_NAME / doc.file_name)
            reference_manifest = {"real_doc": doc.manifest()}
            audit.write_json("real_doc.json", doc.manifest())
            audit.emit("phase_completed", phase=phase, payload={"screenshots": len(style_images), "office_seeds": []})

            # 2. PLAN. The Generator asks one goal per rule of the file as it is, and writes them to
            #    generation_plan.json with the document's own file name. Which rule scores which goal is
            #    frozen from here on.
            phase = "PLAN"
            audit.emit("phase_started", phase=phase)

            scorer_sources = rule_implementation_source_bundle(rules)
            rule_views = [rule_contract_prompt_view(rule) for rule in rules]
            reference_images = [f"{ORIGINAL_PAGES_DIR_NAME}/{image.name}" for image in style_images]
            prompt = real_doc_planning_prompt(
                app=app,
                file_name=doc.file_name,
                selected_rule_specs=rule_views,
                scorer_sources=scorer_sources,
                original_pages=reference_images,
                profile_file=DOC_PROFILE_FILE_NAME,
            )
            access = TurnAccess(workspace=initial_ws, read_roots=(initial_ws,))
            turn = session.turn(
                TurnSpec(
                    role="generator",
                    phase=phase,
                    prompt=prompt,
                    response_model=PlanWriteResponse,
                    access=access,
                    max_turns=16 + min(len(reference_images), PLAN_PAGE_TURNS),
                )
            )

            plan, rule_assignments = read_plan_file(
                initial_ws / PLAN_FILE_NAME, app, rule_names, file_name=doc.file_name
            )
            audit.record_turn(turn)
            audit.write_json(
                "plan.json",
                {"initial_generation_plan": plan, "rule_assignments": rule_assignments, **reference_manifest},
            )
            audit.emit("phase_completed", phase=phase, payload={"task_goals": len(plan.goals)})

            # 3. BUILD_INITIAL. The Generator leaves the file as supplied unless an initial state needs one
            #    edit, and binds every goal to its rule with parameters in initial_result.json; it may
            #    revise the plan except what is frozen. Python reads both JSON files back, builds and checks
            #    the task spec, inspects and renders the file, checks it is still the document, and verifies every
            #    rule fails on it; once nothing blocks, the Initial Auditor reviews the whole task.
            phase = "BUILD_INITIAL"
            office_path = initial_ws / plan.content_plan.file_name
            # A real document needs no LibreOffice resave to hold what its rules read: Office wrote it, cached
            # values and all, and the bytes its author saved are the ones published. Its gold document, edited
            # through a library, still needs the save (see resave_with_libreoffice).
            gold_resave_required = any(rule.recalculated for rule in rules)
            contracts = {rule.name: rule for rule in rules}
            repair, accepted = None, False

            for attempt in range(1, INITIAL_REPAIR_ATTEMPTS + 2):
                audit.emit("phase_started", phase=phase, attempt=attempt)
                logger.info("Generating initial document | task_id=%s | attempt=%s", task_id, attempt)
                prompt = real_doc_initial_prompt(
                    plan=plan,
                    workspace=initial_ws,
                    office_seed_index=NO_SEEDS,
                    original_copy=f"{ORIGINAL_COPY_DIR_NAME}/{doc.file_name}",
                    repair_packet=repair,
                )
                access = TurnAccess(
                    workspace=initial_ws,
                    read_roots=(initial_ws,),
                    preview=PreviewTarget(review_id="initial", office_file=office_path.resolve()),
                )
                generator_turn = session.turn(
                    TurnSpec(
                        role="generator", phase=phase, prompt=prompt, response_model=InitialWriteResponse, access=access
                    )
                )
                audit.record_turn(generator_turn)

                resave = {
                    "file": office_path.name,
                    "replaced": False,
                    "reason": "a real document is published as supplied",
                }

                # 3a. The two JSON files the Generator owns. A plan that changes the file name or the
                #     goals' rules is not taken (read_plan_file already pins the goal count and
                #     ids); the anchors and bindings follow the plan.
                output_errors = []
                try:
                    candidate, assignments = read_plan_file(
                        initial_ws / PLAN_FILE_NAME, app, rule_names, file_name=doc.file_name
                    )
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

                # 3c. The file: inspected and rendered, checked to be the document still, then every rule
                #     verified false on it.
                inspection, initial_render, office_findings = inspect_and_render(
                    office_path, initial_ws, app, "initial document", validate=False, logger=logger
                )
                if office_path.is_file():
                    office_findings += python_findings(
                        preservation_findings(doc.path, office_path, app),
                        f"Restore {office_path.name} from {ORIGINAL_COPY_DIR_NAME}/{doc.file_name} "
                        "and make only the edits an initial state requires.",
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

                # 3c'. Every computed answer's goal says where the answer goes (see answer_location.py).
                if task_spec is not None and not office_findings and app == "Excel":
                    findings += python_findings(
                        answer_location_findings(task_spec, office_path),
                        "Revise the goal in generation_plan.json so it names the answer's cells as a user "
                        'would type them ("in U69:U73"), or quotes the label the file already puts over '
                        "them, and keep initial_result.json consistent.",
                    )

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
                        "generation_plan": plan.model_dump(mode="json"),
                        "rule_semantics": rule_semantics,
                        "initial_result": payload.model_dump(mode="json", exclude={"goal_bindings"}),
                        "final_task_spec": task_spec.model_dump(mode="json"),
                        "initial_rule_check": initial_check,
                        "web_images_enabled": False,
                        "real_doc": True,
                        "original_comparison": {
                            "original_file": f"{ORIGINAL_COPY_DIR_NAME}/{doc.file_name}",
                            **original_comparison(original_dir / doc.file_name, office_path),
                        },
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
                        context_files={f"{ORIGINAL_COPY_DIR_NAME}/{doc.file_name}": original_dir / doc.file_name},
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
                repair = {"phase": "BUILD_INITIAL", "attempt": attempt, "blocking_findings": blocking}

            if not accepted:
                raise RuntimeError("BUILD_INITIAL failed after the configured repair attempts")
            atomic_write_json(initial_ws / FINAL_TASK_SPEC_FILE_NAME, task_spec.model_dump(mode="json"))

            # 4. BUILD_GOLD. Edit a copy of the accepted initial document into the verified gold document.
            #    Real initial documents are never resaved, so prior_resave starts False.
            phase = "BUILD_GOLD"
            gold_ws.mkdir(parents=True, exist_ok=False)
            shutil.copy2(office_path, gold_ws / office_path.name)
            original_rel = f"{ORIGINAL_COPY_DIR_NAME}/{doc.file_name}"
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
                resave_required=gold_resave_required,
                initial_prior_resave=False,
                seed_index=NO_SEEDS,
                real_doc=True,
                repair_attempts=GOLD_REPAIR_ATTEMPTS,
                logger=logger,
                validate_inspect=False,
                style_reference_images=style_images,
                extra_review_context={"original_file": original_rel},
                extra_context_files={original_rel: original_dir / doc.file_name},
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
                extra_manifest={"real_doc": doc.manifest()},
            )
        audit.emit("run_succeeded")
    except Exception as exc:
        audit.emit("run_failed", phase=phase, payload={"error_type": type(exc).__name__, "error": str(exc)})
        raise
