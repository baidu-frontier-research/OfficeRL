"""Independent initial-document and gold-document Auditor review turns."""

from __future__ import annotations

import os
import shutil
import tempfile
from pathlib import Path
from typing import Any, Iterable, Literal, Mapping

from ..agents.base import PreviewTarget, TurnAccess, TurnResult, TurnSpec
from ..agents.session import TaskAgentSession
from ..preview.commands import managed_preview_commands
from ..schema import NonEmptyText, StrictModel, atomic_write_json
from .prompts import IMAGE_ASSETS_DIR_NAME, auditor_prompt


class AuditorFindingResponse(StrictModel):
    problem: NonEmptyText
    evidence: NonEmptyText


class AuditorReport(StrictModel):
    summary: NonEmptyText
    blocking_findings: tuple[AuditorFindingResponse, ...]
    notes: tuple[NonEmptyText, ...]


class InitialReviewCheck(StrictModel):
    check_id: NonEmptyText
    verdict: Literal["pass", "block"]
    evidence: NonEmptyText


class InitialAuditorFinding(AuditorFindingResponse):
    check_id: NonEmptyText


class InitialAuditorReport(StrictModel):
    summary: NonEmptyText
    review_checks: tuple[InitialReviewCheck, ...]
    blocking_findings: tuple[InitialAuditorFinding, ...]
    notes: tuple[NonEmptyText, ...]


def auditor_report_schema(check_ids: tuple[str, ...]) -> dict[str, Any]:
    """The Initial Auditor's report schema, which the provider holds its reply to.

    Beyond InitialAuditorReport it pins one result per required check and findings that name
    only those checks.
    """
    check = {
        "additionalProperties": False,
        "properties": {
            "check_id": {"enum": list(check_ids), "title": "Check Id", "type": "string"},
            "verdict": {"enum": ["pass", "block"], "title": "Verdict", "type": "string"},
            "evidence": {"minLength": 1, "title": "Evidence", "type": "string"},
        },
        "required": ["check_id", "verdict", "evidence"],
        "title": "RequiredInitialReviewCheck",
        "type": "object",
    }
    finding = {
        "additionalProperties": False,
        "properties": {
            "problem": {"minLength": 1, "title": "Problem", "type": "string"},
            "evidence": {"minLength": 1, "title": "Evidence", "type": "string"},
            "check_id": {"enum": list(check_ids), "title": "Check Id", "type": "string"},
        },
        "required": ["problem", "evidence", "check_id"],
        "title": "RequiredInitialAuditorFinding",
        "type": "object",
    }
    return {
        "additionalProperties": False,
        "properties": {
            "summary": {"minLength": 1, "title": "Summary", "type": "string"},
            "review_checks": {
                "items": check,
                "maxItems": len(check_ids),
                "minItems": len(check_ids),
                "title": "Review Checks",
                "type": "array",
            },
            "blocking_findings": {"items": finding, "title": "Blocking Findings", "type": "array"},
            "notes": {"items": {"minLength": 1, "type": "string"}, "title": "Notes", "type": "array"},
        },
        "required": ["summary", "review_checks", "blocking_findings", "notes"],
        "title": f"InitialAuditorReport{len(check_ids)}Checks",
        "type": "object",
    }


_INITIAL_CHECKS = (
    (
        "artifact:package-integrity",
        "Confirm the expected filename is the sole final Office artifact; the real package "
        "is valid, substantive, natively editable, and free of corrupt, flattened, hidden, "
        "or duplicate deliverables.",
    ),
    (
        "artifact:visual-quality",
        "Inspect every rendered page and block blank output, clipping, overlap, unreadable "
        "text, broken layout, missing objects, or any other material visual defect.",
    ),
    (
        "artifact:style-fidelity",
        "Compare the artifact directly with every style-reference image; require original "
        "content in the same recognizable visual family for hierarchy, density, spacing, "
        "color discipline, typography, and object mix. Treat a material fallback to a "
        "generic unrelated Office design as a defect, not an aesthetic preference.",
    ),
    (
        "task:content-plan-fidelity",
        "Confirm the initial document is already useful, coherent, and complete for the stated "
        "purpose, and materially realizes every content-plan element without "
        "intentional defects or filler.",
    ),
    (
        "task:instruction-integrity",
        "Audit the complete natural instruction for normal user language, absence of evaluator "
        "leakage, and absence of extra undisclosed scored work. Do not judge whether each goal "
        "names a recognizable Office object, or whether it states the values it is scored "
        "against; those belong to instruction-target-clarity and "
        "instruction-value-disclosure.",
    ),
)
#: On a real document the initial document is a document someone else made, so it is held to that document rather than to a style
#: and a content plan the Generator wrote: these replace ``artifact:style-fidelity`` and ``task:content-plan-fidelity``.
_REAL_DOC_CHECKS = {
    "artifact:visual-quality": (
        "artifact:visual-quality",
        "Inspect every rendered page against the same page of the original under original_pages/, and block blank "
        "output, clipping, overlap, unreadable text, broken layout, missing objects, or any other material visual "
        "defect the initial document shows and the original does not. A defect the original already has is the document's "
        "own: it is not the initial document's to repair, so never block it.",
    ),
    "artifact:style-fidelity": (
        "artifact:original-fidelity",
        "Compare the artifact with the original file: its package is under original/ and its pages under "
        "original_pages/, and `original_comparison` in the review context is Python's comparison of the two packages "
        "-- whether they are byte for byte the same file, and otherwise which parts differ. It must be the same "
        "document, unchanged except for an edit a goal's initial_state requires. A byte-identical artifact is the "
        "original itself, so pass it here. Otherwise block a rebuilt, restyled or reorganized document, content that is "
        "lost, moved or invented, and any change no goal needs. Defects the original already has are not the "
        "initial document's, so do not block those. The original package is for comparison and is not a deliverable.",
    ),
    "task:content-plan-fidelity": (
        "task:plan-describes-file",
        "Confirm the content plan describes the file as it is -- what the document is, what it is for, how it is laid "
        "out, and the objects the goals act on -- and claims nothing the file does not hold.",
    ),
}
#: On a real document no answer has a place the Generator built for it, so a goal's place for its answer is checked too.
_REAL_DOC_GOAL_ADDENDA = {
    "instruction-target-clarity": (
        " Where the rule reads values from cells by address, the goal must fix those cells: name them, or "
        "quote the label the file already puts over them. Block a goal that leaves the row or the column to the "
        'policy -- "the unused area below", "beside the table" -- and say which addresses it should name.'
    ),
}
#: Only meaningful for a multi-goal task; a single-goal task has nothing to be consistent with.
_CROSS_GOAL_CHECK = (
    "task:cross-goal-consistency",
    "Confirm all goals are distinct, jointly useful and achievable, with no target, "
    "selector, parameter, semantic, or ordering conflict.",
)
_WEB_IMAGE_CHECK = (
    "artifact:web-image-provenance",
    "Inspect image_assets/manifest.json, every file it declares, and the actual embedding "
    "of those files in the package. Block a missing or malformed manifest, undeclared or "
    "unused files, hotlinked images, and invented attribution.",
)
_GOAL_CHECKS = (
    (
        "initial-state",
        "For {id}, compare the actual Office target and visible anchor fact by fact with the "
        "goal's initial_state, the Generator initial_state_evidence, and every rule "
        "evidence.before. A full target rule failing does not verify that every "
        "component it names is actually missing, so confirm each one. Block any contradiction, "
        "misleading omission, artificial anchor, or desired result already true.",
    ),
    (
        "goal-coverage",
        "For {id}, audit scored-claim coverage only. This is the one gate that judges coverage, "
        "because it is the last one that can still change the bound rules. Each desired_state "
        "item must be evaluable by the assigned rule's documented selector and check, and "
        "each bound rule must match that item. Instruction or goal wording that names the "
        "Office object the item applies to is not extra scored work. Do not require checks "
        "the assigned rule cannot perform. Where a goal carries "
        "two rule entries, both must be necessary for the same change. A goal's "
        "coverage_rationale must be truthful, which for a one-rule goal means it must not "
        "claim a second rule entry is needed; carrying one rule entry is not itself a defect and "
        "such a goal owes no two-rule claim.",
    ),
    (
        "instruction-value-disclosure",
        "For {id}, read the goal wording against every one of its rule params and confirm "
        "the wording determines each compared value: a choice by stating it, a result by saying "
        "how the visible initial document fixes it. A colour or a magnitude is a free choice and must be "
        "stated, as the hex or in a user's units, unless the wording names a swatch the Office "
        "palette itself offers under that name; a format token or enumerated value must appear as "
        "the concept a user would name, never as the token. A result -- a count, total, average, "
        "looked-up entry, derived text or date, range, reference or formula -- must follow from "
        "the wording plus the artifact you can see, and must not be written out: block a goal that "
        "states a result it asks the policy to produce, since that turns the task into data entry. "
        "Block any value a competent Office user reading only the instruction would have to "
        "guess, and say which param it is.",
    ),
    (
        "instruction-target-clarity",
        "For {id}, read the complete natural instruction and the visible initial document, and the "
        "assigned rule's edge_cases for which property is scored. A normal Office user must be "
        "able to identify the unique target object the scored result applies to. If that object "
        "does not already exist, the instruction must say to create it. Block invented UI "
        "regions or any instruction that leaves the target object ambiguous.",
    ),
    (
        "edit-feasibility",
        "For {id}, confirm the scored edit is meaningful and reachable from this coherent "
        "initial document without decoy content: the initial document must already carry the parts and "
        "objects the edit needs, or the edit must be able to create them in the package. "
        "The policy rewrites the artifact's OOXML through Python libraries instead of "
        "driving a desktop application, so never block an edit because some Office suite "
        "exposes no menu command for it. Do not judge whether the natural instruction "
        "names that object.",
    ),
)


def initial_review_checks(review_context: Mapping[str, Any]) -> list[dict[str, str]]:
    """The Initial Auditor's checklist for one review: the task-wide checks -- held to the original file on a real document
    -- then the cross-goal and web-image checks where they apply, then each goal's."""
    goals = review_context["generation_plan"]["goals"]
    real_doc = bool(review_context.get("real_doc"))
    task_checks = [
        _REAL_DOC_CHECKS.get(check_id, (check_id, requirement)) if real_doc else (check_id, requirement)
        for check_id, requirement in _INITIAL_CHECKS
    ]
    addenda = _REAL_DOC_GOAL_ADDENDA if real_doc else {}
    checks = [
        *task_checks,
        *([_CROSS_GOAL_CHECK] if len(goals) > 1 else []),
        *([_WEB_IMAGE_CHECK] if review_context["web_images_enabled"] else []),
        *(
            (f"goal:{goal['goal_id']}:{suffix}", template.format(id=goal["goal_id"]) + addenda.get(suffix, ""))
            for goal in goals
            for suffix, template in _GOAL_CHECKS
        ),
    ]
    return [{"check_id": check_id, "requirement": requirement} for check_id, requirement in checks]


def run_auditor_review(
    session: TaskAgentSession,
    *,
    scope: str,
    review_workspace: Path,
    artifact_file: Path,
    render_manifest: Mapping[str, Any],
    review_context: Mapping[str, Any],
    style_reference_images: Iterable[Path],
    context_files: Mapping[str, Path] | None = None,
    image_assets_dir: Path | None = None,
) -> TurnResult[Any]:
    """Synchronize the current evidence bundle into the Auditor's review workspace and run one
    Auditor turn; its findings are ``turn.output.blocking_findings``.

    The rendered pages are read from the preview/ beside ``artifact_file``, and the review context is
    written as <scope>_review_context.json.

    The workspace is pruned to exactly that bundle each time. Every input is copied as a regular
    file -- the Generator could have left a symlink in its own workspace, and the Auditor one in its
    review workspace -- so nothing is read or written through a link.
    """
    # The Initial Auditor answers a fixed checklist: one result per check, in this order.
    review_checks = []
    if scope == "initial":
        review_checks = initial_review_checks(review_context)
        review_context = {**review_context, "review_checks": review_checks}

    # The review workspace: review/<scope>, holding the artifact, the context files, the review context, render/
    # (the page images and PDF), style_reference/ and image_assets/, and nothing else.
    review_context_file, preview_dir = (
        review_workspace / f"{scope}_review_context.json",
        artifact_file.parent / "preview",
    )
    _ensure_regular_directory(review_workspace)

    keep = {artifact_file.name, review_context_file.name, "render"}
    _sync_regular_file(artifact_file, review_workspace / artifact_file.name)
    for name, source in (
        context_files or {}
    ).items():  # a name may hold a folder: the original package, original/<file>
        keep.add(Path(name).parts[0])
        _sync_regular_file(source, review_workspace / name)

    render_dir = review_workspace / "render"
    _ensure_regular_directory(render_dir)
    page_names = [page["file"] for page in render_manifest["pages"]]
    for name in (*page_names, render_manifest["pdf_file"]):
        _sync_regular_file(preview_dir / name, render_dir / name)
    _prune_directory(render_dir, {*page_names, render_manifest["pdf_file"]})

    reference_names, real_doc = [], bool(review_context.get("real_doc"))
    reference_dir = "original_pages" if real_doc else "style_reference"
    if style_reference_images := tuple(style_reference_images):
        keep.add(reference_dir)
        _ensure_regular_directory(review_workspace / reference_dir)
        # The original pages keep the names the Generator saw them under, so what it recorded about them can be checked.
        reference_names = (
            [source.name for source in style_reference_images]
            if real_doc
            else [f"{index:03d}{source.suffix.lower()}" for index, source in enumerate(style_reference_images, start=1)]
        )
        for source, name in zip(style_reference_images, reference_names, strict=True):
            _sync_regular_file(source, review_workspace / reference_dir / name)
        _prune_directory(review_workspace / reference_dir, set(reference_names))

    if image_assets_dir is not None:
        keep.add(IMAGE_ASSETS_DIR_NAME)
        _sync_regular_tree(image_assets_dir, review_workspace / IMAGE_ASSETS_DIR_NAME)

    atomic_write_json(review_context_file, review_context)
    _prune_directory(review_workspace, keep)

    # The turn.
    rendered_pages, reference_pages = (
        [f"render/{name}" for name in page_names],
        [f"{reference_dir}/{name}" for name in reference_names],
    )
    review_artifact, preview_id = review_workspace / artifact_file.name, f"auditor-{scope}"
    render_command, preview_command = managed_preview_commands(
        workspace=review_workspace, office_file=review_artifact, review_id=preview_id
    )
    phase, user_prompt = auditor_prompt(
        scope=scope,
        rendered_pages=rendered_pages,
        reference_pages=reference_pages,
        review_context_file=review_context_file.name,
        render_command=render_command,
        preview_command=preview_command,
        real_doc=real_doc,
    )

    required_check_ids = tuple(item["check_id"] for item in review_checks)
    turn = session.turn(
        TurnSpec(
            role="auditor",
            phase=phase,
            prompt=user_prompt,
            response_model=InitialAuditorReport if scope == "initial" else AuditorReport,
            output_schema=auditor_report_schema(required_check_ids) if scope == "initial" else None,
            access=TurnAccess(
                workspace=review_workspace,
                read_roots=(review_workspace, review_workspace.parent),
                network=True,
                preview=PreviewTarget(review_id=preview_id, office_file=review_artifact),
            ),
            max_turns=max(6, len(rendered_pages) + len(reference_pages) + 4),
        )
    )

    if scope == "initial":
        actual_ids = [item.check_id for item in turn.output.review_checks]
        if actual_ids != list(required_check_ids):
            raise ValueError(
                f"Invalid Auditor report: Initial Auditor checks must cover every required check exactly once "
                f"and in order: expected={list(required_check_ids)!r}; actual={actual_ids!r}"
            )
        unknown = [item.check_id for item in turn.output.blocking_findings if item.check_id not in required_check_ids]
        if unknown:
            raise ValueError(
                f"Invalid Auditor report: blocking findings name checks that are not required: {unknown!r}"
            )
    return turn


def _sync_regular_tree(source: Path, target: Path) -> None:
    if source.is_symlink() or not source.is_dir():
        raise ValueError(f"Auditor directory input must be a regular directory: {source}")
    _ensure_regular_directory(target)

    for item in source.iterdir():
        if item.is_symlink():
            raise ValueError(f"Auditor directory input must not contain symlinks: {item}")
        if item.is_dir():
            _sync_regular_tree(item, target / item.name)
        elif item.is_file():
            _sync_regular_file(item, target / item.name)
        else:
            raise ValueError(f"Auditor directory input contains a special file: {item}")
    _prune_directory(target, {item.name for item in source.iterdir()})


def _sync_regular_file(source: Path, target: Path) -> None:
    """Copy a regular file into place by a rename, which replaces a link at the target instead of following it."""
    if source.is_symlink() or not source.is_file():
        raise ValueError(f"Auditor file input must be a regular file: {source}")

    target.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=target.parent)
    os.close(descriptor)
    try:
        shutil.copy2(source, temporary)
        os.replace(temporary, target)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def _ensure_regular_directory(path: Path) -> None:
    if path.is_symlink() or (path.exists() and not path.is_dir()):
        raise ValueError(f"Auditor review target must be a regular directory: {path}")
    path.mkdir(parents=True, exist_ok=True)


def _prune_directory(directory: Path, expected_names: set[str]) -> None:
    """Delete what else is in a directory; a link is removed itself, never followed."""
    for item in directory.iterdir():
        if item.name in expected_names:
            continue
        if item.is_symlink() or item.is_file():
            item.unlink()
        elif item.is_dir():
            shutil.rmtree(item)
        else:
            raise ValueError(f"Auditor review target contains a special file: {item}")
