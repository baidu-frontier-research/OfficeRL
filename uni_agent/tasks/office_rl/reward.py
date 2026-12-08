"""Host-side OfficeRL reward evaluation."""

from __future__ import annotations

import base64
import json
import logging
import tempfile
import time
from pathlib import Path

from .isolated_score import ScoringTimeout, score_office_rules
from .recalculation import needs_recalculation

LOGGER = logging.getLogger(__name__)


def seed_for(metadata: dict) -> bytes:
    """Return the seed bytes for the task's target file; raises ``KeyError`` if missing."""
    target_name = metadata["target_name"]
    for seed_file in metadata.get("seed_files") or ():
        if seed_file["name"] == target_name:
            return base64.b64decode(seed_file["content_b64"])
    raise KeyError(
        f"OfficeRL task {metadata.get('instance_id')!r} ships no seed for its target "
        f"{target_name!r}, so the submission cannot be checked against what it started from"
    )


def compute_reward(
    artifact: bytes | None,
    metadata: dict,
    recalculated: bytes | None = None,
    deadline: float | None = None,
) -> tuple[float, dict]:
    """Score one submission against its rules and initial seed file.

    ``recalculated`` carries the LibreOffice-recalculated copy for formula value rules.
    ``deadline`` is a monotonic instant for isolated child-process scoring (None = unbounded).
    """
    started_at = time.monotonic()
    with tempfile.TemporaryDirectory(prefix="officerl-score-") as temporary_dir:
        root = Path(temporary_dir)
        bundle_root = root / "bundle"
        report_dir = root / "report"
        bundle_root.mkdir()
        result_path = bundle_root / metadata["target_name"]
        report = None
        report_unreadable = False
        timed_out = False
        if artifact is None:
            score = 0.0
        else:
            result_path.write_bytes(artifact)
            recalculated_path = None
            if recalculated is not None:
                # Beside the bundle rather than in it: the bundle is the task's own material.
                recalculated_path = root / "recalculated" / metadata["target_name"]
                recalculated_path.parent.mkdir()
                recalculated_path.write_bytes(recalculated)
            try:
                score = float(
                    score_office_rules(
                        deadline,
                        result_path,
                        app=metadata["app"],
                        bundle_root=bundle_root,
                        officerl_rules_task=json.loads(metadata["officerl_rules_task_json"]),
                        seed=seed_for(metadata),
                        report_dir=report_dir,
                        instance_id=metadata["instance_id"],
                        recalculated=recalculated_path,
                        recalculation_required=needs_recalculation(metadata),
                    )
                )
            except ScoringTimeout as stopped:
                LOGGER.warning(
                    "OfficeRL-Rules for %s stopped: %s. It scores 0 and is flagged.", metadata["instance_id"], stopped
                )
                score = 0.0
                timed_out = True
            else:
                report_path = report_dir / f"officerl_rules_{metadata['app'].lower()}_detail.json"
                try:
                    report = json.loads(report_path.read_text(encoding="utf-8"))
                except (OSError, ValueError):
                    # The scorer writes its report best-effort. A score with no report behind it
                    # cannot be told from a fault, so it is one: zero, and flagged like any metric
                    # error.
                    LOGGER.warning(
                        "OfficeRL-Rules report for %s could not be read: %s",
                        metadata["instance_id"],
                        report_path,
                        exc_info=True,
                    )
                    score = 0.0
                    report_unreadable = True

    elapsed = time.monotonic() - started_at
    # `.get` throughout, so a missing or partial report still gives every field its "did not run"
    # value rather than raising out of the episode.
    found = report or {}
    info = {
        "instance_id": metadata["instance_id"],
        "eval_completed": not timed_out,
        "eval_execution_time": elapsed,
        "resolved": score == 1.0,
        "normalized_score": score,
        "result_file_missing": artifact is None,
        "metric_error": report_unreadable or timed_out or bool(found.get("metric_error")),
        "groups": found.get("groups") or [],
        "guards": found.get("guards") or [],
        "guards_passed": found.get("guards_passed"),
        "preserved": found.get("preserved"),
        "content_retention": found.get("content_retention"),
        "recalculated": bool(found.get("recalculated")),
        "recalculation_missing": bool(found.get("recalculation_missing")),
        "officerl_rules_report": report,
    }
    return score, info
