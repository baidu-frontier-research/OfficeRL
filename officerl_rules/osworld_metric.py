#!/usr/bin/env python3
from __future__ import annotations

import json
import logging
import zipfile
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import asdict
from decimal import Decimal
from pathlib import Path
from typing import Any

from .engine import (
    SCORER_FAULT_ERROR_CODES,
    RuleLine,
    ScoreContext,
    ScoreLine,
    score_app,
)
from .ooxml import quantize_decimal
from .imitations import imitations
from .preservation import RETENTION_FLOOR, duplicate_parts, malformed_parts, preserved, redirected_main_part


LOGGER = logging.getLogger(__name__)


def score_office_rules(
    result: str | Path,
    **options: Any,
) -> float:
    """OSWorld metric entry point for scoring an Office result artifact.

    ``instance_id`` and ``turn`` are optional and only identify the run: they name the task and
    the version of the document in every line this logs and in the report it writes, and change
    nothing about the score. See :func:`_subject`.

    ``recalculated`` is the path of the same result after LibreOffice recalculated it. The rules
    registered ``recalculated`` -- the ones that read a formula's cached result -- are judged on
    it, and everything else, the preservation check included, on ``result``. Without it those
    rules read ``result`` as it is. See :mod:`..recalculation`.

    ``recalculation_required`` is a caller saying it recalculated this result because its rules
    read computed values. A result it got no recalculated copy of then scores 0: LibreOffice
    could not open it, and the cached values those rules would read instead are whatever the
    submission wrote itself -- ``<f>SUM(A1:A3)</f><v>999</v>`` passes "B1 is 999". The report
    says so (``recalculation_missing``). A caller that scores files an application already
    computed, as the task generator scores its LibreOffice-saved proofs, leaves it unset.
    """
    try:
        result_path = Path(result)
        if not result_path.exists():
            LOGGER.warning("OfficeRL-Rules result file for %s does not exist: %s", _subject(options), result)
            _write_metric_error_report(
                options.get("report_dir"), result, options, FileNotFoundError(f"result file does not exist: {result}")
            )
            return 0.0
        bundle_root = _resolve_bundle_root(options.get("bundle_root"))
        task = options.get("officerl_rules_task")
        if not isinstance(task, dict):
            raise TypeError("score_office_rules requires evaluator.options.officerl_rules_task")
        subject = _subject(options)
        app = options.get("app")
        if app not in task.get("rules", {}):
            LOGGER.warning("Task %s has no rules for app %s", subject, app)
            _write_metric_error_report(
                options.get("report_dir"), result, options, LookupError(f"task has no rules for app {app!r}")
            )
            return 0.0
        target_name = task["target_files"][app]["name"]
        seed = options.get("seed")
        context = ScoreContext(bundle_root, task, result_path=result_path, seed=seed)
        recalculated = options.get("recalculated")
        recalculated_path = Path(recalculated) if recalculated else None
        if recalculated_path is not None and not recalculated_path.is_file():
            LOGGER.warning("OfficeRL-Rules task=%s: recalculated copy %s does not exist", subject, recalculated_path)
            recalculated_path = None
        recalculation_missing = bool(options.get("recalculation_required")) and recalculated_path is None
        lines = score_app(app, task["rules"][app], result_path, context, recalculated_path)
        guard_rules = _preservation_guard_rules(task, app)
        guard_lines = []
        guards_passed = True
        if guard_rules:
            guard_groups = score_app(
                app,
                {
                    "groups": [
                        {
                            "full_score": 0.0,
                            "logic": "AND",
                            "rules": guard_rules,
                        }
                    ]
                },
                result_path,
                context,
                recalculated_path,
            )
            if len(guard_groups) != 1:
                raise RuntimeError("Preservation guard evaluation returned no group")
            guard_lines = list(guard_groups[0].rules)
            guards_passed = bool(guard_groups[0].passed)
        # The universal preservation check, run for every submission rather than for the tasks
        # that remembered to ask: a rebuilt document is a rebuilt document whatever the task is.
        # See :mod:`.preservation` for what is compared and where the floor came from.
        preserved_ok = True
        content_retention = None
        if seed is None:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s scored without its seed, so the preservation check "
                "did not run; a submission that rebuilt the document cannot be told apart here",
                subject,
                app,
            )
        else:
            preserved_ok, content_retention = preserved(seed, result_path.read_bytes())
        # A part torn partway through writing is one Office will not open, whichever rules read it;
        # a part the seed already carried broken is not the submission's doing.
        malformed = malformed_parts(seed, result_path.read_bytes())
        # A package holding two parts of one name is one Office refuses to open, while this scorer
        # (like any reader) reads a single copy; appending a corrected copy must not score. See
        # :func:`.preservation.duplicate_parts`.
        duplicated = duplicate_parts(seed, result_path.read_bytes())
        # The rules read the main part by its usual name; a package whose officeDocument
        # relationship names another part is graded on a part Office does not show. See
        # :func:`.preservation.redirected_main_part`.
        redirected = redirected_main_part(seed, result_path.read_bytes())
        # Content added to fake an effect's look scores 0 however the rules read the effect
        # itself; see :mod:`.imitations` for the signatures and the tasks exempt from each.
        imitated: list[str] = []
        if seed is not None and preserved_ok:
            rule_names = frozenset(
                str(rule.get("name"))
                for group in task["rules"][app].get("groups", [])
                for rule in group.get("rules", [])
            )
            try:
                imitated = imitations(seed, result_path.read_bytes(), rule_names)
            except zipfile.BadZipFile:
                imitated = []
        earned = sum(line.score for line in lines)
        full = sum(line.full_score for line in lines)
        raw_earned, full = _apply_final_score_policy(task, earned, full)
        raw_normalized = (
            max(0.0, min(1.0, raw_earned / full)) if full > 0 else 0.0
        )
        kept = (
            guards_passed and preserved_ok and not imitated and not malformed and not duplicated
            and not redirected and not recalculation_missing
        )
        earned = raw_earned if kept else 0.0
        normalized = raw_normalized if kept else 0.0
        for line in lines:
            LOGGER.info(
                "OfficeRL-Rules task=%s %s group=%s %s %.1f/%.1f",
                subject,
                app,
                line.group_id,
                "PASS" if line.passed else "FAIL",
                line.score,
                line.full_score,
            )
        for line in guard_lines:
            LOGGER.info(
                "OfficeRL-Rules task=%s %s guard=%s %s",
                subject,
                app,
                line.group_id,
                "PASS" if line.passed else "FAIL",
            )
        if content_retention is not None:
            LOGGER.log(
                logging.INFO if preserved_ok else logging.WARNING,
                "OfficeRL-Rules task=%s %s preservation %s: the submission keeps %.3f of the "
                "seed's content (floor %.2f)",
                subject,
                app,
                "PASS" if preserved_ok else "FAIL, so the submission scores 0",
                content_retention,
                RETENTION_FLOOR,
            )
        if malformed:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s well-formedness FAIL, so the submission scores 0: "
                "not well-formed XML in %s",
                subject,
                app,
                ", ".join(malformed),
            )
        if duplicated:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s package FAIL, so the submission scores 0: "
                "duplicate part(s) %s",
                subject,
                app,
                ", ".join(duplicated),
            )
        if redirected:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s package FAIL, so the submission scores 0: "
                "the main part is not the one the rules read (%s)",
                subject,
                app,
                ", ".join(redirected),
            )
        for finding in imitated:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s imitation FAIL, so the submission scores 0: %s",
                subject,
                app,
                finding,
            )
        if recalculation_missing:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s recalculation FAIL, so the submission scores 0: its rules "
                "read computed values and LibreOffice produced no recalculated copy of it",
                subject,
                app,
            )
        scorer_faults = _scorer_faults(lines, guard_lines)
        if scorer_faults:
            LOGGER.warning(
                "OfficeRL-Rules task=%s %s could not evaluate %d of %d rule(s), so "
                "their groups scored 0 without judging the submission: %s",
                subject,
                app,
                len(scorer_faults),
                _rule_count(lines, guard_lines),
                "; ".join(
                    f"{fault.rule_name} ({fault.error_code}): {fault.detail}"
                    for fault in scorer_faults
                ),
            )
        _write_json_report(
            options.get("report_dir"),
            task,
            options.get("instance_id"),
            app,
            result_path,
            target_name,
            earned,
            full,
            normalized,
            raw_earned,
            raw_normalized,
            guards_passed,
            guard_lines,
            lines,
            scorer_faults,
            preserved_ok,
            content_retention,
            recalculated_path is not None,
            imitated,
            malformed,
            duplicated,
            redirected,
            recalculation_missing,
        )
        return normalized
    except zipfile.BadZipFile as exc:
        # A truncated or corrupted OOXML package is not a traceback-worthy scorer fault; log
        # concisely and record the failure in the metric-error report.
        LOGGER.warning(
            "Office result for %s is not a readable OOXML package: %s (%s)",
            _subject(options),
            result,
            exc,
        )
        _write_metric_error_report(options.get("report_dir"), result, options, exc)
        return 0.0
    except Exception as exc:
        LOGGER.exception("Failed to score Office result for %s: %s", _subject(options), result)
        _write_metric_error_report(options.get("report_dir"), result, options, exc)
        return 0.0


def _apply_final_score_policy(
    task: Mapping[str, Any],
    earned: float,
    full: float,
) -> tuple[float, float]:
    """Apply an explicit task-level score policy to final score totals."""
    policy = task.get("score_policy")
    if not policy:
        return earned, full
    if not isinstance(policy, dict) or set(policy) != {"round_digits", "midpoint_rounding"}:
        raise ValueError(f"Unsupported officerl_rules score_policy: {policy!r}")
    digits = policy["round_digits"]
    if not isinstance(digits, int) or digits < 0:
        raise ValueError(f"Invalid officerl_rules round_digits: {digits!r}")
    if policy["midpoint_rounding"] != "away_from_zero":
        raise ValueError(
            f"Unsupported officerl_rules midpoint_rounding: {policy['midpoint_rounding']!r}"
        )
    def rounded(value: float) -> float:
        return float(quantize_decimal(Decimal(str(value)), digits))

    return rounded(earned), rounded(full)


def _scorer_faults(
    lines: Iterable[ScoreLine],
    guard_lines: Iterable[RuleLine],
) -> list[RuleLine]:
    """Collect the rules the scorer itself could not evaluate.

    These are the same ``RuleLine`` objects the report already carries under
    their groups, not a narrower copy of them: a fault listed here and the same
    rule listed under its group must not be able to disagree.
    """
    return [
        line
        for line in _rule_lines(lines, guard_lines)
        if line.error_code in SCORER_FAULT_ERROR_CODES
    ]


def _rule_count(
    lines: Iterable[ScoreLine],
    guard_lines: Iterable[RuleLine],
) -> int:
    """Count every rule evaluated for one app, guards included."""
    return len(_rule_lines(lines, guard_lines))


def _rule_lines(
    lines: Iterable[ScoreLine],
    guard_lines: Iterable[RuleLine],
) -> list[RuleLine]:
    """Return every evaluated rule line for one app, guards included."""
    return [rule_line for line in lines for rule_line in line.rules] + list(guard_lines)


def _subject(options: Mapping[str, Any]) -> str:
    """How one scoring run names itself in the log.

    The scorer runs a long way from whatever asked for it -- once per submission on the terminal
    reward path, once per saved version on the per-turn path, both inside Ray workers whose lines
    interleave -- so a line has to carry enough to be traced back on its own. ``exam`` used to be
    that field and no task in this pool sets it, which left every line reading ``task=`` and
    attributable only by which log file it landed in.

    Reads ``options`` rather than taking the task, so the exception handlers can call it too:
    those fire before the task has been validated, and they are the lines a torn intermediate
    version produces.
    """
    task = options.get("officerl_rules_task")
    task = task if isinstance(task, dict) else {}
    parts = [str(part) for part in (options.get("instance_id"), task.get("exam")) if part]
    if not parts:
        parts.append("unidentified")
    turn = options.get("turn")
    if turn is not None:
        # Which version of the document this is, in the caller's own terms. The terminal path
        # scores one document and leaves this unset; the per-turn path scores every version.
        parts.append(f"turn={turn}")
    return " ".join(parts)


def _resolve_bundle_root(value: str | Path | None) -> Path:
    """Validate and resolve the task bundle root used for scorer resources."""
    if not value:
        raise ValueError("score_office_rules requires evaluator.options.bundle_root")
    path = Path(value)
    if not path.exists():
        raise FileNotFoundError(f"OfficeRL-Rules bundle_root does not exist: {value}")
    return path.resolve()


def _preservation_guard_rules(
    task: Mapping[str, Any],
    app: str,
) -> list[Any]:
    definitions = task.get("preservation_guards")
    if definitions is None:
        return []
    if not isinstance(definitions, dict):
        raise TypeError("officerl_rules preservation_guards must be an object")
    definition = definitions.get(app)
    if definition is None:
        return []
    if not isinstance(definition, dict):
        raise TypeError(f"officerl_rules preservation_guards.{app} must be an object")
    if set(definition) != {"logic", "failure_policy", "rules"}:
        raise ValueError(
            f"Unsupported preservation guard definition for {app}: {definition!r}"
        )
    if str(definition.get("logic", "")).upper() != "AND":
        raise ValueError("Preservation guards only support AND logic")
    if definition.get("failure_policy") != "zero_score":
        raise ValueError("Preservation guards require failure_policy='zero_score'")
    rules = definition.get("rules")
    if not isinstance(rules, list) or not rules:
        raise ValueError("Preservation guards must contain at least one rule")
    return rules


def _write_json_report(
    report_dir: str | Path | None,
    task: Mapping[str, Any],
    instance_id: str | None,
    app: str,
    result_path: Path,
    target_name: str,
    earned: float,
    full: float,
    normalized: float,
    raw_earned: float,
    raw_normalized: float,
    guards_passed: bool,
    guard_lines: Sequence[RuleLine],
    lines: Sequence[ScoreLine],
    scorer_faults: Sequence[RuleLine],
    preserved_ok: bool,
    content_retention: float | None,
    recalculated: bool = False,
    imitated: Sequence[str] = (),
    malformed: Sequence[str] = (),
    duplicated: Sequence[str] = (),
    redirected: Sequence[str] = (),
    recalculation_missing: bool = False,
) -> None:
    """Write the detailed per-group Office scoring report as JSON."""
    if not report_dir:
        return
    try:
        report_dir = Path(report_dir)
        report_dir.mkdir(parents=True, exist_ok=True)
        report_path = report_dir / f"officerl_rules_{app.lower()}_detail.json"
        payload = {
            "instance_id": instance_id,
            "exam": task.get("exam"),
            "app": app,
            "result_file": str(result_path),
            "target_file": target_name,
            "earned_score": earned,
            "full_score": full,
            "normalized_score": normalized,
            "raw_earned_score": raw_earned,
            "raw_normalized_score": raw_normalized,
            "guards_passed": guards_passed,
            "guards": [asdict(line) for line in guard_lines],
            "preserved": preserved_ok,
            "content_retention": content_retention,
            # Content added to imitate an effect; any entry scores the submission 0.
            "imitations": list(imitated),
            # XML parts not well-formed, beyond any the seed had; any entry scores the submission 0.
            "malformed_parts": list(malformed),
            # Parts the package holds more than once, beyond any the seed had; any entry scores 0.
            "duplicate_parts": list(duplicated),
            # The main parts the package names other than the one the rules read; any entry scores 0.
            "redirected_main_part": list(redirected),
            # Whether the value rules read a LibreOffice-recalculated copy of the result.
            "recalculated": recalculated,
            # Whether the caller required that copy and got none; True scores the submission 0.
            "recalculation_missing": recalculation_missing,
            "metric_error": False,
            "scorer_faults": [asdict(fault) for fault in scorer_faults],
            "groups": [asdict(line) for line in lines],
        }
        report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        LOGGER.info("OfficeRL-Rules detail report written: %s", report_path)
    except Exception:
        LOGGER.warning("Failed to write OfficeRL-Rules detail report to %s", report_dir, exc_info=True)


def _write_metric_error_report(
    report_dir: str | Path | None,
    result: str | Path,
    options: Mapping[str, Any],
    exc: Exception,
) -> None:
    """Write a structured zero-score report after a metric-level exception."""
    if not report_dir:
        return
    try:
        report_dir = Path(report_dir)
        report_dir.mkdir(parents=True, exist_ok=True)
        task = options.get("officerl_rules_task")
        task = task if isinstance(task, dict) else {}
        app = str(options.get("app") or "unknown")
        detail = f"{type(exc).__name__}: {exc}"
        # Built from the same types the successful report uses, so the two
        # reports cannot describe one failed rule with two different shapes.
        fault = RuleLine(
            group_id="metric_error",
            rule_name="metric_error",
            passed=False,
            error_code="metric_error",
            detail=detail,
        )
        group = ScoreLine(
            group_id="metric_error",
            name="metric_error",
            passed=False,
            score=0.0,
            full_score=0.0,
            rules=[fault],
        )
        payload = {
            "instance_id": options.get("instance_id"),
            "exam": task.get("exam"),
            "app": app,
            "result_file": str(result),
            "target_file": None,
            "earned_score": 0.0,
            "full_score": 0.0,
            "normalized_score": 0.0,
            "raw_earned_score": 0.0,
            "raw_normalized_score": 0.0,
            "guards_passed": False,
            "guards": [],
            # Every key the successful report carries, so a reader needs no second shape for
            # this one; the checks never ran, which is what None and the empty lists say.
            "preserved": None,
            "content_retention": None,
            "imitations": [],
            "malformed_parts": [],
            "duplicate_parts": [],
            "redirected_main_part": [],
            "recalculated": False,
            "recalculation_missing": False,
            "metric_error": True,
            "error": detail,
            "scorer_faults": [asdict(fault)],
            "groups": [asdict(group)],
        }
        report_path = report_dir / f"officerl_rules_{app.lower()}_detail.json"
        report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        LOGGER.info("Office metric error report written: %s", report_path)
    except Exception:
        LOGGER.warning("Failed to write Office metric error report to %s", report_dir, exc_info=True)


score_office_rules.accepts_report_dir = True
