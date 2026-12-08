"""Deterministic rule verification: a task's rules fail on the initial document, and pass on the gold document edited
from it, on each file as written and as LibreOffice saves it.

Each error is a {problem, evidence} dict. ``problem`` is the verdict the pipeline gates on. ``evidence``
names the failing rule, the file and parameters it was asked on, and the rule's specification semantics,
because a rule reports pass or fail and nothing else, and a Generator cannot repair what it is only told is
false. A failure about the check as a whole, which no single rule's semantics explain, is its own evidence.
"""

from __future__ import annotations

import json
import logging
import shutil
import tempfile
from dataclasses import asdict
from pathlib import Path
from typing import Any

from ..rule_contracts.catalog import RuleContractCatalog
from .task_spec import FinalTaskSpec, ScoredRule, rule_signature

#: The saves a round trip scores, in order: LibreOffice saving the artifact unchanged, and saving
#: that file again once reopened. A policy working in LibreOffice saves, reopens and saves again as a
#: matter of course, so a change has to survive LibreOffice reading back what it wrote.
LIBREOFFICE_SAVES = ("libreoffice", "libreoffice_reopened")


def compile_rule_groups(task_spec: FinalTaskSpec) -> list[dict[str, Any]]:
    """Compile exactly one equal-weight AND group for every final goal."""
    return [
        {
            "full_score": 1.0,
            "logic": "AND",
            "rules": [
                {
                    "name": rule.rule_name,
                    "params": dict(rule.params),
                    "error_message": rule.error_message,
                    "id": rule.rule_id,
                }
                for rule in goal.rules
            ],
        }
        for goal in task_spec.goals
    ]


def verify_rule_behavior(
    *,
    app: str,
    initial_path: Path,
    task_spec: FinalTaskSpec,
    catalog: RuleContractCatalog,
    gold_path: Path | None = None,
    libreoffice_round_trip: bool = True,
    logger: logging.Logger | None = None,
) -> dict[str, Any]:
    """Verify every rule fails on the initial document or, given a gold document, passes on the gold document.

    The gold document is edited from an initial document already verified false and then frozen, so its check scores the
    gold document alone. With ``libreoffice_round_trip`` the check also scores the artifact as LibreOffice saves
    it unchanged, and as it saves that file again once reopened, because that is the file training
    scores: the policy may edit in LibreOffice, so its submission is the initial document after LibreOffice's saves plus
    its edit. A rule a saved initial document already passes would be done by saving alone, and one a saved
    gold document fails asks for something LibreOffice does not keep, so a policy working in LibreOffice could
    never pass it. Both reject the task.
    """
    from officerl_rules.engine import RULE_REGISTRIES_BY_APP, ScoreContext, score_app
    from officerl_rules.models import RuleDefinition
    from officerl_rules.ooxml import OpenXmlPackage
    from officerl_rules.osworld_metric import score_office_rules

    from ..office.renderer import resave_office_file_in_place

    is_gold = gold_path is not None
    label, source = ("gold", gold_path) if is_gold else ("initial", initial_path)
    definition = {"groups": compile_rule_groups(task_spec)}
    task = {"target_files": {app: {"name": initial_path.name}}, "rules": {app: definition}}
    scored_rules = task_spec.scored_rules()  # one group per goal and one rule per entry, in this order

    # The initial document is the file a published task starts from, so it is the seed every artifact is scored against --
    # as training scores a submission against the task's initial file.
    seed = initial_path.read_bytes()

    # 1. Score the artifact alone in a bundle of its own, rule by rule and by the public metric; with the round trip,
    #    also as LibreOffice saves it unchanged and as it saves that file again once reopened.
    saved, round_trip_errors = {}, []
    with tempfile.TemporaryDirectory(prefix=f"taskgen-{label}-check-") as directory:

        def score(name: str, path: Path) -> tuple[list[Any], list[Any], float]:
            bundle = Path(directory) / f"{name}_bundle"
            bundle.mkdir()
            target = bundle / initial_path.name
            shutil.copy2(path, target)
            lines = score_app(app, definition, target, ScoreContext(bundle, task, result_path=target, seed=seed))
            return (
                lines,
                [rule for line in lines for rule in line.rules],
                float(
                    score_office_rules(
                        str(target), app=app, bundle_root=str(bundle), officerl_rules_task=task, seed=seed
                    )
                ),
            )

        lines, results, metric_score = score(label, source)

        previous = source
        for save in LIBREOFFICE_SAVES if libreoffice_round_trip else ():
            copy = Path(directory) / f"{label}_{save}" / source.name
            copy.parent.mkdir()
            shutil.copy2(previous, copy)
            try:
                resave_office_file_in_place(copy, logger=logger)
            except RuntimeError as exc:
                round_trip_errors.append(_error(f"LibreOffice could not save the {label} document unchanged: {exc}"))
                break
            saved[save] = (copy, *score(f"{label}_{save}", copy))
            previous = copy

    # 2. Each rule: fails on the initial document, which must hold the object a property rule sets a property of; passes on
    #    the gold document.
    rows, errors = [], []
    with OpenXmlPackage(initial_path) as package:
        for scored_rule, result in zip(scored_rules, results, strict=True):
            location, passed = scored_rule.rule_id, bool(result.passed)
            row = {
                "rule_id": location,
                "signature": rule_signature(scored_rule),
                "rule_name": scored_rule.rule_name,
                "params": dict(scored_rule.params),
                "passed": passed,
                "error_code": result.error_code,
            }
            if result.error_code is not None:
                errors.append(_error(f"{location} {label} evaluation failed with {result.error_code}: {result.detail}"))

            if is_gold:
                if not passed:
                    errors.append(
                        _error(
                            f"{location} must be true on the gold document, got False",
                            _evidence(app, catalog, scored_rule, "gold document", gold_path),
                        )
                    )
            else:
                # A property rule fails on an initial document without the object it sets a property of as much as on one where
                # the property is wrong, so failing alone verifies nothing about the property the task asks to change (see
                # ``RuleSpec.target``). The object has to be in the initial document, in a form the application reads.
                spec = RULE_REGISTRIES_BY_APP[app][scored_rule.rule_name]
                row["initial_target_present"] = spec.target is None or bool(
                    spec.target(
                        package,
                        RuleDefinition(
                            name=scored_rule.rule_name,
                            params=dict(scored_rule.params),
                            id=location,
                            error_message=scored_rule.error_message,
                        ),
                    )
                )
                if not row["initial_target_present"]:
                    errors.append(
                        _error(
                            f"{location}: the initial document lacks the object {scored_rule.rule_name} sets a property of. "
                            f"Required: {' '.join(spec.target.__doc__.split())} Build that object into the initial document "
                            "in the form Office writes it, so the rule fails because of the property the "
                            "instruction asks to change.",
                            _evidence(app, catalog, scored_rule, "initial document", initial_path),
                        )
                    )
                if passed:
                    errors.append(
                        _error(
                            f"{location} must be false on the initial document, got True",
                            _evidence(app, catalog, scored_rule, "initial document", initial_path),
                        )
                    )
            rows.append(row)

    # 3. The gold document's public score: once every rule holds it must be 1.0, since the whole-file integrity checks
    #    (preservation, anti-imitation) read the file too.
    if is_gold and all(row["passed"] for row in rows) and metric_score != 1.0:
        errors.append(
            _error(
                f"The gold document's public score is {metric_score} though every rule holds: a whole-file "
                "integrity check rejects the file."
            )
        )

    # 4. The LibreOffice round trip. Rule specifications already withdraw from generation what LibreOffice is known not
    #    to store; this is the check that holds for the task actually built. Each rule must still fail
    #    on both saves of the initial document -- a LibreOffice save writes some settings into every file, and rewrites
    #    others to the form a rule asks for -- and still pass on both saves of the gold document, which also catches a
    #    gold document written in a form LibreOffice drops though the same change in LibreOffice's own form survives,
    #    and a change LibreOffice writes but does not read back. The public score of the saved gold document must stay
    #    1.0 as well, since the whole-file integrity checks read the saved file too.
    round_trip_rows = []
    if len(saved) == len(LIBREOFFICE_SAVES):
        for index, scored_rule in enumerate(scored_rules):
            location, originally = scored_rule.rule_id, bool(results[index].passed)
            passed = {save: bool(saved[save][2][index].passed) for save in LIBREOFFICE_SAVES}
            round_trip_rows.append(
                {
                    "rule_id": location,
                    "rule_name": scored_rule.rule_name,
                    f"{label}_passed": passed["libreoffice"],
                    f"{label}_passed_reopened": passed["libreoffice_reopened"],
                }
            )

            if not is_gold:
                save = next((save for save in LIBREOFFICE_SAVES if passed[save]), None)
                if not originally and save is not None:
                    when = (
                        "when LibreOffice saves it unchanged"
                        if save == "libreoffice"
                        else ("once LibreOffice has saved it, reopened it and saved it again")
                    )
                    round_trip_errors.append(
                        _error(
                            f"{location} becomes true on the initial document {when}, so a policy would pass it "
                            f"by saving alone. LibreOffice writes or rewrites what "
                            f"{scored_rule.rule_name} reads here; build the requirement on a property "
                            f"LibreOffice keeps as the initial document states it.",
                            _evidence(
                                app,
                                catalog,
                                scored_rule,
                                f"initial document after a LibreOffice save ({save})",
                                saved[save][0],
                            ),
                        )
                    )
            elif originally and not passed["libreoffice"]:
                round_trip_errors.append(
                    _error(
                        f"{location} holds on the gold document but not once LibreOffice saves it "
                        f"unchanged, so LibreOffice does not keep the change as the gold document wrote it. "
                        "Make the change the way LibreOffice itself stores it; a requirement "
                        "LibreOffice cannot store in any form cannot be solved in LibreOffice.",
                        _evidence(
                            app, catalog, scored_rule, "gold document after a LibreOffice save", saved["libreoffice"][0]
                        ),
                    )
                )
            elif originally and not passed["libreoffice_reopened"]:
                round_trip_errors.append(
                    _error(
                        f"{location} holds on the gold document as LibreOffice saves it but not once that "
                        f"file is reopened and saved again, so LibreOffice writes the change "
                        "but does not read it back. A policy that saves twice loses it; a requirement "
                        "LibreOffice cannot keep across its own saves cannot be solved in "
                        "LibreOffice.",
                        _evidence(
                            app,
                            catalog,
                            scored_rule,
                            "gold document after LibreOffice saved it, reopened it and saved it again",
                            saved["libreoffice_reopened"][0],
                        ),
                    )
                )

        if is_gold and metric_score == 1.0 and not round_trip_errors:
            fallen = next((save for save in LIBREOFFICE_SAVES if saved[save][3] != 1.0), None)
            if fallen is not None:
                round_trip_errors.append(
                    _error(
                        f"The gold document's public score falls from 1.0 to {saved[fallen][3]} "
                        f"after a LibreOffice save ({fallen}), though every rule still holds: "
                        "a whole-file integrity check rejects the saved file."
                    )
                )

    errors.extend(round_trip_errors)
    return {
        "public_metric_score": metric_score,
        "groups": [asdict(line) for line in lines],
        "rules": rows,
        "libreoffice_round_trip": round_trip_rows,
        "errors": errors,
    }


def _error(problem: str, evidence: str | None = None) -> dict[str, str]:
    return {"problem": problem, "evidence": evidence or problem}


def _evidence(app: str, catalog: RuleContractCatalog, rule: ScoredRule, label: str, package: Path) -> str:
    """Say what the failing rule checks, as the reason a Generator can act on.

    The rule, the file and the parameters it was asked on, then its specification semantics: what it
    selects, what it checks, and the edge cases that decide a verdict, so the Generator can see which
    of them the artifact misses.
    """
    semantics = catalog.get(app, rule.rule_name).semantics
    lines = [
        f"{rule.rule_name} on the {label} {package.name}, parameters "
        f"{json.dumps(dict(rule.params), ensure_ascii=False, sort_keys=True)}",
        f"  selector: {semantics.selector}",
        f"  check: {semantics.assertion}",
    ]
    if semantics.edge_cases:
        lines += ["  edge cases:", *(f"    - {case}" for case in semantics.edge_cases)]
    return "\n".join(lines)
