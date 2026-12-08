"""Which officerl_rules rules a task is generated for.

Each goal of a task draws a contract group by its weight in rule_weights.yaml and then a rule
inside it, without repeating a rule within the task, so a pool spreads over the catalog in the
proportions the weights set and a rollout meets rule combinations it has not seen.

Selection happens once per task in the run planner, before any Agent turn. The task workflow only
records the result.

**Rules are drawn by weight.** A rollout group that comes back all-passed or all-failed carries no
advantage; weeding those out is the training side's job (`algorithm.filter_groups` evicts a flat
group and refills the prompt, online against the policy actually running), not the draw's.

A rule with variants is asked as one of them, drawn at random (see ``RuleVariant``). The task is
generated against the rule specification with that variant's parameters pinned, so its bound rule
has to use them.

Group weights are something else: a hand-set mix of *what* a pool asks for. A group is one contract
fragment (``ppt/text_content``), its weight is its share of the draw, and its rules are drawn
uniformly inside it, so adding a rule to a group splits the group's share rather than growing it.
"""

from __future__ import annotations

import math
import random
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping

import yaml

from ..rule_contracts.catalog import RuleContractCatalog
from ..rule_contracts.models import (
    RuleContract,
    rule_contract_as_variant,
    rule_contract_audit_view,
    rule_contract_for_generation,
)
from .plan import OfficeApp

GROUP_WEIGHTED_RULE_SELECTION_ALGORITHM = (
    "per goal, random.choices over contract groups still holding a goal-eligible rule, by group "
    "weight (unlisted groups weigh 1), then random.choice within the group, without replacement"
)


@dataclass(frozen=True)
class RuleSelection:
    """The rules one task must score, and how they were chosen."""

    app: OfficeApp
    task_id: str
    candidate_rule_count: int
    selected_rules: tuple[RuleContract, ...]
    selection_algorithm: str

    @property
    def selected_rule_names(self) -> tuple[str, ...]:
        return tuple(contract.name for contract in self.selected_rules)

    def audit_dict(self) -> dict[str, object]:
        return {
            "app": self.app,
            "task_id": self.task_id,
            "candidate_rule_count": self.candidate_rule_count,
            "task_goals": len(self.selected_rules),
            "selection_algorithm": self.selection_algorithm,
            "selected_rule_names": list(self.selected_rule_names),
            "selected_variants": [contract.variant for contract in self.selected_rules],
            "selected_rules": [rule_contract_audit_view(contract) for contract in self.selected_rules],
        }


def ask_as_variant(contract: RuleContract) -> RuleContract:
    """The contract one task is generated against.

    A rule without variants is asked as it is. Otherwise one variant is drawn, and so is each of
    its pinned values that offers alternatives.
    """
    if not contract.variants:
        return contract
    variant = random.choice(contract.variants)
    return rule_contract_as_variant(
        contract,
        variant.name,
        {key: random.choice(value) if isinstance(value, list) else value for key, value in variant.params.items()},
    )


def goal_eligible_rules(catalog: RuleContractCatalog, app: OfficeApp) -> tuple[RuleContract, ...]:
    """The app's rules a task goal can be built for, in catalog name order.

    Contracts implemented by ``rules_common.py`` are shared machinery rather than a scorable
    outcome. A rule marked ``layout_dependent`` is left out, because its verdict follows the page
    flow an application computed rather than the package, and a rule's ``layout_dependent_params``
    are withdrawn from the schema generation is offered, so no task selects by that flow either.
    The values LibreOffice cannot store, ``libreoffice_unstorable_values``, are withdrawn the same
    way, since every task is generated and verified in LibreOffice.
    """
    return tuple(
        rule_contract_for_generation(contract)
        for contract in catalog.list(app)
        if not contract.implementation.source_file.endswith("/rules_common.py") and not contract.layout_dependent
    )


def sample_rules(
    catalog: RuleContractCatalog, *, app: OfficeApp, task_id: str, task_goals: int, group_weights: Mapping[str, float]
) -> RuleSelection:
    """Draw ``task_goals`` distinct goal-eligible rules for one task.

    Each goal first draws a group by weight and then a rule inside it; a group weighted 0 is never
    drawn. A goal that always fails costs a rollout group nothing: a task's reward is the mean of
    its goals' verdicts and advantages are z-scored per group, so it is an additive constant that
    cancels out of the advantage, and it carries the option value of one day passing.
    """
    candidates = [
        contract for contract in goal_eligible_rules(catalog, app) if group_weights.get(contract.group, 1.0) > 0
    ]
    if len(candidates) < task_goals:
        raise ValueError(
            f"{app} has only {len(candidates)} goal-eligible rules in groups of positive weight, but task_goals={task_goals}"
        )

    remaining: dict[str, list[RuleContract]] = {}
    for contract in candidates:
        remaining.setdefault(contract.group, []).append(contract)

    drawn = []
    for _ in range(task_goals):
        groups = sorted(group for group, rules in remaining.items() if rules)
        rules = remaining[random.choices(groups, [group_weights.get(group, 1.0) for group in groups])[0]]
        drawn.append(rules.pop(random.randrange(len(rules))))

    return RuleSelection(
        app=app,
        task_id=task_id,
        candidate_rule_count=len(candidates),
        selected_rules=tuple(ask_as_variant(contract) for contract in drawn),
        selection_algorithm=GROUP_WEIGHTED_RULE_SELECTION_ALGORITHM,
    )


def eligible_group_weights(
    catalog: RuleContractCatalog, group_weights: Mapping[str, float]
) -> tuple[dict[str, dict[str, float]], dict[str, str]]:
    """Each app's goal-eligible groups with the weight a draw gives them, and each such rule's group.

    A group ``group_weights`` does not list weighs 1, as :func:`sample_rules` draws it; the
    weights are relative within an app. The pool notebook picks its single-goal tasks in these
    proportions and compares each app's goals against them.
    """
    shares, group_of = {}, {}
    for app in ("Excel", "PPT", "Word"):
        rules = goal_eligible_rules(catalog, app)
        shares[app] = {rule.group: group_weights.get(rule.group, 1.0) for rule in rules}
        group_of.update({rule.name: rule.group for rule in rules})
    return shares, group_of


def load_group_weights(path: Path, catalog: RuleContractCatalog) -> dict[str, float]:
    """Read a YAML file of apps, each mapping its contract groups to non-negative weights.

    The file nests groups under their app (``ppt:`` then ``text_content: 2.8``), and the result is
    keyed by group (``ppt/text_content``). Only the groups a run changes need listing; the rest
    weigh 1. A name that is not a group of the catalog, or one listed twice, fails the run rather
    than silently leaving the weight it meant to set at something else.
    """
    data = yaml.load(path.read_text(encoding="utf-8"), Loader=_UniqueKeyLoader)
    if not isinstance(data, dict) or not all(isinstance(groups, dict) for groups in data.values()):
        raise ValueError(f"{path}: rule weights must map each app to a mapping of group to weight")

    weights = {f"{app}/{group}": weight for app, groups in data.items() for group, weight in groups.items()}
    unknown = sorted(set(weights) - catalog.groups())
    if unknown:
        raise ValueError(f"{path}: not contract groups: {', '.join(unknown)}")

    for group, weight in weights.items():
        if isinstance(weight, bool) or not isinstance(weight, (int, float)) or not math.isfinite(weight) or weight < 0:
            raise ValueError(f"{path}: the weight of {group} must be a non-negative number, got {weight!r}")
    return {group: float(weight) for group, weight in weights.items()}


class _UniqueKeyLoader(yaml.SafeLoader):
    """``yaml.SafeLoader``, except that a key repeated in one mapping is an error.

    PyYAML keeps the last of two equal keys, so a group copied and edited without renaming would
    take the second weight while the first line still reads as the one in force.
    """

    def construct_mapping(self, node, deep=False):
        seen = set()
        for key_node, _ in node.value:
            key = self.construct_object(key_node, deep=deep)
            if key in seen:
                raise ValueError(f"line {key_node.start_mark.line + 1}: {key!r} is listed twice")
            seen.add(key)
        return super().construct_mapping(node, deep=deep)
