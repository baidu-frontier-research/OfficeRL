"""What a real document must already hold for a goal of a contract group to be asked of it.

A rule that sets a property of an object -- a table's cell fill, a chart's legend, a picture's
crop -- is verified false on the initial document only with that object in it, so a group is asked of a
doc only when the document holds what the group's rules read (real_doc_requirements.yaml). Where it
does not, the group's weight is multiplied by ``otherwise``: 0 never asks it, and a factor above 0
keeps the group's creating rules ("insert a table", "add a chart") in reach at a lower rate.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Mapping

import yaml

from taskgen.core.rule_contracts.catalog import RuleContractCatalog


@dataclass(frozen=True)
class DocRequirement:
    """What a real document must hold for one group to be asked of it, and the factor its weight takes when it does not."""

    needs: Mapping[str, int]
    otherwise: float


def load_doc_requirements(path: Path, catalog: RuleContractCatalog) -> dict[str, DocRequirement]:
    """Read real_doc_requirements.yaml: apps, each mapping its contract groups to ``needs`` and ``otherwise``.

    Keyed by group (``ppt/table_format``) like ``load_group_weights``, and as strict: an unknown group, a key
    listed twice, a count that is not a positive integer, or a factor outside [0, 1] fails the run.
    """
    data = yaml.load(path.read_text(encoding="utf-8"), Loader=_UniqueKeyLoader)
    if not isinstance(data, dict) or not all(isinstance(groups, dict) for groups in data.values()):
        raise ValueError(f"{path}: doc requirements must map each app to a mapping of group to requirement")

    requirements = {}
    for app, groups in data.items():
        for group, entry in groups.items():
            name = f"{app}/{group}"
            if (
                not isinstance(entry, dict)
                or set(entry) != {"needs", "otherwise"}
                or not isinstance(entry["needs"], dict)
            ):
                raise ValueError(f"{path}: {name} must give exactly `needs` (a mapping) and `otherwise`")
            if not all(
                isinstance(count, int) and not isinstance(count, bool) and count > 0
                for count in entry["needs"].values()
            ):
                raise ValueError(f"{path}: every count {name} needs must be a positive integer")
            otherwise = entry["otherwise"]
            if isinstance(otherwise, bool) or not isinstance(otherwise, (int, float)) or not 0 <= otherwise <= 1:
                raise ValueError(f"{path}: the `otherwise` factor of {name} must lie in [0, 1], got {otherwise!r}")
            requirements[name] = DocRequirement(needs=dict(entry["needs"]), otherwise=float(otherwise))

    unknown = sorted(set(requirements) - catalog.groups())
    if unknown:
        raise ValueError(f"{path}: not contract groups: {', '.join(unknown)}")
    return requirements


def doc_group_weights(
    group_weights: Mapping[str, float], requirements: Mapping[str, DocRequirement], measures: Mapping[str, int]
) -> dict[str, float]:
    """The group weights one real document is asked by: each group's weight, times its ``otherwise`` factor where the document
    falls short of what the group needs. A group the weights do not list weighs 1, as ``sample_rules`` draws it."""
    weights = dict(group_weights)
    for group, requirement in requirements.items():
        if any(measures.get(name, 0) < count for name, count in requirement.needs.items()):
            weights[group] = group_weights.get(group, 1.0) * requirement.otherwise
    return weights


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
