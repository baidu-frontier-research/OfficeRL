#!/usr/bin/env python3
from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from math import isfinite
from types import MappingProxyType
from typing import Any, Self


_RULE_DEFINITION_FIELDS = frozenset({"name", "params", "id", "error_message"})
_RULE_GROUP_DEFINITION_FIELDS = frozenset({"rules", "full_score", "logic"})
_APP_RULE_DEFINITION_FIELDS = frozenset({"groups"})


@dataclass(frozen=True)
class RuleDefinition:
    """One canonical Office scoring rule loaded from task JSON."""

    name: str
    params: Mapping[str, Any]
    id: str
    error_message: str

    def number(self: Self, name: str) -> float | None:
        """Return an explicitly finite numeric parameter, excluding booleans."""
        value = self.params.get(name)
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return None
        try:
            number = float(value)
        except OverflowError:
            return None
        return number if isfinite(number) else None

    def integer(self: Self, name: str, *, minimum: int) -> int | None:
        """Return an integer parameter no smaller than ``minimum``."""
        value = self.params.get(name)
        if isinstance(value, bool) or not isinstance(value, int) or value < minimum:
            return None
        return value

    def boolean(
        self: Self,
        name: str,
        *,
        default: bool | None,
    ) -> bool | None:
        """Return a boolean parameter, using ``default`` only when absent."""
        value = self.params[name] if name in self.params else default
        return value if isinstance(value, bool) else None


def rule_definition_from_mapping(value: Mapping[str, Any]) -> RuleDefinition:
    if not isinstance(value, Mapping):
        raise TypeError(
            f"OfficeRL-Rules rule must be an object, got {type(value).__name__}"
        )
    if set(value) != _RULE_DEFINITION_FIELDS:
        raise ValueError(
            "OfficeRL-Rules rule fields must be exactly: "
            "name, params, id, error_message"
        )
    name = value["name"]
    if not isinstance(name, str):
        raise TypeError("OfficeRL-Rules rule name must be a string")
    if not name or name != name.strip():
        raise ValueError(
            "OfficeRL-Rules rule name must be nonempty without surrounding whitespace"
        )
    params = value["params"]
    if not isinstance(params, Mapping):
        raise TypeError(f"OfficeRL-Rules rule {name!r} params must be an object")
    rule_id = value["id"]
    if not isinstance(rule_id, str):
        raise TypeError(f"OfficeRL-Rules rule {name!r} id must be a string")
    if not rule_id or rule_id != rule_id.strip():
        raise ValueError(
            f"OfficeRL-Rules rule {name!r} id must be nonempty without surrounding "
            "whitespace"
        )
    error_message = value["error_message"]
    if not isinstance(error_message, str):
        raise TypeError(f"OfficeRL-Rules rule {name!r} error_message must be a string")
    if not error_message or error_message != error_message.strip():
        raise ValueError(
            f"OfficeRL-Rules rule {name!r} error_message must be nonempty without "
            "surrounding whitespace"
        )
    return RuleDefinition(
        name=name,
        params=MappingProxyType(dict(params)),
        id=rule_id,
        error_message=error_message,
    )


@dataclass(frozen=True)
class RuleGroupDefinition:
    """A scored group of canonical Office rules.

    A group always carries at least one rule. An empty group has no defined
    verdict -- ``all([])`` would award the full score for asserting nothing --
    so it is rejected while loading instead of scored.
    """

    rules: tuple[RuleDefinition, ...]
    full_score: float
    logic: str


def rule_group_definition_from_mapping(
    value: Mapping[str, Any],
) -> RuleGroupDefinition:
    if not isinstance(value, Mapping):
        raise TypeError(
            f"OfficeRL-Rules rule group must be an object, got {type(value).__name__}"
        )
    if set(value) != _RULE_GROUP_DEFINITION_FIELDS:
        raise ValueError(
            "OfficeRL-Rules rule group fields must be exactly: rules, full_score, logic"
        )
    raw_rules = value["rules"]
    if not isinstance(raw_rules, list):
        raise TypeError("OfficeRL-Rules rule group rules must be a list")
    if not raw_rules:
        raise ValueError("OfficeRL-Rules rule group must contain at least one rule")
    logic = value["logic"]
    if logic not in ("AND", "OR"):
        raise ValueError(f"Unsupported officerl_rules group logic: {logic!r}")
    raw_full_score = value["full_score"]
    if isinstance(raw_full_score, bool) or not isinstance(
        raw_full_score,
        (int, float),
    ):
        raise TypeError(
            f"OfficeRL-Rules rule group full_score must be a number, "
            f"got {type(raw_full_score).__name__}"
        )
    try:
        full_score = float(raw_full_score)
    except OverflowError as exc:
        raise ValueError(
            f"Invalid officerl_rules group full_score: {raw_full_score!r}"
        ) from exc
    if not isfinite(full_score) or full_score < 0:
        raise ValueError(f"Invalid officerl_rules group full_score: {full_score!r}")
    return RuleGroupDefinition(
        rules=tuple(rule_definition_from_mapping(rule) for rule in raw_rules),
        full_score=full_score,
        logic=logic,
    )


def rule_groups_from_mapping(
    value: Mapping[str, Any],
) -> tuple[RuleGroupDefinition, ...]:
    if not isinstance(value, Mapping):
        raise TypeError(
            f"Office app rule definition must be an object, got {type(value).__name__}"
        )
    if set(value) != _APP_RULE_DEFINITION_FIELDS:
        raise ValueError("Office app rule definition fields must be exactly: groups")
    raw_groups = value["groups"]
    if not isinstance(raw_groups, list):
        raise TypeError("Office app rule groups must be a list")
    if not raw_groups:
        raise ValueError("Office app rule definition must contain at least one group")
    return tuple(
        rule_group_definition_from_mapping(group) for group in raw_groups
    )
