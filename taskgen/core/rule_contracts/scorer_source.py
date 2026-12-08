"""The scorer source a rule runs, gathered for the agents to read: its entry point, every officerl_rules function
it reaches and every module-level constant those read."""

from __future__ import annotations

import ast
import inspect
import textwrap
from collections.abc import Callable, Sequence
from functools import cache
from pathlib import Path
from types import CodeType
from typing import Any

from .models import OFFICERL_RULES_ROOT, RuleContract, rule_bindings

SHARED_HELPER_SOURCE_FILES = frozenset({"officerl_rules/ooxml.py", "officerl_rules/rules_common.py"})


def rule_implementation_source_bundle(contracts: Sequence[RuleContract]) -> dict[str, Any]:
    """Return the scorer source for selected rules plus shared helpers, once each.

    Each rule carries every function transitively reachable from its registered
    entry point plus every module-level constant those functions read, so no
    part of the decision is hidden behind an unexpanded name. The ``ooxml`` /
    ``rules_common`` definitions those chains bottom out in are emitted once for
    the whole bundle instead of once per rule.
    """
    rules, shared = [], {}
    for contract in contracts:
        code, dependencies = _implementation_source((contract.app, contract.name))
        rule_dependencies, shared_helpers_used = [], []
        for position, entry in dependencies:
            if entry["source_file"] in SHARED_HELPER_SOURCE_FILES:
                shared[position] = entry
                shared_helpers_used.append(entry["name"])
            else:
                rule_dependencies.append(dict(entry))

        implementation = contract.implementation
        rules.append(
            {
                "rule_name": contract.name,
                "function": implementation.function,
                "source_file": implementation.source_file,
                "adapter": implementation.adapter,
                "bound_arguments": list(implementation.bound_arguments),
                "code": code,
                "rule_dependencies": rule_dependencies,
                "shared_helpers_used": shared_helpers_used,
            }
        )

    return {"rules": rules, "shared_helpers": [dict(shared[position]) for position in sorted(shared)]}


@cache
def _implementation_source(key: tuple[str, str]) -> tuple[str, tuple[tuple[tuple[str, int], dict[str, str]], ...]]:
    """Walk the whole officerl_rules call graph below one registered entry point: the functions a rule
    calls and the module-level constants those read, since its behavior depends on both.

    Breadth-first, so each definition is recorded at its shortest distance from
    the entry point and the emitted order follows the chain outwards. Returns the entry point's
    code and each definition as ((source_file, source_line), {kind, name, source_file, code}).
    """
    implementation, check_func = rule_bindings()[
        key
    ]  # an entry point inside officerl_rules, checked when the catalog loads
    code = _officerl_rules_function_source(check_func)[2]
    constants = _module_level_constants()

    entries: dict[tuple[str, int], tuple[int, dict[str, str]]] = {}
    visited, frontier, call_depth = {check_func}, [check_func], 0
    while frontier:
        call_depth += 1
        next_frontier = []
        for current in frontier:
            names = _resolved_names(current)
            for name in names:
                if name in constants:
                    source_file, source_line, constant_code = constants[name]
                    entries.setdefault(
                        (source_file, source_line),
                        (
                            call_depth,
                            {"kind": "constant", "name": name, "source_file": source_file, "code": constant_code},
                        ),
                    )

            for value in _referenced_functions(
                current, implementation.bound_arguments if current is check_func else ()
            ):
                if value in visited:
                    continue
                visited.add(value)
                source = _officerl_rules_function_source(value)
                if source is None:  # outside officerl_rules: not shown, and not walked any further
                    continue
                source_file, source_line, dependency_code = source
                entries.setdefault(
                    (source_file, source_line),
                    (
                        call_depth,
                        {
                            "kind": "function",
                            "name": value.__name__,
                            "source_file": source_file,
                            "code": dependency_code,
                        },
                    ),
                )
                next_frontier.append(value)
        frontier = next_frontier

    return code, tuple(
        (position, entry) for position, (_, entry) in sorted(entries.items(), key=lambda item: (item[1][0], *item[0]))
    )


@cache
def _module_level_constants() -> dict[str, tuple[str, int, str]]:
    """Index officerl_rules module-level constants by name.

    No name means two things: the only ones bound in more than one file are each module's rule registration,
    which no rule reads, and SharedDefinitionTests keeps it that way.
    """
    index = {}
    for path in sorted(OFFICERL_RULES_ROOT.rglob("*.py")):
        text = path.read_text(encoding="utf-8")
        source_file, lines = (
            (Path("officerl_rules") / path.relative_to(OFFICERL_RULES_ROOT)).as_posix(),
            text.splitlines(keepends=True),
        )
        for node in ast.parse(text).body:
            targets = (
                node.targets
                if isinstance(node, ast.Assign)
                else [node.target]
                if isinstance(node, ast.AnnAssign)
                else []
            )
            for target in targets:
                if isinstance(target, ast.Name):
                    index[target.id] = (
                        source_file,
                        node.lineno,
                        "".join(lines[node.lineno - 1 : node.end_lineno]).strip(),
                    )
    return index


def _referenced_functions(
    function: Callable[..., Any], bound_arguments: Sequence[Any] = ()
) -> list[Callable[..., Any]]:
    """Return the functions one function body resolves or is handed.

    A function can reach a helper without naming it in its body: as a default
    argument (``select=scoped_drawings``), whose value is bound when the
    ``def`` runs, or, for an entry point, as one of the ``bound_arguments`` its
    registration passes. Those are read alongside the names the body resolves.

    A helper behind a decorator such as ``functools.cache`` is not a function
    itself, so the one it wraps is taken instead; that is where the behavior
    the rule depends on is written.
    """
    defaults = (*(function.__defaults__ or ()), *(function.__kwdefaults__ or {}).values())
    found = []
    for value in (*_resolved_names(function).values(), *defaults, *bound_arguments):
        value = value if inspect.isfunction(value) else inspect.unwrap(value)
        if inspect.isfunction(value):
            found.append(value)
    return found


def _resolved_names(function: Callable[..., Any]) -> dict[str, Any]:
    """Return the names one function body reads from outside itself.

    ``inspect.getclosurevars`` reads only the function's own code object, and a
    comprehension or a generator expression is compiled into a code object of
    its own, so the names it reads have to be gathered from those as well. A
    rule that decides inside ``any(...)`` or ``all(...)`` reaches its helpers
    only from there, and without this it would carry none of them.
    """
    closure_vars = inspect.getclosurevars(function)
    resolved = {**closure_vars.globals, **closure_vars.nonlocals}
    for name in _nested_names(function.__code__):
        if name not in resolved and name in function.__globals__:
            resolved[name] = function.__globals__[name]
    return resolved


def _nested_names(code: CodeType) -> set[str]:
    """Return every name the code objects nested inside one body reference."""
    names = set(code.co_names)
    for constant in code.co_consts:
        if isinstance(constant, CodeType):
            names |= _nested_names(constant)
    return names


def _officerl_rules_function_source(function: Callable[..., Any]) -> tuple[str, int, str] | None:
    """A function's (source_file, source_line, code), or None for one outside officerl_rules."""
    source_name = inspect.getsourcefile(function)
    if source_name is None or not Path(source_name).resolve().is_relative_to(OFFICERL_RULES_ROOT):
        return None

    lines, source_line = inspect.getsourcelines(function)
    return (
        (Path("officerl_rules") / Path(source_name).resolve().relative_to(OFFICERL_RULES_ROOT)).as_posix(),
        source_line,
        textwrap.dedent("".join(lines)).strip(),
    )
