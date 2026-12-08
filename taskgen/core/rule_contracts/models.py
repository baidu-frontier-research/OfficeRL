"""A reviewed rule contract: what an officerl_rules rule checks and with which parameters, parsed from its
committed fragment, and the views of it the agents and the audit are given."""

from __future__ import annotations

import inspect
import json
import re
from dataclasses import dataclass, field, replace
from functools import cache
from pathlib import Path
from typing import Annotated, Any, Callable, Mapping

from jsonschema import Draft202012Validator
from pydantic import Field

from officerl_rules import excel_rules, ppt_rules, word_rules

from ..schema import NonEmptyText, StrictModel

JSON_SCHEMA_TYPES = frozenset({"array", "boolean", "integer", "null", "number", "object", "string"})
RULE_NAME_PATTERN = r"^[a-z][a-z0-9_]*$"
#: The officerl_rules package; a rule's source file is recorded relative to it (officerl_rules/excel_rules/...).
OFFICERL_RULES_ROOT = Path(inspect.getsourcefile(excel_rules) or "").resolve().parent.parent


class RuleSemantics(StrictModel):
    """Human-readable behavior established by reviewing the scorer source."""

    selector: NonEmptyText
    assertion: NonEmptyText
    edge_cases: tuple[NonEmptyText, ...]


class RuleVariant(StrictModel):
    """One way a rule is asked, pinning some of its parameters.

    A task generated for a rule draws values for its parameters, and a generator
    left to draw them alone settles on the same few -- every arrowhead a triangle
    at the tail, every crop off the left edge. A variant names one of the ways the
    rule is asked, so generation can spread a rule's tasks over all of them. A
    value that is a list offers alternatives, and each task is given one of them.
    """

    name: NonEmptyText
    params: dict[str, Any]


@dataclass(frozen=True)
class RuleImplementation:
    """The officerl_rules registration behind a rule name, read from its ``RuleSpec``."""

    function: str
    source_file: str
    adapter: str
    bound_arguments: tuple[Any, ...] = ()


@dataclass(frozen=True)
class RuleContract:
    """One strict persona-side description of an officerl_rules predicate. The catalog is loaded once
    and shared, so a contract is never changed in place: the functions below return changed copies."""

    app: str
    name: str
    #: The contract fragment the rule is committed in, as its path under the contracts root
    #: without the suffix (``ppt/text_content``). Sampling weights are set per group.
    group: str
    params_schema: dict[str, Any]
    semantics: RuleSemantics
    implementation: RuleImplementation
    variants: tuple[RuleVariant, ...] = ()
    #: The variant a task was asked as, set only on the copy :func:`rule_contract_as_variant`
    #: returns; a contract loaded from the catalog is every variant at once.
    variant: str = ""
    #: Whether the verdict turns on how an application lays the document out -- where pages
    #: break, how slides are fitted -- which the stored package records at most as a hint the
    #: last application to save it left behind. The scorer's answer can then differ from the page
    #: a user sees, so no new task goal is built for such a rule; it stays scorable for tasks that
    #: already carry it.
    layout_dependent: bool = False
    #: The parameters that select by laid-out position (``page_index``) on a rule that is
    #: otherwise decided by the package. The rule stays eligible, and generation is offered its
    #: schema without them (:func:`rule_contract_for_generation`).
    layout_dependent_params: tuple[str, ...] = ()
    #: Parameter values naming a feature LibreOffice cannot store, or one it writes into every file
    #: it saves, so a task asking for it could not be done in LibreOffice or would be done by saving
    #: alone. Generation is offered the schema with these values withdrawn
    #: (:func:`rule_contract_for_generation`). A rule LibreOffice cannot store at all has no
    #: contract, since every task is generated and verified in LibreOffice.
    libreoffice_unstorable_values: dict[str, tuple[Any, ...]] = field(default_factory=dict)

    @property
    def recalculated(self) -> bool:
        """Whether the rule reads what only an application computes, so it is judged on a file
        LibreOffice has recalculated.

        Read from the rule's officerl_rules registration (``RuleSpec.recalculated``) rather than
        stated here, because the same fact decides two things that must agree: generation resaves
        the initial document and the gold document through LibreOffice before verifying the rule,
        and training scores the rule on a recalculated copy of the policy's file. One statement of
        it is what keeps a rule from being verified on one kind of file and rewarded on another.
        """
        from officerl_rules.engine import RULE_REGISTRIES_BY_APP

        return RULE_REGISTRIES_BY_APP[self.app][self.name].recalculated


class _RuleContractFragmentEntry(StrictModel):
    name: NonEmptyText
    params_schema: dict[str, Any]
    semantics: RuleSemantics
    variants: tuple[RuleVariant, ...] = ()
    layout_dependent: bool = False
    layout_dependent_params: tuple[NonEmptyText, ...] = ()
    libreoffice_unstorable_values: dict[str, tuple[Any, ...]] = Field(default_factory=dict)


class _RuleContractFragment(StrictModel):
    app: NonEmptyText
    contracts: Annotated[tuple[_RuleContractFragmentEntry, ...], Field(min_length=1)]


def rule_contract_prompt_view(contract: RuleContract) -> dict[str, Any]:
    """Return the exact selected-rule semantics that Agents are allowed to see."""
    semantics = contract.semantics
    return {
        "rule_name": contract.name,
        "params_schema": _plain(contract.params_schema),
        "semantics": {
            "selector": semantics.selector,
            "assertion": semantics.assertion,
            "edge_cases": list(semantics.edge_cases),
        },
    }


def rule_contract_audit_view(contract: RuleContract) -> dict[str, Any]:
    """Return the complete reviewed contract snapshot for Python-owned audit."""
    prompt_view, implementation = rule_contract_prompt_view(contract), contract.implementation
    view = {
        "app": contract.app,
        "rule_name": contract.name,
        "recalculated": contract.recalculated,
        "params_schema": prompt_view["params_schema"],
        "semantics": prompt_view["semantics"],
        "implementation": {
            "function": implementation.function,
            "source_file": implementation.source_file,
            "adapter": implementation.adapter,
            "bound_arguments": _plain(implementation.bound_arguments),
        },
    }
    if contract.variant:
        view["variant"] = contract.variant
    return view


def rule_contract_as_variant(contract: RuleContract, variant: str, params: Mapping[str, Any]) -> RuleContract:
    """The contract as one task sees it, with a variant's parameters pinned to drawn values.

    A pinned parameter becomes required and its schema admits only the drawn
    value, so the generator is shown the pin and a task that ignores it fails
    the same validation as any other malformed rule.
    """
    schema = _plain(contract.params_schema)
    for key, value in params.items():
        definition = schema["properties"][key]
        definition.pop("default", None)
        definition["enum"] = [value]
        definition["description"] = (
            f"{definition['description']} Pinned for this task to {json.dumps(value, ensure_ascii=False)}."
        )
    schema["required"] = [*schema["required"], *(key for key in params if key not in schema["required"])]
    return replace(contract, params_schema=schema, variant=variant)


def rule_contract_for_generation(contract: RuleContract) -> RuleContract:
    """The contract a task is generated against: its layout-dependent parameters and its LibreOffice-unstorable
    values withdrawn, so a task stating one fails the same validation as any other value outside the schema.

    A withdrawn parameter leaves ``properties``. A withdrawn value is taken out of an enumerated parameter's
    enum, or its items', and excluded from an open one.
    """
    schema = _plain(contract.params_schema)
    for name in contract.layout_dependent_params:
        del schema["properties"][name]
    for name, withdrawn in contract.libreoffice_unstorable_values.items():
        definition = schema["properties"][name]
        holder = definition if "enum" in definition else definition.get("items")
        if isinstance(holder, dict) and "enum" in holder:
            holder["enum"] = [value for value in holder["enum"] if value not in withdrawn]
        else:
            definition["not"] = {"enum": list(withdrawn)}
    return replace(contract, params_schema=schema)


@cache
def rule_bindings() -> dict[tuple[str, str], tuple[RuleImplementation, Callable[..., Any]]]:
    """The officerl_rules registration behind every rule name, by (app, name), with its entry point.

    Every field a contract records about an implementation is stated by the
    registration itself, so this reads the rule specs rather than reconstructing
    them from how the scorer happens to call them.
    """
    result = {}
    for app, package in {"Excel": excel_rules, "Word": word_rules, "PPT": ppt_rules}.items():
        for spec in package.RULE_REGISTRY.values():
            source_file = (
                Path("officerl_rules")
                / Path(inspect.getsourcefile(spec.check_func) or "").resolve().relative_to(OFFICERL_RULES_ROOT)
            ).as_posix()
            result[(app, spec.name)] = (
                RuleImplementation(
                    function=spec.check_func.__name__,
                    source_file=source_file,
                    adapter=str(spec.adapter),
                    bound_arguments=spec.bound_arguments,
                ),
                spec.check_func,
            )
    return result


def rule_contracts_from_fragment_json(content: str, *, group: str) -> tuple[RuleContract, ...]:
    """Parse one committed contract fragment without Python-side coercion, and check each contract:
    a registered rule, well-formed schemas, variants that pin admitted values, layout-dependent
    parameters that are optional and unpinned, and LibreOffice-unstorable values the parameter admits."""
    fragment = _RuleContractFragment.model_validate_json(content)
    contracts = []
    for entry in fragment.contracts:
        app, name, label = fragment.app, entry.name, f"{fragment.app} rule {entry.name!r}"
        if re.fullmatch(RULE_NAME_PATTERN, name) is None:
            raise ValueError(f"{app} rule name {name!r} must match {RULE_NAME_PATTERN!r}")

        binding = rule_bindings().get((app, name))
        if binding is None:
            raise ValueError(f"No officerl_rules RULE_SPECS registration for {app} rule {name!r}")
        implementation = binding[0]
        _validate_params_schema(label, entry.params_schema)
        properties = entry.params_schema.get("properties", {})

        # Every variant pins declared parameters to values their schema admits.
        variant_names = [variant.name for variant in entry.variants]
        if len(variant_names) != len(set(variant_names)):
            raise ValueError(f"{label}: variant names must be unique")

        for variant in entry.variants:
            where = f"{label} variant {variant.name!r}"
            if re.fullmatch(RULE_NAME_PATTERN, variant.name) is None:
                raise ValueError(f"{where}: name must match {RULE_NAME_PATTERN!r}")
            if not variant.params:
                raise ValueError(f"{where}: pins no parameter")
            for key, value in variant.params.items():
                if key not in properties:
                    raise ValueError(f"{where}: pins undeclared parameter {key!r}")
                choices, validator = (
                    value if isinstance(value, list) else [value],
                    Draft202012Validator(properties[key]),
                )
                if not choices or any(not validator.is_valid(choice) for choice in choices):
                    raise ValueError(
                        f"{where}: {key}={value!r} is not a value, or a list of values, its parameter admits"
                    )

        # Withdrawn layout parameters are optional ones no variant pins; a rule layout-dependent
        # as a whole is never offered, so naming parameters as well would state one thing twice.
        layout_params = entry.layout_dependent_params
        if layout_params:
            if entry.layout_dependent:
                raise ValueError(f"{label}: a layout_dependent rule names no layout_dependent_params")
            if len(layout_params) != len(set(layout_params)):
                raise ValueError(f"{label}: layout_dependent_params must not contain duplicates")
            required, pinned = (
                set(entry.params_schema.get("required", [])),
                {key for variant in entry.variants for key in variant.params},
            )
            for param in layout_params:
                if param not in properties:
                    raise ValueError(f"{label}: layout_dependent_params names undeclared parameter {param!r}")
                if param in required or param in pinned:
                    raise ValueError(f"{label}: layout-dependent parameter {param!r} must be optional and unpinned")

        # LibreOffice-unstorable values are distinct, admitted, pinned by no variant, and leave at
        # least one admitted value: a rule none of whose values LibreOffice can store has no contract.
        pins = {}
        for variant in entry.variants:
            for key, value in variant.params.items():
                pins.setdefault(key, []).extend(value if isinstance(value, list) else [value])
        for param, withdrawn in entry.libreoffice_unstorable_values.items():
            if param not in properties:
                raise ValueError(f"{label}: LibreOffice-unstorable values name undeclared parameter {param!r}")
            if not withdrawn or len(withdrawn) != len({json.dumps(value) for value in withdrawn}):
                raise ValueError(f"{label}: LibreOffice-unstorable values of {param!r} must be distinct values")

            validator = Draft202012Validator(properties[param])
            holder = properties[param] if "enum" in properties[param] else properties[param].get("items")
            # An enumerated parameter's own values, or its items'.
            admitted = list(holder["enum"]) if isinstance(holder, Mapping) and "enum" in holder else None
            unknown = [
                value
                for value in withdrawn
                if not (validator.is_valid(value) or (admitted is not None and value in admitted))
            ]
            if unknown:
                raise ValueError(f"{label}: {param!r} admits no {unknown!r}")

            if any(choice in withdrawn for choice in pins.get(param, [])):
                raise ValueError(f"{label}: a variant pins a LibreOffice-unstorable value of {param!r}")
            if admitted is not None and all(value in withdrawn for value in admitted):
                raise ValueError(
                    f"{label}: every value of {param!r} is LibreOffice-unstorable; such a rule has no contract"
                )

        contracts.append(
            RuleContract(
                app=app,
                name=name,
                group=group,
                params_schema=entry.params_schema,
                semantics=entry.semantics,
                implementation=implementation,
                variants=entry.variants,
                layout_dependent=entry.layout_dependent,
                layout_dependent_params=entry.layout_dependent_params,
                libreoffice_unstorable_values=entry.libreoffice_unstorable_values,
            )
        )
    return tuple(contracts)


def _validate_params_schema(rule_label: str, schema: Mapping[str, Any]) -> None:
    if schema.get("type") != "object":
        raise ValueError(f"{rule_label}: params_schema.type must be 'object'")

    properties = schema.get("properties")
    if not isinstance(properties, Mapping):
        raise TypeError(f"{rule_label}: params_schema.properties must be an object")

    required = schema.get("required", [])
    if not isinstance(required, list) or any(not isinstance(item, str) for item in required):
        raise TypeError(f"{rule_label}: params_schema.required must be a string list")

    unknown_required = set(required) - set(properties)
    if unknown_required:
        raise ValueError(
            f"{rule_label}: required parameters missing from properties: {', '.join(sorted(unknown_required))}"
        )

    for name, definition in properties.items():
        if not isinstance(definition, Mapping):
            raise TypeError(f"{rule_label}.{name}: property schema must be an object")
        json_type = definition.get("type")
        allowed_types = {json_type} if isinstance(json_type, str) else set(json_type or [])
        if not allowed_types or not allowed_types <= JSON_SCHEMA_TYPES:
            raise ValueError(f"{rule_label}.{name}: invalid JSON Schema type {json_type!r}")


def _plain(value: Any) -> Any:
    """A JSON-shaped copy: mappings become dicts and tuples lists, so a caller may change it freely."""
    if isinstance(value, Mapping):
        return {str(key): _plain(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_plain(item) for item in value]
    return value
