from __future__ import annotations

import json
import random
import unittest
from types import SimpleNamespace

from taskgen.core.rule_contracts.catalog import CONTRACTS_PATH, load_rule_contract_catalog
from taskgen.core.rule_contracts.models import (
    rule_contract_as_variant,
    rule_contract_audit_view,
    rule_contract_prompt_view,
    rule_contracts_from_fragment_json,
)
from taskgen.core.schema import validate_json_instance
from taskgen.core.workflow.rule_selection import ask_as_variant, sample_rules
from taskgen.core.workflow.task_spec import (
    RuleEvidence,
    ScoredRuleResponse,
    build_final_task_spec,
)


def arrowhead_fragment(variants: list[dict]) -> str:
    """The shape_format fragment cut down to ppt_line_arrowhead, with the variants given."""
    data = json.loads((CONTRACTS_PATH / "ppt/shape_format.json").read_text())
    data["contracts"] = [entry for entry in data["contracts"] if entry["name"] == "ppt_line_arrowhead"]
    data["contracts"][0]["variants"] = variants
    return json.dumps(data)


class VariantDeclarationTests(unittest.TestCase):
    """A variant pins declared parameters to values their schema admits."""

    def test_the_committed_variants_load(self) -> None:
        contract = load_rule_contract_catalog().get("PPT", "ppt_line_arrowhead")
        self.assertEqual(contract.variants[0].name, "tail_triangle")
        self.assertEqual(dict(contract.variants[0].params), {"end": "tail", "expected_type": "triangle"})

    def test_a_variant_pinning_an_undeclared_parameter_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "undeclared parameter 'colour'"):
            rule_contracts_from_fragment_json(
                arrowhead_fragment([{"name": "x", "params": {"colour": "red"}}]), group="ppt/t"
            )

    def test_a_value_its_parameter_does_not_admit_fails(self) -> None:
        for params in ({"end": "middle"}, {"expected_type": ["triangle", "star"]}, {"end": []}):
            with self.subTest(params=params):
                with self.assertRaisesRegex(ValueError, "not a value"):
                    rule_contracts_from_fragment_json(
                        arrowhead_fragment([{"name": "x", "params": params}]), group="ppt/t"
                    )

    def test_variant_names_are_unique_and_pin_something(self) -> None:
        twice = [{"name": "x", "params": {"end": "head"}}, {"name": "x", "params": {"end": "tail"}}]
        with self.assertRaisesRegex(ValueError, "unique"):
            rule_contracts_from_fragment_json(arrowhead_fragment(twice), group="ppt/t")
        with self.assertRaisesRegex(ValueError, "pins no parameter"):
            rule_contracts_from_fragment_json(arrowhead_fragment([{"name": "x", "params": {}}]), group="ppt/t")


class PinnedContractTests(unittest.TestCase):
    """A task is generated against the contract with its variant's parameters pinned."""

    def setUp(self) -> None:
        self.contract = load_rule_contract_catalog().get("PPT", "ppt_line_arrowhead")
        self.pinned = rule_contract_as_variant(self.contract, "head_arrow", {"end": "head", "expected_type": "arrow"})

    def test_a_pinned_parameter_is_required_and_admits_only_its_value(self) -> None:
        schema = self.pinned.params_schema
        self.assertIn("end", schema["required"])
        self.assertEqual(schema["properties"]["end"]["enum"], ["head"])
        self.assertNotIn("default", schema["properties"]["end"])
        self.assertEqual(validate_json_instance({"slide": 1, "end": "head", "expected_type": "arrow"}, schema), [])
        self.assertTrue(validate_json_instance({"slide": 1, "end": "tail", "expected_type": "arrow"}, schema))
        self.assertTrue(validate_json_instance({"slide": 1, "expected_type": "arrow"}, schema))

    def test_the_catalog_contract_is_left_as_it_was(self) -> None:
        self.assertNotIn("end", self.contract.params_schema["required"])
        self.assertEqual(self.contract.variant, "")

    def test_the_generator_is_shown_the_pin_and_the_audit_records_the_variant(self) -> None:
        self.assertIn(
            'Pinned for this task to "head"',
            rule_contract_prompt_view(self.pinned)["params_schema"]["properties"]["end"]["description"],
        )
        self.assertEqual(rule_contract_audit_view(self.pinned)["variant"], "head_arrow")
        self.assertNotIn("variant", rule_contract_audit_view(self.contract))

    def test_task_validation_rejects_a_rule_ignoring_the_pin(self) -> None:
        plan = SimpleNamespace(
            content_plan=SimpleNamespace(app="PPT", file_name="deck.pptx", title="Deck"),
            goals=[
                SimpleNamespace(
                    goal_id="goal-1", goal="Add an arrowhead.", rationale="r", initial_state="b", desired_state=("d",)
                )
            ],
        )
        assignments = [SimpleNamespace(goal_id="goal-1", rule_name="ppt_line_arrowhead")]
        evidence = RuleEvidence(selector="the connector", before="no arrowhead", after="an arrowhead")

        def build(params: dict):
            binding = SimpleNamespace(
                coverage_rationale="The line and its end.",
                rules=[
                    ScoredRuleResponse(params=params, error_message="The line has no arrowhead.", evidence=evidence)
                ],
            )
            return build_final_task_spec(
                SimpleNamespace(goal_bindings=[binding]),
                generation_plan=plan,
                rule_assignments=assignments,
                contracts={"ppt_line_arrowhead": self.pinned},
            )

        spec, errors = build({"slide": 1, "end": "tail", "expected_type": "triangle"})
        self.assertIsNone(spec)
        self.assertTrue(any("params" in error for error in errors))
        spec, errors = build({"slide": 1, "end": "head", "expected_type": "arrow"})
        self.assertEqual(errors, [])
        self.assertIsNotNone(spec)


class VariantSelectionTests(unittest.TestCase):
    """A task asks a rule with variants as one of them, drawn at random."""

    def setUp(self) -> None:
        self.catalog = load_rule_contract_catalog()
        random.seed(0)

    def test_every_variant_is_drawn(self) -> None:
        contract = self.catalog.get("PPT", "ppt_line_arrowhead")
        asked = {ask_as_variant(contract).variant for _ in range(200)}
        self.assertEqual(asked, {"tail_triangle", "tail_stealth", "tail_oval", "tail_diamond", "head_arrow"})

    def test_a_value_offering_alternatives_is_drawn_from_them(self) -> None:
        contract = self.catalog.get("PPT", "ppt_picture_crop")
        drawn = {ask_as_variant(contract).params_schema["properties"]["expected_percent"]["enum"][0] for _ in range(60)}
        self.assertEqual(drawn, {10, 15, 20, 25, 30})

    def test_a_rule_without_variants_is_asked_as_it_is(self) -> None:
        contract = self.catalog.get("PPT", "ppt_text_replaced")
        self.assertIs(ask_as_variant(contract), contract)

    def test_a_sampled_task_asks_its_rules_as_variants(self) -> None:
        weights = {group: 0.0 for group in self.catalog.groups()}
        weights["ppt/shape_format"] = 1.0
        seen = set()
        for _ in range(1000):
            selection = sample_rules(self.catalog, app="PPT", task_id="t", task_goals=1, group_weights=weights)
            rule = selection.selected_rules[0]
            if rule.name == "ppt_line_arrowhead":
                seen.add(rule.variant)
                self.assertEqual(selection.audit_dict()["selected_variants"], [rule.variant])
        self.assertEqual(seen, {"tail_triangle", "tail_stealth", "tail_oval", "tail_diamond", "head_arrow"})


if __name__ == "__main__":
    unittest.main()
