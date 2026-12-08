from __future__ import annotations

import json
import unittest
from pathlib import Path
from typing import Any

from officerl_rules.engine import (
    RULE_REGISTRIES_BY_APP,
)
from officerl_rules.models import (
    rule_definition_from_mapping,
    rule_group_definition_from_mapping,
    rule_groups_from_mapping,
)


def valid_rule(**overrides: Any) -> dict[str, Any]:
    rule = {
        "name": "word_rule",
        "params": {},
        "id": "goal:1/assertion:1",
        "error_message": "The expected property is missing.",
    }
    rule.update(overrides)
    return rule


def valid_group(**overrides: Any) -> dict[str, Any]:
    group = {
        "rules": [valid_rule()],
        "full_score": 1.0,
        "logic": "AND",
    }
    group.update(overrides)
    return group


class RuleDefinitionParsingTests(unittest.TestCase):
    def test_valid_rule_is_loaded_without_coercion(self) -> None:
        rule = rule_definition_from_mapping(valid_rule())

        self.assertEqual(rule.name, "word_rule")
        self.assertEqual(rule.params, {})
        self.assertEqual(rule.id, "goal:1/assertion:1")
        self.assertEqual(rule.error_message, "The expected property is missing.")

    def test_rule_fields_are_required_and_strict(self) -> None:
        cases = (
            ({"name": "word_rule", "id": "id", "error_message": "error"}, ValueError),
            (valid_rule(name=1), TypeError),
            (valid_rule(name=" word_rule"), ValueError),
            (valid_rule(id=""), ValueError),
            (valid_rule(error_message=None), TypeError),
            ({**valid_rule(), "score": 1.0}, ValueError),
        )

        for value, error_type in cases:
            with self.subTest(value=value):
                with self.assertRaises(error_type):
                    rule_definition_from_mapping(value)

    def test_parameter_readers_do_not_coerce_wrong_json_types(self) -> None:
        rule = rule_definition_from_mapping(
            valid_rule(
                params={
                    "integer": 3,
                    "decimal": 2.5,
                    "boolean": False,
                    "numeric_string": "4",
                    "boolean_as_number": True,
                    "nonfinite": float("nan"),
                    "overflowing_integer": 10**1000,
                }
            )
        )

        self.assertEqual(rule.number("integer"), 3.0)
        self.assertEqual(rule.number("decimal"), 2.5)
        self.assertIsNone(rule.number("numeric_string"))
        self.assertIsNone(rule.number("boolean_as_number"))
        self.assertIsNone(rule.number("nonfinite"))
        self.assertIsNone(rule.number("overflowing_integer"))
        self.assertEqual(rule.integer("integer", minimum=1), 3)
        self.assertIsNone(rule.integer("integer", minimum=4))
        self.assertIsNone(rule.integer("decimal", minimum=1))
        self.assertFalse(rule.boolean("boolean", default=True))
        self.assertTrue(rule.boolean("missing", default=True))
        self.assertIsNone(rule.boolean("numeric_string", default=True))


class RuleGroupDefinitionParsingTests(unittest.TestCase):
    def test_valid_group_accepts_finite_json_numbers(self) -> None:
        integer_score = rule_group_definition_from_mapping(valid_group(full_score=1))
        float_score = rule_group_definition_from_mapping(valid_group(full_score=0.5))

        self.assertEqual(integer_score.full_score, 1.0)
        self.assertEqual(float_score.full_score, 0.5)

    def test_group_fields_are_required_and_strict(self) -> None:
        missing_rules = valid_group()
        del missing_rules["rules"]
        missing_logic = valid_group()
        del missing_logic["logic"]
        cases = (
            (missing_rules, ValueError),
            (valid_group(rules=[]), ValueError),
            (missing_logic, ValueError),
            (valid_group(logic="and"), ValueError),
            (valid_group(logic=1), ValueError),
            (valid_group(full_score="1.0"), TypeError),
            (valid_group(full_score=True), TypeError),
            (valid_group(full_score=float("nan")), ValueError),
            (valid_group(full_score=float("inf")), ValueError),
            (valid_group(full_score=10**1000), ValueError),
            ({**valid_group(), "name": "legacy"}, ValueError),
        )

        for value, error_type in cases:
            with self.subTest(value=value):
                with self.assertRaises(error_type):
                    rule_group_definition_from_mapping(value)


class AppRuleDefinitionParsingTests(unittest.TestCase):
    def test_app_definition_requires_only_nonempty_groups(self) -> None:
        groups = rule_groups_from_mapping({"groups": [valid_group()]})

        self.assertEqual(len(groups), 1)

    def test_missing_empty_and_unknown_app_fields_are_rejected(self) -> None:
        for value in ({}, {"groups": []}, {"groups": [valid_group()], "xml": "legacy"}):
            with self.subTest(value=value):
                with self.assertRaises(ValueError):
                    rule_groups_from_mapping(value)


if __name__ == "__main__":
    unittest.main()


class RuleContractCoverageTests(unittest.TestCase):
    """Every registered rule is described by a reviewed contract."""

    def contracts(self) -> list[tuple[str, dict[str, object]]]:
        root = Path(__file__).resolve().parents[2]
        found: list[tuple[str, dict[str, object]]] = []
        pattern = "taskgen/core/rule_contracts/contracts/*/*.json"
        for path in sorted(root.glob(pattern)):
            data = json.loads(path.read_text())
            for contract in data["contracts"]:
                found.append((f"{data['app']}/{contract['name']}", contract))
        return found

    def test_every_registered_rule_has_a_reviewed_contract(self) -> None:
        """A rule the registry claims but no contract describes is unusable.

        The generator picks the rules a task may use out of the contract
        catalogue, so a rule with no contract can never be sampled -- it is
        dead code that still passes every other test. Excel and Word each
        check this for their own registry; without it here, eight PPT rules
        once shipped uncontracted and the suite stayed green.
        """
        described = {name for name, _contract in self.contracts()}
        for app, registry in RULE_REGISTRIES_BY_APP.items():
            missing = sorted(
                name for name in registry if f"{app}/{name}" not in described
            )
            with self.subTest(app=app):
                self.assertEqual(missing, [], f"{app} rules with no contract")


class RecalculatedRuleTests(unittest.TestCase):
    """Which rules read computed values is stated once, on the officerl_rules registration.

    Generation resaves a task's files through LibreOffice before proving such a rule, and training
    scores it on a recalculated copy; both read the one flag, so they cannot disagree.
    """

    def catalog(self):
        from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog

        return load_rule_contract_catalog()

    def test_only_rules_reading_application_computed_state_are_recalculated(self) -> None:
        catalog = self.catalog()
        recalculated = {
            contract.name
            for app in ("Word", "Excel", "PPT")
            for contract in catalog.list(app)
            if contract.recalculated
        }
        self.assertEqual(
            recalculated,
            {
                "excel_cell_text",
                "excel_cell_text_exact",
                "excel_cell_formula_present",
                "excel_table_present",
                "excel_rows_unique",
                "excel_sheet_sort_condition",
                "excel_auto_filter_column",
                "excel_auto_filter_custom",
                "excel_auto_filter_special",
                "excel_cell_number",
                "excel_cell_date",
                "excel_cell_not_empty",
                "excel_answer_aggregate",
                "excel_answer_lookup",
                "excel_answer_lookup_pick",
                "excel_answer_lookup_band",
                "excel_answer_text_split",
                "excel_answer_text_pattern",
                "excel_answer_text_join",
                "excel_answer_text_clean",
                "excel_answer_date_add",
                "excel_answer_date_add_workdays",
                "excel_answer_date_boundary",
                "excel_answer_date_days_between",
                "excel_answer_date_workdays_between",
                "excel_answer_date_tenure",
                "excel_answer_row_calc",
                "excel_answer_relative",
                "excel_answer_row_rule",
                "excel_answer_reconcile_status",
                "excel_answer_reconcile_count",
                "excel_answer_reconcile_diff",
                "excel_answer_ranking",
                "excel_answer_summary_table",
                "excel_answer_row_extract",
                "excel_answer_distinct_values",
                "excel_answer_reshape",
                "excel_answer_rows_removed",
                "excel_answer_rows_inserted",
                "excel_answer_fill_down",
                "excel_pivot_result_text",
                "excel_cell_hyperlink_display",
            },
        )

    def test_a_contract_reads_the_flag_from_its_registration(self) -> None:
        from officerl_rules.engine import RULE_REGISTRIES_BY_APP

        catalog = self.catalog()
        for app in ("Word", "Excel", "PPT"):
            for contract in catalog.list(app):
                with self.subTest(rule=contract.name):
                    self.assertIs(contract.recalculated, RULE_REGISTRIES_BY_APP[app][contract.name].recalculated)

    def test_a_contract_fragment_cannot_state_the_flag_itself(self) -> None:
        from taskgen.core.rule_contracts.models import rule_contracts_from_fragment_json

        root = Path(__file__).resolve().parents[2]
        data = json.loads((root / "taskgen/core/rule_contracts/contracts/excel/cell_value.json").read_text())
        data["contracts"] = data["contracts"][:1]
        data["contracts"][0]["requires_libreoffice_resave"] = True
        with self.assertRaises(ValueError):
            rule_contracts_from_fragment_json(json.dumps(data), group="excel/test")

    def test_a_selection_resaves_only_when_one_of_its_rules_is_recalculated(self) -> None:
        # generate_task resaves the Generator's file through LibreOffice when any selected rule is recalculated.
        catalog = self.catalog()
        by_name = {
            contract.name: contract
            for app in ("Word", "Excel", "PPT")
            for contract in catalog.list(app)
        }
        neutral = [by_name["excel_table_name"], by_name["excel_pivot_present"]]
        self.assertFalse(any(rule.recalculated for rule in neutral))
        self.assertTrue(any(rule.recalculated for rule in [*neutral, by_name["excel_answer_lookup"]]))

    def test_the_audit_view_records_the_resave_decision_input(self) -> None:
        from taskgen.core.rule_contracts.models import rule_contract_audit_view

        catalog = self.catalog()
        cell = next(
            item for item in catalog.list("Excel") if item.name == "excel_cell_number"
        )
        table = next(
            item for item in catalog.list("Excel") if item.name == "excel_table_name"
        )
        self.assertTrue(rule_contract_audit_view(cell)["recalculated"])
        self.assertFalse(rule_contract_audit_view(table)["recalculated"])


class GoalCoverageRationaleTests(unittest.TestCase):
    """One goal's binding says why its parameter sets cover it, and is bounded at two."""

    def binding(self, **overrides):
        from taskgen.core.workflow.task_spec import GoalBindingResponse

        rule = {
            "params": {"expected_names": ["Revenue"]},
            "error_message": "the chart must be named Revenue",
            "evidence": {
                "selector": "the chart on the dashboard",
                "before": "the chart is named Chart 1",
                "after": "the chart is named Revenue",
            },
        }
        payload = {
            "goal_id": "goal-1",
            "coverage_rationale": "expected_names selects the one chart the sheet draws.",
            "rules": (rule,),
        }
        payload.update(overrides)
        return GoalBindingResponse.model_validate(payload), rule

    def test_a_binding_must_state_a_coverage_rationale(self) -> None:
        from pydantic import ValidationError

        with self.assertRaises(ValidationError):
            self.binding(coverage_rationale="")

    def test_the_generator_is_told_what_the_rationale_is_for(self) -> None:
        from taskgen.core.workflow.task_spec import initial_result_schema

        described = initial_result_schema(1)["properties"]["goal_bindings"]["items"]["properties"]
        self.assertIn("coverage_rationale", described)
        self.assertIn("description", described["coverage_rationale"])

    def test_two_rules_are_allowed_and_three_are_not(self) -> None:
        from pydantic import ValidationError

        _binding, rule = self.binding()
        second = {**rule, "params": {"expected_names": ["Revenue by Region"]}}
        self.binding(rules=(rule, second))
        with self.assertRaises(ValidationError):
            self.binding(rules=(rule, second, second))


class AgentSchemaDescriptionTests(unittest.TestCase):
    """Every field an Agent must fill says what to write in the schema it receives.

    A field reaches the Agent as JSON Schema, so a field with no description reaches it as
    nothing but a name. `joint_necessity` did, and the Generator filled it on 2727 of 2731
    single-rule goals with an answer to a question its name does not ask.
    """

    def schemas(self):
        from taskgen.core.schema import canonical_json_schema
        from taskgen.core.workflow.build_checks import GoldAgentResponse
        from taskgen.core.workflow.task_spec import initial_result_schema

        return (
            ("initial_result.json", initial_result_schema(2)),
            ("gold turn response", canonical_json_schema(GoldAgentResponse)),
        )

    def undescribed(self, schema, path=""):
        missing = []
        if isinstance(schema, dict):
            properties = schema.get("properties")
            if isinstance(properties, dict):
                for name, sub in properties.items():
                    here = f"{path}.{name}" if path else name
                    if not self._description(sub):
                        missing.append(here)
                    missing.extend(self.undescribed(sub, here))
                return missing
            for key in ("items", "anyOf", "oneOf", "allOf", "$defs"):
                if key in schema:
                    missing.extend(self.undescribed(schema[key], path))
        elif isinstance(schema, list):
            for item in schema:
                missing.extend(self.undescribed(item, path))
        return missing

    def _description(self, sub):
        if not isinstance(sub, dict):
            return None
        if sub.get("description"):
            return sub["description"]
        for key in ("items", "anyOf", "oneOf", "allOf"):
            inner = sub.get(key)
            candidates = inner if isinstance(inner, list) else [inner]
            for candidate in candidates:
                if isinstance(candidate, dict) and candidate.get("description"):
                    return candidate["description"]
        return None

    def test_no_agent_written_field_arrives_as_a_bare_name(self) -> None:
        for label, schema in self.schemas():
            with self.subTest(schema=label):
                missing = self.undescribed(schema)
                self.assertEqual(missing, [], f"{label} fields with no description")
