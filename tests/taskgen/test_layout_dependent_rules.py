from __future__ import annotations

import json
import unittest

from taskgen.core.rule_contracts.catalog import CONTRACTS_PATH, load_rule_contract_catalog
from taskgen.core.rule_contracts.models import rule_contracts_from_fragment_json
from taskgen.core.schema import validate_json_instance
from taskgen.core.workflow.rule_selection import goal_eligible_rules, sample_rules

LAYOUT_DEPENDENT_RULES = {"PPT": ("ppt_slide_aspect_ratio",)}


def drawing_count_fragment(**fields) -> str:
    """The drawing_picture_content fragment cut down to word_drawing_count, with fields set."""
    data = json.loads((CONTRACTS_PATH / "word/drawing_picture_content.json").read_text())
    data["contracts"] = [entry for entry in data["contracts"] if entry["name"] == "word_drawing_count"]
    data["contracts"][0].pop("layout_dependent_params", None)
    data["contracts"][0].update(fields)
    return json.dumps(data)


class LayoutDependentRuleTests(unittest.TestCase):
    """A rule decided by where an application broke the pages is never asked of a new task."""

    def setUp(self) -> None:
        self.catalog = load_rule_contract_catalog()

    def test_a_marked_rule_stays_in_the_catalog_but_is_not_goal_eligible(self) -> None:
        for app, names in LAYOUT_DEPENDENT_RULES.items():
            eligible = {contract.name for contract in goal_eligible_rules(self.catalog, app)}
            for name in names:
                with self.subTest(rule=name):
                    self.assertTrue(self.catalog.get(app, name).layout_dependent)
                    self.assertNotIn(name, eligible)

    def test_an_unmarked_rule_of_the_same_group_stays_eligible(self) -> None:
        contract = self.catalog.get("PPT", "ppt_slide_aspect_ratio")
        neighbours = [item for item in goal_eligible_rules(self.catalog, "PPT") if item.group == contract.group]
        self.assertTrue(neighbours)
        self.assertFalse(any(item.layout_dependent for item in neighbours))

    def test_a_task_never_asks_a_marked_rule(self) -> None:
        weights = {group: 0.0 for group in self.catalog.groups()}
        weights["ppt/deck_setup"] = 1.0
        for _ in range(50):
            selection = sample_rules(self.catalog, app="PPT", task_id="t", task_goals=1, group_weights=weights)
            self.assertNotIn("ppt_slide_aspect_ratio", selection.selected_rule_names)


class LayoutDependentParameterTests(unittest.TestCase):
    """A rule selecting by page is still asked, without its page selector."""

    def setUp(self) -> None:
        self.catalog = load_rule_contract_catalog()

    def eligible(self, name: str):
        return next(item for item in goal_eligible_rules(self.catalog, "Word") if item.name == name)

    def test_the_page_selector_is_withdrawn_from_what_generation_is_offered(self) -> None:
        for name in ("word_drawing_count", "word_picture_source"):
            with self.subTest(rule=name):
                self.assertIn("page_index", self.catalog.get("Word", name).params_schema["properties"])
                offered = self.eligible(name)
                self.assertNotIn("page_index", offered.params_schema["properties"])
                self.assertIn("section_index", offered.params_schema["properties"])

    def test_a_task_selecting_by_page_fails_validation(self) -> None:
        schema = self.eligible("word_drawing_count").params_schema
        self.assertEqual(validate_json_instance({"expected_count": 1, "section_index": 1}, schema), [])
        self.assertTrue(validate_json_instance({"expected_count": 1, "page_index": 1}, schema))

    def test_a_sampled_task_is_generated_against_the_withdrawn_schema(self) -> None:
        weights = {group: 0.0 for group in self.catalog.groups()}
        weights[self.catalog.get("Word", "word_drawing_count").group] = 1.0
        selection = next(
            selection
            for selection in (
                sample_rules(self.catalog, app="Word", task_id="t", task_goals=1, group_weights=weights)
                for _ in range(500)
            )
            if selection.selected_rule_names == ("word_drawing_count",)
        )
        self.assertNotIn("page_index", selection.selected_rules[0].params_schema["properties"])
        audit = selection.audit_dict()["selected_rules"][0]
        self.assertNotIn("page_index", audit["params_schema"]["properties"])


class LayoutMarkerDeclarationTests(unittest.TestCase):
    """The markers are checked where the fragment is parsed, like any other contract field."""

    def test_a_withdrawn_parameter_has_to_be_declared(self) -> None:
        with self.assertRaisesRegex(ValueError, "undeclared parameter 'page'"):
            rule_contracts_from_fragment_json(drawing_count_fragment(layout_dependent_params=["page"]), group="word/t")

    def test_a_withdrawn_parameter_has_to_be_optional(self) -> None:
        with self.assertRaisesRegex(ValueError, "must be optional"):
            rule_contracts_from_fragment_json(
                drawing_count_fragment(layout_dependent_params=["expected_count"]), group="word/t"
            )

    def test_a_rule_marked_whole_names_no_parameters(self) -> None:
        with self.assertRaisesRegex(ValueError, "names no layout_dependent_params"):
            rule_contracts_from_fragment_json(
                drawing_count_fragment(layout_dependent=True, layout_dependent_params=["page_index"]),
                group="word/t",
            )

    def test_an_unmarked_contract_reads_as_layout_independent(self) -> None:
        (contract,) = rule_contracts_from_fragment_json(drawing_count_fragment(), group="word/t")
        self.assertFalse(contract.layout_dependent)
        self.assertEqual(contract.layout_dependent_params, ())

    def test_every_committed_fragment_follows_the_catalog_schema(self) -> None:
        from jsonschema import Draft202012Validator

        schema = json.loads((CONTRACTS_PATH.parent / "catalog.schema.json").read_text())
        validator = Draft202012Validator(schema)
        for path in sorted(CONTRACTS_PATH.glob("*/*.json")):
            with self.subTest(fragment=path.relative_to(CONTRACTS_PATH).as_posix()):
                self.assertEqual(
                    [error.message for error in validator.iter_errors(json.loads(path.read_text()))],
                    [],
                )


if __name__ == "__main__":
    unittest.main()
