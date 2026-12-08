from __future__ import annotations

import collections
import json
import random
import tempfile
import unittest
from pathlib import Path

from taskgen.core.rule_contracts.catalog import CONTRACTS_PATH, load_rule_contract_catalog
from taskgen.core.workflow.rule_selection import (
    GROUP_WEIGHTED_RULE_SELECTION_ALGORITHM,
    eligible_group_weights,
    goal_eligible_rules,
    load_group_weights,
    sample_rules,
)
from taskgen.synth_doc.pool_generate import RULE_WEIGHTS_FILE


def _only(*groups: str, weight: float = 1.0) -> dict[str, float]:
    """Weights that leave only ``groups`` of the PPT catalog drawable."""

    catalog = load_rule_contract_catalog()
    weights = {contract.group: 0.0 for contract in goal_eligible_rules(catalog, "PPT")}
    weights.update({group: weight for group in groups})
    return weights


class RuleGroupTests(unittest.TestCase):
    """A rule's group is the contract fragment it is committed in."""

    def test_every_rule_is_grouped_by_its_fragment_path(self) -> None:
        catalog = load_rule_contract_catalog()
        for path in sorted(CONTRACTS_PATH.glob("*/*.json")):
            group = path.relative_to(CONTRACTS_PATH).with_suffix("").as_posix()
            names = [entry["name"] for entry in json.loads(path.read_text())["contracts"]]
            app = json.loads(path.read_text())["app"]
            for name in names:
                with self.subTest(rule=name):
                    self.assertEqual(catalog.get(app, name).group, group)

    def test_the_catalog_lists_its_groups(self) -> None:
        groups = load_rule_contract_catalog().groups()
        self.assertIn("ppt/text_content", groups)
        self.assertIn("excel/cell_value", groups)


class WeightedSamplingTests(unittest.TestCase):
    """Each goal draws a group by weight, then a rule inside it."""

    def setUp(self) -> None:
        self.catalog = load_rule_contract_catalog()
        random.seed(0)

    def _sample(self, weights, task_goals=1):
        return sample_rules(
            self.catalog,
            app="PPT",
            task_id="t",
            task_goals=task_goals,
            group_weights=weights,
        )

    def test_a_group_weighted_zero_is_never_drawn(self) -> None:
        weights = {"ppt/chart_data": 0, "ppt/chart_drawing": 0, "ppt/chart_furniture": 0}
        for _ in range(200):
            selection = self._sample(weights, task_goals=4)
            self.assertEqual(selection.selection_algorithm, GROUP_WEIGHTED_RULE_SELECTION_ALGORITHM)
            self.assertFalse(any(rule.group.startswith("ppt/chart") for rule in selection.selected_rules))

    def _group_size(self, group: str) -> int:
        return sum(1 for rule in goal_eligible_rules(self.catalog, "PPT") if rule.group == group)

    def test_goals_are_distinct_and_spill_into_other_groups_once_one_runs_out(self) -> None:
        # Once text_content is used up, the next goal has to come from the other group.
        size = self._group_size("ppt/text_content")
        weights = _only("ppt/text_content", weight=1000)
        weights["ppt/transition"] = 1
        selection = self._sample(weights, task_goals=size + 1)
        self.assertEqual(len(set(selection.selected_rule_names)), size + 1)
        groups = collections.Counter(rule.group for rule in selection.selected_rules)
        self.assertEqual(groups, {"ppt/text_content": size, "ppt/transition": 1})
        self.assertEqual(selection.candidate_rule_count, size + self._group_size("ppt/transition"))

    def test_a_groups_share_follows_its_weight_not_its_rule_count(self) -> None:
        # chart_furniture holds more rules than text_content, yet draws a quarter as often.
        weights = _only("ppt/text_content", "ppt/chart_furniture")
        weights["ppt/text_content"] = 3
        counts = collections.Counter(self._sample(weights).selected_rules[0].group for _ in range(4000))
        share = counts["ppt/text_content"] / 4000
        self.assertAlmostEqual(share, 0.75, delta=0.03)

    def test_too_few_rules_of_positive_weight_fail_the_draw(self) -> None:
        size = self._group_size("ppt/text_content")
        with self.assertRaisesRegex(ValueError, "positive weight"):
            self._sample(_only("ppt/text_content"), task_goals=size + 1)


class EligibleGroupWeightsTests(unittest.TestCase):
    """The weights existing tasks are picked by are the ones new goals are drawn by."""

    def test_every_eligible_rule_has_its_group_and_unlisted_groups_weigh_one(self) -> None:
        catalog = load_rule_contract_catalog()
        shares, group_of = eligible_group_weights(catalog, {"ppt/text_content": 7.0})

        for app in ("Excel", "PPT", "Word"):
            eligible = goal_eligible_rules(catalog, app)
            self.assertLessEqual({rule.name for rule in eligible}, set(group_of))
            self.assertEqual(set(shares[app]), {rule.group for rule in eligible})
        self.assertEqual(shares["PPT"]["ppt/text_content"], 7.0)
        self.assertEqual(shares["Word"]["word/paragraph_format"], 1.0)


class GroupWeightsFileTests(unittest.TestCase):
    """A weights file nests groups the catalog has under their app, each with a non-negative
    number."""

    def _load(self, text: str) -> dict[str, float]:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "weights.yaml"
            path.write_text(text)
            return load_group_weights(path, load_rule_contract_catalog())

    def test_groups_nested_under_their_app_are_read_by_group(self) -> None:
        text = "# comments are allowed\nppt:\n  text_content: 6  # and trail lines\n  chart_data: 0.5\n"
        self.assertEqual(self._load(text), {"ppt/text_content": 6.0, "ppt/chart_data": 0.5})

    def test_an_unknown_group_or_app_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "not contract groups: ppt/text"):
            self._load("ppt:\n  text: 2\n")
        with self.assertRaisesRegex(ValueError, "not contract groups: pptx/text_content"):
            self._load("pptx:\n  text_content: 2\n")

    def test_a_group_listed_twice_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "line 3: 'text_content' is listed twice"):
            self._load("ppt:\n  text_content: 2\n  text_content: 3\n")

    def test_a_negative_or_non_numeric_weight_fails(self) -> None:
        for weight in ("-1", "'2'", "true", "", ".inf"):
            with self.subTest(weight=weight):
                with self.assertRaisesRegex(ValueError, "non-negative number"):
                    self._load(f"ppt:\n  text_content: {weight}\n")

    def test_a_file_not_nested_by_app_fails(self) -> None:
        for text in ("ppt/text_content: 2\n", "- ppt/text_content\n", ""):
            with self.subTest(text=text):
                with self.assertRaisesRegex(ValueError, "map each app"):
                    self._load(text)

    def test_the_committed_file_covers_every_goal_eligible_group(self) -> None:
        catalog = load_rule_contract_catalog()
        weights = load_group_weights(RULE_WEIGHTS_FILE, catalog)
        eligible = {
            contract.group for app in ("Word", "Excel", "PPT") for contract in goal_eligible_rules(catalog, app)
        }
        self.assertEqual(set(weights), eligible)


if __name__ == "__main__":
    unittest.main()
