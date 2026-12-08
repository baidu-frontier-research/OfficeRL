from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.workflow.rule_selection import goal_eligible_rules
from taskgen.synth_doc.office_seed import OBJECT_RULE_TOKENS, OFFICE_SEED_DIR_NAME, prepare_office_seeds


class OfficeSeedTokenTests(unittest.TestCase):
    """Each seeded object claims rules that exist and that no other object claims."""

    def test_every_token_matches_at_least_one_rule(self) -> None:
        catalog = load_rule_contract_catalog()
        names = {contract.name for app in ("Word", "Excel", "PPT") for contract in catalog.list(app)}
        for seed_object, tokens in OBJECT_RULE_TOKENS.items():
            for token in tokens:
                with self.subTest(object=seed_object, token=token):
                    self.assertTrue(
                        any(token in name for name in names),
                        f"token {token!r} matches no rule",
                    )

    def test_eligible_rules_reach_a_seeded_object_libreoffice_can_store(self) -> None:
        catalog = load_rule_contract_catalog()
        names = {contract.name for app in ("Word", "Excel", "PPT") for contract in goal_eligible_rules(catalog, app)}
        for seed_object in ("SmartArt", "PivotTable", "PivotTable and Slicer"):
            with self.subTest(object=seed_object):
                tokens = OBJECT_RULE_TOKENS[seed_object]
                self.assertTrue(any(token in name for token in tokens for name in names))


class OfficeSeedStagingTests(unittest.TestCase):
    """Staging copies only what a task's own rules can read, and says what each is for."""

    def stage(self, app: str, rules: list[str]):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        workspace = Path(directory.name)
        index = prepare_office_seeds(app=app, selected_rule_names=rules, workspace=workspace)
        staged = sorted((workspace / OFFICE_SEED_DIR_NAME).iterdir()) if index["seeds"] else []
        return workspace, staged, index

    def test_a_task_with_no_seedable_rule_is_staged_nothing(self) -> None:
        workspace, staged, index = self.stage("Excel", ["excel_cell_text", "excel_sheet_name"])
        self.assertEqual(staged, [])
        self.assertEqual(index["seeds"], [])
        self.assertFalse((workspace / OFFICE_SEED_DIR_NAME).exists())

    def test_only_the_matching_app_and_object_are_staged(self) -> None:
        _workspace, staged, index = self.stage("PPT", ["ppt_smartart_node_type"])
        self.assertTrue(staged)
        self.assertTrue(all(path.suffix == ".pptx" for path in staged))
        self.assertEqual({entry["object"] for entry in index["seeds"]}, {"SmartArt"})
        for entry in index["seeds"]:
            self.assertEqual(entry["serves_rules"], ["ppt_smartart_node_type"])

    def test_a_pivot_rule_also_reaches_the_slicer_seed(self) -> None:
        _workspace, _staged, index = self.stage("Excel", ["excel_pivot_field"])
        objects = {entry["object"] for entry in index["seeds"]}
        self.assertEqual(objects, {"PivotTable", "PivotTable and Slicer"})

    def test_one_variant_per_seeded_object(self) -> None:
        _workspace, staged, index = self.stage("Excel", ["excel_pivot_field"])
        bases = [Path(entry["file"]).name.split("_")[0] for entry in index["seeds"]]
        self.assertEqual(sorted(bases), ["PV-01", "PV-02", "PV-03", "SL-01"])
        self.assertEqual(len(staged), len(set(path.name for path in staged)))

    def test_the_index_names_files_that_are_real_packages(self) -> None:
        workspace, staged, index = self.stage("PPT", ["ppt_smartart_point_count"])
        self.assertEqual(sorted(workspace / entry["file"] for entry in index["seeds"]), staged)
        for entry in index["seeds"]:
            path = workspace / entry["file"]
            self.assertTrue(path.is_file())
            with zipfile.ZipFile(path) as package:
                self.assertTrue(
                    any("diagrams/data" in name for name in package.namelist()),
                    f"{entry['file']} holds no native diagram",
                )


if __name__ == "__main__":
    unittest.main()
