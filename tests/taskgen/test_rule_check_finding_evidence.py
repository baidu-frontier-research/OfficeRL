from __future__ import annotations

import unittest
from pathlib import Path

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.workflow.build_checks import python_findings
from taskgen.core.workflow.checks import _evidence
from taskgen.core.workflow.task_spec import ScoredRule


class RuleCheckFindingEvidenceTests(unittest.TestCase):
    """A rule-check failure carries its own evidence; anything else stands as its own."""

    def test_a_mapping_error_keeps_its_evidence(self) -> None:
        findings = python_findings(
            [{"problem": "rule did not flip", "evidence": "w:type='fixed'"}],
            suggested_fix="fix it",
        )
        self.assertEqual(findings[0]["problem"], "rule did not flip")
        self.assertEqual(findings[0]["evidence"], "w:type='fixed'")

    def test_a_string_error_is_its_own_evidence(self) -> None:
        findings = python_findings(["render failed"], suggested_fix="fix it")
        self.assertEqual(findings[0]["problem"], "render failed")
        self.assertEqual(findings[0]["evidence"], "render failed")


class RuleEvidenceTests(unittest.TestCase):
    """A failed rule is explained by what its rule checks, as the specification states it."""

    def test_the_evidence_states_the_rule_its_parameters_and_its_semantics(self) -> None:
        catalog = load_rule_contract_catalog()
        semantics = catalog.get("Excel", "excel_sheet_protection_present").semantics
        rule = ScoredRule.model_construct(
            rule_name="excel_sheet_protection_present",
            params={"sheet": "Data"},
            error_message="The Data sheet must be protected.",
            rule_id="goal-1/rule:1",
        )

        evidence = _evidence("Excel", catalog, rule, "initial document", Path("book.xlsx"))

        lines = evidence.splitlines()
        self.assertEqual(
            lines[0],
            'excel_sheet_protection_present on the initial document book.xlsx, parameters {"sheet": "Data"}',
        )
        self.assertIn(f"  selector: {semantics.selector}", lines)
        self.assertIn(f"  check: {semantics.assertion}", lines)
        for case in semantics.edge_cases:
            self.assertIn(f"    - {case}", lines)


if __name__ == "__main__":
    unittest.main()
