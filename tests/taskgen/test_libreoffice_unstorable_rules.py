from __future__ import annotations

import json
import unittest

from taskgen.core.rule_contracts.catalog import CONTRACTS_PATH, load_rule_contract_catalog
from taskgen.core.rule_contracts.models import rule_contracts_from_fragment_json
from taskgen.core.schema import validate_json_instance
from taskgen.core.workflow.rule_selection import goal_eligible_rules


def alignment_fragment(**fields) -> str:
    """The text_paragraphs fragment cut down to ppt_paragraph_alignment, with fields set."""
    data = json.loads((CONTRACTS_PATH / "ppt/text_paragraphs.json").read_text())
    data["contracts"] = [entry for entry in data["contracts"] if entry["name"] == "ppt_paragraph_alignment"]
    entry = data["contracts"][0]
    entry.pop("libreoffice_unstorable_values", None)
    entry.update(fields)
    return json.dumps(data)


def offered(contract):
    """The contract as generation is offered it, outside the catalog."""
    from taskgen.core.workflow import rule_selection

    class OneRule:
        def list(self, app):
            return [contract]

    return rule_selection.goal_eligible_rules(OneRule(), contract.app)[0]


class UnstorableDeclarationTests(unittest.TestCase):
    """What LibreOffice cannot store is checked where the fragment is parsed."""

    def parse(self, **fields):
        (contract,) = rule_contracts_from_fragment_json(alignment_fragment(**fields), group="ppt/t")
        return contract

    def test_a_withdrawn_value_is_one_the_parameter_admits(self) -> None:
        with self.assertRaisesRegex(ValueError, "admits no"):
            self.parse(libreoffice_unstorable_values={"expected_alignment": ["diagonal"]})

    def test_a_withdrawn_value_fits_its_parameter(self) -> None:
        with self.assertRaisesRegex(ValueError, "admits no"):
            self.parse(libreoffice_unstorable_values={"slide": ["two"]})

    def test_a_withdrawn_value_names_a_declared_parameter(self) -> None:
        with self.assertRaisesRegex(ValueError, "undeclared parameter"):
            self.parse(libreoffice_unstorable_values={"page": [1]})

    def test_withdrawing_every_value_is_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "no contract"):
            self.parse(
                libreoffice_unstorable_values={
                    "expected_alignment": ["left", "center", "right", "justified", "distributed"],
                }
            )

    def test_a_variant_may_not_pin_a_withdrawn_value(self) -> None:
        with self.assertRaisesRegex(ValueError, "variant pins"):
            self.parse(
                libreoffice_unstorable_values={"expected_alignment": ["distributed"]},
                variants=[{"name": "spread", "params": {"expected_alignment": "distributed"}}],
            )


class UnstorableWithdrawalTests(unittest.TestCase):
    """Generation is offered the schema without what LibreOffice cannot store."""

    def contract(self, **fields):
        (contract,) = rule_contracts_from_fragment_json(alignment_fragment(**fields), group="ppt/t")
        return contract

    def test_a_withdrawn_value_leaves_the_offered_enum(self) -> None:
        contract = self.contract(libreoffice_unstorable_values={"expected_alignment": ["distributed"]})
        schema = offered(contract).params_schema
        self.assertEqual(
            schema["properties"]["expected_alignment"]["enum"],
            ["left", "center", "right", "justified"],
        )
        self.assertEqual(validate_json_instance({"expected_alignment": "left"}, schema), [])
        self.assertTrue(validate_json_instance({"expected_alignment": "distributed"}, schema))
        self.assertIn("distributed", contract.params_schema["properties"]["expected_alignment"]["enum"])

    def test_a_value_of_an_open_parameter_is_excluded(self) -> None:
        schema = offered(self.contract(libreoffice_unstorable_values={"slide": [3]})).params_schema
        self.assertEqual(validate_json_instance({"expected_alignment": "left", "slide": 2}, schema), [])
        self.assertTrue(validate_json_instance({"expected_alignment": "left", "slide": 3}, schema))


class CommittedUnstorableTests(unittest.TestCase):
    """The committed markers keep every value LibreOffice cannot store out of new tasks."""

    def setUp(self) -> None:
        self.catalog = load_rule_contract_catalog()

    def test_no_offered_schema_admits_a_withdrawn_value(self) -> None:
        for app in ("Excel", "Word", "PPT"):
            for contract in goal_eligible_rules(self.catalog, app):
                with self.subTest(rule=contract.name):
                    for name, values in contract.libreoffice_unstorable_values.items():
                        for value in values:
                            params = self.example(contract, name, value)
                            self.assertTrue(validate_json_instance(params, contract.params_schema))

    @staticmethod
    def example(contract, name: str, value) -> dict:
        """Parameters stating ``value`` for ``name`` and a plausible value for each other required one."""
        properties = contract.params_schema["properties"]
        params = {name: value}
        for other in contract.params_schema.get("required", []):
            if other in params:
                continue
            definition = properties[other]
            enum = definition.get("enum") or definition.get("items", {}).get("enum")
            kind = definition.get("type")
            params[other] = (
                enum[0]
                if enum
                else 1
                if kind == "integer"
                else True
                if kind == "boolean"
                else ["x"]
                if kind == "array"
                else "x"
            )
        return params


if __name__ == "__main__":
    unittest.main()
