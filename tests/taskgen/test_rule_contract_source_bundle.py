from __future__ import annotations

import ast
import unittest
from functools import cache
from pathlib import Path

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.rule_contracts.scorer_source import (
    _referenced_functions,
    rule_implementation_source_bundle,
)

OFFICERL_RULES_ROOT = Path(__file__).resolve().parents[2] / "officerl_rules"
APPS = ("Excel", "Word", "PPT")


@cache
def module_level_functions() -> frozenset[str]:
    """Every function officerl_rules defines at module level, by name.

    A function defined inside another one is printed with whatever encloses it,
    so calling it is never a gap; only the module-level names have to be
    carried in their own right.
    """
    names: set[str] = set()
    for path in sorted(OFFICERL_RULES_ROOT.rglob("*.py")):
        for node in ast.parse(path.read_text("utf-8")).body:
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                names.add(node.name)
    return frozenset(names)


def called_names(source: str) -> set[str]:
    """Every name one blob of source calls directly."""
    return {
        node.func.id
        for node in ast.walk(ast.parse(source))
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name)
    }


class RuleSourceBundleTests(unittest.TestCase):
    """The generator reads a rule as source, so nothing it calls may be missing.

    The bundle is built by resolving the names a rule's code object reads. A
    comprehension compiles into a code object of its own and a decorator such
    as ``functools.cache`` hides the function behind a wrapper, so a rule that
    decides inside ``any(...)`` or calls a cached helper once carried none of
    the source that decided it.
    """

    @classmethod
    def setUpClass(cls) -> None:
        cls.catalog = load_rule_contract_catalog()
        cls.defined = module_level_functions()

    def bundle(self, app: str) -> dict:
        return rule_implementation_source_bundle(self.catalog.list(app))

    def test_every_rule_carries_the_source_it_calls(self) -> None:
        for app in APPS:
            bundle = self.bundle(app)
            shared = {helper["name"]: helper["code"] for helper in bundle["shared_helpers"]}
            for rule in bundle["rules"]:
                carried = {dependency["name"] for dependency in rule["rule_dependencies"]} | set(
                    rule["shared_helpers_used"]
                )
                blobs = [rule["code"]]
                blobs += [dependency["code"] for dependency in rule["rule_dependencies"] if dependency["code"]]
                blobs += [shared[name] for name in rule["shared_helpers_used"]]
                called: set[str] = set()
                for blob in blobs:
                    called |= called_names(blob)
                whole = "".join(blobs)
                missing = {
                    name for name in called & self.defined if name not in carried and f"def {name}(" not in whole
                }
                with self.subTest(app=app, rule=rule["rule_name"]):
                    self.assertEqual(missing, set())

    def test_a_rule_deciding_inside_a_comprehension_carries_its_comparison(self) -> None:
        bundle = self.bundle("Excel")
        rule = next(item for item in bundle["rules"] if item["rule_name"] == "excel_cell_text")
        carried = {dependency["name"] for dependency in rule["rule_dependencies"]} | set(rule["shared_helpers_used"])
        # The comparison this rule turns on is reached only from inside the
        # generator expression it returns.
        self.assertIn("text_holds", carried)
        self.assertIn("texts_match", carried)
        self.assertIn("norm_key", carried)

    def test_a_helper_handed_over_as_a_default_argument_is_carried(self) -> None:
        bundle = self.bundle("Word")
        rule = next(item for item in bundle["rules"] if item["rule_name"] == "word_drawing_size")
        carried = {dependency["name"] for dependency in rule["rule_dependencies"]}
        # selected_objects chooses its drawings through select=scoped_drawings.
        self.assertIn("selected_objects", carried)
        self.assertIn("scoped_drawings", carried)

    def test_defaults_and_bound_arguments_are_followed(self) -> None:
        def chosen() -> None: ...

        def keyword() -> None: ...

        def bound() -> None: ...

        def entry(doc, rule, select=chosen, *, pick=keyword) -> None: ...

        found = _referenced_functions(entry, ("a string", bound))
        self.assertEqual(set(found), {chosen, keyword, bound})

    def test_no_rule_is_carried_without_its_own_source(self) -> None:
        for app in APPS:
            bundle = self.bundle(app)
            empty = [rule["rule_name"] for rule in bundle["rules"] if not rule["code"]]
            with self.subTest(app=app):
                self.assertEqual(empty, [])


class SharedDefinitionTests(unittest.TestCase):
    """A name officerl_rules binds at module level has to mean one thing.

    The bundle resolves a constant by name, so a name bound in two files
    cannot be resolved and every rule that reads it is handed source with a
    hole where a unit conversion, a tolerance or a vocabulary should be. A
    module's own rule registration is the one repeated name that carries no
    meaning of its own, because nothing reads it across files.
    """

    REGISTRATION = frozenset({"LOGGER", "RULE_SPECS", "RULE_REGISTRY"})

    def test_no_module_level_name_is_bound_in_two_files(self) -> None:
        bound: dict[str, set[str]] = {}
        for path in sorted(OFFICERL_RULES_ROOT.rglob("*.py")):
            where = path.relative_to(OFFICERL_RULES_ROOT).as_posix()
            for node in ast.parse(path.read_text("utf-8")).body:
                if isinstance(node, ast.Assign):
                    targets = node.targets
                elif isinstance(node, ast.AnnAssign):
                    targets = [node.target]
                else:
                    continue
                for target in targets:
                    if isinstance(target, ast.Name):
                        bound.setdefault(target.id, set()).add(where)
        repeated = {
            name: sorted(files) for name, files in bound.items() if len(files) > 1 and name not in self.REGISTRATION
        }
        self.assertEqual(repeated, {})


if __name__ == "__main__":
    unittest.main()
