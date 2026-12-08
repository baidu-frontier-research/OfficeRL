from __future__ import annotations

from collections.abc import Iterable
from functools import cache
from pathlib import Path

from .models import RuleContract, rule_contracts_from_fragment_json

CONTRACTS_PATH = Path(__file__).with_name("contracts")


class RuleContractCatalog:
    """Lookup for the reviewed taskgen.core rule contracts, by app and rule name."""

    def __init__(self, contracts: Iterable[RuleContract]) -> None:
        self._by_app_name: dict[tuple[str, str], RuleContract] = {}
        for contract in contracts:
            if (contract.app, contract.name) in self._by_app_name:
                raise ValueError(f"Duplicate {contract.app} rule name: {contract.name!r}")
            self._by_app_name[(contract.app, contract.name)] = contract

    def get(self, app: str, rule_name: str) -> RuleContract:
        """Return a rule by its app-scoped canonical catalog name."""
        return self._by_app_name[(app, rule_name)]

    def list(self, app: str) -> tuple[RuleContract, ...]:
        return tuple(
            sorted(
                (contract for contract in self._by_app_name.values() if contract.app == app),
                key=lambda item: (item.app, item.name),
            )
        )

    def groups(self) -> frozenset[str]:
        """Every contract group, as ``RuleContract.group`` spells it."""
        return frozenset(contract.group for contract in self._by_app_name.values())


@cache
def load_rule_contract_catalog(root: Path = CONTRACTS_PATH) -> RuleContractCatalog:
    """Load only the static contract fragments committed after manual review."""
    paths = sorted(root.glob("*/*.json"))
    if not paths:
        raise FileNotFoundError(f"No manually reviewed rule contracts under {root}")

    contracts = []
    for path in paths:
        try:
            contracts.extend(
                rule_contracts_from_fragment_json(
                    path.read_text(encoding="utf-8"), group=path.relative_to(root).with_suffix("").as_posix()
                )
            )
        except ValueError as exc:
            raise ValueError(f"Invalid rule contract fragment {path}: {exc}") from exc
    return RuleContractCatalog(contracts)
