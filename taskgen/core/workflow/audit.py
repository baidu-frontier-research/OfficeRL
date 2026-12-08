"""Append-only task events and atomic audit artifacts."""

from __future__ import annotations

import json
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from ..agents.base import TurnResult
from ..schema import atomic_write_json


class AuditWriter:
    """Write one task's event stream, events.jsonl, and the JSON files beside it."""

    def __init__(self, root: Path) -> None:
        self.root = root
        self.root.mkdir(parents=True, exist_ok=False)
        self._sequence = 0

    def emit(self, kind: str, *, phase: str | None = None, attempt: int | None = None, payload: Any = None) -> None:
        self._sequence += 1
        event = {
            "sequence": self._sequence,
            "timestamp": datetime.now(UTC).isoformat().replace("+00:00", "Z"),
            "kind": kind,
            "phase": phase,
            "attempt": attempt,
            "payload": _safe_json(payload if payload is not None else {}),
        }
        with (self.root / "events.jsonl").open("a", encoding="utf-8") as handle:
            handle.write(json.dumps(event, ensure_ascii=False, separators=(",", ":")) + "\n")

    def write_json(self, relative_path: str, payload: Any) -> None:
        atomic_write_json(self.root / relative_path, _safe_json(payload))

    def record_turn(self, turn: TurnResult[Any]) -> None:
        self.emit("turn_completed", phase=turn.phase, payload={"diagnostics": turn.diagnostics, "output": turn.output})


_SECRET_KEYS = frozenset(
    {
        "api_key",
        "anthropic_auth_token",
        "auth_token",
        "authorization",
        "credential",
        "credentials",
        "password",
        "secret",
    }
)


def _safe_json(value: Any) -> Any:
    from pydantic import BaseModel, SecretStr

    if isinstance(value, BaseModel):
        return _safe_json(value.model_dump(mode="json"))
    if isinstance(value, SecretStr):
        return "**********"
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, dict):
        return {
            str(key): ("**********" if str(key).casefold() in _SECRET_KEYS else _safe_json(item))
            for key, item in value.items()
        }
    if isinstance(value, (list, tuple)):
        return [_safe_json(item) for item in value]
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)
