"""Strict models and canonical schemas for persisted and Agent data, and the atomic write of a JSON file."""

from __future__ import annotations

import json
import os
import uuid
from pathlib import Path
from typing import Annotated, Any, Mapping

from jsonschema import Draft202012Validator
from pydantic import BaseModel, ConfigDict, StringConstraints

NonEmptyText = Annotated[str, StringConstraints(strip_whitespace=True, min_length=1)]


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid", frozen=True, strict=True, validate_default=True)


def validate_json_instance(value: Any, schema: Mapping[str, Any]) -> list[str]:
    """Return Draft 2020-12 errors for dynamic rule contracts."""
    errors = Draft202012Validator(schema).iter_errors(value)
    return [f"{'.'.join(str(part) for part in error.absolute_path) or '$'}: {error.message}" for error in errors]


def canonical_json_schema(model: type[BaseModel]) -> dict[str, Any]:
    """Return Pydantic's validation schema with its local ``#/$defs/`` references inlined."""
    raw = model.model_json_schema(mode="validation")
    definitions = raw.get("$defs", {})

    def resolve(node: Any) -> Any:
        if isinstance(node, list):
            return [resolve(item) for item in node]
        if not isinstance(node, dict):
            return node
        if isinstance(node.get("$ref"), str):
            resolved = resolve(definitions[node["$ref"].removeprefix("#/$defs/")])
            resolved.update(resolve({key: value for key, value in node.items() if key != "$ref"}))
            return resolved
        return {key: resolve(value) for key, value in node.items() if key != "$defs"}

    return resolve(raw)


def atomic_write_json(path: Path, payload: Any) -> None:
    """Write a JSON file whole or not at all: to a temporary file beside it, then renamed over it."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f".{path.name}.{uuid.uuid4().hex}.tmp")
    temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(temporary, path)
