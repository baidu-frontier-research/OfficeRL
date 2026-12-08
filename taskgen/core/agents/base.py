"""The provider-neutral contract the Agent backends share: what a turn asks for, and what it returns."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Generic, Literal, TypeVar

from pydantic import BaseModel

from ..schema import NonEmptyText, StrictModel

AgentRole = Literal["generator", "auditor"]
Provider = Literal["claude", "codex"]
ResponseT = TypeVar("ResponseT", bound=BaseModel)

#: Each role's standing instructions; each backend adds how its tools are to be used.
ROLE_RESPONSIBILITIES = {
    "generator": (
        "You are the single Generator Agent responsible for one Office task from content "
        "planning through mutable initial-document construction, fixed-rule parameter binding, "
        "gold-document edits, and repairs. Preserve and use conversation history when a turn is resumed. "
        "Work only in the active workspace named in the current request, inspect existing "
        "artifacts before changing them, and choose the concrete implementation yourself. "
        "Never declare that a task passed validation or publish it; the Python orchestrator "
        "owns all acceptance decisions. Do not spawn subagents."
    ),
    "auditor": (
        "You are the single independent Auditor Agent for one Office task. Preserve and use "
        "your own review history, inspect every supplied artifact, task goal, selector, "
        "and binding, and report concrete visual, content, instruction, "
        "and GUI-feasibility findings. Use the tools and capabilities granted for the current "
        "turn, but keep the supplied Office artifact, context, renders, and references unchanged; "
        "write only review helpers and derived evidence. Never claim final pass/fail; the Python "
        "orchestrator derives decisions from concrete blocking problems. Do not spawn subagents."
    ),
}


class PreviewTarget(StrictModel):
    review_id: NonEmptyText
    office_file: Path


class TurnAccess(StrictModel):
    """What one turn may touch: it writes only its workspace, reads the read roots, and reaches the network only if allowed."""

    workspace: Path
    read_roots: tuple[Path, ...]
    network: bool = False
    preview: PreviewTarget | None = None


@dataclass(frozen=True, kw_only=True)
class TurnSpec(Generic[ResponseT]):
    role: AgentRole
    phase: str
    prompt: str
    response_model: type[ResponseT]
    access: TurnAccess
    max_turns: int | None = None
    #: The JSON schema the provider holds the reply to, when it pins more than response_model does
    #: (the Initial Auditor's report names exactly the checks it was given). None sends
    #: response_model's own schema.
    output_schema: dict[str, Any] | None = None


@dataclass(frozen=True, kw_only=True)
class TurnResult(Generic[ResponseT]):
    output: ResponseT
    phase: str
    #: What the audit records of the turn: provider, model, role, the conversation asked for and the one it ran in,
    #: and what the backend reports (its duration, usage and provider details).
    diagnostics: dict[str, Any]


@dataclass(frozen=True, kw_only=True)
class _TurnRuntime:
    conversation_id: str | None
    broker_directory: Path
    logger: logging.Logger


class ConversationStartError(RuntimeError):
    """A backend could not start a role's conversation, so no turn of it ran: whatever the task drew is unspent."""


class AgentBackend:
    """One provider's Agent runtime, shared by every task of a run.

    A backend implements ``_turn(spec, runtime) -> (output, conversation_id, diagnostics)``, which runs one turn in
    the conversation ``runtime`` names (a new one when it names none) and returns its structured output as decoded
    JSON, and ``close()``.
    """

    provider: Provider
    model: str
    libreoffice_timeout = 180  # seconds for one managed preview render or rasterization
    debug_log_max_chars = 3000  # of one debug-logged Agent message


def path_within(path: Path, root: Path) -> bool:
    path, root = path.resolve(), root.resolve()
    return path == root or root in path.parents


def format_agent_response(content: str, max_chars: int) -> str:
    if len(content) <= max_chars:
        return content
    return content[:max_chars] + f"\n... [truncated {len(content) - max_chars} chars]"
