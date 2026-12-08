"""Environment-observed per-turn diagnosis for OfficeRL rollouts.

Labels tool calls from the observation the environment already produced (tool status, exit code,
exception class, repeated command, clipped output), feeding per-turn issue counts and the
verifiable per-turn reward penalties in ``verl.trainer.ppo.turn_rewards``.
"""

from __future__ import annotations

import dataclasses
import json
import re
from collections.abc import Iterable, Sequence
from enum import Enum
from typing import Any


class TurnIssue(str, Enum):
    """Environment-observed failure or cost kinds a turn can be labelled with."""

    TOOL_CALL_FORMAT = "tool_call_format"
    COMMAND_TIMEOUT = "command_timeout"
    COMMAND_NOT_FOUND = "command_not_found"
    MISSING_PACKAGE = "missing_package"
    UNKNOWN_ATTRIBUTE = "unknown_attribute"
    BAD_ARGUMENTS = "bad_arguments"
    INVALID_SCRIPT = "invalid_script"
    UNDEFINED_NAME = "undefined_name"
    UNKNOWN_KEY = "unknown_key"
    INVALID_VALUE = "invalid_value"
    MISSING_PATH = "missing_path"
    MALFORMED_XML = "malformed_xml"
    RUNTIME_FAILURE = "runtime_failure"
    ERROR_SUPPRESSED = "error_suppressed"
    REPEATED_ACTION = "repeated_action"
    RULE_REGRESSION = "rule_regression"
    OUTPUT_CLIPPED = "output_clipped"


#: Python exception class -> issue. Extend this table as new classes show up in the corpus.
_EXCEPTION_ISSUES: dict[str, TurnIssue] = {
    "ModuleNotFoundError": TurnIssue.MISSING_PACKAGE,
    "ImportError": TurnIssue.MISSING_PACKAGE,
    "PackageNotFoundError": TurnIssue.MISSING_PACKAGE,
    "AttributeError": TurnIssue.UNKNOWN_ATTRIBUTE,
    "TypeError": TurnIssue.BAD_ARGUMENTS,
    "SyntaxError": TurnIssue.INVALID_SCRIPT,
    "IndentationError": TurnIssue.INVALID_SCRIPT,
    "TabError": TurnIssue.INVALID_SCRIPT,
    "NameError": TurnIssue.UNDEFINED_NAME,
    "UnboundLocalError": TurnIssue.UNDEFINED_NAME,
    "KeyError": TurnIssue.UNKNOWN_KEY,
    "ValueError": TurnIssue.INVALID_VALUE,
    "FileNotFoundError": TurnIssue.MISSING_PATH,
    "NotADirectoryError": TurnIssue.MISSING_PATH,
    "XMLSyntaxError": TurnIssue.MALFORMED_XML,
    "ParseError": TurnIssue.MALFORMED_XML,
}

_EXIT_CODE_RE = re.compile(r"^\[exit code: (-?\d+|unknown)\]$", re.M)
_EXCEPTION_RE = re.compile(r"\b([A-Za-z_][A-Za-z0-9_]*(?:Error|Exception))\b\s*:", re.M)
_COMMAND_NOT_FOUND_RE = re.compile(r"^.*(?:command not found|: not found)\s*$", re.M)
_HEREDOC_RE = re.compile(r"^.*here-document.*$", re.M)
_TIMEOUT_RE = re.compile(r"^The command was cancelled because it took more than .*$", re.M)
#: The markers a tool leaves where it cut its output: Bash's stdout clip (uni_agent/tools/shell.py),
#: and ``<response clipped>``, which opens both Read's file clip and the observation-length safeguard
#: every tool result passes through (uni_agent/tools/file_ops.py, uni_agent/tools/base.py). Bash's
#: stderr clip is not one of them: it keeps the tail, which is the error report itself, and a failing
#: turn is already labelled by its failure.
_CLIPPED_RE = re.compile(r"^<stdout clipped: \d+ characters elided.*$|<response clipped>", re.M)
#: Shell and Python constructs that swallow a failure, so a broken edit reports success.
_SUPPRESSION_RE = re.compile(r"2>\s*/dev/null|\|\|\s*(?:true|:)\s*$|except\s*(?:Exception)?\s*:\s*pass", re.M)
_OBSERVATION_PREFIX = "Observation:\n"
_EVIDENCE_LIMIT = 200


@dataclasses.dataclass(frozen=True)
class Turn:
    """One tool call and the observation it produced.

    ``assistant_index`` is the position of the emitting message among the assistant
    messages of the episode. The gateway appends exactly one run of trainable tokens per
    assistant message, so this ordinal is what maps a diagnosis onto a token span.
    """

    index: int
    assistant_index: int
    tool: str
    action: str
    observation: str


@dataclasses.dataclass(frozen=True)
class TurnDiagnosis:
    """A labelled turn plus the short evidence quote that triggered the label."""

    turn: Turn
    issue: TurnIssue
    evidence: str


def turns_from_transcript(transcript: Sequence[dict[str, Any]]) -> list[Turn]:
    """Pair every tool call in an OpenAI-style transcript with its observation."""
    turns: list[Turn] = []
    pending: list[tuple[int, str, str]] = []
    assistant_index = -1
    for message in transcript:
        role = message.get("role")
        if role == "assistant":
            assistant_index += 1
            pending = [
                (assistant_index, call.get("function", {}).get("name", ""), _action_text(call.get("function", {})))
                for call in message.get("tool_calls") or []
            ]
        elif role == "tool" and pending:
            source_index, tool, action = pending.pop(0)
            turns.append(
                Turn(
                    index=len(turns),
                    assistant_index=source_index,
                    tool=tool,
                    action=action,
                    observation=str(message.get("content") or ""),
                )
            )
    return turns


def diagnose_turns(turns: Iterable[Turn]) -> list[TurnDiagnosis]:
    """Label every turn that carries a locally fixable failure, in trajectory order.

    A turn whose output was clipped is labelled ``output_clipped`` in addition to the one label
    :func:`_classify` gives it, so a clipped command is charged whether it failed, repeated an
    earlier one, or worked.
    """
    diagnoses: list[TurnDiagnosis] = []
    first_seen: dict[str, int] = {}
    for turn in turns:
        labelled = _classify(turn, first_seen)
        if labelled is not None:
            issue, evidence = labelled
            diagnoses.append(TurnDiagnosis(turn=turn, issue=issue, evidence=evidence))
        if match := _CLIPPED_RE.search(turn.observation):
            clipped = TurnDiagnosis(turn=turn, issue=TurnIssue.OUTPUT_CLIPPED, evidence=_evidence(match.group(0)))
            diagnoses.append(clipped)
        first_seen.setdefault(" ".join(turn.action.split()), turn.index)
    return diagnoses


def _classify(turn: Turn, first_seen: dict[str, int]) -> tuple[TurnIssue, str] | None:
    """Return the most informative issue for one turn, or None when it looks healthy."""
    text = turn.observation
    if text.startswith(_OBSERVATION_PREFIX):
        text = text[len(_OBSERVATION_PREFIX) :]
    body = text.strip()

    if body.startswith("Invalid action:"):
        return TurnIssue.TOOL_CALL_FORMAT, _first_line(body)
    if match := _TIMEOUT_RE.search(body):
        return TurnIssue.COMMAND_TIMEOUT, _evidence(match.group(0))

    exit_match = _EXIT_CODE_RE.search(body)
    failed = body.startswith("Error:") or (exit_match is not None and exit_match.group(1) != "0")
    if failed:
        if match := _COMMAND_NOT_FOUND_RE.search(body):
            return TurnIssue.COMMAND_NOT_FOUND, _evidence(match.group(0))
        if match := _HEREDOC_RE.search(body):
            return TurnIssue.INVALID_SCRIPT, _evidence(match.group(0))
        names = [name for name in _EXCEPTION_RE.findall(body) if name in _EXCEPTION_ISSUES]
        if names:  # a chained traceback ends with the exception that actually escaped
            name = names[-1]
            lines = re.findall(rf"^.*\b{re.escape(name)}\b\s*:.*$", body, re.M)
            evidence = _evidence(lines[-1] if lines else name)
            issue = _EXCEPTION_ISSUES[name]
            if issue is TurnIssue.MISSING_PACKAGE and "cannot import name" in evidence:
                issue = TurnIssue.UNKNOWN_ATTRIBUTE  # the module is installed; the symbol was guessed
            return issue, evidence
        return TurnIssue.RUNTIME_FAILURE, _evidence(_first_line(body))

    normalized = " ".join(turn.action.split())
    if normalized and (previous := first_seen.get(normalized)) is not None:
        return TurnIssue.REPEATED_ACTION, str(previous + 1)
    if match := _SUPPRESSION_RE.search(turn.action):
        return TurnIssue.ERROR_SUPPRESSED, _evidence(match.group(0))
    return None


def _action_text(function: dict[str, Any]) -> str:
    """The bash command when the call carries one, else the raw arguments text."""
    arguments = function.get("arguments")
    if isinstance(arguments, str):
        try:
            arguments = json.loads(arguments)
        except (TypeError, ValueError):
            return arguments
    if isinstance(arguments, dict):
        command = arguments.get("command")
        return command if isinstance(command, str) else json.dumps(arguments, ensure_ascii=False, sort_keys=True)
    return "" if arguments is None else str(arguments)


def _first_line(text: str) -> str:
    return _evidence(text.strip().splitlines()[0] if text.strip() else text)


def _evidence(text: str) -> str:
    quote = " ".join(text.split())
    return quote if len(quote) <= _EVIDENCE_LIMIT else f"{quote[:_EVIDENCE_LIMIT]}..."
