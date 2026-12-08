"""Claude backend: each turn is one Claude Agent SDK query, in the role's session."""

from __future__ import annotations

import asyncio
import importlib
import json
import re
import shutil
import tempfile
import threading
import time
import uuid
from pathlib import Path
from typing import Any

from ..preview.commands import managed_libreoffice_environment
from ..schema import canonical_json_schema
from .base import ROLE_RESPONSIBILITIES, AgentBackend, TurnSpec, _TurnRuntime, format_agent_response
from .claude_policy import (
    DIRECT_PREVIEW_DENY_RULES,
    STRUCTURED_OUTPUT_TOOL,
    agent_pre_tool_hook,
    claude_code_sandbox_settings,
)

#: Appended to the role's responsibilities as every query's system prompt.
_SYSTEM_PROMPT = (
    " Follow the tools, filesystem roots, and network access granted for the current turn. Finish every turn with "
    "the required StructuredOutput object."
)


class ClaudeBackend(AgentBackend):
    provider = "claude"

    def __init__(
        self,
        anthropic_base_url: str,
        anthropic_auth_token: str,
        model: str,
        effort: str,
        request_timeout: int,
        max_retries: int,
        max_turns: int,
        debug_llm_io: bool,
        runtime_root: Path,
        secret_files: tuple[Path, ...] = (),
    ) -> None:
        self.secret_files = secret_files  # no sandboxed command may read these
        self.anthropic_base_url = anthropic_base_url
        self._anthropic_auth_token = anthropic_auth_token
        self.model = model
        self.effort = effort
        self.request_timeout = request_timeout
        self.max_retries = max_retries
        self.max_turns = max_turns
        self.debug_llm_io = debug_llm_io

        # Like Codex's API-key mode, a throwaway CLAUDE_CONFIG_DIR in the run directory, so the CLI's transcripts and
        # .claude.json never mix with the developer's ~/.claude. It goes at close, or when the last query running then ends.
        self._home = tempfile.TemporaryDirectory(prefix=".taskgen-claude-", dir=Path(runtime_root).resolve())
        self.config_dir = Path(self._home.name)
        self._lock = threading.Lock()
        self._running = 0
        self._closed = False

    def _turn(self, spec: TurnSpec[Any], runtime: _TurnRuntime) -> tuple[dict[str, Any], str, dict[str, Any]]:
        """Run one turn in the role's session, or in a new one; the CLI retries a failed API request itself."""
        with self._lock:
            if self._closed:  # how a batch that is done stops the tasks still running
                raise RuntimeError("ClaudeBackend is closed")
            self._running += 1

        try:
            return asyncio.run(self._run_query(spec, runtime))
        finally:
            with self._lock:
                self._running -= 1
                last_out = self._closed and self._running == 0
            if last_out:
                self._home.cleanup()

    async def _run_query(
        self, spec: TurnSpec[Any], runtime: _TurnRuntime
    ) -> tuple[dict[str, Any], str, dict[str, Any]]:
        started_at = time.monotonic()
        sdk = importlib.import_module("claude_agent_sdk")
        access = spec.access
        new_session_id = str(uuid.uuid4()) if runtime.conversation_id is None else None
        resume_session_id = runtime.conversation_id

        if resume_session_id is not None:
            adopted = _adopt_session_transcript(self.config_dir, resume_session_id, access.workspace)
            if adopted is not None:
                runtime.logger.info(
                    "Claude transcript carried across workspaces | session=%s | from=%s", resume_session_id, adopted
                )

        # The query: its tools, the hook that holds them to the task, its environment and its sandbox.
        tools = [
            "Read",
            "Glob",
            "Grep",
            "Bash",
            "Write",
            "Edit",
            *(["WebFetch", "WebSearch"] if access.network else []),
        ]
        hook = agent_pre_tool_hook(
            workspace=access.workspace, read_roots=access.read_roots, network_access=access.network
        )
        max_turns = spec.max_turns if spec.max_turns is not None else self.max_turns

        env = {
            "ANTHROPIC_BASE_URL": self.anthropic_base_url,
            "ANTHROPIC_AUTH_TOKEN": self._anthropic_auth_token,
            "ANTHROPIC_API_KEY": "",  # masks any machine-level API-key override the SDK process inherits
            "CLAUDE_CONFIG_DIR": str(self.config_dir),
            "API_TIMEOUT_MS": str(self.request_timeout * 1000),
            "CLAUDE_ASYNC_AGENT_STALL_TIMEOUT_MS": str(self.request_timeout * 1000),
            "CLAUDE_CODE_MAX_RETRIES": str(self.max_retries),
            "PYTHONNOUSERSITE": "1",
            **managed_libreoffice_environment(
                timeout_seconds=self.libreoffice_timeout, broker_directory=runtime.broker_directory
            ),
        }

        sandbox = claude_code_sandbox_settings(
            access.workspace, network_access=access.network, deny_read=self.secret_files
        )
        options_kwargs: dict[str, Any] = {
            "tools": tools,
            "system_prompt": ROLE_RESPONSIBILITIES[spec.role] + _SYSTEM_PROMPT,
            "model": self.model,
            "effort": self.effort,
            "cwd": str(access.workspace),
            "max_turns": max_turns,
            "max_buffer_size": 10 * 1024 * 1024,
            "env": env,
            "output_format": {
                "type": "json_schema",
                "schema": spec.output_schema or canonical_json_schema(spec.response_model),
            },
            "allowed_tools": [*tools, STRUCTURED_OUTPUT_TOOL],
            # Every other tool is outside `tools` and refused by the hook; these are the preview executables by path.
            "disallowed_tools": DIRECT_PREVIEW_DENY_RULES,
            "hooks": {"PreToolUse": [sdk.HookMatcher(matcher=None, hooks=[hook])]},
            "permission_mode": "default",
            "setting_sources": [],
            "sandbox": sandbox,
        }

        if new_session_id:
            options_kwargs["session_id"] = new_session_id
        if resume_session_id:
            options_kwargs["resume"] = resume_session_id

        self._debug_json(
            runtime.logger,
            "Claude SDK query",
            {
                "role": spec.role,
                "phase": spec.phase,
                "cwd": str(access.workspace),
                "new_session_id": new_session_id,
                "resume_session_id": resume_session_id,
                "max_turns": max_turns,
                "tools": tools,
                "sandbox": sandbox,
            },
        )

        assistant_text, final_message = [], None
        async for message in sdk.query(prompt=spec.prompt, options=sdk.ClaudeAgentOptions(**options_kwargs)):
            if isinstance(message, sdk.AssistantMessage):
                for block in message.content:
                    if isinstance(block, sdk.TextBlock):
                        assistant_text.append(block.text)
                        self._debug(runtime.logger, "Claude assistant", block.text)
                    else:
                        self._debug(runtime.logger, "Claude tool block", repr(block))
            elif isinstance(message, sdk.ResultMessage):
                final_message = message
            elif not (isinstance(message, sdk.SystemMessage) and message.subtype == "thinking_tokens"):
                self._debug(runtime.logger, "Claude message", repr(message))

        if final_message is None:
            raise RuntimeError("Claude Agent SDK returned no final result message")
        if final_message.subtype != "success" or final_message.is_error:
            raise RuntimeError(
                f"Claude Agent SDK query failed: subtype={final_message.subtype}, errors={final_message.errors}, "
                f"result={final_message.result or chr(10).join(assistant_text)}"
            )
        if final_message.session_id != (new_session_id or resume_session_id):
            raise RuntimeError(
                f"Claude Agent SDK ran in an unexpected session: expected={new_session_id or resume_session_id}, "
                f"actual={final_message.session_id}"
            )

        output = final_message.structured_output
        if not isinstance(output, dict):
            raise RuntimeError("Claude Agent SDK returned no structured object")

        diagnostics = {
            "duration_ms": round((time.monotonic() - started_at) * 1000),
            "usage": final_message.usage,
            "details": {
                "num_turns": final_message.num_turns,
                "stop_reason": final_message.stop_reason,
                "total_cost_usd": final_message.total_cost_usd,
                "errors": final_message.errors,
                "native_max_turns": max_turns,
            },
        }
        self._debug_json(runtime.logger, "Claude result", {"conversation_id": final_message.session_id, **diagnostics})
        self._debug_json(runtime.logger, "Claude structured output", output)
        return output, str(final_message.session_id), diagnostics

    def close(self) -> None:
        """Stop new turns, forget the token, and remove the config dir unless a query is still running (it removes it then)."""
        with self._lock:
            self._closed = True
            idle = self._running == 0
        self._anthropic_auth_token = "[REDACTED]"
        if idle:
            self._home.cleanup()

    def _debug(self, logger: Any, label: str, content: str) -> None:
        if self.debug_llm_io:
            logger.info("%s\n%s", label, format_agent_response(content, self.debug_log_max_chars))

    def _debug_json(self, logger: Any, label: str, payload: Any) -> None:
        self._debug(logger, label, json.dumps(payload, ensure_ascii=False, indent=2, default=str))


def _session_project_dir(config_dir: Path, workspace: Path) -> Path:
    """Return the transcript directory Claude Code derives from a cwd.

    The CLI slugs the absolute path by replacing each separator-like character,
    so /task/initial becomes -task-initial.
    """
    return config_dir / "projects" / re.sub(r"[/._]", "-", str(workspace))


def _adopt_session_transcript(config_dir: Path, session_id: str, workspace: Path) -> Path | None:
    """Put a transcript where a resume from `workspace` will find it.

    Claude Code stores transcripts per working directory, so resuming a
    conversation after a phase moves the Generator to a sibling directory fails
    outright with "No conversation found with session ID". A Generator crosses that
    boundary once per task, from the initial workspace to the gold one, and
    the accumulated history is the whole reason the phase resumes rather than
    starting fresh -- so the transcript follows the Generator instead.

    Returns the path copied from, or None when nothing had to move: the common
    case is a resume inside the same workspace, where the CLI already has it.
    """
    target_dir = _session_project_dir(config_dir, workspace)
    if (target_dir / f"{session_id}.jsonl").exists():
        return None

    # Only sibling workspaces of this task can hold it, and the file name is a
    # UUID, so this cannot pick up another task's conversation.
    siblings = _session_project_dir(config_dir, workspace.parent).name
    candidates = [
        transcript
        for sibling in (config_dir / "projects").glob(f"{siblings}-*")
        if (transcript := sibling / f"{session_id}.jsonl").is_file()
    ]
    if not candidates:
        return None

    source = max(candidates, key=lambda path: path.stat().st_mtime_ns)
    target_dir.mkdir(parents=True, exist_ok=True)

    # Copy rather than move: the turn may still fail and be retried, and a
    # half-migrated conversation would leave nothing to fall back to.
    shutil.copy2(source, target_dir / f"{session_id}.jsonl")
    return source
