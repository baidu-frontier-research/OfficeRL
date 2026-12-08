"""Codex backend: one isolated, long-lived app-server whose threads are the task conversations."""

from __future__ import annotations

import json
import os
import random
import tempfile
import threading
import time
from enum import Enum
from pathlib import Path
from typing import Any, Callable, Iterable, Literal, Mapping, TypeVar

from pydantic import BaseModel

from ..preview.commands import managed_libreoffice_environment
from ..schema import canonical_json_schema
from .base import (
    ROLE_RESPONSIBILITIES,
    AgentBackend,
    ConversationStartError,
    TurnSpec,
    _TurnRuntime,
    format_agent_response,
)
from .codex_auth import (
    CODEX_SECRET_ENV_NAMES,
    CodexAccountLock,
    codex_account_config_overrides,
    codex_account_environment,
    load_codex_sdk,
    prepare_codex_account_home,
    read_codex_account,
    secure_codex_auth_file,
)
from .codex_policy import (
    NETWORK_PROFILE,
    PERMISSION_PROFILES,
    READ_PROFILE,
    WRITE_PROFILE,
    install_managed_libreoffice_rule,
    permission_profile_overrides,
)

_API_KEY_ENV = "TASKGEN_CODEX_API_KEY"
_MODEL_PROVIDER = "taskgen_openai"
#: Appended to the role's responsibilities as every thread's developer instructions.
_DEVELOPER_INSTRUCTIONS = (
    " Use paths relative to the active workspace. Do not inspect parent directories or other repository paths."
    " Follow the tools, filesystem access, and network access granted for the current turn."
    " When previewing Office files, invoke managed libreoffice or soffice and managed pdftoppm only as the separate top-level "
    "commands shown in the prompt."
    " Use only their logical file names; Python owns every physical Office and preview path."
    " Never start either executable through Python subprocess, a nested shell, or an absolute executable path."
    " Return only the JSON object required by the supplied output schema."
)
#: Debug logging skips these events and the token-level deltas, and logs completed items instead.
_STREAMING_DEBUG_METHODS = frozenset(
    {
        "item/fileChange/patchUpdated",
        "item/reasoning/summaryPartAdded",
        "model/safetyBuffering/updated",
        "thread/tokenUsage/updated",
        "turn/diff/updated",
        "turn/plan/updated",
    }
)
_INPUT_ITEM_TYPES = frozenset({"hookPrompt", "userMessage"})
#: What the app-server answers when it could not create a thread at all. Its filesystem sandbox mounts the whole host,
#: so while containers come and go on the host a mount can vanish under it and every start fails for a minute or two;
#: no thread is left behind, so such a start is retried after these delays (seconds, jittered).
_UNCREATED_THREAD = "error creating thread"
THREAD_START_RETRY_DELAYS = (10, 30, 60, 120)
_T = TypeVar("_T")


class CodexBackend(AgentBackend):
    provider = "codex"

    def __init__(
        self,
        *,
        api_key: str | None,
        base_url: str | None,
        model: str,
        reasoning_effort: str,
        stream_idle_timeout_ms: int,
        max_retries: int,
        debug_llm_io: bool,
        runtime_root: Path,
        app_server_cpus: int | None,
        auth_mode: Literal["api_key", "chatgpt"] = "api_key",
        account_home: Path | None = None,
        credential_store: str = "auto",
        secret_files: tuple[Path, ...] = (),
    ) -> None:
        if auth_mode == "api_key" and (api_key is None or not api_key.strip()):
            raise ValueError("CODEX_API_KEY must be non-empty in api_key mode")

        self.auth_mode = auth_mode
        self.secret_files = secret_files  # no agent command may read these
        self._api_key = api_key.strip() if auth_mode == "api_key" else ""
        self.base_url = base_url.rstrip("/") if auth_mode == "api_key" else None
        self.model = model
        self.reasoning_effort = reasoning_effort.lower()
        self.stream_idle_timeout_ms = stream_idle_timeout_ms
        self.max_retries = max_retries
        self.debug_llm_io = debug_llm_io

        self.runtime_root = runtime_root  # the run directory: canonical, and outside the system temp dir Codex refuses
        self._app_server_cpus = _app_server_cpu_set(app_server_cpus)
        self.credential_store = credential_store
        self._sdk = load_codex_sdk()
        self.account_plan: str | None = None

        # API-key mode gets a throwaway CODEX_HOME; ChatGPT mode uses the persistent account home, one process at a time.
        self._home: tempfile.TemporaryDirectory[str] | None = None
        self._account_lock: CodexAccountLock | None = None
        if auth_mode == "api_key":
            self._home = tempfile.TemporaryDirectory(prefix=".taskgen-codex-", dir=self.runtime_root)
            self.codex_home = Path(self._home.name)
        else:
            self.codex_home = prepare_codex_account_home(Path(account_home))
            self._account_lock = CodexAccountLock(self.codex_home)
            self._account_lock.acquire()
        install_managed_libreoffice_rule(self.codex_home)

        self._codex: Any | None = None
        self._codex_lock = threading.Lock()
        self._sandbox_helper: Path | None = None
        self._closed = False

    def _turn(self, spec: TurnSpec[Any], runtime: _TurnRuntime) -> tuple[dict[str, Any], str, dict[str, Any]]:
        """Run one turn in the conversation ``runtime`` names, or in a new thread."""
        if self._closed:  # how a batch that is done stops the tasks still running
            raise RuntimeError("CodexBackend is closed")
        self._ensure_codex(runtime.logger)
        workspace, network = spec.access.workspace, spec.access.network
        operation = "start" if runtime.conversation_id is None else "resume"

        # Both auth modes run every turn under a taskgen.core permission profile, the one way the
        # app-server can deny reads (the legacy sandbox modes read the whole disk): the profiles
        # deny the auth cache and the config files holding keys. A new thread starts on the
        # read-only profile as a conservative fallback, a resume restores history without owning
        # execution authority, and every turn then selects its complete profile.
        profile = NETWORK_PROFILE if network else WRITE_PROFILE
        wire_params = {
            "approvalPolicy": "never",
            "config": self._thread_config(
                network_enabled=network, libreoffice_broker_directory=runtime.broker_directory
            ),
            "cwd": str(workspace),
            "developerInstructions": ROLE_RESPONSIBILITIES[spec.role] + _DEVELOPER_INSTRUCTIONS,
            "model": self.model,
            "permissions": READ_PROFILE,
        }
        self._debug_json(
            runtime.logger,
            "Codex SDK turn",
            {
                "role": spec.role,
                "phase": spec.phase,
                "cwd": str(workspace),
                "requested_conversation_id": runtime.conversation_id,
                "permission_profile": profile,
                "network_access": network,
            },
        )

        # The thread. A start is retried only when the server says it created none (see thread_lifecycle_with_retries):
        # any other failed start can have created a thread whose id never reached us, and a retry could leave an
        # untracked sibling.
        lifecycle_started = time.monotonic()
        thread, lifecycle_profile = thread_lifecycle_with_retries(
            lambda: self._thread_lifecycle(operation, runtime.conversation_id, wire_params),
            operation=operation,
            logger=runtime.logger,
            redact=self._safe_text,
            closed=lambda: self._closed,
        )
        lifecycle_ms = round((time.monotonic() - lifecycle_started) * 1000)
        thread_id = thread.id
        if runtime.conversation_id and thread_id != runtime.conversation_id:
            raise RuntimeError(
                f"Codex SDK failed to resume the requested thread: expected={runtime.conversation_id}, actual={thread_id}"
            )

        # The turn, on its permission profile. openai-codex has permission profiles in the app-server but no
        # `permissions` argument on its high-level Thread API, so the turn starts the way `Thread.turn` does: the
        # handle's subscription is registered before turn/start returns, so no early event is dropped.
        params = {
            "approvalPolicy": "never",
            "cwd": str(workspace),
            "effort": self.reasoning_effort,
            "outputSchema": spec.output_schema or canonical_json_schema(spec.response_model),
            "permissions": profile,
        }
        if self.debug_llm_io:
            params["summary"] = "detailed"  # public reasoning summaries, not private chain-of-thought

        turn_started = time.monotonic()
        effective_profile, completed, items, usage = profile, None, [], None
        try:
            started, subscription = thread._client._start_turn(thread_id, spec.prompt, params, for_handle=True)
            turn = self._sdk.TurnHandle(
                thread._client,
                thread_id,
                _require_id(started.turn.id, "Codex app-server returned a turn without an id"),
                _subscription=subscription,
            )
            stream = turn.stream()
            try:
                for event in stream:
                    self._debug_event(event, runtime.logger)
                    if event.method == "item/completed":
                        items.append(event.payload.item)
                    elif event.method == "thread/tokenUsage/updated":
                        usage = event.payload.token_usage
                    elif (
                        event.method == "thread/settings/updated"
                        and event.payload.thread_settings.active_permission_profile is not None
                    ):
                        effective_profile = event.payload.thread_settings.active_permission_profile.id
                    elif event.method == "turn/completed":
                        completed = event.payload
            finally:
                stream.close()

            if completed is None:
                raise RuntimeError("Codex turn completed event not received")
            status = _enum_value(completed.turn.status)
            if status != "completed":
                error = completed.turn.error
                raise RuntimeError(f"Codex SDK turn ended with status {error.message if error is not None else status}")
            if effective_profile != profile:
                raise RuntimeError(
                    f"Codex turn selected an unexpected permission profile: requested={profile}, "
                    f"effective={effective_profile or 'unknown'}"
                )
        except Exception as exc:
            self._debug_json(
                runtime.logger,
                "Codex failure",
                {
                    "role": spec.role,
                    "phase": spec.phase,
                    "conversation_id": thread_id,
                    "error": self._safe_text(str(exc)),
                },
            )
            raise RuntimeError("Codex SDK turn failed: " + self._safe_text(str(exc))) from None

        # Its structured output, the final assistant message, as JSON; the session validates it against the response model.
        final_response = _final_response_from_items(items or completed.turn.items)
        if not isinstance(final_response, str) or not final_response.strip():
            raise RuntimeError("Codex SDK returned no final response")
        try:
            output = json.loads(final_response)
        except json.JSONDecodeError as exc:
            raise RuntimeError(
                f"Codex SDK final response is not valid JSON: line={exc.lineno}, column={exc.colno}"
            ) from None

        state = completed.turn
        duration_ms = (
            state.duration_ms if isinstance(state.duration_ms, int) else round((time.monotonic() - turn_started) * 1000)
        )
        diagnostics = {
            "duration_ms": duration_ms,
            "usage": _jsonable(usage),
            "details": {
                "turn_id": str(state.id),
                "account_plan": self.account_plan,
                "lifecycle": {
                    "operation": operation,
                    "duration_ms": lifecycle_ms,
                    "permission_profile": lifecycle_profile,
                },
                "permission_profile": profile,
                "network_access": network,
            },
        }
        self._debug_json(runtime.logger, "Codex result", {"conversation_id": thread_id, **diagnostics})
        self._debug_json(runtime.logger, "Codex structured output", output)
        return output, thread_id, diagnostics

    def _debug_event(self, event: Any, logger: Any) -> None:
        """Log a completed item or a turn's start and end, never token-level deltas."""
        method, payload = event.method, event.payload
        if (
            not self.debug_llm_io
            or method in _STREAMING_DEBUG_METHODS
            or method.endswith(("Delta", "/delta", "/progress"))
            or method == "item/started"
        ):
            return
        if method == "item/completed":
            item_type = _enum_value(payload.item.root.type) or "unknown"
            if item_type not in _INPUT_ITEM_TYPES:
                self._debug_json(
                    logger,
                    f"Codex {item_type} completed",
                    {"turn_id": payload.turn_id, "item": _debug_item(payload.item)},
                )
        elif method in {"turn/started", "turn/completed"}:
            turn = payload.turn
            self._debug_json(
                logger,
                f"Codex turn {method.split('/')[1]}",
                {
                    "thread_id": payload.thread_id,
                    "turn_id": turn.id,
                    "status": _enum_value(turn.status),
                    "started_at": turn.started_at,
                    "completed_at": turn.completed_at,
                    "duration_ms": turn.duration_ms,
                    "error": _jsonable(turn.error),
                },
            )
        else:
            self._debug_json(logger, f"Codex event | {method}", _jsonable(payload))

    def _spawn_app_server(self, sdk: Any, config: Any) -> Any:
        """Start the app-server confined to this backend's CPU set.

        `CodexClient.start` runs `subprocess.Popen` on the calling thread, and a
        child inherits the affinity of the thread that spawned it, so narrowing
        this thread across construction is what reaches the subprocess. The mask
        has to be in place *before* the spawn: tokio reads it once at startup to
        size its worker pool, so pinning afterwards would move the threads
        without reducing how many were created. A pid of 0 is the calling
        thread, not the process, so the other batch workers keep the full mask.
        """
        if not self._app_server_cpus:
            return sdk.Codex(config=config)
        inherited = os.sched_getaffinity(0)
        os.sched_setaffinity(0, self._app_server_cpus)
        try:
            return sdk.Codex(config=config)
        finally:
            os.sched_setaffinity(0, inherited)

    def _ensure_codex(self, logger: Any) -> Any:
        """The app-server, started on the first turn of the run and checked before any model turn."""
        with self._codex_lock:
            if self._codex is not None:
                return self._codex

            environment = codex_account_environment(self.codex_home)
            overrides = permission_profile_overrides(self.codex_home, self.secret_files)
            if self.auth_mode == "api_key":
                # The custom provider reads only this; the standard OpenAI/Codex names stay masked.
                environment[_API_KEY_ENV] = self._api_key
            else:
                overrides = (*codex_account_config_overrides(self.credential_store), *overrides)

            codex = None
            try:
                codex = self._spawn_app_server(
                    self._sdk,
                    self._sdk.CodexConfig(config_overrides=overrides, cwd=str(self.codex_home), env=environment),
                )
                self._sandbox_helper = _find_sandbox_helper(self.codex_home)
                if self.auth_mode == "chatgpt":
                    self.account_plan = read_codex_account(codex)
                    secure_codex_auth_file(self.codex_home)
                rows = codex._client._request_raw("permissionProfile/list", {"cwd": str(self.runtime_root)})["data"]
                missing = [
                    name
                    for name in PERMISSION_PROFILES
                    if name not in {row.get("id") for row in rows if row.get("allowed")}
                ]
                if missing:
                    raise RuntimeError(
                        "Required Codex permission profiles are missing or disallowed: " + ", ".join(missing)
                    )
            except Exception as exc:
                if codex is not None:
                    codex.close()
                raise RuntimeError("Failed to start Codex app-server: " + self._safe_text(str(exc))) from None

            self._codex = codex
            logger.info(
                "Codex runtime ready | auth_mode=%s | account_plan=%s | home=%s | sandbox_helper=%s | app_server_cpus=%s",
                self.auth_mode,
                self.account_plan,
                self.codex_home,
                self._sandbox_helper,
                len(self._app_server_cpus) or "unpinned",
            )
            return codex

    def _thread_config(self, *, network_enabled: bool, libreoffice_broker_directory: Path) -> dict[str, Any]:
        # The agent's shell inherits this process's environment, minus the key variables (by name, and
        # Codex's own default *KEY*/*SECRET*/*TOKEN* excludes) and plus the managed preview commands.
        inherited = os.environ.copy()
        inherited["PATH"] = os.pathsep.join((str(self._sandbox_helper.parent), inherited.get("PATH", os.defpath)))
        shell_environment_policy = {
            "inherit": "all",
            "ignore_default_excludes": False,
            "filters": {name: "exclude" for name in (*CODEX_SECRET_ENV_NAMES, "CODEX_HOME")},
            "set": managed_libreoffice_environment(
                inherited=inherited,
                timeout_seconds=self.libreoffice_timeout,
                broker_directory=libreoffice_broker_directory,
            ),
        }

        config: dict[str, Any] = {
            # Off for every thread: plugins, the ChatGPT apps of the codex_apps server (their calls
            # leave through the app-server, so a turn's network setting does not hold them), the
            # built-in image generation, and subagents as far as multi_agent reaches -- on models
            # whose catalog entry asks for subagents only agents.enabled=false stops them, a key
            # openai-codex 0.154 added and 0.144 rejects outright. `features` is one nested table,
            # which replaces the process-wide table for the thread, so the features.network_proxy
            # of permission_profile_overrides does not reach a thread.
            # A thread keeps the config it started with: resuming a loaded thread ignores config.
            "features": {
                "multi_agent": False,
                "multi_agent_v2": False,
                "enable_fanout": False,
                "plugins": False,
                "remote_plugin": False,
                "apps": False,
                "image_generation": False,
                "standalone_web_search": network_enabled,
            },
            "web_search": "live" if network_enabled else "disabled",
            "shell_environment_policy": shell_environment_policy,
        }

        if self.auth_mode == "api_key":
            config["model_provider"] = _MODEL_PROVIDER
            config["model_providers"] = {
                _MODEL_PROVIDER: {
                    "name": "taskgen.core OpenAI Responses",
                    "base_url": self.base_url,
                    "env_key": _API_KEY_ENV,
                    "wire_api": "responses",
                    "request_max_retries": self.max_retries,
                    "stream_max_retries": self.max_retries,
                    "stream_idle_timeout_ms": self.stream_idle_timeout_ms,
                    "supports_standalone_web_search": network_enabled,
                }
            }

        return config

    def _thread_lifecycle(
        self, operation: str, thread_id: str | None, wire_params: Mapping[str, Any]
    ) -> tuple[Any, str]:
        """Start a thread on the read-only profile, or resume one for its history; return it and its active profile."""
        payload = dict(wire_params)
        if operation == "resume":
            # A turn's profile is a thread setting in the app-server. Resume does not pretend to make it
            # temporary; the next turn selects its own complete profile before the model can run a command.
            payload["threadId"] = thread_id
            payload.pop("permissions")

        method = f"thread/{operation}"
        response = self._codex._client._request_raw(method, payload)
        actual_thread_id = _require_id(response["thread"]["id"], f"Codex {method} returned a thread without an id")
        active_profile = str((response.get("activePermissionProfile") or {}).get("id", "")).strip()

        if active_profile not in PERMISSION_PROFILES:
            raise RuntimeError(
                f"Codex lifecycle selected an unmanaged permission profile: effective={active_profile or 'unknown'}"
            )
        if operation == "start" and active_profile != READ_PROFILE:
            raise RuntimeError(f"A new Codex thread did not use the read-only fallback: effective={active_profile}")
        return self._sdk.Thread(self._codex._client, actual_thread_id), active_profile

    def _safe_text(self, value: str) -> str:
        if not self._api_key:
            return value
        return value.replace(self._api_key, "[REDACTED]")

    def _debug_json(self, logger: Any, label: str, payload: Any) -> None:
        if self.debug_llm_io:
            content = self._safe_text(json.dumps(payload, ensure_ascii=False, indent=2, default=str))
            logger.info(f"{label}\n{format_agent_response(content, self.debug_log_max_chars)}")

    def close(self) -> None:
        """Stop the app-server, forget the key, re-secure the auth cache, and release the home; the first failure is raised."""
        if self._closed:
            return
        self._closed = True

        close_error: RuntimeError | None = None
        try:
            if self._codex is not None:
                self._codex.close()
        except Exception as exc:
            close_error = RuntimeError("Codex app-server cleanup failed: " + self._safe_text(str(exc)))
        finally:
            self._codex = None
            self._api_key = "[REDACTED]"
            if self.auth_mode == "chatgpt":
                try:
                    secure_codex_auth_file(self.codex_home)
                except Exception as exc:
                    close_error = close_error or RuntimeError("Codex auth-cache cleanup failed: " + str(exc))
            if self._home is not None:
                self._home.cleanup()
            if self._account_lock is not None:
                self._account_lock.release()

        if close_error is not None:
            raise close_error


def _final_response_from_items(items: Iterable[Any]) -> str | None:
    """The final public assistant message among a turn's completed items."""
    fallback = None
    for item in reversed(tuple(items)):
        root = item.root
        if _enum_value(root.type) != "agentMessage" or not isinstance(root.text, str):
            continue
        phase = _enum_value(root.phase)
        if phase == "final_answer":
            return root.text
        if phase is None and fallback is None:
            fallback = root.text
    return fallback


def _debug_item(item: Any) -> Any:
    """A completed item for the debug log; a reasoning item shows its summary only."""
    root = item.root
    item_type = _enum_value(root.type)
    if item_type != "reasoning":
        return _jsonable(root)
    return {
        "id": root.id,
        "type": item_type,
        "summary": _jsonable(root.summary) or [],
        "private_content_suppressed": bool(root.content),
    }


def _require_id(value: Any, message: str) -> str:
    text = str(value).strip() if value is not None else ""
    if not text:
        raise RuntimeError(message)
    return text


def _enum_value(value: Any) -> str | None:
    if value is None:
        return None
    return str(value.value if isinstance(value, Enum) else value)


def thread_lifecycle_with_retries(
    lifecycle: Callable[[], _T],
    *,
    operation: str,
    logger: Any,
    redact: Callable[[str], str] = str,
    closed: Callable[[], bool] = lambda: False,
    sleep: Callable[[float], None] = time.sleep,
    delays: tuple[float, ...] = THREAD_START_RETRY_DELAYS,
) -> _T:
    """``lifecycle()``, a thread start retried after ``delays`` while the server says it created no thread.

    A start that still fails raises ConversationStartError, so the caller knows no turn ran; a failed resume raises a
    RuntimeError and is never retried, its thread having history the caller depends on.
    """
    for attempt in range(len(delays) + 1):
        try:
            return lifecycle()
        except Exception as exc:
            message = redact(str(exc))
            if operation == "start" and _UNCREATED_THREAD in message and attempt < len(delays) and not closed():
                delay = delays[attempt] * random.uniform(0.75, 1.25)
                logger.warning(
                    "Codex created no thread; retrying the start in %.0fs (%s of %s): %s",
                    delay,
                    attempt + 1,
                    len(delays),
                    message[:300],
                )
                sleep(delay)
                continue
            if operation == "start":
                raise ConversationStartError(
                    f"Codex SDK thread start failed before a traceable id was returned: {message}"
                ) from None
            raise RuntimeError(f"Codex SDK thread resume failed: {message}") from None
    raise AssertionError("unreachable")


def _app_server_cpu_set(requested: int | None) -> frozenset[int]:
    """Return the CPUs the Codex app-server subprocess should be confined to.

    The app-server only multiplexes streams, but its tokio runtime sizes its
    worker pool from `available_parallelism()`, which on Linux reads the
    affinity mask. Left unconfined on a many-core host it starts one worker per
    core and schedules threads across every CPU, which widens the process's
    `mm_cpumask` until each page-table change fans a TLB shootdown out to the
    whole machine. Those shootdowns interrupt every core, including cores
    running unrelated work, and no cgroup or cpuset on the *other* workloads
    can fence them out. Confining the app-server keeps both its worker pool and
    its shootdown domain proportional to the turns it serves rather than to the
    host's core count.

    An empty result means leave the mask alone: pinning was not requested, the
    platform offers no affinity control, or the inherited mask is already no
    wider than the request.
    """
    if requested is None or not hasattr(os, "sched_getaffinity"):
        return frozenset()
    # Start from the inherited mask so an outer taskset or cpuset still bounds us.
    available = sorted(os.sched_getaffinity(0))
    if requested >= len(available):
        return frozenset()
    return frozenset(available[:requested])


def _find_sandbox_helper(codex_home: Path) -> Path:
    """The sandbox helper alias the runtime created; without one no model turn starts."""
    # Codex keeps the aliases under tmp/arg0 up to some version and under tmp/arg0-<os> from then
    # on (tmp/arg0-linux in 0.163.0). A persistent ChatGPT CODEX_HOME may hold aliases of earlier
    # processes, so the newest one is taken.
    helpers = [
        helper
        for helper in codex_home.glob("tmp/arg0*/codex-arg0*/codex-linux-sandbox")
        if helper.is_file() and os.access(helper, os.X_OK)
    ]
    if not helpers:
        raise RuntimeError(
            f"Codex did not create an executable codex-linux-sandbox alias under its isolated CODEX_HOME: "
            f"{codex_home}. Refusing to start a model turn."
        )
    return max(helpers, key=lambda helper: helper.stat().st_mtime_ns)


def _jsonable(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, float, bool, list, dict)):
        return value
    if isinstance(value, BaseModel):
        return value.model_dump(mode="json", by_alias=True)
    return str(value)
