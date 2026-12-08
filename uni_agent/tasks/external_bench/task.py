"""Roll out one external-benchmark episode and save its produced files (no scoring).

Supports fixed output paths (``collect``), changed-file scanning (``collect_changed``),
and optional single follow-up replies (``followup``). Writes ``files/``, ``transcript.json``,
and finally ``episode.json`` under ``<output_dir>/episodes/<instance_id>/<episode_key>/``.
Official benchmark scorers under ``third_party/`` grade the saved directory offline.
"""

from __future__ import annotations

import asyncio
import base64
import hashlib
import json
import logging
import os
import posixpath
import re
import time
import uuid
from pathlib import Path
from typing import Any

from pydantic import Field, model_validator

from ...agents.base import AgentResult
from ..base import Task, TaskConfig, TaskResult
from ..office_rl.prompts import SYSTEM_PROMPT
from ..registry import register_task

logger = logging.getLogger(__name__)


class ExternalBenchTaskConfig(TaskConfig):
    """One episode of an external office benchmark."""

    name: str = "external_bench"
    system_prompt: str = Field(
        default=SYSTEM_PROMPT,
        description="System message prepended at run time (defaults to the office_rl prompt).",
    )
    output_dir: str = Field(
        default="",
        description=(
            "Shared absolute output root; empty defaults to "
            "`$REPO_ROOT/.runtime/external_bench/<benchmark>/$UNI_AGENT_RUN_ID`."
        ),
    )
    resume: bool = Field(
        default=True,
        description="Skip episodes whose `episode.json` already exists (gateway sessions only).",
    )
    agent_budgets: dict[str, dict[str, Any]] = Field(
        default_factory=dict,
        description="Per-benchmark agent config overrides applied on validation.",
    )

    @model_validator(mode="after")
    def _apply_agent_budget(self) -> ExternalBenchTaskConfig:
        budget = self.agent_budgets.get(self.metadata.get("benchmark", ""))
        if budget:
            # Validated again rather than copied, so a budget naming a field the agent lacks fails.
            self.agent = type(self.agent).model_validate({**self.agent.model_dump(), **budget})
        return self


@register_task("external_bench")
class ExternalBenchTask(Task):
    """Seed the inputs, run the configured agent, keep the declared outputs."""

    name = "external_bench"
    config_model = ExternalBenchTaskConfig

    async def run(self) -> TaskResult:
        cfg: ExternalBenchTaskConfig = self.config  # type: ignore[assignment]
        metadata = cfg.metadata
        session = session_name(cfg.agent.model.base_url or "")
        key = episode_key(session)
        episode_dir = Path(output_dir(cfg)) / "episodes" / _path_safe(metadata["instance_id"]) / key
        info = {"score_source": "external", "benchmark": metadata["benchmark"], "episode_dir": str(episode_dir)}

        if cfg.resume and key.startswith("rollout-") and (episode_dir / "episode.json").is_file():
            logger.info("skipping %s %s: already kept in %s", metadata["instance_id"], key, episode_dir)
            return TaskResult(reward=None, skipped=True, extra_info={**info, "skipped": True})

        logger.info("starting external_bench episode (%s %s %s)", metadata["benchmark"], metadata["instance_id"], key)
        async with self.build_sandbox() as sandbox:
            for seed in metadata["seed_files"]:
                await sandbox.write_file(seed["path"], await asyncio.to_thread(seed_content, seed))
            # The agent is told to write its outputs to these paths; the directories exist so a
            # missing one is never the reason an output is missing.
            output_dirs = sorted({posixpath.dirname(path) for path in metadata["collect"]})
            if output_dirs:
                await sandbox.exec(["mkdir", "-p", *output_dirs])
            # Whatever else the benchmark's machine has that the image does not, set up by the pool
            # builder; a step that fails is a broken environment, not an agent failure.
            for argv in metadata.get("prepare") or ():
                prepared = await sandbox.exec(list(argv))
                if prepared.exit_code != 0:
                    raise RuntimeError(f"prepare step {argv} failed: {prepared.stderr.strip()}")
            # A benchmark whose deliverables have no fixed names says where to look instead, and
            # what is there before the agent starts is what "changed" is measured against.
            changed_spec = metadata.get("collect_changed")
            before = await snapshot(sandbox, changed_spec["root"]) if changed_spec else {}
            # A benchmark whose user answers the agent's first reply: what the files were before
            # that reply is what says whether the agent edited before it asked.
            followup = metadata.get("followup")
            before_first = await snapshot(sandbox, followup["root"]) if followup else {}

            started = time.monotonic()
            agent_result = await self.build_agent().run(sandbox=sandbox, messages=_messages(cfg))
            first_turn = None
            if followup:
                agent_result, first_turn = await self._follow_up(sandbox, followup, agent_result, before_first, started)
            elapsed = time.monotonic() - started

            collected: dict[str, bytes] = {}
            missing: list[str] = []
            # Read back when present, and not missed when absent: a marker the agent writes only
            # when it has something to declare, say.
            optional = set(metadata.get("optional") or ())
            for path in metadata["collect"]:
                exists = await sandbox.exec(["test", "-f", path])
                if exists.exit_code == 0:
                    collected[path] = await sandbox.read_file(path)
                elif path not in optional:
                    missing.append(path)
            mtime_ns: dict[str, int] = {}
            if changed_spec:
                after = await snapshot(sandbox, changed_spec["root"])
                for path in changed_files(before, after, changed_spec["extensions"]):
                    collected[path] = await sandbox.read_file(path)
                    mtime_ns[path] = after[path][1]

        record = {
            "benchmark": metadata["benchmark"],
            "instance_id": metadata["instance_id"],
            "episode_key": key,
            "session": session,
            "model": cfg.agent.model.model_name,
            "finished": agent_result.finished,
            "elapsed_s": round(elapsed, 3),
            "collected": sorted(collected),
            "missing": missing,
            **{name: agent_result.info.get(name) for name in _AGENT_INFO},
            # The budget the episode ran under, which `agent_budgets` sets per benchmark, in the
            # agent's own fields for it.
            "budget": {name: getattr(cfg.agent, name) for name in _BUDGET if name in type(cfg.agent).model_fields},
            # When the agent last wrote each changed file: a scorer that picks the newest of several
            # candidates needs it, and the copies kept under files/ carry the time they were kept.
            "mtime_ns": mtime_ns,
            # Facts the pool builder wants the scorer to be able to check against, such as the
            # digest of the input the scorer's own baseline must match. Carried, never read here.
            "record": metadata.get("record") or {},
            # For a row with a `followup`: the agent's first reply, what it changed before giving
            # it, and whether the user's reply was sent (`_follow_up`).
            "first_turn": first_turn,
        }
        await asyncio.to_thread(write_episode, episode_dir, record, collected, agent_result.transcript)
        logger.info(
            "external_bench episode kept (%s %s %s): finished=%s collected=%d missing=%s",
            metadata["benchmark"],
            metadata["instance_id"],
            key,
            agent_result.finished,
            len(collected),
            missing,
        )
        delivered = not missing and (bool(mtime_ns) or not changed_spec)
        return TaskResult(
            reward=None,
            finished=agent_result.finished,
            extra_info={**info, "delivered": delivered},
        )

    async def _follow_up(
        self, sandbox: Any, followup: dict, first: Any, before: dict[str, list[int]], started: float
    ) -> tuple[Any, dict[str, Any]]:
        """Send the user's fixed reply after the agent's first turn, and continue the conversation.

        Sent only after a first turn that ended on its own (a plain reply or a finish tool) and left
        every file with one of the watched extensions as it was: an agent that edited before asking
        has given its first attempt, and a later reply would not replace it. The continuation runs
        on what is left of the episode's step and time budget, so the two turns together are held
        to the budget one episode has. Only ReAct takes a conversation to continue; Claude Code
        runs one prompt, and its first turn is all it gets.
        """
        cfg: ExternalBenchTaskConfig = self.config  # type: ignore[assignment]
        edited = changed_files(before, await snapshot(sandbox, followup["root"]), followup["extensions"])
        info = first.info
        budget = {}
        if getattr(cfg.agent, "max_steps", None) is not None:
            budget["max_steps"] = cfg.agent.max_steps - (info.get("steps") or 0)
        if getattr(cfg.agent, "time_limit_s", None) is not None:
            budget["time_limit_s"] = cfg.agent.time_limit_s - (time.monotonic() - started)
        if edited:
            not_sent = "edited_before_reply"
        elif info.get("termination_reason") != "finished":
            not_sent = f"first_turn_{info.get('termination_reason')}"
        elif cfg.agent.name != "react":
            not_sent = "agent_cannot_continue"
        elif any(value <= 0 for value in budget.values()):
            not_sent = "budget_spent"
        else:
            not_sent = None
        record = {
            "reply": last_reply(first.transcript),
            "changed": edited,
            **{name: info.get(name) for name in ("steps", "num_tool_calls", "termination_reason")},
            "followup_sent": not_sent is None,
            "not_sent": not_sent,
            # Verbatim, for a scorer that checks the reply the operator sent against its own copy.
            "sent_reply": None if not_sent else followup["message"],
        }
        if not_sent:
            return first, record

        logger.info("sending the follow-up reply after %s steps", info.get("steps"))
        agent = self.build_agent()
        agent.config = type(cfg.agent).model_validate({**cfg.agent.model_dump(), **budget})
        messages = [*first.transcript, {"role": "user", "content": followup["message"]}]
        second = await agent.run(sandbox=sandbox, messages=messages)
        # The counters cover both turns; the rest (termination, final context size) is the second's.
        merged = {**second.info, **{name: (info.get(name) or 0) + (second.info.get(name) or 0) for name in _COUNTERS}}
        return AgentResult(transcript=second.transcript, info=merged, finished=second.finished), record


#: What the agent reports about its own run, copied into the record for the scorers' reports.
_AGENT_INFO = (
    "steps",
    "num_tool_calls",
    "timeouts",
    "errors",
    "total_tokens",
    "error",
    "termination_reason",
)

#: The counters of `_AGENT_INFO` that add up across the turns of a followed-up episode.
_COUNTERS = ("steps", "num_tool_calls", "timeouts", "errors")

#: The agent fields that bound an episode: steps and wall clock for ReAct, turns and wall clock for
#: Claude Code. The record keeps the ones its agent has.
_BUDGET = ("max_steps", "time_limit_s", "max_turns", "run_timeout")

#: The rollout ordinal the gateway puts in every session id, ``session-sample-<i>-rollout-<n>-<uuid>``.
#: The sample index is left out on purpose: it is the row's position in the batch, which the
#: instance id already says more reliably.
_ROLLOUT_RE = re.compile(r"-rollout-(\d+)-")


def session_name(url: str) -> str:
    """The gateway session id in one of its own addresses, or ``""`` for a bare endpoint."""
    parts = url.rstrip("/").split("/sessions/")
    return parts[1].split("/")[0] if len(parts) > 1 else ""


def episode_key(session: str) -> str:
    """``rollout-<n>`` when the session says which rollout this is, else a fresh ``ep-<uuid>``."""
    match = _ROLLOUT_RE.search(session)
    return f"rollout-{match.group(1)}" if match else f"ep-{uuid.uuid4().hex[:12]}"


def output_dir(cfg: ExternalBenchTaskConfig) -> str:
    if cfg.output_dir:
        return cfg.output_dir
    repo_root = os.environ.get("REPO_ROOT") or os.getcwd()
    run_id = os.environ.get("UNI_AGENT_RUN_ID") or "unstamped"
    # `eval_bench.sh` sets a readable `<policy>_<run id>` name and plumbs it to the Ray workers
    # through `submit.sh`; fall back to the bare run id for any caller that does not.
    run_name = os.environ.get("UNI_AGENT_RUN_NAME") or run_id
    return str(Path(repo_root) / ".runtime" / "external_bench" / cfg.metadata["benchmark"] / run_name)


def seed_content(seed: dict) -> bytes:
    """A seed's bytes: carried in the row, or read from shared storage and checked against the
    digest the pool was built with."""
    # A pool mixing both kinds comes back from parquet with every key on every seed, the absent
    # ones as None, so presence is tested by value.
    if seed.get("content_b64") is not None:
        return base64.b64decode(seed["content_b64"])
    host_path = Path(seed["host_path"])
    if not host_path.is_absolute():
        # Recorded relative to the repository (`pool.make_row`). Not the working directory: a Ray
        # worker runs in an unpacked copy of it, which leaves `third_party/` out.
        host_path = Path(os.environ.get("REPO_ROOT") or os.getcwd()) / host_path
    content = host_path.read_bytes()
    if hashlib.sha256(content).hexdigest() != seed["sha256"]:
        raise RuntimeError(
            f"{host_path} changed since the pool was built; rebuild the pool rather than start "
            "an episode from an input its scorer's baseline does not match"
        )
    return content


#: Every regular file under a root, as ``{absolute path: [size, mtime_ns, ctime_ns]}``. Symbolic
#: links are neither followed nor listed.
_SNAPSHOT = r"""
import json, os, stat, sys
files = {}
for directory, _, names in os.walk(sys.argv[1]):
    for name in names:
        path = os.path.join(directory, name)
        info = os.lstat(path)
        if stat.S_ISREG(info.st_mode):
            files[path] = [info.st_size, info.st_mtime_ns, info.st_ctime_ns]
print(json.dumps(files))
"""


async def snapshot(sandbox: Any, root: str) -> dict[str, list[int]]:
    listed = await sandbox.exec(["python3", "-c", _SNAPSHOT, root])
    if listed.exit_code != 0:
        raise RuntimeError(f"could not list {root}: {listed.stderr.strip()}")
    return json.loads(listed.stdout)


def changed_files(before: dict[str, list[int]], after: dict[str, list[int]], extensions: list[str]) -> list[str]:
    """The files with one of ``extensions`` that are new, or whose size or times moved. A file the
    agent re-saved unchanged counts as changed, as it does for a harness that diffs the same way."""
    wanted = {extension.lower() for extension in extensions}
    return sorted(
        path
        for path, stats in after.items()
        if posixpath.splitext(path)[1].lower() in wanted and before.get(path) != stats
    )


def write_episode(
    episode_dir: Path, record: dict[str, Any], collected: dict[str, bytes], transcript: list[dict[str, Any]]
) -> None:
    """Keep the collected files and the transcript, then the record that vouches for them."""
    files_dir = episode_dir / "files"
    for path, content in collected.items():
        target = files_dir / path.lstrip("/")
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)
    episode_dir.mkdir(parents=True, exist_ok=True)
    (episode_dir / "transcript.json").write_text(
        json.dumps(transcript, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    partial = episode_dir / "episode.json.partial"
    partial.write_text(json.dumps(record, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    partial.replace(episode_dir / "episode.json")


def last_reply(transcript: list[dict[str, Any]]) -> str:
    """What the agent last said to the user: the text of its last assistant message that has any.
    A ReAct transcript's shape; another agent's log yields ``""``."""
    for message in reversed(transcript):
        content = message.get("content")
        if isinstance(content, list):
            content = "".join(part.get("text", "") for part in content if isinstance(part, dict))
        if message.get("role") == "assistant" and isinstance(content, str) and content.strip():
            return content.strip()
    return ""


def _path_safe(instance_id: str) -> str:
    """The instance id as one directory name. Only a separator is replaced: PPT-Eval's ids carry
    spaces and brackets, and its scorer looks the directory up by the id exactly."""
    return str(instance_id).replace("/", "_")


def _messages(cfg: ExternalBenchTaskConfig) -> list[dict]:
    rest = [message for message in (cfg.prompt or []) if message.get("role") != "system"]
    return [{"role": "system", "content": cfg.system_prompt}, *rest]
