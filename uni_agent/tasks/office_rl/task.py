"""OfficeRL task executed by a terminal-based agent inside a Sandbox."""

from __future__ import annotations

import asyncio
import base64
import collections
import logging
import time

from pydantic import Field

from ..base import Task, TaskConfig, TaskResult
from ..registry import register_task
from .prompts import SYSTEM_PROMPT
from .recalculation import needs_recalculation, recalculate
from .reward import compute_reward
from .turn_feedback import diagnose_turns, turns_from_transcript

logger = logging.getLogger(__name__)
_WORKSPACE_ROOT = "/workspace"


class OfficeRLTaskConfig(TaskConfig):
    """Configuration for one OfficeRL episode."""

    name: str = "office_rl"
    system_prompt: str = Field(
        default=SYSTEM_PROMPT,
        description="System message prepended to the task row's user message at run time.",
    )
    score_timeout_seconds: float | None = Field(
        default=300.0,
        gt=0,
        description="Wall-clock budget (s) for isolated child-process scoring (None = in-process, unbounded).",
    )


@register_task("office_rl")
class OfficeRLTask(Task):
    """Seed task inputs, run the configured agent, and score the target file."""

    name = "office_rl"
    config_model = OfficeRLTaskConfig

    async def run(self) -> TaskResult:
        cfg: OfficeRLTaskConfig = self.config  # type: ignore[assignment]
        metadata = cfg.metadata
        logger.info(
            "starting office_rl task (instance_id=%s app=%s target=%s)",
            metadata["instance_id"],
            metadata["app"],
            metadata["target_name"],
        )

        target_path = f"{_WORKSPACE_ROOT}/{metadata['target_name']}"

        async with self.build_sandbox() as sandbox:
            for seed_file in metadata["seed_files"]:
                await sandbox.write_file(
                    f"{_WORKSPACE_ROOT}/{seed_file['name']}",
                    base64.b64decode(seed_file["content_b64"]),
                )
            agent = self.build_agent()
            agent_result = await agent.run(sandbox=sandbox, messages=_messages(cfg))
            exists = await sandbox.exec(["test", "-f", target_path])
            artifact = await sandbox.read_file(target_path) if exists.exit_code == 0 else None
            recalculated = None
            if needs_recalculation(metadata):
                (recalculated,) = await recalculate(sandbox, [artifact], metadata["target_name"])
            deadline = None if cfg.score_timeout_seconds is None else time.monotonic() + cfg.score_timeout_seconds
            score, extra_info = await asyncio.to_thread(compute_reward, artifact, metadata, recalculated, deadline)

        flagged_count, issue_counts, turn_labels = _diagnose_episode(
            agent_result.transcript,
            termination_reason=agent_result.info.get("termination_reason"),
        )
        extra_info["turn_issues"] = issue_counts
        # Per-turn environment issue labels -- one {assistant_index, issue} per flagged turn and
        # issue kind -- consumed by verl.trainer.ppo.turn_rewards for capped per-turn penalties.
        extra_info["turn_labels"] = turn_labels
        logger.info(
            "office_rl task done (instance_id=%s score=%s resolved=%s metric_error=%s flagged=%d issues=%s)",
            metadata["instance_id"],
            score,
            extra_info["resolved"],
            extra_info["metric_error"],
            flagged_count,
            issue_counts,
        )
        return TaskResult(
            reward=score,
            accuracy=1.0 if score == 1.0 else 0.0,
            finished=agent_result.finished,
            extra_info=extra_info,
        )


#: Label placed on the final assistant turn of an episode that hit the step cap without finishing.
STEP_CAP_LABEL = "step_cap"
_STEP_CAP_TERMINATION = "max_steps"


def _diagnose_episode(
    transcript: list[dict],
    *,
    termination_reason: str | None = None,
) -> tuple[int, dict[str, int], list[dict]]:
    """Label environment-observed turn issues from the transcript for per-turn reward penalties."""
    turns = turns_from_transcript(transcript)
    diagnoses = diagnose_turns(turns)
    flagged_count = len({diagnosis.turn.assistant_index for diagnosis in diagnoses})
    counts = collections.Counter(diagnosis.issue.value for diagnosis in diagnoses)
    labels = [
        {"assistant_index": assistant_index, "issue": issue}
        for assistant_index, issue in sorted({(d.turn.assistant_index, d.issue.value) for d in diagnoses})
    ]
    if termination_reason == _STEP_CAP_TERMINATION:
        last_assistant = sum(1 for message in transcript if message.get("role") == "assistant") - 1
        if last_assistant >= 0:
            labels.append({"assistant_index": last_assistant, "issue": STEP_CAP_LABEL})
    return flagged_count, dict(sorted(counts.items())), labels


def _messages(cfg: OfficeRLTaskConfig) -> list[dict]:
    """Compose the configured system prompt with the pool row's user message."""
    rest = [message for message in (cfg.prompt or []) if message.get("role") != "system"]
    return [{"role": "system", "content": cfg.system_prompt}, *rest]
