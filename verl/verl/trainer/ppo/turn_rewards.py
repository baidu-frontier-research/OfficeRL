# Copyright 2026 Bytedance Ltd. and/or its affiliates
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.
"""Per-turn rewards on the tokens of long-horizon agentic rollouts.

The terminal score of an OfficeRL episode arrives as one number on the last token. This module
places the terminal score and verifiable per-turn issue penalties turn by turn:

* **Terminal score** on the final turn's last token, where the episode earned it.
* **Verifiable penalties.** Turns the environment labelled from its own observations -- a tool call
  rejected before it ran, a command cancelled at its timeout, a command already run earlier in the
  episode, an output the tool cut at its limit -- are charged a small fixed amount at their last
  token. The labels travel as a bitmask per token (:data:`TURN_ISSUE_FLAGS`); which kinds are
  charged, and how much, is the ``algorithm.turn_reward.penalties`` table.
* **The step cap.** An episode that ran out of steps without finishing carries ``step_cap`` on its
  last turn. ``step_cap_score_scale`` defaults to ``1.0`` (no extra discount); values below ``1.0``
  scale only a positive terminal score and leave penalties intact.

What an outcome estimator sees is therefore the terminal score less the capped penalties, as an
episode total.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from typing import Any, Optional

import torch

#: Per-token bitmask of the issue kinds the environment labelled the token's turn with. Emitted by
#: the rollout producer for every trajectory (zeros when nothing was labelled or the labels cannot
#: be mapped onto turns): the transfer-queue stacker drops any column that is not present on every
#: sample.
TURN_ISSUE_FLAGS = "turn_issue_flags"

#: One bit per issue kind, keyed by the label the environment emits: ``TurnIssue.value`` in
#: ``uni_agent.tasks.office_rl.turn_feedback`` for the per-turn diagnosis, plus ``step_cap``, which
#: the task puts on the final turn of an episode that ran out of steps without finishing. Append-only:
#: the rollout producer and the trainer both read this table, so a reordering would silently
#: re-label every stored trajectory.
TURN_ISSUE_BITS: dict[str, int] = {
    name: bit
    for bit, name in enumerate(
        (
            "tool_call_format",
            "command_timeout",
            "command_not_found",
            "missing_package",
            "unknown_attribute",
            "bad_arguments",
            "invalid_script",
            "undefined_name",
            "unknown_key",
            "invalid_value",
            "missing_path",
            "malformed_xml",
            "runtime_failure",
            "error_suppressed",
            "repeated_action",
            "rule_regression",
            "output_clipped",
            "step_cap",
        )
    )
}

#: The bit :func:`turn_level_rewards` reads to scale an episode's terminal score by
#: ``step_cap_score_scale``.
STEP_CAP_LABEL = "step_cap"


def turn_issue_flag_value(issues: Iterable[str]) -> int:
    """The bitmask for a set of issue labels. Raises ``KeyError`` on a label the table lacks."""
    flags = 0
    for issue in issues:
        flags |= 1 << TURN_ISSUE_BITS[issue]
    return flags


def issue_names_from_flags(flags: int) -> list[str]:
    """The issue labels a bitmask carries, in table order."""
    return [name for name, bit in TURN_ISSUE_BITS.items() if flags & (1 << bit)]


def enabled_config(algorithm_config: Any) -> Optional[Any]:
    """The ``algorithm.turn_reward`` block when it is switched on, else ``None``.

    Tolerates configs that predate the block (``None`` or absent), a plain mapping, and the
    dataclass: every caller reads it through ``.get``.
    """
    if algorithm_config is None:
        return None
    block = algorithm_config.get("turn_reward", None) if hasattr(algorithm_config, "get") else None
    if block is None or not bool(block.get("enable", False)):
        return None
    return block


def turn_spans(mask_row: torch.Tensor, turn_index_row: Optional[torch.Tensor] = None) -> list[tuple[int, int]]:
    """``[start, end)`` of each turn's trainable tokens, in order.

    A turn is a maximal run of trainable tokens sharing one ``turn_index``. With the ordinals
    absent (or all zero, the producer's sentinel) this is the runs-of-ones convention the rollout
    producer itself uses to number turns -- tool observations separate consecutive assistant
    messages -- so the two sides agree on what "turn k" is. With the ordinals present, two turns
    that happen to be adjacent are still told apart.
    """
    mask = mask_row.detach().to("cpu").bool()
    if mask.numel() == 0 or not bool(mask.any()):
        return []
    if turn_index_row is None:
        key = torch.zeros(mask.numel(), dtype=torch.long)
    else:
        key = turn_index_row.detach().to("cpu").long()
    key = torch.where(mask, key, torch.full_like(key, -1))
    padded = torch.cat([torch.tensor([-1]), key, torch.tensor([-1])])
    change = padded[1:] != padded[:-1]
    positions = change.nonzero(as_tuple=True)[0].tolist()
    spans = []
    for start, end in zip(positions[:-1], positions[1:], strict=True):
        if key[start] >= 0:
            spans.append((start, end))
    return spans


def turn_level_rewards(
    *,
    token_level_scores: torch.Tensor,
    response_mask: torch.Tensor,
    turn_index: Optional[torch.Tensor] = None,
    turn_issue_flags: Optional[torch.Tensor] = None,
    penalties: Optional[Mapping[str, float]] = None,
    penalty_cap: Optional[float] = None,
    step_cap_score_scale: float = 1.0,
) -> tuple[torch.Tensor, dict[str, float]]:
    """Place each row's terminal score on its final turn and charge its labelled turns.

    Args:
        token_level_scores: ``(bs, response_length)`` -- the terminal score, wherever the reward
            manager put it (its row sum is what counts).
        response_mask: ``(bs, response_length)`` -- ones on the policy's own tokens. A row with no
            trainable token keeps its scores untouched.
        turn_index: ``(bs, response_length)`` -- the ordinal of each token's turn, or ``None``;
            see :func:`turn_spans` for how turns are delimited with and without it.
        turn_issue_flags: ``(bs, response_length)`` int bitmask over :data:`TURN_ISSUE_BITS`, or
            ``None`` when the producer did not emit it; constant over a turn's tokens.
        penalties: issue label -> amount subtracted at each turn carrying that label. A turn with
            several labels is charged their sum. Labels absent from the table cost nothing.
        penalty_cap: most a single episode can be charged in total; ``None`` for no cap. The cap is
            applied in turn order, so the first offending turns are the ones charged.
        step_cap_score_scale: factor on the terminal score of a row that carries
            :data:`STEP_CAP_LABEL` on any of its turns, in ``[0, 1]``; ``1.0`` leaves it whole. Only a
            positive score is scaled, so a negative score and the penalties keep their full value.

    Returns:
        ``(token_level_rewards, metrics)``. Every row sums to its placed score less the penalties
        charged, where the placed score is the terminal score, scaled by ``step_cap_score_scale``
        when the row ran into the step cap and the score is positive.
    """
    penalties = dict(penalties or {})
    penalty_bits = [
        (1 << TURN_ISSUE_BITS[name], float(amount)) for name, amount in penalties.items() if name in TURN_ISSUE_BITS
    ]
    step_cap_bit = 1 << TURN_ISSUE_BITS[STEP_CAP_LABEL]
    rewards = torch.zeros_like(token_level_scores)
    bsz = token_level_scores.shape[0]

    rows_capped = 0
    rows_step_capped = 0
    step_cap_discount_total = 0.0
    turns_total = 0
    turns_penalised = 0
    penalty_total = 0.0
    per_issue_turns: dict[str, int] = {name: 0 for name in penalties if name in TURN_ISSUE_BITS}

    with torch.no_grad():
        for i in range(bsz):
            spans = turn_spans(response_mask[i], None if turn_index is None else turn_index[i])
            score = float(token_level_scores[i].sum())
            if not spans:
                rewards[i] = token_level_scores[i]
                continue
            flags_row = turn_issue_flags[i] if turn_issue_flags is not None else None

            charged_so_far = 0.0
            capped = False
            for start, end in spans:
                turns_total += 1
                last = end - 1

                charge = 0.0
                if flags_row is not None and penalty_bits:
                    flags = int(flags_row[start])
                    if flags:
                        for bit, amount in penalty_bits:
                            if flags & bit:
                                charge += amount
                        for name, bit in TURN_ISSUE_BITS.items():
                            if name in per_issue_turns and flags & (1 << bit):
                                per_issue_turns[name] += 1
                if charge > 0 and penalty_cap is not None:
                    room = max(float(penalty_cap) - charged_so_far, 0.0)
                    if charge > room:
                        charge = room
                        capped = True
                if charge > 0:
                    turns_penalised += 1
                    charged_so_far += charge
                rewards[i, last] -= charge

            placed = score
            if flags_row is not None and bool((flags_row & step_cap_bit).any()):
                rows_step_capped += 1
                if score > 0:
                    placed = score * float(step_cap_score_scale)
                    step_cap_discount_total += score - placed
            rewards[i, spans[-1][1] - 1] += placed
            penalty_total += charged_so_far
            rows_capped += capped

    metrics: dict[str, float] = {
        "turn_reward/penalty/episode_mean": penalty_total / max(bsz, 1),
        "turn_reward/penalty/turn_frac": turns_penalised / max(turns_total, 1),
        "turn_reward/penalty/capped_row_frac": rows_capped / max(bsz, 1),
        # Reported whatever the scale, so every arm shows how often its episodes ran out of steps.
        "turn_reward/step_cap/episode_frac": rows_step_capped / max(bsz, 1),
        "turn_reward/step_cap/score_discount_episode_mean": step_cap_discount_total / max(bsz, 1),
    }
    for name, count in per_issue_turns.items():
        metrics[f"turn_reward/penalty/{name}/turns_per_episode"] = count / max(bsz, 1)
    return rewards, metrics
