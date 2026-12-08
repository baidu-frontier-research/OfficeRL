"""How a task's per-turn diagnosis becomes per-token turn issue flags."""

from __future__ import annotations

import pytest
import torch

from uni_agent.framework.framework import turn_issue_fields
from uni_agent.tasks.office_rl.task import STEP_CAP_LABEL
from uni_agent.tasks.office_rl.turn_feedback import TurnIssue
from verl.trainer.ppo.turn_rewards import TURN_ISSUE_BITS, TURN_ISSUE_FLAGS, turn_level_rewards

#      turn0        obs      turn1        obs      turn2
# mask 1 1          0 0      1 1          0        1 1 1
_MASK = torch.tensor([1, 1, 0, 0, 1, 1, 0, 1, 1, 1])


def _label(index, issue):
    return {"assistant_index": index, "issue": issue}


def test_labels_become_a_bitmask_over_the_labelled_turns_tokens():
    fields = turn_issue_fields(
        _MASK,
        [_label(1, "command_timeout"), _label(2, "repeated_action"), _label(2, "unknown_attribute")],
        num_assistant_turns=3,
    )

    flags = fields[TURN_ISSUE_FLAGS]
    assert flags.dtype == torch.long
    assert flags[0:2].tolist() == [0, 0]
    assert flags[4:6].tolist() == [1 << TURN_ISSUE_BITS["command_timeout"]] * 2
    expected = (1 << TURN_ISSUE_BITS["repeated_action"]) | (1 << TURN_ISSUE_BITS["unknown_attribute"])
    assert flags[7:10].tolist() == [expected] * 3
    assert flags[[2, 3, 6]].tolist() == [0, 0, 0]
    assert fields["turn_index"].tolist() == [0, 0, 0, 0, 1, 1, 0, 2, 2, 2]


def test_every_issue_kind_the_task_emits_has_a_bit():
    assert {issue.value for issue in TurnIssue} <= set(TURN_ISSUE_BITS)
    assert STEP_CAP_LABEL in TURN_ISSUE_BITS


def test_a_step_capped_episode_reaches_the_trainer_and_has_its_score_scaled():
    fields = turn_issue_fields(
        _MASK,
        [_label(0, "command_timeout"), _label(2, STEP_CAP_LABEL)],
        num_assistant_turns=3,
    )
    assert fields[TURN_ISSUE_FLAGS][7:10].tolist() == [1 << TURN_ISSUE_BITS[STEP_CAP_LABEL]] * 3

    scores = torch.zeros((1, _MASK.numel()))
    scores[0, -1] = 0.5
    rewards, _ = turn_level_rewards(
        token_level_scores=scores,
        response_mask=_MASK.unsqueeze(0),
        turn_index=fields["turn_index"].unsqueeze(0),
        turn_issue_flags=fields[TURN_ISSUE_FLAGS].unsqueeze(0),
        penalties={"command_timeout": 0.02},
        step_cap_score_scale=0.5,
    )

    assert rewards[0, 9].item() == pytest.approx(0.25)
    assert rewards.sum().item() == pytest.approx(0.25 - 0.02)


def test_unknown_or_out_of_range_labels_are_skipped_not_misfiled():
    fields = turn_issue_fields(
        _MASK,
        [_label(1, "not_an_issue_kind"), _label(7, "command_timeout"), _label(-1, "command_timeout")],
        num_assistant_turns=3,
    )

    assert (fields[TURN_ISSUE_FLAGS] == 0).all()


def test_flags_are_zero_whenever_the_ordinals_cannot_be_trusted():
    fields = turn_issue_fields(_MASK, [_label(1, "command_timeout")], num_assistant_turns=5)

    assert (fields[TURN_ISSUE_FLAGS] == 0).all()
    assert (fields["turn_index"] == 0).all()
    for labels in (None, []):
        out = turn_issue_fields(_MASK, labels, num_assistant_turns=3)
        assert (out[TURN_ISSUE_FLAGS] == 0).all()
        assert (out["turn_index"] == 0).all()
