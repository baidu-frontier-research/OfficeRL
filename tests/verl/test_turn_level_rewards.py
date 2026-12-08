"""Per-turn rewards on tokens: the terminal score and verifiable penalties.

Pinned here: every row's rewards sum to its terminal score less the penalties charged, the score
sits on the final turn's last token and each charge on its own turn's, the cap charges the first
offending turns, and an episode that ran into the step cap has only its positive terminal score
scaled -- never a charge.
"""

from __future__ import annotations

import pytest
import torch
from omegaconf import OmegaConf

from verl.trainer.config import AlgoConfig, TurnRewardConfig
from verl.trainer.ppo.turn_rewards import (
    STEP_CAP_LABEL,
    TURN_ISSUE_BITS,
    TURN_ISSUE_FLAGS,
    enabled_config,
    issue_names_from_flags,
    turn_issue_flag_value,
    turn_level_rewards,
    turn_spans,
)
from verl.utils.config import omega_conf_to_dataclass

#      turn0     obs      turn1     obs   turn2
# mask 1 1       0 0      1 1       0     1 1 1
_MASK = torch.tensor([[1, 1, 0, 0, 1, 1, 0, 1, 1, 1]], dtype=torch.long)
_SPANS = [(0, 2), (4, 6), (7, 10)]
_LAST = [1, 5, 9]


def _fields(labels=None, score=0.5, with_ordinals=True):
    """One row over ``_MASK`` with optional per-turn issue labels."""
    length = _MASK.shape[1]
    ordinal = torch.zeros((1, length), dtype=torch.long)
    flags = torch.zeros((1, length), dtype=torch.long)
    for turn, (start, end) in enumerate(_SPANS):
        if with_ordinals:
            ordinal[0, start:end] = turn
        if labels is not None and labels[turn]:
            flags[0, start:end] = turn_issue_flag_value(labels[turn])
    scores = torch.zeros((1, length))
    scores[0, -1] = score
    return dict(
        token_level_scores=scores,
        response_mask=_MASK.clone(),
        turn_index=ordinal,
        turn_issue_flags=flags,
    )


def test_the_score_lands_on_the_final_turn():
    fields = _fields(score=0.75)

    rewards, metrics = turn_level_rewards(**fields)

    assert rewards[0, 9] == pytest.approx(0.75)
    assert rewards[0].nonzero(as_tuple=True)[0].tolist() == [9]
    assert metrics["turn_reward/penalty/episode_mean"] == 0.0


def test_a_penalty_is_charged_at_the_labelled_turn_and_lowers_the_total():
    fields = _fields(labels=[[], ["command_timeout"], []])

    rewards, metrics = turn_level_rewards(**fields, penalties={"command_timeout": 0.02})

    assert rewards[0, 5] == pytest.approx(-0.02)
    assert rewards.sum() == pytest.approx(0.5 - 0.02)
    assert metrics["turn_reward/penalty/episode_mean"] == pytest.approx(0.02)
    assert metrics["turn_reward/penalty/turn_frac"] == pytest.approx(1 / 3)
    assert metrics["turn_reward/penalty/command_timeout/turns_per_episode"] == 1.0
    assert metrics["turn_reward/penalty/capped_row_frac"] == 0.0


def test_several_labels_on_one_turn_pay_their_sum_and_unpriced_labels_cost_nothing():
    fields = _fields(labels=[[], ["command_timeout", "tool_call_format", "unknown_attribute"], []])
    # `unknown_attribute` is labelled but not priced; `no_such_label` is priced but not a label the
    # environment can emit, so it has no bit and cannot match anything.
    penalties = {"command_timeout": 0.02, "tool_call_format": 0.02, "no_such_label": 1.0}

    rewards, metrics = turn_level_rewards(**fields, penalties=penalties)

    assert rewards[0, 5] == pytest.approx(-0.04)
    assert "turn_reward/penalty/no_such_label/turns_per_episode" not in metrics


def test_the_cap_charges_the_first_offending_turns():
    fields = _fields(
        labels=[["command_timeout"], ["command_timeout"], ["command_timeout"]],
        score=0.0,
    )

    rewards, metrics = turn_level_rewards(**fields, penalties={"command_timeout": 0.02}, penalty_cap=0.03)

    assert rewards[0, 1] == pytest.approx(-0.02)
    assert rewards[0, 5] == pytest.approx(-0.01)  # what was left under the cap
    assert rewards[0, 9] == pytest.approx(0.0)
    assert rewards.sum() == pytest.approx(-0.03)
    assert metrics["turn_reward/penalty/capped_row_frac"] == 1.0
    # A turn that ends up charged nothing is not counted as penalised.
    assert metrics["turn_reward/penalty/turn_frac"] == pytest.approx(2 / 3)


def test_rows_without_ordinals_keep_the_score_on_the_final_turn_and_still_pay():
    fields = _fields(labels=[["repeated_action"], [], []], score=0.5, with_ordinals=False)

    rewards, _ = turn_level_rewards(**fields, penalties={"repeated_action": 0.01})

    assert rewards[0, 1] == pytest.approx(-0.01)
    assert rewards[0, 9] == pytest.approx(0.5)
    assert rewards.sum() == pytest.approx(0.49)


def _rows(*rows):
    """Stack one-row ``_fields`` dicts into one batch."""
    return {key: torch.cat([row[key] for row in rows]) for key in rows[0]}


def test_a_step_capped_row_has_its_score_scaled_and_still_pays_its_penalties():
    # The task puts the label on the turn the cap fell on, the last one. The penalty on turn 1 is
    # charged whole: running into the cap refunds nothing.
    capped = _fields(labels=[[], ["command_timeout"], [STEP_CAP_LABEL]], score=0.5)
    submitted = _fields(labels=[[], ["command_timeout"], []], score=0.5)

    rewards, metrics = turn_level_rewards(
        **_rows(capped, submitted), penalties={"command_timeout": 0.02}, step_cap_score_scale=0.5
    )

    assert rewards[0, 9] == pytest.approx(0.25)
    assert rewards[0, 5] == pytest.approx(-0.02)
    assert rewards[0].sum() == pytest.approx(0.25 - 0.02)
    assert rewards[1].sum() == pytest.approx(0.5 - 0.02)  # the same document, submitted: whole
    assert metrics["turn_reward/step_cap/episode_frac"] == pytest.approx(0.5)
    assert metrics["turn_reward/step_cap/score_discount_episode_mean"] == pytest.approx(0.25 / 2)
    assert metrics["turn_reward/penalty/episode_mean"] == pytest.approx(0.02)


def test_the_scale_never_reaches_a_charge_or_a_negative_score():
    # Scaling the episode total instead would have halved the charge of a capped episode that scored
    # nothing, so that running into the cap paid back half its penalties. A negative terminal score
    # (a scorer that charges) is a charge too and stays whole.
    nothing = _fields(labels=[["command_timeout"], [], [STEP_CAP_LABEL]], score=0.0)
    negative = _fields(labels=[[], [], [STEP_CAP_LABEL]], score=-1.0)

    rewards, metrics = turn_level_rewards(
        **_rows(nothing, negative), penalties={"command_timeout": 0.02}, step_cap_score_scale=0.5
    )

    assert rewards[0].sum() == pytest.approx(-0.02)
    assert rewards[1].sum() == pytest.approx(-1.0)
    assert metrics["turn_reward/step_cap/episode_frac"] == 1.0
    assert metrics["turn_reward/step_cap/score_discount_episode_mean"] == 0.0


def test_the_default_scale_leaves_a_capped_score_whole_and_still_reports_the_cap():
    fields = _fields(labels=[[], [], [STEP_CAP_LABEL]], score=0.5)

    rewards, metrics = turn_level_rewards(**fields)

    assert rewards.sum() == pytest.approx(0.5)
    assert metrics["turn_reward/step_cap/episode_frac"] == 1.0
    assert metrics["turn_reward/step_cap/score_discount_episode_mean"] == 0.0


def test_the_step_cap_label_can_also_be_priced_like_any_other():
    fields = _fields(labels=[[], [], [STEP_CAP_LABEL]], score=0.25)

    rewards, metrics = turn_level_rewards(**fields, penalties={STEP_CAP_LABEL: 0.1})

    assert rewards[0, 9] == pytest.approx(0.25 - 0.1)
    assert metrics["turn_reward/penalty/step_cap/turns_per_episode"] == 1.0


@pytest.mark.parametrize("scale", [-0.1, 1.5])
def test_a_step_cap_scale_outside_the_unit_interval_is_rejected(scale):
    # validate_config builds the dataclass from the run's DictConfig the same way, so a bad value
    # stops the run before its first rollout rather than scaling rewards up.
    block = OmegaConf.create(
        {"_target_": "verl.trainer.config.TurnRewardConfig", "enable": True, "step_cap_score_scale": scale}
    )

    with pytest.raises(ValueError, match="step_cap_score_scale"):
        omega_conf_to_dataclass(block, TurnRewardConfig)


def test_a_row_with_no_trainable_token_is_left_untouched():
    fields = _fields(labels=[["command_timeout"], [], []])
    fields["response_mask"] = torch.zeros_like(fields["response_mask"])

    rewards, _ = turn_level_rewards(**fields, penalties={"command_timeout": 0.02})

    assert torch.equal(rewards, fields["token_level_scores"])


def test_missing_flags_mean_no_penalties():
    fields = _fields()
    fields["turn_issue_flags"] = None

    rewards, metrics = turn_level_rewards(**fields, penalties={"command_timeout": 0.02})

    assert rewards.sum() == pytest.approx(0.5)
    assert metrics["turn_reward/penalty/episode_mean"] == 0.0


def test_turns_are_delimited_by_mask_runs_or_by_ordinals():
    assert turn_spans(_MASK[0]) == _SPANS
    assert turn_spans(_MASK[0], torch.tensor([0, 0, 0, 0, 1, 1, 0, 2, 2, 2])) == _SPANS
    # Adjacent turns with no observation between them are told apart by their ordinals only.
    assert turn_spans(torch.ones(6, dtype=torch.long), torch.tensor([0, 0, 1, 1, 2, 2])) == [(0, 2), (2, 4), (4, 6)]
    assert turn_spans(torch.ones(6, dtype=torch.long)) == [(0, 6)]
    assert turn_spans(torch.zeros(4, dtype=torch.long)) == []


def test_issue_flags_round_trip_and_reject_unknown_labels():
    flags = turn_issue_flag_value(["repeated_action", "command_timeout"])

    assert issue_names_from_flags(flags) == ["command_timeout", "repeated_action"]  # table order
    assert TURN_ISSUE_BITS["tool_call_format"] == 0  # the table is append-only; bit 0 is pinned
    assert TURN_ISSUE_BITS["output_clipped"] == TURN_ISSUE_BITS["rule_regression"] + 1  # appended after it
    assert TURN_ISSUE_BITS[STEP_CAP_LABEL] == TURN_ISSUE_BITS["output_clipped"] + 1  # and this after that
    with pytest.raises(KeyError):
        turn_issue_flag_value(["no_such_label"])
    assert TURN_ISSUE_FLAGS == "turn_issue_flags"


def test_enabled_config_reads_the_block_from_a_dictconfig_or_the_dataclass():
    on = OmegaConf.create({"turn_reward": {"enable": True, "penalties": {"command_timeout": 0.02}}})
    off = OmegaConf.create({"turn_reward": {"enable": False}})
    absent = OmegaConf.create({"adv_estimator": "grpo"})

    assert enabled_config(on).get("penalties")["command_timeout"] == 0.02
    assert enabled_config(off) is None
    assert enabled_config(absent) is None
    assert enabled_config(None) is None
    assert enabled_config(AlgoConfig()) is None  # off by default
    block = enabled_config(AlgoConfig(turn_reward=TurnRewardConfig(enable=True, penalty_cap=None)))
    assert block is not None and block.get("penalty_cap") is None
