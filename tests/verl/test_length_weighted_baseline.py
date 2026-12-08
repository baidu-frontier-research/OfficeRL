"""GRPO's length-weighted group baseline (``algorithm.length_weighted_baseline``).

These tests pin that the switch off is GRPO exactly, that on it puts the baseline at the
token-weighted mean so ``sum(n_i * A_i)`` is zero in every group, that a row with no trainable token
drops out of that baseline, and that the trainer's ``compute_advantage`` hands the flag through.
"""

from __future__ import annotations

import numpy as np
import pytest
import torch
from omegaconf import OmegaConf

from verl import DataProto
from verl.trainer.config import AlgoConfig
from verl.trainer.ppo.core_algos import compute_grpo_outcome_advantage
from verl.trainer.ppo.ray_trainer import compute_advantage


def _batch(lengths, scores, total_len=12):
    """Rows with ``lengths[i]`` trainable tokens and ``scores[i]`` on the last of them."""
    mask = torch.zeros(len(lengths), total_len)
    rewards = torch.zeros(len(lengths), total_len)
    for i, (n, s) in enumerate(zip(lengths, scores, strict=True)):
        mask[i, :n] = 1.0
        rewards[i, max(n, 1) - 1] = s
    return rewards, mask


def _config(on, norm=False):
    return AlgoConfig(adv_estimator="grpo", norm_adv_by_std_in_grpo=norm, length_weighted_baseline=on)


@pytest.mark.parametrize("norm", [True, False])
def test_off_is_plain_grpo_exactly(norm):
    rewards, mask = _batch([10, 2, 2, 5, 3], [0.2, 0.6, 0.6, 1.0, 0.0])
    index = np.array(["a", "a", "a", "b", "b"])
    plain, _ = compute_grpo_outcome_advantage(rewards, mask, index, norm_adv_by_std_in_grpo=norm)
    off, _ = compute_grpo_outcome_advantage(
        rewards, mask, index, norm_adv_by_std_in_grpo=norm, config=_config(False, norm)
    )
    assert torch.equal(plain, off)


def test_baseline_is_the_token_weighted_mean():
    # One long low-scoring row against two short high-scoring ones: the plain mean (0.4667) would
    # charge the long row -0.2667 on each of its 10 tokens and credit the short rows +0.1333 on 2.
    rewards, mask = _batch([10, 2, 2], [0.2, 0.6, 0.6])
    index = np.array(["a", "a", "a"])
    adv, _ = compute_grpo_outcome_advantage(rewards, mask, index, norm_adv_by_std_in_grpo=False, config=_config(True))
    baseline = (10 * 0.2 + 2 * 0.6 + 2 * 0.6) / 14
    expected = torch.tensor([0.2, 0.6, 0.6]) - baseline
    assert torch.allclose(adv[:, 0], expected)
    assert torch.allclose(adv, expected.unsqueeze(-1) * mask)
    # The long row is still charged: a stalled episode keeps a negative advantage.
    assert float(adv[0, 0]) < 0


def test_net_token_push_is_zero_in_every_group():
    generator = torch.Generator().manual_seed(0)
    groups, per_group = 6, 8
    lengths = torch.randint(1, 12, (groups * per_group,), generator=generator).tolist()
    scores = torch.rand(groups * per_group, generator=generator).tolist()
    rewards, mask = _batch(lengths, scores)
    index = np.repeat(np.arange(groups), per_group)
    adv, _ = compute_grpo_outcome_advantage(rewards, mask, index, norm_adv_by_std_in_grpo=False, config=_config(True))
    push = adv.sum(dim=-1).view(groups, per_group).sum(dim=-1)
    assert torch.allclose(push, torch.zeros(groups), atol=1e-5)


def test_a_row_without_trainable_tokens_drops_out_of_the_baseline():
    rewards, mask = _batch([0, 4, 4], [0.0, 1.0, 0.0])
    index = np.array(["a", "a", "a"])
    adv, _ = compute_grpo_outcome_advantage(rewards, mask, index, norm_adv_by_std_in_grpo=False, config=_config(True))
    assert torch.allclose(adv[1, :4], torch.full((4,), 0.5))
    assert torch.allclose(adv[2, :4], torch.full((4,), -0.5))
    assert torch.count_nonzero(adv[0]) == 0


def test_the_trainer_hands_the_flag_through():
    rewards, mask = _batch([10, 2, 2], [0.2, 0.6, 0.6])
    data = DataProto.from_dict(
        tensors={"token_level_rewards": rewards, "response_mask": mask},
        non_tensors={"uid": np.array(["a", "a", "a"], dtype=object)},
    )
    algorithm = OmegaConf.create({"adv_estimator": "grpo", "length_weighted_baseline": True})
    out = compute_advantage(data, adv_estimator="grpo", norm_adv_by_std_in_grpo=False, config=algorithm)
    baseline = (10 * 0.2 + 2 * 0.6 + 2 * 0.6) / 14
    assert torch.allclose(out.batch["advantages"][:, 0], torch.tensor([0.2, 0.6, 0.6]) - baseline)
