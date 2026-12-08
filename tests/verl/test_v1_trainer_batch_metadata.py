"""Regression tests for batch metadata passed through the v1 trainer pipeline."""

from __future__ import annotations

from dataclasses import dataclass, field
from types import SimpleNamespace

import pytest
import torch
from omegaconf import OmegaConf
from tensordict import TensorDict


@dataclass
class _BatchMeta:
    keys: list[str]
    partition_id: str = "train"
    extra_info: dict = field(default_factory=dict)

    def __len__(self) -> int:
        return len(self.keys)


def test_compute_advantage_preserves_step_level_extra_info(monkeypatch, tmp_path):
    monkeypatch.setenv("FLASHINFER_WORKSPACE_BASE", str(tmp_path))
    from verl.trainer.ppo.v1 import trainer_base

    batch_size = 2
    response_length = 3
    batch = _BatchMeta(
        keys=["sample-0", "sample-1"],
        extra_info={"step_num_tokens": 4, "step_metric": 0.25},
    )
    stored = TensorDict(
        {
            "uid": torch.arange(batch_size),
            "response_mask": torch.ones(batch_size, response_length, dtype=torch.long),
            "rm_scores": torch.ones(batch_size, response_length),
            "rollout_log_probs": torch.zeros(batch_size, response_length),
            "old_log_probs": torch.zeros(batch_size, response_length),
            "ref_log_prob": torch.zeros(batch_size, response_length),
            "values": torch.zeros(batch_size, response_length),
        },
        batch_size=[batch_size],
    )
    updated_batch = _BatchMeta(keys=batch.keys, extra_info={"persisted": True})

    monkeypatch.setattr(trainer_base.tq, "kv_batch_get", lambda **_: stored)
    monkeypatch.setattr(trainer_base.tq, "kv_batch_put", lambda **_: updated_batch)
    monkeypatch.setattr(trainer_base, "response_to_nested", lambda value, _: value)

    def add_advantages(data, **_):
        data.batch["advantages"] = torch.ones(batch_size, response_length)
        data.batch["returns"] = torch.ones(batch_size, response_length)
        return data

    monkeypatch.setattr(trainer_base, "compute_advantage_for_multi_trajectories", add_advantages)

    trainer = SimpleNamespace(
        config=OmegaConf.create(
            {
                "algorithm": {
                    "use_kl_in_reward": False,
                    "adv_estimator": "grpo",
                    "gamma": 1.0,
                    "lam": 1.0,
                    "norm_adv_by_std_in_grpo": True,
                },
                "actor_rollout_ref": {"rollout": {"n": 1}},
            }
        )
    )

    result = trainer_base.PPOTrainer._compute_advantage(trainer, batch, metrics={})

    assert result is updated_batch
    assert result.extra_info == {
        "persisted": True,
        "step_num_tokens": 4,
        "step_metric": 0.25,
    }


def test_compute_advantage_places_turn_rewards_and_writes_them_back(monkeypatch, tmp_path):
    """With algorithm.turn_reward on, the trainer fetches the turn fields, swaps the terminal score
    for the per-turn rewards before the estimator runs, and persists token_level_rewards."""
    monkeypatch.setenv("FLASHINFER_WORKSPACE_BASE", str(tmp_path))
    from verl.trainer.ppo import turn_rewards
    from verl.trainer.ppo.v1 import trainer_base

    # One row, three turns of two tokens each: the middle turn labelled command_timeout,
    # terminal score .5 on the last token.
    mask = torch.ones(1, 6, dtype=torch.long)
    ordinal = torch.tensor([[0, 0, 1, 1, 2, 2]])
    flags = torch.zeros(1, 6, dtype=torch.long)
    flags[0, 2:4] = turn_rewards.turn_issue_flag_value(["command_timeout"])
    scores = torch.tensor([[0.0, 0.0, 0.0, 0.0, 0.0, 0.5]])
    stored = TensorDict(
        {
            "uid": torch.zeros(1, dtype=torch.long),
            "response_mask": mask,
            "rm_scores": scores,
            "rollout_log_probs": torch.zeros(1, 6),
            "old_log_probs": torch.zeros(1, 6),
            "ref_log_prob": torch.zeros(1, 6),
            "values": torch.zeros(1, 6),
            "turn_index": ordinal,
            turn_rewards.TURN_ISSUE_FLAGS: flags,
        },
        batch_size=[1],
    )
    fetched: dict = {}
    written: dict = {}

    def get(**kwargs):
        fetched.update(kwargs)
        return stored

    def put(**kwargs):
        written.update(kwargs)
        return _BatchMeta(keys=kwargs["keys"])

    monkeypatch.setattr(trainer_base.tq, "kv_batch_get", get)
    monkeypatch.setattr(trainer_base.tq, "kv_batch_put", put)
    monkeypatch.setattr(trainer_base, "response_to_nested", lambda value, _: value)

    seen: dict = {}

    def add_advantages(data, **_):
        seen["token_level_rewards"] = data.batch["token_level_rewards"].clone()
        data.batch["advantages"] = torch.zeros(1, 6)
        data.batch["returns"] = torch.zeros(1, 6)
        return data

    monkeypatch.setattr(trainer_base, "compute_advantage_for_multi_trajectories", add_advantages)

    trainer = SimpleNamespace(
        config=OmegaConf.create(
            {
                "algorithm": {
                    "use_kl_in_reward": False,
                    "adv_estimator": "grpo",
                    "gamma": 1.0,
                    "lam": 1.0,
                    "norm_adv_by_std_in_grpo": True,
                    "turn_reward": {
                        "enable": True,
                        "penalties": {"command_timeout": 0.02},
                        "penalty_cap": 0.5,
                    },
                },
                "actor_rollout_ref": {"rollout": {"n": 1}},
            }
        )
    )
    metrics: dict = {}

    trainer_base.PPOTrainer._compute_advantage(trainer, _BatchMeta(keys=["sample-0"]), metrics=metrics)

    # The turn fields were requested even though the estimator itself is GRPO.
    assert set(fetched["select_fields"]) >= {"turn_index", turn_rewards.TURN_ISSUE_FLAGS}
    # The estimator saw the environment's per-turn rewards: the -.02 charge on turn 1 and the
    # terminal .5 on turn 2.
    expected = torch.tensor([[0.0, 0.0, 0.0, -0.02, 0.0, 0.5]])
    assert torch.allclose(seen["token_level_rewards"], expected, atol=1e-6)
    # ...and they were persisted alongside advantages and returns.
    assert "token_level_rewards" in written["fields"].keys()
    assert torch.allclose(written["fields"]["token_level_rewards"], expected, atol=1e-6)
    assert metrics["turn_reward/penalty/episode_mean"] == pytest.approx(0.02)


def test_compute_advantage_leaves_rewards_alone_when_turn_rewards_are_off(monkeypatch, tmp_path):
    monkeypatch.setenv("FLASHINFER_WORKSPACE_BASE", str(tmp_path))
    from verl.trainer.ppo.v1 import trainer_base

    stored = TensorDict(
        {
            "uid": torch.zeros(1, dtype=torch.long),
            "response_mask": torch.ones(1, 3, dtype=torch.long),
            "rm_scores": torch.tensor([[0.0, 0.0, 1.0]]),
            "rollout_log_probs": torch.zeros(1, 3),
            "old_log_probs": torch.zeros(1, 3),
            "ref_log_prob": torch.zeros(1, 3),
            "values": torch.zeros(1, 3),
        },
        batch_size=[1],
    )
    fetched: dict = {}
    written: dict = {}
    monkeypatch.setattr(trainer_base.tq, "kv_batch_get", lambda **kw: fetched.update(kw) or stored)
    monkeypatch.setattr(trainer_base.tq, "kv_batch_put", lambda **kw: written.update(kw) or _BatchMeta(keys=kw["keys"]))
    monkeypatch.setattr(trainer_base, "response_to_nested", lambda value, _: value)

    def add_advantages(data, **_):
        data.batch["advantages"] = torch.zeros(1, 3)
        data.batch["returns"] = torch.zeros(1, 3)
        return data

    monkeypatch.setattr(trainer_base, "compute_advantage_for_multi_trajectories", add_advantages)
    trainer = SimpleNamespace(
        config=OmegaConf.create(
            {
                "algorithm": {
                    "use_kl_in_reward": False,
                    "adv_estimator": "grpo",
                    "gamma": 1.0,
                    "lam": 1.0,
                    "norm_adv_by_std_in_grpo": True,
                    "turn_reward": {"enable": False},
                },
                "actor_rollout_ref": {"rollout": {"n": 1}},
            }
        )
    )

    trainer_base.PPOTrainer._compute_advantage(trainer, _BatchMeta(keys=["sample-0"]), metrics={})

    assert "turn_index" not in fetched["select_fields"]
    assert "token_level_rewards" not in written["fields"].keys()
