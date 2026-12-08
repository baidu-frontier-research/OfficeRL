# Copyright 2024 Bytedance Ltd. and/or its affiliates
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
"""CPU tests for fractional ``num_warmup_batches`` and the ``max_off_policy_threshold=None``
off-policy control bypass in the v1 async trainers (ported from upstream verl #7884).
"""

from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest
from omegaconf import OmegaConf

from verl.trainer.ppo.v1.replay_buffer import ReplayBufferAsync
from verl.trainer.ppo.v1.trainer_base import PPOTrainer
from verl.trainer.ppo.v1.trainer_colocate_async import PPOTrainerColocateAsync
from verl.trainer.ppo.v1.trainer_separate_async import PPOTrainerSeparateAsync


def _warmup_stub(*, train_batch_size=64, gen_batch_size=None, skip=False):
    data = {"train_batch_size": train_batch_size}
    if gen_batch_size is not None:
        data["gen_batch_size"] = gen_batch_size
    stub = SimpleNamespace(config=OmegaConf.create({"skip": {"rollout_tq": {"enable": skip}}, "data": data}))
    stub._add_prompts_to_generate = MagicMock()
    stub._add_async_warmup_batches = PPOTrainer._add_async_warmup_batches.__get__(stub)
    return stub


class TestFractionalWarmup:
    def test_integer_warmup_matches_previous_formula(self):
        # Integer num_warmup_batches must submit exactly num_warmup_batches * train_batch_size prompts,
        # as the previous one-_add_batch_to_generate-per-batch loop did.
        stub = _warmup_stub(train_batch_size=64)
        for num_warmup_batches in (1, 2, 3):
            stub._add_prompts_to_generate.reset_mock()
            stub._add_async_warmup_batches(num_warmup_batches)
            stub._add_prompts_to_generate.assert_called_once_with(num_warmup_batches * 64)

    def test_fractional_warmup_rounds_down_to_gen_batch_chunks(self):
        # 1.5 x 64 = 96 prompts, already a whole number of gen_batch_size=32 chunks.
        stub = _warmup_stub(train_batch_size=64, gen_batch_size=32)
        stub._add_async_warmup_batches(1.5)
        stub._add_prompts_to_generate.assert_called_once_with(96)

    def test_fraction_below_one_chunk_is_dropped(self):
        # 1.25 x 64 = 80 prompts -> 80 // 64 * 64 = 64 (gen_batch_size=64).
        stub = _warmup_stub(train_batch_size=64, gen_batch_size=64)
        stub._add_async_warmup_batches(1.25)
        stub._add_prompts_to_generate.assert_called_once_with(64)

    def test_single_prompt_chunks_resolve_exactly(self):
        # The async trainers force gen_batch_size=1, so any fraction resolves to the prompt.
        stub = _warmup_stub(train_batch_size=32, gen_batch_size=1)
        stub._add_async_warmup_batches(1.25)
        stub._add_prompts_to_generate.assert_called_once_with(40)

    def test_warmup_rounding_to_zero_submits_nothing(self):
        stub = _warmup_stub(train_batch_size=32, gen_batch_size=32)
        stub._add_async_warmup_batches(0.5)
        stub._add_prompts_to_generate.assert_not_called()

    @pytest.mark.parametrize("num_warmup_batches", [0, -1])
    def test_non_positive_warmup_submits_nothing(self, num_warmup_batches):
        stub = _warmup_stub()
        stub._add_async_warmup_batches(num_warmup_batches)
        stub._add_prompts_to_generate.assert_not_called()

    def test_rollout_skip_submits_nothing(self):
        stub = _warmup_stub(skip=True)
        stub._add_async_warmup_batches(2)
        stub._add_prompts_to_generate.assert_not_called()

    @pytest.mark.parametrize(
        ("trainer_cls", "mode"),
        [(PPOTrainerColocateAsync, "colocate_async"), (PPOTrainerSeparateAsync, "separate_async")],
    )
    def test_async_trainers_route_warmup_through_helper(self, trainer_cls, mode):
        trainer = object.__new__(trainer_cls)
        trainer.config = OmegaConf.create({"trainer": {"v1": {mode: {"num_warmup_batches": 1.25}}}})
        trainer._add_async_warmup_batches = MagicMock()
        trainer.on_train_begin()
        trainer._add_async_warmup_batches.assert_called_once_with(1.25)


def _replay_buffer(threshold, strategy="drop"):
    return ReplayBufferAsync(
        trainer_mode="separate_async",
        trainer_config={},
        max_off_policy_threshold=threshold,
        max_off_policy_strategy=strategy,
        sampler_kwargs={},
        poll_interval=0.05,
    )


class TestOffPolicyThresholdNone:
    def test_default_threshold_keeps_staleness_control(self):
        rb = _replay_buffer(8)
        rb.prompt_global_steps["train"]["stale"] = 1
        rb.finished_keys["train"].add("stale")
        assert "stale" in rb._stale_terminal_keys(100, "train")

    def test_none_threshold_disables_stale_eviction(self):
        # A very old terminal key stays sampleable: no drop even with strategy="drop".
        rb = _replay_buffer(None, "drop")
        rb.prompt_global_steps["train"]["stale"] = 1
        rb.finished_keys["train"].add("stale")
        assert rb._stale_terminal_keys(1000, "train") == set()

    def test_none_threshold_disables_wait_blocking(self):
        rb = _replay_buffer(None, "wait")
        rb.prompt_global_steps["train"]["old"] = 1
        rb.pending_keys["train"].add("old")
        # Enough sampleable keys exist: None threshold must not block on the stale pending key.
        rb.finished_keys["train"].update({f"k{i}" for i in range(4)})
        assert rb._has_enough_samples(1000, "train", 4, set(rb.finished_keys["train"])) is True

    def test_invalid_threshold_still_rejected(self):
        with pytest.raises(AssertionError, match="Invalid max off policy threshold"):
            _replay_buffer(0)
