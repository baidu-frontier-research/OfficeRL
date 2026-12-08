"""What a materialized trajectory's two turn counts mean, and why they are two.

`num_turns` is the training framework's exchange metric; `num_assistant_turns` counts the model's
own messages, which is the thing the trainable spans of `response_mask` enumerate. Consumers that
map turn ordinals onto those spans (such as per-turn issue flags) guard on the second. Conflating
them silently disables the mapping: the gap is a nonzero constant on every tool-using episode, so
the guard trips on every trajectory and the fields fall back to zeros.

Driven through `asyncio.run` rather than an async test: the box has no pytest-asyncio, and an
``async def`` test there is collected and failed rather than skipped.
"""

from __future__ import annotations

import asyncio

import torch

from tests.uni_agent.gateway.test_session_multiple_chains_on_cpu import _run, _session
from tests.uni_agent.support import SequencedBackend
from uni_agent.framework.framework import _trainable_spans, turn_issue_fields
from verl.trainer.ppo.turn_rewards import TURN_ISSUE_BITS, TURN_ISSUE_FLAGS


def _tool(content: str) -> dict:
    return {"role": "tool", "tool_call_id": "call-1", "content": content}


def _finalize(session, backend, histories):
    """Generate once per history, then materialize the session's single trajectory."""

    async def episode():
        for history in histories:
            await _run(session, backend, history)
        return (await session.finalize())[0]

    return asyncio.run(episode())


def _span_count(trajectory) -> int:
    return len(_trainable_spans(torch.tensor(trajectory.response_mask)))


def test_assistant_turns_match_the_trainable_spans_of_a_tool_using_episode():
    # Each continuation echoes the text the backend actually returned; a rewritten assistant
    # message would split the chain instead of continuing it.
    histories = [[{"role": "user", "content": "solve it"}]]
    for reply, observation in (("AAA", "obs-1"), ("BBB", "obs-2")):
        histories.append(histories[-1] + [{"role": "assistant", "content": reply}, _tool(observation)])

    trajectory = _finalize(_session("counts"), SequencedBackend(["AAA", "BBB", "CCC"]), histories)

    assert _span_count(trajectory) == 3
    assert trajectory.num_assistant_turns == 3
    # The exchange metric counts the opening user message and adds one; tool results are not
    # `role="user"` and never reach it. Pinned to keep the two from being folded back together.
    assert trajectory.num_turns == 5


def test_a_mid_episode_user_message_moves_only_the_exchange_count():
    # The gap between the counts is not a constant to subtract: injected hints and lowered image
    # blocks arrive as user messages and widen it.
    first = [{"role": "user", "content": "solve it"}]
    second = first + [
        {"role": "assistant", "content": "AAA"},
        _tool("obs-1"),
        {"role": "user", "content": "reminder: check the units"},
    ]

    trajectory = _finalize(_session("counts-hint"), SequencedBackend(["AAA", "BBB"]), [first, second])

    assert _span_count(trajectory) == 2
    assert trajectory.num_assistant_turns == 2
    assert trajectory.num_turns == 5  # two user messages + two assistant messages + one


def test_turn_issue_flags_survive_a_real_materialized_trajectory():
    # The end-to-end shape of the bug: fed the exchange count, this guard tripped and every token
    # came back zero.
    first = [{"role": "user", "content": "solve it"}]
    second = first + [{"role": "assistant", "content": "AAA"}, _tool("obs-1")]

    trajectory = _finalize(_session("counts-issues"), SequencedBackend(["AAA", "BBB"]), [first, second])
    fields = turn_issue_fields(
        torch.tensor(trajectory.response_mask),
        [{"assistant_index": 1, "issue": "command_timeout"}],
        num_assistant_turns=trajectory.num_assistant_turns,
    )

    assert fields[TURN_ISSUE_FLAGS].max().item() == 1 << TURN_ISSUE_BITS["command_timeout"]
