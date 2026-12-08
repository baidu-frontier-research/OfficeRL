from __future__ import annotations

import asyncio

import pytest

import uni_agent.agents.react.agent as react_module
from uni_agent.agents.base import AgentResult, ModelConfig
from uni_agent.agents.react.agent import ReActAgent, ReActConfig
from uni_agent.agents.react.model import OpenAICompatibleChatModel
from uni_agent.tools import ToolResult


class _FakeToolbox:
    def schemas(self) -> list[dict]:
        return []

    def entered(self, *, retry: int, timeout: float):
        return self

    async def __aenter__(self):
        return self

    async def __aexit__(self, exc_type, exc, tb):
        return False


class _FakeModel:
    def __init__(self, **kwargs):
        pass

    async def aclose(self) -> None:
        pass


class _StepModel:
    def __init__(
        self,
        *,
        tool_calls: list[dict] | None = None,
        finish_reason: str = "stop",
        prompt_tokens: int = 100,
        completion_tokens: int = 1,
    ):
        self.tool_calls = tool_calls or []
        self.finish_reason = finish_reason
        self.prompt_tokens = prompt_tokens
        self.completion_tokens = completion_tokens
        self.sampling_params: dict | None = None

    async def query(self, messages, *, sampling_params):
        self.sampling_params = sampling_params
        return (
            "answer",
            self.tool_calls,
            {
                "prompt_tokens": self.prompt_tokens,
                "completion_tokens": self.completion_tokens,
                "finish_reason": self.finish_reason,
            },
        )


class _StepToolbox:
    def __init__(self, result: ToolResult | None = None):
        self.result = result or ToolResult(text="ok")
        self.calls: list[tuple[str, object]] = []

    async def call(self, name, args, *, timeout=None):
        self.calls.append((name, args))
        return self.result


def _step_info(*, total_tokens: int = 0) -> dict:
    return {
        "steps": 1,
        "num_tool_calls": 0,
        "timeouts": 0,
        "errors": 0,
        "total_tokens": total_tokens,
    }


def _agent() -> ReActAgent:
    model = ModelConfig(base_url="http://gateway:8000/v1", model_name="policy")
    return ReActAgent(ReActConfig(model=model, tools=[], max_steps=1))


def test_default_tools_use_atomic_claude_style_interface():
    assert ReActConfig().tools == [
        {"name": "read"},
        {"name": "write"},
        {"name": "edit"},
        {"name": "bash", "command_timeout": 120},
        {"name": "submit"},
    ]


def test_agent_result_defaults_to_unreported_completion():
    assert AgentResult().finished is None


@pytest.mark.asyncio
async def test_model_forwards_finish_reason(monkeypatch):
    model = OpenAICompatibleChatModel(
        base_url="http://gateway:8000/v1",
        model_name="policy",
    )

    async def fake_completion(body):
        return {
            "choices": [
                {
                    "message": {"role": "assistant", "content": "truncated"},
                    "finish_reason": "length",
                }
            ],
            "usage": {"prompt_tokens": 10, "completion_tokens": 2},
        }

    monkeypatch.setattr(model, "_post_chat_completion", fake_completion)

    _, _, generation_info = await model.query([{"role": "user", "content": "test"}])

    assert generation_info["finish_reason"] == "length"


_BASH_CALL = {"id": "call_1", "type": "function", "function": {"name": "Bash", "arguments": '{"command": "ls"}'}}


async def _replayed_assistant_message(monkeypatch, reasoning_fields: dict) -> dict:
    """Run two steps against a server answering with ``reasoning_fields``; return the assistant
    message the second request sent back."""
    model = OpenAICompatibleChatModel(base_url="https://openrouter.ai/api/v1", model_name="policy")
    bodies: list[dict] = []

    async def fake_completion(body):
        bodies.append(body)
        message = {"role": "assistant", "content": "", "tool_calls": [_BASH_CALL], **reasoning_fields}
        return {
            "choices": [{"message": message, "finish_reason": "tool_calls"}],
            "usage": {"prompt_tokens": 10, "completion_tokens": 2},
        }

    monkeypatch.setattr(model, "_post_chat_completion", fake_completion)
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    transcript: list[dict] = [{"role": "user", "content": "task"}]
    for _ in range(2):
        await agent.step(cfg, model, _StepToolbox(), transcript, _step_info())

    return next(message for message in bodies[1]["messages"] if message["role"] == "assistant")


@pytest.mark.asyncio
async def test_openrouter_reasoning_details_are_replayed_verbatim(monkeypatch):
    details = [
        {"type": "reasoning.text", "text": "look first", "signature": "sig", "format": "anthropic-claude-v1"},
        {"type": "reasoning.encrypted", "data": "opaque", "format": "anthropic-claude-v1"},
    ]

    replayed = await _replayed_assistant_message(monkeypatch, {"reasoning": "look first", "reasoning_details": details})

    assert replayed["reasoning_details"] == details
    assert "reasoning" not in replayed  # one representation, not both


@pytest.mark.asyncio
async def test_plaintext_reasoning_is_replayed_when_there_are_no_details(monkeypatch):
    replayed = await _replayed_assistant_message(monkeypatch, {"reasoning": "look first"})

    assert replayed["reasoning"] == "look first"


@pytest.mark.asyncio
async def test_response_without_reasoning_leaves_the_assistant_message_unchanged(monkeypatch):
    # The gateway returns no reasoning fields; its transcripts must not grow any.
    replayed = await _replayed_assistant_message(monkeypatch, {})

    assert replayed == {"role": "assistant", "content": "", "tool_calls": [_BASH_CALL]}


@pytest.mark.parametrize(
    ("termination_reason", "expected"),
    [
        ("finished", True),
        ("token_limit", False),
        ("timeout_limit", False),
    ],
)
@pytest.mark.asyncio
async def test_react_reports_completion(monkeypatch, termination_reason: str, expected: bool):
    monkeypatch.setattr(react_module.Toolbox, "from_specs", lambda specs, *, sandbox: _FakeToolbox())
    monkeypatch.setattr(react_module, "OpenAICompatibleChatModel", _FakeModel)

    agent = _agent()

    async def stop_with_reason(*args, **kwargs):
        return termination_reason

    monkeypatch.setattr(agent, "step", stop_with_reason)

    result = await agent.run(sandbox=object(), messages=[])

    assert result.finished is expected


def _budgeted_agent(monkeypatch, step, **budget) -> ReActAgent:
    monkeypatch.setattr(react_module.Toolbox, "from_specs", lambda specs, *, sandbox: _FakeToolbox())
    monkeypatch.setattr(react_module, "OpenAICompatibleChatModel", _FakeModel)
    model = ModelConfig(base_url="http://gateway:8000/v1", model_name="policy")
    agent = ReActAgent(ReActConfig(model=model, tools=[], **budget))
    monkeypatch.setattr(agent, "step", step)
    return agent


@pytest.mark.asyncio
async def test_time_limit_cuts_the_episode_where_it_stands(monkeypatch):
    async def slow_step(*args, **kwargs):
        await asyncio.sleep(0.02)
        return "completed"

    agent = _budgeted_agent(monkeypatch, slow_step, max_steps=None, time_limit_s=0.05)

    result = await agent.run(sandbox=object(), messages=[])

    assert result.info["termination_reason"] == "time_limit"
    assert result.finished is False
    assert "error" not in result.info
    assert 1 <= result.info["steps"] <= 4


@pytest.mark.asyncio
async def test_a_timeout_inside_a_step_is_not_the_time_limit(monkeypatch):
    async def timed_out_step(*args, **kwargs):
        raise asyncio.TimeoutError

    agent = _budgeted_agent(monkeypatch, timed_out_step, time_limit_s=60)

    result = await agent.run(sandbox=object(), messages=[])

    assert result.info["termination_reason"] == "unknown_error"
    assert result.info["error"].startswith("TimeoutError")


@pytest.mark.asyncio
async def test_no_step_cap_runs_until_the_policy_stops(monkeypatch):
    calls = 0

    async def step(*args, **kwargs):
        nonlocal calls
        calls += 1
        return "finished" if calls == 200 else "completed"

    agent = _budgeted_agent(monkeypatch, step, max_steps=None)

    result = await agent.run(sandbox=object(), messages=[])

    assert result.info["steps"] == 200
    assert result.finished is True


@pytest.mark.asyncio
async def test_length_finish_reason_is_unfinished():
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]

    reason = await agent.step(cfg, _StepModel(finish_reason="length"), _StepToolbox(), [], _step_info())

    assert reason == "token_limit"


@pytest.mark.asyncio
async def test_length_exhausted_empty_response_ends_the_episode():
    # What the Gateway returns once the session's response budget is spent: an
    # empty assistant message, finish_reason=length, zero completion tokens.
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    model = _StepModel(finish_reason="length", completion_tokens=0)

    reason = await agent.step(cfg, model, _StepToolbox(), [], _step_info())

    assert reason == "token_limit"


@pytest.mark.asyncio
async def test_total_tokens_tracks_current_context_size():
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    step_model = _StepModel(prompt_tokens=100, completion_tokens=2)
    info = _step_info(total_tokens=3)

    reason = await agent.step(cfg, step_model, _StepToolbox(), [], info)

    assert reason == "finished"
    assert info["total_tokens"] == 102


@pytest.mark.asyncio
async def test_plain_text_without_tool_call_finishes_episode():
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    transcript: list[dict] = []

    reason = await agent.step(cfg, _StepModel(), _StepToolbox(), transcript, _step_info())

    assert reason == "finished"
    assert [message["role"] for message in transcript] == ["assistant"]


@pytest.mark.asyncio
async def test_failed_finish_tool_does_not_finish():
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    model = _StepModel(
        tool_calls=[
            {
                "id": "call-1",
                "type": "function",
                "function": {"name": "finish", "arguments": "{}"},
            }
        ],
        finish_reason="tool_calls",
    )

    info = _step_info()
    reason = await agent.step(
        cfg,
        model,
        _StepToolbox(ToolResult(text="invalid", status="format_error")),
        [],
        info,
    )

    assert reason == "completed"
    assert info["errors"] == 1


@pytest.mark.asyncio
async def test_truncated_tool_call_is_not_dispatched():
    # The Gateway reports tool_calls, never length, whenever it parsed a tool call
    # out of the response; a third-party endpoint may report both, and a tool call
    # decoded from a cut-off response can carry half-written arguments.
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    toolbox = _StepToolbox()
    model = _StepModel(
        tool_calls=[
            {
                "id": "call-1",
                "type": "function",
                "function": {"name": "finish", "arguments": "{}"},
            }
        ],
        finish_reason="length",
    )

    reason = await agent.step(cfg, model, toolbox, [], _step_info())

    assert reason == "token_limit"
    assert toolbox.calls == []


def _per_turn_capped_agent(*, max_tokens_per_turn: int, max_total_tokens: int | None = None) -> ReActAgent:
    model = ModelConfig(
        base_url="http://gateway:8000/v1",
        model_name="policy",
        max_tokens_per_turn=max_tokens_per_turn,
        max_total_tokens=max_total_tokens,
    )
    return ReActAgent(ReActConfig(model=model, tools=[], max_steps=2))


@pytest.mark.asyncio
async def test_per_turn_cap_truncation_ends_the_episode():
    agent = _per_turn_capped_agent(max_tokens_per_turn=8)
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    model = _StepModel(finish_reason="length", completion_tokens=8)

    reason = await agent.step(cfg, model, _StepToolbox(), [], _step_info())

    assert model.sampling_params["max_tokens"] == 8
    assert reason == "token_limit"


@pytest.mark.asyncio
async def test_max_tokens_is_clamped_to_the_remaining_episode_budget():
    agent = _per_turn_capped_agent(max_tokens_per_turn=8, max_total_tokens=105)
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    # remaining episode budget (5) is below the per-turn cap (8), so the turn asks
    # for the smaller of the two.
    model = _StepModel(finish_reason="length", completion_tokens=5, prompt_tokens=99)

    reason = await agent.step(cfg, model, _StepToolbox(), [], _step_info(total_tokens=100))

    assert model.sampling_params["max_tokens"] == 5
    assert reason == "token_limit"


@pytest.mark.asyncio
async def test_tool_result_without_images_keeps_string_content():
    """The existing path is untouched: no run without images sees a different prompt."""
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    transcript: list[dict] = []
    tool_calls = [{"id": "c1", "function": {"name": "Read", "arguments": "{}"}}]

    await agent.step(cfg, _StepModel(tool_calls=tool_calls), _StepToolbox(), transcript, _step_info())

    tool_message = transcript[-1]
    assert tool_message["role"] == "tool"
    assert tool_message["content"] == "Observation:\nok"


@pytest.mark.asyncio
async def test_tool_result_with_images_becomes_openai_content_parts():
    agent = _agent()
    cfg: ReActConfig = agent.config  # type: ignore[assignment]
    transcript: list[dict] = []
    tool_calls = [{"id": "c1", "function": {"name": "Read", "arguments": "{}"}}]
    url = "data:image/png;base64,AAAA"
    toolbox = _StepToolbox(ToolResult(text="Read /workspace/page.png as an image.", images=[url]))

    await agent.step(cfg, _StepModel(tool_calls=tool_calls), toolbox, transcript, _step_info())

    assert transcript[-1]["content"] == [
        {"type": "text", "text": "Observation:\nRead /workspace/page.png as an image."},
        {"type": "image_url", "image_url": {"url": url}},
    ]


def test_to_content_never_clips_an_image_off_the_end():
    """Images ride beside the text, so the character clip cannot truncate a payload."""
    url = "data:image/png;base64," + "A" * 4096
    result = ToolResult(text="x" * 30_000, images=[url])

    parts = result.to_content()

    assert parts[0]["text"].endswith("</NOTE>")
    assert "<response clipped>" in parts[0]["text"]
    assert parts[1]["image_url"]["url"] == url


_PAGE_URL = "data:image/png;base64,AAAA"


def _turn_with_an_image() -> list[dict]:
    """One assistant turn with two parallel calls, the first answered with a picture."""
    return [
        {"role": "user", "content": "task"},
        {
            "role": "assistant",
            "content": "",
            "tool_calls": [
                {"id": "c1", "type": "function", "function": {"name": "Read", "arguments": "{}"}},
                {"id": "c2", "type": "function", "function": {"name": "Bash", "arguments": "{}"}},
            ],
        },
        {
            "role": "tool",
            "tool_call_id": "c1",
            "name": "Read",
            "content": [
                {"type": "text", "text": "Observation:\nRead /workspace/page.png as an image."},
                {"type": "image_url", "image_url": {"url": _PAGE_URL}},
            ],
        },
        {"role": "tool", "tool_call_id": "c2", "name": "Bash", "content": "Observation:\n[exit code: 0]"},
    ]


def test_user_message_placement_moves_images_after_the_turns_tool_results():
    model = OpenAICompatibleChatModel(base_url="https://openrouter.ai/api/v1", tool_images="user_message")

    messages = model._normalize_messages_for_api(_turn_with_an_image())

    assert [message["role"] for message in messages] == ["user", "assistant", "tool", "tool", "user"]
    read_result, bash_result, images = messages[2], messages[3], messages[4]
    assert isinstance(read_result["content"], str)
    assert read_result["content"].startswith("Observation:\nRead /workspace/page.png as an image.")
    assert "next user message" in read_result["content"]
    assert bash_result["content"] == "Observation:\n[exit code: 0]"
    assert images["content"] == [
        {"type": "text", "text": "Image output of the Read call c1:"},
        {"type": "image_url", "image_url": {"url": _PAGE_URL}},
    ]


def test_default_placement_keeps_images_in_the_tool_message():
    model = OpenAICompatibleChatModel(base_url="http://gateway:8000/v1")
    transcript = _turn_with_an_image()

    assert model._normalize_messages_for_api(transcript) == transcript


def test_user_message_placement_leaves_text_only_turns_and_the_transcript_alone():
    model = OpenAICompatibleChatModel(base_url="https://openrouter.ai/api/v1", tool_images="user_message")
    transcript = _turn_with_an_image()
    text_only = [message for message in transcript if message.get("tool_call_id") != "c1"]

    model._normalize_messages_for_api(transcript)

    assert transcript == _turn_with_an_image()  # the request is rewritten, never the transcript
    assert model._normalize_messages_for_api(text_only) == text_only


@pytest.mark.asyncio
async def test_react_config_passes_the_image_placement_to_the_model(monkeypatch):
    built: dict = {}

    class _RecordingModel(_FakeModel):
        def __init__(self, **kwargs):
            built.update(kwargs)

    monkeypatch.setattr(react_module.Toolbox, "from_specs", lambda specs, *, sandbox: _FakeToolbox())
    monkeypatch.setattr(react_module, "OpenAICompatibleChatModel", _RecordingModel)
    model = ModelConfig(base_url="https://openrouter.ai/api/v1", model_name="policy")
    agent = ReActAgent(ReActConfig(model=model, tools=[], max_steps=1, tool_images="user_message"))

    async def stop(*args, **kwargs):
        return "finished"

    monkeypatch.setattr(agent, "step", stop)

    await agent.run(sandbox=object(), messages=[])

    assert built["tool_images"] == "user_message"
