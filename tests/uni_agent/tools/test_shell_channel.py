from typing import Any

import pytest

from uni_agent.sandbox import ExecResult
from uni_agent.tools.base import ToolResult
from uni_agent.tools.shell import TmuxShell, _format, _format_timeout


def test_format_clips_stdout_to_four_thousand_character_edges():
    stdout = "a" * 4_000 + "middle" + "z" * 4_000

    formatted = _format(stdout, "specific error", 1)

    assert "a" * 4_000 in formatted
    assert "z" * 4_000 in formatted
    assert "middle" not in formatted
    assert (
        "<stdout clipped: 6 characters elided; showing first 4000 and last 4000>"
        in formatted
    )
    assert formatted.endswith("[stderr]\nspecific error")


def test_format_keeps_only_last_two_thousand_stderr_characters():
    stderr = "discarded" + "e" * 2_000

    formatted = _format("ok", stderr, 1)

    assert "discarded" not in formatted
    assert "<stderr clipped: 9 characters elided; showing last 2000>" in formatted
    assert formatted.endswith("e" * 2_000)


def test_format_does_not_clip_streams_at_their_exact_budgets():
    stdout = "o" * 8_000
    stderr = "e" * 2_000

    formatted = _format(stdout, stderr, 0)

    assert "<stdout clipped:" not in formatted
    assert "<stderr clipped:" not in formatted
    assert stdout in formatted
    assert formatted.endswith(stderr)


def test_timeout_format_applies_the_same_stream_budgets():
    formatted = _format_timeout(
        30,
        "a" * 4_000 + "middle" + "z" * 4_000,
        "discarded" + "e" * 2_000,
    )

    assert "[partial stdout]" in formatted
    assert "<stdout clipped:" in formatted
    assert "middle" not in formatted
    assert "[partial stderr]" in formatted
    assert "<stderr clipped:" in formatted
    assert "discarded" not in formatted


def test_stream_budgets_keep_combined_observation_below_central_limit():
    formatted = _format("o" * 100_000, "e" * 100_000, 1)

    observation = ToolResult(text=formatted).to_observation()

    assert "<stdout clipped:" in observation
    assert "<stderr clipped:" in observation
    assert "<response clipped>" not in observation


class RecordingBackend:
    def __init__(self) -> None:
        self.exec_calls: list[list[str]] = []
        self.writes: list[tuple[str, bytes | str]] = []

    async def exec(self, argv: list[str], **kwargs: Any) -> ExecResult:
        self.exec_calls.append(list(argv))
        return ExecResult(exit_code=0, stdout="", stderr="")

    async def write_file(self, path: str, content: bytes | str) -> None:
        self.writes.append((path, content))


@pytest.mark.asyncio
async def test_start_command_keeps_large_payload_out_of_tmux_argv():
    backend = RecordingBackend()
    channel = TmuxShell(backend, session_id="test-session")  # type: ignore[arg-type]
    command = "printf 'large payload\\n'\n" * 10_000

    command_id = await channel.start_command(command)

    command_path = "/tmp/uni-agent-shell/test-session/cmd_1.input"
    assert command_id == 1
    assert backend.writes == [(command_path, command)]
    assert len(backend.exec_calls) == 1

    send_keys_argv = backend.exec_calls[0]
    injected_line = send_keys_argv[-2]
    assert send_keys_argv[-1] == "Enter"
    assert f'eval "$(cat {command_path})"' in injected_line
    assert "large payload" not in injected_line
    assert len(injected_line) < 1_000


@pytest.mark.asyncio
async def test_start_command_runs_the_command_with_stdin_from_dev_null():
    # A bare `python3` typed into the tmux pane reads the pty and waits for input until the
    # command timeout fires; redirecting stdin makes it read EOF and exit immediately instead.
    backend = RecordingBackend()
    channel = TmuxShell(backend, session_id="test-session")  # type: ignore[arg-type]

    await channel.start_command("python3\n")

    injected_line = backend.exec_calls[0][-2]
    command_path = "/tmp/uni-agent-shell/test-session/cmd_1.input"
    eval_clause, _, capture_clause = injected_line.partition("; ")
    assert eval_clause.startswith(f'eval "$(cat {command_path})" < /dev/null > ')
    assert "__rc=$?" in capture_clause


@pytest.mark.asyncio
async def test_interrupt_returns_when_ctrl_c_finishes_command(monkeypatch: pytest.MonkeyPatch):
    backend = RecordingBackend()
    channel = TmuxShell(backend, session_id="test-session")  # type: ignore[arg-type]

    async def sleep(_seconds: float) -> None:
        return None

    async def poll(_command_id: int) -> int:
        return 130

    monkeypatch.setattr("uni_agent.tools.shell.asyncio.sleep", sleep)
    monkeypatch.setattr(channel, "poll", poll)

    code = await channel.interrupt(1)

    assert code == 130
    send_keys_calls = [call for call in backend.exec_calls if "send-keys" in call]
    assert [call[-1] for call in send_keys_calls] == ["C-c"]


@pytest.mark.asyncio
async def test_interrupt_suspends_and_kills_job_when_ctrl_c_fails(monkeypatch: pytest.MonkeyPatch):
    backend = RecordingBackend()
    channel = TmuxShell(backend, session_id="test-session")  # type: ignore[arg-type]
    poll_results = iter([None, 124])

    async def sleep(_seconds: float) -> None:
        return None

    async def poll(_command_id: int) -> int | None:
        return next(poll_results)

    monkeypatch.setattr("uni_agent.tools.shell.asyncio.sleep", sleep)
    monkeypatch.setattr(channel, "poll", poll)

    code = await channel.interrupt(1)

    assert code == 124
    send_keys_calls = [call for call in backend.exec_calls if "send-keys" in call]
    assert send_keys_calls[0][-1] == "C-c"
    assert send_keys_calls[1][-1] == "C-z"
    assert send_keys_calls[2][-1] == "Enter"
    fallback_line = send_keys_calls[2][-2]
    assert "kill -KILL %+" in fallback_line


@pytest.mark.asyncio
async def test_run_marks_timeout_even_when_interrupt_reports_an_exit_code(
    monkeypatch: pytest.MonkeyPatch,
):
    backend = RecordingBackend()
    channel = TmuxShell(backend, session_id="test-session")  # type: ignore[arg-type]

    async def start_command(_command: str) -> int:
        return 1

    async def poll(_command_id: int) -> None:
        return None

    async def interrupt(_command_id: int) -> int:
        return 130

    monkeypatch.setattr(channel, "start_command", start_command)
    monkeypatch.setattr(channel, "poll", poll)
    monkeypatch.setattr(channel, "interrupt", interrupt)

    result = await channel.run("sleep forever", timeout=0.0)

    assert result.timed_out is True
    assert result.exit_code == 130
