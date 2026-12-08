"""The persistent shell session: the protocol, and what it does when a command misbehaves.

Driven against a plain local `bash` through the `_session_argv` seam. The protocol is the
same either way -- a command, a marker per stream, a status -- and what changes under
`docker exec` is only which bash answers.
"""

from __future__ import annotations

import asyncio
import subprocess

import pytest

from uni_agent.sandbox.docker import (
    _SESSION_STREAM_BUDGET,
    _TRANSFER_STREAM_BUDGET,
    CommandTimeoutError,
    DockerSandbox,
    _DockerShell,
    _one_shot_script,
)


def _local_session(monkeypatch, **kwargs) -> _DockerShell:
    """A session whose bash is this host's, so the protocol can be tested without a daemon."""
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    shell = _DockerShell(sandbox, **kwargs)
    monkeypatch.setattr(shell, "_session_argv", lambda: ["bash", "--noprofile", "--norc"])
    return shell


def _run(shell: _DockerShell, *commands, timeout: float | None = 30.0):
    async def go():
        try:
            results = [await shell.run(c, timeout=timeout) for c in commands]
        finally:
            await shell.close()
        return results

    return asyncio.run(go())


def test_the_session_argv_is_one_exec_over_stdin_with_no_tty():
    """`-i` because stdin is the channel the commands go down; no `-t` because a tty would
    merge the two output streams and echo every command back into stdout."""
    sandbox = DockerSandbox(image="example:local", docker_binary="docker")
    sandbox._container_name = "agent-test"

    argv = _DockerShell(sandbox, cwd="/workspace", env={"PAGER": "cat"})._session_argv()

    assert argv == [
        "docker", "exec", "-i", "--workdir", "/workspace", "--env", "PAGER=cat",
        "agent-test", "bash", "--noprofile", "--norc",
    ]
    assert "-t" not in argv


def test_supports_shell_so_the_bash_tool_skips_tmux():
    """`open_shell_session` picks the native session over `TmuxShell` on this flag alone,
    and that is what takes a tool call from seven `docker exec`s to none."""
    assert DockerSandbox.supports_shell is True
    assert DockerSandbox(image="example:local").supports_shell is True


def test_use_session_false_also_takes_the_bash_tool_off_the_session():
    """The flag is read in two places -- `_one_shot` for the data plane and
    `supports_shell` for the Bash tool -- and an image without bash needs both. Leaving the
    class attribute alone would send the tool into `open_shell()`, the one path the flag
    exists to switch off."""
    assert DockerSandbox(image="example:local", use_session=False).supports_shell is False


def test_the_session_keeps_cwd_and_exports_between_commands(monkeypatch):
    """The whole point of a session rather than a call: a `cd` in one command is still in
    effect in the next, which is what the Bash tool's contract promises."""
    shell = _local_session(monkeypatch)

    first, second = _run(shell, "cd /tmp && export GREETING=hello", "echo $GREETING from $PWD")

    assert first.exit_code == 0
    assert second.stdout == "hello from /tmp\n"


def test_streams_and_exit_status_come_back_apart(monkeypatch):
    shell = _local_session(monkeypatch)

    (result,) = _run(shell, "echo out; echo err >&2; (exit 42)")

    assert (result.exit_code, result.stdout, result.stderr) == (42, "out\n", "err\n")


@pytest.mark.parametrize(
    "command, expected",
    [
        ("printf 'no trailing newline'", "no trailing newline"),
        ("printf 'one\\n'", "one\n"),
        ("printf 'two\\n\\n'", "two\n\n"),
        ("true", ""),
    ],
)
def test_the_marker_newline_does_not_become_the_commands(monkeypatch, command, expected):
    """The epilogue prints a newline before its marker so that output with no trailing
    newline cannot run into it. That newline is the protocol's, and comes back off."""
    shell = _local_session(monkeypatch)

    (result,) = _run(shell, command)

    assert result.stdout == expected


def test_a_command_that_ends_the_session_reports_its_status_and_its_output(monkeypatch):
    """`exit 42` is a command the model will write, and in a session it ends the shell. The
    status it asked for is the status a one-shot `docker exec` would have returned, so that
    is what comes back -- with what it printed, and a note that the state is gone."""
    shell = _local_session(monkeypatch)

    (ended, after) = _run(shell, "echo goodbye; exit 42", "echo back")

    assert ended.exit_code == 42
    assert ended.stdout == "goodbye\n"
    assert "new one starts" in ended.stderr
    assert after.stdout == "back\n"  # a fresh session, opened on demand


def test_a_one_shot_command_reads_no_input_from_the_session(monkeypatch):
    """The session's stdin is the channel its commands arrive on. A one-shot command that reads
    stdin -- `claude -p` reads it to the end -- must find it empty, not swallow its own epilogue
    and wait on a marker that never comes."""
    shell = _local_session(monkeypatch)

    (read, after) = _run(shell, _one_shot_script(["cat"], workdir=None, env=None), "echo still here", timeout=10.0)

    assert (read.exit_code, read.stdout) == (0, "")
    assert after.stdout == "still here\n"


def test_a_one_shot_command_cannot_leave_the_session_pipes_non_blocking(monkeypatch):
    """Node sets the pipes it is handed non-blocking and leaves them so. Were they the session's
    own open of its pipes, the next command to write more than a pipe holds would fail with
    EAGAIN -- as every `read_file` after a `claude -p` did."""
    shell = _local_session(monkeypatch, budget=_TRANSFER_STREAM_BUDGET, strict_budget=True)
    set_non_blocking = ["python3", "-c", "import os; os.set_blocking(1, False); os.set_blocking(2, False)"]
    write_a_lot = ["bash", "-c", "head -c 3000000 /dev/zero | base64"]

    scripts = [_one_shot_script(argv, workdir=None, env=None) for argv in (set_non_blocking, write_a_lot)]

    (_, big) = _run(shell, *scripts)

    assert (big.exit_code, big.stderr) == (0, "")
    assert big.stdout.replace("\n", "") == "A" * 4_000_000


def test_a_timeout_kills_the_command_and_keeps_what_it_had_printed(monkeypatch):
    """The output of a command that hung after three useful minutes is the useful half, and
    a cancelled read must not take it along -- which is why the buffers live on the session.
    The session itself has to survive, or the tool loses its cwd and its next call."""
    shell = _local_session(monkeypatch)

    async def kill_the_children():
        subprocess.run(["pkill", "-KILL", "-P", str(shell._pid)], check=False)

    async def go():
        try:
            await shell.run("echo something useful", timeout=30.0)
            monkeypatch.setattr(shell, "_kill_running", kill_the_children)
            with pytest.raises(CommandTimeoutError) as caught:
                await shell.run("echo before-the-hang; sleep 60", timeout=1.0)
            survived = await shell.run("echo still here")
            return caught.value, survived
        finally:
            await shell.close()

    timed_out, survived = asyncio.run(go())

    assert timed_out.stdout == "before-the-hang\n"
    assert "timed out after 1.0s" in str(timed_out)
    assert survived.stdout == "still here\n"


def test_a_wedged_session_is_replaced_rather_than_left_dead(monkeypatch):
    """An unterminated quote swallows every line sent after it, markers included. Nothing
    can be read back from that session, so the next command gets a new one."""
    shell = _local_session(monkeypatch)
    monkeypatch.setattr("uni_agent.sandbox.docker._SHELL_DRAIN_TIMEOUT", 1.0)

    async def kill_the_children():
        subprocess.run(["pkill", "-KILL", "-P", str(shell._pid)], check=False)

    async def go():
        try:
            await shell.run("true", timeout=30.0)
            monkeypatch.setattr(shell, "_kill_running", kill_the_children)
            with pytest.raises(CommandTimeoutError):
                await shell.run("echo 'unterminated", timeout=1.0)
            return await shell.run("echo recovered")
        finally:
            await shell.close()

    assert asyncio.run(go()).stdout == "recovered\n"


def test_a_flooding_stream_is_bounded_and_keeps_its_head_and_its_tail(monkeypatch):
    """What a command prints lands in the *trainer's* memory, on the far side of the pipe and
    outside the container's cgroup, so `--memory 4g` on the sandbox bounds none of it: one
    `yes` measured 348MB buffered in 10s and 1.86GB of reader RSS while the container's own
    `memory.current` sat at 2.9MB. The ceiling is on what is kept, not on what is read -- the
    marker still has to be found -- and it keeps both ends, because the first error and the
    last line are the two halves worth having."""
    shell = _local_session(monkeypatch, budget=4096)

    (flooded,) = _run(shell, "seq 1 200000")

    assert flooded.exit_code == 0
    assert flooded.stdout.startswith("1\n2\n3\n")
    assert flooded.stdout.endswith("200000\n")
    note = flooded.stdout[flooded.stdout.index("\n<") : flooded.stdout.index(">\n") + 2]
    assert "bytes elided here" in note
    # The whole point: bounded by the budget rather than by what the command chose to print,
    # and to the byte rather than to whatever one read happened to return.
    assert len(flooded.stdout) - len(note) <= 4096
    assert len("\n".join(str(i) for i in range(1, 200_001))) > 1_000_000  # what it printed


def test_a_line_longer_than_the_readers_limit_does_not_end_the_session(monkeypatch):
    """`StreamReader.readline` raises `ValueError` once a line passes its 64KiB limit and
    leaves what it choked on in the buffer, so the session and every command sent to it
    afterwards used to die on the same exception -- one `cat` of a minified file cost a
    sandbox its Bash tool for the rest of the episode. Chunks have no line-length limit."""
    shell = _local_session(monkeypatch)

    long_line, after = _run(shell, r"head -c 300000 /dev/zero | tr '\0' A; echo", "echo alive")

    assert long_line.exit_code == 0
    assert long_line.stdout == "A" * 300_000 + "\n"
    assert after.stdout == "alive\n"


def test_the_transfer_session_fails_a_payload_it_would_have_to_clip(monkeypatch):
    """Clipping is right for output a model reads and wrong for a payload it is decoded from:
    `base64.b64decode` drops characters it does not recognise rather than objecting, so a
    clipped `read_file` would hand back a plausible, corrupt document. The session the
    transfers share says so instead."""
    shell = _local_session(monkeypatch, budget=4096, strict_budget=True)

    (refused,) = _run(shell, "seq 1 200000")

    assert refused.exit_code != 0
    assert refused.stdout == ""
    assert "clipped answer is worse than none" in refused.stderr


def test_a_command_under_the_budget_is_untouched(monkeypatch):
    """The ceiling is reached by output nobody was going to read: the Bash tool shows the model
    8000 characters of stdout, and the budget is over a hundred times that."""
    shell = _local_session(monkeypatch, budget=4096)

    (small,) = _run(shell, "printf 'no trailing newline'; echo done >&2")

    assert small.stdout == "no trailing newline"
    assert small.stderr == "done\n"
    assert "elided" not in small.stdout


def test_the_bash_tool_and_the_transfers_get_different_budgets():
    """One session per job, and the jobs want opposite things at the ceiling: the model's is
    clipped so the episode continues, the transfers' is failed so nothing corrupt is decoded."""
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"

    model_facing = _DockerShell(sandbox)
    transfers = sandbox._one_shot()

    assert (model_facing._budget, model_facing.strict_budget) == (_SESSION_STREAM_BUDGET, False)
    assert (transfers._budget, transfers.strict_budget) == (_TRANSFER_STREAM_BUDGET, True)
    assert _TRANSFER_STREAM_BUDGET > 134_217_728 * 4 / 3, (
        "a transfer has to fit the largest file `--ulimit fsize` lets a sandbox make, "
        "once base64 has grown it by a third"
    )
