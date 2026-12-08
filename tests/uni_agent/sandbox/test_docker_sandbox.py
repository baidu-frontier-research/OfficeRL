from __future__ import annotations

import asyncio
import base64
from pathlib import Path

import pytest

from uni_agent.sandbox.base import ExecResult, Sandbox, SandboxConfig
from uni_agent.sandbox.docker import DockerSandbox, _DockerShell
from uni_agent.sandbox.registry import SANDBOX_MODULES, build_sandbox


def _ok(stdout: str = "") -> ExecResult:
    return ExecResult(exit_code=0, stdout=stdout, stderr="")


async def _no_start(self) -> None:
    """A session that reports itself open without a daemon anywhere near it."""
    self._pid = 4242


def test_registry_builds_docker_sandbox_from_config():
    config = SandboxConfig(
        provider="docker",
        image="example:local",
        sandbox_kwargs={"run_args": ["--network", "none"]},
    )

    sandbox = build_sandbox(config)

    assert SANDBOX_MODULES["docker"] == "uni_agent.sandbox.docker"
    assert isinstance(sandbox, DockerSandbox)
    assert sandbox.image == "example:local"
    assert sandbox.run_args == ["--network", "none"]
    assert sandbox.pull_policy == "missing"
    assert "_exec" in DockerSandbox.__dict__
    assert "exec" not in DockerSandbox.__dict__
    assert DockerSandbox.exec is Sandbox.exec


def test_start_requires_local_image_and_builds_detached_run(monkeypatch):
    monkeypatch.setenv("UNI_AGENT_OWNER", "trainer-0")
    sandbox = DockerSandbox(
        image="example:local",
        container_name="agent-test",
        run_args=["--network", "none"],
        pull_policy="never",
    )
    calls: list[tuple[str, ...]] = []

    async def fake_run(*args: str, timeout=None):
        calls.append(args)
        return _ok("container-id\n")

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)
    asyncio.run(sandbox.start())

    # One call, not two: `--pull never` is what rejects an image the node does not have, so
    # there is no `docker image inspect` ahead of it to pay for on every sandbox start.
    assert calls == [
        (
            "run",
            "--rm",
            "-d",
            "--name",
            "agent-test",
            "--label",
            "uni-agent.owner=trainer-0",
            "--pull",
            "never",
            "--entrypoint",
            "sleep",
            "--network",
            "none",
            "example:local",
            "infinity",
        ),
    ]
    assert sandbox._container_name == "agent-test"


def test_start_pulls_missing_image_through_docker_run(monkeypatch):
    monkeypatch.setenv("UNI_AGENT_OWNER", "trainer-0")
    sandbox = DockerSandbox(image="registry.example.com/agent:latest", container_name="agent-test")
    calls: list[tuple[str, ...]] = []

    async def fake_run(*args: str, timeout=None):
        calls.append(args)
        return _ok("container-id\n")

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)
    asyncio.run(sandbox.start())

    assert calls == [
        (
            "run",
            "--rm",
            "-d",
            "--name",
            "agent-test",
            "--label",
            "uni-agent.owner=trainer-0",
            "--pull",
            "missing",
            "--entrypoint",
            "sleep",
            "registry.example.com/agent:latest",
            "infinity",
        )
    ]


def test_start_rejects_missing_local_image(monkeypatch):
    """`--pull never` reports it as `No such image`, and that is named for what it is: a
    node whose daemon never loaded the image, not a sandbox that failed to come up."""
    sandbox = DockerSandbox(image="missing:local", pull_policy="never")

    async def fake_run(*args: str, timeout=None):
        return ExecResult(exit_code=1, stdout="", stderr="No such image: missing:local")

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)

    with pytest.raises(RuntimeError, match="not available locally"):
        asyncio.run(sandbox.start())
    # Named before the run, so a `stop()` after this failure still has something to remove:
    # the daemon may have got as far as creating the container.
    assert sandbox._container_name is not None


def test_rejects_unknown_pull_policy():
    with pytest.raises(ValueError, match="pull_policy"):
        DockerSandbox(pull_policy="sometimes")


def test_exec_forwards_workdir_environment_and_argv(monkeypatch):
    # The daemon fallback, pinned: `use_session=False` is what an image without bash gets,
    # so this stays the contract for that case.
    sandbox = DockerSandbox(image="example:local", use_session=False)
    sandbox._container_name = "agent-test"
    calls: list[tuple[tuple[str, ...], float | None]] = []

    async def fake_run(*args: str, timeout=None):
        calls.append((args, timeout))
        return _ok("hello\n")

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)
    result = asyncio.run(
        sandbox._exec(
            ["python", "-c", "print('hello')"],
            timeout=12.0,
            workdir="/workspace",
            env={"A": "1", "B": "two"},
        )
    )

    assert result.stdout == "hello\n"
    assert calls == [
        (
            (
                "exec",
                "--workdir",
                "/workspace",
                "--env",
                "A=1",
                "--env",
                "B=two",
                "agent-test",
                "python",
                "-c",
                "print('hello')",
            ),
            12.0,
        )
    ]


def test_exec_runs_in_a_subshell_of_the_session(monkeypatch):
    """A one-shot call must not leave its cwd or its environment behind for the next one,
    and must not wait behind whatever the Bash tool is running -- hence a subshell, in a
    session of its own. `exec` inside it so the command replaces the subshell rather than
    forking under it, which is also what makes it a direct child of the session's bash and
    so reachable by the timeout kill. Its stdin is `/dev/null`, never the session's command
    channel, and its stdout and stderr are opens of the session's pipes of its own.
    """
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    scripts: list[str] = []

    async def fake_session(script: str, timeout):
        scripts.append(script)
        return _ok("hello\n")

    monkeypatch.setattr(sandbox, "_run_in_session", fake_session)
    result = asyncio.run(
        sandbox._exec(
            ["python", "-c", "print('hello')"],
            timeout=12.0,
            workdir="/work space",
            env={"A": "1"},
        )
    )

    assert result.stdout == "hello\n"
    assert scripts == [
        "( cd '/work space' && export A=1 && exec python -c 'print('\"'\"'hello'\"'\"')' "
        "< /dev/null > /proc/self/fd/1 2> /proc/self/fd/2 )"
    ]


def test_the_session_is_not_the_one_the_bash_tool_holds(monkeypatch):
    """`open_shell` hands out a session the agent then arranges -- a cwd, exports, a build
    running in it. One-shot calls get their own, so a `read` neither disturbs that nor
    queues behind it."""
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    monkeypatch.setattr(_DockerShell, "start", _no_start)

    bash_session = asyncio.run(sandbox.open_shell())
    one_shot = sandbox._one_shot()

    assert one_shot is not None
    assert one_shot is not bash_session


def test_a_session_that_cannot_be_opened_sends_every_call_to_the_daemon(monkeypatch):
    """An image without bash is a supported image: it loses the session and keeps the
    sandbox. The decision is made once and remembered, so the failure is not re-paid on
    every call of every episode."""
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    calls: list[tuple[str, ...]] = []

    async def no_session(self) -> None:
        raise RuntimeError("could not open a shell in the sandbox: bash: not found")

    async def fake_docker(*args: str, timeout=None):
        calls.append(args)
        return _ok("hello\n")

    monkeypatch.setattr(_DockerShell, "start", no_session)
    monkeypatch.setattr(sandbox, "_run_docker", fake_docker)
    first = asyncio.run(sandbox._exec(["true"]))
    second = asyncio.run(sandbox._exec(["true"]))

    assert (first.stdout, second.stdout) == ("hello\n", "hello\n")
    assert sandbox._session_broken is True
    # And the Bash tool has to follow the same decision: it opens a shell of its own, and
    # it picks the native one on `supports_shell` alone.
    assert sandbox.supports_shell is False
    assert calls == [("exec", "agent-test", "true")] * 2


def test_stop_is_idempotent_and_checks_liveness(monkeypatch):
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    calls: list[tuple[str, ...]] = []

    async def fake_run(*args: str, timeout=None):
        calls.append(args)
        if args[0] == "inspect":
            return _ok("true\n")
        return _ok()

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)

    async def run() -> None:
        assert await sandbox.is_alive() is True
        await sandbox.stop()
        await sandbox.stop()
        assert await sandbox.is_alive() is False

    asyncio.run(run())
    assert calls == [
        ("inspect", "--format", "{{.State.Running}}", "agent-test"),
        ("rm", "-f", "agent-test"),
    ]


def test_transfers_no_longer_touch_docker_cp(monkeypatch, tmp_path: Path):
    """`docker cp` is gone from both directions.

    It costs a daemon round trip per call, and it resolves its path on the *host* side of
    the rootfs -- the wrong place for anything the container mounted over, which was
    silently fatal when `/workspace` was a tmpfs and the seed documents landed where the
    sandbox could not see them. Both directions now ride the session: a write as a base64
    heredoc, a read as the base class's `base64` over exec.
    """
    sandbox = DockerSandbox(image="example:local")
    sandbox._container_name = "agent-test"
    source = tmp_path / "source.bin"
    destination = tmp_path / "nested" / "destination.bin"
    source.write_bytes(b"\x00\xff binary \n content")
    docker_calls: list[tuple[str, ...]] = []
    scripts: list[str] = []

    async def fake_run(*args: str, timeout=None):
        docker_calls.append(args)
        return _ok()

    async def fake_session(script: str, timeout):
        scripts.append(script)
        if script.startswith("( exec base64 "):
            return _ok(base64.b64encode(b"\x00\xff back \n out").decode() + "\n")
        return _ok()

    monkeypatch.setattr(sandbox, "_run_docker", fake_run)
    monkeypatch.setattr(sandbox, "_run_in_session", fake_session)

    async def run() -> None:
        await sandbox.upload_file(source, "/workspace/data/source.bin")
        await sandbox.download_file("/workspace/data/result.bin", destination)

    asyncio.run(run())

    assert docker_calls == []
    assert scripts[0].startswith(
        'mkdir -p "$(dirname /workspace/data/source.bin)" && '
        "base64 -d > /workspace/data/source.bin <<'__UNI_AGENT_B64__'"
    )
    assert base64.b64decode(scripts[0].split("\n", 1)[1]) == b"\x00\xff binary \n content"
    assert scripts[1] == "( exec base64 /workspace/data/result.bin < /dev/null > /proc/self/fd/1 2> /proc/self/fd/2 )"
    assert destination.read_bytes() == b"\x00\xff back \n out"


def test_a_write_without_a_session_falls_back_to_the_base_class(monkeypatch):
    """The heredoc is a fast path over the base class's own base64-over-exec, not a
    replacement for it: an image that cannot hold a session still gets its file."""
    sandbox = DockerSandbox(image="example:local", use_session=False)
    sandbox._container_name = "agent-test"
    shell_scripts: list[str] = []

    async def fake_exec_shell(script, **kwargs):
        shell_scripts.append(script)
        return _ok()

    monkeypatch.setattr(sandbox, "exec_shell", fake_exec_shell)
    asyncio.run(sandbox.write_file("/workspace/x.txt", "hello"))

    assert len(shell_scripts) == 1
    assert "base64 -d > /workspace/x.txt" in shell_scripts[0]
