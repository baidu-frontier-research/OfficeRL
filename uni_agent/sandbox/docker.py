from __future__ import annotations

import asyncio
import base64
import contextlib
import logging
import os
import re
import shlex
import signal
import socket
import uuid
from collections import deque
from typing import TYPE_CHECKING

from .base import ExecResult, Sandbox, _to_str
from .registry import register_sandbox

if TYPE_CHECKING:
    from .base import SandboxConfig

logger = logging.getLogger(__name__)

# Cap on waiting to reap a SIGKILL'd process group.
_REAP_TIMEOUT = 5.0


def _owner_tag() -> str:
    """Sanitized owner label (``UNI_AGENT_OWNER`` or hostname) isolating concurrent trainers."""
    raw = os.environ.get("UNI_AGENT_OWNER") or socket.gethostname()
    return re.sub(r"[^A-Za-z0-9_.-]", "-", raw).strip("-")[:64].strip("-") or "unknown"


OWNER_LABEL = "uni-agent.owner"


def _kill_process_group(proc: asyncio.subprocess.Process) -> None:
    """SIGKILL ``proc``'s process group (requires ``start_new_session=True``)."""
    try:
        os.killpg(proc.pid, signal.SIGKILL)
    except (ProcessLookupError, PermissionError):
        pass


class CommandTimeoutError(TimeoutError):
    """Single command timed out inside a reusable shell session, carrying partial output."""

    def __init__(self, message: str, *, stdout: str = "", stderr: str = "") -> None:
        super().__init__(message)
        self.stdout = stdout
        self.stderr = stderr


# Per-stream host-side buffer ceilings (bytes) to protect trainer RSS outside container cgroups.
_SESSION_STREAM_BUDGET = 1 << 20  # 1 MiB for interactive model shell sessions
_TRANSFER_STREAM_BUDGET = 256 << 20  # 256 MiB for base64 file transfers (>128 MiB fsize ulimit)
_READ_CHUNK = 1 << 16  # chunked reads avoid asyncio StreamReader.readline's 64 KiB line limit


class _StreamBuffer:
    """Bounded per-stream output buffer keeping head and rolling tail halves while draining to EOF/marker."""

    def __init__(self, budget: int) -> None:
        self._half = max(budget // 2, 1)
        self._head: list[bytes] = []
        self._head_size = 0
        self._tail: deque[bytes] = deque()
        self._tail_size = 0
        self.elided = 0
        #: Tail bytes held back across reads in case a marker straddles a chunk boundary.
        self.pending = b""

    def append(self, data: bytes) -> None:
        """Append ``data``, retaining at most ``budget`` bytes split evenly between head and tail."""
        if not data:
            return
        room = self._half - self._head_size
        if room > 0:
            head, data = data[:room], data[room:]
            self._head.append(head)
            self._head_size += len(head)
            if not data:
                return
        self._tail.append(data)
        self._tail_size += len(data)
        while self._tail_size > self._half:
            over = self._tail_size - self._half
            oldest = self._tail[0]
            if len(oldest) <= over:
                self._tail.popleft()
                self._tail_size -= len(oldest)
                self.elided += len(oldest)
            else:
                self._tail[0] = oldest[over:]
                self._tail_size -= over
                self.elided += over

    def text(self, *, marked: bool) -> str:
        """Decode buffered output; strip the epilogue's leading newline only when ``marked``."""
        parts = list(self._head)
        if self.elided:
            parts.append(
                f"\n<{self.elided} bytes elided here: this stream outran the "
                f"{self._half * 2} bytes the trainer keeps for it>\n".encode()
            )
        parts.extend(self._tail)
        parts.append(self.pending)
        text = _to_str(b"".join(parts))
        return text[:-1] if marked and text.endswith("\n") else text


# Emit a fresh UUID marker on stdout (with exit code) and stderr, prefixed by a newline.
_SHELL_EPILOGUE = "__uni_rc=$?; printf '\\n%s %s\\n' '{mark}' \"$__uni_rc\"; printf '\\n%s\\n' '{mark}' >&2\n"

# Depth-first SIGKILL of all descendants of the session bash, leaving bash itself alive.
_KILL_TREE = (
    'kill_tree() { for c in $(pgrep -P "$1" 2>/dev/null); do kill_tree "$c"; done; '
    'kill -KILL "$1" 2>/dev/null; }; '
    'for c in $(pgrep -P "$1" 2>/dev/null); do kill_tree "$c"; done'
)

# Base64 contains no underscore, so a payload cannot collide with this heredoc delimiter.
_HEREDOC_MARK = "__UNI_AGENT_B64__"


def _one_shot_script(argv: list[str], *, workdir: str | None, env: dict[str, str] | None) -> str:
    """Wrap ``argv`` in an isolated subshell for a persistent session.

    Uses ``exec`` (keeps the child direct under bash for timeout kills), ``< /dev/null``
    (prevents consuming the session command stream), and reopened ``/proc/self/fd/{1,2}``
    (prevents non-blocking pipe flag mutations from leaking to later commands).
    """
    parts = []
    if workdir:
        parts.append(f"cd {shlex.quote(workdir)}")
    if env:
        parts.append("export " + " ".join(f"{k}={shlex.quote(v)}" for k, v in env.items()))
    parts.append(f"exec {shlex.join(argv)} < /dev/null > /proc/self/fd/1 2> /proc/self/fd/2")
    return "( " + " && ".join(parts) + " )"


_SHELL_START_TIMEOUT = 30.0
_SHELL_DRAIN_TIMEOUT = 10.0


class _DockerShell:
    """Persistent ``docker exec -i bash`` session inside a container, serialized by an asyncio lock.

    Reuses one runc child (inheriting container caps, seccomp, cgroup, and rlimits) to avoid
    spawning a ``docker exec`` per command.
    """

    def __init__(
        self,
        sandbox: DockerSandbox,
        *,
        cwd: str | None = None,
        env: dict[str, str] | None = None,
        budget: int = _SESSION_STREAM_BUDGET,
        strict_budget: bool = False,
    ) -> None:
        self._sandbox = sandbox
        self._cwd = cwd
        self._env = dict(env or {})
        self._proc: asyncio.subprocess.Process | None = None
        self._pid: int | None = None  # bash PID inside the container
        self._lock = asyncio.Lock()
        self._budget = budget
        self.strict_budget = strict_budget  # fail instead of clipping (used for base64 transfers)
        # Held on the instance so partial output survives cancellation on command timeout.
        self._out = _StreamBuffer(budget)
        self._err = _StreamBuffer(budget)

    def _session_argv(self) -> list[str]:
        """The one `docker exec` this session is. ``-i`` and no ``-t``: stdin is the channel
        the commands go down, and without a tty the two output streams stay apart."""
        args = [self._sandbox.docker_binary, "exec", "-i"]
        if self._cwd:
            args.extend(["--workdir", self._cwd])
        for key, value in self._env.items():
            args.extend(["--env", f"{key}={value}"])
        args.extend([self._sandbox._require_container(), "bash", "--noprofile", "--norc"])
        return args

    async def start(self) -> None:
        """Open the session and learn the pid a timeout will have to kill beneath."""
        proc = await asyncio.create_subprocess_exec(
            *self._session_argv(),
            stdin=asyncio.subprocess.PIPE,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
            start_new_session=True,
        )
        self._proc = proc
        try:
            proc.stdin.write(b"export PS1= PS2=\nprintf '%s\\n' \"$$\"\n")
            await proc.stdin.drain()
            line = await asyncio.wait_for(proc.stdout.readline(), timeout=_SHELL_START_TIMEOUT)
            self._pid = int(line.strip())
        except (OSError, ValueError, asyncio.TimeoutError) as exc:
            await self.close()
            raise RuntimeError(f"could not open a shell in the sandbox: {exc!r}") from exc

    async def run(self, command: str, *, timeout: float | None = None) -> ExecResult:
        """Run one command in the session, leaving its cwd and exports in place."""
        async with self._lock:
            if self._proc is None or self._proc.returncode is not None:
                await self.start()
            assert self._proc is not None and self._proc.stdin is not None
            mark = f"__uni_agent_{uuid.uuid4().hex}__"
            self._out, self._err = _StreamBuffer(self._budget), _StreamBuffer(self._budget)
            try:
                self._proc.stdin.write((command + "\n" + _SHELL_EPILOGUE.format(mark=mark)).encode())
                await self._proc.stdin.drain()
                stdout, code, stderr = await asyncio.wait_for(self._collect(mark), timeout=timeout)
            except asyncio.TimeoutError:
                stdout, stderr = await self._after_timeout(mark)
                raise CommandTimeoutError(
                    f"command timed out after {timeout}s and was killed",
                    stdout=stdout,
                    stderr=stderr,
                ) from None
            except (ConnectionResetError, BrokenPipeError) as exc:
                await self.close()
                return ExecResult(exit_code=-1, stdout="", stderr=f"shell session ended: {exc}")

            if code is None:
                # Session exited mid-command (e.g. `exit`, OOM, container stopped).
                code = await self._session_status()
                await self.close()
                stderr = f"{stderr}\n[shell session ended; a new one starts on the next command]".lstrip("\n")
            if self.strict_budget and (self._out.elided or self._err.elided):
                dropped = self._out.elided + self._err.elided
                return ExecResult(
                    exit_code=-1,
                    stdout="",
                    stderr=(
                        f"the command produced more than the {self._budget} bytes per stream "
                        f"this session will hold ({dropped} dropped), and its output is a "
                        f"payload rather than something to read, so a clipped answer is worse "
                        f"than none"
                    ),
                )
            return ExecResult(exit_code=code, stdout=stdout, stderr=stderr)

    async def close(self) -> None:
        proc, self._proc, self._pid = self._proc, None, None
        if proc is None:
            return
        with contextlib.suppress(Exception):
            if proc.stdin is not None:
                proc.stdin.close()
        # Closing stdin is what ends the bash, and the bash ending is what ends the CLI.
        # The kill is for the case where one of them will not go.
        try:
            await asyncio.wait_for(proc.wait(), timeout=_REAP_TIMEOUT)
        except asyncio.TimeoutError:
            _kill_process_group(proc)

    # ----- the protocol -----
    async def _collect(self, mark: str) -> tuple[str, int | None, str]:
        """Read stdout and stderr up to ``mark``; ``code`` is ``None`` if the session exited."""
        assert self._proc is not None
        out_tail, err_tail = await asyncio.gather(
            self._read_until(self._proc.stdout, mark, self._out),
            self._read_until(self._proc.stderr, mark, self._err),
        )
        stdout = self._out.text(marked=out_tail is not None)
        stderr = self._err.text(marked=err_tail is not None)
        if out_tail is None or err_tail is None:
            return stdout, None, stderr
        parts = out_tail.split()
        code = int(parts[1]) if len(parts) > 1 and parts[1].lstrip("-").isdigit() else -1
        return stdout, code, stderr

    async def _read_until(self, stream: asyncio.StreamReader, mark: str, sink: _StreamBuffer) -> str | None:
        """Read chunks into ``sink`` until ``mark`` (holding ``len(mark) - 1`` bytes across reads)."""
        marker = mark.encode()
        keep = max(len(marker) - 1, 0)
        while True:
            chunk = await stream.read(_READ_CHUNK)
            if not chunk:
                return None
            sink.pending += chunk
            found = sink.pending.find(marker)
            if found < 0:
                flush = len(sink.pending) - keep
                if flush > 0:
                    sink.append(sink.pending[:flush])
                    sink.pending = sink.pending[flush:]
                continue
            sink.append(sink.pending[:found])
            # The status rides behind the marker, and the read that found it may have stopped
            # before the end of that line.
            tail = sink.pending[found:]
            sink.pending = b""
            while b"\n" not in tail:
                more = await stream.read(_READ_CHUNK)
                if not more:
                    break
                tail += more
            return _to_str(tail.split(b"\n", 1)[0]).strip()

    async def _session_status(self) -> int:
        proc = self._proc
        if proc is None:
            return -1
        with contextlib.suppress(asyncio.TimeoutError):
            await asyncio.wait_for(proc.wait(), timeout=_REAP_TIMEOUT)
        return -1 if proc.returncode is None else proc.returncode

    async def _after_timeout(self, mark: str) -> tuple[str, str]:
        """Kill what the command started and collect what it had already printed."""
        await self._kill_running()
        try:
            stdout, _, stderr = await asyncio.wait_for(self._collect(mark), timeout=_SHELL_DRAIN_TIMEOUT)
            return stdout, stderr
        except asyncio.TimeoutError:
            # No marker even with nothing left to run: the session is wedged, which an
            # unterminated quote will do -- it swallows every line sent after it, markers
            # included. A fresh session on the next call beats a dead one forever.
            stdout = self._out.text(marked=False)
            stderr = self._err.text(marked=False)
            await self.close()
            return stdout, stderr

    async def _kill_running(self) -> None:
        if self._pid is None:
            return
        with contextlib.suppress(Exception):
            await self._sandbox._run_docker(
                "exec",
                self._sandbox._require_container(),
                "bash",
                "-c",
                _KILL_TREE,
                "uni-agent-kill",
                str(self._pid),
                timeout=_SHELL_DRAIN_TIMEOUT,
            )


@register_sandbox("docker")
class DockerSandbox(Sandbox):
    """Run an isolated sandbox from an image available to a local Docker daemon."""

    supports_shell = True

    def __init__(
        self,
        *,
        image: str = "python:3.12",
        docker_binary: str = "docker",
        container_name: str | None = None,
        run_args: list[str] | None = None,
        pull_policy: str = "missing",
        entrypoint: str = "sleep",
        command: list[str] | None = None,
        use_session: bool = True,
    ) -> None:
        self.image = image
        self.docker_binary = docker_binary
        self.container_name = container_name
        self.run_args = list(run_args or [])
        if pull_policy not in {"always", "missing", "never"}:
            raise ValueError("pull_policy must be one of: 'always', 'missing', 'never'")
        self.pull_policy = pull_policy
        self.entrypoint = entrypoint
        self.command = list(command or ["infinity"])
        self._container_name: str | None = None
        # Shadow class `supports_shell` so tools also fall back to per-call `docker exec` when False.
        self.use_session = use_session
        self.supports_shell = use_session
        self._session: _DockerShell | None = None
        self._session_broken = False

    @classmethod
    def from_config(cls, config: SandboxConfig) -> DockerSandbox:
        return cls(image=config.image, **config.sandbox_kwargs)

    async def _run_docker(self, *args: str, timeout: float | None = None) -> ExecResult:
        """Run one docker CLI command in its own process group so timeouts terminate cleanly."""
        try:
            proc = await asyncio.create_subprocess_exec(
                self.docker_binary,
                *args,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
                start_new_session=True,
            )
        except FileNotFoundError as exc:
            raise RuntimeError(f"Executable {self.docker_binary!r} was not found") from exc

        try:
            stdout, stderr = await asyncio.wait_for(proc.communicate(), timeout=timeout)
        except (asyncio.TimeoutError, asyncio.CancelledError):
            _kill_process_group(proc)
            # Bounded, because the reason we are here is that something would not finish.
            with contextlib.suppress(Exception):
                await asyncio.wait_for(proc.communicate(), timeout=_REAP_TIMEOUT)
            raise

        return ExecResult(
            exit_code=int(proc.returncode or 0),
            stdout=_to_str(stdout),
            stderr=_to_str(stderr),
        )

    async def start(self) -> None:
        if self._container_name is not None:
            return

        owner = _owner_tag()
        name = self.container_name or f"uni-agent-{owner}-{uuid.uuid4().hex[:12]}"
        args = [
            "run",
            "--rm",
            "-d",
            "--name",
            name,
            "--label",
            f"{OWNER_LABEL}={owner}",
            "--pull",
            self.pull_policy,
        ]
        if self.entrypoint:
            args.extend(["--entrypoint", self.entrypoint])
        args.extend(self.run_args)
        args.append(self.image)
        args.extend(self.command)

        # Record name before `docker run` so `stop()` can remove containers started before cancellation.
        self._container_name = name
        started = await self._run_docker(*args)
        if started.exit_code != 0:
            detail = started.stderr.strip() or started.stdout.strip()
            if "No such image" in detail:
                raise RuntimeError(
                    f"Docker image {self.image!r} is not available locally (pull_policy={self.pull_policy!r}): {detail}"
                )
            raise RuntimeError(f"Failed to start Docker sandbox from {self.image!r}: {detail}")

    async def stop(self) -> None:
        name, self._container_name = self._container_name, None
        session, self._session = self._session, None
        self._session_broken = False
        if session is not None:
            await session.close()
        if name is not None:
            removed = await self._run_docker("rm", "-f", name)
            if removed.exit_code != 0 and "No such container" not in removed.stderr:
                logger.warning(
                    "sandbox container %s was not removed and will be left on the node: %s",
                    name,
                    removed.stderr.strip() or removed.stdout.strip(),
                )

    def _require_container(self) -> str:
        if self._container_name is None:
            raise RuntimeError("DockerSandbox not started; call start() first")
        return self._container_name

    async def is_alive(self) -> bool:
        if self._container_name is None:
            return False
        try:
            result = await self._run_docker(
                "inspect",
                "--format",
                "{{.State.Running}}",
                self._container_name,
                timeout=10.0,
            )
            return result.exit_code == 0 and result.stdout.strip() == "true"
        except Exception:
            return False

    async def open_shell(
        self,
        *,
        cwd: str | None = None,
        env: dict[str, str] | None = None,
    ) -> _DockerShell:
        """Open a bash session in the container; cwd and exports persist across ``run``."""
        shell = _DockerShell(self, cwd=cwd, env=env)
        await shell.start()
        return shell

    # ----- data plane: one session for the one-shot calls -----
    def _one_shot(self) -> _DockerShell | None:
        """Return the dedicated session for one-shot ``_exec``/transfer calls, or ``None``."""
        if not self.use_session or self._session_broken:
            return None
        if self._session is None:
            self._session = _DockerShell(self, budget=_TRANSFER_STREAM_BUDGET, strict_budget=True)
        return self._session

    async def _run_in_session(self, script: str, timeout: float | None) -> ExecResult | None:
        """Run ``script`` in the one-shot session; ``None`` means fall back to the daemon."""
        session = self._one_shot()
        if session is None:
            return None
        try:
            return await session.run(script, timeout=timeout)
        except CommandTimeoutError:
            raise
        except Exception as exc:
            # An image without bash, a container that will not take another exec. Say it
            # once and let every later call go straight to the daemon -- including the Bash
            # tool's, which reads `supports_shell` when it opens a shell of its own.
            self._session_broken = True
            self.supports_shell = False
            logger.warning(
                "sandbox session could not be opened, falling back to `docker exec` for every call in this sandbox: %r",
                exc,
            )
            return None

    async def _exec(
        self,
        argv: list[str],
        *,
        timeout: float | None = None,
        workdir: str | None = None,
        env: dict[str, str] | None = None,
    ) -> ExecResult:
        result = await self._run_in_session(_one_shot_script(argv, workdir=workdir, env=env), timeout)
        if result is not None:
            return result

        args = ["exec"]
        if workdir:
            args.extend(["--workdir", workdir])
        for key, value in (env or {}).items():
            args.extend(["--env", f"{key}={value}"])
        args.append(self._require_container())
        args.extend(argv)
        return await self._run_docker(*args, timeout=timeout)

    async def write_file(self, path: str, content: bytes | str) -> None:
        """Write ``content`` in one round trip via a base64 heredoc over the one-shot session."""
        data = content.encode("utf-8") if isinstance(content, str) else content
        # `encodebytes` wraps at 76 chars in C (avoids quadratic `textwrap.wrap` on large payloads).
        body = base64.encodebytes(data).decode("ascii").rstrip("\n")
        quoted = shlex.quote(path)
        script = (
            f"mkdir -p \"$(dirname {quoted})\" && base64 -d > {quoted} <<'{_HEREDOC_MARK}'\n{body}\n{_HEREDOC_MARK}"
        )
        result = await self._run_in_session(script, None)
        if result is None:
            await super().write_file(path, data)
            return
        if result.exit_code != 0:
            raise RuntimeError(f"write_file {path!r} failed: {result.stderr.strip()}")
